
import logging
import re
import html
import json
import xml.etree.ElementTree as ET


from pathlib import Path
from collections import defaultdict, Counter
from datetime import datetime, timezone, timedelta
from zoneinfo import ZoneInfo
from urllib.parse import urljoin

from openpyxl import Workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError
)


# ============================================================
# 1. CONFIGURATION
# ============================================================

CPI_BASE_URL = (
    "https://myc-ies-inttech17-accenture-com."
    "integrationsuite.cfapps.eu10.hana.ondemand.com"
)

API_URL = f"{CPI_BASE_URL}/api/v1/MessageProcessingLogs"

PROFILE_DIR = Path("./sap_chromium_profile").resolve()
OUTPUT_DIR = Path("./reports").resolve()

TIMEZONE = ZoneInfo("Asia/Kolkata")

PAGE_SIZE = 1000

MONITORED_STATUSES = [
    "FAILED",
    "COMPLETED",
    "PROCESSING"
]


# ============================================================
# 2. LOGGING CONFIGURATION
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    force=True
)

LOGGER = logging.getLogger("SAP_CPI_MONITOR")


# ============================================================
# 3. TIME INTERVAL SELECTION
# ============================================================

def select_time_interval():

    intervals = {
        "1": ("Past Hour", timedelta(hours=1)),
        "2": ("Past 24 Hours", timedelta(hours=24)),
        "3": ("Past Week", timedelta(days=7)),
        "4": ("Past Month (30 Days)", timedelta(days=30))
    }

    print("\n1. Past Hour")
    print("2. Past 24 Hours")
    print("3. Past Week")
    print("4. Past Month (30 Days)")

    while True:
        choice = input("\nSelect option (1-4): ").strip()

        if choice in intervals:
            break

        print("Invalid selection.")

    label, duration = intervals[choice]

    end_time = datetime.now(timezone.utc)
    start_time = end_time - duration

    return label, start_time, end_time


# ============================================================
# 4. DATE AND TIME CONVERSION
# ============================================================

def parse_datetime(value):

    if not value:
        return None

    try:

        match = re.search(
            r"/Date\((-?\d+)(?:[+-]\d{4})?\)/",
            str(value)
        )

        if match:

            milliseconds = int(match.group(1))

            return datetime.fromtimestamp(
                milliseconds / 1000,
                tz=timezone.utc
            )

        dt = datetime.fromisoformat(
            str(value).replace("Z", "+00:00")
        )

        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)

        return dt

    except (ValueError, TypeError, OverflowError):

        return None


def format_datetime(value):

    dt = parse_datetime(value)

    if dt is None:
        return None

    return dt.astimezone(TIMEZONE)


# ============================================================
# 5. DURATION CALCULATION
# ============================================================

def calculate_duration(start, end):

    start_dt = parse_datetime(start)
    end_dt = parse_datetime(end)

    if start_dt is None:
        return "N/A"

    if end_dt is None:
        end_dt = datetime.now(timezone.utc)

    seconds = int(
        (end_dt - start_dt).total_seconds()
    )

    if seconds < 0:
        return "Invalid timestamp"

    hours, remainder = divmod(seconds, 3600)
    minutes, seconds = divmod(remainder, 60)

    return f"{hours}h {minutes}m {seconds}s"


# ============================================================
# 6. EDGE BROWSER MANAGER
# ============================================================

class ChromiumBrowserManager:

    def __init__(self):

        self.playwright = None
        self.context = None
        self.page = None

    def start(self):

        LOGGER.info("Launching Chromium...")

        self.playwright = sync_playwright().start()

        self.context = (
            self.playwright.chromium.launch_persistent_context(
                user_data_dir=str(PROFILE_DIR),
                headless=False,
                no_viewport=True,
                args=["--start-maximized"]
            )
        )

        self.page = (
            self.context.pages[0]
            if self.context.pages
            else self.context.new_page()
        )

        return self.page

    def stop(self):

        LOGGER.info("Closing Chromium...")

        if self.context:
            self.context.close()

        if self.playwright:
            self.playwright.stop()
# Backward compatibility for existing FastAPI endpoints
EdgeBrowserManager = ChromiumBrowserManager

# ============================================================
# 7. SAP ACCENTURE SSO AUTHENTICATION
# ============================================================

class SAPAuthentication:

    def __init__(self, browser):

        self.browser = browser

    def _verify_api_session(self):

        """Return True only when the SAP monitoring API returns JSON."""

        try:
            response = self.browser.context.request.get(
                API_URL,
                params={"$top": "1", "$format": "json"},
                headers={"Accept": "application/json"},
                timeout=60000
            )

            content_type = response.headers.get("content-type", "")

            LOGGER.info(
                "Authentication HTTP status: %s",
                response.status
            )
            LOGGER.info(
                "Authentication content type: %s",
                content_type
            )

            if response.status == 200 and "json" in content_type.lower():
                # Confirm the body is valid JSON, not just a misleading header.
                response.json()
                LOGGER.info("SAP session verified.")
                return True

            LOGGER.warning(
                "SAP API session is not authenticated. "
                "HTTP status=%s, content-type=%s",
                response.status,
                content_type
            )
            return False

        except Exception:
            LOGGER.exception("SAP API session verification failed.")
            return False

    def _click_default_identity_provider(self):

        """Click the Default Identity Provider option when it is shown."""

        LOGGER.info("Checking for Default Identity Provider option...")

        candidates = [
            self.browser.get_by_text(
                "Default Identity Provider",
                exact=False
            ),
            self.browser.locator(
                "a:has-text('Default Identity Provider')"
            ),
            self.browser.locator(
                "button:has-text('Default Identity Provider')"
            )
        ]

        for locator in candidates:

            try:
                if locator.count() > 0 and locator.first.is_visible():
                    locator.first.click(timeout=10000)
                    LOGGER.info(
                        "Default Identity Provider selected."
                    )
                    self.browser.wait_for_load_state(
                        "domcontentloaded",
                        timeout=20000
                    )
                    return True

            except PlaywrightTimeoutError:
                continue
            except Exception as error:
                LOGGER.debug(
                    "Identity Provider candidate did not work: %s",
                    error
                )

        LOGGER.info(
            "Default Identity Provider option was not visible; "
            "continuing with the current page."
        )
        return False

    @staticmethod
    def _first_visible(page, selectors, field_name):

        """Return the first visible locator from a selector list."""

        for selector in selectors:

            locator = page.locator(selector).first

            try:
                locator.wait_for(
                    state="visible",
                    timeout=2500
                )
                LOGGER.info("%s field found.", field_name)
                return locator

            except PlaywrightTimeoutError:
                continue

        return None

    def authenticate(self):

        LOGGER.info("Opening SAP CPI tenant...")

        self.browser.goto(
            CPI_BASE_URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        # If the persistent Chromium profile already has a valid session,
        # avoid unnecessary login steps.
        if self._verify_api_session():
            LOGGER.info("Existing SAP session is already valid.")
            return True

        # Select the SAP identity provider if the selection page appears.
        self._click_default_identity_provider()

        # Load credentials from a local Python file in this project folder.
        # The file is intentionally separate so credentials are not mixed
        # into the monitoring logic. It is plaintext: protect the file and
        # never commit it to source control or share it.
        LOGGER.info("Loading SAP credentials from sap_credentials.py...")

        try:
            from sap_credentials import SAP_USERNAME, SAP_PASSWORD
        except ImportError as error:
            raise RuntimeError(
                "Could not import sap_credentials.py. Create that file in "
                "the same folder as sap_cpi_monitor.py and define "
                "SAP_USERNAME and SAP_PASSWORD."
            ) from error

        username = str(SAP_USERNAME).strip() if SAP_USERNAME else ""
        password = str(SAP_PASSWORD) if SAP_PASSWORD else ""

        if not username or not password or \
                username == "YOUR_SAP_USERNAME" or \
                password == "YOUR_SAP_PASSWORD":
            raise RuntimeError(
                "SAP credentials are missing. Update SAP_USERNAME and "
                "SAP_PASSWORD in sap_credentials.py."
            )

        # SAP Identity Authentication commonly uses j_username/j_password.
        # Fallback selectors cover common username/email/password forms.
        username_field = self._first_visible(
            self.browser,
            [
                "#j_username",
                "input[name='j_username']",
                "input[name='username']",
                "input[type='email']",
                "input[autocomplete='username']"
            ],
            "SAP username"
        )

        if username_field is None:
            raise RuntimeError(
                "Could not locate the SAP username field. "
                f"Current page: {self.browser.url}. "
                "The login page selectors may differ for this tenant."
            )

        password_field = self._first_visible(
            self.browser,
            [
                "#j_password",
                "input[name='j_password']",
                "input[name='password']",
                "input[type='password']",
                "input[autocomplete='current-password']"
            ],
            "SAP password"
        )

        if password_field is None:
            raise RuntimeError(
                "Could not locate the SAP password field. "
                f"Current page: {self.browser.url}."
            )

        LOGGER.info("Filling SAP login form...")
        username_field.fill(username)
        password_field.fill(password)

        # Submit the form using a visible submit control, or Enter as fallback.
        submit_button = self._first_visible(
            self.browser,
            [
                "#logOnFormSubmit",
                "button[type='submit']",
                "input[type='submit']",
                "button:has-text('Log On')",
                "button:has-text('Sign in')",
                "button:has-text('Login')"
            ],
            "Login submit"
        )

        LOGGER.info("Submitting SAP login form...")

        if submit_button is not None:
            submit_button.click(timeout=15000)
        else:
            password_field.press("Enter")

        # Wait for the redirect/session creation to complete.
        try:
            self.browser.wait_for_load_state(
                "domcontentloaded",
                timeout=30000
            )
        except PlaywrightTimeoutError:
            LOGGER.info(
                "Login page did not complete a full navigation; "
                "continuing with API verification."
            )

        self.browser.wait_for_timeout(3000)

        LOGGER.info(
            "Browser URL after login: %s",
            self.browser.url
        )

        # Verify actual access rather than assuming that clicking Login worked.
        if self._verify_api_session():
            LOGGER.info("SAP authentication completed successfully.")
            return True

        LOGGER.error(
            "SAP authentication could not be verified. "
            "Check whether the login form selectors match the page, "
            "whether the credentials are valid, and whether the account "
            "requires an additional security step."
        )

        raise RuntimeError(
            "SAP login was submitted, but the monitoring API still "
            "does not return authenticated JSON."
        )


# ============================================================
# ERROR MESSAGE EXPLANATION
# ============================================================

def explain_error_message(error_message):
    """Provide a cautious, rule-based explanation of common errors.

    This is a best-effort hint, not a definitive root-cause analysis.
    The original SAP error is always preserved separately.
    """

    if not error_message or not str(error_message).strip():
        return (
            "SAP did not provide error details for this message. "
            "Open the message processing log in SAP Monitor and inspect its Logs tab."
        )

    text = str(error_message).strip()
    lower = text.lower()

    rules = [
        (("401", "unauthorized", "authentication failed", "invalid token", "token expired"),
         "The target system or an intermediate service rejected authentication. "
         "Check the credential, OAuth token, token expiry, and authentication configuration."),
        (("403", "forbidden", "access denied", "not authorized", "insufficient privilege"),
         "The request reached the target, but the identity does not have sufficient permission. "
         "Check roles, scopes, API permissions, and resource-level access."),
        (("404", "not found", "no such file", "file not found", "resource not found"),
         "The requested endpoint, resource, file, or business object could not be found. "
         "Check the URL, path, identifier, and whether the resource exists in the target system."),
        (("timeout", "timed out", "read timed out", "connect timed out"),
         "The remote system did not respond within the configured time. "
         "Check target availability, network connectivity, response time, and adapter timeout settings."),
        (("connection refused", "connection reset", "unknownhost", "unknown host", "no route to host"),
         "A network connection to the target could not be established or was interrupted. "
         "Check the hostname, port, firewall, proxy, and target-system availability."),
        (("ssl", "tls", "certificate", "pkix", "handshake_failure"),
         "The secure connection could not be established. "
         "Check certificate validity, trust configuration, certificate chain, and TLS compatibility."),
        (("json parse", "jsonparser", "unexpected character", "not a valid json"),
         "The response or payload could not be parsed as valid JSON. "
         "Check the actual response body, content type, escaping, and expected JSON structure."),
        (("xml", "saxparse", "wstx", "content is not allowed in prolog", "unexpected end of file"),
         "The XML payload is malformed or contains unexpected content. "
         "Check the payload structure, encoding, XML declaration, and whether an HTML/error page was returned instead."),
        (("mapping", "xsl", "xslt", "message mapping"),
         "A transformation or mapping step may have failed. "
         "Check source-field availability, target structure, namespaces, mapping functions, and required values."),
        (("nullpointer", "null pointer", "null object", "cannot invoke", "cannot get property"),
         "The integration flow attempted to use a missing or null value. "
         "Check the payload and headers at the failing step, and add null/empty-value handling where needed."),
        (("duplicate", "already exists", "unique constraint", "duplicate key"),
         "The target may be rejecting a duplicate record or identifier. "
         "Check idempotency, duplicate detection, business keys, and whether the operation should be an update."),
        (("sftp", "ftp", "permission denied", "unable to open file"),
         "A file-transfer operation may have failed. Check the remote path, file permissions, credentials, and server availability."),
    ]

    for keywords, explanation in rules:
        if any(keyword in lower for keyword in keywords):
            return explanation

    first_line = next((line.strip() for line in text.splitlines() if line.strip()), text)
    if len(first_line) > 350:
        first_line = first_line[:347] + "..."

    return (
        "SAP reported an error, but its text does not match a known pattern. "
        "Review the original exception and the failing step in the SAP message log. "
        f"Initial error detail: {first_line}"
    )


# ============================================================
# 8. SAP CPI MONITORING API
# ============================================================

class CPIMonitoring:

    def __init__(self, browser_context):

        self.context = browser_context

    @staticmethod
    def _clean_error_payload(raw_text):
        """Convert ErrorInformation/$value XML or text into readable text."""

        if not raw_text:
            return ""

        raw_text = html.unescape(str(raw_text)).strip()

        if not raw_text:
            return ""

        # SAP may return XML for the $value endpoint. Extract its text nodes.
        if raw_text.startswith("<"):
            try:
                root = ET.fromstring(raw_text)
                pieces = [piece.strip() for piece in root.itertext() if piece.strip()]
                if pieces:
                    return "\n".join(pieces).strip()
            except ET.ParseError:
                # Preserve the response if it is not well-formed XML.
                pass

        # If a JSON response is returned, extract common text fields.
        try:
            parsed = json.loads(raw_text)
            if isinstance(parsed, dict):
                for key in ("ErrorMessage", "Message", "message", "ErrorText", "value"):
                    value = parsed.get(key)
                    if value:
                        return str(value).strip()
                return json.dumps(parsed, ensure_ascii=False)
        except (ValueError, TypeError):
            pass

        return raw_text

    def get_error_information(self, message_guid):
        """Fetch detailed error text for one MPL using its MessageGuid."""

        if not message_guid:
            return "Error details unavailable: MessageGuid is missing."

        # The ErrorInformation navigation resource is retrieved separately.
        # $value returns the underlying error content as text/XML.
        error_url = (
            f"{CPI_BASE_URL}/api/v1/MessageProcessingLogs"
            f"('{message_guid}')/ErrorInformation/$value"
        )

        try:
            response = self.context.request.get(
                error_url,
                headers={"Accept": "text/plain, application/xml, */*"},
                timeout=60000
            )

            if response.status != 200:
                LOGGER.warning(
                    "ErrorInformation request failed for MPL %s: HTTP %s",
                    message_guid,
                    response.status
                )
                return (
                    f"Error details could not be retrieved "
                    f"(HTTP {response.status})."
                )

            error_text = self._clean_error_payload(response.text())
            return error_text or "SAP returned an empty ErrorInformation response."

        except Exception as error:
            LOGGER.warning(
                "Could not retrieve ErrorInformation for MPL %s: %s",
                message_guid,
                error
            )
            return "Error details could not be retrieved due to an API request error."

    @staticmethod
    def odata_datetime(value):

        return value.astimezone(
            timezone.utc
        ).strftime("%Y-%m-%dT%H:%M:%S")

    def get_messages(self, start_time, end_time):

        LOGGER.info("=" * 65)
        LOGGER.info("SAP CPI API DIAGNOSTICS")
        LOGGER.info("=" * 65)

        LOGGER.info("API URL: %s", API_URL)

        LOGGER.info(
            "Start time UTC: %s",
            start_time.isoformat()
        )

        LOGGER.info(
            "End time UTC: %s",
            end_time.isoformat()
        )

        LOGGER.info(
            "Start time IST: %s",
            start_time.astimezone(TIMEZONE)
        )

        LOGGER.info(
            "End time IST: %s",
            end_time.astimezone(TIMEZONE)
        )

        start_filter = self.odata_datetime(start_time)
        end_filter = self.odata_datetime(end_time)

        status_filter = " or ".join(
            f"Status eq '{status}'"
            for status in MONITORED_STATUSES
        )

        date_filter = (
            f"LogStart ge datetime'{start_filter}' "
            f"and LogStart le datetime'{end_filter}'"
        )

        complete_filter = (
            f"({date_filter}) and ({status_filter})"
        )

        LOGGER.info("Statuses: %s", MONITORED_STATUSES)
        LOGGER.info("Date filter: %s", date_filter)
        LOGGER.info("OData filter: %s", complete_filter)

        params = {
            "$filter": complete_filter,
            "$orderby": "LogStart desc",
            "$top": str(PAGE_SIZE),
            "$format": "json"
        }

        LOGGER.info("Request parameters: %s", params)

        messages = []
        next_url = None
        page_number = 1

        while True:

            LOGGER.info("-" * 65)
            LOGGER.info("Fetching page %s", page_number)

            if next_url:

                LOGGER.info("Next URL: %s", next_url)

                response = self.context.request.get(
                    next_url,
                    headers={"Accept": "application/json"},
                    timeout=60000
                )

            else:

                response = self.context.request.get(
                    API_URL,
                    params=params,
                    headers={"Accept": "application/json"},
                    timeout=60000
                )

                LOGGER.info(
                    "Initial request URL: %s",
                    response.url
                )

            content_type = response.headers.get(
                "content-type", ""
            )

            LOGGER.info("HTTP status: %s", response.status)
            LOGGER.info("Content-Type: %s", content_type)

            if response.status != 200:

                LOGGER.error(
                    "API response: %s",
                    response.text()[:2000]
                )

                raise RuntimeError(
                    "CPI monitoring API request failed."
                )

            if "json" not in content_type.lower():

                LOGGER.error(
                    "Unexpected response: %s",
                    response.text()[:1500]
                )

                raise RuntimeError(
                    "SAP returned HTML instead of JSON."
                )

            data = response.json()

            result = data.get("d", {})

            page_messages = result.get("results", [])

            LOGGER.info(
                "Records returned by SAP on page %s: %s",
                page_number,
                len(page_messages)
            )

            if page_messages:

                LOGGER.info(
                    "First returned record fields: %s",
                    list(page_messages[0].keys())
                )

                LOGGER.info(
                    "First returned record status: %s",
                    page_messages[0].get("Status")
                )

                LOGGER.info(
                    "First returned record interface: %s",
                    page_messages[0].get("IntegrationFlowName")
                )

                LOGGER.info(
                    "First returned record LogStart: %s",
                    page_messages[0].get("LogStart")
                )

            else:

                LOGGER.warning(
                    "SAP returned an empty results array."
                )

                LOGGER.info(
                    "Response structure keys: %s",
                    list(data.keys())
                )

            messages.extend(page_messages)

            LOGGER.info(
                "Total records accumulated: %s",
                len(messages)
            )

            next_link = result.get("__next")

            if not next_link:
                LOGGER.info("No additional pages found.")
                break

            next_url = urljoin(
                CPI_BASE_URL,
                next_link
            )

            page_number += 1

        LOGGER.info("=" * 65)
        LOGGER.info(
            "FINAL TOTAL RECORDS: %s",
            len(messages)
        )
        LOGGER.info("=" * 65)

        # Fetch detailed ErrorInformation only for FAILED messages.
        # SAP exposes this as a separate navigation resource, not reliably
        # as an inline field in the MessageProcessingLogs response.
        failed_messages = [
            message for message in messages
            if str(message.get("Status", "")).upper() == "FAILED"
        ]

        LOGGER.info(
            "Fetching ErrorInformation for %s failed messages...",
            len(failed_messages)
        )

        for index, message in enumerate(failed_messages, start=1):
            message_guid = message.get("MessageGuid")
            error_text = self.get_error_information(message_guid)

            message["ErrorMessage"] = error_text
            message["ErrorExplanation"] = explain_error_message(error_text)

            LOGGER.info(
                "Retrieved error detail %s/%s for interface %s",
                index,
                len(failed_messages),
                message.get("IntegrationFlowName", "UNKNOWN_INTERFACE")
            )

        LOGGER.info(
            "Error details enrichment completed for %s failed messages.",
            len(failed_messages)
        )

        return {
            "d": {
                "results": messages
            }
        }


# ============================================================
# 9. EXCEL REPORT GENERATOR
# ============================================================

def generate_excel_report(
    data,
    interval_label,
    start_time,
    end_time
):

    messages = data.get("d", {}).get("results", [])

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    interfaces = defaultdict(list)

    for message in messages:

        interface = message.get(
            "IntegrationFlowName",
            "UNKNOWN_INTERFACE"
        )

        interfaces[interface].append(message)

    counts = Counter(
        message.get("Status", "UNKNOWN")
        for message in messages
    )

    failed = counts.get("FAILED", 0)
    completed = counts.get("COMPLETED", 0)
    processing = counts.get("PROCESSING", 0)

    wb = Workbook()

    ws_summary = wb.active
    ws_summary.title = "Overall Summary"

    ws_interfaces = wb.create_sheet("Interface Summary")
    ws_details = wb.create_sheet("Message Details")

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True,
        size=11
    )

    title_font = Font(
        bold=True,
        size=16,
        color="1F1F1F"
    )

    thin_border = Border(
        bottom=Side(style="thin", color="D9E2F3")
    )

    def style_header(ws):

        for cell in ws[1]:

            cell.fill = header_fill
            cell.font = header_font

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        ws.row_dimensions[1].height = 25

    def auto_width(ws):

        for column in ws.columns:

            max_length = 0

            column_letter = get_column_letter(
                column[0].column
            )

            for cell in column:

                if cell.value is not None:

                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            ws.column_dimensions[column_letter].width = min(
                max(max_length + 3, 15),
                70
            )

    # OVERALL SUMMARY

    ws_summary["A1"] = "SAP CPI MONITORING REPORT"
    ws_summary["A1"].font = title_font

    ws_summary["A3"] = "Monitoring Interval"
    ws_summary["B3"] = interval_label

    ws_summary["A4"] = "Period Start (IST)"
    ws_summary["B4"] = start_time.astimezone(TIMEZONE).replace(
        tzinfo=None
    )

    ws_summary["A5"] = "Period End (IST)"
    ws_summary["B5"] = end_time.astimezone(TIMEZONE).replace(
        tzinfo=None
    )

    ws_summary["B4"].number_format = "dd-mmm-yyyy hh:mm:ss"
    ws_summary["B5"].number_format = "dd-mmm-yyyy hh:mm:ss"

    ws_summary["A7"] = "OVERALL STATUS SUMMARY"
    ws_summary["A7"].font = Font(bold=True, size=12)

    ws_summary.append([])
    ws_summary.append(["Metric", "Count"])

    summary_rows = [
        ["Total Messages", len(messages)],
        ["Total Interfaces", len(interfaces)],
        ["FAILED", failed],
        ["COMPLETED", completed],
        ["PROCESSING", processing]
    ]

    for row in summary_rows:
        ws_summary.append(row)

    for cell in ws_summary[9]:
        cell.fill = header_fill
        cell.font = header_font

    for row in ws_summary.iter_rows(
        min_row=10,
        max_row=14,
        min_col=1,
        max_col=2
    ):

        for cell in row:
            cell.border = thin_border

    ws_summary.freeze_panes = "A10"

    # INTERFACE SUMMARY

    ws_interfaces.append([
        "Interface Name",
        "Total Messages",
        "FAILED",
        "COMPLETED",
        "PROCESSING"
    ])

    for interface in sorted(interfaces):

        records = interfaces[interface]

        status_counts = Counter(
            message.get("Status", "UNKNOWN")
            for message in records
        )

        ws_interfaces.append([
            interface,
            len(records),
            status_counts.get("FAILED", 0),
            status_counts.get("COMPLETED", 0),
            status_counts.get("PROCESSING", 0)
        ])

    style_header(ws_interfaces)
    ws_interfaces.freeze_panes = "A2"
    ws_interfaces.auto_filter.ref = ws_interfaces.dimensions

    # MESSAGE DETAILS

    ws_details.append([
        "Interface Name",
        "Status",
        "Start Time (IST)",
        "End Time (IST)",
        "Duration",
        "Sender",
        "Receiver",
        "Error Message",
        "Error Explanation"
    ])

    for message in messages:

        start = message.get("LogStart")
        end = message.get("LogEnd")

        start_dt = format_datetime(start)
        end_dt = format_datetime(end)

        ws_details.append([
            message.get("IntegrationFlowName", "UNKNOWN_INTERFACE"),
            message.get("Status", "UNKNOWN"),
            start_dt.replace(tzinfo=None) if start_dt else None,
            end_dt.replace(tzinfo=None) if end_dt else None,
            calculate_duration(start, end),
            message.get("Sender", "N/A"),
            message.get("Receiver", "N/A"),
            message.get("ErrorMessage", ""),
            message.get("ErrorExplanation", "")
        ])

        row_number = ws_details.max_row

        ws_details.cell(
            row=row_number,
            column=3
        ).number_format = "dd-mmm-yyyy hh:mm:ss"

        ws_details.cell(
            row=row_number,
            column=4
        ).number_format = "dd-mmm-yyyy hh:mm:ss"

    style_header(ws_details)
    ws_details.freeze_panes = "A2"
    ws_details.auto_filter.ref = ws_details.dimensions

    # Error text can be long; wrap it for readability in Excel.
    for row in ws_details.iter_rows(min_row=2, min_col=8, max_col=9):
        for cell in row:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

    status_colors = {
        "FAILED": "F4CCCC",
        "COMPLETED": "D9EAD3",
        "PROCESSING": "FFF2CC"
    }

    for row in range(2, ws_details.max_row + 1):

        status_cell = ws_details.cell(row=row, column=2)

        color = status_colors.get(status_cell.value)

        if color:

            status_cell.fill = PatternFill(
                fill_type="solid",
                fgColor=color
            )

    for ws, table_name in [
        (ws_interfaces, "InterfaceSummary"),
        (ws_details, "MessageDetails")
    ]:

        if ws.max_row >= 2:

            table = Table(
                displayName=table_name,
                ref=ws.dimensions
            )

            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )

            ws.add_table(table)

    for ws in wb.worksheets:
        auto_width(ws)

    filename = (
        "SAP_CPI_Monitoring_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".xlsx"
    )

    output_path = OUTPUT_DIR / filename

    wb.save(output_path)

    LOGGER.info("Excel report saved: %s", output_path)
    LOGGER.info("Total Messages: %s", len(messages))
    LOGGER.info("Total Interfaces: %s", len(interfaces))
    LOGGER.info("FAILED: %s", failed)
    LOGGER.info("COMPLETED: %s", completed)
    LOGGER.info("PROCESSING: %s", processing)

    return output_path


# ============================================================
# 10. ORIGINAL STANDALONE EXECUTION
# ============================================================

def main():

    browser_manager = ChromiumBrowserManager()

    try:

        interval_label, start_time, end_time = select_time_interval()

        page = browser_manager.start()

        authentication = SAPAuthentication(page)
        authentication.authenticate()

        monitoring = CPIMonitoring(browser_manager.context)

        data = monitoring.get_messages(
            start_time,
            end_time
        )

        output_file = generate_excel_report(
            data,
            interval_label,
            start_time,
            end_time
        )

        print("\nMonitoring completed successfully.")
        print("Excel report:", output_file)

        input("\nPress ENTER to close Chromium...")

    except Exception as error:

        LOGGER.exception("Execution failed: %s", error)
        input("Press ENTER to exit...")

    finally:

        browser_manager.stop()


if __name__ == "__main__":
    main()
