
import logging
import re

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

PROFILE_DIR = Path("./sap_edge_profile").resolve()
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

class EdgeBrowserManager:

    def __init__(self):

        self.playwright = None
        self.context = None
        self.page = None

    def start(self):

        LOGGER.info("Launching Microsoft Edge...")

        self.playwright = sync_playwright().start()

        self.context = (
            self.playwright.chromium.launch_persistent_context(
                user_data_dir=str(PROFILE_DIR),
                channel="msedge",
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

        LOGGER.info("Closing Microsoft Edge...")

        if self.context:
            self.context.close()

        if self.playwright:
            self.playwright.stop()


# ============================================================
# 7. SAP ACCENTURE SSO AUTHENTICATION
# ============================================================

class SAPAuthentication:

    def __init__(self, browser):

        self.browser = browser

    def authenticate(self):

        LOGGER.info("Opening SAP CPI tenant...")

        self.browser.goto(
            CPI_BASE_URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        print("\nComplete Accenture SSO login in Edge.")
        print("Select Default Identity Provider and complete MFA.")

        input("\nPress ENTER after successful login: ")

        try:

            self.browser.wait_for_load_state(
                "domcontentloaded",
                timeout=15000
            )

        except PlaywrightTimeoutError:
            pass

        self.browser.goto(
            CPI_BASE_URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        LOGGER.info("Current browser URL: %s", self.browser.url)

        response = self.browser.context.request.get(
            API_URL,
            params={"$top": "1"},
            headers={"Accept": "application/json"},
            timeout=60000
        )

        content_type = response.headers.get(
            "content-type", ""
        )

        LOGGER.info("Authentication HTTP status: %s", response.status)
        LOGGER.info("Authentication content type: %s", content_type)

        if (
            response.status == 200
            and "json" in content_type.lower()
        ):

            LOGGER.info("SAP session verified.")
            return True

        LOGGER.error("Authentication/API verification failed.")
        LOGGER.error("Response: %s", response.text()[:1500])

        raise RuntimeError(
            "SAP monitoring API authentication failed."
        )


# ============================================================
# 8. SAP CPI MONITORING API
# ============================================================

class CPIMonitoring:

    def __init__(self, browser_context):

        self.context = browser_context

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
                45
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
        "Receiver"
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
            message.get("Receiver", "N/A")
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

    browser_manager = EdgeBrowserManager()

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

        input("\nPress ENTER to close Microsoft Edge...")

    except Exception as error:

        LOGGER.exception("Execution failed: %s", error)
        input("Press ENTER to exit...")

    finally:

        browser_manager.stop()


if __name__ == "__main__":
    main()
