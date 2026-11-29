
import logging
import threading
from collections import Counter, defaultdict
from datetime import datetime, timezone, timedelta
from typing import Literal

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

import sap_cpi_monitor2 as monitor


# ==================================================
# LOGGING
# ==================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

LOGGER = logging.getLogger("CPI_API")

# Prevent concurrent requests from sharing the persistent Edge profile.
MONITOR_LOCK = threading.Lock()



# ==================================================
# FASTAPI APPLICATION
# ==================================================

app = FastAPI(
    title="SAP CPI Monitoring API",
    description=(
        "Monitor SAP CPI message processing logs, summarize statuses, "
        "retrieve failed-message error details, and generate Excel reports."
    ),
    version="1.2.0"
)


# ==================================================
# REQUEST MODEL
# ==================================================

class MonitoringRequest(BaseModel):

    period: Literal["1h", "24h", "7d", "30d"]

    statuses: list[
        Literal["FAILED", "COMPLETED", "PROCESSING"]
    ] = Field(
        default_factory=lambda: [
            "FAILED",
            "COMPLETED",
            "PROCESSING"
        ]
    )

    interface_name: str | None = None

    generate_excel: bool = True


# ==================================================
# TIME INTERVAL
# ==================================================

def calculate_interval(period):

    intervals = {
        "1h": ("Past Hour", timedelta(hours=1)),
        "24h": ("Past 24 Hours", timedelta(hours=24)),
        "7d": ("Past Week", timedelta(days=7)),
        "30d": ("Past Month (30 Days)", timedelta(days=30))
    }

    label, duration = intervals[period]

    end_time = datetime.now(timezone.utc)
    start_time = end_time - duration

    return label, start_time, end_time


# ==================================================
# HEALTH CHECK
# ==================================================

@app.get("/")
def health_check():

    return {
        "status": "running",
        "service": "SAP CPI Monitoring API"
    }


# ==================================================
# ERROR DETAIL ENRICHMENT
# ==================================================

def enrich_failed_messages(messages, monitoring):

    failed_messages = [
        message
        for message in messages
        if str(message.get("Status", "")).upper() == "FAILED"
    ]

    LOGGER.info("=" * 65)
    LOGGER.info("FAILED MESSAGE ERROR ENRICHMENT")
    LOGGER.info("Failed messages identified: %s", len(failed_messages))
    LOGGER.info("=" * 65)

    successful_details = 0
    unavailable_details = 0

    for index, message in enumerate(failed_messages, start=1):

        message_guid = message.get("MessageGuid")

        existing_error = str(
            message.get("ErrorMessage") or ""
        ).strip()

        # Avoid fetching details again if they were already retrieved.
        if (
            existing_error
            and not existing_error.startswith("Error details could not")
            and not existing_error.startswith("Error details unavailable")
            and existing_error != "SAP returned an empty ErrorInformation response."
        ):

            LOGGER.info(
                "[%s/%s] Error details already present for GUID: %s",
                index,
                len(failed_messages),
                message_guid
            )

            successful_details += 1

        else:

            LOGGER.info(
                "[%s/%s] Fetching error details for GUID: %s",
                index,
                len(failed_messages),
                message_guid
            )

            try:

                if not message_guid:
                    error_text = "Error details unavailable: MessageGuid is missing."

                else:
                    error_text = monitoring.get_error_information(
                        message_guid
                    )

                message["ErrorMessage"] = (
                    str(error_text).strip()
                    if error_text
                    else "SAP returned an empty ErrorInformation response."
                )

                if (
                    message["ErrorMessage"].startswith(
                        "Error details could not"
                    )
                    or message["ErrorMessage"].startswith(
                        "Error details unavailable"
                    )
                    or message["ErrorMessage"] ==
                    "SAP returned an empty ErrorInformation response."
                ):
                    unavailable_details += 1

                else:
                    successful_details += 1

            except Exception:

                LOGGER.exception(
                    "Error retrieving SAP error information for GUID: %s",
                    message_guid
                )

                message["ErrorMessage"] = (
                    "Error details could not be retrieved. "
                    "Check the SAP ErrorInformation API response."
                )

                unavailable_details += 1

        # Generate explanation from the original error text.
        original_error = message.get("ErrorMessage", "")

        try:

            message["ErrorExplanation"] = (
                monitor.explain_error_message(original_error)
            )

        except Exception:

            LOGGER.exception(
                "Could not generate error explanation for GUID: %s",
                message_guid
            )

            message["ErrorExplanation"] = (
                "Review the original SAP exception in the message processing log."
            )

        LOGGER.info(
            "GUID: %s | Error available: %s",
            message_guid,
            bool(original_error)
        )

    LOGGER.info("=" * 65)
    LOGGER.info("ERROR ENRICHMENT SUMMARY")
    LOGGER.info("Total failed messages: %s", len(failed_messages))
    LOGGER.info("Details available: %s", successful_details)
    LOGGER.info("Details unavailable: %s", unavailable_details)
    LOGGER.info("=" * 65)

    return failed_messages


# ==================================================
# MONITORING ENDPOINT
# ==================================================

@app.post("/monitor")
def monitor_cpi(request: MonitoringRequest):

    if not MONITOR_LOCK.acquire(blocking=False):
        raise HTTPException(
            status_code=409,
            detail="A SAP CPI monitoring request is already running. Try again when it finishes."
        )

    browser_manager = None

    try:

        LOGGER.info("=" * 65)
        LOGGER.info("SAP CPI MONITORING REQUEST")
        LOGGER.info("=" * 65)

        LOGGER.info("Period: %s", request.period)
        LOGGER.info("Statuses: %s", request.statuses)
        LOGGER.info("Interface: %s", request.interface_name)
        LOGGER.info("Generate Excel: %s", request.generate_excel)

        label, start_time, end_time = calculate_interval(
            request.period
        )

        LOGGER.info("Selected interval: %s", label)
        LOGGER.info("Start UTC: %s", start_time.isoformat())
        LOGGER.info("End UTC: %s", end_time.isoformat())

        LOGGER.info(
            "Start IST: %s",
            start_time.astimezone(monitor.TIMEZONE).isoformat()
        )

        LOGGER.info(
            "End IST: %s",
            end_time.astimezone(monitor.TIMEZONE).isoformat()
        )

        # --------------------------------------------------
        # START EDGE
        # --------------------------------------------------

        LOGGER.info("Starting Microsoft Edge...")

        browser_manager = monitor.EdgeBrowserManager()
        browser_manager.start()

        # --------------------------------------------------
        # SAP AUTHENTICATION
        # --------------------------------------------------

        LOGGER.info("Starting SAP authentication...")

        authentication = monitor.SAPAuthentication(
            browser_manager.page
        )

        authentication.authenticate()

        LOGGER.info("SAP authentication successful.")

        # --------------------------------------------------
        # FETCH SAP MESSAGES
        # --------------------------------------------------

        monitor.MONITORED_STATUSES = request.statuses

        monitoring = monitor.CPIMonitoring(
            browser_manager.context
        )

        LOGGER.info("Fetching SAP CPI messages...")

        data = monitoring.get_messages(
            start_time,
            end_time
        )

        messages = data.get("d", {}).get("results", [])

        LOGGER.info(
            "Messages received from SAP: %s",
            len(messages)
        )

        # --------------------------------------------------
        # NORMALIZE INTERFACE FILTER
        # --------------------------------------------------

        raw_interface = request.interface_name

        interface_name = None

        if raw_interface is not None:

            cleaned = str(raw_interface).strip()

            if cleaned.lower() not in (
                "",
                "null",
                "none",
                "string"
            ):
                interface_name = cleaned

        if interface_name:

            messages = [
                message
                for message in messages
                if str(
                    message.get("IntegrationFlowName", "")
                ).strip().lower() == interface_name.lower()
            ]

            LOGGER.info(
                "Messages after interface filtering: %s",
                len(messages)
            )

        # --------------------------------------------------
        # MESSAGE STATUS COUNTS
        # --------------------------------------------------

        status_counts = Counter(
            str(message.get("Status", "UNKNOWN")).upper()
            for message in messages
        )

        failed = status_counts.get("FAILED", 0)
        completed = status_counts.get("COMPLETED", 0)
        processing = status_counts.get("PROCESSING", 0)

        LOGGER.info("=" * 65)
        LOGGER.info("MESSAGE SUMMARY")
        LOGGER.info("Total messages: %s", len(messages))
        LOGGER.info("Failed: %s", failed)
        LOGGER.info("Completed: %s", completed)
        LOGGER.info("Processing: %s", processing)
        LOGGER.info("=" * 65)

        # --------------------------------------------------
        # INTERFACE-WISE SUMMARY
        # --------------------------------------------------

        interfaces = {}

        for message in messages:

            name = (
                message.get("IntegrationFlowName")
                or "UNKNOWN_INTERFACE"
            )

            if name not in interfaces:

                interfaces[name] = {
                    "total": 0,
                    "failed": 0,
                    "completed": 0,
                    "processing": 0
                }

            interfaces[name]["total"] += 1

            status = str(
                message.get("Status", "")
            ).lower()

            if status in interfaces[name]:
                interfaces[name][status] += 1

        LOGGER.info(
            "Total interfaces: %s",
            len(interfaces)
        )

        # --------------------------------------------------
        # FETCH MISSING FAILED MESSAGE ERROR DETAILS
        # --------------------------------------------------

        failed_messages = enrich_failed_messages(
            messages,
            monitoring
        )

        # --------------------------------------------------
        # GROUP FAILED MESSAGES BY INTERFACE
        # --------------------------------------------------

        failed_by_interface = defaultdict(list)

        for message in failed_messages:

            interface = (
                message.get("IntegrationFlowName")
                or "UNKNOWN_INTERFACE"
            )

            start_datetime = monitor.format_datetime(
                message.get("LogStart")
            )

            failed_by_interface[interface].append({

                "message_guid": message.get("MessageGuid"),

                "start_time_ist": (
                    start_datetime.isoformat()
                    if start_datetime
                    else None
                ),

                "sender": message.get("Sender"),

                "receiver": message.get("Receiver"),

                "error_message": message.get(
                    "ErrorMessage",
                    "Error details unavailable."
                ),

                "error_explanation": message.get(
                    "ErrorExplanation",
                    "Review the original SAP exception."
                )
            })

        failed_interfaces = []

        for name, failures in sorted(
            failed_by_interface.items()
        ):

            failed_interfaces.append({

                "interface_name": name,

                "failure_count": len(failures),

                "failures": failures

            })

        # --------------------------------------------------
        # EXCEL REPORT
        # --------------------------------------------------

        report_path = None

        if request.generate_excel:

            LOGGER.info("Generating Excel report...")

            report_path = monitor.generate_excel_report(
                {"d": {"results": messages}},
                label,
                start_time,
                end_time
            )

            LOGGER.info(
                "Excel report generated: %s",
                report_path
            )

        # --------------------------------------------------
        # FINAL API RESPONSE
        # --------------------------------------------------

        response = {

            "status": "success",

            "period": label,

            "start_time_utc": start_time.isoformat(),

            "end_time_utc": end_time.isoformat(),

            "start_time_ist": (
                start_time.astimezone(
                    monitor.TIMEZONE
                ).isoformat()
            ),

            "end_time_ist": (
                end_time.astimezone(
                    monitor.TIMEZONE
                ).isoformat()
            ),

            "total_messages": len(messages),

            "failed": failed,

            "completed": completed,

            "processing": processing,

            "total_interfaces": len(interfaces),

            "interfaces": interfaces,

            "failed_interface_count": len(failed_interfaces),

            "failed_interfaces": failed_interfaces,

            "excel_report_path": (
                str(report_path)
                if report_path
                else None
            )
        }

        LOGGER.info("=" * 65)
        LOGGER.info("MONITORING REQUEST COMPLETED")
        LOGGER.info("Total messages: %s", len(messages))
        LOGGER.info("Failed: %s", failed)
        LOGGER.info("Completed: %s", completed)
        LOGGER.info("Processing: %s", processing)
        LOGGER.info(
            "Failed interfaces: %s",
            len(failed_interfaces)
        )
        LOGGER.info("=" * 65)

        return response

    except Exception as error:

        LOGGER.exception(
            "SAP CPI monitoring request failed"
        )

        raise HTTPException(
            status_code=500,
            detail=str(error)
        )

    finally:

        if browser_manager:

            try:

                browser_manager.stop()

            except Exception:

                LOGGER.exception(
                    "Error while closing Microsoft Edge"
                )

        MONITOR_LOCK.release()
