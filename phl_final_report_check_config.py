"""菲律宾 CIC 最终上报 Excel 校验配置。"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Sequence


PROVIDER_CODE = "PF019920"
DEFAULT_SHEET_NAME = "DATA"
RECORD_TYPES = {"HD", "ID", "CI", "FT"}
UNUSED_EMPTY_SECTION_MARKERS = {"CC", "CS", "NE", "SL"}


REQUIRED_HEADERS: dict[str, Sequence[str]] = {
    "HD": (
        "Record Type",
        "Provider Code",
        "File Reference Date",
        "Version",
        "Submission Type",
    ),
    "ID": (
        "Record Type",
        "Provider Code",
        "Subject Reference Date",
        "Provider Subject No",
        "Title",
        "First Name",
        "Last Name",
        "Gender",
        "Date of Birth",
        "Country of Birth (Code)",
        "Nationality",
        "Resident",
        "Civil Status",
        "Address 1: Address Type",
        "Address 1: FullAddress",
        "Address 2: Address Type",
        "Address 2: FullAddress",
        "Identification 1: Type",
        "Identification 1: Number",
        "ID 1: Type",
        "ID 1: Number",
        "Contact 1: Type",
        "Contact 1: Value",
    ),
    "CI": (
        "Record Type",
        "Provider Code",
        "Contract Reference Date",
        "Provider Subject No",
        "Role",
        "Provider Contract No",
        "Contract Type",
        "Contract Phase",
        "Currency",
        "Original Currency",
        "Contract Start Date",
        "Contract Request Date",
        "Contract End Planned Date",
        "Contract End Actual Date",
        "Last Payment Date",
        "Financed Amount",
        "Installments Number",
        "Transaction Type / Sub-facility",
        "Payment Periodicity",
        "Payment Method",
        "Monthly Payment Amount",
        "First Payment Date",
        "Last payment amount",
        "Outstanding Payments Number",
        "Outstanding Balance",
        "Overdue Payments Number",
        "Overdue Payments Amount",
        "Overdue Days",
    ),
    "FT": (
        "Record Type",
        "Provider Code",
        "File Reference Date",
        "No. of records",
    ),
}


@dataclass(frozen=True)
class FinalReportCheckConfig:
    """main 入口使用的运行配置。"""

    sheet_name: str = DEFAULT_SHEET_NAME
    report_date: Optional[str] = None
    failures_csv: Optional[Path] = None
    max_samples_per_rule: int = 200
    show_samples: int = 5
