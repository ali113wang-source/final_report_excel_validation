"""
菲律宾 CIC 最终上报 Excel 文件校验器。

该脚本面向最终导出的 xlsx 文件，按 DATA sheet 中的 HD / ID / CI / FT
分段做文件级校验。它不依赖数据库，适合先快速发现最终上报文件中的格式、
字典、固定值、重复、跨段关联和基础逻辑问题。

示例：
    python test_case/biz_compliance/phl/phl_final_report_excel_validator.py \
        /path/to/ph_supervision-prod_2026_ph-ci-2026-06-30.xlsx \
        --failures-csv /tmp/phl_final_report_failures.csv
"""
from __future__ import annotations

import argparse
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import openpyxl

try:
    from . import phl_final_report_check_module1_2_5 as module1_2_5
    from . import phl_final_report_check_common as common
    from . import phl_final_report_check_module3_id as module3_id
    from . import phl_final_report_check_module4_ci as module4_ci
    from . import phl_final_report_check_module6_output as module6_output
except ImportError:
    import phl_final_report_check_module1_2_5 as module1_2_5
    import phl_final_report_check_common as common
    import phl_final_report_check_module3_id as module3_id
    import phl_final_report_check_module4_ci as module4_ci
    import phl_final_report_check_module6_output as module6_output


PROVIDER_CODE = "PF019920"
DEFAULT_SHEET_NAME = "DATA"
RECORD_TYPES = {"HD", "ID", "CI", "FT"}
UNUSED_EMPTY_SECTION_MARKERS = {"CC", "CS", "NE", "SL"}

TITLE_BY_GENDER = {"M": "10", "F": "11"}
TITLE_DOMAIN = {str(value) for value in range(10, 21)}
GENDER_DOMAIN = {"M", "F"}
YES_NO_DOMAIN = {"0", "1"}
CIVIL_STATUS_DOMAIN = {"1", "2", "3", "4"}
ADDRESS_TYPE_DOMAIN = {"MI", "AI"}
IDENTIFICATION_TYPE_DOMAIN = {str(value) for value in range(10, 20)}
ID_TYPE_DOMAIN = {str(value) for value in range(10, 40)}
CONTACT_TYPE_DOMAIN = {"3"}

ROLE_DOMAIN = {"B", "C", "G"}
CONTRACT_PHASE_DOMAIN = {"AC", "CA", "CL", "RF", "RN", "RQ"}
ACTIVE_CONTRACT_PHASE_DOMAIN = {"AC", "CA", "CL"}
CONTRACT_TYPE_DOMAIN = {
    "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20",
    "21", "22", "23", "24", "25", "26", "27", "28", "29", "60",
}
TRANSACTION_TYPE_DOMAIN = {
    "NA", "AL", "BD", "CAD", "CAF", "DB", "LCF", "LCD", "EBP", "EPC",
    "FBP", "IB", "LCC", "CLD", "CLF", "BUL", "ML", "MM", "STT", "QL",
    "SG", "SBD", "SBF", "SLD", "SLF", "TRD", "TRF", "ULD", "ULF", "PCC",
    "SCC", "CCC", "LI", "NLI", "VUL", "TI", "DL",
}
PAYMENT_PERIODICITY_DOMAIN = {"D", "W", "F", "M", "B", "Q", "T", "C", "S", "Y", "I", "P"}
PAYMENT_METHOD_DOMAIN = {"CAD", "BAR", "DIR", "ADD", "CCR", "CHQ", "CAS", "OTH"}
OVERDUE_DAYS_DOMAIN = {"N", "0", "1", "2", "3", "4", "5", "6"}
CURRENCY_DOMAIN = {"PHP"}

REQUIRED_HEADERS: Dict[str, Sequence[str]] = {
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


@dataclass
class Failure:
    rule: str
    row_number: int
    record_type: str
    field: str
    key: str
    provider_subject_no: str
    provider_contract_no: str
    contract_phase: str
    outstanding_balance: str
    overdue_payments_amount: str
    actual: str
    expected: str
    message: str


@dataclass
class NumericStats:
    count: int = 0
    total: Decimal = Decimal("0")
    min_value: Optional[Decimal] = None
    max_value: Optional[Decimal] = None

    def add(self, value: Optional[Decimal]) -> None:
        if value is None:
            return
        self.count += 1
        self.total += value
        if self.min_value is None or value < self.min_value:
            self.min_value = value
        if self.max_value is None or value > self.max_value:
            self.max_value = value

    @property
    def average(self) -> Optional[Decimal]:
        if self.count == 0:
            return None
        return self.total / Decimal(self.count)


@dataclass
class RowContext:
    row_number: int
    record_type: str
    values: Sequence[Any]
    header_index: Dict[str, int]

    def raw(self, field_name: str) -> Any:
        idx = self.header_index.get(field_name)
        if idx is None or idx >= len(self.values):
            return None
        return self.values[idx]

    def text(self, field_name: str) -> str:
        return cell_text(self.raw(field_name))

    def clean(self, field_name: str) -> str:
        return self.text(field_name).strip()

    def key(self) -> str:
        if self.record_type == "ID":
            return self.clean("Provider Subject No")
        if self.record_type == "CI":
            return self.clean("Provider Contract No") or self.clean("Provider Subject No")
        if self.record_type in {"HD", "FT"}:
            return self.clean("File Reference Date")
        return ""


class FailureCollector:
    def __init__(self, max_samples_per_rule: int = 200) -> None:
        self.max_samples_per_rule = max_samples_per_rule
        self.counts: Dict[str, int] = defaultdict(int)
        self.samples: List[Failure] = []
        self._sample_counts: Dict[str, int] = defaultdict(int)

    @property
    def total_failures(self) -> int:
        return sum(self.counts.values())

    def add(
        self,
        rule: str,
        row_number: int,
        record_type: str,
        field: str,
        key: str,
        actual: Any,
        expected: Any,
        message: str,
        provider_subject_no: Any = "",
        provider_contract_no: Any = "",
        contract_phase: Any = "",
        outstanding_balance: Any = "",
        overdue_payments_amount: Any = "",
    ) -> None:
        self.counts[rule] += 1
        if self.max_samples_per_rule == 0 or self._sample_counts[rule] < self.max_samples_per_rule:
            self.samples.append(
                Failure(
                    rule=rule,
                    row_number=row_number,
                    record_type=record_type,
                    field=field,
                    key=key,
                    provider_subject_no=cell_text(provider_subject_no),
                    provider_contract_no=cell_text(provider_contract_no),
                    contract_phase=cell_text(contract_phase),
                    outstanding_balance=cell_text(outstanding_balance),
                    overdue_payments_amount=cell_text(overdue_payments_amount),
                    actual=cell_text(actual),
                    expected=cell_text(expected),
                    message=message,
                )
            )
            self._sample_counts[rule] += 1

    def write_csv(self, output_path: Path) -> None:
        module6_output.write_failures_csv(self.samples, output_path)


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d%m%Y")
    if isinstance(value, date):
        return value.strftime("%d%m%Y")
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    return str(value)


def date_candidate_text(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%d%m%Y")
    if isinstance(value, date):
        return value.strftime("%d%m%Y")
    text = cell_text(value).strip()
    if isinstance(value, (int, float)) and text.isdigit() and len(text) < 8:
        return text.zfill(8)
    return text


def parse_report_date(value: str) -> Tuple[str, Optional[date]]:
    text = value.strip()
    for fmt in ("%Y-%m-%d", "%d%m%Y"):
        try:
            parsed = datetime.strptime(text, fmt).date()
            return parsed.strftime("%d%m%Y"), parsed
        except ValueError:
            continue
    raise ValueError("report date must be YYYY-MM-DD or DDMMYYYY")


def parse_ddmmyyyy(value: Any) -> Optional[date]:
    text = date_candidate_text(value)
    if len(text) != 8 or not text.isdigit():
        return None
    try:
        parsed = datetime.strptime(text, "%d%m%Y").date()
    except ValueError:
        return None
    if parsed.strftime("%d%m%Y") != text:
        return None
    return parsed


def parse_decimal(value: Any) -> Optional[Decimal]:
    text = cell_text(value).strip().replace(",", "")
    if text == "":
        return None
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def is_integral(value: Decimal) -> bool:
    return value == value.to_integral_value()


def build_header_index(row: Sequence[Any]) -> Dict[str, int]:
    header_index: Dict[str, int] = {}
    for idx, value in enumerate(row):
        name = cell_text(value).strip()
        if name and name not in header_index:
            header_index[name] = idx
    return header_index


def infer_header_type(header_index: Dict[str, int]) -> Optional[str]:
    if {"File Reference Date", "Submission Type"}.issubset(header_index):
        return "HD"
    if {"Subject Reference Date", "Identification 1: Type", "Contact 1: Value"}.issubset(header_index):
        return "ID"
    if {"Contract Reference Date", "Financed Amount", "Installments Number"}.issubset(header_index):
        return "CI"
    if {"File Reference Date", "No. of records"}.issubset(header_index):
        return "FT"
    return None


class PhlFinalReportExcelValidator:
    PROVIDER_CODE = PROVIDER_CODE
    TITLE_BY_GENDER = TITLE_BY_GENDER
    TITLE_DOMAIN = TITLE_DOMAIN
    GENDER_DOMAIN = GENDER_DOMAIN
    CIVIL_STATUS_DOMAIN = CIVIL_STATUS_DOMAIN
    IDENTIFICATION_TYPE_DOMAIN = IDENTIFICATION_TYPE_DOMAIN
    ID_TYPE_DOMAIN = ID_TYPE_DOMAIN
    ACTIVE_CONTRACT_PHASE_DOMAIN = ACTIVE_CONTRACT_PHASE_DOMAIN
    CURRENCY_DOMAIN = CURRENCY_DOMAIN
    OVERDUE_DAYS_DOMAIN = OVERDUE_DAYS_DOMAIN
    parse_decimal = staticmethod(parse_decimal)
    is_integral = staticmethod(is_integral)
    date_candidate_text = staticmethod(date_candidate_text)

    def __init__(
        self,
        sheet_name: str = DEFAULT_SHEET_NAME,
        expected_report_date_text: Optional[str] = None,
        expected_report_date: Optional[date] = None,
        max_samples_per_rule: int = 200,
    ) -> None:
        self.sheet_name = sheet_name
        self.expected_report_date_text = expected_report_date_text
        self.expected_report_date = expected_report_date
        self.failures = FailureCollector(max_samples_per_rule=max_samples_per_rule)
        self.counts: Dict[str, int] = defaultdict(int)
        self.header_seen: Dict[str, int] = {}
        self.id_subject_rows: Dict[str, int] = {}
        self.id_identification_rows: Dict[Tuple[str, str], Tuple[int, str]] = {}
        self.id_id_rows: Dict[Tuple[str, str], Tuple[int, str]] = {}
        self.ci_contract_rows: Dict[str, int] = {}
        self.failure_record_type_counts: Dict[str, int] = defaultdict(int)
        self.id_failed_subjects: set[str] = set()
        self.ci_failed_contracts: set[str] = set()
        self.ci_phase_counts: Dict[str, int] = defaultdict(int)
        self.ci_numeric_stats: Dict[str, NumericStats] = {
            "Financed Amount": NumericStats(),
            "Installments Number": NumericStats(),
            "Monthly Payment Amount": NumericStats(),
            "Outstanding Balance": NumericStats(),
            "Overdue Payments Amount": NumericStats(),
        }
        self.current_header_index: Dict[str, int] = {}

    def add_failure(
        self,
        rule: str,
        ctx: Optional[RowContext],
        field: str,
        actual: Any,
        expected: Any,
        message: str,
        row_number: int = 0,
        record_type: str = "",
        key: str = "",
    ) -> None:
        record_type_value = ctx.record_type if ctx else record_type
        key_value = ctx.key() if ctx else key
        provider_subject_no = ctx.clean("Provider Subject No") if ctx else ""
        provider_contract_no = ctx.clean("Provider Contract No") if ctx else ""
        contract_phase = ctx.clean("Contract Phase") if ctx else ""
        outstanding_balance = ctx.clean("Outstanding Balance") if ctx else ""
        overdue_payments_amount = ctx.clean("Overdue Payments Amount") if ctx else ""
        self.failures.add(
            rule=rule,
            row_number=ctx.row_number if ctx else row_number,
            record_type=record_type_value,
            field=field,
            key=key_value,
            actual=actual,
            expected=expected,
            message=message,
            provider_subject_no=provider_subject_no,
            provider_contract_no=provider_contract_no,
            contract_phase=contract_phase,
            outstanding_balance=outstanding_balance,
            overdue_payments_amount=overdue_payments_amount,
        )
        if record_type_value:
            self.failure_record_type_counts[record_type_value] += 1
        if record_type_value == "ID" and key_value:
            self.id_failed_subjects.add(key_value)
        if record_type_value == "CI" and key_value:
            self.ci_failed_contracts.add(key_value)

    def validate(self, excel_path: Path) -> FailureCollector:
        start = time.time()
        workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        try:
            if self.sheet_name not in workbook.sheetnames:
                self.add_failure(
                    "workbook.sheet.exists",
                    None,
                    "sheet",
                    ",".join(workbook.sheetnames),
                    self.sheet_name,
                    "工作簿中找不到指定 sheet",
                )
                return self.failures

            worksheet = workbook[self.sheet_name]
            if hasattr(worksheet, "reset_dimensions"):
                # Some generated xlsx files incorrectly declare the used range as A1.
                # In read-only mode openpyxl trusts that metadata unless we reset it.
                worksheet.reset_dimensions()
            for row_number, row in enumerate(worksheet.iter_rows(values_only=True), 1):
                first_cell = cell_text(row[0] if row else "").strip()
                if first_cell == "Record Type":
                    self.current_header_index = build_header_index(row)
                    self.validate_header(row_number, self.current_header_index)
                    continue

                if first_cell in RECORD_TYPES:
                    ctx = RowContext(
                        row_number=row_number,
                        record_type=first_cell,
                        values=row,
                        header_index=self.current_header_index,
                    )
                    self.counts[first_cell] += 1
                    self.validate_common_whitespace(ctx)
                    if first_cell == "HD":
                        self.validate_hd(ctx)
                    elif first_cell == "ID":
                        self.validate_id(ctx)
                    elif first_cell == "CI":
                        self.validate_ci(ctx)
                    elif first_cell == "FT":
                        self.validate_ft(ctx)
                    continue

                if first_cell in UNUSED_EMPTY_SECTION_MARKERS and not any(
                    cell_text(value).strip() for value in row[1:]
                ):
                    continue

                if any(cell_text(value).strip() for value in row):
                    self.add_failure(
                        "layout.unknown_record_type",
                        None,
                        "Record Type",
                        first_cell,
                        "HD/ID/CI/FT/Record Type/空行",
                        "发现无法识别的非空行",
                        row_number=row_number,
                    )

            self.validate_final_counts()
        finally:
            workbook.close()

        elapsed = round(time.time() - start, 2)
        print(f"读取并校验完成: {excel_path} (耗时 {elapsed}s)")
        return self.failures

    def validate_header(self, row_number: int, header_index: Dict[str, int]) -> None:
        module1_2_5.validate_header(self, row_number, header_index)

    def validate_common_whitespace(self, ctx: RowContext) -> None:
        module1_2_5.validate_common_whitespace(self, ctx)

    def ensure_report_date(self, ctx: RowContext, field_name: str) -> None:
        value = ctx.raw(field_name)
        parsed = parse_ddmmyyyy(value)
        actual_text = date_candidate_text(value)
        if not parsed:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.date_format",
                ctx,
                field_name,
                actual_text,
                "合法 DDMMYYYY",
                "日期格式不正确",
            )
            return
        if not self.expected_report_date_text:
            self.expected_report_date_text = parsed.strftime("%d%m%Y")
            self.expected_report_date = parsed
        if actual_text != self.expected_report_date_text:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.equals_report_date",
                ctx,
                field_name,
                actual_text,
                self.expected_report_date_text,
                "日期必须等于上报月份最后一天",
            )

    def check_fixed(self, ctx: RowContext, field_name: str, expected: str, rule_suffix: str = "fixed") -> None:
        actual = ctx.clean(field_name)
        if actual != expected:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.{rule_suffix}",
                ctx,
                field_name,
                actual,
                expected,
                "固定值不正确",
            )

    def check_required(self, ctx: RowContext, field_name: str) -> str:
        actual = ctx.clean(field_name)
        if actual == "":
            self.add_failure(
                f"{ctx.record_type}.{field_name}.required",
                ctx,
                field_name,
                actual,
                "非空",
                "必填字段为空",
            )
        return actual

    def check_enum(
        self,
        ctx: RowContext,
        field_name: str,
        allowed_values: Iterable[str],
        required: bool = True,
    ) -> str:
        allowed = set(allowed_values)
        actual = ctx.clean(field_name)
        if actual == "":
            if required:
                self.add_failure(
                    f"{ctx.record_type}.{field_name}.required",
                    ctx,
                    field_name,
                    actual,
                    "/".join(sorted(allowed)),
                    "必填枚举字段为空",
                )
            return actual
        if actual not in allowed:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.enum",
                ctx,
                field_name,
                actual,
                "/".join(sorted(allowed)),
                "字段值不在字典范围内",
            )
        return actual

    def check_required_date(self, ctx: RowContext, field_name: str) -> Optional[date]:
        value = ctx.raw(field_name)
        actual_text = date_candidate_text(value)
        parsed = parse_ddmmyyyy(value)
        if not parsed:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.date_format",
                ctx,
                field_name,
                actual_text,
                "合法 DDMMYYYY",
                "必填日期为空或格式不正确",
            )
        return parsed

    def check_optional_date(self, ctx: RowContext, field_name: str) -> Optional[date]:
        value = ctx.raw(field_name)
        actual_text = date_candidate_text(value)
        if actual_text == "":
            return None
        parsed = parse_ddmmyyyy(value)
        if not parsed:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.date_format",
                ctx,
                field_name,
                actual_text,
                "空值或合法 DDMMYYYY",
                "可选日期有值时必须是合法 DDMMYYYY",
            )
        return parsed

    def check_decimal(
        self,
        ctx: RowContext,
        field_name: str,
        min_value: Optional[Decimal] = None,
        required: bool = True,
        integral: bool = False,
    ) -> Optional[Decimal]:
        value = parse_decimal(ctx.raw(field_name))
        actual = ctx.clean(field_name)
        if value is None:
            if required:
                self.add_failure(
                    f"{ctx.record_type}.{field_name}.number",
                    ctx,
                    field_name,
                    actual,
                    "数字",
                    "数字字段为空或格式不正确",
                )
            return None
        if min_value is not None and value < min_value:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.min_value",
                ctx,
                field_name,
                actual,
                f">= {min_value}",
                "数字小于允许最小值",
            )
        if integral and not is_integral(value):
            self.add_failure(
                f"{ctx.record_type}.{field_name}.integer",
                ctx,
                field_name,
                actual,
                "整数",
                "字段必须是整数",
            )
        return value

    def validate_hd(self, ctx: RowContext) -> None:
        module1_2_5.validate_hd_record(self, ctx)

    def validate_id(self, ctx: RowContext) -> None:
        module3_id.validate_id_record(self, ctx)

    def validate_ci(self, ctx: RowContext) -> None:
        module4_ci.validate_ci_record(self, ctx)

    def check_date_order(
        self,
        ctx: RowContext,
        left_field: str,
        left_date: Optional[date],
        operator: str,
        right_field: str,
        right_date: Optional[date],
    ) -> None:
        if left_date is None or right_date is None:
            return
        if operator == "<=" and left_date > right_date:
            self.add_failure(
                f"{ctx.record_type}.{left_field}.lte.{right_field}",
                ctx,
                left_field,
                date_candidate_text(ctx.raw(left_field)),
                f"<= {date_candidate_text(ctx.raw(right_field))}",
                f"{left_field} 必须不晚于 {right_field}",
            )

    def check_date_not_after_report(self, ctx: RowContext, field_name: str, parsed: Optional[date]) -> None:
        if parsed is None or self.expected_report_date is None:
            return
        if parsed > self.expected_report_date:
            self.add_failure(
                f"{ctx.record_type}.{field_name}.lte_report_date",
                ctx,
                field_name,
                date_candidate_text(ctx.raw(field_name)),
                self.expected_report_date_text,
                f"{field_name} 不能晚于上报日期",
            )

    def validate_ft(self, ctx: RowContext) -> None:
        module1_2_5.validate_ft_record(self, ctx)

    def validate_final_counts(self) -> None:
        common.validate_final_counts(self)

    def print_summary(self, sample_limit: int = 3) -> None:
        print("\n========== 菲律宾 CIC 最终上报 Excel 校验结果 ==========")
        print(f"数据行统计: HD={self.counts['HD']}, ID={self.counts['ID']}, CI={self.counts['CI']}, FT={self.counts['FT']}")
        if self.expected_report_date_text:
            print(f"上报日期: {self.expected_report_date_text}")
        print(f"失败总数: {self.failures.total_failures}")

        if self.failures.total_failures == 0:
            print("校验通过：未发现文件级异常")
            return

        print("\n失败规则汇总:")
        for rule, count in sorted(self.failures.counts.items(), key=lambda item: (-item[1], item[0])):
            print(f"- {module6_output.rule_summary_text(rule)}: {count} ({rule})")

        if sample_limit <= 0:
            return

        print(f"\n异常样例（每次运行最多展示前 {sample_limit} 条样例）:")
        for failure in self.failures.samples[:sample_limit]:
            print(
                f"- row={failure.row_number}, type={failure.record_type}, field={failure.field}, "
                f"key={failure.key}, actual={failure.actual}, expected={failure.expected}, "
                f"message={failure.message}"
            )


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="校验菲律宾 CIC 最终上报 Excel 文件")
    parser.add_argument("excel_path", help="最终输出的 xlsx 文件路径")
    parser.add_argument("--sheet", default=DEFAULT_SHEET_NAME, help=f"待校验 sheet，默认 {DEFAULT_SHEET_NAME}")
    parser.add_argument(
        "--report-date",
        help="上报月份最后一天，支持 YYYY-MM-DD 或 DDMMYYYY；不传则从 HD.File Reference Date 推断",
    )
    parser.add_argument("--failures-csv", help="可选：导出异常样例 CSV")
    parser.add_argument(
        "--max-samples-per-rule",
        type=int,
        default=200,
        help="每条规则最多保留多少条异常样例；0 表示不限制，默认 200",
    )
    parser.add_argument("--show-samples", type=int, default=5, help="控制台展示的异常样例数，默认 5")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    excel_path = Path(args.excel_path).expanduser()
    if not excel_path.exists():
        print(f"文件不存在: {excel_path}", file=sys.stderr)
        return 2

    expected_report_date_text = None
    expected_report_date = None
    if args.report_date:
        expected_report_date_text, expected_report_date = parse_report_date(args.report_date)

    validator = PhlFinalReportExcelValidator(
        sheet_name=args.sheet,
        expected_report_date_text=expected_report_date_text,
        expected_report_date=expected_report_date,
        max_samples_per_rule=args.max_samples_per_rule,
    )
    failures = validator.validate(excel_path)
    validator.print_summary(sample_limit=args.show_samples)

    if args.failures_csv:
        output_path = Path(args.failures_csv).expanduser()
        failures.write_csv(output_path)
        print(f"\n异常样例 CSV 已写入: {output_path}")

    return 1 if failures.total_failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
