"""模块 1、2、5：全局结构、HD 和 FT 规则实现。
"""

from __future__ import annotations

from decimal import Decimal
from typing import Optional

try:
    from .phl_final_report_check_config import REQUIRED_HEADERS
except ImportError:
    from phl_final_report_check_config import REQUIRED_HEADERS


def infer_header_type(header_index: dict[str, int]) -> Optional[str]:
    """
    模块一：根据表头字段推断当前 header 属于哪个 Record Type。

    校验/识别点：
    - HD 表头必须能识别 File Reference Date + Submission Type。
    - ID 表头必须能识别 Subject Reference Date + Identification 1: Type + Contact 1: Value。
    - CI 表头必须能识别 Contract Reference Date + Financed Amount + Installments Number。
    - FT 表头必须能识别 File Reference Date + No. of records。
    """
    if {"File Reference Date", "Submission Type"}.issubset(header_index):
        return "HD"
    if {"Subject Reference Date", "Identification 1: Type", "Contact 1: Value"}.issubset(header_index):
        return "ID"
    if {"Contract Reference Date", "Financed Amount", "Installments Number"}.issubset(header_index):
        return "CI"
    if {"File Reference Date", "No. of records"}.issubset(header_index):
        return "FT"
    return None


def validate_header(validator, row_number: int, header_index: dict[str, int]) -> None:
    """
    模块一：校验 HD / ID / CI / FT 表头存在性。

    校验点：
    - 每个 Record Type 第一次出现表头时，登记表头行号。
    - 按 REQUIRED_HEADERS 检查该 Record Type 的必需字段是否都存在。
    - 缺字段时输出 {Record Type}.header.required。
    """
    header_type = infer_header_type(header_index)
    if not header_type:
        return
    if header_type in validator.header_seen:
        return
    validator.header_seen[header_type] = row_number
    for field_name in REQUIRED_HEADERS[header_type]:
        if field_name not in header_index:
            validator.add_failure(
                f"{header_type}.header.required",
                None,
                field_name,
                "",
                "存在",
                "表头缺少需求字段",
                row_number=row_number,
                record_type=header_type,
            )


def validate_common_whitespace(validator, ctx) -> None:
    """
    模块一：全字段前后空格校验。

    校验点：
    - 对当前数据行所有字符串字段检查前后空格。
    - 空白字段不能只填空格。
    - 失败规则为 common.no_outer_whitespace。
    """
    for field_name, idx in ctx.header_index.items():
        if idx >= len(ctx.values):
            continue
        raw_value = ctx.values[idx]
        if isinstance(raw_value, str) and raw_value != raw_value.strip():
            validator.add_failure(
                "common.no_outer_whitespace",
                ctx,
                field_name,
                raw_value,
                raw_value.strip(),
                "字段值前后不能有空格，空白字段也不能填空格",
            )


def validate_hd_record(validator, ctx) -> None:
    """
    模块二：校验 HD 文件头记录。

    校验点：
    - Record Type 固定为 HD。
    - Provider Code 固定为 PF019920。
    - File Reference Date 必须是合法 DDMMYYYY，并作为全文件上报日期基准。
    - Version 按当前需求做非空校验。
    - Submission Type 固定为 1。
    """
    validator.check_fixed(ctx, "Record Type", "HD")
    validator.check_fixed(ctx, "Provider Code", validator.PROVIDER_CODE)
    validator.ensure_report_date(ctx, "File Reference Date")
    validator.check_required(ctx, "Version")
    validator.check_fixed(ctx, "Submission Type", "1")


def validate_ft_record(validator, ctx) -> None:
    """
    模块五：校验 FT 文件尾记录。

    校验点：
    - Record Type 固定为 FT。
    - Provider Code 固定为 PF019920。
    - File Reference Date 必须等于全文件上报日期。
    - No. of records 必须为非负整数。
    - No. of records 必须等于 ID 记录数 + CI 记录数。
    """
    validator.check_fixed(ctx, "Record Type", "FT")
    validator.check_fixed(ctx, "Provider Code", validator.PROVIDER_CODE)
    validator.ensure_report_date(ctx, "File Reference Date")
    records = validator.check_decimal(ctx, "No. of records", min_value=Decimal("0"), integral=True)
    expected_records = validator.counts["ID"] + validator.counts["CI"]
    if records is not None and records != expected_records:
        validator.add_failure(
            "FT.No. of records.equals_id_ci_count",
            ctx,
            "No. of records",
            records,
            expected_records,
            "FT 记录数必须等于 ID + CI 数据行数",
        )
