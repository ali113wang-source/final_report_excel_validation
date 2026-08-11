"""菲律宾 CIC 最终上报 Excel 公共收尾校验。"""

from __future__ import annotations


def validate_final_counts(validator) -> None:
    """
    公共收尾校验：最终 Record Type 数量和各段表头存在性校验。

    校验点：
    - HD 必须且只能有 1 条。
    - FT 必须且只能有 1 条。
    - ID 记录数必须大于 0。
    - CI 记录数必须大于 0。
    - HD、ID、CI、FT 都必须识别到表头。
    """
    if validator.counts["HD"] != 1:
        validator.add_failure(
            "HD.count.equals_one",
            None,
            "Record Type",
            validator.counts["HD"],
            1,
            "HD 段必须且只能有一条",
            record_type="HD",
        )
    if validator.counts["FT"] != 1:
        validator.add_failure(
            "FT.count.equals_one",
            None,
            "Record Type",
            validator.counts["FT"],
            1,
            "FT 段必须且只能有一条",
            record_type="FT",
        )
    if validator.counts["ID"] <= 0:
        validator.add_failure(
            "ID.count.positive",
            None,
            "Record Type",
            validator.counts["ID"],
            "> 0",
            "ID 段不能为空",
            record_type="ID",
        )
    if validator.counts["CI"] <= 0:
        validator.add_failure(
            "CI.count.positive",
            None,
            "Record Type",
            validator.counts["CI"],
            "> 0",
            "CI 段不能为空",
            record_type="CI",
        )
    for header_type in ("HD", "ID", "CI", "FT"):
        if header_type not in validator.header_seen:
            validator.add_failure(
                f"{header_type}.header.exists",
                None,
                "Record Type",
                "",
                "存在",
                f"{header_type} 表头不存在",
                record_type=header_type,
            )
