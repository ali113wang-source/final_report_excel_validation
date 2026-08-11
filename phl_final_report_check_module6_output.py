"""模块 6：菲律宾 CIC 最终上报 Excel 输出组装。

这里集中放输出相关逻辑：
- 把内部 rule code 转成页面、CSV 和命令行可读的中文说明。
- 生成页面/main 复用的结果 payload。
- 写出失败明细 CSV。
"""

from __future__ import annotations

import csv
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Optional


FIELD_DISPLAY_NAMES = {
    "Record Type": "记录类型",
    "Provider Code": "提供方代码",
    "File Reference Date": "文件参考日期",
    "Subject Reference Date": "用户参考日期",
    "Contract Reference Date": "合同参考日期",
    "Provider Subject No": "用户编号",
    "Title": "称呼",
    "First Name": "名",
    "Middle Name": "中间名",
    "Last Name": "姓",
    "Suffix": "姓名后缀",
    "Gender": "性别",
    "Date of Birth": "出生日期",
    "Country of Birth (Code)": "出生国家代码",
    "Nationality": "国籍",
    "Resident": "居住地",
    "Civil Status": "婚姻状态",
    "Address 1: Address Type": "地址1类型",
    "Address 1: FullAddress": "地址1",
    "Address 2: Address Type": "地址2类型",
    "Address 2: FullAddress": "地址2",
    "Identification 1": "身份1证件",
    "Identification 1: Type": "身份1证件类型",
    "Identification 1: Number": "身份1证件号",
    "ID 1": "ID1证件",
    "ID 1: Type": "ID1证件类型",
    "ID 1: Number": "ID1证件号",
    "ID 1: IssueDate": "ID1发行日期",
    "ID 1: ExpiryDate": "ID1到期日期",
    "Contact 1: Type": "联系人类型",
    "Contact 1: Value": "手机号",
    "Role": "角色",
    "Provider Contract No": "资产合同编号",
    "Contract Type": "合同类型",
    "Contract Phase": "合同状态",
    "Currency": "币种",
    "Original Currency": "原始币种",
    "Contract Start Date": "合同开始日期",
    "Contract Request Date": "合同申请日期",
    "Contract End Planned Date": "合同计划结束日期",
    "Contract End Actual Date": "合同实际结束日期",
    "Last Payment Date": "最后还款日期",
    "Financed Amount": "放款金额",
    "Installments Number": "分期期数",
    "Transaction Type / Sub-facility": "交易类型",
    "Payment Periodicity": "付款周期",
    "Payment Method": "付款方式",
    "Monthly Payment Amount": "月还款金额",
    "First Payment Date": "首次还款日期",
    "Last payment amount": "最近一次还款金额",
    "Outstanding Payments Number": "剩余未付款期数",
    "Outstanding Balance": "剩余未付款金额",
    "Overdue Payments Number": "逾期未付款期数",
    "Overdue Payments Amount": "逾期未付款金额",
    "Overdue Days": "逾期天数等级",
    "No. of records": "文件尾记录数",
}


RULE_DISPLAY_NAMES = {
    "ID.Suffix.enum": "姓名后缀填写错误",
    "ID.Date of Birth.date_format": "出生日期格式错误",
    "ID.Last Name.no_digit": "姓不能包含数字",
    "ID.First Name.no_digit": "名不能包含数字",
    "ID.Provider Subject No.unique": "用户编号重复",
    "ID.Identification 1.unique": "身份1证件类型 + 证件号重复",
    "ID.ID 1.unique": "ID1证件类型 + 证件号重复",
    "ID.Address 1: FullAddress.no_fancy_character": "地址1包含 CIC 无法识别的特殊字符",
    "ID.Address 2: FullAddress.no_fancy_character": "地址2包含 CIC 无法识别的特殊字符",
    "CI.Provider Subject No.exists_in_id": "资产关联的用户编号在 ID 记录中不存在",
    "CI.Overdue Payments Amount.zero": "结清状态下逾期未付款金额应为 0",
    "CI.Overdue Payments Number.zero": "结清状态下逾期未付款期数应为 0",
    "HD.count.equals_one": "HD 文件头必须且只能有 1 条",
    "FT.count.equals_one": "FT 文件尾必须且只能有 1 条",
    "ID.count.positive": "ID 用户记录不能为空",
    "CI.count.positive": "CI 资产记录不能为空",
    "FT.No. of records.equals_id_ci_count": "文件尾记录数不等于 ID + CI 数量",
    "common.no_outer_whitespace": "字段前后有多余空格",
    "layout.unknown_record_type": "存在无法识别的数据行",
    "workbook.sheet.exists": "Excel 中找不到指定 sheet",
}


RULE_EXPECTED_TEXTS = {
    "ID.Suffix.enum": "应为空，或只填 SR、SR.、JR、JR.、罗马数字 I-X，大小写不敏感",
    "ID.Date of Birth.date_format": "应为 DDMMYYYY 格式的合法日期",
    "ID.Last Name.no_digit": "姓中应不包含数字",
    "ID.First Name.no_digit": "名中应不包含数字",
    "ID.Provider Subject No.unique": "每个用户编号应只出现一次",
    "ID.Identification 1.unique": "同一组身份1证件类型 + 证件号应只出现一次",
    "ID.ID 1.unique": "同一组 ID1 证件类型 + 证件号应只出现一次",
    "ID.Address 1: FullAddress.no_fancy_character": "地址1应只包含 CIC 可识别字符",
    "ID.Address 2: FullAddress.no_fancy_character": "地址2应只包含 CIC 可识别字符",
    "CI.Provider Subject No.exists_in_id": "资产中的用户编号应能在 ID 用户记录中找到",
    "CI.Overdue Payments Amount.zero": "CA/CL 结清状态下应为 0；AC 状态不按此规则校验",
    "CI.Overdue Payments Number.zero": "CA/CL 结清状态下应为 0；AC 状态不按此规则校验",
    "HD.count.equals_one": "HD 文件头必须且只能有 1 条",
    "FT.count.equals_one": "FT 文件尾必须且只能有 1 条",
    "ID.count.positive": "至少有 1 条 ID 用户记录",
    "CI.count.positive": "至少有 1 条 CI 资产记录",
    "FT.No. of records.equals_id_ci_count": "等于 ID 记录数 + CI 记录数",
    "common.no_outer_whitespace": "字段前后不能有空格",
    "layout.unknown_record_type": "Record Type 必须是 HD、ID、CI、FT 或空白段标记",
    "workbook.sheet.exists": "Excel 中必须存在指定 sheet",
}


RULE_CURRENT_TEXTS = {
    "ID.Suffix.enum": "当前姓名后缀填了不允许的值",
    "ID.Date of Birth.date_format": "当前出生日期为空、位数不对，或不是合法日期",
    "ID.Last Name.no_digit": "当前姓字段里包含数字",
    "ID.First Name.no_digit": "当前名字段里包含数字",
    "ID.Provider Subject No.unique": "当前同一个用户编号出现了多次",
    "ID.Identification 1.unique": "当前同一组身份1证件类型 + 证件号出现了多次",
    "ID.ID 1.unique": "当前同一组 ID1 证件类型 + 证件号出现了多次",
    "ID.Address 1: FullAddress.no_fancy_character": "当前地址1里包含特殊字符或装饰字体字符",
    "ID.Address 2: FullAddress.no_fancy_character": "当前地址2里包含特殊字符或装饰字体字符",
    "CI.Provider Subject No.exists_in_id": "当前资产关联的用户编号在 ID 用户记录中找不到",
    "CI.Overdue Payments Amount.zero": "当前结清资产的逾期未付款金额不为 0",
    "CI.Overdue Payments Number.zero": "当前结清资产的逾期未付款期数不为 0",
    "HD.count.equals_one": "当前 HD 文件头数量不是 1",
    "FT.count.equals_one": "当前 FT 文件尾数量不是 1",
    "ID.count.positive": "当前没有 ID 用户记录",
    "CI.count.positive": "当前没有 CI 资产记录",
    "FT.No. of records.equals_id_ci_count": "当前文件尾记录数和实际 ID + CI 数量不一致",
    "common.no_outer_whitespace": "当前字段前后存在多余空格",
    "layout.unknown_record_type": "当前存在无法识别的非空数据行",
    "workbook.sheet.exists": "当前 Excel 中没有找到指定 sheet",
}


RULE_SUMMARY_SENTENCES = {
    "ID.Suffix.enum": "姓名后缀只能为空、SR、SR.、JR、JR. 或罗马数字 I-X，大小写不敏感",
    "ID.Date of Birth.date_format": "出生日期必须是 DDMMYYYY 格式的合法日期",
    "ID.Last Name.no_digit": "姓不能包含数字",
    "ID.First Name.no_digit": "名不能包含数字",
    "ID.Provider Subject No.unique": "用户编号不能重复",
    "ID.Identification 1.unique": "身份1证件类型和证件号不能重复",
    "ID.Identification 1.same_cert_provider_subject_unique": "身份1证件只能对应一个用户编号",
    "ID.ID 1.unique": "ID1证件类型和证件号不能重复",
    "ID.ID 1.same_cert_provider_subject_unique": "ID1证件只能对应一个用户编号",
    "ID.Address 1: FullAddress.no_fancy_character": "地址1不能包含 CIC 无法识别的特殊字符",
    "ID.Address 2: FullAddress.no_fancy_character": "地址2不能包含 CIC 无法识别的特殊字符",
    "CI.Provider Subject No.exists_in_id": "资产关联的用户编号必须存在于 ID 用户记录中",
    "CI.Overdue Payments Amount.zero": "CA/CL 结清状态下逾期未付款金额应为 0",
    "CI.Overdue Payments Number.zero": "CA/CL 结清状态下逾期未付款期数应为 0",
    "HD.count.equals_one": "HD 文件头必须且只能有 1 条",
    "FT.count.equals_one": "FT 文件尾必须且只能有 1 条",
    "ID.count.positive": "ID 用户记录不能为空",
    "CI.count.positive": "CI 资产记录不能为空",
    "FT.No. of records.equals_id_ci_count": "文件尾记录数必须等于 ID 记录数加 CI 记录数",
    "common.no_outer_whitespace": "字段前后不能有多余空格",
    "layout.unknown_record_type": "存在无法识别的 Record Type",
    "workbook.sheet.exists": "Excel 中必须存在指定 sheet",
}


RULE_SUFFIX_DISPLAY_NAMES = {
    "fixed": "固定值不正确",
    "required": "必填字段为空",
    "date_format": "日期格式错误",
    "equals_report_date": "日期不等于上报日期",
    "format": "格式错误",
    "enum": "字段值不在允许范围内",
    "no_digit": "不能包含数字",
    "unique": "重复",
    "same_cert_provider_subject_unique": "同一证件对应了不同用户编号",
    "no_consecutive_spaces": "包含连续空格",
    "not_number_only": "不能是纯数字或符号加数字",
    "not_placeholder": "不能填 N、NA、None",
    "no_fancy_character": "包含 CIC 无法识别的特殊字符",
    "min_length": "长度太短",
    "no_suffix_or_roman_token": "姓名中混入了后缀或罗马数字",
    "no_single_letter_token": "姓名中出现了单个英文字母片段",
    "tin_format": "TIN 证件号格式错误",
    "sss_format": "SSS 证件号格式错误",
    "number": "数字格式错误",
    "min_value": "数值小于允许范围",
    "integer": "必须是整数",
    "zero": "应为 0",
    "max_installments": "剩余期数超过总期数",
    "max_outstanding": "逾期期数超过剩余未付款期数",
    "max_outstanding_balance": "逾期金额超过剩余未付款金额",
    "principal_cap": "金额超过本金上限",
    "positive_when_CA": "CA 状态时必须大于 0",
    "positive_when_active": "AC 状态时必须大于 0",
    "positive_when_overdue": "逾期状态时必须大于 0",
    "blank_when_active": "AC 未结清状态下应为空",
    "required_when_closed": "结清状态下必填",
    "zero_when_closed": "结清状态下应为 0",
    "actual_gte_planned": "实际结束日不能早于计划结束日",
    "actual_lt_planned": "提前结清时实际结束日必须早于计划结束日",
    "matches_gender": "称呼与性别不匹配",
    "equals_request_date": "合同开始日期不等于合同申请日期",
}


RULE_SUFFIX_EXPECTED_TEXTS = {
    "fixed": "等于需求固定值",
    "required": "非空",
    "date_format": "DDMMYYYY 格式的合法日期",
    "equals_report_date": "等于上报月份最后一天",
    "format": "符合字段格式要求",
    "enum": "在允许的字典值范围内",
    "no_digit": "不包含数字",
    "unique": "不能重复",
    "same_cert_provider_subject_unique": "同一证件只能对应一个用户编号",
    "no_consecutive_spaces": "不能有连续两个或两个以上空格",
    "not_number_only": "不能是纯数字，也不能是 #、+、- 加纯数字",
    "not_placeholder": "不能填 N、NA、None",
    "no_fancy_character": "不能包含 CIC 无法识别的特殊字符",
    "min_length": "长度大于 1",
    "no_suffix_or_roman_token": "姓名后缀应填写在 Suffix 字段，SR/JR 可带英文句点",
    "no_single_letter_token": "不能出现独立单字母片段",
    "tin_format": "TIN 为 12 位数字",
    "sss_format": "SSS 为 10 位数字",
    "number": "可解析为数字",
    "min_value": "不小于允许最小值",
    "integer": "整数",
    "zero": "等于 0",
    "max_installments": "不超过总分期期数",
    "max_outstanding": "不超过剩余未付款期数",
    "max_outstanding_balance": "不超过剩余未付款金额",
    "principal_cap": "不超过本金 2.11 倍",
    "positive_when_CA": "CA 状态时大于 0",
    "positive_when_active": "AC 状态时大于 0",
    "positive_when_overdue": "有逾期等级时大于 0",
    "blank_when_active": "AC 未结清状态下为空",
    "required_when_closed": "结清状态下非空",
    "zero_when_closed": "结清状态下为 0",
    "actual_gte_planned": "实际结束日大于等于计划结束日",
    "actual_lt_planned": "提前结清时实际结束日早于计划结束日",
    "matches_gender": "男=M 对应 Title 10，女=F 对应 Title 11",
    "equals_request_date": "合同开始日期等于合同申请日期",
}


RULE_SUFFIX_CURRENT_TEXTS = {
    "fixed": "当前值不是需求固定值",
    "required": "当前字段为空",
    "date_format": "当前值不是合法日期格式",
    "equals_report_date": "当前日期不等于上报日期",
    "format": "当前值不符合字段格式",
    "enum": "当前值不在允许字典范围内",
    "no_digit": "当前字段包含数字",
    "unique": "当前值重复出现",
    "same_cert_provider_subject_unique": "当前同一证件对应了不同用户编号",
    "no_consecutive_spaces": "当前字段包含连续空格",
    "not_number_only": "当前地址是纯数字或符号加数字",
    "not_placeholder": "当前字段填了 N、NA 或 None",
    "no_fancy_character": "当前字段包含 CIC 无法识别的特殊字符",
    "min_length": "当前字段长度不够",
    "no_suffix_or_roman_token": "当前姓名字段里混入了后缀、带句点后缀或罗马数字",
    "no_single_letter_token": "当前姓名字段里出现了独立单字母片段",
    "tin_format": "当前 TIN 证件号不是 12 位数字",
    "sss_format": "当前 SSS 证件号不是 10 位数字",
    "number": "当前字段不是数字",
    "min_value": "当前数值小于允许最小值",
    "integer": "当前字段不是整数",
    "zero": "当前值不为 0",
    "max_installments": "当前剩余期数超过总分期期数",
    "max_outstanding": "当前逾期期数超过剩余未付款期数",
    "max_outstanding_balance": "当前逾期金额超过剩余未付款金额",
    "principal_cap": "当前金额超过本金上限",
    "positive_when_CA": "当前 CA 状态下金额不大于 0",
    "positive_when_active": "当前 AC 状态下期数不大于 0",
    "positive_when_overdue": "当前有逾期等级但逾期期数不大于 0",
    "blank_when_active": "当前 AC 未结清状态下填了实际结束日期",
    "required_when_closed": "当前结清状态下实际结束日期为空",
    "zero_when_closed": "当前结清状态下仍有非 0 值",
    "actual_gte_planned": "当前实际结束日早于计划结束日",
    "actual_lt_planned": "当前提前结清实际结束日不早于计划结束日",
    "matches_gender": "当前称呼和性别不匹配",
    "equals_request_date": "当前合同开始日期和申请日期不一致",
}


RULE_SUFFIX_SUMMARY_TEMPLATES = {
    "fixed": "{field}固定值不正确",
    "required": "{field}不能为空",
    "date_format": "{field}必须是合法日期格式",
    "equals_report_date": "{field}必须等于上报日期",
    "format": "{field}格式不正确",
    "enum": "{field}值不在允许范围内",
    "no_digit": "{field}不能包含数字",
    "unique": "{field}不能重复",
    "same_cert_provider_subject_unique": "{field}同一证件只能对应一个用户编号",
    "no_consecutive_spaces": "{field}不能包含连续空格",
    "not_number_only": "{field}不能是纯数字或符号加数字",
    "not_placeholder": "{field}不能填写 N、NA 或 None",
    "no_fancy_character": "{field}不能包含 CIC 无法识别的特殊字符",
    "min_length": "{field}长度必须大于 1",
    "no_suffix_or_roman_token": "{field}不能混入后缀、带句点后缀或罗马数字",
    "no_single_letter_token": "{field}不能包含独立单字母片段",
    "tin_format": "{field}必须为 12 位数字",
    "sss_format": "{field}必须为 10 位数字",
    "number": "{field}必须为数字",
    "min_value": "{field}不能小于允许最小值",
    "integer": "{field}必须为整数",
    "zero": "{field}应为 0",
    "max_installments": "剩余未付款期数不能超过总分期期数",
    "max_outstanding": "逾期未付款期数不能超过剩余未付款期数",
    "max_outstanding_balance": "逾期未付款金额不能超过剩余未付款金额",
    "principal_cap": "{field}不能超过本金上限",
    "positive_when_CA": "CA 状态下 {field} 必须大于 0",
    "positive_when_active": "AC 状态下 {field} 必须大于 0",
    "positive_when_overdue": "存在逾期等级时 {field} 必须大于 0",
    "blank_when_active": "AC 状态下实际结束日期必须为空",
    "required_when_closed": "CA/CL 状态下实际结束日期不能为空",
    "zero_when_closed": "CA/CL 状态下 {field} 应为 0",
    "actual_gte_planned": "CL 状态下实际结束日不能早于计划结束日",
    "actual_lt_planned": "CA 状态下实际结束日必须早于计划结束日",
    "matches_gender": "称呼必须与性别匹配",
    "equals_request_date": "合同开始日期必须等于合同申请日期",
}


def field_display_name(field_name: str) -> str:
    """模块六：把英文上报字段名转成页面可读的中文字段名。"""
    return FIELD_DISPLAY_NAMES.get(field_name, field_name)


def split_rule(rule: str) -> tuple[str, str, str]:
    """模块六：拆分内部规则编码，返回 Record Type、字段名、规则后缀。"""
    if "." not in rule:
        return "", rule, ""
    record_type, remainder = rule.split(".", 1)
    for candidate in sorted(RULE_SUFFIX_DISPLAY_NAMES, key=len, reverse=True):
        marker = f".{candidate}"
        if remainder.endswith(marker):
            return record_type, remainder[: -len(marker)], candidate
    return record_type, remainder, ""


def rule_expected_text(rule: str) -> str:
    """模块六：把内部失败规则编码转成页面可读的期望值说明。"""
    if rule in RULE_EXPECTED_TEXTS:
        return RULE_EXPECTED_TEXTS[rule]
    if rule.endswith(".header.required") or rule.endswith(".header.exists"):
        return "表头存在且包含所有必需字段"
    if ".lte." in rule:
        _, remainder = rule.split(".", 1)
        left_field, right_field = remainder.split(".lte.", 1)
        return f"{field_display_name(left_field)} 不晚于 {field_display_name(right_field)}"
    _, _, suffix = split_rule(rule)
    return RULE_SUFFIX_EXPECTED_TEXTS.get(suffix, "")


def rule_current_text(rule: str) -> str:
    """模块六：把内部失败规则编码转成页面可读的当前错误状态说明。"""
    if rule in RULE_CURRENT_TEXTS:
        return RULE_CURRENT_TEXTS[rule]
    if rule.endswith(".header.required") or rule.endswith(".header.exists"):
        return "当前表头缺失或字段不完整"
    if ".lte." in rule:
        _, remainder = rule.split(".", 1)
        left_field, right_field = remainder.split(".lte.", 1)
        return f"当前 {field_display_name(left_field)} 晚于 {field_display_name(right_field)}"
    _, _, suffix = split_rule(rule)
    return RULE_SUFFIX_CURRENT_TEXTS.get(suffix, "")


def rule_display_name(rule: str) -> str:
    """
    模块六：把内部失败规则编码转成页面可读的中文问题说明。

    示例：
    - CI.Overdue Payments Amount.zero -> 结清状态下逾期未付款金额应为 0。
    """
    if rule in RULE_DISPLAY_NAMES:
        return RULE_DISPLAY_NAMES[rule]

    if rule.endswith(".header.required"):
        record_type = rule.split(".", 1)[0]
        return f"{record_type} 表头缺少必需字段"
    if rule.endswith(".header.exists"):
        record_type = rule.split(".", 1)[0]
        return f"{record_type} 表头不存在"
    if ".lte." in rule:
        record_type, remainder = rule.split(".", 1)
        left_field, right_field = remainder.split(".lte.", 1)
        return f"{record_type}：{field_display_name(left_field)} 不能晚于 {field_display_name(right_field)}"
    if "." not in rule:
        return rule

    record_type, field_name, suffix = split_rule(rule)

    suffix_text = RULE_SUFFIX_DISPLAY_NAMES.get(suffix, suffix or "校验失败")
    field_text = field_display_name(field_name)
    if record_type in {"ID", "CI", "HD", "FT"}:
        return f"{field_text}{suffix_text}"
    return f"{record_type}：{field_text}{suffix_text}"


def rule_summary_sentence(rule: str) -> str:
    """模块六：把内部失败规则编码转成一句话问题说明。"""
    if rule in RULE_SUMMARY_SENTENCES:
        return RULE_SUMMARY_SENTENCES[rule]

    if rule.endswith(".header.required"):
        record_type = rule.split(".", 1)[0]
        return f"{record_type} 表头缺少必需字段"
    if rule.endswith(".header.exists"):
        record_type = rule.split(".", 1)[0]
        return f"{record_type} 表头不存在"
    if ".lte." in rule:
        _, remainder = rule.split(".", 1)
        left_field, right_field = remainder.split(".lte.", 1)
        return f"{field_display_name(left_field)}不能晚于{field_display_name(right_field)}"
    if "." not in rule:
        return rule

    _, field_name, suffix = split_rule(rule)
    field_text = field_display_name(field_name)
    template = RULE_SUFFIX_SUMMARY_TEMPLATES.get(suffix)
    if template:
        return template.format(field=field_text)
    return rule_display_name(rule)


def rule_summary_payload(rule: str, count: int) -> dict:
    """模块六：页面汇总展示的单条问题信息。"""
    name = rule_display_name(rule)
    current = rule_current_text(rule)
    expected = rule_expected_text(rule)
    return {
        "rule": rule,
        "name": name,
        "current": current,
        "expected": expected,
        "summary": rule_summary_sentence(rule),
        "count": count,
    }


def rule_summary_text(rule: str) -> str:
    """模块六：命令行或纯文本展示的完整中文说明。"""
    return rule_summary_payload(rule, 0)["summary"]


def csv_display_value(value) -> str:
    """模块六：CSV 失败明细里的中文错误值展示，空值显示为“空值”。"""
    text = "" if value is None else str(value).strip()
    return text if text else "空值"


def write_failures_csv(samples, output_path: Path) -> None:
    """
    模块六：写出失败明细 CSV。

    输出字段：
    - rule / rule_name：内部规则编码和中文规则名。
    - row_number / record_type / field：错误所在行、Record Type、字段名。
    - 错误值：当前字段实际错误值，空值展示为“空值”。
    - key / Provider Subject No / Provider Contract No / Contract Phase 等：定位问题用的关键字段。
    - actual / expected / message：原始实际值、期望值、说明。
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "rule",
                "rule_name",
                "row_number",
                "record_type",
                "field",
                "错误值",
                "key",
                "Provider Subject No",
                "Provider Contract No",
                "Contract Phase",
                "Outstanding Balance",
                "Overdue Payments Amount",
                "actual",
                "expected",
                "message",
            ],
        )
        writer.writeheader()
        for failure in samples:
            writer.writerow(
                {
                    "rule": failure.rule,
                    "rule_name": rule_display_name(failure.rule),
                    "row_number": failure.row_number,
                    "record_type": failure.record_type,
                    "field": failure.field,
                    "错误值": csv_display_value(failure.actual),
                    "key": failure.key,
                    "Provider Subject No": failure.provider_subject_no,
                    "Provider Contract No": failure.provider_contract_no,
                    "Contract Phase": failure.contract_phase,
                    "Outstanding Balance": failure.outstanding_balance,
                    "Overdue Payments Amount": failure.overdue_payments_amount,
                    "actual": failure.actual,
                    "expected": failure.expected,
                    "message": failure.message,
                }
            )


def format_decimal(value) -> str:
    """
    公共输出格式化：金额/数值展示。

    输出点：
    - None 输出为 -。
    - 整数值不展示小数。
    - 非整数按 2 位小数四舍五入后去掉末尾 0。
    """
    if value is None:
        return "-"
    if value == value.to_integral_value():
        normalized = value.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    else:
        normalized = value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    text = format(normalized, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text


def format_ratio(count: int, total: int) -> str:
    """
    公共输出格式化：占比展示。

    输出点：
    - total <= 0 时输出 0.00%。
    - 其他场景输出 count / total 的百分比，保留 2 位小数。
    """
    if total <= 0:
        return "0.00%"
    return f"{count / total * 100:.2f}%"


def numeric_stat_payload(label: str, stats) -> dict:
    """
    公共输出结构：CI 数值指标的最大值、最小值、平均值。

    输出字段：
    - label：指标名称。
    - max：最大值。
    - min：最小值。
    - avg：平均值。
    """
    return {
        "label": label,
        "max": format_decimal(stats.max_value),
        "min": format_decimal(stats.min_value),
        "avg": format_decimal(stats.average),
    }


def build_result_payload(
    filename: str,
    validator,
    csv_path: Optional[Path] = None,
    csv_url: Optional[str] = None,
) -> dict:
    """
    公共输出结构：统一生成页面和 main 可复用的结果 payload。

    输出内容：
    - 全局统计：HD/ID/CI/FT 数量、失败总数、失败规则数。
    - ID 汇总：ID 记录数、ID 报错总数、报错用户数、ID 失败规则、用户异常样例。
    - CI 汇总：资产数量、资产总金额、数值指标最大/最小/平均值、CA/AC/CL 占比、CI 失败规则。
    - CSV：如果传入 csv_path 且存在失败，则导出失败明细 CSV。
    """
    failures = validator.failures
    if csv_path is not None and failures.total_failures:
        write_failures_csv(failures.samples, csv_path)

    rules = sorted(failures.counts.items(), key=lambda item: (-item[1], item[0]))
    display_rules = [rule_summary_payload(rule, count) for rule, count in rules]
    id_rules = [rule_summary_payload(rule, count) for rule, count in rules if rule.startswith("ID.")]
    ci_rules = [rule_summary_payload(rule, count) for rule, count in rules if rule.startswith("CI.")]
    id_samples = [sample for sample in failures.samples if sample.record_type == "ID"][:50]
    ci_samples = [sample for sample in failures.samples if sample.record_type == "CI"][:50]
    ci_total = validator.counts["CI"]
    phase_rows = [
        {
            "phase": phase,
            "count": validator.ci_phase_counts.get(phase, 0),
            "ratio": format_ratio(validator.ci_phase_counts.get(phase, 0), ci_total),
        }
        for phase in ("CA", "AC", "CL")
        if validator.ci_phase_counts.get(phase, 0) > 0
    ]
    numeric_labels = {
        "Financed Amount": "Financed Amount",
        "Installments Number": "Installments Number",
        "Monthly Payment Amount": "Monthly Payment Amount",
        "Outstanding Balance": "Outstanding Balance",
        "Overdue Payments Amount": "Overdue Payments Amount",
    }
    return {
        "filename": filename,
        "report_date": validator.expected_report_date_text,
        "hd": validator.counts["HD"],
        "id": validator.counts["ID"],
        "ci": validator.counts["CI"],
        "ft": validator.counts["FT"],
        "total_failures": failures.total_failures,
        "rule_count": len(failures.counts),
        "rules": display_rules,
        "samples": failures.samples[:30],
        "id_summary": {
            "count": validator.counts["ID"],
            "failure_count": validator.failure_record_type_counts.get("ID", 0),
            "failed_subject_count": len(validator.id_failed_subjects),
            "provider_subject_unique_errors": failures.counts.get("ID.Provider Subject No.unique", 0),
            "rules": id_rules,
            "samples": id_samples,
        },
        "ci_summary": {
            "asset_count": ci_total,
            "total_financed_amount": format_decimal(validator.ci_numeric_stats["Financed Amount"].total),
            "failure_count": validator.failure_record_type_counts.get("CI", 0),
            "failed_contract_count": len(validator.ci_failed_contracts),
            "ca_ratio": format_ratio(validator.ci_phase_counts.get("CA", 0), ci_total),
            "ac_ratio": format_ratio(validator.ci_phase_counts.get("AC", 0), ci_total),
            "phase_rows": phase_rows,
            "numeric_stats": [
                numeric_stat_payload(label, validator.ci_numeric_stats[field_name])
                for field_name, label in numeric_labels.items()
            ],
            "rules": ci_rules,
            "samples": ci_samples,
        },
        "csv_url": csv_url,
    }
