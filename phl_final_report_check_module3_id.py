"""模块 3：ID Record Type 用户身份字段规则实现。"""

import re
import unicodedata


PLACEHOLDER_VALUES = {"N", "NA", "NONE"}
ROMAN_NUMERALS_1_TO_10 = ("VIII", "VII", "VI", "III", "II", "IV", "IX", "X", "V", "I")
NAME_SUFFIX_VALUES = {"SR", "JR", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"}
NAME_QUALIFIER_PATTERN = "|".join((r"SR\.?", r"JR\.?", *ROMAN_NUMERALS_1_TO_10))
CONSECUTIVE_SPACE_RE = re.compile(r"[ \u00a0]{2,}")
ADDRESS_NUMBER_ONLY_RE = re.compile(r"^[#\+\-]?\d+$")
NAME_QUALIFIER_START_RE = re.compile(rf"^(?:{NAME_QUALIFIER_PATTERN})\s+", re.IGNORECASE)
NAME_QUALIFIER_MIDDLE_RE = re.compile(rf"\s+(?:{NAME_QUALIFIER_PATTERN})\s+", re.IGNORECASE)
NAME_QUALIFIER_END_RE = re.compile(rf"\s+(?:{NAME_QUALIFIER_PATTERN})$", re.IGNORECASE)
SINGLE_LETTER_START_RE = re.compile(r"^[A-Za-z]\s+")
SINGLE_LETTER_MIDDLE_RE = re.compile(r"\s+[A-Za-z]\s+")
SINGLE_LETTER_END_RE = re.compile(r"\s+[A-Za-z]$")
FANCY_UNICODE_NAME_MARKERS = (
    "MATHEMATICAL",
    "SCRIPT",
    "FRAKTUR",
    "DOUBLE-STRUCK",
    "BLACK-LETTER",
    "BOLD",
    "ITALIC",
)


def is_placeholder_value(value: str) -> bool:
    """
    模块三：判断字段是否为禁止占位值。

    校验点：
    - N、NA、None 都视为占位值。
    - 判断时不区分大小写。
    - 当前用于地址、First Name、Last Name、Middle Name 校验。
    """
    return value.strip().upper() in PLACEHOLDER_VALUES


def normalize_suffix_value(value: str) -> str:
    """
    模块三：标准化 Suffix 字段值。

    兼容点：
    - 大小写不敏感，例如 Jr / jr / JR 都按 JR 判断。
    - 允许末尾英文句点，例如 Jr. / JR. 都按 JR 判断。
    """
    normalized = value.strip().upper()
    if normalized.endswith("."):
        normalized = normalized[:-1]
    return normalized


def has_fancy_character(value: str) -> bool:
    """
    模块三：识别 CIC 常见不可识别的花体/装饰 Unicode 字符。

    校验点：
    - 允许普通 ASCII 字符和空白字符。
    - 拦截 Symbol、Private Use、Surrogate、Unassigned 等 Unicode 类别。
    - 拦截 Unicode 名称中包含 MATHEMATICAL、SCRIPT、FRAKTUR、DOUBLE-STRUCK 等装饰字体标记的字符。
    - 当前用于 Address 1 / Address 2 花体字符校验。
    """
    for char in value:
        if char.isspace() or ord(char) < 128:
            continue
        category = unicodedata.category(char)
        name = unicodedata.name(char, "")
        if category.startswith("S") or category in {"Co", "Cs", "Cn"}:
            return True
        if any(marker in name for marker in FANCY_UNICODE_NAME_MARKERS):
            return True
    return False


def check_no_consecutive_spaces(validator, ctx, field_name: str, value: str) -> None:
    """
    模块三：校验字段不能包含连续两个或两个以上空格。

    校验字段：
    - Address 1: FullAddress、Address 2: FullAddress。
    - First Name、Last Name、Middle Name、Suffix。
    失败规则：
    - ID.{field_name}.no_consecutive_spaces。
    """
    if value and CONSECUTIVE_SPACE_RE.search(value):
        validator.add_failure(
            f"ID.{field_name}.no_consecutive_spaces",
            ctx,
            field_name,
            value,
            CONSECUTIVE_SPACE_RE.sub(" ", value),
            "字段不能包含连续两个或两个以上空格",
        )


def validate_address_text(validator, ctx, field_name: str, value: str) -> None:
    """
    模块三：校验地址字段的 CIC 可识别格式。

    校验字段：
    - Address 1: FullAddress。
    - Address 2: FullAddress。
    校验点：
    - 不能包含连续两个或两个以上空格。
    - 不能是纯数字，也不能是 #、+、- 加纯数字。
    - 不能为 N、NA、None，占位值不区分大小写。
    - 不能包含 CIC 可能无法识别的花体/装饰 Unicode 字符。
    """
    check_no_consecutive_spaces(validator, ctx, field_name, value)
    if not value:
        return
    if ADDRESS_NUMBER_ONLY_RE.fullmatch(value):
        validator.add_failure(
            f"ID.{field_name}.not_number_only",
            ctx,
            field_name,
            value,
            "不能是纯数字，也不能是 #/+/- 加纯数字",
            "地址字段不能只包含数字或符号加数字",
        )
    if is_placeholder_value(value):
        validator.add_failure(
            f"ID.{field_name}.not_placeholder",
            ctx,
            field_name,
            value,
            "不能为 N/NA/None",
            "地址字段不能填 N、NA、None，占位值不区分大小写",
        )
    if has_fancy_character(value):
        validator.add_failure(
            f"ID.{field_name}.no_fancy_character",
            ctx,
            field_name,
            value,
            "不含花体或装饰 Unicode 字符",
            "地址字段包含 CIC 可能无法识别的花体字符",
        )


def validate_first_or_last_name(validator, ctx, field_name: str, value: str) -> None:
    """
    模块三：校验 First Name / Last Name 的姓名格式。

    校验字段：
    - First Name。
    - Last Name。
    校验点：
    - 不能包含连续两个或两个以上空格。
    - 不能为 N、NA、None，占位值不区分大小写。
    - 长度必须大于 1。
    - 开头、中间、结尾不能混入 SR、JR、SR.、JR. 或 I 到 X 罗马数字。
    - 开头、中间、结尾不能出现单个英文字母片段。
    注意：
    - 是否包含数字由 validate_id_record 单独用 no_digit 规则校验。
    """
    check_no_consecutive_spaces(validator, ctx, field_name, value)
    if not value:
        return
    if is_placeholder_value(value):
        validator.add_failure(
            f"ID.{field_name}.not_placeholder",
            ctx,
            field_name,
            value,
            "不能为 N/NA/None",
            "姓名字段不能填 N、NA、None，占位值不区分大小写",
        )
    if len(value) <= 1:
        validator.add_failure(
            f"ID.{field_name}.min_length",
            ctx,
            field_name,
            value,
            "长度大于 1",
            "姓名字段内容长度必须大于 1",
        )
    if (
        NAME_QUALIFIER_START_RE.search(value)
        or NAME_QUALIFIER_MIDDLE_RE.search(value)
        or NAME_QUALIFIER_END_RE.search(value)
    ):
        validator.add_failure(
            f"ID.{field_name}.no_suffix_or_roman_token",
            ctx,
            field_name,
            value,
            "不能在姓名开头/中间/结尾填 SR、JR、SR.、JR. 或 I-X 罗马数字",
            "First Name / Last Name 中不能混入姓名后缀或 1-10 罗马数字",
        )
    if (
        SINGLE_LETTER_START_RE.search(value)
        or SINGLE_LETTER_MIDDLE_RE.search(value)
        or SINGLE_LETTER_END_RE.search(value)
    ):
        validator.add_failure(
            f"ID.{field_name}.no_single_letter_token",
            ctx,
            field_name,
            value,
            "不能在姓名开头/中间/结尾填单个英文字母加空格",
            "First Name / Last Name 中不能出现独立单字母片段",
        )


def validate_middle_name(validator, ctx, value: str) -> None:
    """
    模块三：校验 Middle Name。

    校验点：
    - Middle Name 可以为空。
    - 非空时不能包含连续两个或两个以上空格。
    - 非空时不能为 N、NA、None，占位值不区分大小写。
    """
    check_no_consecutive_spaces(validator, ctx, "Middle Name", value)
    if value and is_placeholder_value(value):
        validator.add_failure(
            "ID.Middle Name.not_placeholder",
            ctx,
            "Middle Name",
            value,
            "空值或非 N/NA/None",
            "Middle Name 可以为空，非空时不能填 N、NA、None，占位值不区分大小写",
        )


def validate_suffix(validator, ctx, value: str) -> None:
    """
    模块三：校验 Suffix 姓名后缀。

    校验点：
    - Suffix 可以为空。
    - 非空时不能包含连续两个或两个以上空格。
    - 非空时只能为 SR、JR、I、II、III、IV、V、VI、VII、VIII、IX、X。
    - 大小写不敏感，并兼容 SR. / JR. 末尾英文句点写法。
    """
    check_no_consecutive_spaces(validator, ctx, "Suffix", value)
    if value and normalize_suffix_value(value) not in NAME_SUFFIX_VALUES:
        validator.add_failure(
            "ID.Suffix.enum",
            ctx,
            "Suffix",
            value,
            "SR/SR./JR/JR./I/II/III/IV/V/VI/VII/VIII/IX/X，大小写不敏感",
            "Suffix 只能填写 SR、JR、SR.、JR. 或 1-10 罗马数字，大小写不敏感",
        )


def validate_certificate_dedupe(
    validator,
    ctx,
    storage,
    rule_prefix: str,
    field_label: str,
    cert_type: str,
    cert_number: str,
    provider_subject_no: str,
) -> None:
    """
    模块三：校验证件组合去重和同证件用户唯一性。

    校验字段组合：
    - Identification 1: Type + Identification 1: Number。
    - ID 1: Type + ID 1: Number。
    校验点：
    - 相同证件类型 + 证件号不能重复上报。
    - 相同证件类型 + 证件号不能对应两个不同的 Provider Subject No。
    - 出现相同证件但不同 Provider Subject No 时，提示同一用户只能上报一条 ID 记录。
    """
    dedupe_key = (cert_type, cert_number)
    previous = storage.get(dedupe_key)
    if previous:
        previous_row, previous_subject_no = previous
        if previous_subject_no and provider_subject_no and previous_subject_no != provider_subject_no:
            validator.add_failure(
                f"{rule_prefix}.same_cert_provider_subject_unique",
                ctx,
                field_label,
                f"{cert_type}/{cert_number}; Provider Subject No={provider_subject_no}",
                f"同一证件只能对应一个 Provider Subject No；首次行 {previous_row}，Provider Subject No={previous_subject_no}",
                f"{field_label} 相同但 Provider Subject No 不同，同一用户只能上报一条 ID 记录",
            )
        else:
            validator.add_failure(
                f"{rule_prefix}.unique",
                ctx,
                field_label,
                f"{cert_type}/{cert_number}",
                f"唯一；首次出现行 {previous_row}",
                f"{field_label} Type + Number 重复",
            )
    else:
        storage[dedupe_key] = (ctx.row_number, provider_subject_no)


def validate_identification_number(validator, ctx, identification_type: str, identification_number: str) -> None:
    """
    模块三：校验 Identification 1: Number 的证件号格式。

    校验点：
    - Identification 1: Type = 10 时，证件号必须为 12 位数字。
    - Identification 1: Type = 11 时，证件号必须为 10 位数字。
    - 其他类型当前只校验非空和字典，不额外限制号码格式。
    """
    if not identification_number:
        return
    if identification_type == "10":
        if len(identification_number) != 12 or not identification_number.isdigit():
            validator.add_failure(
                "ID.Identification 1: Number.tin_format",
                ctx,
                "Identification 1: Number",
                identification_number,
                "TIN 为 12 位数字",
                "TIN 号码应按需求补齐或截取为 12 位数字",
            )
    elif identification_type == "11":
        if len(identification_number) != 10 or not identification_number.isdigit():
            validator.add_failure(
                "ID.Identification 1: Number.sss_format",
                ctx,
                "Identification 1: Number",
                identification_number,
                "SSS 为 10 位数字",
                "SSS 号码必须为 10 位数字",
            )


def validate_id_record(validator, ctx) -> None:
    """
    模块三：校验 ID 用户身份记录。

    按字段组执行以下规则：
    - 基础字段：Record Type、Provider Code、Subject Reference Date 固定值/日期一致性。
    - 用户编号：Provider Subject No 必填、非负整数、ID 段唯一。
    - 称呼与性别：Title / Gender 字典值，以及 Gender 与 Title 的对应关系。
    - 姓名：First Name、Last Name 必填，Middle Name/Suffix 规则，连续空格、占位值、长度、后缀误填、单字母片段、数字校验。
    - 生日：Date of Birth 必填、DDMMYYYY 合法日期、按上报日计算年龄在 18 到 100 岁。
    - 婚姻状态：Civil Status 字典值。
    - 地址：Address 1/2 Type 固定值，FullAddress 必填及 CIC 可识别格式。
    - 证件：Identification 1 与 ID 1 至少一组不为空，类型字典、号码格式、证件组合去重。
    - 联系方式：Contact 1 Type 固定 3，Contact 1 Value 必填。
    - 可选日期：ID 1 IssueDate / ExpiryDate 有值时必须为合法 DDMMYYYY。
    """
    # 基础字段：记录类型、提供方代码、上报日期。
    validator.check_fixed(ctx, "Record Type", "ID")
    validator.check_fixed(ctx, "Provider Code", validator.PROVIDER_CODE)
    validator.ensure_report_date(ctx, "Subject Reference Date")

    # 用户编号：必填、非负整数、ID 段唯一，供 CI.Provider Subject No 做关联。
    provider_subject_no = validator.check_required(ctx, "Provider Subject No")
    provider_subject_value = validator.parse_decimal(provider_subject_no)
    if (
        provider_subject_value is None
        or provider_subject_value < 0
        or not validator.is_integral(provider_subject_value)
    ):
        validator.add_failure(
            "ID.Provider Subject No.format",
            ctx,
            "Provider Subject No",
            provider_subject_no,
            "非负整数",
            "Provider Subject No 必须是非负整数",
        )
    elif provider_subject_no in validator.id_subject_rows:
        validator.add_failure(
            "ID.Provider Subject No.unique",
            ctx,
            "Provider Subject No",
            provider_subject_no,
            f"唯一；首次出现行 {validator.id_subject_rows[provider_subject_no]}",
            "Provider Subject No 重复",
        )
    else:
        validator.id_subject_rows[provider_subject_no] = ctx.row_number

    # 称呼、姓名、性别：Title/Gender 字典及姓名内容规则。
    title = validator.check_enum(ctx, "Title", validator.TITLE_DOMAIN)
    first_name = validator.check_required(ctx, "First Name")
    middle_name = ctx.clean("Middle Name")
    last_name = validator.check_required(ctx, "Last Name")
    suffix = ctx.clean("Suffix")
    gender = validator.check_enum(ctx, "Gender", validator.GENDER_DOMAIN)
    if gender in validator.TITLE_BY_GENDER and title and title != validator.TITLE_BY_GENDER[gender]:
        validator.add_failure(
            "ID.Title.matches_gender",
            ctx,
            "Title",
            title,
            f"{gender} -> {validator.TITLE_BY_GENDER[gender]}",
            "Title 必须与 Gender 匹配：男 10，女 11",
        )
    validate_first_or_last_name(validator, ctx, "First Name", first_name)
    validate_first_or_last_name(validator, ctx, "Last Name", last_name)
    validate_middle_name(validator, ctx, middle_name)
    validate_suffix(validator, ctx, suffix)
    if first_name and any(ch.isdigit() for ch in first_name):
        validator.add_failure("ID.First Name.no_digit", ctx, "First Name", first_name, "不含数字", "姓名字段不应包含数字")
    if last_name and any(ch.isdigit() for ch in last_name):
        validator.add_failure("ID.Last Name.no_digit", ctx, "Last Name", last_name, "不含数字", "姓名字段不应包含数字")

    # 出生日期：必填、合法日期，并按上报日期计算年龄在 18-100 岁。
    birthday = validator.check_required_date(ctx, "Date of Birth")
    if birthday and validator.expected_report_date:
        age = validator.expected_report_date.year - birthday.year
        if (validator.expected_report_date.month, validator.expected_report_date.day) < (birthday.month, birthday.day):
            age -= 1
        if age < 18 or age > 100:
            validator.add_failure(
                "ID.Date of Birth.age_range",
                ctx,
                "Date of Birth",
                f"{validator.date_candidate_text(ctx.raw('Date of Birth'))}, age={age}",
                "18 <= age <= 100",
                "客户年龄不在需求范围内",
            )

    # 婚姻状态字典。
    validator.check_enum(ctx, "Civil Status", validator.CIVIL_STATUS_DOMAIN)
    # 地址字段：地址类型固定值，完整地址必填且符合 CIC 可识别格式。
    validator.check_fixed(ctx, "Address 1: Address Type", "MI")
    address_1 = validator.check_required(ctx, "Address 1: FullAddress")
    validate_address_text(validator, ctx, "Address 1: FullAddress", address_1)
    validator.check_fixed(ctx, "Address 2: Address Type", "AI")
    address_2 = validator.check_required(ctx, "Address 2: FullAddress")
    validate_address_text(validator, ctx, "Address 2: FullAddress", address_2)

    # 证件字段：Identification 1 / ID 1 至少一组，类型字典、号码格式和去重。
    identification_type = ctx.clean("Identification 1: Type")
    identification_number = ctx.clean("Identification 1: Number")
    id_type = ctx.clean("ID 1: Type")
    id_number = ctx.clean("ID 1: Number")
    has_identification = bool(identification_type or identification_number)
    has_id = bool(id_type or id_number)

    if not has_identification and not has_id:
        validator.add_failure(
            "ID.identification_or_id.required",
            ctx,
            "Identification 1 / ID 1",
            "",
            "至少一组证件类型+号码",
            "Identification 1 与 ID 1 不能同时为空",
        )

    if has_identification:
        validator.check_enum(ctx, "Identification 1: Type", validator.IDENTIFICATION_TYPE_DOMAIN)
        if not identification_number:
            validator.add_failure(
                "ID.Identification 1: Number.required",
                ctx,
                "Identification 1: Number",
                identification_number,
                "非空",
                "Identification 1 有类型时号码不能为空",
            )
        validate_identification_number(validator, ctx, identification_type, identification_number)
        if identification_type and identification_number:
            validate_certificate_dedupe(
                validator,
                ctx,
                validator.id_identification_rows,
                "ID.Identification 1",
                "Identification 1",
                identification_type,
                identification_number,
                provider_subject_no,
            )

    if has_id:
        validator.check_enum(ctx, "ID 1: Type", validator.ID_TYPE_DOMAIN)
        if not id_number:
            validator.add_failure("ID.ID 1: Number.required", ctx, "ID 1: Number", id_number, "非空", "ID 1 有类型时号码不能为空")
        if id_type and id_number:
            validate_certificate_dedupe(
                validator,
                ctx,
                validator.id_id_rows,
                "ID.ID 1",
                "ID 1",
                id_type,
                id_number,
                provider_subject_no,
            )

    # 联系方式：联系人类型固定为 3，手机号必填。
    validator.check_fixed(ctx, "Contact 1: Type", "3")
    validator.check_required(ctx, "Contact 1: Value")

    # 可选证件日期：非必填，有值时必须为合法 DDMMYYYY。
    for optional_date_field in ("ID 1: IssueDate", "ID 1: ExpiryDate"):
        validator.check_optional_date(ctx, optional_date_field)
