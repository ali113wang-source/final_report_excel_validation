"""模块 4：CI Record Type 资产/合同字段规则实现。"""

from decimal import Decimal


def expect_decimal_zero(validator, ctx, field_name: str, value) -> None:
    """
    模块四：校验 CI 结清状态下指定金额/期数字段必须为 0。

    校验字段：
    - Outstanding Payments Number。
    - Outstanding Balance。
    - Overdue Payments Number。
    - Overdue Payments Amount。
    """
    if value is None:
        return
    if value != 0:
        validator.add_failure(
            f"{ctx.record_type}.{field_name}.zero",
            ctx,
            field_name,
            value,
            "0",
            f"{field_name} 应为 0",
        )


def validate_contract_phase_logic(
    validator,
    ctx,
    phase: str,
    actual_date,
    planned_date,
    outstanding_payments_number,
    outstanding_balance,
    overdue_payments_number,
    overdue_payments_amount,
    overdue_days: str,
    last_payment_amount,
) -> None:
    """
    模块四：校验 AC / CA / CL 合同状态和日期、余额、逾期字段之间的关系。

    校验点：
    - AC 未结清状态下 Contract End Actual Date 必须为空。
    - CA/CL 结清状态下 Contract End Actual Date 必填。
    - CA 提前结清时实际结束日必须早于计划结束日。
    - CL 正常结清时实际结束日不能早于计划结束日。
    - CA/CL 结清状态下剩余期数、剩余金额、逾期期数、逾期金额必须为 0，Overdue Days 必须为 0。
    - CA 状态下 Last payment amount 必须大于 0。
    - AC 状态下 Outstanding Payments Number 必须大于 0。
    - Overdue Days 为 1-6 时 Overdue Payments Number 必须大于 0。
    """
    if not phase:
        return
    actual_text = ctx.clean("Contract End Actual Date")
    if phase == "AC" and actual_text:
        validator.add_failure(
            "CI.Contract End Actual Date.blank_when_active",
            ctx,
            "Contract End Actual Date",
            actual_text,
            "空",
            "AC 未结清状态下实际结束日期应为空",
        )
    if phase in {"CA", "CL"} and not actual_text:
        validator.add_failure(
            "CI.Contract End Actual Date.required_when_closed",
            ctx,
            "Contract End Actual Date",
            actual_text,
            "非空",
            "CA/CL 结清状态下实际结束日期必填",
        )
    if phase == "CL" and actual_date and planned_date and actual_date < planned_date:
        validator.add_failure(
            "CI.Contract Phase.CL.actual_gte_planned",
            ctx,
            "Contract Phase",
            f"phase={phase}, actual={validator.date_candidate_text(ctx.raw('Contract End Actual Date'))}",
            f"actual >= planned {validator.date_candidate_text(ctx.raw('Contract End Planned Date'))}",
            "CL 正常结清时实际结束日不能早于计划结束日",
        )
    if phase == "CA" and actual_date and planned_date and actual_date >= planned_date:
        validator.add_failure(
            "CI.Contract Phase.CA.actual_lt_planned",
            ctx,
            "Contract Phase",
            f"phase={phase}, actual={validator.date_candidate_text(ctx.raw('Contract End Actual Date'))}",
            f"actual < planned {validator.date_candidate_text(ctx.raw('Contract End Planned Date'))}",
            "CA 提前结清时实际结束日必须早于计划结束日",
        )

    if phase in {"CA", "CL"}:
        expect_decimal_zero(validator, ctx, "Outstanding Payments Number", outstanding_payments_number)
        expect_decimal_zero(validator, ctx, "Outstanding Balance", outstanding_balance)
        expect_decimal_zero(validator, ctx, "Overdue Payments Number", overdue_payments_number)
        expect_decimal_zero(validator, ctx, "Overdue Payments Amount", overdue_payments_amount)
        if overdue_days != "0":
            validator.add_failure(
                "CI.Overdue Days.zero_when_closed",
                ctx,
                "Overdue Days",
                overdue_days,
                "0",
                "结清状态下逾期天数描述必须为 0",
            )

    if phase == "CA" and last_payment_amount is not None and last_payment_amount <= 0:
        validator.add_failure(
            "CI.Last payment amount.positive_when_CA",
            ctx,
            "Last payment amount",
            last_payment_amount,
            "> 0",
            "CA 提前结清资产的 Last payment amount 必须大于 0",
        )

    if phase == "AC" and outstanding_payments_number is not None and outstanding_payments_number <= 0:
        validator.add_failure(
            "CI.Outstanding Payments Number.positive_when_active",
            ctx,
            "Outstanding Payments Number",
            outstanding_payments_number,
            "> 0",
            "AC 未结清状态下剩余未付款期数必须大于 0",
        )
    if overdue_days not in {"N", "0"} and overdue_payments_number is not None and overdue_payments_number <= 0:
        validator.add_failure(
            "CI.Overdue Payments Number.positive_when_overdue",
            ctx,
            "Overdue Payments Number",
            overdue_payments_number,
            "> 0",
            "存在逾期天数等级时逾期期数应大于 0",
        )


def validate_ci_record(validator, ctx) -> None:
    """
    模块四：校验 CI 合同 / 资产记录。

    按字段组执行以下规则：
    - 基础字段：Record Type、Provider Code、Contract Reference Date 固定值/日期一致性。
    - 用户关联：CI.Provider Subject No 必须存在于 ID.Provider Subject No。
    - 资产唯一性：Provider Contract No 必填且 CI 段唯一。
    - 合同固定值/字典：Role=B、Contract Type=12、Contract Phase in AC/CA/CL、Currency/Original Currency 字典。
    - 日期链路：合同开始、申请、计划结束、实际结束、最后还款、首次还款日期格式和先后关系。
    - 金额/期数字段：Financed Amount、Installments Number、Monthly Payment Amount、Last payment amount、Outstanding/Overdue 字段的数字、非负、整数规则。
    - 指标统计：累计 CI 金额类字段的总额、最大值、最小值、平均值，以及 Contract Phase 数量。
    - 金额关系：逾期期数不能超过剩余期数，逾期金额不能超过剩余余额，息费罚金额不超过本金 2.11 倍。
    - 状态关系：AC/CA/CL 与实际结束日、剩余金额、逾期金额、Last payment amount、Overdue Days 的关系。
    """
    # 基础字段：记录类型、提供方代码、合同参考日期。
    validator.check_fixed(ctx, "Record Type", "CI")
    validator.check_fixed(ctx, "Provider Code", validator.PROVIDER_CODE)
    validator.ensure_report_date(ctx, "Contract Reference Date")

    # 用户关联：CI 的 Provider Subject No 必须能在 ID 段找到。
    provider_subject_no = validator.check_required(ctx, "Provider Subject No")
    if provider_subject_no and provider_subject_no not in validator.id_subject_rows:
        validator.add_failure(
            "CI.Provider Subject No.exists_in_id",
            ctx,
            "Provider Subject No",
            provider_subject_no,
            "存在于 ID 段 Provider Subject No",
            "CI 关联的用户未在 ID 段上报",
        )

    # 资产唯一性和合同基础固定值。
    validator.check_fixed(ctx, "Role", "B")
    provider_contract_no = validator.check_required(ctx, "Provider Contract No")
    if provider_contract_no in validator.ci_contract_rows:
        validator.add_failure(
            "CI.Provider Contract No.unique",
            ctx,
            "Provider Contract No",
            provider_contract_no,
            f"唯一；首次出现行 {validator.ci_contract_rows[provider_contract_no]}",
            "CI 资产维度重复",
        )
    elif provider_contract_no:
        validator.ci_contract_rows[provider_contract_no] = ctx.row_number

    # 合同类型、合同阶段、币种：固定值或字典值校验。
    validator.check_fixed(ctx, "Contract Type", "12")
    phase = validator.check_enum(ctx, "Contract Phase", validator.ACTIVE_CONTRACT_PHASE_DOMAIN)
    if phase:
        validator.ci_phase_counts[phase] += 1
    validator.check_enum(ctx, "Currency", validator.CURRENCY_DOMAIN)
    validator.check_enum(ctx, "Original Currency", validator.CURRENCY_DOMAIN)

    # 日期字段：必填/可选日期格式，以及合同日期之间的顺序关系。
    start_date = validator.check_required_date(ctx, "Contract Start Date")
    request_date = validator.check_required_date(ctx, "Contract Request Date")
    planned_date = validator.check_required_date(ctx, "Contract End Planned Date")
    actual_date = validator.check_optional_date(ctx, "Contract End Actual Date")
    last_payment_date = validator.check_optional_date(ctx, "Last Payment Date")
    first_payment_date = validator.check_required_date(ctx, "First Payment Date")

    if start_date and request_date and start_date != request_date:
        validator.add_failure(
            "CI.Contract Start Date.equals_request_date",
            ctx,
            "Contract Start Date",
            validator.date_candidate_text(ctx.raw("Contract Start Date")),
            validator.date_candidate_text(ctx.raw("Contract Request Date")),
            "合同开始日期必须等于合同申请日期",
        )
    validator.check_date_order(ctx, "Contract Start Date", start_date, "<=", "First Payment Date", first_payment_date)
    validator.check_date_order(ctx, "First Payment Date", first_payment_date, "<=", "Contract End Planned Date", planned_date)
    validator.check_date_order(ctx, "Contract Start Date", start_date, "<=", "Contract End Planned Date", planned_date)
    validator.check_date_order(ctx, "Contract Start Date", start_date, "<=", "Contract End Actual Date", actual_date)
    validator.check_date_order(ctx, "Contract Start Date", start_date, "<=", "Last Payment Date", last_payment_date)
    if validator.expected_report_date:
        validator.check_date_not_after_report(ctx, "Contract Start Date", start_date)
        validator.check_date_not_after_report(ctx, "Contract End Actual Date", actual_date)
        validator.check_date_not_after_report(ctx, "Last Payment Date", last_payment_date)

    # 金额和期数字段：数字格式、最小值、整数规则。
    financed_amount = validator.check_decimal(ctx, "Financed Amount", min_value=Decimal("0.01"))
    installments_number = validator.check_decimal(ctx, "Installments Number", min_value=Decimal("1"), integral=True)
    validator.check_fixed(ctx, "Transaction Type / Sub-facility", "DL")
    validator.check_fixed(ctx, "Payment Periodicity", "I")
    validator.check_fixed(ctx, "Payment Method", "CAD")
    monthly_payment_amount = validator.check_decimal(ctx, "Monthly Payment Amount", min_value=Decimal("0.01"))
    last_payment_amount = validator.check_decimal(ctx, "Last payment amount", min_value=Decimal("0"))
    outstanding_payments_number = validator.check_decimal(ctx, "Outstanding Payments Number", min_value=Decimal("0"), integral=True)
    outstanding_balance = validator.check_decimal(ctx, "Outstanding Balance", min_value=Decimal("0"))
    overdue_payments_number = validator.check_decimal(ctx, "Overdue Payments Number", min_value=Decimal("0"), integral=True)
    overdue_payments_amount = validator.check_decimal(ctx, "Overdue Payments Amount", min_value=Decimal("0"))
    overdue_days = validator.check_enum(ctx, "Overdue Days", validator.OVERDUE_DAYS_DOMAIN)

    # 模块六输出需要的 CI 指标统计：总金额、最大值、最小值、平均值。
    validator.ci_numeric_stats["Financed Amount"].add(financed_amount)
    validator.ci_numeric_stats["Installments Number"].add(installments_number)
    validator.ci_numeric_stats["Monthly Payment Amount"].add(monthly_payment_amount)
    validator.ci_numeric_stats["Outstanding Balance"].add(outstanding_balance)
    validator.ci_numeric_stats["Overdue Payments Amount"].add(overdue_payments_amount)

    # 期数和余额关系：剩余、逾期字段不能超过对应上限。
    if installments_number is not None and outstanding_payments_number is not None:
        if outstanding_payments_number > installments_number:
            validator.add_failure(
                "CI.Outstanding Payments Number.max_installments",
                ctx,
                "Outstanding Payments Number",
                outstanding_payments_number,
                f"<= {installments_number}",
                "剩余未付款期数不能超过总期数",
            )
    if outstanding_payments_number is not None and overdue_payments_number is not None:
        if overdue_payments_number > outstanding_payments_number:
            validator.add_failure(
                "CI.Overdue Payments Number.max_outstanding",
                ctx,
                "Overdue Payments Number",
                overdue_payments_number,
                f"<= {outstanding_payments_number}",
                "逾期期数不能超过剩余未付款期数",
            )
    if outstanding_balance is not None and overdue_payments_amount is not None:
        if overdue_payments_amount > outstanding_balance:
            validator.add_failure(
                "CI.Overdue Payments Amount.max_outstanding_balance",
                ctx,
                "Overdue Payments Amount",
                overdue_payments_amount,
                f"<= {outstanding_balance}",
                "逾期金额不能超过剩余未付款金额",
            )
    # 金额上限：月还款金额和最近一次付款金额不能超过本金 2.11 倍。
    if financed_amount is not None:
        cap = financed_amount * Decimal("2.11")
        if monthly_payment_amount is not None and monthly_payment_amount > cap:
            validator.add_failure(
                "CI.Monthly Payment Amount.principal_cap",
                ctx,
                "Monthly Payment Amount",
                monthly_payment_amount,
                f"<= {cap}",
                "月还款金额超过本金 2.11 倍上限",
            )
        if last_payment_amount is not None and last_payment_amount > cap:
            validator.add_failure(
                "CI.Last payment amount.principal_cap",
                ctx,
                "Last payment amount",
                last_payment_amount,
                f"<= {cap}",
                "最近一次付款金额超过本金 2.11 倍上限",
            )

    # 合同状态逻辑：AC/CA/CL 与结清日期、剩余金额、逾期金额等字段的关系。
    validate_contract_phase_logic(
        validator=validator,
        ctx=ctx,
        phase=phase,
        actual_date=actual_date,
        planned_date=planned_date,
        outstanding_payments_number=outstanding_payments_number,
        outstanding_balance=outstanding_balance,
        overdue_payments_number=overdue_payments_number,
        overdue_payments_amount=overdue_payments_amount,
        overdue_days=overdue_days,
        last_payment_amount=last_payment_amount,
    )
