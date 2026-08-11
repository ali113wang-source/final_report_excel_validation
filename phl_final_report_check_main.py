"""菲律宾 CIC 最终上报 Excel 校验统一入口。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Optional, Sequence

PROJECT_ROOT = Path(__file__).resolve().parents[4]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

try:
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_check_config import (
        DEFAULT_SHEET_NAME,
        FinalReportCheckConfig,
    )
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_check_module6_output import (
        build_result_payload,
    )
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_excel_validator import (
        PhlFinalReportExcelValidator,
        parse_report_date,
    )
except ImportError:
    from phl_final_report_check_config import DEFAULT_SHEET_NAME, FinalReportCheckConfig
    from phl_final_report_check_module6_output import build_result_payload
    from phl_final_report_excel_validator import PhlFinalReportExcelValidator, parse_report_date


def run_final_report_check(excel_path: Path, config: Optional[FinalReportCheckConfig] = None):
    """统一执行入口：按配置运行所有模块规则。"""
    actual_config = config or FinalReportCheckConfig()
    expected_report_date_text = None
    expected_report_date = None
    if actual_config.report_date:
        expected_report_date_text, expected_report_date = parse_report_date(actual_config.report_date)

    validator = PhlFinalReportExcelValidator(
        sheet_name=actual_config.sheet_name,
        expected_report_date_text=expected_report_date_text,
        expected_report_date=expected_report_date,
        max_samples_per_rule=actual_config.max_samples_per_rule,
    )
    validator.validate(excel_path)
    return validator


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

    failures_csv = Path(args.failures_csv).expanduser() if args.failures_csv else None
    config = FinalReportCheckConfig(
        sheet_name=args.sheet,
        report_date=args.report_date,
        failures_csv=failures_csv,
        max_samples_per_rule=args.max_samples_per_rule,
        show_samples=args.show_samples,
    )
    validator = run_final_report_check(excel_path, config)
    if failures_csv:
        build_result_payload(excel_path.name, validator, csv_path=failures_csv)
        print(f"\n异常样例 CSV 已写入: {failures_csv}")

    validator.print_summary(sample_limit=config.show_samples)
    return 1 if validator.failures.total_failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
