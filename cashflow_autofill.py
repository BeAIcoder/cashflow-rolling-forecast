#!/usr/bin/env python3
"""
现金流滚动预测表自动填报工具

默认能力：
1. 自动识别数据源目录中的银行存款辅助明细账与现金流模板。
2. 按 X 月实际口径对银行流水做分类，自动回填模板。
3. 自动从上月模板滚动填充计划列数据至新模板。
4. 生成汇总、明细与 Markdown 报告，方便复核和继续调规则。
"""

from __future__ import annotations

import argparse
import math
import re
import shutil
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


BANK_LEDGER_COLUMNS = [
    "科目编码",
    "科目名称",
    "日期",
    "核算账簿",
    "凭证号",
    "摘要",
    "计量单位",
    "对方科目编码",
    "对方科目名称",
    "单价",
    "借方数量",
    "借方本币",
    "贷方数量",
    "贷方本币",
    "方向",
    "余额数量",
    "余额平均单价",
    "余额本币",
    "来源应用",
]

EXCLUDED_TEXTS = [
    "期初余额",
    "本月合计",
    "本年累计",
    "期末余额",
]

EXCLUSION_KEYWORDS = [
    "内部单位",
    "资金划拨",
]

DEFAULT_INCOME_POLICY = "whole_lease_operator"
DEFAULT_OWNER_LEDGER_KEYWORDS = ["项目"]
DEFAULT_OPERATOR_LEDGER_KEYWORDS = ["商业管理有限公司"]
FORMAL_TEMPLATE_KEYWORDS = ["上月提交", "现金流量", "滚动预测"]
INCOME_POLICY_LABELS = {
    "whole_lease_operator": "整租项目（经营收入归乙方）",
    "split_by_ledger": "按账簿识别甲方/乙方",
}

MANAGED_ROW_KEYS = [
    "甲方（业主方）|租金及物业",
    "甲方（业主方）|其他业务收入",
    "乙方（云泰方）|租金/物业",
    "乙方（云泰方）|联营收入",
    "乙方（云泰方）|管理费收入",
    "乙方（云泰方）|其他业务收入",
    "乙方（云泰方）|保证金收入",
    "公共事业费",
    "工程成本",
    "物业成本",
    "人工成本",
    "行政费用",
    "企划费用",
    "联营支出",
    "税金支出",
    "其他业务支出",
    "保证金支出",
    "工程改造支出",
    "租金支出",
]

PRIMARY_RULES = [
    {
        "kind": "income",
        "category_name": "委托管理费收入",
        "include_any": ["委托管理费"],
    },
    {
        "kind": "income",
        "category_name": "联营收入",
        "include_any": ["联营"],
    },
    {
        "kind": "income",
        "category_name": "主营业务收入",
        "include_any": ["租金", "综合管理费", "物业", "固定点位", "待清算商户款项", "POS"],
    },
    {
        "kind": "income",
        "category_name": "其他业务收入",
        "include_any": ["燃气", "利息", "营业外", "利得", "结息"],
    },
    {
        "kind": "income",
        "category_name": "保证金收入",
        "include_any": ["保证金", "押金"],
    },
    {
        "kind": "income",
        "category_name": "主营业务收入",
        "include_any": ["收到（", "收到("],
        "exclude_any": ["保证金", "押金", "利息", "结息", "误打款退回"],
    },
    {
        "kind": "expense",
        "row_key": "人工成本",
        "category_name": "人工成本",
        "include_any": ["外委", "外包"],
    },
    {
        "kind": "expense",
        "row_key": "人工成本",
        "category_name": "人工成本",
        "include_any": ["工资", "薪酬", "社保", "公积金", "福利", "补偿金", "餐费", "工会费", "工会经费"],
    },
    {
        "kind": "expense",
        "row_key": "行政费用",
        "category_name": "行政费用",
        "include_any": ["租赁押金", "宿舍押金", "员工宿舍押金"],
    },
    {
        "kind": "expense",
        "row_key": "行政费用",
        "category_name": "行政费用",
        "include_any": ["租赁合同中介费", "租房中介费", "房屋中介费", "宿舍中介费"],
        "exclude_any": ["保证金", "押金"],
    },
    {
        "kind": "expense",
        "row_key": "人工成本",
        "category_name": "人工成本",
        "include_any": ["员工宿舍", "宿舍租赁合同", "宿舍房租"],
        "exclude_any": ["保证金", "押金"],
    },
    {
        "kind": "expense",
        "row_key": "租金支出",
        "category_name": "业主租金支出",
        "include_any": ["业主租金", "业主方租金", "场地租金", "项目场地租金", "房屋租金", "整租租金", "业主整租租金"],
        "exclude_any": ["宿舍", "保证金", "押金"],
    },
    {
        "kind": "expense",
        "row_key": "保证金支出",
        "category_name": "保证金支出",
        "include_any": ["保证金", "押金"],
    },
    {
        "kind": "expense",
        "row_key": "工程改造支出",
        "category_name": "工程改造支出",
        "include_any": ["工程改造", "装修", "使用权资产"],
        "exclude_any": ["折旧"],
    },
    {
        "kind": "expense",
        "row_key": "公共事业费",
        "category_name": "公共事业费",
        "include_any": ["燃气", "供用气", "燃气费"],
    },
    {
        "kind": "expense",
        "row_key": "工程改造支出",
        "category_name": "工程改造支出",
        "include_all": ["茶马"],
        "include_any": ["消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复"],
        "exclude_any": ["绿化", "排水许可", "排水许可证", "物业服务费", "城投物业", "燃气", "烟道清洗"],
    },
    {
        "kind": "expense",
        "row_key": "工程成本",
        "category_name": "工程成本",
        "include_all": ["园城"],
        "include_any": ["消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复"],
        "exclude_any": ["绿化", "排水许可", "排水许可证", "物业服务费", "城投物业", "燃气", "烟道清洗"],
    },
    {
        "kind": "expense",
        "row_key": "其他业务支出",
        "category_name": "其他业务支出",
        "include_any": [
            "信息系统",
            "系统服务",
            "软件服务",
            "软件使用费",
            "系统维护",
            "运维服务",
            "信息化服务",
            "信息化",
        ],
    },
    {
        "kind": "expense",
        "row_key": "其他业务支出",
        "category_name": "其他业务支出",
        "include_any": [
            "银行手续费",
            "金融机构手续费",
            "银企直联手续费",
            "刷卡手续费",
            "POS手续费",
            "手续费",
        ],
        "exclude_any": ["水费", "电费", "水电", "燃气"],
    },
    {
        "kind": "expense",
        "row_key": "其他业务支出",
        "category_name": "其他业务支出",
        "include_any": [
            "预收租金综合管理费",
            "预收的租金综合管理费",
            "预收租金",
            "预收综合管理费",
            "未知款项退回",
            "待确认款项退回",
            "误打款退回",
            "诚意金",
            "意向金",
            "预缴租金",
        ],
    },
    {
        "kind": "expense",
        "row_key": "物业成本",
        "category_name": "物业成本",
        "include_any": ["绿化养护", "排水许可", "排水许可证", "物业服务费", "城投物业"],
    },
    {
        "kind": "expense",
        "row_key": "物业成本",
        "category_name": "物业成本",
        "include_any": ["工程物业部", "烟道清洗"],
        "exclude_any": ["燃气", "供用气", "燃气费", "消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复"],
    },
    {
        "kind": "expense",
        "row_key": "工程成本",
        "category_name": "工程成本",
        "include_any": ["工程", "烟道"],
        "exclude_any": ["工程改造", "工程物业部", "烟道清洗", "物业"],
    },
    {
        "kind": "expense",
        "row_key": "物业成本",
        "category_name": "物业成本",
        "include_any": ["物业", "保洁", "绿化", "保安", "维保"],
    },
    {
        "kind": "expense",
        "row_key": "行政费用",
        "category_name": "行政费用",
        "include_any": ["差旅", "办公", "快递", "诉讼", "报销"],
    },
    {
        "kind": "expense",
        "row_key": "税金支出",
        "category_name": "税金支出",
        "include_any": ["税", "个税", "所得税"],
    },
    {
        "kind": "expense",
        "row_key": "公共事业费",
        "category_name": "公共事业费",
        "include_any": ["水费", "电费", "水电", "燃气"],
    },
    {
        "kind": "expense",
        "row_key": "企划费用",
        "category_name": "企划费用",
        "include_any": ["企划", "宣传", "广告", "活动", "锦旗"],
    },
    {
        "kind": "expense",
        "row_key": "联营支出",
        "category_name": "联营支出",
        "include_any": ["联营"],
    },
]

CSV_RULE_ROW_MAP = {
    ("income", "主营业务收入"): "乙方（云泰方）|租金/物业",
    ("income", "租金收入"): "乙方（云泰方）|租金/物业",
    ("income", "综合管理费收入"): "乙方（云泰方）|租金/物业",
    ("income", "委托管理费收入"): "乙方（云泰方）|管理费收入",
    ("income", "其他业务收入"): "乙方（云泰方）|其他业务收入",
    ("income", "保证金收入"): "乙方（云泰方）|保证金收入",
    ("income", "利息收入"): "乙方（云泰方）|其他业务收入",
    ("income", "利得收入"): "乙方（云泰方）|其他业务收入",
    ("income", "营业外收入"): "乙方（云泰方）|其他业务收入",
    ("expense", "公共事业费"): "公共事业费",
    ("expense", "工程成本"): "工程成本",
    ("expense", "物业成本"): "物业成本",
    ("expense", "人工成本"): "人工成本",
    ("expense", "行政费用"): "行政费用",
    ("expense", "运营企划费用"): "企划费用",
    ("expense", "税金支出"): "税金支出",
    ("expense", "其他业务支出"): "其他业务支出",
    ("expense", "保证金支出"): "保证金支出",
    ("expense", "工程改造支出"): "工程改造支出",
    ("expense", "业主租金支出"): "租金支出",
}

GENERIC_ACCOUNT_RULE_VALUES = {
    "应付账款",
    "管理费用",
    "其他应收款",
}

EXPENSE_CSV_ROW_MAP = {
    "公共事业费": "公共事业费",
    "工程成本": "工程成本",
    "物业成本": "物业成本",
    "人工成本": "人工成本",
    "行政费用": "行政费用",
    "运营企划费用": "企划费用",
    "税金支出": "税金支出",
    "其他业务支出": "其他业务支出",
    "保证金支出": "保证金支出",
    "工程改造支出": "工程改造支出",
    "业主租金支出": "租金支出",
}

OPERATOR_INCOME_ROW_MAP = {
    "主营业务收入": "乙方（云泰方）|租金/物业",
    "租金收入": "乙方（云泰方）|租金/物业",
    "综合管理费收入": "乙方（云泰方）|租金/物业",
    "联营收入": "乙方（云泰方）|联营收入",
    "委托管理费收入": "乙方（云泰方）|管理费收入",
    "其他业务收入": "乙方（云泰方）|其他业务收入",
    "利息收入": "乙方（云泰方）|其他业务收入",
    "利得收入": "乙方（云泰方）|其他业务收入",
    "营业外收入": "乙方（云泰方）|其他业务收入",
    "保证金收入": "乙方（云泰方）|保证金收入",
}

WHOLE_LEASE_INCOME_ROW_MAP = {
    "主营业务收入": "乙方（云泰方）|租金/物业",
    "租金收入": "乙方（云泰方）|租金/物业",
    "综合管理费收入": "乙方（云泰方）|租金/物业",
    "其他业务收入": "乙方（云泰方）|租金/物业",
    "利息收入": "乙方（云泰方）|租金/物业",
    "利得收入": "乙方（云泰方）|租金/物业",
    "营业外收入": "乙方（云泰方）|租金/物业",
    "联营收入": "乙方（云泰方）|联营收入",
    "委托管理费收入": "乙方（云泰方）|管理费收入",
    "保证金收入": "乙方（云泰方）|保证金收入",
}

OWNER_RENT_LIKE_CATEGORIES = {
    "主营业务收入",
    "租金收入",
    "综合管理费收入",
    "联营收入",
    "委托管理费收入",
}


@dataclass
class SourceFiles:
    bank_file: Path
    template_file: Path
    rules_file: Path
    voucher_file: Path | None = None
    fssc_file: Path | None = None
    prev_template_file: Path | None = None


@dataclass
class RunConfig:
    base_dir: Path
    source_dir: Path
    output_dir: Path
    bank_file: Path | None = None
    template_file: Path | None = None
    rules_file: Path | None = None
    actual_month: int = 0
    ledger_include: list[str] = field(default_factory=list)
    ledger_exclude: list[str] = field(default_factory=list)
    income_policy: str = DEFAULT_INCOME_POLICY
    owner_ledger_keywords: list[str] = field(default_factory=lambda: DEFAULT_OWNER_LEDGER_KEYWORDS.copy())
    operator_ledger_keywords: list[str] = field(default_factory=lambda: DEFAULT_OPERATOR_LEDGER_KEYWORDS.copy())
    prev_template_file: Path | None = None


@dataclass
class RunResult:
    source_files: SourceFiles
    workbook_output: Path
    report_output: Path
    audit_output: Path
    summary_df: pd.DataFrame
    template_fill_df: pd.DataFrame
    variance_df: pd.DataFrame
    manual_review_df: pd.DataFrame
    classified_df: pd.DataFrame
    actual_column_name: str


def default_actual_month() -> int:
    today = datetime.now()
    return 12 if today.month == 1 else today.month - 1


def get_app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def parse_args() -> argparse.Namespace:
    script_dir = get_app_base_dir()
    parser = argparse.ArgumentParser(description="自动填报现金流滚动预测模板。")
    parser.add_argument("--base-dir", type=Path, default=script_dir, help="项目根目录，默认脚本所在目录。")
    parser.add_argument("--source-dir", type=Path, help="数据源目录，默认 <base-dir>/数据源。")
    parser.add_argument("--output-dir", type=Path, help="输出目录，默认 <base-dir>/output。")
    parser.add_argument("--bank-file", type=Path, help="手动指定银行存款辅助明细账文件。")
    parser.add_argument("--template-file", type=Path, help="手动指定现金流模板文件。")
    parser.add_argument("--rules-file", type=Path, help="手动指定分类规则 CSV。")
    parser.add_argument(
        "--actual-month",
        type=int,
        default=default_actual_month(),
        help="需要回填“X月实际”的月份，默认取当前日期的上一个月份。",
    )
    parser.add_argument(
        "--income-policy",
        choices=sorted(INCOME_POLICY_LABELS),
        default=DEFAULT_INCOME_POLICY,
        help="收入归属口径。whole_lease_operator=整租项目经营收入归乙方；split_by_ledger=按甲乙方账簿关键字识别。",
    )
    parser.add_argument(
        "--ledger-include",
        nargs="*",
        default=[],
        help="只保留包含指定关键字的核算账簿，可传多个值。",
    )
    parser.add_argument(
        "--ledger-exclude",
        nargs="*",
        default=[],
        help="排除包含指定关键字的核算账簿，可传多个值。",
    )
    parser.add_argument(
        "--owner-ledger-keywords",
        nargs="*",
        default=DEFAULT_OWNER_LEDGER_KEYWORDS,
        help="用于识别甲方账簿的关键字，默认：项目。",
    )
    parser.add_argument(
        "--operator-ledger-keywords",
        nargs="*",
        default=DEFAULT_OPERATOR_LEDGER_KEYWORDS,
        help="用于识别乙方账簿的关键字，默认：商业管理有限公司。",
    )
    parser.add_argument(
        "--prev-template",
        type=Path,
        help="上月现金流量滚动预测模板文件，用于滚动填充计划列数据。",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    config = RunConfig(
        base_dir=args.base_dir.resolve(),
        source_dir=(args.source_dir or (args.base_dir / "数据源")).resolve(),
        output_dir=(args.output_dir or (args.base_dir / "output")).resolve(),
        bank_file=args.bank_file.resolve() if args.bank_file else None,
        template_file=args.template_file.resolve() if args.template_file else None,
        rules_file=args.rules_file.resolve() if args.rules_file else None,
        actual_month=args.actual_month or default_actual_month(),
        ledger_include=[item for item in args.ledger_include if item],
        ledger_exclude=[item for item in args.ledger_exclude if item],
        income_policy=args.income_policy,
        owner_ledger_keywords=[item for item in args.owner_ledger_keywords if item],
        operator_ledger_keywords=[item for item in args.operator_ledger_keywords if item],
        prev_template_file=args.prev_template.resolve() if args.prev_template else None,
    )
    result = run_autofill(config)
    print("自动填报完成")
    print(f"输出文件: {result.workbook_output}")
    print(f"复核工作簿: {result.audit_output}")
    print(f"报告文件: {result.report_output}")
    return 0


def run_autofill(config: RunConfig) -> RunResult:
    if not config.actual_month:
        config.actual_month = default_actual_month()
    config.output_dir.mkdir(parents=True, exist_ok=True)

    source_files = discover_source_files(
        base_dir=config.base_dir,
        source_dir=config.source_dir,
        bank_file=config.bank_file,
        template_file=config.template_file,
        rules_file=config.rules_file,
        prev_template_file=config.prev_template_file,
    )
    if source_files.prev_template_file:
        print(f"发现上月模板: {source_files.prev_template_file.name}")
    else:
        print("未发现上月模板，跳过计划列滚动填充")

    transactions = read_bank_ledger(source_files.bank_file)
    voucher_df = read_voucher_list(source_files.voucher_file)
    transactions = enrich_transactions_with_voucher_context(transactions, voucher_df)
    transactions = filter_ledgers(
        transactions,
        includes=config.ledger_include,
        excludes=config.ledger_exclude,
    )

    rule_table = load_rule_table(source_files.rules_file)
    classified = classify_transactions(transactions, rule_table, config)
    fssc_df = read_fssc_payments(source_files.fssc_file)
    classified = enrich_with_auxiliary_checks(classified, voucher_df, fssc_df)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    workbook_output = config.output_dir / f"现金流量滚动预测_已填报_{timestamp}.xlsx"
    report_output = config.output_dir / f"现金流量滚动预测填报报告_{timestamp}.md"
    audit_output = config.output_dir / f"现金流量滚动预测_计算取数复核_{timestamp}.xlsx"

    shutil.copy2(source_files.template_file, workbook_output)

    roll_records = roll_forward_plan_data(
        current_workbook_path=workbook_output,
        prev_template_path=source_files.prev_template_file,
        actual_month=config.actual_month,
    )
    if roll_records["主表"] or roll_records["副表"] or roll_records["期末应收"]:
        total_main = len(roll_records["主表"])
        total_sub = len(roll_records["副表"])
        total_end = len(roll_records["期末应收"])
        print(f"计划列滚动填充完成: 主表{total_main}格, 副表{total_sub}格, 期末应收{total_end}格")

    summary_df, template_fill_df, variance_df, manual_review_df, actual_column_name = write_output_workbook(
        template_path=source_files.template_file,
        output_path=workbook_output,
        classified_df=classified,
        actual_month=config.actual_month,
        income_policy=config.income_policy,
    )
    write_markdown_report(
        report_path=report_output,
        source_files=source_files,
        workbook_output=workbook_output,
        audit_output=audit_output,
        actual_column_name=actual_column_name,
        summary_df=summary_df,
        template_fill_df=template_fill_df,
        variance_df=variance_df,
        manual_review_df=manual_review_df,
        classified_df=classified,
        ledger_includes=config.ledger_include,
        ledger_excludes=config.ledger_exclude,
        income_policy=config.income_policy,
        owner_ledger_keywords=config.owner_ledger_keywords,
        operator_ledger_keywords=config.operator_ledger_keywords,
    )
    write_audit_workbook(
        output_path=audit_output,
        source_files=source_files,
        actual_column_name=actual_column_name,
        classified_df=classified,
        summary_df=summary_df,
        template_fill_df=template_fill_df,
        variance_df=variance_df,
        manual_review_df=manual_review_df,
        voucher_df=voucher_df,
        fssc_df=fssc_df,
        income_policy=config.income_policy,
    )

    return RunResult(
        source_files=source_files,
        workbook_output=workbook_output,
        report_output=report_output,
        audit_output=audit_output,
        summary_df=summary_df,
        template_fill_df=template_fill_df,
        variance_df=variance_df,
        manual_review_df=manual_review_df,
        classified_df=classified,
        actual_column_name=actual_column_name,
    )


def discover_source_files(
    base_dir: Path,
    source_dir: Path,
    bank_file: Path | None,
    template_file: Path | None,
    rules_file: Path | None,
    prev_template_file: Path | None = None,
) -> SourceFiles:
    bank_path = resolve_optional_file(bank_file, source_dir, ["银行存款辅助明细账"], [".xlsx", ".xls"])
    template_path = resolve_template_file(template_file, base_dir, source_dir)
    rules_path = resolve_optional_file(rules_file, base_dir, ["分类规则"], [".csv"])
    voucher_path = find_first_file(source_dir, ["凭证列表"], [".xlsx", ".xls"])
    fssc_path = find_first_file(source_dir, ["fssc"], [".xlsx", ".xls"])

    prev_template_path: Path | None = None
    if prev_template_file:
        prev_template_path = prev_template_file
    else:
        prev_template_path = find_prev_template(source_dir, template_path)

    return SourceFiles(
        bank_file=bank_path,
        template_file=template_path,
        rules_file=rules_path,
        voucher_file=voucher_path,
        fssc_file=fssc_path,
        prev_template_file=prev_template_path,
    )


def resolve_template_file(explicit_file: Path | None, base_dir: Path, source_dir: Path) -> Path:
    if explicit_file:
        return explicit_file.resolve()

    source_template = find_preferred_template_in_source(source_dir)
    if source_template is not None:
        return source_template

    formal_template = find_first_file_from_dirs([base_dir], FORMAL_TEMPLATE_KEYWORDS, [".xlsx"])
    if formal_template is not None:
        return formal_template

    template_search_dirs = [source_dir, base_dir / "模板", base_dir]
    template_path = find_first_file_from_dirs(template_search_dirs, ["现金流量", "滚动预测", "模板"], [".xlsx"])
    if template_path is None:
        raise FileNotFoundError("未找到现金流模板文件。")
    return template_path


def find_preferred_template_in_source(source_dir: Path) -> Path | None:
    if not source_dir.exists():
        return None

    candidates = [
        path
        for path in source_dir.glob("*.xlsx")
        if "现金流量" in path.name and "滚动预测" in path.name and "用来比对" not in path.name
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
    return candidates[0].resolve()


def find_prev_template(source_dir: Path, current_template: Path) -> Path | None:
    if not source_dir.exists():
        return None

    candidates = [
        path
        for path in source_dir.glob("*.xlsx")
        if "现金流量" in path.name and "滚动预测" in path.name and "用来比对" in path.name
    ]
    if candidates:
        candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
        return candidates[0].resolve()

    parent_dir = source_dir.parent
    if parent_dir.exists():
        parent_candidates = [
            path
            for path in parent_dir.glob("*.xlsx")
            if "现金流量" in path.name and "滚动预测" in path.name
            and path.resolve() != current_template.resolve()
        ]
        if parent_candidates:
            parent_candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
            return parent_candidates[0].resolve()

    return None


def resolve_optional_file(
    explicit_file: Path | None,
    default_dir: Path | None,
    required_keywords: list[str],
    suffixes: list[str],
    search_dirs: list[Path] | None = None,
) -> Path:
    if explicit_file:
        return explicit_file.resolve()

    if search_dirs is None:
        if default_dir is None:
            raise FileNotFoundError("未提供搜索目录。")
        search_dirs = [default_dir]

    file_path = find_first_file_from_dirs(search_dirs, required_keywords, suffixes)
    if file_path is None:
        raise FileNotFoundError(f"未找到文件，关键字={required_keywords}，扩展名={suffixes}")
    return file_path


def find_first_file(directory: Path, keywords: list[str], suffixes: list[str]) -> Path | None:
    return find_first_file_from_dirs([directory], keywords, suffixes)


def find_first_file_from_dirs(
    directories: Iterable[Path],
    keywords: list[str],
    suffixes: list[str],
) -> Path | None:
    suffixes_normalized = {suffix.lower() for suffix in suffixes}

    for directory in directories:
        if not directory.exists():
            continue
        candidates: list[Path] = []
        for path in directory.rglob("*"):
            if not path.is_file():
                continue
            if path.suffix.lower() not in suffixes_normalized:
                continue
            name = path.name.lower()
            if all(keyword.lower() in name for keyword in keywords):
                candidates.append(path)

        if candidates:
            candidates.sort(key=lambda item: (len(item.name), item.name))
            return candidates[0].resolve()

    return None


def read_bank_ledger(path: Path) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=0, header=None)
    header_row = detect_bank_ledger_header_row(raw)
    headers = [str(value).strip() if pd.notna(value) else "" for value in raw.iloc[header_row].tolist()]
    data = raw.iloc[header_row + 1 :].copy()
    data = data.iloc[:, : len(headers)]
    data.columns = headers
    data = normalize_bank_ledger_columns(data)
    data = data[data["日期"].notna()].copy()

    for column in ["借方本币", "贷方本币", "余额本币"]:
        data[column] = pd.to_numeric(data[column], errors="coerce").fillna(0.0)

    data["摘要"] = data["摘要"].astype(str).str.strip()
    data = data[~data["摘要"].isin(EXCLUDED_TEXTS)].copy()

    data["kind"] = data.apply(detect_cash_direction, axis=1)
    data = data[data["kind"].isin(["income", "expense"])].copy()
    data["amount_yuan"] = data.apply(
        lambda row: row["借方本币"] if row["kind"] == "income" else row["贷方本币"],
        axis=1,
    )
    data["日期"] = pd.to_datetime(data["日期"], errors="coerce")
    data = data[data["日期"].notna()].copy()
    return data


def detect_bank_ledger_header_row(raw: pd.DataFrame) -> int:
    required = {"日期", "核算账簿", "凭证号", "摘要"}
    for index in range(min(len(raw), 40)):
        row_values = {str(value).strip() for value in raw.iloc[index].tolist() if pd.notna(value)}
        if required.issubset(row_values) and {"借方本币", "贷方本币"}.issubset(row_values):
            return index
    raise ValueError("未识别到银行辅助明细账表头，请检查导出格式。")


def normalize_bank_ledger_columns(data: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        "本币余额": "余额本币",
    }
    normalized = data.rename(columns=rename_map).copy()

    required_defaults = {
        "科目编码": "",
        "科目名称": "",
        "日期": pd.NaT,
        "核算账簿": "",
        "凭证号": "",
        "摘要": "",
        "对方科目编码": "",
        "对方科目名称": "",
        "借方本币": 0.0,
        "贷方本币": 0.0,
        "方向": "",
        "余额本币": 0.0,
        "来源应用": "",
    }
    for column, default in required_defaults.items():
        if column not in normalized.columns:
            normalized[column] = default

    return normalized[list(required_defaults.keys())].copy()


def enrich_transactions_with_voucher_context(df: pd.DataFrame, voucher_df: pd.DataFrame) -> pd.DataFrame:
    enriched = df.copy()
    enriched["凭证号标准"] = enriched["凭证号"].apply(normalize_voucher_number)
    enriched["凭证分录摘要"] = ""
    enriched["凭证辅助摘要"] = ""
    if voucher_df.empty:
        return enriched

    voucher_context = (
        voucher_df.groupby(["核算账簿", "凭证号标准"], dropna=False)
        .agg(
            凭证分录摘要=("分录摘要", join_unique_text),
            凭证辅助摘要=("凭证摘要", join_unique_text),
        )
        .reset_index()
    )
    enriched = enriched.merge(voucher_context, how="left", on=["核算账簿", "凭证号标准"], suffixes=("", "_v"))
    for column in ["凭证分录摘要", "凭证辅助摘要"]:
        enriched[column] = enriched[column].fillna("")
    return enriched


def read_voucher_list(path: Path | None) -> pd.DataFrame:
    columns = [
        "核算账簿",
        "期间",
        "凭证日期",
        "凭证号",
        "凭证号标准",
        "分录摘要",
        "凭证摘要",
        "借方金额",
        "贷方金额",
        "来源应用",
        "凭证状态",
    ]
    if path is None or not path.exists():
        return pd.DataFrame(columns=columns)

    frames: list[pd.DataFrame] = []
    workbook = pd.ExcelFile(path)
    for sheet_name in workbook.sheet_names:
        sheet_df = pd.read_excel(path, sheet_name=sheet_name, header=1)
        sheet_df = sheet_df.loc[:, ~sheet_df.columns.astype(str).str.startswith("Unnamed:")].copy()
        if "凭证号" not in sheet_df.columns:
            continue
        sheet_df = sheet_df[sheet_df["凭证号"].notna()].copy()
        sheet_df["核算账簿"] = sheet_name
        sheet_df["凭证号标准"] = sheet_df["凭证号"].apply(normalize_voucher_number)
        if "分录摘要" not in sheet_df.columns:
            sheet_df["分录摘要"] = ""
        if "凭证摘要" not in sheet_df.columns:
            sheet_df["凭证摘要"] = ""
        if "借方金额" not in sheet_df.columns:
            sheet_df["借方金额"] = 0.0
        if "贷方金额" not in sheet_df.columns:
            sheet_df["贷方金额"] = 0.0
        if "凭证日期" not in sheet_df.columns:
            sheet_df["凭证日期"] = pd.NaT
        sheet_df["分录摘要"] = sheet_df["分录摘要"].fillna("").astype(str).str.strip()
        sheet_df["凭证摘要"] = sheet_df["凭证摘要"].fillna("").astype(str).str.strip()
        sheet_df["借方金额"] = pd.to_numeric(sheet_df["借方金额"], errors="coerce").fillna(0.0)
        sheet_df["贷方金额"] = pd.to_numeric(sheet_df["贷方金额"], errors="coerce").fillna(0.0)
        sheet_df["凭证日期"] = pd.to_datetime(sheet_df["凭证日期"], errors="coerce")
        for column in columns:
            if column not in sheet_df.columns:
                sheet_df[column] = ""
        frames.append(sheet_df[columns].copy())

    if not frames:
        return pd.DataFrame(columns=columns)
    return pd.concat(frames, ignore_index=True)


def read_fssc_payments(path: Path | None) -> pd.DataFrame:
    columns = [
        "会计凭证号",
        "凭证号标准",
        "付款对象名称",
        "业务来源",
        "申请付款金额",
        "计划付款日期",
        "实际支付日期",
        "付款方式",
        "报账日期",
        "报账金额",
        "入账金额",
        "单据编号",
        "付款编号",
        "状态",
    ]
    if path is None or not path.exists():
        return pd.DataFrame(columns=columns)

    sheet_df = pd.read_excel(path, sheet_name=0, header=1)
    sheet_df = sheet_df.loc[:, ~sheet_df.columns.astype(str).str.startswith("Unnamed:")].copy()
    if "会计凭证号" not in sheet_df.columns:
        return pd.DataFrame(columns=columns)

    sheet_df = sheet_df[sheet_df["会计凭证号"].notna()].copy()
    sheet_df["凭证号标准"] = sheet_df["会计凭证号"].apply(normalize_voucher_number)
    for column in ["申请付款金额", "报账金额", "入账金额"]:
        if column not in sheet_df.columns:
            sheet_df[column] = 0.0
        sheet_df[column] = pd.to_numeric(sheet_df[column], errors="coerce").fillna(0.0)
    for column in ["计划付款日期", "实际支付日期", "报账日期"]:
        if column not in sheet_df.columns:
            sheet_df[column] = pd.NaT
        sheet_df[column] = pd.to_datetime(sheet_df[column], errors="coerce")
    for column in columns:
        if column not in sheet_df.columns:
            sheet_df[column] = ""
    return sheet_df[columns].copy()


def normalize_voucher_number(value) -> str:
    text = "" if value is None else str(value).strip()
    if not text or text.lower() == "nan":
        return ""
    digits = re.findall(r"\d+", text)
    if not digits:
        return text.upper()
    number = digits[-1].lstrip("0") or "0"
    return f"记-{number}"


def join_unique_text(values: Iterable) -> str:
    result: list[str] = []
    for value in values:
        text = str(value).strip()
        if not text or text.lower() == "nan":
            continue
        if text not in result:
            result.append(text)
    return "；".join(result)


def detect_cash_direction(row: pd.Series) -> str:
    debit = float(row.get("借方本币", 0) or 0)
    credit = float(row.get("贷方本币", 0) or 0)
    if debit > 0 and credit == 0:
        return "income"
    if credit > 0 and debit == 0:
        return "expense"
    return "other"


def filter_ledgers(df: pd.DataFrame, includes: list[str], excludes: list[str]) -> pd.DataFrame:
    result = df.copy()

    if includes:
        include_mask = pd.Series(False, index=result.index)
        for keyword in includes:
            include_mask = include_mask | result["核算账簿"].astype(str).str.contains(keyword, na=False)
        result = result[include_mask].copy()

    if excludes:
        exclude_mask = pd.Series(False, index=result.index)
        for keyword in excludes:
            exclude_mask = exclude_mask | result["核算账簿"].astype(str).str.contains(keyword, na=False)
        result = result[~exclude_mask].copy()

    return result


def load_rule_table(path: Path) -> pd.DataFrame:
    rules = pd.read_csv(path)
    rules = rules[rules["is_active"] == 1].copy()
    rules = rules.sort_values(["category_type", "priority", "id"]).reset_index(drop=True)
    return rules


def classify_transactions(df: pd.DataFrame, rules: pd.DataFrame, config: RunConfig) -> pd.DataFrame:
    classified = df.copy()
    classified["ledger_side"] = classified["核算账簿"].apply(
        lambda name: detect_ledger_side(
            name,
            owner_keywords=config.owner_ledger_keywords,
            operator_keywords=config.operator_ledger_keywords,
        )
    )
    outputs = classified.apply(
        lambda row: classify_single_row(
            row,
            rules,
            income_policy=config.income_policy,
        ),
        axis=1,
        result_type="expand",
    )
    outputs.columns = ["row_key", "category_name", "rule_source", "excluded"]
    classified = pd.concat([classified, outputs], axis=1)
    classified["amount_wan"] = classified["amount_yuan"] / 10000
    classified["日期"] = classified["日期"].dt.strftime("%Y-%m-%d")
    classified["ledger_side_label"] = classified["ledger_side"].map({"owner": "甲方", "operator": "乙方"}).fillna("未识别")
    classified["manual_review_reason"] = classified.apply(
        lambda row: build_manual_review_reason(row, income_policy=config.income_policy),
        axis=1,
    )
    return classified


def enrich_with_auxiliary_checks(
    classified_df: pd.DataFrame,
    voucher_df: pd.DataFrame,
    fssc_df: pd.DataFrame,
) -> pd.DataFrame:
    enriched = classified_df.copy()
    enriched["主取数来源"] = "现金流明细账"
    enriched["凭证号标准"] = enriched["凭证号"].apply(normalize_voucher_number)

    voucher_grouped = aggregate_voucher_reference(voucher_df)
    if voucher_grouped.empty:
        enriched["凭证辅助核验"] = "未提供凭证文件"
        enriched["凭证辅助日期"] = ""
        enriched["凭证辅助摘要"] = ""
        enriched["凭证辅助笔数"] = 0
        enriched["凭证辅助金额"] = 0.0
    else:
        enriched = enriched.merge(
            voucher_grouped,
            how="left",
            on=["核算账簿", "凭证号标准"],
            suffixes=("", "_核验"),
        )
        if "凭证辅助摘要_核验" in enriched.columns:
            enriched["凭证辅助摘要"] = enriched.apply(
                lambda row: join_unique_text([row.get("凭证辅助摘要", ""), row.get("凭证辅助摘要_核验", "")]),
                axis=1,
            )
            enriched = enriched.drop(columns=["凭证辅助摘要_核验"])
        enriched["凭证辅助核验"] = enriched["凭证辅助笔数"].fillna(0).apply(
            lambda value: "已匹配凭证" if value > 0 else "未匹配凭证"
        )

    fssc_grouped = aggregate_fssc_reference(fssc_df)
    if fssc_grouped.empty:
        enriched["FSSC辅助核验"] = "未提供FSSC（不影响回填）"
        enriched["FSSC付款对象"] = ""
        enriched["FSSC业务来源"] = ""
        enriched["FSSC申请金额"] = 0.0
        enriched["FSSC匹配笔数"] = 0
    else:
        enriched = enriched.merge(
            fssc_grouped,
            how="left",
            on="凭证号标准",
        )
        enriched["FSSC辅助核验"] = enriched["FSSC匹配笔数"].fillna(0).apply(
            lambda value: "已匹配FSSC" if value > 0 else "未命中FSSC（不影响回填）"
        )

    enriched["核验提示"] = enriched.apply(build_verification_note, axis=1)
    enriched["manual_review_reason"] = enriched.apply(merge_manual_review_reason, axis=1)
    return enriched


def aggregate_voucher_reference(voucher_df: pd.DataFrame) -> pd.DataFrame:
    if voucher_df.empty:
        return pd.DataFrame(
            columns=[
                "核算账簿",
                "凭证号标准",
                "凭证辅助日期",
                "凭证辅助摘要",
                "凭证辅助笔数",
                "凭证辅助金额",
            ]
        )

    grouped = (
        voucher_df.groupby(["核算账簿", "凭证号标准"], dropna=False)
        .agg(
            凭证辅助日期=("凭证日期", "min"),
            凭证辅助摘要=("分录摘要", join_unique_text),
            凭证辅助补充摘要=("凭证摘要", join_unique_text),
            凭证辅助笔数=("分录摘要", "size"),
            借方合计=("借方金额", "sum"),
            贷方合计=("贷方金额", "sum"),
        )
        .reset_index()
    )
    grouped["凭证辅助摘要"] = grouped.apply(
        lambda row: join_unique_text([row["凭证辅助摘要"], row["凭证辅助补充摘要"]]),
        axis=1,
    )
    grouped["凭证辅助金额"] = grouped[["借方合计", "贷方合计"]].max(axis=1)
    grouped["凭证辅助日期"] = grouped["凭证辅助日期"].dt.strftime("%Y-%m-%d").fillna("")
    return grouped[
        ["核算账簿", "凭证号标准", "凭证辅助日期", "凭证辅助摘要", "凭证辅助笔数", "凭证辅助金额"]
    ].copy()


def aggregate_fssc_reference(fssc_df: pd.DataFrame) -> pd.DataFrame:
    if fssc_df.empty:
        return pd.DataFrame(
            columns=[
                "凭证号标准",
                "FSSC付款对象",
                "FSSC业务来源",
                "FSSC申请金额",
                "FSSC匹配笔数",
            ]
        )

    grouped = (
        fssc_df.groupby("凭证号标准", dropna=False)
        .agg(
            FSSC付款对象=("付款对象名称", join_unique_text),
            FSSC业务来源=("业务来源", join_unique_text),
            FSSC申请金额=("申请付款金额", "sum"),
            FSSC匹配笔数=("会计凭证号", "size"),
        )
        .reset_index()
    )
    return grouped


def build_verification_note(row: pd.Series) -> str:
    notes: list[str] = []
    voucher_status = str(row.get("凭证辅助核验", "") or "")
    fssc_status = str(row.get("FSSC辅助核验", "") or "")

    if voucher_status == "未匹配凭证":
        notes.append("未在账务凭证中找到同账簿同凭证号记录")
    if fssc_status == "未命中FSSC（不影响回填）":
        notes.append("FSSC未命中，按当前口径仅作辅助核验")
    if voucher_status == "未提供凭证文件":
        notes.append("未提供凭证文件，当前仅按现金流明细账回填")
    return "；".join(notes)


def merge_manual_review_reason(row: pd.Series) -> str:
    reasons = [
        str(row.get("manual_review_reason", "") or "").strip(),
        str(row.get("核验提示", "") or "").strip(),
    ]
    return join_unique_text([reason for reason in reasons if reason])


def detect_ledger_side(
    ledger_name: str,
    owner_keywords: list[str],
    operator_keywords: list[str],
) -> str:
    text = str(ledger_name or "")
    owner_hit = any(keyword in text for keyword in owner_keywords if keyword)
    operator_hit = any(keyword in text for keyword in operator_keywords if keyword)

    if owner_hit and not operator_hit:
        return "owner"
    if operator_hit and not owner_hit:
        return "operator"
    if owner_hit and operator_hit:
        return "operator"
    return "operator"


def classify_single_row(
    row: pd.Series,
    rules: pd.DataFrame,
    income_policy: str,
) -> tuple[str | None, str | None, str | None, bool]:
    text = build_match_text(row)
    kind = str(row["kind"])
    ledger_side = str(row.get("ledger_side", "operator"))

    if should_exclude_transaction(text):
        return "EXCLUDE", "排除", "排除规则: 内部往来或冲回项", True

    for rule in PRIMARY_RULES:
        if rule["kind"] != kind:
            continue
        if match_rule(text, rule):
            row_key = resolve_row_key(
                kind=kind,
                category_name=rule["category_name"],
                ledger_side=ledger_side,
                income_policy=income_policy,
                explicit_row_key=rule.get("row_key"),
            )
            if row_key:
                return row_key, rule["category_name"], f"一级规则: {','.join(rule['include_any'])}", False

    subset = rules[rules["category_type"] == kind]
    for _, rule in subset.iterrows():
        rule_value = str(rule["rule_value"]).strip()
        if not rule_value:
            continue

        if rule["rule_type"] == "account_code" and rule_value in GENERIC_ACCOUNT_RULE_VALUES:
            continue

        if rule["rule_type"] == "keyword":
            matched = rule_value in text
        else:
            matched = rule_value in str(row["对方科目名称"]) or rule_value in str(row["对方科目编码"])

        if matched:
            row_key = resolve_row_key(
                kind=kind,
                category_name=str(rule["category_name"]),
                ledger_side=ledger_side,
                income_policy=income_policy,
            )
            if row_key:
                return row_key, str(rule["category_name"]), f"CSV规则: {rule['rule_type']}={rule_value}", False

    return None, None, None, False


def should_exclude_transaction(text: str) -> bool:
    if any(keyword in text for keyword in EXCLUSION_KEYWORDS):
        return True

    if "待确认款项" in text and not any(keyword in text for keyword in ["退回", "返还", "冲回"]):
        return True

    return False


def resolve_row_key(
    kind: str,
    category_name: str,
    ledger_side: str,
    income_policy: str,
    explicit_row_key: str | None = None,
) -> str | None:
    if explicit_row_key:
        return explicit_row_key

    if kind == "expense":
        return EXPENSE_CSV_ROW_MAP.get(category_name)

    if income_policy == "whole_lease_operator":
        return WHOLE_LEASE_INCOME_ROW_MAP.get(category_name) or OPERATOR_INCOME_ROW_MAP.get(category_name)

    if ledger_side == "owner":
        if category_name in OWNER_RENT_LIKE_CATEGORIES:
            return "甲方（业主方）|租金及物业"
        return "甲方（业主方）|其他业务收入"

    return OPERATOR_INCOME_ROW_MAP.get(category_name)


def build_manual_review_reason(row: pd.Series, income_policy: str) -> str:
    text = build_match_text(row)
    reasons: list[str] = []

    if any(keyword in text for keyword in ["烟道清洗", "烟道"]):
        reasons.append("烟道清洗/工程物业类支出，需复核是否归物业成本")

    if any(keyword in text for keyword in ["消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复"]):
        if "园城" in text:
            reasons.append("园城项目无工程改造基金，类似改造类支出应归工程成本")
        elif "茶马" in text:
            reasons.append("茶马项目消防/监控/供电/强电/喷淋类支出优先归工程改造支出")
        else:
            reasons.append("改造类工程支出，需复核工程成本/工程改造支出口径")

    if any(keyword in text for keyword in ["宿舍", "租赁押金", "中介费", "租赁合同"]):
        reasons.append("员工宿舍相关支出，需复核人工成本/行政费用口径")

    if (
        row.get("kind") == "income"
        and income_policy == "whole_lease_operator"
        and row.get("category_name") in {"其他业务收入", "利息收入", "利得收入", "营业外收入"}
    ):
        reasons.append("整租项目口径下并入乙方租金/物业，需复核收入归集口径")

    if row.get("category_name") == "其他业务支出" and any(
        keyword in text for keyword in ["预收", "退回", "未知款项", "待确认款项", "误打款"]
    ):
        reasons.append("退款/预收调整类支出，需复核其他业务支出口径")

    return "；".join(reasons)


def build_match_text(row: pd.Series) -> str:
    parts = [
        row.get("摘要"),
        row.get("对方科目名称"),
        row.get("对方科目编码"),
        row.get("凭证分录摘要"),
        row.get("凭证辅助摘要"),
        row.get("来源应用"),
        row.get("核算账簿"),
    ]
    return " | ".join(str(part) for part in parts if pd.notna(part))


def match_rule(text: str, rule: dict) -> bool:
    include_any = rule.get("include_any", [])
    include_all = rule.get("include_all", [])
    exclude_any = rule.get("exclude_any", [])

    if include_any and not any(keyword in text for keyword in include_any):
        return False
    if include_all and not all(keyword in text for keyword in include_all):
        return False
    if exclude_any and any(keyword in text for keyword in exclude_any):
        return False
    return True


def write_output_workbook(
    template_path: Path,
    output_path: Path,
    classified_df: pd.DataFrame,
    actual_month: int,
    income_policy: str,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, str]:
    baseline_df, actual_column_name = extract_template_baseline(template_path, actual_month)
    if not output_path.exists():
        shutil.copy2(template_path, output_path)
    workbook = load_workbook(output_path)
    worksheet = select_prediction_sheet(workbook)

    actual_column_index: int | None = None
    try:
        actual_column_index = detect_actual_column(worksheet, actual_month)
    except ValueError:
        print(f"提示: 模板中未找到'{actual_month}月实际'列，跳过实际数据回填。")

    row_index = build_template_row_index(worksheet)

    fill_df = (
        classified_df[
            classified_df["row_key"].notna()
            & (classified_df["row_key"] != "EXCLUDE")
        ]
        .groupby(["row_key", "ledger_side_label"], dropna=False)["amount_yuan"]
        .sum()
        .rename("金额（元）")
        .reset_index()
    )
    fill_df["金额（万元）"] = fill_df["金额（元）"] / 10000

    if actual_column_index is not None:
        for row_key in MANAGED_ROW_KEYS:
            row_num = row_index.get(row_key)
            if row_num is None:
                continue
            amount_yuan = fill_df.loc[fill_df["row_key"] == row_key, "金额（元）"].sum()
            value = round(amount_yuan / 10000, 2)
            cell = worksheet.cell(row_num, actual_column_index)
            cell.value = value
            cell.number_format = "0.00"
    else:
        actual_column_name = f"{actual_month}月实际(未找到)"

    variance_df = build_variance_df(baseline_df, fill_df)
    manual_review_df = build_manual_review_df(classified_df)

    add_summary_sheet(workbook, classified_df, variance_df, manual_review_df)
    workbook.save(output_path)

    fill_df["模板行号"] = fill_df["row_key"].map(row_index)
    fill_df = fill_df.sort_values(["模板行号", "row_key"], na_position="last").reset_index(drop=True)

    summary_df = (
        classified_df[
            classified_df["row_key"].notna()
            & (classified_df["row_key"] != "EXCLUDE")
        ]
        .groupby(["category_name", "row_key", "ledger_side_label"], dropna=False)["amount_yuan"]
        .sum()
        .reset_index()
    )
    summary_df["amount_wan"] = summary_df["amount_yuan"] / 10000
    summary_df = summary_df.sort_values("amount_yuan", ascending=False).reset_index(drop=True)
    return summary_df, fill_df, variance_df, manual_review_df, str(actual_column_name)


def extract_template_baseline(template_path: Path, actual_month: int) -> tuple[pd.DataFrame, str]:
    workbook = load_workbook(template_path, data_only=True)
    worksheet = select_prediction_sheet(workbook)

    actual_column_index: int | None = None
    actual_column_name = f"{actual_month}月实际"
    try:
        actual_column_index = detect_actual_column(worksheet, actual_month)
        actual_column_name = worksheet.cell(4, actual_column_index).value or f"{actual_month}月实际"
    except ValueError:
        pass

    row_index = build_template_row_index(worksheet)

    baseline_rows: list[dict[str, float | int | str]] = []
    if actual_column_index is not None:
        for row_key in MANAGED_ROW_KEYS:
            row_num = row_index.get(row_key)
            if row_num is None:
                continue
            baseline_value = worksheet.cell(row_num, actual_column_index).value
            baseline_rows.append(
                {
                    "row_key": row_key,
                    "模板行号": row_num,
                    "基准金额（万元）": normalize_numeric_value(baseline_value),
                }
            )

    return pd.DataFrame(baseline_rows), str(actual_column_name)


def build_variance_df(baseline_df: pd.DataFrame, fill_df: pd.DataFrame) -> pd.DataFrame:
    current_df = (
        fill_df.groupby("row_key", dropna=False)["金额（万元）"]
        .sum()
        .rename("本次金额（万元）")
        .reset_index()
    )
    variance_df = baseline_df.merge(current_df, on="row_key", how="outer")
    variance_df["模板行号"] = variance_df["模板行号"].fillna(0).astype(int)
    variance_df["基准金额（万元）"] = variance_df["基准金额（万元）"].fillna(0.0)
    variance_df["本次金额（万元）"] = variance_df["本次金额（万元）"].fillna(0.0)
    variance_df["差异（万元）"] = variance_df["本次金额（万元）"] - variance_df["基准金额（万元）"]
    variance_df["基准金额（万元）"] = variance_df["基准金额（万元）"].round(2)
    variance_df["本次金额（万元）"] = variance_df["本次金额（万元）"].round(2)
    variance_df["差异（万元）"] = variance_df["差异（万元）"].round(2)
    variance_df["预警等级"] = variance_df["差异（万元）"].apply(resolve_variance_level)
    variance_df["预警说明"] = variance_df["差异（万元）"].apply(
        lambda value: "与正式底稿一致" if abs(value) < 0.005 else "与正式底稿存在差异，请复核口径或业务变化"
    )
    variance_df["预警排序"] = variance_df["预警等级"].map({"高": 3, "中": 2, "低": 1, "无": 0}).fillna(0)
    variance_df = variance_df.sort_values(["预警排序", "模板行号"], ascending=[False, True]).reset_index(drop=True)
    return variance_df.drop(columns=["预警排序"])


def build_manual_review_df(classified_df: pd.DataFrame) -> pd.DataFrame:
    review_df = classified_df[
        classified_df["manual_review_reason"].astype(str).str.strip() != ""
    ][
        [
            "日期",
            "ledger_side_label",
            "kind",
            "核算账簿",
            "凭证号",
            "摘要",
            "对方科目名称",
            "amount_yuan",
            "row_key",
            "category_name",
            "manual_review_reason",
        ]
    ].copy()
    review_df = review_df.rename(
        columns={
            "ledger_side_label": "账簿归属",
            "kind": "收支类型",
            "amount_yuan": "金额（元）",
            "row_key": "模板项目",
            "category_name": "分类名称",
            "manual_review_reason": "复核原因",
        }
    )
    return review_df.sort_values(["金额（元）", "日期"], ascending=[False, True]).reset_index(drop=True)


def normalize_numeric_value(value) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def resolve_variance_level(diff_wan: float) -> str:
    absolute = abs(diff_wan)
    if absolute >= 1:
        return "高"
    if absolute >= 0.1:
        return "中"
    if absolute >= 0.005:
        return "低"
    return "无"


def select_prediction_sheet(workbook) -> Worksheet:
    for sheet_name in workbook.sheetnames:
        if "滚动预测" in sheet_name:
            return workbook[sheet_name]
    raise ValueError("模板中未找到包含“滚动预测”的工作表。")


def detect_actual_column(worksheet: Worksheet, actual_month: int) -> int:
    target_value = f"{actual_month}月实际"
    for column in range(1, worksheet.max_column + 1):
        value = worksheet.cell(4, column).value
        if value == target_value:
            return column
    raise ValueError(f"模板中未找到列标题'{target_value}'。")


@dataclass
class TemplateColumnLayout:
    has_actual_column: bool
    actual_column: int | None
    plan_columns: dict[int, int]
    receivable_end_column: int | None
    subtable_plan_columns: dict[int, int]
    subtable_item_column: int


def detect_template_column_layout(worksheet: Worksheet, actual_month: int) -> TemplateColumnLayout:
    actual_column: int | None = None
    has_actual_column = False
    try:
        actual_column = detect_actual_column(worksheet, actual_month)
        has_actual_column = True
    except ValueError:
        pass

    plan_columns: dict[int, int] = {}
    for column in range(1, worksheet.max_column + 1):
        header = str(worksheet.cell(4, column).value or "").strip()
        match = re.match(r"(\d+)月计划", header)
        if match:
            month = int(match.group(1))
            plan_columns[month] = column

    receivable_end_column: int | None = None
    for column in range(worksheet.max_column, 1, -1):
        header = str(worksheet.cell(4, column).value or "").strip()
        if "月末应收未收" in header or "月末应收" in header:
            receivable_end_column = column
            break

    subtable_item_column = 12
    for column in range(1, worksheet.max_column + 1):
        header = str(worksheet.cell(31, column).value or "").strip()
        if header == "项目":
            subtable_item_column = column
            break

    subtable_plan_columns: dict[int, int] = {}
    for column in range(subtable_item_column + 1, worksheet.max_column + 1):
        header = str(worksheet.cell(31, column).value or "").strip()
        match = re.match(r"(\d+)月计划", header)
        if match:
            month = int(match.group(1))
            subtable_plan_columns[month] = column

    return TemplateColumnLayout(
        has_actual_column=has_actual_column,
        actual_column=actual_column,
        plan_columns=plan_columns,
        receivable_end_column=receivable_end_column,
        subtable_plan_columns=subtable_plan_columns,
        subtable_item_column=subtable_item_column,
    )


PLAN_ROW_RANGE = (5, 28)
SUBTABLE_ROW_RANGE = (31, 38)


def roll_forward_plan_data(
    current_workbook_path: Path,
    prev_template_path: Path | None,
    actual_month: int,
) -> dict[str, list[dict]]:
    if prev_template_path is None or not prev_template_path.exists():
        return {"主表": [], "副表": [], "期末应收": []}

    prev_wb_data = load_workbook(prev_template_path, data_only=True)
    prev_ws_data = select_prediction_sheet(prev_wb_data)
    prev_layout = detect_template_column_layout(prev_ws_data, actual_month - 1)

    curr_wb = load_workbook(current_workbook_path)
    curr_ws = select_prediction_sheet(curr_wb)
    curr_layout = detect_template_column_layout(curr_ws, actual_month)

    main_records: list[dict] = []
    sub_records: list[dict] = []
    end_records: list[dict] = []

    for prev_month in sorted(prev_layout.plan_columns.keys()):
        curr_month = prev_month + 1
        prev_col = prev_layout.plan_columns[prev_month]
        if curr_month not in curr_layout.plan_columns:
            continue
        curr_col = curr_layout.plan_columns[curr_month]

        for row in range(PLAN_ROW_RANGE[0], PLAN_ROW_RANGE[1] + 1):
            prev_val = prev_ws_data.cell(row, prev_col).value
            if prev_val is None:
                continue

            curr_existing = curr_ws.cell(row, curr_col).value
            if curr_existing is not None and curr_existing != "":
                continue

            numeric_val = normalize_numeric_value(prev_val)
            row_label_a = str(curr_ws.cell(row, 1).value or "").strip()
            row_label_b = str(curr_ws.cell(row, 2).value or "").strip()
            col_letter_curr = get_column_letter(curr_col)

            write_val = numeric_val if numeric_val != 0 else prev_val
            curr_ws.cell(row, curr_col).value = write_val
            main_records.append({
                "行": row,
                "项目": f"{row_label_a}|{row_label_b}",
                f"源({prev_month}月计划)": str(prev_val),
                f"目标({curr_month}月计划)": str(write_val),
                "目标列": col_letter_curr,
            })

    for prev_month in sorted(prev_layout.subtable_plan_columns.keys()):
        curr_month = prev_month + 1
        prev_col = prev_layout.subtable_plan_columns[prev_month]
        if curr_month not in curr_layout.subtable_plan_columns:
            continue
        curr_col = curr_layout.subtable_plan_columns[curr_month]

        for row in range(SUBTABLE_ROW_RANGE[0], SUBTABLE_ROW_RANGE[1] + 1):
            prev_val = prev_ws_data.cell(row, prev_col).value
            if prev_val is None:
                continue

            curr_existing = curr_ws.cell(row, curr_col).value
            if curr_existing is not None and curr_existing != "":
                continue

            numeric_val = normalize_numeric_value(prev_val)
            item_name = str(curr_ws.cell(row, curr_layout.subtable_item_column).value or "").strip()

            write_val = numeric_val if numeric_val != 0 else prev_val
            curr_ws.cell(row, curr_col).value = write_val
            sub_records.append({
                "行": row,
                "项目": f"副表|{item_name}",
                f"源({prev_month}月计划)": str(prev_val),
                f"目标({curr_month}月计划)": str(write_val),
                "目标列": get_column_letter(curr_col),
            })

    if prev_layout.receivable_end_column and curr_layout.receivable_end_column:
        prev_end_col = prev_layout.receivable_end_column
        curr_end_col = curr_layout.receivable_end_column

        for row in [7, 13, 24, 27, 28]:
            prev_val = prev_ws_data.cell(row, prev_end_col).value
            if prev_val is None:
                continue
            curr_existing = curr_ws.cell(row, curr_end_col).value
            if curr_existing is not None and curr_existing != "":
                continue
            numeric_val = normalize_numeric_value(prev_val)
            row_label_b = str(curr_ws.cell(row, 2).value or "").strip()
            write_val = numeric_val if numeric_val != 0 else prev_val
            curr_ws.cell(row, curr_end_col).value = write_val
            end_records.append({
                "行": row,
                "项目": row_label_b,
                "源值": str(prev_val),
                "目标值": str(write_val),
            })

    curr_wb.save(current_workbook_path)
    curr_wb.close()
    prev_wb_data.close()

    return {"主表": main_records, "副表": sub_records, "期末应收": end_records}


def build_template_row_index(worksheet: Worksheet) -> dict[str, int]:
    mapping: dict[str, int] = {}
    current_section: str | None = None

    for row_num in range(1, worksheet.max_row + 1):
        section_value = worksheet.cell(row_num, 1).value
        item_value = worksheet.cell(row_num, 2).value

        if isinstance(section_value, str) and section_value.strip():
            current_section = section_value.strip()
        if isinstance(item_value, str) and item_value.strip():
            item = item_value.strip()
            if current_section:
                mapping[f"{current_section}|{item}"] = row_num
            if item not in mapping:
                mapping[item] = row_num

    return mapping


def add_summary_sheet(
    workbook,
    classified_df: pd.DataFrame,
    variance_df: pd.DataFrame,
    manual_review_df: pd.DataFrame,
) -> None:
    remove_sheet_if_exists(workbook, "自动填报汇总")
    remove_sheet_if_exists(workbook, "自动分类明细")
    remove_sheet_if_exists(workbook, "排除及未分类")
    remove_sheet_if_exists(workbook, "差异预警")
    remove_sheet_if_exists(workbook, "人工复核清单")

    summary_sheet = workbook.create_sheet("自动填报汇总")
    detail_sheet = workbook.create_sheet("自动分类明细")
    issue_sheet = workbook.create_sheet("排除及未分类")
    variance_sheet = workbook.create_sheet("差异预警")
    review_sheet = workbook.create_sheet("人工复核清单")

    summary_rows = []
    summary_source = classified_df[
        classified_df["row_key"].notna()
        & (classified_df["row_key"] != "EXCLUDE")
    ].copy()
    for (row_key, ledger_side_label), group in summary_source.groupby(["row_key", "ledger_side_label"], dropna=False):
        summary_rows.append(
            {
                "模板项目": row_key,
                "账簿归属": ledger_side_label,
                "金额（元）": round(group["amount_yuan"].sum(), 2),
                "金额（万元）": round(group["amount_yuan"].sum() / 10000, 2),
                "笔数": len(group),
                "分类口径": "；".join(sorted({value for value in group["category_name"].dropna().astype(str)})),
            }
        )

    write_sheet_from_dataframe(summary_sheet, pd.DataFrame(summary_rows))

    detail_columns = [
        "日期",
        "ledger_side_label",
        "kind",
        "核算账簿",
        "凭证号",
        "摘要",
        "对方科目编码",
        "对方科目名称",
        "amount_yuan",
        "amount_wan",
        "row_key",
        "category_name",
        "rule_source",
    ]
    detail_df = classified_df[classified_df["excluded"] == False][detail_columns].copy()
    detail_df = detail_df.rename(
        columns={
            "ledger_side_label": "账簿归属",
            "kind": "收支类型",
            "amount_yuan": "金额（元）",
            "amount_wan": "金额（万元）",
            "row_key": "模板项目",
            "category_name": "分类名称",
            "rule_source": "命中规则",
        }
    )
    write_sheet_from_dataframe(detail_sheet, detail_df)

    issue_df = classified_df[
        classified_df["excluded"] | classified_df["row_key"].isna()
    ][
        [
            "日期",
            "ledger_side_label",
            "kind",
            "核算账簿",
            "凭证号",
            "摘要",
            "对方科目名称",
            "amount_yuan",
            "row_key",
            "rule_source",
        ]
    ].copy()
    issue_df = issue_df.rename(
        columns={
            "ledger_side_label": "账簿归属",
            "kind": "收支类型",
            "amount_yuan": "金额（元）",
            "row_key": "处理结果",
            "rule_source": "原因",
        }
    )
    write_sheet_from_dataframe(issue_sheet, issue_df)

    write_sheet_from_dataframe(variance_sheet, variance_df)
    write_sheet_from_dataframe(review_sheet, manual_review_df)


def remove_sheet_if_exists(workbook, name: str) -> None:
    if name in workbook.sheetnames:
        del workbook[name]


def write_sheet_from_dataframe(worksheet: Worksheet, df: pd.DataFrame) -> None:
    if df.empty:
        worksheet.cell(1, 1).value = "暂无数据"
        return

    for column_index, column_name in enumerate(df.columns, start=1):
        worksheet.cell(1, column_index).value = column_name

    for row_index, record in enumerate(df.itertuples(index=False), start=2):
        for column_index, value in enumerate(record, start=1):
            worksheet.cell(row_index, column_index).value = value


def write_audit_workbook(
    output_path: Path,
    source_files: SourceFiles,
    actual_column_name: str,
    classified_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    template_fill_df: pd.DataFrame,
    variance_df: pd.DataFrame,
    manual_review_df: pd.DataFrame,
    voucher_df: pd.DataFrame,
    fssc_df: pd.DataFrame,
    income_policy: str,
) -> None:
    source_df = pd.DataFrame(
        [
            {"项目": "主取数来源", "说明": "现金流明细账"},
            {"项目": "凭证辅助核验", "说明": str(source_files.voucher_file) if source_files.voucher_file else "未提供，不阻塞回填"},
            {"项目": "FSSC辅助核验", "说明": str(source_files.fssc_file) if source_files.fssc_file else "未提供，不阻塞回填"},
            {"项目": "正式回填底稿", "说明": str(source_files.template_file)},
            {"项目": "分类规则", "说明": str(source_files.rules_file)},
            {"项目": "回填列", "说明": actual_column_name},
            {"项目": "收入口径", "说明": INCOME_POLICY_LABELS.get(income_policy, income_policy)},
        ]
    )

    calc_trace_columns = [
        "日期",
        "账簿归属",
        "收支类型",
        "核算账簿",
        "凭证号",
        "凭证号标准",
        "摘要",
        "对方科目名称",
        "金额（元）",
        "金额（万元）",
        "模板项目",
        "分类名称",
        "命中规则",
        "主取数来源",
        "凭证辅助核验",
        "凭证辅助日期",
        "凭证辅助笔数",
        "凭证辅助金额",
        "凭证辅助摘要",
        "FSSC辅助核验",
        "FSSC匹配笔数",
        "FSSC申请金额",
        "FSSC付款对象",
        "FSSC业务来源",
        "核验提示",
    ]
    calc_trace_df = classified_df.rename(
        columns={
            "ledger_side_label": "账簿归属",
            "kind": "收支类型",
            "amount_yuan": "金额（元）",
            "amount_wan": "金额（万元）",
            "row_key": "模板项目",
            "category_name": "分类名称",
            "rule_source": "命中规则",
        }
    )
    calc_trace_df = calc_trace_df[calc_trace_columns].copy()

    error_df = calc_trace_df[
        calc_trace_df["模板项目"].isna()
        | calc_trace_df["命中规则"].isna()
        | calc_trace_df["核验提示"].astype(str).str.strip().ne("")
    ].copy()

    voucher_export_df = voucher_df.copy()
    if not voucher_export_df.empty:
        if "凭证日期" in voucher_export_df.columns:
            voucher_export_df["凭证日期"] = voucher_export_df["凭证日期"].dt.strftime("%Y-%m-%d")

    fssc_export_df = fssc_df.copy()
    if not fssc_export_df.empty:
        for column in ["计划付款日期", "实际支付日期", "报账日期"]:
            if column in fssc_export_df.columns:
                fssc_export_df[column] = fssc_export_df[column].dt.strftime("%Y-%m-%d")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        source_df.to_excel(writer, sheet_name="取数口径说明", index=False)
        calc_trace_df.to_excel(writer, sheet_name="计算取数明细", index=False)
        template_fill_df.to_excel(writer, sheet_name="模板回填汇总", index=False)
        summary_df.to_excel(writer, sheet_name="分类汇总", index=False)
        variance_df.to_excel(writer, sheet_name="差异预警", index=False)
        manual_review_df.to_excel(writer, sheet_name="人工复核清单", index=False)
        error_df.to_excel(writer, sheet_name="错误与提示", index=False)
        voucher_export_df.to_excel(writer, sheet_name="凭证辅助明细", index=False)
        fssc_export_df.to_excel(writer, sheet_name="FSSC辅助明细", index=False)


def write_markdown_report(
    report_path: Path,
    source_files: SourceFiles,
    workbook_output: Path,
    audit_output: Path,
    actual_column_name: str,
    summary_df: pd.DataFrame,
    template_fill_df: pd.DataFrame,
    variance_df: pd.DataFrame,
    manual_review_df: pd.DataFrame,
    classified_df: pd.DataFrame,
    ledger_includes: list[str],
    ledger_excludes: list[str],
    income_policy: str,
    owner_ledger_keywords: list[str],
    operator_ledger_keywords: list[str],
) -> None:
    classified_count = int(
        (
            classified_df["row_key"].notna()
            & (classified_df["row_key"] != "EXCLUDE")
        ).sum()
    )
    excluded_count = int(classified_df["excluded"].sum())
    unclassified_df = classified_df[classified_df["row_key"].isna()].copy()
    excluded_df = classified_df[classified_df["excluded"]].copy()

    lines: list[str] = []
    now_text = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines.append("# 现金流量滚动预测自动填报报告")
    lines.append("")
    lines.append(f"**生成时间:** {now_text}")
    lines.append("")
    lines.append("## 一、数据来源")
    lines.append("")
    lines.append(f"- 银行存款辅助明细账：`{source_files.bank_file}`")
    lines.append(f"- 现金流模板：`{source_files.template_file}`")
    lines.append(f"- 分类规则：`{source_files.rules_file}`")
    if source_files.voucher_file:
        lines.append(f"- 凭证文件（辅助核验）：`{source_files.voucher_file}`")
    else:
        lines.append("- 凭证文件（辅助核验）：`未提供，本次仅按现金流明细账回填`")
    if source_files.fssc_file:
        lines.append(f"- FSSC 文件（辅助核验，不影响回填）：`{source_files.fssc_file}`")
    else:
        lines.append("- FSSC 文件（辅助核验，不影响回填）：`未提供`")
    lines.append(f"- 甲方账簿关键字：`{', '.join(owner_ledger_keywords) if owner_ledger_keywords else '未设置'}`")
    lines.append(f"- 乙方账簿关键字：`{', '.join(operator_ledger_keywords) if operator_ledger_keywords else '未设置'}`")
    lines.append(f"- 收入口径：`{INCOME_POLICY_LABELS.get(income_policy, income_policy)}`")
    if ledger_includes:
        lines.append(f"- 核算账簿过滤（仅包含）：`{', '.join(ledger_includes)}`")
    if ledger_excludes:
        lines.append(f"- 核算账簿过滤（排除）：`{', '.join(ledger_excludes)}`")
    lines.append("")
    lines.append("## 二、分类结果")
    lines.append("")
    lines.append(f"- 识别到有效流水：**{len(classified_df)}** 条")
    lines.append(f"- 成功分类回填：**{classified_count}** 条")
    lines.append(f"- 排除流水：**{excluded_count}** 条")
    lines.append(f"- 未分类流水：**{len(unclassified_df)}** 条")
    lines.append(f"- 回填列：**{actual_column_name}**")
    lines.append("")

    lines.append("| 账簿归属 | 分类名称 | 模板项目 | 金额（元） | 金额（万元） |")
    lines.append("|---|---|---|---:|---:|")
    if summary_df.empty:
        lines.append("| 无 | 无 | 无 | 0.00 | 0.00 |")
    else:
        for _, row in summary_df.iterrows():
            lines.append(
                f"| {safe_markdown(row['ledger_side_label'])} | {safe_markdown(row['category_name'])} | {safe_markdown(row['row_key'])} | {row['amount_yuan']:.2f} | {row['amount_wan']:.2f} |"
            )
    lines.append("")

    lines.append("## 三、模板写入明细")
    lines.append("")
    lines.append("| 模板行号 | 账簿归属 | 模板项目 | 金额（万元） |")
    lines.append("|---:|---|---|---:|")
    if template_fill_df.empty:
        lines.append("| - | 无 | 无 | 0.00 |")
    else:
        for _, row in template_fill_df.iterrows():
            if pd.isna(row["模板行号"]):
                continue
            lines.append(
                f"| {int(row['模板行号'])} | {safe_markdown(row['ledger_side_label'])} | {safe_markdown(row['row_key'])} | {row['金额（万元）']:.2f} |"
            )
    lines.append("")

    lines.append("## 四、正式底稿差异预警")
    lines.append("")
    lines.append("| 模板行号 | 模板项目 | 基准金额（万元） | 本次金额（万元） | 差异（万元） | 预警等级 |")
    lines.append("|---:|---|---:|---:|---:|---|")
    warned_df = variance_df[variance_df["预警等级"] != "无"]
    if warned_df.empty:
        lines.append("| - | 无 | 0.00 | 0.00 | 0.00 | 无 |")
    else:
        for _, row in warned_df.iterrows():
            lines.append(
                f"| {int(row['模板行号'])} | {safe_markdown(row['row_key'])} | {row['基准金额（万元）']:.2f} | {row['本次金额（万元）']:.2f} | {row['差异（万元）']:.2f} | {row['预警等级']} |"
            )
    lines.append("")

    lines.append("## 五、人工复核清单")
    lines.append("")
    if manual_review_df.empty:
        lines.append("- 本次没有命中人工复核规则的流水。")
    else:
        lines.append("| 日期 | 账簿归属 | 收支类型 | 模板项目 | 金额（元） | 摘要 | 复核原因 |")
        lines.append("|---|---|---|---|---:|---|---|")
        for _, row in manual_review_df.iterrows():
            lines.append(
                f"| {row['日期']} | {safe_markdown(row['账簿归属'])} | {row['收支类型']} | {safe_markdown(row['模板项目'])} | {row['金额（元）']:.2f} | {safe_markdown(row['摘要'])} | {safe_markdown(row['复核原因'])} |"
            )
    lines.append("")

    lines.append("## 六、排除与未分类")
    lines.append("")
    if excluded_df.empty and unclassified_df.empty:
        lines.append("- 本次没有排除或未分类流水。")
    else:
        if not excluded_df.empty:
            lines.append("### 1. 已排除流水")
            lines.append("")
            lines.append("| 日期 | 账簿归属 | 核算账簿 | 摘要 | 金额（元） | 原因 |")
            lines.append("|---|---|---|---|---:|---|")
            for _, row in excluded_df.iterrows():
                lines.append(
                    f"| {row['日期']} | {safe_markdown(row['ledger_side_label'])} | {safe_markdown(row['核算账簿'])} | {safe_markdown(row['摘要'])} | {row['amount_yuan']:.2f} | {safe_markdown(row['rule_source'])} |"
                )
            lines.append("")
        if not unclassified_df.empty:
            lines.append("### 2. 未分类流水")
            lines.append("")
            lines.append("| 日期 | 账簿归属 | 收支类型 | 核算账簿 | 摘要 | 对方科目名称 | 金额（元） |")
            lines.append("|---|---|---|---|---|---|---:|")
            for _, row in unclassified_df.sort_values("amount_yuan", ascending=False).iterrows():
                lines.append(
                    f"| {row['日期']} | {safe_markdown(row['ledger_side_label'])} | {row['kind']} | {safe_markdown(row['核算账簿'])} | {safe_markdown(row['摘要'])} | {safe_markdown(row['对方科目名称'])} | {row['amount_yuan']:.2f} |"
                )
            lines.append("")

    lines.append("## 七、输出文件")
    lines.append("")
    lines.append(f"- 已填报工作簿：`{workbook_output}`")
    lines.append(f"- 计算取数复核工作簿：`{audit_output}`")
    lines.append(f"- 当前报告：`{report_path}`")
    lines.append("")
    lines.append("## 八、默认口径说明")
    lines.append("")
    if income_policy == "whole_lease_operator":
        lines.append("- 当前按整租项目口径处理，经营性收入默认归入乙方收入区。主营业务收入、其他业务收入、利息/利得/营业外收入统一并入 `乙方（云泰方）|租金/物业`。")
        lines.append("- 甲方收入区默认保留但本次不作为整租项目主要经营收入承接口径。")
    else:
        lines.append("- 默认使用账簿关键字自动判断甲方/乙方。命中甲方关键字的收入写入甲方两行，命中乙方关键字或未命中的收入写入乙方收入区。")
        lines.append("- 甲方收入只有两行，因此租金、综合管理费、固定点位、联营等收入统一归到 `甲方（业主方）|租金及物业`；燃气、利息、保证金等归到 `甲方（业主方）|其他业务收入`。")
    lines.append("- 摘要或对方科目中包含 `内部单位`、`资金划拨` 的流水默认排除；退款类款项会继续按费用口径分类，不再一刀切排除。")
    lines.append("- `定制锦旗` 默认归入 `企划费用`；`信息系统成本`、`银行/刷卡/POS 手续费`、`预收租金/综合管理费退款`、`未知款项退回` 默认归入 `其他业务支出`。")
    lines.append("- 涉及 `燃气/供用气` 的费用默认归入 `公共事业费`；`绿化养护`、`排水许可`、`物业服务费`、`城投物业` 相关费用默认归入 `物业成本`。")
    lines.append("- `茶马` 项目中的 `消防/监控/供电/强电/喷淋` 类改造支出优先归入 `工程改造支出`；`园城` 项目无工程改造基金，类似支出优先归入 `工程成本`。")
    lines.append("- 规则优先级为：**一级业务规则 > CSV 分类规则 > 进入未分类/排除**。")

    report_path.write_text("\n".join(lines), encoding="utf-8")


def safe_markdown(value) -> str:
    text = "" if value is None or (isinstance(value, float) and math.isnan(value)) else str(value)
    return text.replace("\n", " ").replace("|", "\\|")


if __name__ == "__main__":
    raise SystemExit(main())
