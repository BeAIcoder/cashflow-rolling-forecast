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
import json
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

# 拆分回挂（2026-10-01）：源文件发现函数已拆至 cashflow_file_discovery，
# 此处导入保持对外接口不变。
from cashflow_file_discovery import (  # noqa: F401
    FORMAL_TEMPLATE_KEYWORDS,
    PREV_TEMPLATE_MARKERS,
    TOOL_OUTPUT_MARKERS,
    _is_excel_lock_file,
    _is_tool_output_file,
    find_first_file,
    find_first_file_from_dirs,
    find_preferred_template_in_source,
    find_prev_template,
    resolve_bank_ledger_fallback,
    resolve_optional_file,
    resolve_template_file,
)

EXCLUSION_KEYWORDS = [
    "内部单位",
    "资金划拨",
]

DEFAULT_INCOME_POLICY = "whole_lease_operator"
DEFAULT_OWNER_LEDGER_KEYWORDS = ["项目"]
DEFAULT_OPERATOR_LEDGER_KEYWORDS = ["商业管理有限公司"]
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
        # 收入冲回（2026-10-02 M03 分项对账实证）：此前收入的误打款/待确认款项退回，
        # M03 以负数冲减本期"销售商品收到的现金"（如 9 月扩尚文化误打款退还 13,800，
        # 与 8 月原收入对称），须冲减收入行而非计支出。配合 classify_transactions
        # 的方向翻转（expense 负收入）使用，须置于收入规则首位。
        "kind": "income",
        "category_name": "其他业务收入",
        "row_key": "乙方（云泰方）|其他业务收入",
        "include_any": [
            "误打款退还",
            "误打款退回",
            "待确认款项退还",
            "待确认款项退回",
            "未知款项退还",
            "未知款项退回",
        ],
        "exclude_any": [],
    },
    {
        "kind": "income",
        "category_name": "委托管理费收入",
        # 委托管理费/委托管理收入（2026-10-28：曲靖项目第二季度委托管理收入 72 万，
        # 此前仅认"委托管理费"认不出"委托管理收入"，会漏分类）→ 乙方管理费收入行
        "include_any": ["委托管理费", "委托管理收入"],
    },
    {
        "kind": "income",
        "category_name": "联营收入",
        "include_any": ["联营"],
    },
    {
        "kind": "income",
        "category_name": "主营业务收入",
        # POS 待清算转账手续费冲减收入（2026-11-27 M03 实证）：与 is_pos_transfer_fee_row
        # 翻转配合，负收入归主营业务收入行，使经营流入与 M03 净额口径一致
        "include_any": ["转账手续费"],
    },
    {
        "kind": "income",
        "category_name": "主营业务收入",
        "include_any": ["租金", "综合管理费", "物业", "固定点位"],
    },
    {
        "kind": "income",
        "category_name": "其他业务收入",
        "include_any": ["燃气", "利息", "营业外", "利得", "结息"],
    },
    {
        "kind": "income",
        "category_name": "其他业务收入",
        # 营销推广费收入、待确认款项收入：非租金主营，单独归"乙方其他业务收入"，不与租金混在一起
        "row_key": "乙方（云泰方）|其他业务收入",
        "include_any": ["营销推广费"],
        "exclude_any": ["租金", "综合管理费", "固定点位"],
    },
    {
        "kind": "income",
        "category_name": "其他业务收入",
        # 对方科目纯"其他应付款_待确认款项"（非预收账款租金）的收入，归"乙方其他业务收入"
        "row_key": "乙方（云泰方）|其他业务收入",
        "include_any": ["待确认款项"],
        "exclude_any": ["预收账款", "租金", "综合管理费", "固定点位"],
    },
    {
        "kind": "income",
        "category_name": "其他业务收入",
        # 工会划拨资金（与M03"收到其他经营现金"对齐，保证对账完全对平）
        "row_key": "乙方（云泰方）|其他业务收入",
        "include_any": ["工会划拨"],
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
        "include_any": [
            "业主租金",
            "业主方租金",
            "场地租金",
            "项目场地租金",
            "房屋租金",
            "整租租金",
            "业主整租租金",
            # 外部业主场地/房屋租赁（摘要用"租赁"而非"租金"，如"牌坊外场地租赁费用"）
            "场地租赁",
            "房屋租赁",
            "租赁付款额",
            "租赁费",
            "租赁费用",
        ],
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
        "include_any": ["消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复", "改造工程", "维修改造"],
        "exclude_any": ["绿化", "排水许可", "排水许可证", "物业服务费", "城投物业", "燃气", "烟道清洗"],
    },
    {
        "kind": "expense",
        "row_key": "工程成本",
        "category_name": "工程成本",
        "include_all": ["园城"],
        "include_any": ["消防", "监控", "供电", "强电", "喷淋", "喷淋主管", "漏水修复", "改造工程", "维修改造"],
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
        "row_key": "行政费用",
        "category_name": "行政费用",
        # 接待来访支援人员用餐等接待性支出（2026-11-27 实证：国庆支援保安人员
        # 用餐 5×960，此前被"保安"关键词吸入物业成本）
        "include_any": ["用餐", "接待"],
        "exclude_any": ["食堂"],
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
        # 对方科目含"应交税费"（如进项税）常见于采购/活动付款，摘要无"税"时不算税金支出
        "exclude_any": ["进项税", "销项税", "待认证进项税额"],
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
    "租金支出": "租金支出",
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


# ======================================================================
# 共享规则库接线（R-5，2026-10-01）
# ----------------------------------------------------------------------
# 【已确认 2026-10-01：3 类"待用户裁决"项经用户签字维持草案映射，
#   JSON tier 转为默认开启】
# 本映射表把 rules_shared/classification_rules.json 的 28 个共享类别逐一
# 裁决为 V1 的 (kind, category_name[, row_key])：
# - category_name 优先复用 V1 既有口径名，保证 resolve_row_key 经
#   EXPENSE_CSV_ROW_MAP / WHOLE_LEASE_INCOME_ROW_MAP / OPERATOR_INCOME_ROW_MAP
#   解析且汇总标签与既有产出一致；无对应口径名的用显式 row_key 锁定模板行。
# - 裁决"不接线"的类别不生成规则（不进本表），理由见表尾清单。
# - 共享 json 文档顺序即优先级（首中优先），load_shared_rules 保持该顺序。
# - 已知差异风险（新月份数据上线前重跑 A/B 对拍复核）：共享「租金支出」
#   关键词含裸"租金"，"宿舍租金"类摘要会命中（V1 口径应归人工成本）；
#   共享「保证金退回」关键词含裸"退回/退还"，非保证金类退款也会命中。
#   均为共享 json 自身口径，此处忠实转译，用户已确认接受（2026-10-01）。
# ======================================================================
SHARED_RULES_REL_PATH = Path("rules_shared") / "classification_rules.json"

SHARED_TO_V1_CATEGORY_MAP: dict[str, dict[str, str]] = {
    # ---- 费用侧：与 V1 口径一一对应的 ----
    "人工成本": {"kind": "expense", "category_name": "人工成本"},
    # V1 无独立外包行，与 PRIMARY「外委/外包→人工成本」一致
    "外包人工": {"kind": "expense", "category_name": "人工成本"},
    "物业成本": {"kind": "expense", "category_name": "物业成本"},
    "工程成本": {"kind": "expense", "category_name": "工程成本"},
    "公共事业费": {"kind": "expense", "category_name": "公共事业费"},
    # V1 无信息系统行，与 PRIMARY「信息系统/软件服务→其他业务支出」一致
    "信息系统成本": {"kind": "expense", "category_name": "其他业务支出"},
    # 已确认 2026-10-01：V1 无招商行，归行政费用（备选企划费用经裁决不采用）
    "招商费用": {"kind": "expense", "category_name": "行政费用"},
    "行政费用": {"kind": "expense", "category_name": "行政费用"},
    # V1 口径名为"运营企划费用"，解析到"企划费用"行
    "企划类费用": {"kind": "expense", "category_name": "运营企划费用"},
    # 与 PRIMARY「刷卡/POS手续费→其他业务支出」一致
    "POS刷卡手续费": {"kind": "expense", "category_name": "其他业务支出"},
    # V1 无财务费用行，与 PRIMARY「手续费→其他业务支出」一致
    "财务费用": {"kind": "expense", "category_name": "其他业务支出"},
    "税金支出": {"kind": "expense", "category_name": "税金支出"},
    # 与 PRIMARY「工程改造/装修→工程改造支出」一致
    "资本性支出": {"kind": "expense", "category_name": "工程改造支出"},
    # V1 口径名为"业主租金支出"，解析到"租金支出"行
    "租金支出": {"kind": "expense", "category_name": "业主租金支出"},
    # 退保证金/押金是现金流出，归保证金支出行
    "保证金退回": {"kind": "expense", "category_name": "保证金支出"},
    # 已确认 2026-10-01：V1 无销售费用行，归行政费用（备选企划费用经裁决不采用）
    "销售费用": {"kind": "expense", "category_name": "行政费用"},
    # 已确认 2026-10-01：V1 无营业外行，归兜底的其他业务支出
    "营业外支出": {"kind": "expense", "category_name": "其他业务支出"},
    # 与 PRIMARY/CSV「工会经费→人工成本」一致
    "工会经费": {"kind": "expense", "category_name": "人工成本"},
    "在职人工成本": {"kind": "expense", "category_name": "人工成本"},
    # 茶马改造基金等专项，与 PRIMARY 茶马规则同归工程改造支出
    "工程改造基金": {"kind": "expense", "category_name": "工程改造支出"},
    # ---- 收入侧 ----
    # 显式 row_key 锁定乙方其他业务收入，避免整租口径下被
    # WHOLE_LEASE_INCOME_ROW_MAP 并入"乙方（云泰方）|租金/物业"
    "未知款项退回": {
        "kind": "income",
        "category_name": "其他业务收入",
        "row_key": "乙方（云泰方）|其他业务收入",
    },
}

# 裁决"不接线"的 7 类及理由：
# - 经营收入：泛 catch-all（收到/收入/退还），V1 收入侧分 9 类由 PRIMARY
#   精确覆盖，接入会吞掉本应落入人工复核的收入，口径风险大；
# - 资金划拨：V1 排除层（EXCLUSION_KEYWORDS）已排除内部划拨，且"转账"
#   关键词过宽（对外转账是真实收支），V1 模板亦无划拨行；
# - 税金划拨 / 税金调整（非费用）：非缴纳性质的税费调拨/调整，V1 模板无对应行；
# - 押金类（非费用）：PRIMARY 已覆盖（押金→保证金支出、诚意金/意向金→
#   其他业务支出），共享语义为资产类，V1 无对应行，接入无增量；
# - 计提确认类 / 折旧费用：非现金项目，出现在银行流水属异常，
#   应留未分类交人工复核。


@dataclass
class SourceFiles:
    bank_file: Path
    template_file: Path
    rules_file: Path | None
    voucher_file: Path | None = None
    fssc_file: Path | None = None
    prev_template_file: Path | None = None
    other_funds_file: Path | None = None
    m03_file: Path | None = None
    funding_plan_file: Path | None = None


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
    other_funds_file: Path | None = None
    # R-5：接入共享规则库（rules_shared/classification_rules.json），
    # 2026-10-01 裁决确认后默认开启；置 False 回到 一级规则→CSV规则 旧路径
    use_shared_rules: bool = True
    # 资金计划刷新（2026-10-02）：当期《资金计划》xlsx 覆盖的月份，主表计划列与
    # 副表（必须支付表）黄色区以资金计划万元数为准（填表说明第6条口径）；
    # 未覆盖月份的副表回归"主表同月计划镜像"，消除上月底稿遗留占位数
    use_funding_plan: bool = True
    funding_plan_file: Path | None = None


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
    roll_forward_summary: dict = field(default_factory=dict)


def default_actual_month() -> int:
    # 滚动预测在月末编制，填的是"当月实际"（如8月末编制9-2月表，回填8月实际）
    return datetime.now().month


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
    parser.add_argument(
        "--no-shared-rules",
        dest="use_shared_rules",
        action="store_false",
        help="关闭共享规则库 rules_shared/classification_rules.json 接入（R-5，默认开；"
        "关闭后分类路径回到 一级规则→CSV规则，与接入前逐字节等价）。",
    )
    parser.add_argument(
        "--funding-plan",
        type=Path,
        help="手动指定当期资金计划 xlsx（默认自动识别源目录中含'资金计划'的文件）。",
    )
    parser.add_argument(
        "--no-funding-plan",
        dest="use_funding_plan",
        action="store_false",
        help="关闭资金计划刷新（默认开：主表计划列与副表黄色区按当期资金计划万元数刷新，"
        "副表其余月份列回归主表同月计划镜像）。",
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
        use_shared_rules=args.use_shared_rules,
        use_funding_plan=args.use_funding_plan,
        funding_plan_file=args.funding_plan,
    )
    result = run_autofill(config)
    print("自动填报完成")
    print(f"输出文件: {result.workbook_output}")
    print(f"复核工作簿: {result.audit_output}")
    print(f"报告文件: {result.report_output}")
    return 0


def validate_template_file(template_path: Path) -> None:
    """预检查模板文件格式是否正确。"""
    wb = load_workbook(template_path)
    try:
        select_prediction_sheet(wb)
    except ValueError as e:
        raise ValueError(f"模板文件校验失败：{e}") from e
    finally:
        wb.close()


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
        other_funds_file=config.other_funds_file,
        funding_plan_file=config.funding_plan_file,
    )
    if source_files.prev_template_file:
        print(f"发现上月模板: {source_files.prev_template_file.name}")
        validate_template_file(source_files.prev_template_file)
    else:
        print("未发现上月模板，跳过计划列滚动填充")
        excluded_named = [
            path.name
            for path in sorted(config.source_dir.glob("*.xlsx"))
            if "现金流量" in path.name
            and "滚动预测" in path.name
            and any(marker in path.name for marker in TOOL_OUTPUT_MARKERS)
        ]
        if excluded_named:
            print(
                "提示: 源目录有滚动预测文件但名字含工具输出标记，不会作为上月模板: "
                + "、".join(excluded_named)
                + "。请把上月上报版改名为含'上报版'的文件名，或用 --prev-template 手动指定。"
            )

    validate_template_file(source_files.template_file)
    # 合并读取银行存款 + 其他货币资金(1012)辅助账（8月SPEC口径：1002 + 1012）
    # 双账齐备时，银行存款账的 POS 归集转账与其他货币账的商户收款是镜像，剔除避免重复计
    has_other_funds = source_files.other_funds_file is not None
    transactions = read_bank_ledger(source_files.bank_file, remove_pos_transfer=has_other_funds)
    if source_files.other_funds_file:
        print(f"发现其他货币资金辅助账: {source_files.other_funds_file.name}")
        other_transactions = read_other_funds_ledger(source_files.other_funds_file)
        transactions = pd.concat([transactions, other_transactions], ignore_index=True)
        transactions = transactions.drop_duplicates(
            subset=["日期", "核算账簿", "凭证号", "摘要", "amount_yuan"], keep="first"
        ).reset_index(drop=True)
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
    total_main = len(roll_records["主表"])
    total_sub = len(roll_records["副表"])
    total_end = len(roll_records["期末应收"])
    roll_total = total_main + total_sub + total_end

    roll_warning = ""
    if source_files.prev_template_file is None:
        roll_warning = (
            "警告：未识别到上月模板，历史计划/实际列与预测计划列均未滚动填充，"
            "输出仅有本月实际数据！请将上月上报版模板放入数据源目录后重跑。"
        )
    elif roll_total == 0:
        roll_warning = (
            f"警告：已识别上月模板 {source_files.prev_template_file.name}，"
            "但滚动填充写入0格，请检查该模板数据区是否为空（可能是拿错了模板文件）。"
        )
    if roll_warning:
        print(roll_warning)
    else:
        print(f"计划列滚动填充完成: 主表{total_main}格, 副表{total_sub}格, 月末应收{total_end}格")

    roll_forward_summary = {
        "prev_template": str(source_files.prev_template_file) if source_files.prev_template_file else "",
        "prev_template_name": source_files.prev_template_file.name if source_files.prev_template_file else "",
        "cells_main": total_main,
        "cells_subtable": total_sub,
        "cells_receivable_end": total_end,
        "warning": roll_warning,
    }

    summary_df, template_fill_df, variance_df, manual_review_df, actual_column_name = write_output_workbook(
        template_path=source_files.template_file,
        output_path=workbook_output,
        classified_df=classified,
        actual_month=config.actual_month,
        income_policy=config.income_policy,
    )

    # 资金计划刷新（2026-10-02）：当期《资金计划》覆盖的月份，主表计划列与副表
    # 黄色区（必须支付表）以资金计划万元数为准（填表说明第6条+用户裁决）；
    # 副表未覆盖月份回归主表同月计划镜像，消除上月底稿遗留占位数
    funding_changes: dict[str, list[dict]] = {}
    funding_plan_month = config.actual_month + 1 if config.actual_month < 12 else 1
    funding_plan_found = False  # 目标月计划是否解析成功；未解析=刷新未发生，门禁须如实降级
    if config.use_funding_plan and source_files.funding_plan_file:
        funding_plan = read_funding_plan(source_files.funding_plan_file, funding_plan_month)
        funding_plan_found = bool(funding_plan)
        if funding_plan:
            wb_out = load_workbook(workbook_output)
            ws_out = select_prediction_sheet(wb_out)
            funding_changes = apply_funding_plan(ws_out, funding_plan, funding_plan_month)
            wb_out.save(workbook_output)
            applied = len(funding_changes.get("主表", [])) + len(funding_changes.get("副表", []))
            print(
                f"资金计划刷新: {source_files.funding_plan_file.name}（{funding_plan_month}月计划），"
                f"主表 {len(funding_changes.get('主表', []))} 项、副表 {len(funding_changes.get('副表', []))} 项更新"
                if applied
                else f"资金计划刷新: {funding_plan_month}月计划与现值一致，无变更"
            )
        else:
            print(f"[资金计划] 文件存在但未找到 {funding_plan_month} 月计划 sheet，跳过刷新")
    elif not config.use_funding_plan:
        print("资金计划刷新: 已通过 --no-funding-plan 关闭")
    roll_forward_summary["funding_plan"] = {
        "file": str(source_files.funding_plan_file) if source_files.funding_plan_file else "",
        "month": funding_plan_month,
        "applied": bool(funding_changes),
        "changes": funding_changes,
    }

    # M03 现金流量表对账校验：经营收入 vs 模板收入、净增加额 vs 模板净现金流
    m03_data = read_m03_cashflow(source_files.m03_file)
    if m03_data:
        template_net = compute_template_net_cashflow(workbook_output, config.actual_month)
        # 模板收入小计(行13) 对应 M03 经营活动现金流入小计（含销售商品+收到其他经营）
        template_revenue_yuan = _template_revenue(workbook_output, config.actual_month)
        m03_reconcile = {
            "m03_file": str(source_files.m03_file),
            "m03_sales_inflow": m03_data.get("sales_inflow"),
            "m03_operating_inflow": m03_data.get("operating_inflow"),
            "m03_operating_net": m03_data.get("operating_net"),
            "m03_net_increase": m03_data.get("net_increase"),
            "template_revenue": template_revenue_yuan,
            "template_net": template_net,
        }
        if m03_data.get("operating_inflow") and template_revenue_yuan:
            m03_reconcile["sales_diff"] = template_revenue_yuan - m03_data["operating_inflow"]
        if m03_data.get("net_increase") and template_net is not None:
            m03_reconcile["net_diff"] = template_net - m03_data["net_increase"]

        # 分项桥接（2026-10-02 断根改造）：模板支出含投资/筹资性质行（租金支出=整租
        # 租金预付、工程成本/工程改造支出=资本性支出），M03 将其列投资/筹资活动；
        # 桥接时从工具经营流出剥离，与 M03 分项一一对应：
        #   经营流入小计: 工具非排除收入 ↔ M03 经营流入
        #   流出合计:     工具非排除支出(含投资/筹资性质行) ↔ M03 经营+投资+筹资流出
        #   非经营净额:   工具排除净额 − 投资/筹资性质支出行 ↔ M03 投资净额+筹资净额+汇率
        #   净增加额:     工具全账净额 ↔ M03 净增加额。四行差异应全为 0。
        income_all = float(classified.loc[classified["kind"] == "income", "amount_yuan"].sum())
        expense_all = float(classified.loc[classified["kind"] == "expense", "amount_yuan"].sum())
        income_op = float(classified.loc[(classified["kind"] == "income") & (classified["row_key"] != "EXCLUDE"), "amount_yuan"].sum())
        expense_op = float(classified.loc[(classified["kind"] == "expense") & (classified["row_key"] != "EXCLUDE"), "amount_yuan"].sum())
        exclude_net = (income_all - income_op) - (expense_all - expense_op)
        nonop_row_keys = ("租金支出", "工程成本", "工程改造支出")
        nonop_expense = float(
            classified.loc[
                (classified["kind"] == "expense") & (classified["row_key"].isin(nonop_row_keys)),
                "amount_yuan",
            ].sum()
        )
        tool_operating_outflow = expense_op - nonop_expense
        tool_nonop = exclude_net - nonop_expense
        m03_reconcile["tool_inflow"] = income_op
        m03_reconcile["tool_outflow"] = expense_op
        m03_reconcile["tool_operating_outflow"] = tool_operating_outflow
        m03_reconcile["tool_nonop_net"] = tool_nonop
        m03_reconcile["tool_net_increase"] = income_all - expense_all
        total_outflow_m03 = None
        if m03_data.get("operating_outflow") is not None:
            total_outflow_m03 = m03_data.get("operating_outflow", 0.0) + m03_data.get("investing_outflow", 0.0) + m03_data.get("financing_outflow", 0.0)
        # POS 待清算转账手续费口径调节（2026-11-27 实证：807.87+273.62=1,081.49）：
        # M03 将该手续费以净额冲减经营流入，模板按财务费用归口计入"其他业务支出"（经营流出）。
        # 调节：M03 经营流入/流出各加回该手续费，与模板总额口径对齐；净增加额不受影响。
        pos_transfer_fee = float(
            classified.loc[
                (classified["kind"] == "expense")
                & (classified["category_name"] == "其他业务支出")
                & classified["摘要"].astype(str).str.contains("转账手续费", na=False),
                "amount_yuan",
            ].sum()
        )
        m03_operating_inflow_adj = m03_data.get("operating_inflow")
        if m03_operating_inflow_adj is not None and pos_transfer_fee:
            m03_operating_inflow_adj = m03_operating_inflow_adj + pos_transfer_fee
        total_outflow_m03_adj = total_outflow_m03
        if total_outflow_m03_adj is not None and pos_transfer_fee:
            total_outflow_m03_adj = total_outflow_m03_adj + pos_transfer_fee
        m03_reconcile["pos_fee_adjust"] = pos_transfer_fee
        bridge_rows = [
            ("经营活动现金流入小计", m03_operating_inflow_adj, income_op),
            ("流出合计（经营+投资+筹资流出）", total_outflow_m03_adj, expense_op),
            ("非经营净额（内部往来/投资/筹资/汇率）", m03_data.get("nonop_net"), tool_nonop),
            ("现金及现金等价物净增加额", m03_data.get("net_increase"), income_all - expense_all),
        ]
        m03_reconcile["bridge"] = [
            {"item": name, "m03": m03, "tool": tool, "diff": (tool - m03) if m03 is not None else None}
            for name, m03, tool in bridge_rows
        ]
        for name, m03, tool in bridge_rows:
            if m03 is None:
                continue
            diff = tool - m03
            if abs(diff) > 20000:
                print(f"[M03分项对账] {name}: 工具 {tool:,.2f} vs M03 {m03:,.2f}，差异 {diff:,.2f} 元（>2万），请核对分类")
        roll_forward_summary["m03_reconcile"] = m03_reconcile
        if m03_reconcile.get("sales_diff") is not None and abs(m03_reconcile["sales_diff"]) > 20000:
            print(f"[M03对账] 模板收入 {template_revenue_yuan:,.0f} vs M03经营流入 {m03_data['operating_inflow']:,.0f}，"
                  f"差异 {m03_reconcile['sales_diff']:,.0f} 元（>2万），请核对分类")

    # 数据完整性门禁（2026-10-02）：附件缺失/覆盖不全时在报告显著提示，防静默降级
    completeness: dict[str, str] = {}
    if source_files.funding_plan_file is None:
        completeness["当期资金计划"] = "未提供：主表计划列与副表保持滚动值，未按资金计划刷新"
    elif not config.use_funding_plan:
        completeness["当期资金计划"] = "已提供但刷新被关闭（--no-funding-plan），主表计划列与副表保持滚动值"
    elif not funding_plan_found:
        completeness["当期资金计划"] = (
            f"不完整：文件存在但无法解析出 {funding_plan_month} 月计划"
            "（文件打不开/格式不符或未找到目标月 sheet），刷新未执行，"
            "主表计划列与副表保持滚动值；请核对资金计划文件是否为当期且可正常打开"
        )
    elif not funding_changes:
        completeness["当期资金计划"] = f"已提供（{funding_plan_month}月计划与现值一致，未做变更）"
    else:
        completeness["当期资金计划"] = f"已提供（{funding_plan_month}月计划刷新主表与副表黄色区）"
    if source_files.other_funds_file is None:
        completeness["其他货币资金辅助账"] = (
            "未提供：POS 商户收入仅按银行账归集净额计，存在手续费与月末在途差异风险；建议下期补导"
        )
    else:
        completeness["其他货币资金辅助账"] = "已提供（双账合并口径完整）"
    voucher_books = read_voucher_book_names(source_files.voucher_file)
    bank_books = sorted(classified["核算账簿"].dropna().unique().tolist())
    if source_files.voucher_file is None:
        completeness["凭证列表"] = "未提供：无凭证辅助核验"
    else:
        uncovered = [book for book in bank_books if not any(book in name for name in voucher_books)]
        if uncovered:
            completeness["凭证列表账簿覆盖"] = (
                f"不完整：银行账含 {len(bank_books)} 个账簿，凭证列表未覆盖 {'、'.join(uncovered)}；"
                "这些账簿的凭证辅助核验不可用，如需现金流量标签级对账请按全部账簿导出凭证列表"
            )
        else:
            completeness["凭证列表账簿覆盖"] = f"完整（{len(voucher_books)} 个账簿）"
    roll_forward_summary["completeness"] = completeness
    for key, message in completeness.items():
        if "未提供" in message or "不完整" in message:
            print(f"[数据完整性] {key}: {message}")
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
        roll_forward_summary=roll_forward_summary,
        shared_rules_enabled=config.use_shared_rules,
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
        shared_rules_enabled=config.use_shared_rules,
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
        roll_forward_summary=roll_forward_summary,
    )


def discover_source_files(
    base_dir: Path,
    source_dir: Path,
    bank_file: Path | None,
    template_file: Path | None,
    rules_file: Path | None,
    prev_template_file: Path | None = None,
    other_funds_file: Path | None = None,
    funding_plan_file: Path | None = None,
) -> SourceFiles:
    try:
        bank_path = resolve_optional_file(bank_file, source_dir, ["银行存款辅助明细账"], [".xlsx", ".xls"])
    except FileNotFoundError:
        # 导出名每月变（带连字符/缺"银行存款"），严格关键字落空时走容错兜底
        bank_path = resolve_bank_ledger_fallback(source_dir)
    template_path = resolve_template_file(template_file, base_dir, source_dir)
    try:
        rules_path = resolve_optional_file(rules_file, base_dir, ["分类规则"], [".csv"])
    except FileNotFoundError:
        # 分类规则可选（2026-10-29）：无 CSV 时回退内置一级规则+共享规则库，
        # 规则基准见根目录《费用分类与抵消规则.md》
        rules_path = None
    voucher_path = find_first_file(source_dir, ["凭证列表"], [".xlsx", ".xls"])
    fssc_path = find_first_file(source_dir, ["fssc"], [".xlsx", ".xls"])
    # M03 现金流量表：对账基准（经营流入/净增加额），可选
    m03_path = find_first_file(source_dir, ["M03"], [".xlsx", ".xls"]) or find_first_file(
        source_dir, ["现金流量表"], [".xlsx", ".xls"]
    )

    # 其他货币资金(1012)辅助明细账：POS商户收款、POS手续费、POS在途归集
    # （可选，存在时与银行存款账合并，口径才完整——8月SPEC：银行存款1002 + 其他货币资金1012）
    other_funds_path: Path | None = None
    if other_funds_file:
        other_funds_path = other_funds_file.resolve()
    else:
        other_funds_path = find_first_file(source_dir, ["其他货币资金"], [".xlsx", ".xls"])

    prev_template_path: Path | None = None
    if prev_template_file:
        prev_template_path = prev_template_file
    else:
        prev_template_path = find_prev_template(source_dir, template_path)

    # 资金计划（2026-10-02）：当期月度资金计划，刷新主表计划列与副表黄色区（可选）
    funding_plan_path: Path | None = None
    if funding_plan_file:
        funding_plan_path = funding_plan_file.resolve()
    else:
        funding_plan_path = find_first_file(source_dir, ["资金计划"], [".xlsx", ".xls"])

    return SourceFiles(
        bank_file=bank_path,
        template_file=template_path,
        rules_file=rules_path,
        voucher_file=voucher_path,
        fssc_file=fssc_path,
        prev_template_file=prev_template_path,
        other_funds_file=other_funds_path,
        m03_file=m03_path,
        funding_plan_file=funding_plan_path,
    )


# 源文件发现函数（resolve_template_file / _is_excel_lock_file / _is_tool_output_file /
# find_preferred_template_in_source / find_prev_template / resolve_optional_file /
# find_first_file / find_first_file_from_dirs）已于 2026-10-01 拆至
# cashflow_file_discovery.py，顶部导入回挂。


def read_bank_ledger(path: Path, remove_pos_transfer: bool = False) -> pd.DataFrame:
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

    # 双账合并时剔除"待清算商户款项…转账"（不含手续费）：这是 POS 商户资金从
    # 其他货币资金(1012)归集到银行存款的镜像划转，真实商户收入已在其他货币资金账的
    # "收到(XX)款项"里体现，剔除避免重复计。带"手续费"的真实支出不剔除。
    # 仅银行存款账时（remove_pos_transfer=False）保留，作为 POS 入账现金流计入收入。
    if remove_pos_transfer:
        data = data[
            ~(
                data["摘要"].str.contains("待清算商户款项", na=False)
                & data["摘要"].str.contains("转账", na=False)
                & ~data["摘要"].str.contains("手续费", na=False)
            )
        ].copy()

    data["amount_yuan"] = data.apply(
        lambda row: row["借方本币"] if row["kind"] == "income" else row["贷方本币"],
        axis=1,
    )
    data["日期"] = pd.to_datetime(data["日期"], errors="coerce")
    data = data[data["日期"].notna()].copy()
    return data


def read_other_funds_ledger(path: Path) -> pd.DataFrame:
    """读取其他货币资金(1012)辅助明细账，与银行存款账结构一致。

    口径（8月SPEC）：辅助明细账 = 银行存款1002 + 其他货币资金1012。
    其他货币资金账里的 POS 商户收款（借，对方科目为预收账款_租金/综合/固定/燃气等）
    是真实商户收入，计入模板；"待清算商户款项转账"是 POS 资金归集到银行的镜像，
    其商户收入源头已在本账的"收到(XX)款项"里体现，故此处剔除该镜像避免重复。
    """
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

    # 剔除"待清算商户款项…转账"（POS 资金从本账归集到银行存款的镜像划转）：
    # 商户收入源头在本账"收到(XX)款项"里，剔除避免与银行存款账的归集重复计。
    # 注意：带"手续费"的是真实支出（归其他业务支出），不能剔除。
    data = data[
        ~(
            data["摘要"].str.contains("待清算商户款项", na=False)
            & data["摘要"].str.contains("转账", na=False)
            & ~data["摘要"].str.contains("手续费", na=False)
        )
    ].copy()

    data["amount_yuan"] = data.apply(
        lambda row: row["借方本币"] if row["kind"] == "income" else row["贷方本币"],
        axis=1,
    )
    data["日期"] = pd.to_datetime(data["日期"], errors="coerce")
    data = data[data["日期"].notna()].copy()
    return data


def read_m03_cashflow(path: Path | None) -> dict[str, float]:
    """读取 M03 现金流量表的关键对账项（本月金额列）。

    返回 {key: 金额(元)}：
      sales_inflow     销售商品、提供劳务收到的现金
      other_op_inflow  收到其他与经营活动有关的现金
      operating_inflow 经营活动现金流入小计
      purchase_outflow 购买商品、接受劳务支付的现金
      payroll_outflow  支付给职工以及为职工支付的现金
      tax_outflow      支付的各项税费
      other_op_outflow 支付其他与经营活动有关的现金
      operating_outflow 经营活动现金流出小计
      operating_net    经营活动产生的现金流量净额
      nonop_net        投资+筹资+汇率变动净额合计（非经营净额）
      net_increase     现金及现金等价物净增加额
    """
    if path is None or not path.exists():
        return {}

    result: dict[str, float] = {}
    nonop_components = 0.0
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                if not row:
                    continue
                # M03 为左右双栏：A列(经营)+F列(投资/筹资/净增加额)，都可能是项目名。
                # 本月金额固定在左栏 B / 右栏 G，其后列为本期累计/上年同月/上年同期，
                # 不得向后扫描（2026-10-02 实证：购建固定资产本月 0、本期累计 9,560，
                # 向后扫描会把累计值误当本月，导致非经营净额差 9,560）
                for label_col, val_col in ((0, 1), (5, 6)):
                    if len(row) <= val_col:
                        continue
                    label = str(row[label_col]).strip() if row[label_col] is not None else ""
                    if not label:
                        continue
                    cell = row[val_col] if len(row) > val_col else None
                    if not isinstance(cell, (int, float)) or cell == 0:
                        continue
                    value = float(cell)
                    if "销售商品" in label and "收到" in label:
                        result["sales_inflow"] = value
                    elif "收到其他与经营活动有关的现金" in label:
                        result["other_op_inflow"] = value
                    elif "经营活动现金流入小计" in label:
                        result["operating_inflow"] = value
                    elif "购买商品" in label and "支付" in label:
                        result["purchase_outflow"] = value
                    elif "支付给职工" in label:
                        result["payroll_outflow"] = value
                    elif label.startswith("支付的各项税费"):
                        result["tax_outflow"] = value
                    elif "支付其他与经营活动有关的现金" in label:
                        result["other_op_outflow"] = value
                    elif "经营活动现金流出小计" in label:
                        result["operating_outflow"] = value
                    elif "经营活动产生的现金流量净额" in label:
                        result["operating_net"] = value
                    elif "投资活动现金流出小计" in label:
                        result["investing_outflow"] = value
                    elif "筹资活动现金流出小计" in label:
                        result["financing_outflow"] = value
                    elif "投资活动产生的现金流量净额" in label or "筹资活动产生的现金流量净额" in label or "汇率变动" in label:
                        nonop_components += value
                    elif "现金及现金等价物净增加额" in label:
                        result["net_increase"] = value
    finally:
        wb.close()
    if nonop_components:
        result["nonop_net"] = nonop_components
    return result


def _template_revenue(workbook_path: Path, actual_month: int) -> float:
    """模板实际列的经营收入小计（行13 = SUM(行8:12)，即乙方租金/物业等经营收入，元）。"""
    try:
        wb = load_workbook(workbook_path, data_only=True, read_only=True)
        try:
            ws = select_prediction_sheet(wb)
            actual_col = detect_actual_column(ws, actual_month)
            revenue = 0.0
            for r in [8, 9, 10, 11, 12]:
                v = ws.cell(r, actual_col).value
                revenue += float(v) if isinstance(v, (int, float)) else 0.0
            return round(revenue * 10000, 2)
        finally:
            wb.close()
    except Exception:
        return 0.0


FUNDING_PLAN_SUMMARY_ROWS = {
    "甲方收入合计",
    "乙方收入合计",
    "经营支出小计",
    "支出合计",
    "净现金流",
    "金额合计",
    "预计本月支出金额合计",
}


def read_funding_plan(path: Path | None, target_month: int) -> dict[str, float]:
    """读取当期《资金计划》xlsx 的成本费用支出计划（单位：万元）。

    文件特征（2026年10月实例）：多个历史遗留 sheet（滇池银河/袁晓岑/现金预测汇总），
    目标 sheet 的首行标题含"XXXX年N月"且前几行含"成本费用支出计划"结构标记；
    sheet 名可能滞后（名为"2026年9月"内容实为 10 月计划），必须按标题行选择。
    返回 {canonical_key: 万元值}，key 形如 "甲方|租金及物业"/"乙方|租金/物业"/"公共事业费"。
    """
    if path is None or not path.exists():
        return {}

    import re as _re

    target_sheet = None
    wb = None
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            title_text = ""
            structure_ok = False
            for r in range(1, 6):
                for c in range(1, 4):
                    v = ws.cell(row=r, column=c).value
                    if v is None:
                        continue
                    text = str(v)
                    if r == 1:
                        title_text += text + " "
                    if "成本费用支出计划" in text or "现金收支项目" in text:
                        structure_ok = True
            if not structure_ok:
                continue
            m = _re.search(r"(20\d{2})年(\d{1,2})月", title_text)
            if m and int(m.group(2)) == target_month:
                target_sheet = ws
                break
    except Exception:
        # 打不开（非 xlsx 格式如 .xls、文件损坏）与解析失败统一降级为空计划，
        # 由数据完整性门禁如实提示，不得让整个填报中断
        if wb is not None:
            wb.close()
        return {}
    if wb is None:
        return {}
    if target_sheet is None:
        wb.close()
        return {}

    plan: dict[str, float] = {}
    block = "owner"  # 依次经历 owner(甲方收入) -> operator(乙方收入) -> expense(支出)
    try:
        for row in target_sheet.iter_rows(min_row=1, max_row=60, max_col=6, values_only=True):
            label = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            if not label:
                continue
            if label in FUNDING_PLAN_SUMMARY_ROWS:
                if label == "甲方收入合计":
                    block = "operator"
                elif label == "乙方收入合计":
                    block = "expense"
                continue
            if label.startswith(("单独列示", "投融资", "填报日账面资金", "三公经费", "在职员工人工成本", "外包人工成本")):
                continue
            amount = None
            if len(row) > 3 and isinstance(row[3], (int, float)):
                amount = float(row[3])
            if amount is None:
                continue
            if block == "owner":
                plan[f"甲方|{label}"] = amount
            elif block == "operator":
                plan[f"乙方|{label}"] = amount
            else:
                plan[label] = amount
    finally:
        wb.close()
    return plan


def apply_funding_plan(
    worksheet,
    funding_plan: dict[str, float],
    target_month: int,
) -> dict[str, list[dict]]:
    """把资金计划（万元）刷新进已填报工作簿的计划列。

    - 主表：{target_month}月计划列，按资金计划逐项刷新（甲方/乙方收入+支出）；
    - 副表（必须支付表）：资金计划月份列以资金计划为准（用户裁决，黄色区）；
      其余月份列回归"主表同月计划镜像"，消除上月底稿遗留的占位数
      （2026-10-02 实证：上月底稿副表工程改造支出行硬编码 10,11,12,13,14,15）。
    返回 {sheet区: [ {项目, 月份, 原值, 新值} ]} 供报告披露。
    """
    from openpyxl.utils import get_column_letter as _gcl

    header_row = 4
    month_col: int | None = None
    month_cols: dict[int, int] = {}
    for c in range(1, worksheet.max_column + 1):
        v = worksheet.cell(row=header_row, column=c).value
        if isinstance(v, str) and v.strip().endswith("月计划"):
            try:
                m = int(v.strip().replace("月计划", "").strip())
            except ValueError:
                continue
            month_cols[m] = c
            if m == target_month:
                month_col = c
    if month_col is None:
        return {}

    # 主表行索引（B列标签；"其他业务收入"在甲方/乙方各出现一次，按出现顺序区分）
    main_rows: dict[tuple[str, str], int] = {}
    label_rows: dict[str, int] = {}
    block = "owner"
    seen_owner_other = False
    for r in range(5, 41):
        label = worksheet.cell(row=r, column=2).value
        label = str(label).strip() if label is not None else ""
        if not label:
            continue
        if label == "甲方收入合计":
            block = "operator"
            continue
        if label == "收入小计":
            block = "expense"
            continue
        if label in ("乙方收入合计", "经营支出小计", "支出合计", "净现金流"):
            continue
        if block == "owner":
            main_rows[("owner", label)] = r
            if label == "其他业务收入":
                seen_owner_other = True
        elif block == "operator":
            main_rows[("operator", label)] = r
        else:
            label_rows.setdefault(label, r)

    def resolve_main_row(key: str) -> int | None:
        if key.startswith("甲方|"):
            return main_rows.get(("owner", key.split("|", 1)[1]))
        if key.startswith("乙方|"):
            return main_rows.get(("operator", key.split("|", 1)[1]))
        return label_rows.get(key)

    changes: dict[str, list[dict]] = {"主表": [], "副表": []}

    # 1) 主表刷新
    for key, value in funding_plan.items():
        row = resolve_main_row(key)
        if row is None:
            continue
        cell = worksheet.cell(row=row, column=month_col)
        old = cell.value
        if isinstance(old, str) and old.startswith("="):
            continue  # 公式行（小计/合计）不动
        if old is None or abs(float(old) - value) > 1e-9:
            cell.value = value
            cell.number_format = "0.00"
            name = key.split("|", 1)[1] if "|" in key else key
            side = "甲方" if key.startswith("甲方|") else ("乙方" if key.startswith("乙方|") else "支出")
            changes["主表"].append({"项目": f"{side}·{name}", "原值(万元)": old, "新值(万元)": value})

    # 2) 副表刷新（列24=项目 的副表块）
    sub_header_row = None
    for r in range(29, 45):
        if str(worksheet.cell(row=r, column=24).value or "").strip() == "项目":
            sub_header_row = r
            break
    if sub_header_row is None:
        return changes

    sub_month_cols: dict[int, int] = {}
    for c in range(25, worksheet.max_column + 1):
        v = worksheet.cell(row=sub_header_row, column=c).value
        if isinstance(v, str) and v.strip().endswith("月计划"):
            try:
                sub_month_cols[int(v.strip().replace("月计划", "").strip())] = c
            except ValueError:
                continue

    for r in range(sub_header_row + 1, sub_header_row + 12):
        name = str(worksheet.cell(row=r, column=24).value or "").strip()
        if not name or name == "合计":
            continue
        main_row = label_rows.get(name)
        for month, col in sub_month_cols.items():
            cell = worksheet.cell(row=r, column=col)
            old = cell.value
            if isinstance(old, str) and old.startswith("="):
                continue
            new_value = None
            if month == target_month:
                new_value = funding_plan.get(name)
            if new_value is None and main_row is not None:
                main_cell = worksheet.cell(row=main_row, column=month_cols.get(month, month_col))
                if not (isinstance(main_cell.value, str) and main_cell.value.startswith("=")):
                    new_value = main_cell.value
            if new_value is None:
                continue
            if old is None or abs(float(old) - float(new_value)) > 1e-9:
                cell.value = new_value
                cell.number_format = "0.00"
                changes["副表"].append(
                    {"项目": name, "月份": f"{month}月", "原值(万元)": old, "新值(万元)": new_value}
                )
    return changes


def compute_template_net_cashflow(workbook_path: Path, actual_month: int) -> float | None:
    """从填报后的模板计算净现金流（元）。返回 None 表示找不到实际列。"""
    try:
        wb = load_workbook(workbook_path, data_only=True, read_only=True)
        try:
            ws = select_prediction_sheet(wb)
            actual_col = detect_actual_column(ws, actual_month)
            # 模板行语义：收入小计(行13)=SUM(8:12)，支出合计(行27)=24+25+26，净现金流(行28)=行13-行27
            revenue = 0.0
            for r in [8, 9, 10, 11, 12]:
                v = ws.cell(r, actual_col).value
                revenue += float(v) if isinstance(v, (int, float)) else 0.0
            expense = 0.0
            for r in [14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 25, 26]:
                v = ws.cell(r, actual_col).value
                expense += float(v) if isinstance(v, (int, float)) else 0.0
            owner_rev = 0.0
            for r in [5, 6]:
                v = ws.cell(r, actual_col).value
                owner_rev += float(v) if isinstance(v, (int, float)) else 0.0
            net = owner_rev + revenue - expense
            return round(net * 10000, 2)
        finally:
            wb.close()
    except Exception:
        return None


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


def _voucher_sheet_book_name(path: Path, sheet_name: str) -> str:
    """单个凭证 sheet 的账簿名：sheet 名即真实账簿名时直接用；
    泛名（Sheet1 等）时读该 sheet 表头"账簿：X 期间"提取。"""
    if sheet_name and not sheet_name.lower().startswith("sheet"):
        return sheet_name
    try:
        raw = pd.read_excel(path, sheet_name=sheet_name, header=None, nrows=2)
        for cell in raw.astype(str).values.flatten():
            token = str(cell).strip()
            if token.startswith("账簿：") or token.startswith("账簿:"):
                name = token.replace("账簿：", "", 1).replace("账簿:", "", 1).strip()
                parts = name.split()
                if parts:
                    return parts[0]
    except Exception:
        pass
    return sheet_name


def read_voucher_book_names(path: Path | None) -> list[str]:
    """凭证列表覆盖的全部账簿名单（每 sheet 一个账簿），用于数据完整性门禁。"""
    names: list[str] = []
    if path is None or not path.exists():
        return names
    try:
        with pd.ExcelFile(path) as xls:
            for sheet_name in xls.sheet_names:
                name = _voucher_sheet_book_name(path, sheet_name)
                if name and name not in names:
                    names.append(name)
    except Exception:
        pass
    return names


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
        # 账簿名：sheet 名即真实账簿名（本项目导出惯例）；泛名 sheet 回退读表头"账簿：X"
        sheet_df["核算账簿"] = _voucher_sheet_book_name(path, sheet_name)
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


def load_rule_table(path: Path | None) -> pd.DataFrame:
    if path is None:
        # 分类规则可选：未提供 CSV 时返回空表，仅走内置一级规则+共享规则库
        return pd.DataFrame(
            columns=["id", "category_code", "category_name", "category_type",
                     "rule_type", "rule_value", "priority", "is_active"]
        )
    rules = pd.read_csv(path)
    rules = rules[rules["is_active"] == 1].copy()
    rules = rules.sort_values(["category_type", "priority", "id"]).reset_index(drop=True)
    return rules


def load_shared_rules(json_path: Path) -> list[dict]:
    """读取共享分类规则 json，转译为与 PRIMARY_RULES 同构的 V1 规则列表。

    只转译 SHARED_TO_V1_CATEGORY_MAP 中裁决"接线"的类别（未映射类别跳过，
    理由见映射表尾注释）；json 文档顺序即匹配优先级（首中优先），转译后
    保持该顺序。json 含 pos/IT/ipv6 等小写关键词，本 tier 的规则由
    classify_single_row 以大小写不敏感方式调用 match_rule。
    """
    path = Path(json_path)
    if not path.exists():
        raise FileNotFoundError(f"共享规则库文件不存在: {path}")
    data = json.loads(path.read_text(encoding="utf-8"))
    categories = data.get("categories")
    if not isinstance(categories, dict):
        raise ValueError(f"共享规则库格式异常（缺少 categories 字段）: {path}")

    rules: list[dict] = []
    for shared_name, spec in categories.items():
        mapping = SHARED_TO_V1_CATEGORY_MAP.get(shared_name)
        if mapping is None:
            continue
        keywords = [str(kw) for kw in spec.get("keywords", []) if str(kw).strip()]
        if not keywords:
            continue
        rule: dict = {
            "kind": mapping["kind"],
            "category_name": mapping["category_name"],
            "include_any": keywords,
            "shared_category": shared_name,
        }
        exclude_keywords = [str(kw) for kw in spec.get("exclude_keywords", []) if str(kw).strip()]
        if exclude_keywords:
            rule["exclude_any"] = exclude_keywords
        if mapping.get("row_key"):
            rule["row_key"] = mapping["row_key"]
        rules.append(rule)
    return rules


INCOME_REFUND_KEYWORDS = [
    "误打款退还",
    "误打款退回",
    "待确认款项退还",
    "待确认款项退回",
    "未知款项退还",
    "未知款项退回",
]

# 退还类兜底模式（2026-10-28 M03 分项对账实证）：摘要同时含"退还/退回"与此前已收
# 收入性质词（预缴租金/综管费/租金等）的银行流出——如"退还融城园城A1A商户贵州茅台
# 预缴租金及综管费"20,950.73，M03 以负数冲减本期经营流入而非计支出。
# 注意不含保证金/押金：保证金是往来科目，退还时 M03 计"支付其他与经营活动有关的现金"
# （流出），同月实证 47,000+2,466.80 两笔保证金退还计流出才能与 M03 对平，翻成负收入
# 反而错位。即：只翻"收入类退还"，不翻"往来类退还"。
INCOME_REFUND_REFUND_WORDS = ["退还", "退回"]
INCOME_REFUND_TARGET_WORDS = [
    "预缴",
    "预收",
    "综管费",
    "综合管理费",
    "租金",
]


def is_income_refund_row(row: pd.Series) -> bool:
    """银行流出中属于"此前已计收入的款项退回"的行。

    M03 口径（2026-10-02 实证）：此类退回以负数冲减本期经营流入（销售商品），
    与原收入笔对称；工具侧翻转为负收入参与收入行合计，而非计入支出。
    """
    if str(row.get("kind")) != "expense":
        return False
    text = str(row.get("摘要", ""))
    if any(keyword in text for keyword in INCOME_REFUND_KEYWORDS):
        return True
    return any(word in text for word in INCOME_REFUND_REFUND_WORDS) and any(
        word in text for word in INCOME_REFUND_TARGET_WORDS
    )


def is_labor_cost_offset_row(row: pd.Series) -> bool:
    """银行流入中属于"冲销往期人工成本"的行（如产假工资补偿款）。

    M03 口径（2026-11-27 实证）：产假工资补偿款 34,703.45 当月仅此一笔流入，
    实为冲销往期人工成本；M03 以负数冲减本期职工薪酬类流出而非计经营流入。
    工具侧翻转为负支出、归人工成本行，与 M03 分项对账口径一致。
    """
    if str(row.get("kind")) != "income":
        return False
    text = str(row.get("摘要", ""))
    return "产假" in text


def is_pos_transfer_fee_row(row: pd.Series) -> bool:
    """银行流出中属于"POS 待清算商户款项转账手续费"的行。

    M03 口径（2026-11-27 实证）：该类手续费以净额冲减本期经营流入（销售商品收到的
    现金），模板须同为负收入才能让"经营活动现金流出小计"与 M03 逐行一致；银行账户
    管理费等常规手续费不属于此类，仍按财务费用归口计入其他业务支出。
    """
    if str(row.get("kind")) != "expense":
        return False
    return "转账手续费" in str(row.get("摘要", ""))


def classify_transactions(df: pd.DataFrame, rules: pd.DataFrame, config: RunConfig) -> pd.DataFrame:
    classified = df.copy()
    classified["ledger_side"] = classified["核算账簿"].apply(
        lambda name: detect_ledger_side(
            name,
            owner_keywords=config.owner_ledger_keywords,
            operator_keywords=config.operator_ledger_keywords,
        )
    )
    # 收入冲回（2026-10-02 M03 分项对账实证）：先于分类把"误打款/待确认款项退还"
    # 类银行流出翻转为负收入，分类后归入收入行冲减，与 M03 冲减销售商品口径一致
    refund_mask = classified.apply(is_income_refund_row, axis=1)
    if refund_mask.any():
        classified.loc[refund_mask, "kind"] = "income"
        classified.loc[refund_mask, "amount_yuan"] = -classified.loc[refund_mask, "amount_yuan"].astype(float)
        print(f"收入冲回翻转: {int(refund_mask.sum())} 笔（此前收入的误打款/待确认款项退回，冲减本期收入）")
    # 人工成本冲销（2026-11-27 M03 实证）：产假工资补偿类银行流入翻转为负支出，
    # 归人工成本行，与 M03 冲减职工薪酬口径一致
    labor_offset_mask = classified.apply(is_labor_cost_offset_row, axis=1)
    if labor_offset_mask.any():
        classified.loc[labor_offset_mask, "kind"] = "expense"
        classified.loc[labor_offset_mask, "amount_yuan"] = -classified.loc[labor_offset_mask, "amount_yuan"].astype(float)
        print(f"人工成本冲销翻转: {int(labor_offset_mask.sum())} 笔（产假工资补偿，冲减本期人工成本）")
    # POS 待清算转账手续费冲减收入（2026-11-27 M03 实证）：M03 以净额冲减经营流入，
    # 工具侧翻转为负收入归主营业务收入行，使模板经营流出小计与 M03 逐行一致
    pos_fee_mask = classified.apply(is_pos_transfer_fee_row, axis=1)
    if pos_fee_mask.any():
        classified.loc[pos_fee_mask, "kind"] = "income"
        classified.loc[pos_fee_mask, "amount_yuan"] = -classified.loc[pos_fee_mask, "amount_yuan"].astype(float)
        print(f"POS转账手续费冲减收入翻转: {int(pos_fee_mask.sum())} 笔（M03 净额口径）")
    # R-5：共享规则 tier 默认开（2026-10-01 裁决确认）；开启时从 <base_dir>/rules_shared
    # 加载，开关关闭则 shared_rules 为空列表，分类路径与接入前逐字节等价
    shared_rules: list[dict] = []
    if config.use_shared_rules:
        shared_path = config.base_dir / SHARED_RULES_REL_PATH
        shared_rules = load_shared_rules(shared_path)
        print(f"共享规则库已接入: {shared_path}（{len(shared_rules)} 条，位于一级规则与CSV规则之间）")
    outputs = classified.apply(
        lambda row: classify_single_row(
            row,
            rules,
            income_policy=config.income_policy,
            shared_rules=shared_rules,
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
    shared_rules: list[dict] | None = None,
) -> tuple[str | None, str | None, str | None, bool]:
    text = build_match_text(row)
    kind = str(row["kind"])
    ledger_side = str(row.get("ledger_side", "operator"))

    if should_exclude_transaction(text, counterpart_account=str(row.get("对方科目名称", ""))):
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

    # R-5 共享规则 tier（2026-10-01 起默认开）：位于一级规则之后、CSV 规则之前。
    # 开关关闭时 shared_rules 为空，本循环不执行，分类路径与接入前一致。
    # 共享 json 含 pos/IT/ipv6 等小写关键词，本 tier 使用大小写不敏感匹配。
    for rule in shared_rules or []:
        if rule["kind"] != kind:
            continue
        if match_rule(text, rule, case_sensitive=False):
            row_key = resolve_row_key(
                kind=kind,
                category_name=rule["category_name"],
                ledger_side=ledger_side,
                income_policy=income_policy,
                explicit_row_key=rule.get("row_key"),
            )
            if row_key:
                return row_key, rule["category_name"], f"共享规则: {rule['shared_category']}", False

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


def should_exclude_transaction(text: str, counterpart_account: str = "") -> bool:
    # 排除原则：只排除公司内部资金往来/划拨，以及冲回/结转类非现金收支
    # "待确认款项"只是科目暂挂（对方科目可能为外部单位），不是内部往来，不在此排除，
    # 由分类规则按摘要/对方科目继续归入对应科目（如待清算商户款项归租金收入）
    #
    # 应付账款_内部单位 不排除（2026-10-02 M03 分项对账实证）：集中支付模式下项目
    # 直接对外付款挂账总部，款实际付给合并范围外供应商（如园城付三季度物业费
    # 131,471.33，M03 计入"购买商品接受劳务支付的现金"），按内部往来排除会漏计
    # 真实经营流出。仅当摘要呈资金划拨/调拨特征时仍按划拨排除。
    if "应付账款_内部单位" in counterpart_account:
        if not any(keyword in text for keyword in ("资金划拨", "划拨", "调拨")):
            return False
    # 应收账款_内部单位 不排除（2026-10-28 M03 分项对账实证）：曲靖项目第二季度
    # 委托管理收入 72 万，对方科目挂"应收账款_内部单位_应收服务费"，M03 计入
    # "经营活动现金流入小计"，属真实经营收入；按内部往来排除会漏计真实经营流入
    # （与 应付账款_内部单位、租赁付款额 两处 carve-out 同一口径：科目名带"内部单位"
    # 不代表现金流是内部往来，以 M03 分项归属为准）。仅当摘要呈资金划拨/调拨特征时
    # 仍按划拨排除。
    if "应收账款_内部单位" in counterpart_account:
        if not any(keyword in text for keyword in ("资金划拨", "划拨", "调拨")):
            return False
    # 租赁付款额 不排除（2026-10-02 M03 分项对账实证）：整租租金预付款 150 万进 M03
    # "支付其他与筹资活动有关的现金"且未被汇总抵销=收款方（业主公司）在合并范围外，
    # 属真实租赁付款；8月同性质付款计入租金支出行并与 M03 对平。对方科目挂
    # "租赁负债_内部单位"指总部持有租赁负债，不代表收款方为内部单位。
    if "租赁付款额" in counterpart_account and "资金划拨" not in text:
        if any(keyword in text for keyword in ("租金", "租赁")):
            return False
    if any(keyword in text for keyword in EXCLUSION_KEYWORDS):
        return True

    # 注意：待清算商户款项"转账"是实际入账的现金流（POS商户资金从其他货币资金归集到
    # 银行存款），不是排除项。合并双账时其镜像已在 read_other_funds_ledger 中剔除，
    # 这里保留银行存款账上的归集收入，避免漏计。带"手续费"的真实支出由其他业务支出规则处理。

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


def match_rule(text: str, rule: dict, case_sensitive: bool = True) -> bool:
    """子串匹配规则。默认大小写敏感（现状）；共享规则 tier 传入 False。

    注意大小写不敏感模式仅用于共享 json 规则（含 pos/IT/ipv6 等小写关键词），
    一级规则保持敏感的现状行为不变。
    """
    include_any = rule.get("include_any", [])
    include_all = rule.get("include_all", [])
    exclude_any = rule.get("exclude_any", [])

    if not case_sensitive:
        text = text.lower()
        include_any = [keyword.lower() for keyword in include_any]
        include_all = [keyword.lower() for keyword in include_all]
        exclude_any = [keyword.lower() for keyword in exclude_any]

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
    if "row_key" not in baseline_df.columns:
        # 模板未检出“X月实际”列（预测期模板仅列计划列）时无正式底稿基准可比，
        # 返回带标准列的空表，由下游按“无差异预警”呈现，而非 merge 缺列崩溃
        return pd.DataFrame(
            columns=[
                "row_key",
                "模板行号",
                "基准金额（万元）",
                "本次金额（万元）",
                "差异（万元）",
                "预警等级",
                "预警说明",
            ]
        )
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
    available = "、".join(workbook.sheetnames)
    raise ValueError(
        f"模板中未找到包含'滚动预测'的工作表。\n"
        f"该文件中实际包含的工作表为：{available}\n"
        f"请确认您选择的是现金流量滚动预测模板，而非资金计划表或其他文件。"
    )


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


def collect_month_columns(worksheet: Worksheet, header_row: int, pattern: str) -> dict[int, list[int]]:
    """按 header_row 行的列标题收集 {月份: [列号...]}，保持列出现顺序。

    同一月份可能出现两次（如"1月计划"既有历史区1月也有预测区次年1月），
    滚动填充时按出现顺序一一配对：历史区配历史区，预测区配预测区。
    """
    columns: dict[int, list[int]] = {}
    for column in range(1, worksheet.max_column + 1):
        header = str(worksheet.cell(header_row, column).value or "").strip()
        match = re.search(pattern, header)
        if match:
            columns.setdefault(int(match.group(1)), []).append(column)
    return columns


def _copy_paired_columns(
    prev_ws: Worksheet,
    curr_ws: Worksheet,
    prev_columns: dict[int, list[int]],
    curr_columns: dict[int, list[int]],
    row_range: tuple[int, int],
    records: list[dict],
    kind_label: str,
) -> None:
    """同月配对复制列数据：prev 第 i 次出现的 N 月列 -> curr 第 i 次出现的 N 月列。"""
    for month in sorted(prev_columns):
        if month not in curr_columns:
            continue
        for prev_col, curr_col in zip(prev_columns[month], curr_columns[month]):
            for row in range(row_range[0], row_range[1] + 1):
                prev_val = prev_ws.cell(row, prev_col).value
                if prev_val is None or prev_val == "":
                    continue

                curr_existing = curr_ws.cell(row, curr_col).value
                if curr_existing is not None and curr_existing != "":
                    continue

                numeric_val = normalize_numeric_value(prev_val)
                write_val = numeric_val if numeric_val != 0 else prev_val
                curr_ws.cell(row, curr_col).value = write_val

                row_label_a = str(curr_ws.cell(row, 1).value or "").strip()
                row_label_b = str(curr_ws.cell(row, 2).value or "").strip()
                records.append(
                    {
                        "行": row,
                        "项目": f"{row_label_a}|{row_label_b}",
                        "类型": kind_label,
                        "源列": f"{get_column_letter(prev_col)}({month}月{kind_label})",
                        "目标列": f"{get_column_letter(curr_col)}({month}月{kind_label})",
                        "源值": str(prev_val),
                        "写入值": str(write_val),
                    }
                )


def roll_forward_plan_data(
    current_workbook_path: Path,
    prev_template_path: Path | None,
    actual_month: int = 0,
) -> dict[str, list[dict]]:
    """从上月模板按"同月映射"滚动填充当前模板。

    规则（经 26.7.3上报版 -> 26.7.27上报版 逐列比对验证）：
    - 历史"N月计划/N月实际"列 = 上月模板同月同位置列，同月复制；
    - 预测区"N月计划"列 = 上月模板预测区同月列（如上月表的9月计划 -> 本月表9月计划）；
    - 上月预测区最后一个月之后的"新月份"（如本月表新增的2月计划）无来源，留空人工填写；
    - 已有值的单元格（含公式行）一律不覆盖。
    """
    if prev_template_path is None or not prev_template_path.exists():
        return {"主表": [], "副表": [], "期末应收": []}

    prev_wb_data = load_workbook(prev_template_path, data_only=True)
    prev_ws_data = select_prediction_sheet(prev_wb_data)
    curr_wb = load_workbook(current_workbook_path)
    curr_ws = select_prediction_sheet(curr_wb)

    main_records: list[dict] = []
    sub_records: list[dict] = []
    end_records: list[dict] = []

    # 主表：计划列 + 实际列（第4行标题），同月按出现顺序配对
    for pattern, kind_label in ((r"(\d+)月计划$", "计划"), (r"(\d+)月实际$", "实际")):
        prev_cols = collect_month_columns(prev_ws_data, 4, pattern)
        curr_cols = collect_month_columns(curr_ws, 4, pattern)
        _copy_paired_columns(prev_ws_data, curr_ws, prev_cols, curr_cols, PLAN_ROW_RANGE, main_records, kind_label)

    # 月末应收未收/应付未付列（第3行标题，如"8月末应收未收/应付未付"），同月配对
    prev_end_cols = collect_month_columns(prev_ws_data, 3, r"(\d+)月末应收")
    curr_end_cols = collect_month_columns(curr_ws, 3, r"(\d+)月末应收")
    _copy_paired_columns(prev_ws_data, curr_ws, prev_end_cols, curr_end_cols, PLAN_ROW_RANGE, end_records, "月末应收")

    # 副表（当月必须支付明细，位于主表下方；行结构各月可能不同，必须按"项目"名称匹配行）
    prev_item_col = _find_subtable_item_column(prev_ws_data)
    curr_item_col = _find_subtable_item_column(curr_ws)
    if prev_item_col is not None and curr_item_col is not None:
        prev_sub_cols = collect_month_columns(prev_ws_data, 31, r"(\d+)月计划$")
        curr_sub_cols = collect_month_columns(curr_ws, 31, r"(\d+)月计划$")
        _copy_subtable_by_item(
            prev_ws_data,
            curr_ws,
            prev_item_col,
            curr_item_col,
            prev_sub_cols,
            curr_sub_cols,
            sub_records,
        )

    curr_wb.save(current_workbook_path)
    curr_wb.close()
    prev_wb_data.close()

    return {"主表": main_records, "副表": sub_records, "期末应收": end_records}


def _find_subtable_item_column(worksheet: Worksheet) -> int | None:
    """在第31行查找副表"项目"列（副表标题行）。"""
    for column in range(1, worksheet.max_column + 1):
        if str(worksheet.cell(31, column).value or "").strip() == "项目":
            return column
    return None


def _copy_subtable_by_item(
    prev_ws: Worksheet,
    curr_ws: Worksheet,
    prev_item_col: int,
    curr_item_col: int,
    prev_sub_cols: dict[int, list[int]],
    curr_sub_cols: dict[int, list[int]],
    records: list[dict],
) -> None:
    """副表按"项目"名称匹配行、按同月配对列复制（新旧模板副表行数/顺序可能不同）。"""
    prev_item_rows: dict[str, int] = {}
    for row in range(31, 41):
        name = str(prev_ws.cell(row, prev_item_col).value or "").strip()
        if name and name not in ("项目", "合计"):
            prev_item_rows[name] = row

    for row in range(31, 41):
        item = str(curr_ws.cell(row, curr_item_col).value or "").strip()
        if not item or item in ("项目", "合计") or item not in prev_item_rows:
            continue
        prev_row = prev_item_rows[item]

        for month in sorted(prev_sub_cols):
            if month not in curr_sub_cols:
                continue
            for prev_col, curr_col in zip(prev_sub_cols[month], curr_sub_cols[month]):
                prev_val = prev_ws.cell(prev_row, prev_col).value
                if prev_val is None or prev_val == "":
                    continue

                curr_existing = curr_ws.cell(row, curr_col).value
                if curr_existing is not None and curr_existing != "":
                    continue

                numeric_val = normalize_numeric_value(prev_val)
                write_val = numeric_val if numeric_val != 0 else prev_val
                curr_ws.cell(row, curr_col).value = write_val
                records.append(
                    {
                        "行": row,
                        "项目": f"副表|{item}",
                        "类型": "计划",
                        "源列": f"{get_column_letter(prev_col)}({month}月计划)",
                        "目标列": f"{get_column_letter(curr_col)}({month}月计划)",
                        "源值": str(prev_val),
                        "写入值": str(write_val),
                    }
                )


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
    shared_rules_enabled: bool = False,
) -> None:
    source_rows = [
        {"项目": "主取数来源", "说明": "现金流明细账"},
        {"项目": "凭证辅助核验", "说明": str(source_files.voucher_file) if source_files.voucher_file else "未提供，不阻塞回填"},
        {"项目": "FSSC辅助核验", "说明": str(source_files.fssc_file) if source_files.fssc_file else "未提供，不阻塞回填"},
        {"项目": "正式回填底稿", "说明": str(source_files.template_file)},
        {"项目": "分类规则", "说明": str(source_files.rules_file) if source_files.rules_file
         else "未提供（内置一级规则 + 共享规则库，基准见 费用分类与抵消规则.md）"},
        {"项目": "回填列", "说明": actual_column_name},
        {"项目": "收入口径", "说明": INCOME_POLICY_LABELS.get(income_policy, income_policy)},
    ]
    if shared_rules_enabled:
        source_rows.append(
            {"项目": "共享规则库", "说明": "rules_shared/classification_rules.json（已接入，位于一级规则与CSV规则之间）"}
        )
    source_df = pd.DataFrame(source_rows)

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
    roll_forward_summary: dict | None = None,
    shared_rules_enabled: bool = False,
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
    if roll_forward_summary and roll_forward_summary.get("warning"):
        lines.append(f"> {roll_forward_summary['warning']}")
        lines.append("")
    lines.append("## 一、数据来源")
    lines.append("")
    lines.append(f"- 银行存款辅助明细账：`{source_files.bank_file}`")
    lines.append(f"- 现金流模板：`{source_files.template_file}`")
    if source_files.rules_file:
        lines.append(f"- 分类规则：`{source_files.rules_file}`")
    else:
        lines.append("- 分类规则：未提供 CSV，使用内置一级规则 + 共享规则库（规则基准见 `费用分类与抵消规则.md`）")
    if shared_rules_enabled:
        lines.append("- 共享规则库：`rules_shared/classification_rules.json（已接入，位于一级规则与CSV规则之间）`")
    if source_files.voucher_file:
        lines.append(f"- 凭证文件（辅助核验）：`{source_files.voucher_file}`")
    else:
        lines.append("- 凭证文件（辅助核验）：`未提供，本次仅按现金流明细账回填`")
    if source_files.fssc_file:
        lines.append(f"- FSSC 文件（辅助核验，不影响回填）：`{source_files.fssc_file}`")
    else:
        lines.append("- FSSC 文件（辅助核验，不影响回填）：`未提供`")
    if source_files.prev_template_file:
        lines.append(f"- 上月模板（滚动填充来源）：`{source_files.prev_template_file}`")
    else:
        lines.append("- 上月模板（滚动填充来源）：`未识别 ⚠ 历史计划/实际列与预测计划列未滚动填充`")
    lines.append(f"- 甲方账簿关键字：`{', '.join(owner_ledger_keywords) if owner_ledger_keywords else '未设置'}`")
    lines.append(f"- 乙方账簿关键字：`{', '.join(operator_ledger_keywords) if operator_ledger_keywords else '未设置'}`")
    lines.append(f"- 收入口径：`{INCOME_POLICY_LABELS.get(income_policy, income_policy)}`")
    if ledger_includes:
        lines.append(f"- 核算账簿过滤（仅包含）：`{', '.join(ledger_includes)}`")
    if ledger_excludes:
        lines.append(f"- 核算账簿过滤（排除）：`{', '.join(ledger_excludes)}`")
    lines.append("")
    completeness = (roll_forward_summary or {}).get("completeness") or {}
    if completeness:
        lines.append("### 数据完整性门禁")
        lines.append("")
        for key, message in completeness.items():
            mark = "✅" if ("已提供" in message or "完整（" in message) else "⚠"
            lines.append(f"- {mark} **{key}**：{message}")
        lines.append("")
    funding_info = (roll_forward_summary or {}).get("funding_plan") or {}
    funding_changes = funding_info.get("changes") or {}
    if funding_info:
        month = funding_info.get("month")
        lines.append(f"### 资金计划刷新（{month}月计划，万元）")
        lines.append("")
        if funding_info.get("file"):
            lines.append(f"- 资金计划文件：`{funding_info['file']}`")
        if funding_changes:
            lines.append("- 口径：主表计划列与副表黄色区（必须支付表）以资金计划为准；副表其余月份列回归主表同月计划镜像（消除上月底稿遗留占位数）。")
            lines.append("")
            for region, items in funding_changes.items():
                if not items:
                    continue
                lines.append(f"**{region}（{len(items)} 项变更）**")
                lines.append("")
                if region == "主表":
                    lines.append("| 账簿·项目 | 原值（万元） | 资金计划值（万元） |")
                    lines.append("|---|---:|---:|")
                    for item in items:
                        old_v = item.get("原值(万元)")
                        old_txt = f"{old_v:.2f}" if isinstance(old_v, (int, float)) else str(old_v)
                        lines.append(f"| {item['项目']} | {old_txt} | {item['新值(万元)']:.2f} |")
                else:
                    lines.append("| 项目 | 月份 | 原值（万元） | 新值（万元） |")
                    lines.append("|---|---|---:|---:|")
                    for item in items:
                        old_v = item.get("原值(万元)")
                        old_txt = f"{old_v:.2f}" if isinstance(old_v, (int, float)) else str(old_v)
                        lines.append(f"| {item['项目']} | {item['月份']} | {old_txt} | {item['新值(万元)']:.2f} |")
                lines.append("")
        else:
            lines.append("- 资金计划未找到对应月份或数值与现值一致，未做变更。")
        lines.append("")
    if roll_forward_summary is not None:
        lines.append("## 计划列滚动填充（同月映射：上月模板N月列 -> 本月模板N月列）")
        lines.append("")
        if roll_forward_summary.get("warning"):
            lines.append(f"**{roll_forward_summary['warning']}**")
        else:
            lines.append(
                f"- 主表计划/实际列：**{roll_forward_summary.get('cells_main', 0)}** 格，"
                f"月末应收列：**{roll_forward_summary.get('cells_receivable_end', 0)}** 格，"
                f"副表：**{roll_forward_summary.get('cells_subtable', 0)}** 格"
            )
            lines.append("- 上月预测区末月之后的新增月份计划列（如本次模板新出现的月份）无来源，留空待人工按资金计划填写")
        lines.append("")

    m03_reconcile = (roll_forward_summary or {}).get("m03_reconcile") or {}
    if m03_reconcile:
        lines.append("## M03 现金流量表对账")
        lines.append("")
        lines.append(f"- M03 文件：`{m03_reconcile.get('m03_file', '')}`")
        lines.append("")
        # 分项桥接（断根改造 2026-10-02）：M03 净增加额 = 经营流入 + 经营流出 + 非经营净额，
        # 工具同口径拆分（非排除收支=经营，排除净额=非经营），四行差异应全为 0
        bridge = m03_reconcile.get("bridge") or []
        if bridge:
            lines.append("**分项桥接（口径：M03 净增加额 = 经营流入 + 经营流出 + 非经营净额）**")
            lines.append("")
            lines.append("| 对账项 | 工具（元） | M03（元） | 差异（元） |")
            lines.append("|---|---:|---:|---:|")
            bridge_ok = True
            for row in bridge:
                m03_val, tool_val, diff = row.get("m03"), row.get("tool"), row.get("diff")
                if m03_val is None or tool_val is None:
                    lines.append(f"| {row['item']} | {tool_val:,.2f} | - | - |" if tool_val is not None else f"| {row['item']} | - | - | - |")
                    continue
                flag = "" if abs(diff) <= 20000 else " ⚠>2万"
                if abs(diff) > 0.01:
                    bridge_ok = False
                lines.append(f"| {row['item']} | {tool_val:,.2f} | {m03_val:,.2f} | {diff:,.2f}{flag} |")
            lines.append("")
            pos_fee_note = m03_reconcile.get("pos_fee_adjust") or 0
            if pos_fee_note:
                lines.append(
                    f"> 注：M03 经营流入/流出已按 POS 待清算转账手续费 {pos_fee_note:,.2f} 元调节"
                    "（M03 净额冲减经营流入口径 vs 模板财务费用归口计入其他业务支出），净增加额不受影响。"
                )
                lines.append("")
            if bridge_ok:
                lines.append("> ✅ 分项桥接全部对平：工具经营流入/流出/非经营净额与 M03 分项一致（剩余差异为模板行归属口径，不影响小计）。")
            else:
                lines.append("> ⚠ 分项桥接存在差异（>2万行已标红），请按差异项核对分类规则或补齐附件（其他货币资金账/全账簿凭证列表）。")
            lines.append("")
        lines.append("| 对账项 | 模板/工具 | M03 | 差异 |")
        lines.append("|---|---:|---:|---:|")
        template_rev = m03_reconcile.get("template_revenue")
        m03_op_inflow = m03_reconcile.get("m03_operating_inflow")
        pos_fee_adj = m03_reconcile.get("pos_fee_adjust") or 0
        if m03_op_inflow is not None and pos_fee_adj:
            m03_op_inflow = m03_op_inflow + pos_fee_adj
        if template_rev is not None and m03_op_inflow is not None:
            diff = template_rev - m03_op_inflow
            diff_txt = f"{diff:,.0f}"
            flag = " ⚠>2万" if abs(diff) > 20000 else ""
            lines.append(
                f"| 经营收入（元） | {template_rev:,.0f} | {m03_op_inflow:,.0f} | {diff_txt}{flag} |"
            )
        template_net = m03_reconcile.get("template_net")
        m03_net = m03_reconcile.get("m03_net_increase")
        if template_net is not None and m03_net is not None:
            diff = m03_reconcile.get("net_diff")
            diff_txt = f"{diff:,.0f}" if diff is not None else "-"
            flag = " ⚠>2万" if diff is not None and abs(diff) > 20000 else ""
            lines.append(
                f"| 净现金流（元） | {template_net:,.0f} | {m03_net:,.0f} | {diff_txt}{flag} |"
            )
        m03_op_net = m03_reconcile.get("m03_operating_net")
        if m03_op_net is not None:
            lines.append(f"| M03 经营净额（元，参考） | - | {m03_op_net:,.0f} | - |")
        if m03_reconcile.get("sales_diff") is not None and abs(m03_reconcile["sales_diff"]) > 20000:
            lines.append("")
            lines.append("> ⚠ 经营收入与 M03 差异超过 2 万，请核对分类/取数口径。")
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
    lines.append(
        "- 摘要或对方科目中包含 `内部单位`、`资金划拨` 的流水默认排除（集中支付的 `应付账款_内部单位` 费用付款、"
        "`应收账款_内部单位` 的经营性收款除外——2026-10-02/2026-10-28 两次 M03 分项对账实证："
        "科目名带'内部单位'不代表现金流是内部往来，以 M03 分项归属为准，仅摘要呈划拨/调拨特征时才按划拨排除）；"
        "此前已计收入的 `误打款/待确认款项/未知款项退回` 及 `退还/退回+预缴租金/综管费/租金` 类流水"
        "冲减本期收入（负收入），与 M03 口径一致；保证金/押金类退还保持支出（M03 计'支付其他与经营活动有关的现金'）。"
    )
    lines.append("- `定制锦旗` 默认归入 `企划费用`；`信息系统成本`、`银行/刷卡/POS 手续费`、`预收租金/综合管理费退款`、`未知款项退回` 默认归入 `其他业务支出`。")
    lines.append("- 涉及 `燃气/供用气` 的费用默认归入 `公共事业费`；`绿化养护`、`排水许可`、`物业服务费`、`城投物业` 相关费用默认归入 `物业成本`。")
    lines.append("- `茶马` 项目中的 `消防/监控/供电/强电/喷淋` 类改造支出优先归入 `工程改造支出`；`园城` 项目无工程改造基金，类似支出优先归入 `工程成本`。")
    lines.append("- 规则优先级为：**一级业务规则 > 共享规则库 > CSV 分类规则 > 进入未分类/排除**。")
    lines.append("- 规则全文（含抵消/清理规则与 M03 实证记录）见项目根目录 `费用分类与抵消规则.md`，由 `生成规则文档.py` 从当前代码自动生成；改规则后重跑该脚本同步文档。")

    report_path.write_text("\n".join(lines), encoding="utf-8")


def safe_markdown(value) -> str:
    text = "" if value is None or (isinstance(value, float) and math.isnan(value)) else str(value)
    return text.replace("\n", " ").replace("|", "\\|")


if __name__ == "__main__":
    raise SystemExit(main())
