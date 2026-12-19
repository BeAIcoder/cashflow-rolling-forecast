"""现金流自动填报·分类规则引擎（自 cashflow_autofill.py 拆分，2026-12-19）。

职责单一：规则常量与行映射（PRIMARY_RULES / 行键映射 / 共享规则映射）、
规则加载（load_rule_table / load_shared_rules）与逐笔分类判定
（should_exclude_transaction / classify_single_row / classify_transactions 等）。
被 cashflow_autofill 导入回挂，对外接口与 CLI 行为不变；本模块不反向依赖
cashflow_autofill，避免循环 import。
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Protocol

import pandas as pd


class ClassifyConfig(Protocol):
    """classify_transactions 读取的配置字段（RunConfig 结构化满足）。"""

    base_dir: Path
    income_policy: str
    owner_ledger_keywords: list[str]
    operator_ledger_keywords: list[str]
    use_shared_rules: bool


EXCLUSION_KEYWORDS = [
    "内部单位",
    "资金划拨",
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


def classify_transactions(df: pd.DataFrame, rules: pd.DataFrame, config: ClassifyConfig) -> pd.DataFrame:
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
