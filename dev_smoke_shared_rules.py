#!/usr/bin/env python3
"""共享规则库接线冒烟脚本（R-5，2026-10-01）

构造 ~22 条样本覆盖：排除规则、PRIMARY 各分支（收入/费用/茶马/园城/显式行键/
甲方 split 口径）、JSON tier 命中与排除词、大小写不敏感、CSV 兜底、未分类，
断言预期 row_key / 命中来源。另含 match_rule 大小写选项与 load_shared_rules
结构断言。纯函数对拍，不读写任何业务文件。

用法：python dev_smoke_shared_rules.py  （全部通过退出码 0）
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

from cashflow_autofill import (
    SHARED_TO_V1_CATEGORY_MAP,
    RunConfig,
    classify_single_row,
    load_rule_table,
    load_shared_rules,
    match_rule,
)

BASE_DIR = Path(__file__).resolve().parent
OPERATOR_LEDGER = "云南云泰商业管理有限公司"
OWNER_LEDGER = "某项目公司"

FAILURES: list[str] = []
PASSES = 0


def check(name: str, actual, expected) -> None:
    global PASSES
    if actual == expected:
        PASSES += 1
        print(f"  PASS {name}")
    else:
        FAILURES.append(f"{name}: 期望 {expected!r}，实际 {actual!r}")
        print(f"  FAIL {name}: 期望 {expected!r}，实际 {actual!r}")


def make_row(kind: str, summary: str, counterpart: str = "", ledger: str = OPERATOR_LEDGER) -> pd.Series:
    return pd.Series(
        {
            "kind": kind,
            "摘要": summary,
            "对方科目名称": counterpart,
            "对方科目编码": "",
            "凭证分录摘要": "",
            "凭证辅助摘要": "",
            "来源应用": "",
            "核算账簿": ledger,
            "ledger_side": "owner" if ledger == OWNER_LEDGER else "operator",
        }
    )


# (名称, kind, 摘要, 对方科目, 账簿, 收入口径, 期望(ON): (row_key, 来源前缀), 期望(OFF): (row_key, 来源前缀) 或 "same")
CASES = [
    # ---- 排除规则（最高优先，开关无关）----
    ("EXCLUDE-内部单位", "expense", "内部单位往来结算款", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("EXCLUDE", "排除规则"), "same"),
    ("EXCLUDE-资金划拨", "income", "收到集团资金划拨款", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("EXCLUDE", "排除规则"), "same"),
    # ---- PRIMARY 收入分支 ----
    ("PRIMARY-委托管理费收入", "income", "收到委托管理费", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|管理费收入", "一级规则"), "same"),
    ("PRIMARY-联营收入", "income", "联营商户分成入账", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|联营收入", "一级规则"), "same"),
    ("PRIMARY-租金收入整租口径", "income", "收到（商户A）5月租金", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|租金/物业", "一级规则"), "same"),
    ("PRIMARY-待确认款项显式行键", "income", "收到往来款", "其他应付款_待确认款项", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|其他业务收入", "一级规则"), "same"),
    ("PRIMARY-甲方split口径", "income", "收到（商户A）租金", "", OWNER_LEDGER, "split_by_ledger",
     ("甲方（业主方）|租金及物业", "一级规则"), "same"),
    # 2026-10-02 口径变更：误打款/待确认款项退还(退回)已并入 PRIMARY 收入规则首组，
    # 共享层"未知款项退回"在其余场景仍生效；本用例改为验证 PRIMARY 先行接管（开关无关）
    ("PRIMARY-误打款退还(收入冲回)", "income", "收到误打款退还款", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|其他业务收入", "一级规则"), "same"),
    # ---- PRIMARY 费用分支 ----
    ("PRIMARY-工资", "expense", "发放2026年5月工资", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("人工成本", "一级规则"), "same"),
    ("PRIMARY-茶马消防改造", "expense", "茶马项目消防管道维修", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("工程改造支出", "一级规则"), "same"),
    ("PRIMARY-园城消防", "expense", "园城消防设备维修", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("工程成本", "一级规则"), "same"),
    ("PRIMARY-银行手续费", "expense", "支付银行账户手续费", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("其他业务支出", "一级规则"), "same"),
    ("PRIMARY-工会经费优先于共享", "expense", "缴纳工会经费", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("人工成本", "一级规则"), "same"),
    # ---- JSON tier 命中（OFF 时为未分类或落入其他口径）----
    ("JSON-信息系统成本-宽带", "expense", "支付电信宽带费", "应付账款-电信公司", OPERATOR_LEDGER, "whole_lease_operator",
     ("其他业务支出", "共享规则: 信息系统成本"), (None, None)),
    ("JSON-POS大小写不敏感", "expense", "POS机流量卡费", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("其他业务支出", "共享规则: POS刷卡手续费"), (None, None)),
    ("JSON-工程成本排除词转资本性支出", "expense", "支付设备维修改造款", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("工程改造支出", "共享规则: 资本性支出"), ("工程成本", "CSV规则")),
    ("JSON-租金支出", "expense", "支付10月租金", "其他应付款-业主", OPERATOR_LEDGER, "whole_lease_operator",
     ("租金支出", "共享规则: 租金支出"), (None, None)),
    ("JSON-保证金退回", "expense", "退还商户多收管理款项", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("保证金支出", "共享规则: 保证金退回"), (None, None)),
    ("JSON-不接线类别(资金划拨)跳过", "expense", "转账垫付货款", "", OPERATOR_LEDGER, "whole_lease_operator",
     (None, None), "same"),
    # ---- CSV 兜底（JSON tier 不拦截）----
    ("CSV-会议费", "expense", "支付行业峰会会议费", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("行政费用", "CSV规则"), "same"),
    ("CSV-确认收入", "income", "确认收入-商户补款", "", OPERATOR_LEDGER, "whole_lease_operator",
     ("乙方（云泰方）|租金/物业", "CSV规则"), "same"),
    # ---- 未分类 ----
    ("未分类", "expense", "其他杂项支出XYZ123", "", OPERATOR_LEDGER, "whole_lease_operator",
     (None, None), "same"),
]


def main() -> int:
    rules_table = load_rule_table(BASE_DIR / "分类规则列表.csv")
    shared_rules = load_shared_rules(BASE_DIR / "rules_shared" / "classification_rules.json")

    print("== load_shared_rules 结构断言 ==")
    check("接线规则条数", len(shared_rules), 21)
    check("首条规则（json 文档顺序）", shared_rules[0]["shared_category"], "人工成本")
    check("末条规则", shared_rules[-1]["shared_category"], "未知款项退回")
    check(
        "全部规则形状合法",
        all(
            r["kind"] in ("income", "expense") and r["category_name"] and r["include_any"] and r["shared_category"]
            for r in shared_rules
        ),
        True,
    )
    check("收入侧接线仅未知款项退回", [r["shared_category"] for r in shared_rules if r["kind"] == "income"], ["未知款项退回"])
    check("不接线类别数", 28 - len(shared_rules), 7)
    check("映射表条目数", len(SHARED_TO_V1_CATEGORY_MAP), 21)
    check(
        "RunConfig.use_shared_rules 默认开（2026-10-01 裁决确认转正）",
        RunConfig(base_dir=BASE_DIR, source_dir=BASE_DIR, output_dir=BASE_DIR).use_shared_rules,
        True,
    )

    print("== match_rule 大小写选项 ==")
    check("默认敏感（现状）", match_rule("POS机费", {"include_any": ["pos"]}), False)
    check("不敏感命中", match_rule("POS机费", {"include_any": ["pos"]}, case_sensitive=False), True)
    check(
        "不敏感排除词",
        match_rule("IT外包费", {"include_any": ["it"], "exclude_any": ["外包"]}, case_sensitive=False),
        False,
    )

    print("== 分类样本（22 条） ==")
    for name, kind, summary, counterpart, ledger, policy, expect_on, expect_off in CASES:
        row = make_row(kind, summary, counterpart, ledger)
        on_result = classify_single_row(row, rules_table, income_policy=policy, shared_rules=shared_rules)
        off_result = classify_single_row(row, rules_table, income_policy=policy)
        exp_on_key, exp_on_src = expect_on
        check(f"[ON] {name} row_key", on_result[0], exp_on_key)
        if exp_on_src is not None:
            check(f"[ON] {name} 来源", (on_result[2] or "").startswith(exp_on_src), True)
        off_key, off_src = expect_on if expect_off == "same" else expect_off
        check(f"[OFF] {name} row_key", off_result[0], off_key)
        if expect_off == "same":
            check(f"[OFF=ON] {name} 来源一致", off_result[2], on_result[2])
        elif off_src is not None:
            check(f"[OFF] {name} 来源", (off_result[2] or "").startswith(off_src), True)

    print(f"\n通过 {PASSES} 项，失败 {len(FAILURES)} 项")
    if FAILURES:
        for line in FAILURES:
            print(f"  失败: {line}")
        return 1
    print("冒烟全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
