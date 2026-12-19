# -*- coding: utf-8 -*-
"""生成《费用分类与抵消规则.md》——从程序当前代码与规则文件自动提取，保证文档与实现不漂移。

用法: python 生成规则文档.py [输出路径]
输出: 默认 V1 根目录 费用分类与抵消规则.md

原则：正文中所有"规则表/映射表/关键词表"均由本脚本从 cashflow_rules.py（经 cashflow_autofill 回挂）、
分类规则列表.csv、rules_shared/classification_rules.json 实时提取；
叙述性文字（原则、实证记录、操作流程）维护在本脚本的 PROSE 区，改叙述改这里，
改规则改代码/CSV/JSON 后重跑本脚本即可。
"""
from __future__ import annotations

import csv
import json
import subprocess
import sys
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import cashflow_autofill as ca  # noqa: E402

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "费用分类与抵消规则.md"
CSV_PATH = BASE / "分类规则列表.csv"
SHARED_PATH = BASE / "rules_shared" / "classification_rules.json"


def git_head() -> str:
    try:
        head = subprocess.run(
            ["git", "rev-parse", "--short", "HEAD"],
            cwd=BASE, capture_output=True, text=True, timeout=10,
        ).stdout.strip()
        dirty = subprocess.run(
            ["git", "status", "--porcelain"],
            cwd=BASE, capture_output=True, text=True, timeout=10,
        ).stdout.strip()
        return f"{head}" + ("（工作区有未提交改动）" if dirty else "")
    except Exception:
        return "（非 git 环境或读取失败）"


def fmt_list(items: list[str], empty: str = "—") -> str:
    items = [str(i) for i in items if str(i).strip()]
    return "、".join(f"`{i}`" for i in items) if items else empty


def resolve_income_row(rule: dict) -> str:
    if rule.get("row_key"):
        return rule["row_key"]
    return ca.WHOLE_LEASE_INCOME_ROW_MAP.get(rule["category_name"], "（未映射）")


def resolve_expense_row(rule: dict) -> str:
    if rule.get("row_key"):
        return rule["row_key"]
    return ca.EXPENSE_CSV_ROW_MAP.get(rule["category_name"], "（未映射）")


def section_primary_rules() -> str:
    lines = [
        "## 3. 一级业务规则（PRIMARY_RULES，代码内置，最高优先级）",
        "",
        f"共 **{len(ca.PRIMARY_RULES)}** 条。命中规则 = 匹配文本含任一「命中关键词」且不含任何「排除关键词」；"
        "同一方向内按表中顺序**首中优先**。收入行按默认整租口径（whole_lease_operator）解析。",
        "",
        "| # | 方向 | 分类类别 | 命中关键词（任一） | 排除关键词 | 落到模板行 |",
        "|---:|---|---|---|---|---|",
    ]
    for idx, rule in enumerate(ca.PRIMARY_RULES, 1):
        kind = "收入" if rule["kind"] == "income" else "支出"
        row = resolve_income_row(rule) if rule["kind"] == "income" else resolve_expense_row(rule)
        lines.append(
            f"| {idx} | {kind} | {rule['category_name']} | {fmt_list(rule.get('include_any', []))} "
            f"| {fmt_list(rule.get('exclude_any', []))} | {row} |"
        )
    return "\n".join(lines)


def section_row_maps() -> str:
    lines = [
        "## 2. 模板行映射（分类结果的落点）",
        "",
        "### 2.1 收入类（默认整租口径 whole_lease_operator）",
        "",
        "| 分类类别 | 模板行 |",
        "|---|---|",
    ]
    for cat, row in ca.WHOLE_LEASE_INCOME_ROW_MAP.items():
        lines.append(f"| {cat} | {row} |")
    lines += [
        "",
        "> 按账簿拆分口径（split_by_ledger）下，甲方收入落「甲方（业主方）|租金及物业」"
        f"（租金类：{'、'.join(sorted(ca.OWNER_RENT_LIKE_CATEGORIES))}）或「甲方（业主方）|其他业务收入」，"
        "映射表见 OPERATOR_INCOME_ROW_MAP。",
        "",
        "### 2.2 支出类",
        "",
        "| 分类类别 | 模板行 |",
        "|---|---|",
    ]
    for cat, row in ca.EXPENSE_CSV_ROW_MAP.items():
        lines.append(f"| {cat} | {row} |")
    return "\n".join(lines)


def section_shared_map() -> str:
    lines = [
        "### 2.3 共享规则库类别 → V1 类别映射（SHARED_TO_V1_CATEGORY_MAP）",
        "",
        "| 共享库类别 | 方向 | V1 类别 | 备注 |",
        "|---|---|---|---|",
    ]
    for shared_name, mapping in ca.SHARED_TO_V1_CATEGORY_MAP.items():
        note = mapping.get("row_key", "")
        lines.append(
            f"| {shared_name} | {'收入' if mapping['kind'] == 'income' else '支出'} "
            f"| {mapping['category_name']} | {note or '—'} |"
        )
    return "\n".join(lines)


def section_shared_json() -> str:
    if not SHARED_PATH.exists():
        return "## 4. 共享规则库\n\n（文件不存在）"
    data = json.loads(SHARED_PATH.read_text(encoding="utf-8"))
    cats = data.get("categories", {})
    wired = sum(1 for name in cats if name in ca.SHARED_TO_V1_CATEGORY_MAP)
    lines = [
        "## 4. 共享规则库（rules_shared/classification_rules.json，第二优先级）",
        "",
        f"- 版本：`{data.get('version', '?')}`；描述：{data.get('description', '—')}",
        f"- 共 **{len(cats)}** 类，其中 **{wired}** 类接线到 V1，{len(cats) - wired} 类经裁决不接线"
        "（经营收入泛 catch-all、资金划拨关键词过宽等，理由见代码 518 行起注释）。",
        "- 匹配方式：**大小写不敏感**（库内含 pos/IT/ipv6 等小写关键词）；一级与 CSV 规则为大小写敏感。",
        "",
        "| 共享库类别 | 类型 | 关键词数 | 是否接线 | 接线到 V1 类别 |",
        "|---|---|---:|:---:|---|",
    ]
    for name, spec in cats.items():
        kws = [str(k) for k in spec.get("keywords", []) if str(k).strip()]
        mapping = ca.SHARED_TO_V1_CATEGORY_MAP.get(name)
        lines.append(
            f"| {name} | {spec.get('type', '—')} | {len(kws)} "
            f"| {'✅' if mapping else '—'} | {mapping['category_name'] if mapping else '不接线'} |"
        )
    return "\n".join(lines)


def section_csv_rules() -> str:
    if not CSV_PATH.exists():
        return "## 5. CSV 规则\n\n（文件不存在）"
    with open(CSV_PATH, encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.DictReader(f) if r.get("rule_value")]
    active = [r for r in rows if str(r.get("is_active", "1")).strip() == "1"]
    inactive = [r for r in rows if str(r.get("is_active", "1")).strip() != "1"]

    by_cat: dict[str, list[dict]] = {}
    for r in active:
        key = f"{r['category_name']}（{r['category_type']}）"
        by_cat.setdefault(key, []).append(r)

    lines = [
        "## 5. CSV 规则（分类规则列表.csv，可选层）",
        "",
        f"根目录 `分类规则列表.csv` 为**唯一权威版**：启用 **{len(active)}** 条 / 停用 {len(inactive)} 条"
        "（2026-10-28 已合并各月散落版本的独有规则，历史备份 `分类规则列表_合并前备份_20260428.csv`）。",
        "**本层可选**：CSV 缺失时程序自动回退内置一级规则 + 共享规则库（默认项），不再报错；"
        "内容与本文件 §5 一致，以本文件为基准。",
        "按类别分组如下（rule_type：keyword=摘要等文本包含；account_code=对方科目名称/编码包含）：",
        "",
    ]
    for cat in sorted(by_cat):
        rules = sorted(by_cat[cat], key=lambda r: (int(r.get("priority") or 1), r.get("id", "")))
        lines.append(f"### {cat}（{len(rules)} 条）")
        lines.append("")
        lines.append("| 优先级 | 类型 | 规则值 |")
        "|---:|---|---|"
        lines.append("|---:|---|---|")
        for r in rules:
            lines.append(f"| {r.get('priority', '1')} | {r['rule_type']} | `{r['rule_value']}` |")
        lines.append("")
    if inactive:
        lines.append("### 已停用（不参与匹配，保留备查）")
        lines.append("")
        lines.append("| 类别 | 规则值 |")
        "|---|---|"
        lines.append("|---|---|")
        for r in inactive:
            lines.append(f"| {r['category_name']} | `{r['rule_value']}` |")
        lines.append("")
    return "\n".join(lines)


def section_elimination() -> str:
    return f"""## 6. 抵消与清理规则（内部往来 / 冲回 / 镜像去重）

> 本章规则全部实现在 `cashflow_rules.py` 的 `should_exclude_transaction` /
> `is_income_refund_row` / `classify_transactions` 与 `cashflow_autofill.py` 的
> `read_bank_ledger` / `apply_funding_plan` 中，变更时必须同步本章与 `注意事项.md` §9。

### 6.0 总原则

**对方科目名带"内部单位"不代表现金流是内部往来，以 M03 现金流量表的分项归属为准**；
仅当摘要呈划拨/调拨特征（资金划拨/划拨/调拨）时才按内部划拨排除。
三条 carve-out 全部由 M03 分项实证驱动（见 §8 变更记录）。

### 6.1 内部往来排除

- 排除关键字（匹配文本含任一即排除）：{fmt_list(ca.EXCLUSION_KEYWORDS)}。
- 匹配文本 = 摘要 | 对方科目名称 | 对方科目编码 | 凭证分录摘要 | 凭证辅助摘要 | 来源应用 | 核算账簿。
- carve-out（**不排除**，按真实经营收支分类）：

| 对方科目特征 | 处置 | M03 实证 |
|---|---|---|
| `应付账款_内部单位` | 不排除（集中支付，款付给合并范围外供应商） | 2026-10-02 园城三季度物业费 131,471.33 |
| `租赁负债_内部单位` + 租赁付款额 | 不排除（真实租赁付款，M03 计筹资流出） | 2026-10-02 业主租金预付 150 万 |
| `应收账款_内部单位` | 不排除（经营性收款，M03 计经营流入） | 2026-10-28 曲靖项目委托管理收入 72 万 |

- 上表三类的例外：摘要含「资金划拨/划拨/调拨」时仍按划拨排除。

### 6.2 收入冲回翻转（银行流出 → 负收入）

M03 口径：此前已计收入的款项退回，以负数冲减本期经营流入，而非计入支出。

| 模式 | 判据 | 实例 |
|---|---|---|
| 精确关键字 | 摘要含 {fmt_list(ca.INCOME_REFUND_KEYWORDS)} | 2026-09-10 扩尚文化误打款 13,800 |
| 复合模式（2026-10-28 新增） | 摘要含（{fmt_list(ca.INCOME_REFUND_REFUND_WORDS)}）**且**含（{fmt_list(ca.INCOME_REFUND_TARGET_WORDS)}） | 2026-10-22 退还预缴租金及综管费 20,950.73 |
| **不翻**：往来类退还 | 保证金/押金/诚意金/意向金退还不翻转，保持支出（M03 计"支付其他与经营活动有关的现金"） | 2026-10-15 保证金退还 47,000 + 2,466.80 |

即：**只翻收入类退还，不翻往来类退还**。

### 6.3 双账合并与 POS 镜像去重

- 口径：银行存款（1002）+ 其他货币资金（1012）双账合并。
- 当两账齐备时 `remove_pos_transfer=True`：剔除银行账上的 POS 归集转账
  （"待清算商户款项转账"），避免与其他货币资金账的商户收款镜像重复计。
- 双账合并后按「日期+核算账簿+凭证号+摘要+金额」去重（keep first）。
- 单账模式（缺其他货币资金账）时 POS 归集转账保留为收入，报告门禁会提示在途/手续费差异风险。

### 6.4 副表"主表同月计划镜像"回归

- 资金计划刷新时：副表（必须支付表）**仅当期月列**以资金计划为准；
- 其余月份列回归"主表同月计划镜像"，消除上月底稿遗留的占位数
  （2026-10-02 实证：上月底稿副表工程改造支出行硬编码 10~15 万）。

### 6.5 验收标准：M03 分项桥接（四项必须归零）

| 对账项 | 口径 |
|---|---|
| 经营活动现金流入小计 | 工具非排除收入 ↔ M03 经营流入 |
| 流出合计（经营+投资+筹资） | 工具非排除支出 ↔ M03 经营+投资+筹资流出 |
| 非经营净额 | 工具排除净额 − 投资/筹资性质支出行 ↔ M03 投资净额+筹资净额+汇率 |
| 现金及现金等价物净增加额 | 工具全账净额 ↔ M03 净增加额 |

四项差异应全为 0（模板行归属口径造成的个位差额除外）。任何一项 >2 万即报告标红，
按 §6.1/6.2 排查是新变体还是取数缺失。"""


def section_changelog() -> str:
    return """## 8. 变更记录（按 M03 实证日期）

| 日期 | 规则 | 实证 |
|---|---|---|
| 2026-10-02 | `应付账款_内部单位` 不排除（集中支付 carve-out） | 园城三季度物业费 131,471.33 计入 M03 购买商品接受劳务 |
| 2026-10-02 | `租赁负债_内部单位`+租赁付款额 不排除 | 业主租金预付 150 万，M03 计筹资流出 |
| 2026-10-02 | 收入冲回精确关键字翻转（误打款/待确认/未知款项退回） | 扩尚文化误打款 13,800 与 8 月原收入对称 |
| 2026-10-02 | 副表非当期月回归主表同月计划镜像 | 上月底稿副表工程改造支出硬编码 10~15 万 |
| 2026-10-08 | 共享规则库接线（21 条，默认开；R-5 裁决） | A/B 对拍 311/311 一致 |
| 2026-10-28 | `应收账款_内部单位` 不排除 | 曲靖项目第二季度委托管理收入 72 万，M03 计经营流入 |
| 2026-10-28 | 一级规则补「委托管理收入」关键词 | 同上，避免取消排除后漏分类 |
| 2026-10-28 | 收入类退还复合翻转模式；保证金/押金退还不翻 | 预缴租金退还 20,950.73 冲减流入；保证金退还 47,000+2,466.80 保持流出 |
| 2026-10-28 | CSV 规则两版合并为根目录唯一权威版 | 9/10/11 三个月数据双版分类逐笔一致 |"""


def section_workflow() -> str:
    return """## 7. 规则变更流程（改完必须走一遍）

1. **改规则**：一级规则改 `cashflow_rules.py` 的 `PRIMARY_RULES`（`cashflow_autofill.py` 导入回挂，接口不变）；共享类改
   `rules_shared/classification_rules.json`（改完在 `SHARED_TO_V1_CATEGORY_MAP` 裁决是否接线）；
   商户/供应商关键词改根目录 `分类规则列表.csv`（不要在月份目录放副本）。
2. **重新生成本文档**：`python 生成规则文档.py`（表格自动同步，叙述改脚本 PROSE 区）。
3. **端到端验证**：对当月数据源跑一次，确认「自动填报完成」、未分类为 0。
4. **看 M03 桥接**：报告「M03 现金流量表对账」小节四项差异应为 0；>2 万按 §6 排查。
5. **回归**：对上任月数据源重跑，分类汇总/写入明细/对账应与上次一致（除非本意就是要改）。
6. **落账**：`注意事项.md` §9 与本文件 §8 各加一行；改了源码必须重打 EXE（`打包生成EXE.bat`）。"""


def build() -> str:
    rules_count = len(ca.PRIMARY_RULES)
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    head = git_head()
    header = f"""# 费用分类与抵消规则（现金流滚动预测表自动填报 V1）

> **本文档由 `生成规则文档.py` 从程序当前代码与规则文件自动提取生成，请勿手改表格。**
> 规则变更后重跑 `python 生成规则文档.py` 即可同步；叙述性内容维护在该脚本内。
>
> - 生成时间：{now}
> - 源码版本：{head}
> - 一级规则 {rules_count} 条 / CSV 规则见 §5 / 共享规则库见 §4

## 1. 规则栈与优先级

```
一级业务规则 PRIMARY_RULES（代码内置，大小写敏感，默认项）
  ↓ 未命中
共享规则库 rules_shared/classification_rules.json（大小写不敏感）
  ↓ 未命中
CSV 规则 分类规则列表.csv（可选层：根目录唯一权威版；未提供 CSV 时直接用内置规则）
  ↓ 未命中
未分类（进人工复核清单）；命中排除关键字则进"已排除"
```

- **匹配文本**（所有规则统一在此文本上匹配）：摘要 | 对方科目名称 | 对方科目编码 | 凭证分录摘要 | 凭证辅助摘要 | 来源应用 | 核算账簿。
- **收入口径**默认 `whole_lease_operator`（整租项目，经营收入归乙方）；可用 `--income-policy split_by_ledger` 按账簿拆分。
- **方向翻转**优先于分类：命中 §6.2 的银行流出先翻为负收入，再走上述规则栈。
- **排除优先于一切**：命中 §6.1 的流水直接排除，不进入规则栈。
- **CSV 层可选**（2026-10-29 起）：`分类规则列表.csv` 缺失时程序不再报错，自动以一级规则+共享规则库为默认项；本文件即分类规则的基准文档，CSV 内容与本文件 §5 保持一致。
"""
    parts = [
        header,
        section_row_maps(),
        section_primary_rules(),
        section_shared_json(),
        section_csv_rules(),
        section_elimination(),
        section_shared_map() if False else "",  # 占位避免误用
        section_workflow(),
        section_changelog(),
    ]
    # 2.3 映射表插入到 §2 末尾：重新拼接
    body = "\n\n".join(p for p in parts if p)
    body = body.replace(
        "## 3. 一级业务规则",
        section_shared_map() + "\n\n## 3. 一级业务规则",
        1,
    )
    OUT.write_text(body + "\n", encoding="utf-8")
    print(f"已生成: {OUT}（{len(body.splitlines())} 行）")


if __name__ == "__main__":
    build()
