#!/usr/bin/env python3
"""共享规则库接线 A/B 对拍脚本（R-5，2026-10-01）

用途：
1. --dump-baseline：在引擎改动前运行一次，把"现状分类结果"转储为基线
   （output/_ab_baseline_shared_rules.json，含真实摘要，output/ 已 gitignore，不入库）。
2. 默认模式（引擎改动后运行）：
   - 用开关关闭路径重跑同一批真实流水，与基线逐行比对 —— 必须零差异
     （默认行为零变化的关键回归证据）；
   - 再接入共享规则 tier（rules_shared/classification_rules.json）重跑，
     逐行 diff，输出差异报告到 output/AB对拍_共享规则接线_<时间戳>.md。

基线带输入指纹（数据文件清单+行数）：数据文件增删/换期后先 --dump-baseline 重建，
否则脚本以"输入不一致"退出而非误报引擎回归。

classify_single_row 是纯函数，对拍不跑完整填报、不写任何业务文件（只读数据源）。

用法：
    python dev_ab_shared_rules.py --dump-baseline   # 引擎改动前
    python dev_ab_shared_rules.py                   # 引擎改动后
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

from cashflow_autofill import (
    DEFAULT_INCOME_POLICY,
    DEFAULT_OPERATOR_LEDGER_KEYWORDS,
    DEFAULT_OWNER_LEDGER_KEYWORDS,
    classify_single_row,
    detect_ledger_side,
    enrich_transactions_with_voucher_context,
    load_rule_table,
    read_bank_ledger,
    read_other_funds_ledger,
    read_voucher_list,
)

BASE_DIR = Path(__file__).resolve().parent
BASELINE_PATH = BASE_DIR / "output" / "_ab_baseline_shared_rules.json"
KEY_COLUMNS = ["日期", "核算账簿", "凭证号", "摘要", "amount_yuan"]


def load_real_transactions(folders: list[Path] | None = None) -> pd.DataFrame:
    """读取指定目录下的真实流水（只读），口径对齐 run_autofill。默认 数据源/ 与 2026.05.28/。"""
    if folders is None:
        folders = [BASE_DIR / "数据源", BASE_DIR / "2026.05.28"]
    frames: list[pd.DataFrame] = []
    for folder in folders:
        for path in sorted(folder.glob("*银行存款辅助明细账*.xlsx")):
            print(f"读取银行流水: {path.parent.name}/{path.name}")
            frames.append(read_bank_ledger(path, remove_pos_transfer=False))
        for path in sorted(folder.glob("*其他货币资金辅助明细账*.xlsx")):
            print(f"读取其他货币资金账: {path.parent.name}/{path.name}")
            frames.append(read_other_funds_ledger(path))
    if not frames:
        raise FileNotFoundError("未找到真实流水文件（指定目录下无银行存款辅助明细账）")

    df = pd.concat(frames, ignore_index=True)
    df = df.drop_duplicates(subset=KEY_COLUMNS, keep="first").reset_index(drop=True)

    voucher_frames: list[pd.DataFrame] = []
    for folder in folders:
        for path in sorted(folder.glob("*凭证列表*.xlsx")):
            print(f"读取凭证列表: {path.parent.name}/{path.name}")
            voucher_frames.append(read_voucher_list(path))
    voucher_df = (
        pd.concat(voucher_frames, ignore_index=True) if voucher_frames else read_voucher_list(None)
    )
    df = enrich_transactions_with_voucher_context(df, voucher_df)
    df["ledger_side"] = df["核算账簿"].apply(
        lambda name: detect_ledger_side(
            name,
            owner_keywords=DEFAULT_OWNER_LEDGER_KEYWORDS,
            operator_keywords=DEFAULT_OPERATOR_LEDGER_KEYWORDS,
        )
    )
    return df


def input_fingerprint(df: pd.DataFrame, folders: list[Path]) -> dict:
    """输入样本指纹：基线只对同一批输入可比，数据文件增删/换期时给出明确提示而非伪回归。"""
    files: list[str] = []
    for folder in folders:
        for pattern in ("*银行存款辅助明细账*.xlsx", "*其他货币资金辅助明细账*.xlsx", "*凭证列表*.xlsx"):
            files.extend(str(p.relative_to(BASE_DIR)) for p in sorted(folder.glob(pattern)))
    return {"input_files": files, "rows": int(len(df)), "key": f"{len(files)}|{len(df)}"}


def classify_all(df: pd.DataFrame, rules: pd.DataFrame, shared_rules: list[dict] | None) -> list[dict]:
    """逐行分类，返回可 JSON 序列化的结果列表（行序与 df 一致）。"""
    records: list[dict] = []
    for _, row in df.iterrows():
        if shared_rules is None:
            row_key, category, source, excluded = classify_single_row(
                row, rules, income_policy=DEFAULT_INCOME_POLICY
            )
        else:
            row_key, category, source, excluded = classify_single_row(
                row, rules, income_policy=DEFAULT_INCOME_POLICY, shared_rules=shared_rules
            )
        records.append(
            {
                "日期": str(row["日期"])[:10],
                "核算账簿": str(row.get("核算账簿", "")),
                "凭证号": str(row.get("凭证号", "")),
                "摘要": str(row.get("摘要", "")),
                "amount_yuan": round(float(row["amount_yuan"]), 2),
                "row_key": row_key,
                "category_name": category,
                "rule_source": source,
                "excluded": bool(excluded),
            }
        )
    return records


def compare(off_records: list[dict], other: list[dict], label: str) -> list[str]:
    """逐行比对（含分类输入指纹），返回不一致行的描述列表。"""
    problems: list[str] = []
    if len(off_records) != len(other):
        return [f"行数不一致: 当前{len(off_records)} vs {label}{len(other)}"]
    for idx, (a, b) in enumerate(zip(off_records, other)):
        for field in ["日期", "核算账簿", "凭证号", "摘要", "amount_yuan", "row_key", "category_name", "excluded"]:
            if a[field] != b[field]:
                problems.append(
                    f"第{idx}行 [{a['日期']}|{a['凭证号']}|{a['摘要'][:30]}|{a['amount_yuan']}] "
                    f"字段{field}: 当前={a[field]!r} vs {label}={b[field]!r}"
                )
                break
    return problems


def write_report(
    report_path: Path,
    total: int,
    same: int,
    diffs: list[dict],
    source_changes: list[dict],
    sample_desc: str = "数据源/ 与 2026.05.28/ 真实流水（只读）",
) -> None:
    lines: list[str] = []
    lines.append("# 共享规则库接线 A/B 对拍报告（R-5）")
    lines.append("")
    lines.append(f"**生成时间:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append("")
    lines.append("- A 组（开关关，现状）：一级规则 → CSV 规则")
    lines.append("- B 组（开关开）：一级规则 → 共享规则 json → CSV 规则")
    lines.append(f"- 收入口径：`{DEFAULT_INCOME_POLICY}`；样本：{sample_desc}")
    lines.append("")
    lines.append("## 差异统计")
    lines.append("")
    lines.append(f"- 总笔数：**{total}**")
    if total:
        lines.append(f"- 分类一致（row_key+分类名相同）：**{same}**（{same / total * 100:.2f}%）")
        lines.append(f"- 分类差异：**{len(diffs)}**（{len(diffs) / total * 100:.2f}%）")
        lines.append(f"- 分类一致但命中来源变化（CSV规则 → 共享规则）：**{len(source_changes)}**")
    lines.append("")

    by_rule: dict[str, int] = {}
    for d in diffs:
        by_rule[d["shared_rule"]] = by_rule.get(d["shared_rule"], 0) + 1
    if by_rule:
        lines.append("## 命中共享规则分布")
        lines.append("")
        lines.append("| 共享规则（json 类别） | 差异笔数 |")
        lines.append("|---|---:|")
        for name, count in sorted(by_rule.items(), key=lambda kv: -kv[1]):
            lines.append(f"| {name} | {count} |")
        lines.append("")

    lines.append("## 差异明细（旧分类 → 新分类）")
    lines.append("")
    if not diffs:
        lines.append("- 无差异。")
    else:
        lines.append("| 日期 | 凭证号 | 摘要 | 金额(元) | 旧分类 | 新分类 | 命中共享规则 |")
        lines.append("|---|---|---|---:|---|---|---|")
        for d in diffs:
            old = f"{d['old_row_key'] or '未分类'}/{d['old_category'] or '-'}"
            new = f"{d['new_row_key'] or '未分类'}/{d['new_category'] or '-'}"
            summary = d["摘要"].replace("|", "\\|").replace("\n", " ")[:60]
            lines.append(
                f"| {d['日期']} | {d['凭证号']} | {summary} | {d['amount_yuan']:,.2f} | {old} | {new} | {d['shared_rule']} |"
            )
    lines.append("")

    lines.append("## 分类一致但命中来源变化（共享规则先于CSV拦截，结果不变）")
    lines.append("")
    if not source_changes:
        lines.append("- 无。")
    else:
        lines.append("| 日期 | 凭证号 | 摘要 | 金额(元) | 分类 | 旧来源 | 新来源 |")
        lines.append("|---|---|---|---:|---|---|---|")
        for d in source_changes:
            summary = d["摘要"].replace("|", "\\|").replace("\n", " ")[:60]
            lines.append(
                f"| {d['日期']} | {d['凭证号']} | {summary} | {d['amount_yuan']:,.2f} "
                f"| {d['row_key']}/{d['category_name']} | {d['old_source']} | {d['new_source']} |"
            )
    lines.append("")
    lines.append("> 本报告含真实流水摘要，位于 output/（已 gitignore），不入库。")
    report_path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="共享规则库接线 A/B 对拍（R-5）")
    parser.add_argument("--dump-baseline", action="store_true", help="仅转储现状分类基线（引擎改动前运行）")
    parser.add_argument(
        "--include-dir",
        action="append",
        default=[],
        help="额外纳入的新月份数据目录（可重复，如 数据源/26.09）；基线回归仍只在默认样本集上做",
    )
    args = parser.parse_args()

    BASELINE_PATH.parent.mkdir(parents=True, exist_ok=True)
    base_folders = [BASE_DIR / "数据源", BASE_DIR / "2026.05.28"]
    extra_folders = [BASE_DIR / d for d in args.include_dir]
    for folder in extra_folders:
        if not folder.is_dir():
            print(f"额外数据目录不存在: {folder}", file=sys.stderr)
            return 2

    transactions = load_real_transactions()
    print(f"样本流水: {len(transactions)} 笔")
    rules = load_rule_table(BASE_DIR / "分类规则列表.csv")

    off_records = classify_all(transactions, rules, shared_rules=None)

    if args.dump_baseline:
        payload = {
            "_meta": input_fingerprint(transactions, base_folders),
            "records": off_records,
        }
        BASELINE_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
        print(f"基线已转储: {BASELINE_PATH}（{len(off_records)} 行）")
        return 0

    # 1) 回归：开关关闭路径必须与引擎改动前基线逐行一致
    if not BASELINE_PATH.exists():
        print(f"缺少基线文件 {BASELINE_PATH}，请先（在引擎改动前）运行 --dump-baseline", file=sys.stderr)
        return 2
    raw_baseline = json.loads(BASELINE_PATH.read_text(encoding="utf-8"))
    if isinstance(raw_baseline, dict) and "records" in raw_baseline:
        baseline_meta = raw_baseline.get("_meta") or {}
        baseline = raw_baseline["records"]
    else:  # 旧版扁平列表基线：无指纹，直接比对
        baseline_meta = {}
        baseline = raw_baseline
    fingerprint = input_fingerprint(transactions, base_folders)
    if baseline_meta and baseline_meta.get("key") != fingerprint["key"]:
        print("输入样本与基线不一致（数据文件或行数变化），先运行 --dump-baseline 重建基线：", file=sys.stderr)
        print(f"  基线: 文件{len(baseline_meta.get('input_files', []))}个, {baseline_meta.get('rows')}行", file=sys.stderr)
        print(f"  当前: 文件{len(fingerprint['input_files'])}个, {fingerprint['rows']}行", file=sys.stderr)
        return 2
    problems = compare(off_records, baseline, "基线")
    if problems:
        print(f"回归失败：开关关闭路径与基线存在 {len(problems)} 处不一致！", file=sys.stderr)
        for line in problems[:20]:
            print(f"  {line}", file=sys.stderr)
        return 1
    print(f"回归通过：开关关闭路径与基线逐行一致（{len(off_records)} 行零差异）")

    # 2) A/B：开关开（接入共享规则 tier）vs 关；有新月份目录时在合并样本上重算 off
    if extra_folders:
        transactions = load_real_transactions(base_folders + extra_folders)
        print(f"合并样本流水（含新月份 {[str(f.relative_to(BASE_DIR)) for f in extra_folders]}）: {len(transactions)} 笔")
        off_records = classify_all(transactions, rules, shared_rules=None)

    from cashflow_autofill import load_shared_rules

    shared_rules = load_shared_rules(BASE_DIR / "rules_shared" / "classification_rules.json")
    print(f"共享规则: {len(shared_rules)} 条（接线类别）")
    on_records = classify_all(transactions, rules, shared_rules=shared_rules)

    diffs: list[dict] = []
    source_changes: list[dict] = []
    same = 0
    for a, b in zip(off_records, on_records):
        if (a["row_key"], a["category_name"]) == (b["row_key"], b["category_name"]):
            same += 1
            if a["rule_source"] != b["rule_source"]:
                source_changes.append(
                    {
                        "日期": a["日期"],
                        "凭证号": a["凭证号"],
                        "摘要": a["摘要"],
                        "amount_yuan": a["amount_yuan"],
                        "row_key": a["row_key"],
                        "category_name": a["category_name"],
                        "old_source": a["rule_source"],
                        "new_source": b["rule_source"],
                    }
                )
            continue
        diffs.append(
            {
                "日期": a["日期"],
                "凭证号": a["凭证号"],
                "摘要": a["摘要"],
                "amount_yuan": a["amount_yuan"],
                "old_row_key": a["row_key"],
                "old_category": a["category_name"],
                "new_row_key": b["row_key"],
                "new_category": b["category_name"],
                "shared_rule": (b["rule_source"] or "").replace("共享规则: ", ""),
            }
        )

    report_path = (
        BASE_DIR / "output" / f"AB对拍_共享规则接线_{datetime.now().strftime('%Y%m%d_%H%M%S')}.md"
    )
    sample_desc = "数据源/ 与 2026.05.28/ 真实流水（只读）"
    if extra_folders:
        sample_desc += " + 新月份 " + "、".join(str(f.relative_to(BASE_DIR)) for f in extra_folders)
    write_report(report_path, len(off_records), same, diffs, source_changes, sample_desc)
    print(f"A/B 对拍: 总{len(off_records)} 笔, 一致{same}, 差异{len(diffs)}, 来源变化{len(source_changes)}")
    print(f"差异报告: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
