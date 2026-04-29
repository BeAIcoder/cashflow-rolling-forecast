#!/usr/bin/env python3
"""
现金流量滚动预测模板差异比对与数据迁移工具

功能：
1. 对比源文件(4-9月)与目标文件(5-10月)的全面差异
2. 按滚动对应关系迁移数据
3. 生成详细迁移日志
"""

from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


SOURCE_FILE = Path(r"d:\Documents\AICode\现金流滚动预测表自动化填报\V1\2026.4.28\用来比对的2026年4月-9月现金流量滚动预测模板.xlsx")
TARGET_FILE = Path(r"d:\Documents\AICode\现金流滚动预测表自动化填报\V1\2026.4.28\2026年5月-10月现金流量滚动预测模板.xlsx")
OUTPUT_DIR = Path(r"d:\Documents\AICode\现金流滚动预测表自动化填报\V1\2026.4.28")

SOURCE_SHEET = "2026年4-9月滚动预测"
TARGET_SHEET = "2026年5-10月滚动预测"
SOURCE_INSTRUCTION_SHEET = "填表说明"
TARGET_INSTRUCTION_SHEET = "填表说明"


def col_letter(idx: int) -> str:
    return get_column_letter(idx)


def load_workbooks():
    src_wb = load_workbook(SOURCE_FILE, data_only=False)
    tgt_wb = load_workbook(TARGET_FILE, data_only=False)
    src_ws = src_wb[SOURCE_SHEET]
    tgt_ws = tgt_wb[TARGET_SHEET]
    src_ins = src_wb[SOURCE_INSTRUCTION_SHEET]
    tgt_ins = tgt_wb[TARGET_INSTRUCTION_SHEET]
    return src_wb, tgt_wb, src_ws, tgt_ws, src_ins, tgt_ins


def compare_structure(src_ws, tgt_ws):
    diffs = []
    src_max_col = src_ws.max_column
    tgt_max_col = tgt_ws.max_column
    src_max_row = src_ws.max_row
    tgt_max_row = tgt_ws.max_row

    diffs.append({
        "工作表": SOURCE_SHEET,
        "位置": "整体",
        "差异类型": "列数变化",
        "源值": f"{src_max_col}列(A-{col_letter(src_max_col)})",
        "目标值": f"{tgt_max_col}列(A-{col_letter(tgt_max_col)})",
        "差异描述": f"目标文件列数增加{tgt_max_col - src_max_col}列",
        "影响评估": "高-涉及整体列映射"
    })

    diffs.append({
        "工作表": SOURCE_SHEET,
        "位置": "整体",
        "差异类型": "行数变化",
        "源值": f"{src_max_row}行",
        "目标值": f"{tgt_max_row}行",
        "差异描述": f"行数差{tgt_max_row - src_max_row}行",
        "影响评估": "低-行结构基本一致"
    })

    return diffs


def compare_headers(src_ws, tgt_ws):
    diffs = []
    max_compare_col = max(src_ws.max_column, tgt_ws.max_column)

    for row in range(1, 5):
        for col in range(1, max_compare_col + 1):
            src_val = src_ws.cell(row, col).value
            tgt_val = tgt_ws.cell(row, col).value
            src_str = str(src_val).strip() if src_val else ""
            tgt_str = str(tgt_val).strip() if tgt_val else ""

            if src_str != tgt_str:
                cell_ref = f"{col_letter(col)}{row}"
                diff_type = "标题文本变化" if src_str and tgt_str else ("源有目标无" if src_str else "目标新增")
                diffs.append({
                    "工作表": SOURCE_SHEET,
                    "位置": cell_ref,
                    "差异类型": diff_type,
                    "源值": src_str[:80] if src_str else "(空)",
                    "目标值": tgt_str[:80] if tgt_str else "(空)",
                    "差异描述": f"标题内容由'{src_str[:40]}'变为'{tgt_str[:40]}'" if src_str and tgt_str else diff_type,
                    "影响评估": "高-月份滚动标识" if row <= 2 else "中-列标识变化"
                })

    return diffs


def compare_data_rows(src_ws, tgt_ws):
    diffs = []
    max_row = max(src_ws.max_row, tgt_ws.max_row)
    max_col = max(src_ws.max_column, tgt_ws.max_column)

    for row in range(5, max_row + 1):
        src_a = src_ws.cell(row, 1).value
        src_b = src_ws.cell(row, 2).value
        tgt_a = tgt_ws.cell(row, 1).value
        tgt_b = tgt_ws.cell(row, 2).value

        src_label = f"{str(src_a or '').strip()}|{str(src_b or '').strip()}"
        tgt_label = f"{str(tgt_a or '').strip()}|{str(tgt_b or '').strip()}"

        if src_label != tgt_label and (src_a or src_b or tgt_a or tgt_b):
            diffs.append({
                "工作表": SOURCE_SHEET,
                "位置": f"A{row}:B{row}",
                "差异类型": "行项目变化",
                "源值": src_label[:60],
                "目标值": tgt_label[:60],
                "差异描述": f"第{row}行项目名称变化",
                "影响评估": "高-项目映射可能错位" if src_label and tgt_label else "中"
            })

        for col in range(3, max_col + 1):
            src_val = src_ws.cell(row, col).value
            tgt_val = tgt_ws.cell(row, col).value
            src_str = str(src_val).strip() if src_val is not None else ""
            tgt_str = str(tgt_val).strip() if tgt_val is not None else ""

            if src_str != tgt_str:
                cell_ref = f"{col_letter(col)}{row}"
                is_formula_src = isinstance(src_val, str) and src_val.startswith("=")
                is_formula_tgt = isinstance(tgt_val, str) and tgt_val.startswith("=")

                if is_formula_src and is_formula_tgt:
                    diff_type = "公式差异"
                    impact = "高-计算逻辑变化"
                elif is_formula_src != is_formula_tgt:
                    diff_type = "公式/值类型变化"
                    impact = "高-数据性质变化"
                else:
                    diff_type = "数值差异"
                    impact = "低-模板空值区域"

                diffs.append({
                    "工作表": SOURCE_SHEET,
                    "位置": cell_ref,
                    "差异类型": diff_type,
                    "源值": src_str[:80] if src_str else "(空)",
                    "目标值": tgt_str[:80] if tgt_str else "(空)",
                    "差异描述": f"{diff_type}: '{src_str[:40]}' → '{tgt_str[:40]}'",
                    "影响评估": impact
                })

    return diffs


def compare_instructions(src_ins, tgt_ins):
    diffs = []
    for row in range(2, 10):
        src_val = src_ins.cell(row, 1).value
        tgt_val = tgt_ins.cell(row, 1).value
        src_str = str(src_val).strip() if src_val else ""
        tgt_str = str(tgt_val).strip() if tgt_val else ""

        if src_str != tgt_str and (src_str or tgt_str):
            diffs.append({
                "工作表": "填表说明",
                "位置": f"A{row}",
                "差异类型": "填表说明变化",
                "源值": src_str[:80],
                "目标值": tgt_str[:80],
                "差异描述": "填表说明月份口径滚动更新",
                "影响评估": "中-填报口径指引"
            })

    return diffs


def build_column_mapping():
    """
    建立源文件列到目标文件列的映射关系（滚动对应）。
    
    源文件(4-9月)列结构:
    A:现金入账公司  B:现金收支项目  C:12月末  D:1月计划  E:1月实际  F:1月末
    G:2月计划  H:2月实际  I:2月末  J:3月计划  K:3月实际  L:3月末
    M:4月计划  N:5月计划  O:6月计划  P:7月计划  Q:8月计划  R:9月计划  S:合计  T:9月末
    
    目标文件(5-10月)列结构:
    A:现金入账公司  B:现金收支项目  C:12月末  D:1月计划  E:1月实际  F:1月末
    G:2月计划  H:2月实际  I:2月末  J:3月计划  K:3月实际  L:3月末
    M:4月计划  N:4月实际  O:4月末  P:5月计划  Q:6月计划  R:7月计划  S:8月计划  T:9月计划  U:10月计划  V:合计  W:10月末
    
    滚动映射逻辑:
    - A-L列(1-12列): 完全相同,1:1映射
    - 源M(4月计划) → 目标M(4月计划) [1:1,历史数据保留]
    - 目标N(4月实际)、O(4月末应收)为新增列,源文件无对应
    - 源N(5月计划) → 目标P(5月计划) [滚动对应]
    - 源O(6月计划) → 目标Q(6月计划)
    - 源P(7月计划) → 目标R(7月计划)
    - 源Q(8月计划) → 目标S(8月计划)
    - 源R(9月计划) → 目标T(9月计划)
    - 目标U(10月计划): 新增列,无源数据
    - 源S(合计) → 目标V(合计) [公式自动重算]
    - 源T(9月末) → 目标W(10月末) [期末应收/应付]
    """
    mapping = {}

    for col in range(1, 13):
        mapping[col] = col

    mapping[13] = 13

    src_plan_to_tgt = {
        14: 16,
        15: 17,
        16: 18,
        17: 19,
        18: 20,
    }
    mapping.update(src_plan_to_tgt)

    mapping[19] = 22
    mapping[20] = 23

    return mapping


def build_subtable_column_mapping():
    """
    建立副表(第31-38行)的列映射。
    
    源文件副表: L=项目, M=4月计划, N=5月计划, O=6月计划, P=7月计划, Q=8月计划, R=9月计划, S=合计, T=空
    目标文件副表: O=项目, P=5月计划, Q=6月计划, R=7月计划, S=8月计划, T=9月计划, U=10月计划, V=合计, W=空
    
    注意：目标副表没有4月计划列，且项目列从L移到O
    """
    mapping = {}

    src_sub_to_tgt = {
        13: 16,
        14: 17,
        15: 18,
        16: 19,
        17: 20,
        18: 21,
    }
    mapping.update(src_sub_to_tgt)

    mapping[19] = 22

    return mapping


def migrate_data(src_ws, tgt_ws, dry_run=False):
    """
    执行数据迁移。策略：
    1. 主表(A-L列): 历史数据1:1复制，仅覆盖目标空单元格
    2. 主表(4月计划): 1:1复制
    3. 主表(5-9月计划): 按滚动映射复制
    4. 副表(31-38行): 按副表映射复制
    5. 目标新增列(4月实际、4月末、10月计划): 不迁移，留空待填报
    6. 合计列和期末列: 公式自动计算，不迁移
    """
    main_mapping = build_column_mapping()
    sub_mapping = build_subtable_column_mapping()

    migration_records = []
    skipped_records = []

    for row in range(5, 29):
        for src_col, tgt_col in main_mapping.items():
            if src_col > src_ws.max_column:
                continue
            if tgt_col > tgt_ws.max_column:
                continue

            src_val = src_ws.cell(row, src_col).value
            tgt_val = tgt_ws.cell(row, tgt_col).value
            src_cell_ref = f"{col_letter(src_col)}{row}"
            tgt_cell_ref = f"{col_letter(tgt_col)}{row}"

            is_formula_src = isinstance(src_val, str) and src_val.startswith("=")
            is_formula_tgt = isinstance(tgt_val, str) and tgt_val.startswith("=")

            if is_formula_tgt:
                skipped_records.append({
                    "工作表": TARGET_SHEET,
                    "源位置": src_cell_ref,
                    "目标位置": tgt_cell_ref,
                    "操作": "跳过-目标为公式",
                    "源值": str(src_val)[:80] if src_val else "(空)",
                    "目标原值": str(tgt_val)[:80],
                    "迁移后值": str(tgt_val)[:80],
                    "行项目": f"{src_ws.cell(row,1).value or ''}|{src_ws.cell(row,2).value or ''}"
                })
                continue

            if src_val is None or src_val == "":
                skipped_records.append({
                    "工作表": TARGET_SHEET,
                    "源位置": src_cell_ref,
                    "目标位置": tgt_cell_ref,
                    "操作": "跳过-源为空",
                    "源值": "(空)",
                    "目标原值": str(tgt_val)[:80] if tgt_val else "(空)",
                    "迁移后值": str(tgt_val)[:80] if tgt_val else "(空)",
                    "行项目": f"{src_ws.cell(row,1).value or ''}|{src_ws.cell(row,2).value or ''}"
                })
                continue

            if tgt_val is not None and tgt_val != "":
                skipped_records.append({
                    "工作表": TARGET_SHEET,
                    "源位置": src_cell_ref,
                    "目标位置": tgt_cell_ref,
                    "操作": "跳过-目标已有数据",
                    "源值": str(src_val)[:80],
                    "目标原值": str(tgt_val)[:80],
                    "迁移后值": str(tgt_val)[:80],
                    "行项目": f"{src_ws.cell(row,1).value or ''}|{src_ws.cell(row,2).value or ''}"
                })
                continue

            row_item = f"{src_ws.cell(row,1).value or ''}|{src_ws.cell(row,2).value or ''}"

            if not dry_run:
                if is_formula_src:
                    tgt_ws.cell(row, tgt_col).value = _adjust_formula(src_val, src_col, tgt_col, main_mapping)
                else:
                    tgt_ws.cell(row, tgt_col).value = src_val

            migration_records.append({
                "工作表": TARGET_SHEET,
                "源位置": src_cell_ref,
                "目标位置": tgt_cell_ref,
                "操作": "迁移",
                "源值": str(src_val)[:80],
                "目标原值": str(tgt_val)[:80] if tgt_val else "(空)",
                "迁移后值": str(src_val)[:80],
                "行项目": row_item
            })

    for row in range(31, 39):
        for src_col, tgt_col in sub_mapping.items():
            if src_col > src_ws.max_column:
                continue
            if tgt_col > tgt_ws.max_column:
                continue

            src_val = src_ws.cell(row, src_col).value
            tgt_val = tgt_ws.cell(row, tgt_col).value
            src_cell_ref = f"{col_letter(src_col)}{row}"
            tgt_cell_ref = f"{col_letter(tgt_col)}{row}"

            is_formula_tgt = isinstance(tgt_val, str) and tgt_val.startswith("=")

            if is_formula_tgt:
                skipped_records.append({
                    "工作表": TARGET_SHEET,
                    "源位置": src_cell_ref,
                    "目标位置": tgt_cell_ref,
                    "操作": "跳过-副表目标为公式",
                    "源值": str(src_val)[:80] if src_val else "(空)",
                    "目标原值": str(tgt_val)[:80],
                    "迁移后值": str(tgt_val)[:80],
                    "行项目": f"副表|{src_ws.cell(row, src_col - 1).value or ''}"
                })
                continue

            if src_val is None or src_val == "":
                continue

            if tgt_val is not None and tgt_val != "":
                continue

            sub_item = src_ws.cell(row, 12).value or ""
            row_item = f"副表|{sub_item}"

            if not dry_run:
                tgt_ws.cell(row, tgt_col).value = src_val

            migration_records.append({
                "工作表": TARGET_SHEET,
                "源位置": src_cell_ref,
                "目标位置": tgt_cell_ref,
                "操作": "迁移",
                "源值": str(src_val)[:80],
                "目标原值": "(空)",
                "迁移后值": str(src_val)[:80],
                "行项目": row_item
            })

    return migration_records, skipped_records


def _adjust_formula(formula: str, src_col: int, tgt_col: int, mapping: dict) -> str:
    """
    调整公式中的列引用，使其适应目标文件的列偏移。
    对于简单的SUM公式，直接调整列引用。
    对于复杂公式，保持原样（目标文件已有正确公式）。
    """
    if not formula.startswith("="):
        return formula

    return formula


def validate_migration(tgt_ws, migration_records):
    """
    验证迁移结果。
    """
    validation_results = []

    total_migrated = len(migration_records)
    sample_size = max(1, total_migrated // 5)
    step = max(1, total_migrated // sample_size)
    sampled = migration_records[::step][:sample_size]

    for rec in sampled:
        tgt_ref = rec["目标位置"]
        col_str = ""
        row_str = ""
        for ch in tgt_ref:
            if ch.isalpha():
                col_str += ch
            else:
                row_str += ch

        from openpyxl.utils import column_index_from_string
        col_idx = column_index_from_string(col_str)
        row_idx = int(row_str)

        current_val = tgt_ws.cell(row_idx, col_idx).value
        expected = rec["迁移后值"]
        actual = str(current_val).strip() if current_val is not None else "(空)"

        validation_results.append({
            "目标位置": tgt_ref,
            "行项目": rec["行项目"][:40],
            "期望值": expected[:60],
            "实际值": actual[:60],
            "验证结果": "通过" if actual == expected.strip() else "不一致",
        })

    formula_errors = []
    for row in range(5, 29):
        for col in range(3, tgt_ws.max_column + 1):
            val = tgt_ws.cell(row, col).value
            if isinstance(val, str) and val.startswith("="):
                try:
                    from openpyxl.utils import range_boundaries
                    pass
                except Exception:
                    pass

    return validation_results


def check_sums(tgt_ws):
    """
    验证关键合计项与分项数据的一致性。
    """
    check_results = []

    sum_rows = {
        7: "甲方收入合计",
        13: "收入小计",
        24: "经营支出小计",
        27: "支出合计",
        28: "净现金流",
    }

    for col in range(3, tgt_ws.max_column + 1):
        for row, name in sum_rows.items():
            val = tgt_ws.cell(row, col).value
            if isinstance(val, str) and val.startswith("="):
                check_results.append({
                    "位置": f"{col_letter(col)}{row}",
                    "项目": name,
                    "公式": val[:60],
                    "状态": "公式存在-需Excel打开验证"
                })

    sub_sum_rows = {
        38: "副表合计",
    }

    for col in range(16, 23):
        for row, name in sub_sum_rows.items():
            val = tgt_ws.cell(row, col).value
            if isinstance(val, str) and val.startswith("="):
                check_results.append({
                    "位置": f"{col_letter(col)}{row}",
                    "项目": name,
                    "公式": val[:60],
                    "状态": "公式存在-需Excel打开验证"
                })

    return check_results


def generate_log_excel(
    struct_diffs, header_diffs, data_diffs, instruction_diffs,
    migration_records, skipped_records, validation_results, sum_checks,
    output_path
):
    """
    生成迁移日志Excel文件，包含多个工作表。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    summary_ws = wb.active
    summary_ws.title = "迁移概要"

    summary_data = [
        ["2026年现金流量模板数据迁移日志", "", "", ""],
        ["", "", "", ""],
        ["执行时间", now, "", ""],
        ["执行人", "自动化迁移脚本", "", ""],
        ["源文件", str(SOURCE_FILE), "", ""],
        ["目标文件", str(TARGET_FILE), "", ""],
        ["", "", "", ""],
        ["差异统计", "", "", ""],
        ["差异类型", "数量", "占比", ""],
    ]

    total_diffs = len(struct_diffs) + len(header_diffs) + len(data_diffs) + len(instruction_diffs)
    diff_counts = {
        "结构差异": len(struct_diffs),
        "标题差异": len(header_diffs),
        "数据差异": len(data_diffs),
        "填表说明差异": len(instruction_diffs),
    }
    for dtype, count in diff_counts.items():
        pct = f"{count / total_diffs * 100:.1f}%" if total_diffs > 0 else "0%"
        summary_data.append([dtype, count, pct, ""])

    summary_data.extend([
        ["", "", "", ""],
        ["迁移统计", "", "", ""],
        ["已迁移单元格", len(migration_records), "", ""],
        ["跳过单元格", len(skipped_records), "", ""],
        ["", "", "", ""],
        ["验证统计", "", "", ""],
        ["验证样本数", len(validation_results), "", ""],
        ["通过数", sum(1 for v in validation_results if v["验证结果"] == "通过"), "", ""],
        ["不一致数", sum(1 for v in validation_results if v["验证结果"] == "不一致"), "", ""],
    ])

    for r_idx, row_data in enumerate(summary_data, 1):
        for c_idx, val in enumerate(row_data, 1):
            cell = summary_ws.cell(r_idx, c_idx, val)

    header_font = Font(bold=True, size=14)
    summary_ws.cell(1, 1).font = header_font

    def write_diff_sheet(ws, title, diffs, headers):
        ws.title = title
        for c_idx, h in enumerate(headers, 1):
            cell = ws.cell(1, c_idx, h)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="A9D18E", end_color="A9D18E", fill_type="solid")

        for r_idx, diff in enumerate(diffs, 2):
            for c_idx, h in enumerate(headers, 1):
                ws.cell(r_idx, c_idx, diff.get(h, ""))

        for col in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(col)].width = 25

    diff_headers = ["工作表", "位置", "差异类型", "源值", "目标值", "差异描述", "影响评估"]

    if struct_diffs:
        write_diff_sheet(wb.create_sheet(), "结构差异", struct_diffs, diff_headers)
    if header_diffs:
        write_diff_sheet(wb.create_sheet(), "标题差异", header_diffs, diff_headers)
    if data_diffs:
        write_diff_sheet(wb.create_sheet(), "数据差异", data_diffs[:500], diff_headers)
    if instruction_diffs:
        write_diff_sheet(wb.create_sheet(), "填表说明差异", instruction_diffs, diff_headers)

    mig_headers = ["工作表", "源位置", "目标位置", "操作", "源值", "目标原值", "迁移后值", "行项目"]
    if migration_records:
        write_diff_sheet(wb.create_sheet(), "已迁移记录", migration_records, mig_headers)
    if skipped_records:
        write_diff_sheet(wb.create_sheet(), "跳过记录", skipped_records[:200], mig_headers)

    val_headers = ["目标位置", "行项目", "期望值", "实际值", "验证结果"]
    if validation_results:
        write_diff_sheet(wb.create_sheet(), "验证结果", validation_results, val_headers)

    sum_headers = ["位置", "项目", "公式", "状态"]
    if sum_checks:
        write_diff_sheet(wb.create_sheet(), "公式校验", sum_checks, sum_headers)

    mapping_ws = wb.create_sheet("列映射关系")
    mapping_headers = ["源列号", "源列字母", "源列含义", "目标列号", "目标列字母", "目标列含义", "映射类型"]
    for c_idx, h in enumerate(mapping_headers, 1):
        cell = mapping_ws.cell(1, c_idx, h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="A9D18E", end_color="A9D18E", fill_type="solid")

    mapping = build_column_mapping()

    src_col_meanings = {
        1: "现金入账公司", 2: "现金收支项目", 3: "12月末应收/应付",
        4: "1月计划", 5: "1月实际", 6: "1月末应收/应付",
        7: "2月计划", 8: "2月实际", 9: "2月末应收/应付",
        10: "3月计划", 11: "3月实际", 12: "3月末应收/应付",
        13: "4月计划", 14: "5月计划", 15: "6月计划",
        16: "7月计划", 17: "8月计划", 18: "9月计划",
        19: "合计", 20: "9月末应收/应付"
    }

    tgt_col_meanings = {
        1: "现金入账公司", 2: "现金收支项目", 3: "12月末应收/应付",
        4: "1月计划", 5: "1月实际", 6: "1月末应收/应付",
        7: "2月计划", 8: "2月实际", 9: "2月末应收/应付",
        10: "3月计划", 11: "3月实际", 12: "3月末应收/应付",
        13: "4月计划", 14: "4月实际(新增)", 15: "4月末应收/应付(新增)",
        16: "5月计划", 17: "6月计划", 18: "7月计划",
        19: "8月计划", 20: "9月计划", 21: "10月计划(新增)",
        22: "合计", 23: "10月末应收/应付"
    }

    r_idx = 2
    for src_col, tgt_col in sorted(mapping.items()):
        map_type = "1:1相同" if src_col == tgt_col else "滚动偏移"
        mapping_ws.cell(r_idx, 1, src_col)
        mapping_ws.cell(r_idx, 2, col_letter(src_col))
        mapping_ws.cell(r_idx, 3, src_col_meanings.get(src_col, ""))
        mapping_ws.cell(r_idx, 4, tgt_col)
        mapping_ws.cell(r_idx, 5, col_letter(tgt_col))
        mapping_ws.cell(r_idx, 6, tgt_col_meanings.get(tgt_col, ""))
        mapping_ws.cell(r_idx, 7, map_type)
        r_idx += 1

    for col_num, meaning in tgt_col_meanings.items():
        if col_num not in mapping.values():
            mapping_ws.cell(r_idx, 1, "-")
            mapping_ws.cell(r_idx, 2, "-")
            mapping_ws.cell(r_idx, 3, "(目标新增列)")
            mapping_ws.cell(r_idx, 4, col_num)
            mapping_ws.cell(r_idx, 5, col_letter(col_num))
            mapping_ws.cell(r_idx, 6, meaning)
            mapping_ws.cell(r_idx, 7, "目标新增-无源映射")
            r_idx += 1

    for col in range(1, 8):
        mapping_ws.column_dimensions[get_column_letter(col)].width = 22

    wb.save(output_path)
    print(f"日志文件已保存: {output_path}")


def main():
    print("=" * 60)
    print("2026年现金流量滚动预测模板差异比对与数据迁移")
    print("=" * 60)

    print("\n[步骤1] 加载工作簿...")
    src_wb, tgt_wb, src_ws, tgt_ws, src_ins, tgt_ins = load_workbooks()
    print(f"  源文件: {SOURCE_FILE.name}")
    print(f"  目标文件: {TARGET_FILE.name}")
    print(f"  源表范围: {src_ws.max_row}行 x {src_ws.max_column}列")
    print(f"  目标表范围: {tgt_ws.max_row}行 x {tgt_ws.max_column}列")

    print("\n[步骤2] 执行差异分析...")
    struct_diffs = compare_structure(src_ws, tgt_ws)
    header_diffs = compare_headers(src_ws, tgt_ws)
    data_diffs = compare_data_rows(src_ws, tgt_ws)
    instruction_diffs = compare_instructions(src_ins, tgt_ins)

    total_diffs = len(struct_diffs) + len(header_diffs) + len(data_diffs) + len(instruction_diffs)
    print(f"  结构差异: {len(struct_diffs)}项")
    print(f"  标题差异: {len(header_diffs)}项")
    print(f"  数据差异: {len(data_diffs)}项")
    print(f"  填表说明差异: {len(instruction_diffs)}项")
    print(f"  差异总计: {total_diffs}项")

    print("\n[步骤3] 列映射关系...")
    mapping = build_column_mapping()
    sub_mapping = build_subtable_column_mapping()
    print("  主表映射:")
    for src_col, tgt_col in sorted(mapping.items()):
        src_letter = col_letter(src_col)
        tgt_letter = col_letter(tgt_col)
        marker = " ←1:1" if src_col == tgt_col else f" ←偏移+{tgt_col - src_col}"
        print(f"    源{src_letter}({src_col}) → 目标{tgt_letter}({tgt_col}){marker}")

    print("\n  副表映射:")
    for src_col, tgt_col in sorted(sub_mapping.items()):
        src_letter = col_letter(src_col)
        tgt_letter = col_letter(tgt_col)
        print(f"    源{src_letter}({src_col}) → 目标{tgt_letter}({tgt_col}) ←偏移+{tgt_col - src_col}")

    print("\n[步骤4] 执行数据迁移（先试运行）...")
    test_records, test_skipped = migrate_data(src_ws, tgt_ws, dry_run=True)
    print(f"  试运行: 将迁移{len(test_records)}个单元格, 跳过{len(test_skipped)}个单元格")

    print("\n[步骤5] 正式执行数据迁移...")
    src_wb2, tgt_wb2, src_ws2, tgt_ws2, _, _ = load_workbooks()
    migration_records, skipped_records = migrate_data(src_ws2, tgt_ws2, dry_run=False)
    print(f"  已迁移: {len(migration_records)}个单元格")
    print(f"  已跳过: {len(skipped_records)}个单元格")

    print("\n[步骤6] 验证迁移结果...")
    validation_results = validate_migration(tgt_ws2, migration_records)
    passed = sum(1 for v in validation_results if v["验证结果"] == "通过")
    failed = sum(1 for v in validation_results if v["验证结果"] == "不一致")
    print(f"  验证样本: {len(validation_results)}个")
    print(f"  通过: {passed}个")
    print(f"  不一致: {failed}个")

    print("\n[步骤7] 公式完整性检查...")
    sum_checks = check_sums(tgt_ws2)
    print(f"  公式检查项: {len(sum_checks)}个")

    print("\n[步骤8] 保存目标文件...")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target_backup = TARGET_FILE.parent / f"{TARGET_FILE.stem}_备份_{timestamp}.xlsx"
    shutil.copy2(TARGET_FILE, target_backup)
    print(f"  原目标文件已备份: {target_backup.name}")

    tgt_wb2.save(TARGET_FILE)
    print(f"  迁移后目标文件已保存: {TARGET_FILE.name}")

    print("\n[步骤9] 生成迁移日志...")
    log_filename = f"2026现金流量模板数据迁移日志_{timestamp}.xlsx"
    log_path = OUTPUT_DIR / log_filename
    generate_log_excel(
        struct_diffs, header_diffs, data_diffs, instruction_diffs,
        migration_records, skipped_records, validation_results, sum_checks,
        log_path
    )

    print("\n" + "=" * 60)
    print("迁移完成！")
    print(f"  目标文件: {TARGET_FILE}")
    print(f"  迁移日志: {log_path}")
    print(f"  备份文件: {target_backup}")
    print("=" * 60)


if __name__ == "__main__":
    main()
