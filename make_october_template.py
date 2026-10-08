#!/usr/bin/env python3
"""从 9 月期空模板生成 10 月期工作版滚动预测模板（历史区推进一格）。

换代规律（由 8月期->9月期、4月期->5月期两代实测归纳）：
- 历史区末尾新增当月组 3 列：X月计划 / X月实际 / X月末应收未收；插在"8月末应收"列之后
- 预测区（26.N月-27.M月）整体右移 3 列，窗口后延一个月
- 合计列、年末应收列随预测区右移
- 主表/副表公式一律列引用 +3；副表月份窗口跟随推进（8-1月 -> 9-2月）
- 填表说明中的月份口径同步滚动

用法: python make_october_template.py <9月期模板路径> <输出路径>
"""

from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

INSERT_AT = 28          # 在"9月计划"列（第28列）前插入当月组 3 列
INSERT_N = 3
SHIFT_MIN = 28          # 列号 >= 28 的公式引用随插入整体 +3
MAIN_SHEET = "2026年9-2027年2月滚动预测"

REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def shift_formula(formula: str, delta: int = INSERT_N) -> str:
    """把公式中列号 >= SHIFT_MIN 的单元格引用平移 delta 列。"""
    def repl(m: re.Match) -> str:
        dollar1, letters, dollar2, digits = m.groups()
        col = column_index_from_string(letters)
        if col >= SHIFT_MIN:
            col += delta
            letters = get_column_letter(col)
        return f"{dollar1}{letters}{dollar2}{digits}"

    return REF_RE.sub(repl, formula)


def month_plan_title(col: int) -> str | None:
    """预测区/历史区计划标题：列31起为 10月~3月计划。"""
    table = {31: "10月计划", 32: "11月计划", 33: "12月计划", 34: "1月计划", 35: "2月计划", 36: "3月计划"}
    return table.get(col)


def build(src_path: Path, dst_path: Path) -> None:
    shutil.copy2(src_path, dst_path)
    wb = openpyxl.load_workbook(dst_path)
    ws = wb[MAIN_SHEET]

    # 1) 暂存列28-35（AB-AI）的公式/值，随后清空，避免 insert_cols 移动半截公式
    #    值按原类型暂存（不 str() 化），避免数字/日期落格变文本被 SUM 静默丢弃
    stash: list[tuple[int, int, object]] = []
    for row in range(1, ws.max_row + 1):
        for col in range(INSERT_AT, 36):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                stash.append((row, col, cell.value))
                cell.value = None
            elif cell.value is not None and not (row == 3 and col == INSERT_AT):
                # ROW3 的"26.9月-27.2月"标题留在插入点，insert 后由合并域接管
                stash.append((row, col, cell.value))
                cell.value = None

    # 1b) 记录并拆除全部合并域（insert_cols 对 merged ranges 的位移行为不可依赖，
    #     插入后按列号平移显式重建）
    merged_ranges = [str(m) for m in ws.merged_cells.ranges]
    for m in merged_ranges:
        ws.unmerge_cells(m)

    # 2) 插入当月组 3 列
    ws.insert_cols(INSERT_AT, INSERT_N)

    # 2b) 重建合并域：列号 >= 28 的整体 +3，<28 的原样
    for m in merged_ranges:
        min_col, min_row, max_col, max_row = openpyxl.worksheet.cell_range.CellRange(m).bounds
        new_min = min_col + INSERT_N if min_col >= SHIFT_MIN else min_col
        new_max = max_col + INSERT_N if max_col >= SHIFT_MIN else max_col
        ws.merge_cells(start_row=min_row, start_column=new_min, end_row=max_row, end_column=new_max)

    # 3) 写回公式/值（列号 +3，公式引用 +3；非公式值按原类型写回）
    for row, col, value in stash:
        target = ws.cell(row=row, column=col + INSERT_N)
        if isinstance(value, str) and value.startswith("="):
            target.value = shift_formula(value)
        else:
            target.value = value

    # 4) 重建当月组标题结构
    #    9月组: 列28=9月计划 列29=9月实际 列30=9月末应收（8月组同构: Y/Z=8月计划/实际 AA=8月末）
    ws.merge_cells(start_row=3, start_column=28, end_row=3, end_column=29)   # AB3:AC3
    ws.cell(row=3, column=28).value = "9月"
    ws.merge_cells(start_row=3, start_column=30, end_row=4, end_column=30)   # AD3:AD4
    ws.cell(row=3, column=30).value = "9月末应收未收/应付未付"
    ws.cell(row=4, column=28).value = "9月计划"
    ws.cell(row=4, column=29).value = "9月实际"

    # 4b) 当月组补合计公式（以 8月组同构列为模板：Y/Z/AA -> AB/AC/AD）
    for col in (28, 29, 30):
        letter = get_column_letter(col)
        ws.cell(row=7, column=col).value = f"=SUM({letter}5:{letter}6)"
        ws.cell(row=13, column=col).value = f"=SUM({letter}8:{letter}12)"
        ws.cell(row=24, column=col).value = f"=SUM({letter}14:{letter}23)"
        ws.cell(row=27, column=col).value = f"={letter}24+{letter}25+{letter}26"
        ws.cell(row=28, column=col).value = f"={letter}13-{letter}27"

    # 5) 预测区标题（插入后原"9月计划~2月计划"已到列31-36）逐个改写
    for col in range(31, 37):
        ws.cell(row=4, column=col).value = month_plan_title(col)
    # 预测区合并域 AE3:AJ3（原 AB3:AH3 自动右移而来）改文本；AL3:AL4 改年末口径
    ws.cell(row=3, column=31).value = "26.10月-27.3月"
    ws.cell(row=3, column=38).value = "27年3月末应收未收/应付未付"

    # 6) 副表月份窗口推进：31-36 列标题 9月计划~2月计划（副表列随 insert 右移到 AE-AJ）
    sub_table = {31: "9月计划", 32: "10月计划", 33: "11月计划", 34: "12月计划", 35: "1月计划", 36: "2月计划"}
    ws.cell(row=31, column=24).value = "项目"
    for col, title in sub_table.items():
        ws.cell(row=31, column=col).value = title

    # 7) 工作表名与填表说明月份口径滚动
    ws.title = "2026年10-2027年3月滚动预测"
    ins = wb["填表说明"]
    for row in range(2, 12):
        cell = ins.cell(row=row, column=1)
        if not isinstance(cell.value, str):
            continue
        text = cell.value
        text = text.replace("8月实际", "9月实际")
        text = text.replace("8月计划数与2026年8-2027年1月", "9月计划数与2026年9-2027年2月")
        text = text.replace("26.9月-27.1月计划数", "26.10月-27.3月计划数")
        text = text.replace("8月实际净现金流", "9月实际净现金流")
        text = text.replace("8月现金流量表", "9月现金流量表")
        text = text.replace("9月计划数可按已上报的", "10月计划数可按已上报的")
        cell.value = text

    wb.save(dst_path)
    print(f"已生成: {dst_path}")


def verify(path: Path) -> None:
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[-1]
    print("sheet 名:", wb.sheetnames)
    print("\n=== 校验 10月期工作版主表 ===")
    print("合并单元格:", sorted(str(m) for m in ws.merged_cells.ranges if str(m).count(":") and any(str(m).startswith(p) for p in ("AB", "AC", "AD", "AE", "AK", "AL"))))
    print("ROW3 关键标题:", {c: ws.cell(row=3, column=c).value for c in [28, 30, 31, 38]})
    print("ROW4 关键标题:", {c: ws.cell(row=4, column=c).value for c in [25, 26, 28, 29, 31, 32, 33, 34, 35, 36, 37]})
    print("公式抽查:")
    for r, c, expect in [(7, 26, "=SUM(Z5:Z6)"), (7, 28, "=SUM(AB5:AB6)"), (13, 29, "=SUM(AC8:AC12)"), (27, 31, "=AE24+AE25+AE26"), (28, 38, "=AL13-AL27"), (38, 31, "=SUM(AE32:AE37)"), (32, 37, "=SUM(AE32:AJ32)")]:
        actual = ws.cell(row=r, column=c).value
        mark = "OK" if actual == expect else f"!! 期望 {expect}"
        print(f"  {get_column_letter(c)}{r} = {actual!r} {mark if actual != expect else ''}")
    print("副表 R31:", {c: ws.cell(row=31, column=c).value for c in range(27, 38)})
    print("说明页 R3-R8:")
    for r in range(3, 9):
        v = wb["填表说明"].cell(row=r, column=1).value
        if v:
            print(f"  R{r}: {v}")


if __name__ == "__main__":
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2])
    build(src, dst)
    verify(dst)
