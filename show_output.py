import glob
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

files = sorted(glob.glob(r"output\现金流量滚动预测_已填报_*.xlsx"))
latest = files[-1]
print(f"输出文件: {latest}")
print()

wb = load_workbook(latest, data_only=True)
ws = wb["2026年5-10月滚动预测"]

print("=" * 100)
print("主表：2026年5-10月滚动预测（M列=4月计划, N列=4月实际, O列=4月末应收/应付, P-Q=5-6月计划, U=10月计划, V=合计, W=10月末）")
print("=" * 100)
print(f"{'行':>3} {'项目':<20} {'M(4月计划)':>12} {'N(4月实际)':>12} {'O(4月末应收)':>14} {'P(5月计划)':>12} {'Q(6月计划)':>12} {'R(7月计划)':>12} {'V(合计)':>12} {'W(10月末)':>12}")
print("-" * 100)

for row in range(5, 29):
    project = ws.cell(row, 1).value or ""
    if not project or str(project).strip() == "":
        project = ws.cell(row, 2).value or ""
    vals = []
    for col in [13, 14, 15, 16, 17, 18, 22, 23]:
        v = ws.cell(row, col).value
        if v is not None and v != "":
            try:
                vals.append(f"{float(v):>12,.2f}")
            except (ValueError, TypeError):
                vals.append(f"{str(v):>12}")
        else:
            vals.append(f"{'':>12}")
    proj_str = str(project)[:18] if project else ""
    print(f"{row:>3} {proj_str:<20} {''.join(vals)}")

print()
print("=" * 100)
print("副表：其他业务支出明细（O=项目, P=5月计划, Q=6月计划, R=7月计划, S=8月计划, T=9月计划, U=10月计划）")
print("=" * 100)
print(f"{'行':>3} {'O(项目)':<15} {'P(5月计划)':>12} {'Q(6月计划)':>12} {'R(7月计划)':>12} {'S(8月计划)':>12} {'T(9月计划)':>12} {'U(10月计划)':>12}")
print("-" * 100)

for row in range(31, 39):
    project = ws.cell(row, 15).value or ""
    vals = []
    for col in range(16, 22):
        v = ws.cell(row, col).value
        if v is not None and v != "":
            try:
                vals.append(f"{float(v):>12,.2f}")
            except (ValueError, TypeError):
                vals.append(f"{str(v):>12}")
        else:
            vals.append(f"{'':>12}")
    proj_str = str(project)[:13] if project else ""
    print(f"{row:>3} {proj_str:<15} {''.join(vals)}")

print()
print("=" * 100)
print("填表说明（第40-45行）")
print("=" * 100)
for row in range(40, 46):
    text = ""
    for col in range(1, 24):
        v = ws.cell(row, col).value
        if v is not None:
            text += str(v)
    if text.strip():
        print(f"  第{row}行: {text[:120]}")
