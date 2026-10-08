import pandas as pd
import glob
from openpyxl import load_workbook

print("=" * 80)
print("净现金流检查")
print("=" * 80)

# 读取模板
files = sorted(glob.glob(r"output\现金流量滚动预测_已填报_*.xlsx"))
latest = files[-1]
wb = load_workbook(latest, data_only=True)
ws = wb["2026年5-10月滚动预测"]

print("\n【模板主表 - 4月实际(N列)】")
print("-" * 80)
print(f"{'行':>3} {'项目':<25} {'N列(4月实际)':>15}")
print("-" * 50)

tpl_income = 0
tpl_expense = 0
tpl_net = 0

for row in range(5, 29):
    project = ws.cell(row, 1).value or ws.cell(row, 2).value
    actual = ws.cell(row, 14).value  # N列
    if project and actual is not None and actual != "":
        try:
            val = float(actual)
            proj_name = str(project).strip()
            print(f"{row:>3} {proj_name:<25} {val:>15,.2f}")
        except (ValueError, TypeError):
            pass

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# M03数据
m03_inflow = 1320483.22
m03_outflow = 632300.89
m03_net = 688182.33

print("\n" + "=" * 80)
print("M03现金流量表 vs 模板对比")
print("=" * 80)

print(f"""
M03 经营活动现金流入小计: {m03_inflow:>15,.2f}元 = {m03_inflow/10000:>10.2f}万元
M03 经营活动现金流出小计: {m03_outflow:>15,.2f}元 = {m03_outflow/10000:>10.2f}万元
M03 经营活动产生的现金流量净额: {m03_net:>15,.2f}元 = {m03_net/10000:>10.2f}万元
""")

# 模板收入
income_df = df[df["收支类型"] == "income"]
tpl_income_total = income_df[income_df["模板项目"].notna() & (income_df["模板项目"].astype(str) != "nan")]["金额（元）"].sum()
print(f"模板 收入合计: {tpl_income_total:>15,.2f}元 = {tpl_income_total/10000:>10.2f}万元")

# 模板支出
expense_df = df[df["收支类型"] == "expense"]
tpl_expense_total = expense_df[expense_df["模板项目"].notna() & (expense_df["模板项目"].astype(str) != "nan") & (expense_df["模板项目"] != "EXCLUDE")]["金额（元）"].sum()
print(f"模板 支出合计(不含EXCLUDE): {tpl_expense_total:>15,.2f}元 = {tpl_expense_total/10000:>10.2f}万元")

# 模板净现金流
tpl_net = tpl_income_total - tpl_expense_total
print(f"模板 净现金流: {tpl_net:>15,.2f}元 = {tpl_net/10000:>10.2f}万元")

print(f"""
差异分析:
  M03净现金流: {m03_net:>15,.2f}元 = {m03_net/10000:>10.2f}万元
  模板净现金流: {tpl_net:>15,.2f}元 = {tpl_net/10000:>10.2f}万元
  差异: {m03_net-tpl_net:>15,.2f}元 = {(m03_net-tpl_net)/10000:>10.2f}万元
""")

# 详细对比
print("\n【M03 vs 模板 详细对比】")
print("-" * 80)

# 收入对比
print("\n一、收入对比")
print(f"  M03 销售商品、提供劳务收到的现金: {1306163.22:>12,.2f}元")
print(f"  M03 收到其他与经营活动有关的现金: {14320.00:>12,.2f}元")
print(f"  M03 经营活动现金流入小计: {m03_inflow:>12,.2f}元")
print(f"  模板 租金/物业: {tpl_income_total:>12,.2f}元")
print(f"  差异: {m03_inflow-tpl_income_total:>12,.2f}元")

# 支出对比
print("\n二、支出对比")
print(f"  M03 购买商品、接受劳务支付的现金: {221478.71:>12,.2f}元")
print(f"  M03 支付给职工及为职工支付的现金: {228524.68:>12,.2f}元")
print(f"  M03 支付的各项税费: {124565.59:>12,.2f}元")
print(f"  M03 支付其他与经营活动有关的现金: {57731.91:>12,.2f}元")
print(f"  M03 经营活动现金流出小计: {m03_outflow:>12,.2f}元")

# 模板支出明细
summary = expense_df[expense_df["模板项目"].notna() & (expense_df["模板项目"].astype(str) != "nan") & (expense_df["模板项目"] != "EXCLUDE")].groupby("模板项目")["金额（元）"].sum()
print(f"\n  模板支出明细:")
for item, val in summary.sort_values(ascending=False).items():
    print(f"    {item:<15} {val:>12,.2f}元")
print(f"    {'合计':<15} {tpl_expense_total:>12,.2f}元")

# 差异分析
print("\n三、差异分析")
print("-" * 80)
print(f"""
M03支出合计: {m03_outflow:>12,.2f}元
模板支出合计: {tpl_expense_total:>12,.2f}元
差异: {m03_outflow-tpl_expense_total:>12,.2f}元

差异来源:
1. 租金支出: {636420.07:>12,.2f}元 (模板单独列示，M03可能归入其他行)
2. 外委服务费: {164481.52:>12,.2f}元 (模板归入人工成本，M03归入购买商品)
3. 诚意金/意向金/预缴租金: {26901.94:>12,.2f}元 (模板归入其他业务支出)
4. 银行手续费: {142.00:>12,.2f}元 (模板归入其他业务支出，M03可能归入财务费用)
""")

# 检查EXCLUDE项目
print("\n四、EXCLUDE项目（内部往来/冲回）")
print("-" * 80)
mask_ex = expense_df["模板项目"].str.contains("EXCLUDE", na=False)
ex_items = expense_df[mask_ex]
if len(ex_items) > 0:
    print(f"  共{len(ex_items)}笔，合计: {ex_items['金额（元）'].sum():,.2f}元")
    for _, row in ex_items.iterrows():
        print(f"    {str(row['日期'])[:10]} | {str(row['核算账簿'])[:18]} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]} | {row['金额（元）']:>10,.2f}")
else:
    print("  无EXCLUDE项目")

# 用户说的5.18万元
print("\n五、用户提到的净现金流5.18万元")
print("-" * 80)
user_net = 51800.00
print(f"  用户说净现金流: {user_net:>12,.2f}元 = {user_net/10000:>10.2f}万元")
print(f"  M03净现金流: {m03_net:>12,.2f}元 = {m03_net/10000:>10.2f}万元")
print(f"  模板净现金流: {tpl_net:>12,.2f}元 = {tpl_net/10000:>10.2f}万元")
print(f"  与M03差异: {user_net-m03_net:>12,.2f}元")
print(f"  与模板差异: {user_net-tpl_net:>12,.2f}元")

# 可能的解释
print(f"""
  可能原因:
  1. 用户说的5.18万元可能是指"五、现金及现金等价物净增加额" = 51,762.26元 ≈ 5.18万元
  2. M03中"五、现金及现金等价物净增加额" = 51,762.26元
  3. 这包含了经营活动、投资活动、筹资活动的净现金流
  
  M03完整现金流:
    经营活动产生的现金流量净额: {m03_net:>12,.2f}元
    投资活动产生的现金流量净额: {0:>12,.2f}元
    筹资活动产生的现金流量净额: {-636420.07:>12,.2f}元
    五、现金及现金等价物净增加额: {51762.26:>12,.2f}元
""")
