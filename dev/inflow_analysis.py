import pandas as pd
import glob
from openpyxl import load_workbook

print("=" * 80)
print("M03现金流入 132.05万元 vs 模板收入 详细对比")
print("=" * 80)

# M03数据
m03_inflow = 1320483.22  # 132.05万元

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 收入明细
income_df = df[df["收支类型"] == "income"]

print("\n【收入明细 - 按模板项目汇总】")
print("-" * 80)
summary = income_df.groupby("模板项目")["金额（元）"].agg(["sum", "count"])
summary.columns = ["金额(元)", "笔数"]
summary = summary.sort_values("金额(元)", ascending=False)
for item, row in summary.iterrows():
    print(f"  {item:<30} {row['金额(元)']:>12,.2f}元  {row['笔数']:>4}笔  ({row['金额(元)']/10000:.2f}万元)")

# 排除EXCLUDE
income_clean = income_df[~income_df["模板项目"].str.contains("EXCLUDE", na=False)]
tpl_income_clean = income_clean["金额（元）"].sum()
tpl_income_clean_count = len(income_clean)

print(f"\n  模板收入合计(不含EXCLUDE): {tpl_income_clean:>12,.2f}元 = {tpl_income_clean/10000:.2f}万元 ({tpl_income_clean_count}笔)")
print(f"  M03 经营活动现金流入:     {m03_inflow:>12,.2f}元 = {m03_inflow/10000:.2f}万元")
print(f"  差异:                       {tpl_income_clean-m03_inflow:>12,.2f}元 = {(tpl_income_clean-m03_inflow)/10000:.2f}万元")

# EXCLUDE项目
print("\n【EXCLUDE项目（内部往来/冲回）】")
print("-" * 80)
mask_ex = income_df["模板项目"].str.contains("EXCLUDE", na=False)
ex_items = income_df[mask_ex]
if len(ex_items) > 0:
    print(f"  共{len(ex_items)}笔，合计: {ex_items['金额（元）'].sum():,.2f}元")
    for _, row in ex_items.iterrows():
        print(f"    {str(row['日期'])[:10]} | {str(row['核算账簿'])[:20]} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]} | {row['金额（元）']:>10,.2f}")
else:
    print("  无EXCLUDE收入项目")

# 详细收入流水
print("\n【收入流水明细（不含EXCLUDE）】")
print("-" * 80)
print(f"{'序号':>4} {'日期':<12} {'账簿':<20} {'凭证号':<8} {'摘要':<35} {'金额':>12}")
print("-" * 95)

income_sorted = income_clean.sort_values("金额（元）", ascending=False)
for idx, (_, row) in enumerate(income_sorted.iterrows(), 1):
    print(f"{idx:>4} {str(row['日期'])[:10]:<12} {str(row['核算账簿'])[:18]:<20} {str(row['凭证号'])[:8]:<8} {str(row['摘要'])[:33]:<35} {row['金额（元）']:>12,.2f}")

print("-" * 95)
print(f"{'合计':>60} {tpl_income_clean:>12,.2f}")
print(f"{'M03流入':>60} {m03_inflow:>12,.2f}")
print(f"{'差异':>60} {tpl_income_clean-m03_inflow:>12,.2f}")

# 差异分析
print("\n【差异分析】")
print("-" * 80)
print(f"""
M03 经营活动现金流入小计: {m03_inflow:,.2f}元 = {m03_inflow/10000:.2f}万元
  - 销售商品、提供劳务收到的现金: 1,306,163.22元 = 130.62万元
  - 收到其他与经营活动有关的现金:    14,320.00元 =   1.43万元

模板 租金/物业收入:      {tpl_income_clean:,.2f}元 = {tpl_income_clean/10000:.2f}万元

差异:                    {tpl_income_clean-m03_inflow:,.2f}元 = {(tpl_income_clean-m03_inflow)/10000:.2f}万元

可能原因:
1. 模板收入包含所有租金/物业收款，M03可能排除了某些内部往来
2. 时间性差异：M03是4月30日结账数据，模板是4月1-30日银行流水
3. 分类差异：某些收入在M03中可能归入"收到其他与经营活动有关的现金"
""")

# 检查大额收入
print("\n【大额收入检查（>10万元）】")
print("-" * 80)
mask_large = income_clean["金额（元）"] > 100000
large_items = income_clean[mask_large]
if len(large_items) > 0:
    for _, row in large_items.iterrows():
        print(f"  {str(row['日期'])[:10]} | {str(row['核算账簿'])[:20]} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]} | {row['金额（元）']:>12,.2f}")
else:
    print("  无大额收入（>10万元）")

# 前10大收入
print("\n【前10大收入】")
print("-" * 80)
top10 = income_clean.nlargest(10, "金额（元）")
for idx, (_, row) in enumerate(top10.iterrows(), 1):
    print(f"  {idx:>2}. {str(row['日期'])[:10]} | {str(row['核算账簿'])[:20]} | {row['金额（元）']:>12,.2f} | {str(row['摘要'])[:35]}")
