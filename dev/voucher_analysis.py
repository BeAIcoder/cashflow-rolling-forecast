import pandas as pd
import glob
from openpyxl import load_workbook

print("=" * 80)
print("4月凭证列表完整分类分析")
print("=" * 80)

# 读取复核工作簿（已分类数据）
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 按模板项目汇总
print("\n一、按模板项目汇总（支出）")
print("-" * 80)
expense_df = df[df["收支类型"] == "expense"]
summary = expense_df.groupby("模板项目")["金额（元）"].agg(["sum", "count"])
summary.columns = ["金额(元)", "笔数"]
summary = summary.sort_values("金额(元)", ascending=False)
for item, row in summary.iterrows():
    print(f"  {item:<15} {row['金额(元)']:>12,.2f}元  {row['笔数']:>4}笔")
print(f"  {'合计':<15} {summary['金额(元)'].sum():>12,.2f}元  {summary['笔数'].sum():>4}笔")

# 2. 按模板项目汇总（收入）
print("\n二、按模板项目汇总（收入）")
print("-" * 80)
income_df = df[df["收支类型"] == "income"]
summary_inc = income_df.groupby("模板项目")["金额（元）"].agg(["sum", "count"])
summary_inc.columns = ["金额(元)", "笔数"]
summary_inc = summary_inc.sort_values("金额(元)", ascending=False)
for item, row in summary_inc.iterrows():
    print(f"  {item:<25} {row['金额(元)']:>12,.2f}元  {row['笔数']:>4}笔")
print(f"  {'合计':<25} {summary_inc['金额(元)'].sum():>12,.2f}元  {summary_inc['笔数'].sum():>4}笔")

# 3. 按核算账簿汇总
print("\n三、按核算账簿汇总")
print("-" * 80)
ledger_summary = expense_df.groupby("核算账簿")["金额（元）"].agg(["sum", "count"])
ledger_summary.columns = ["金额(元)", "笔数"]
ledger_summary = ledger_summary.sort_values("金额(元)", ascending=False)
for item, row in ledger_summary.iterrows():
    print(f"  {item:<30} {row['金额(元)']:>12,.2f}元  {row['笔数']:>4}笔")

# 4. 按账簿归属汇总
print("\n四、按账簿归属汇总")
print("-" * 80)
side_col = "ledger_side_label" if "ledger_side_label" in expense_df.columns else "账簿归属"
if side_col in expense_df.columns:
    side_summary = expense_df.groupby(side_col)["金额（元）"].agg(["sum", "count"])
    side_summary.columns = ["金额(元)", "笔数"]
    for item, row in side_summary.iterrows():
        print(f"  {item:<15} {row['金额(元)']:>12,.2f}元  {row['笔数']:>4}笔")
else:
    print("  无账簿归属列")

# 5. 详细分类明细
print("\n五、各模板项目详细流水")
print("=" * 80)

projects = expense_df["模板项目"].dropna().unique()
for proj in sorted(projects):
    if proj == "EXCLUDE":
        continue
    items = expense_df[expense_df["模板项目"] == proj].sort_values("金额（元）", ascending=False)
    print(f"\n【{proj}】 合计: {items['金额（元）'].sum():>12,.2f}元 ({len(items)}笔)")
    print("-" * 80)
    for _, row in items.iterrows():
        print(f"  {str(row['日期'])[:10]} | {str(row['核算账簿'])[:18]:<18} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]:<40} | {row['金额（元）']:>10,.2f}")

# 6. 未分类流水
print("\n\n六、未分类流水")
print("=" * 80)
mask_un = expense_df["模板项目"].isna() | (expense_df["模板项目"].astype(str) == "nan")
unclassified = expense_df[mask_un]
if len(unclassified) == 0:
    print("  ✅ 所有支出流水均已分类")
else:
    print(f"  ⚠️  有{len(unclassified)}条未分类支出:")
    for _, row in unclassified.iterrows():
        print(f"    {str(row['日期'])[:10]} | {str(row['核算账簿'])[:18]} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]} | {row['金额（元）']:>10,.2f}")

# 7. EXCLUDE项目
print("\n\n七、EXCLUDE项目（内部往来/冲回）")
print("=" * 80)
mask_ex = expense_df["模板项目"].str.contains("EXCLUDE", na=False)
ex_items = expense_df[mask_ex]
if len(ex_items) == 0:
    print("  无EXCLUDE项目")
else:
    print(f"  共{len(ex_items)}笔，合计: {ex_items['金额（元）'].sum():,.2f}元")
    for _, row in ex_items.iterrows():
        print(f"    {str(row['日期'])[:10]} | {str(row['核算账簿'])[:18]} | {str(row['凭证号']):<8} | {str(row['摘要'])[:40]} | {row['金额（元）']:>10,.2f}")

# 8. 关键项目专项分析
print("\n\n八、关键项目专项分析")
print("=" * 80)

# 人工成本
print("\n【人工成本】")
mask_rg = expense_df["模板项目"].str.contains("人工成本", na=False)
rg_items = expense_df[mask_rg]
print(f"  合计: {rg_items['金额（元）'].sum():,.2f}元 ({len(rg_items)}笔)")
for _, row in rg_items.iterrows():
    print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f}")

# 其他业务支出（含POS刷卡手续费）
print("\n【其他业务支出】（含POS刷卡手续费、银行手续费等）")
mask_qt = expense_df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = expense_df[mask_qt]
print(f"  合计: {qt_items['金额（元）'].sum():,.2f}元 ({len(qt_items)}笔)")
for _, row in qt_items.iterrows():
    print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f}")

# 检查POS刷卡手续费
mask_pos = expense_df["摘要"].str.contains("POS|刷卡", na=False)
pos_items = expense_df[mask_pos]
if len(pos_items) > 0:
    print(f"\n  POS/刷卡手续费专项:")
    for _, row in pos_items.iterrows():
        print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f} | 归类: {row['模板项目']}")
else:
    print(f"\n  未找到POS/刷卡手续费流水")

# 行政费用
print("\n【行政费用】")
mask_xz = expense_df["模板项目"].str.contains("行政费用", na=False)
xz_items = expense_df[mask_xz]
print(f"  合计: {xz_items['金额（元）'].sum():,.2f}元 ({len(xz_items)}笔)")
for _, row in xz_items.iterrows():
    print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f}")

# 租金支出
print("\n【租金支出】")
mask_zj = expense_df["模板项目"].str.contains("租金支出", na=False)
zj_items = expense_df[mask_zj]
print(f"  合计: {zj_items['金额（元）'].sum():,.2f}元 ({len(zj_items)}笔)")
for _, row in zj_items.iterrows():
    print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f}")

# 税金支出
print("\n【税金支出】")
mask_sj = expense_df["模板项目"].str.contains("税金支出", na=False)
sj_items = expense_df[mask_sj]
print(f"  合计: {sj_items['金额（元）'].sum():,.2f}元 ({len(sj_items)}笔)")
for _, row in sj_items.iterrows():
    print(f"    {str(row['日期'])[:10]} | {str(row['摘要'])[:50]} | {row['金额（元）']:>10,.2f}")

# 9. 分类规则命中率
print("\n\n九、分类规则命中率")
print("=" * 80)
rule_summary = expense_df["命中规则"].value_counts()
for rule, count in rule_summary.items():
    amount = expense_df[expense_df["命中规则"] == rule]["金额（元）"].sum()
    print(f"  {rule[:60]:<60} {count:>4}笔  {amount:>12,.2f}元")
