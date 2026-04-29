import pandas as pd
import glob

print("=" * 80)
print("分析：M03'支付其他与经营活动有关的现金' vs 模板差异来源")
print("=" * 80)

# M03数据
m03_other = 57731.91

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 查看行政费用明细
print("\n一、行政费用明细")
print("-" * 80)
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
for _, row in xz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_xz = xz_items["金额（元）"].sum()
print(f"  行政费用合计: {total_xz:>12,.2f}元")

# 2. 查看保证金支出明细
print("\n二、保证金支出明细")
print("-" * 80)
mask_bz = df["模板项目"].str.contains("保证金支出", na=False)
bz_items = df[mask_bz & (df["收支类型"] == "expense")]
for _, row in bz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_bz = bz_items["金额（元）"].sum()
print(f"  保证金支出合计: {total_bz:>12,.2f}元")

# 3. 查看其他业务支出明细
print("\n三、其他业务支出明细")
print("-" * 80)
mask_qt = df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = df[mask_qt & (df["收支类型"] == "expense")]
for _, row in qt_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_qt = qt_items["金额（元）"].sum()
print(f"  其他业务支出合计: {total_qt:>12,.2f}元")

# 4. 查看租金支出明细
print("\n四、租金支出明细")
print("-" * 80)
mask_zj = df["模板项目"].str.contains("租金支出", na=False)
zj_items = df[mask_zj & (df["收支类型"] == "expense")]
for _, row in zj_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_zj = zj_items["金额（元）"].sum()
print(f"  租金支出合计: {total_zj:>12,.2f}元")

# 5. 查看所有支出项目汇总
print("\n五、所有支出项目汇总")
print("-" * 80)
summary = df[df["模板项目"].notna() & (df["模板项目"].astype(str) != "nan") & (df["收支类型"] == "expense")].groupby("模板项目")["金额（元）"].sum()
for item, val in summary.sort_values(ascending=False).items():
    print(f"  {item}: {val:>12,.2f}元")
total_all = summary.sum()
print(f"  合计: {total_all:>12,.2f}元")

# 6. 差异分析
print("\n" + "=" * 80)
print("差异分析：M03'支付其他与经营活动有关的现金'")
print("=" * 80)
print(f"""
M03 支付其他与经营活动有关的现金: {m03_other:>12,.2f}元

模板项目:
  行政费用:       {total_xz:>12,.2f}元
  保证金支出:     {total_bz:>12,.2f}元
  其他业务支出:   {total_qt:>12,.2f}元
  小计:           {total_xz+total_bz+total_qt:>12,.2f}元

差异: {m03_other - (total_xz+total_bz+total_qt):>12,.2f}元

差异原因分析:
1. 租金支出 {total_zj:>12,.2f}元
   - 模板中单独列示为"租金支出"
   - M03中可能归入"支付其他与经营活动有关的现金"或"购买商品"
   
2. 如果M03"支付其他"包含租金支出:
   - M03支付其他 = 57,731.91元
   - 减去租金支出 = 57,731.91 - {total_zj} = {57731.91-total_zj:>12,.2f}元
   - 与模板(行政+保证金+其他业务)差异 = {57731.91-total_zj} - {total_xz+total_bz+total_qt} = {57731.91-total_zj-(total_xz+total_bz+total_qt):>12,.2f}元

3. 如果M03"支付其他"不包含租金支出:
   - M03支付其他 = 57,731.91元
   - 模板(行政+保证金+其他业务) = {total_xz+total_bz+total_qt}元
   - 差异 = {m03_other - (total_xz+total_bz+total_qt):>12,.2f}元
   - 差异率 = {(m03_other - (total_xz+total_bz+total_qt))/m03_other*100:.2f}%

需要进一步检查M03中租金支出的实际归类。
""")

# 7. 查看EXCLUDE项目
print("\n六、EXCLUDE项目（内部往来/冲回）")
print("-" * 80)
mask_ex = df["模板项目"].str.contains("EXCLUDE", na=False)
ex_items = df[mask_ex & (df["收支类型"] == "expense")]
for _, row in ex_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_ex = ex_items["金额（元）"].sum()
print(f"  EXCLUDE合计: {total_ex:>12,.2f}元")

# 8. 查看收入项目
print("\n七、收入项目")
print("-" * 80)
mask_inc = df["模板项目"].str.contains("乙方", na=False) | df["模板项目"].str.contains("联营", na=False) | df["模板项目"].str.contains("管理", na=False)
inc_items = df[mask_inc & (df["收支类型"] == "income")]
for _, row in inc_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f} | {row['模板项目']}")
total_inc = inc_items["金额（元）"].sum()
print(f"  收入合计: {total_inc:>12,.2f}元")
