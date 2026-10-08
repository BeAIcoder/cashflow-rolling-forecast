import pandas as pd
import glob

print("=" * 80)
print("深度分析：M03 vs 模板差异原因")
print("=" * 80)

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 查看外委服务费
print("\n一、外委服务费明细")
print("-" * 80)
mask_wx = df["摘要"].str.contains("外委", na=False)
wx_items = df[mask_wx & (df["收支类型"] == "expense")]
for _, row in wx_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f} | 模板项目={row['模板项目']}")
total_wx = wx_items["金额（元）"].sum()
print(f"  外委服务费合计: {total_wx:>12,.2f}元")

# 2. 查看租金支出明细
print("\n二、租金支出明细")
print("-" * 80)
mask_zj = df["模板项目"].str.contains("租金支出", na=False)
zj_items = df[mask_zj & (df["收支类型"] == "expense")]
for _, row in zj_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_zj = zj_items["金额（元）"].sum()
print(f"  租金支出合计: {total_zj:>12,.2f}元")

# 3. 查看人工成本明细
print("\n三、人工成本明细")
print("-" * 80)
mask_rg = df["模板项目"].str.contains("人工成本", na=False)
rg_items = df[mask_rg & (df["收支类型"] == "expense")]
for _, row in rg_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_rg = rg_items["金额（元）"].sum()
print(f"  人工成本合计: {total_rg:>12,.2f}元")

# 4. 查看税金支出明细
print("\n四、税金支出明细")
print("-" * 80)
mask_sj = df["模板项目"].str.contains("税金支出", na=False)
sj_items = df[mask_sj & (df["收支类型"] == "expense")]
for _, row in sj_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_sj = sj_items["金额（元）"].sum()
print(f"  税金支出合计: {total_sj:>12,.2f}元")

# 5. 查看行政费用明细
print("\n五、行政费用明细")
print("-" * 80)
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
for _, row in xz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_xz = xz_items["金额（元）"].sum()
print(f"  行政费用合计: {total_xz:>12,.2f}元")

# 6. 查看其他业务支出明细
print("\n六、其他业务支出明细")
print("-" * 80)
mask_qt = df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = df[mask_qt & (df["收支类型"] == "expense")]
for _, row in qt_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_qt = qt_items["金额（元）"].sum()
print(f"  其他业务支出合计: {total_qt:>12,.2f}元")

# 7. 查看保证金支出明细
print("\n七、保证金支出明细")
print("-" * 80)
mask_bz = df["模板项目"].str.contains("保证金支出", na=False)
bz_items = df[mask_bz & (df["收支类型"] == "expense")]
for _, row in bz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_bz = bz_items["金额（元）"].sum()
print(f"  保证金支出合计: {total_bz:>12,.2f}元")

# 8. 查看公共事业费明细
print("\n八、公共事业费明细")
print("-" * 80)
mask_gg = df["模板项目"].str.contains("公共事业费", na=False)
gg_items = df[mask_gg & (df["收支类型"] == "expense")]
for _, row in gg_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_gg = gg_items["金额（元）"].sum()
print(f"  公共事业费合计: {total_gg:>12,.2f}元")

# 9. 查看物业成本明细
print("\n九、物业成本明细")
print("-" * 80)
mask_wy = df["模板项目"].str.contains("物业成本", na=False)
wy_items = df[mask_wy & (df["收支类型"] == "expense")]
for _, row in wy_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_wy = wy_items["金额（元）"].sum()
print(f"  物业成本合计: {total_wy:>12,.2f}元")

# 10. 汇总对比
print("\n" + "=" * 80)
print("汇总对比")
print("=" * 80)
print(f"""
M03 购买商品、接受劳务支付的现金: 221,478.71元
  模板项目:
    公共事业费:     {total_gg:>12,.2f}元
    物业成本:       {total_wy:>12,.2f}元
    行政费用:       {total_xz:>12,.2f}元
    其他业务支出:   {total_qt:>12,.2f}元
    保证金支出:     {total_bz:>12,.2f}元
    小计:           {total_gg+total_wy+total_xz+total_qt+total_bz:>12,.2f}元
  差异:             {221478.71-(total_gg+total_wy+total_xz+total_qt+total_bz):>12,.2f}元
  
  差异原因分析:
  - 租金支出(636,400元)在M03中可能归入"购买商品"，但模板单独列示
  - 外委服务费(164,481.52元)在M03中归入"购买商品"，但模板归入"人工成本"
  - 如果从M03"购买商品"中减去租金支出: 221,478.71 - 636,400 = -414,921.29元
  - 这说明M03的租金支出可能不在"购买商品"中，而是在"支付其他与经营活动有关的现金"中

M03 支付给职工及为职工支付的现金: 228,524.68元
  模板人工成本: {total_rg:>12,.2f}元
  差异:         {228524.68-total_rg:>12,.2f}元
  
  差异原因:
  - 模板人工成本包含外委服务费(164,481.52元)
  - 如果从模板人工成本中减去外委服务费: {total_rg} - 164,481.52 = {total_rg-164481.52:>12,.2f}元
  - 与M03差异: {228524.68-(total_rg-164481.52):>12,.2f}元

M03 支付的各项税费: 124,565.59元
  模板税金支出: {total_sj:>12,.2f}元
  差异:         {124565.59-total_sj:>12,.2f}元
  差异率:       {(124565.59-total_sj)/124565.59*100:.2f}%

M03 支付其他与经营活动有关的现金: 57,731.91元
  模板(其他业务支出+保证金支出+行政费用): {total_qt+total_bz+total_xz:>12,.2f}元
  差异: {57731.91-(total_qt+total_bz+total_xz):>12,.2f}元
""")
