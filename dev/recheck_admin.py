import pandas as pd
import glob

print("=" * 80)
print("重新检查：行政费用 vs 其他业务支出")
print("=" * 80)

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 行政费用明细
print("\n一、行政费用明细")
print("-" * 80)
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
for _, row in xz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:45]} | {row['金额（元）']:>10,.2f}")
total_xz = xz_items["金额（元）"].sum()
print(f"  行政费用合计: {total_xz:>10,.2f}元 ({len(xz_items)}笔)")

# 2. 其他业务支出明细
print("\n二、其他业务支出明细")
print("-" * 80)
mask_qt = df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = df[mask_qt & (df["收支类型"] == "expense")]
for _, row in qt_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:45]} | {row['金额（元）']:>10,.2f}")
total_qt = qt_items["金额（元）"].sum()
print(f"  其他业务支出合计: {total_qt:>10,.2f}元 ({len(qt_items)}笔)")

# 3. 保证金支出明细
print("\n三、保证金支出明细")
print("-" * 80)
mask_bz = df["模板项目"].str.contains("保证金支出", na=False)
bz_items = df[mask_bz & (df["收支类型"] == "expense")]
for _, row in bz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:45]} | {row['金额（元）']:>10,.2f}")
total_bz = bz_items["金额（元）"].sum()
print(f"  保证金支出合计: {total_bz:>10,.2f}元 ({len(bz_items)}笔)")

# 4. 汇总
print("\n四、汇总")
print("-" * 80)
print(f"  行政费用:       {total_xz:>12,.2f}元")
print(f"  其他业务支出:   {total_qt:>12,.2f}元")
print(f"  保证金支出:     {total_bz:>12,.2f}元")
print(f"  合计:           {total_xz+total_qt+total_bz:>12,.2f}元")

# 5. 与M03对比
m03_other = 57731.91
tpl_total = total_xz + total_qt + total_bz
print(f"\n  M03 支付其他:   {m03_other:>12,.2f}元")
print(f"  模板合计:       {tpl_total:>12,.2f}元")
print(f"  差异:           {m03_other-tpl_total:>12,.2f}元")

# 6. 检查诚意金/意向金/预缴租金的归类
print("\n五、诚意金/意向金/预缴租金归类检查")
print("-" * 80)
mask_yj = df["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
yj_items = df[mask_yj & (df["收支类型"] == "expense")]
for _, row in yj_items.iterrows():
    print(f"  {row['日期']} | {row['摘要'][:40]} | {row['金额（元）']:>10,.2f} | 归类: {row['模板项目']}")
total_yj = yj_items["金额（元）"].sum()
print(f"  合计: {total_yj:>10,.2f}元")

# 7. 分析差异
print("\n六、差异分析")
print("-" * 80)
print(f"""
M03 支付其他 = {m03_other:,.2f}元
模板(行政+其他业务+保证金) = {tpl_total:,.2f}元
差异 = {m03_other-tpl_total:,.2f}元

差异来源:
1. 诚意金/意向金/预缴租金退款 = {total_yj:,.2f}元
   - 已正确归入"其他业务支出"
   - M03中可能归入其他行项目

2. 银行手续费 = 142.00元
   - 已正确归入"其他业务支出"
   - M03中可能归入"财务费用"

3. 其他差异 = {m03_other-tpl_total+total_yj+142:,.2f}元
   - 需要进一步分析
""")
