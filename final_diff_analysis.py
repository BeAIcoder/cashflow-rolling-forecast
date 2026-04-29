import pandas as pd
import glob

print("=" * 80)
print("差异12,499.31元真正来源分析")
print("=" * 80)

# M03数据
m03_other = 57731.91

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 行政费用明细（不含诚意金/意向金/预缴租金）
print("\n一、行政费用明细（纯日常管理费）")
print("-" * 80)
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
# 排除诚意金/意向金/预缴租金
mask_yj = xz_items["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
xz_clean = xz_items[~mask_yj]

for _, row in xz_clean.iterrows():
    print(f"  {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:45]} | {row['金额（元）']:>10,.2f}")
total_xz_clean = xz_clean["金额（元）"].sum()
print(f"  行政费用(纯日常管理费): {total_xz_clean:>10,.2f}元 ({len(xz_clean)}笔)")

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
print("\n四、汇总对比")
print("-" * 80)
print(f"  行政费用(纯日常管理费): {total_xz_clean:>12,.2f}元")
print(f"  其他业务支出:           {total_qt:>12,.2f}元")
print(f"  保证金支出:             {total_bz:>12,.2f}元")
print(f"  模板合计:               {total_xz_clean+total_qt+total_bz:>12,.2f}元")
print(f"  M03 支付其他:           {m03_other:>12,.2f}元")
print(f"  差异:                   {m03_other-(total_xz_clean+total_qt+total_bz):>12,.2f}元")

# 5. 差异拆解
print("\n五、差异拆解")
print("-" * 80)
# 诚意金/意向金/预缴租金
mask_yj_all = df["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
yj_items = df[mask_yj_all & (df["收支类型"] == "expense")]
total_yj = yj_items["金额（元）"].sum()

# 银行手续费
mask_sxf = df["摘要"].str.contains("手续费", na=False)
sxf_items = df[mask_sxf & (df["收支类型"] == "expense")]
total_sxf = sxf_items["金额（元）"].sum()

print(f"""
M03 支付其他 = {m03_other:,.2f}元
模板合计 = {total_xz_clean+total_qt+total_bz:,.2f}元
差异 = {m03_other-(total_xz_clean+total_qt+total_bz):,.2f}元

差异来源拆解:
1. 诚意金/意向金/预缴租金退款: {total_yj:,.2f}元
   - 已正确归入"其他业务支出"
   - M03中可能归入"购买商品"或其他行项目

2. 银行手续费: {total_sxf:,.2f}元
   - 已正确归入"其他业务支出"
   - M03中可能归入"财务费用"

3. 其他差异: {m03_other-(total_xz_clean+total_qt+total_bz)+total_yj+total_sxf:,.2f}元
   - 需要进一步分析

如果从M03"支付其他"中扣除诚意金/意向金/预缴租金和手续费:
  M03支付其他(不含诚意金/手续费) = {m03_other} - {total_yj} - {total_sxf} = {m03_other-total_yj-total_sxf:,.2f}元
  模板(行政费用+保证金支出) = {total_xz_clean} + {total_bz} = {total_xz_clean+total_bz:,.2f}元
  差异 = {m03_other-total_yj-total_sxf-(total_xz_clean+total_bz):,.2f}元
""")

# 6. 检查行政费用中是否真的不含诚意金/意向金/预缴租金
print("\n六、验证：行政费用中是否包含诚意金/意向金/预缴租金")
print("-" * 80)
mask_xz_yj = (
    df["模板项目"].str.contains("行政费用", na=False) &
    df["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
)
xz_yj = df[mask_xz_yj & (df["收支类型"] == "expense")]
if len(xz_yj) == 0:
    print("  ✅ 行政费用中不包含诚意金/意向金/预缴租金")
else:
    print(f"  ⚠️  发现{len(xz_yj)}笔错误归类:")
    for _, row in xz_yj.iterrows():
        print(f"    {row['日期']} | {row['摘要'][:40]} | {row['金额（元）']:>10,.2f}")
