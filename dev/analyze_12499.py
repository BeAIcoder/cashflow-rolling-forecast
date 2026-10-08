import pandas as pd
import glob

print("=" * 80)
print("差异12,499.31元来源分析")
print("=" * 80)

# M03数据
m03_other = 57731.91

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
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_xz = xz_items["金额（元）"].sum()
print(f"  行政费用合计: {total_xz:>12,.2f}元")

# 2. 保证金支出明细
print("\n二、保证金支出明细")
print("-" * 80)
mask_bz = df["模板项目"].str.contains("保证金支出", na=False)
bz_items = df[mask_bz & (df["收支类型"] == "expense")]
for _, row in bz_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_bz = bz_items["金额（元）"].sum()
print(f"  保证金支出合计: {total_bz:>12,.2f}元")

# 3. 其他业务支出明细
print("\n三、其他业务支出明细")
print("-" * 80)
mask_qt = df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = df[mask_qt & (df["收支类型"] == "expense")]
for _, row in qt_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_qt = qt_items["金额（元）"].sum()
print(f"  其他业务支出合计: {total_qt:>12,.2f}元")

# 4. 差异计算
print("\n" + "=" * 80)
print("差异计算")
print("=" * 80)
tpl_total = total_xz + total_bz + total_qt
diff = m03_other - tpl_total
print(f"""
M03 支付其他与经营活动有关的现金: {m03_other:>12,.2f}元

模板项目:
  行政费用:       {total_xz:>12,.2f}元
  保证金支出:     {total_bz:>12,.2f}元
  其他业务支出:   {total_qt:>12,.2f}元
  小计:           {tpl_total:>12,.2f}元

差异: {diff:>12,.2f}元
差异率: {diff/m03_other*100:.2f}%
""")

# 5. 逐笔对比
print("\n四、逐笔明细对比")
print("-" * 80)
print(f"{'日期':<12} {'账簿':<20} {'凭证号':<8} {'摘要':<40} {'金额':>12} {'模板项目':<15}")
print("-" * 100)

# 获取所有相关项目
mask_all = (
    df["模板项目"].str.contains("行政费用", na=False) |
    df["模板项目"].str.contains("保证金支出", na=False) |
    df["模板项目"].str.contains("其他业务支出", na=False)
)
all_items = df[mask_all & (df["收支类型"] == "expense")]
all_items = all_items.sort_values(["日期", "核算账簿"])

for _, row in all_items.iterrows():
    print(f"{str(row['日期'])[:10]:<12} {str(row['核算账簿'])[:18]:<20} {str(row['凭证号'])[:8]:<8} {str(row['摘要'])[:38]:<40} {row['金额（元）']:>12,.2f} {str(row['模板项目'])[:13]:<15}")

print("-" * 100)
print(f"{'合计':<92} {tpl_total:>12,.2f}")

# 6. 分析差异来源
print("\n五、差异来源分析")
print("-" * 80)
print(f"""
M03 '支付其他与经营活动有关的现金' = {m03_other:,.2f}元
模板(行政费用+保证金支出+其他业务支出) = {tpl_total:,.2f}元
差异 = {diff:,.2f}元

可能的差异来源:
1. 租金支出 {636400:,.2f}元
   - 模板中单独列示为"租金支出"
   - M03中可能归入"购买商品、接受劳务支付的现金"或"支付其他与经营活动有关的现金"
   
2. 如果M03"支付其他"包含租金支出:
   - M03支付其他(不含租金) = {m03_other:,.2f} - {636400:,.2f} = {m03_other-636400:,.2f}元
   - 与模板差异 = {m03_other-636400:,.2f} - {tpl_total:,.2f} = {m03_other-636400-tpl_total:,.2f}元
   
3. 如果M03"支付其他"不包含租金支出:
   - M03支付其他 = {m03_other:,.2f}元
   - 模板 = {tpl_total:,.2f}元
   - 差异 = {diff:,.2f}元
   - 差异率 = {diff/m03_other*100:.2f}%

4. 需要检查M03中租金支出的实际归类
""")

# 7. 查看租金支出在M03中的可能归类
print("\n六、租金支出明细")
print("-" * 80)
mask_zj = df["模板项目"].str.contains("租金支出", na=False)
zj_items = df[mask_zj & (df["收支类型"] == "expense")]
for _, row in zj_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:>12,.2f}")
total_zj = zj_items["金额（元）"].sum()
print(f"  租金支出合计: {total_zj:>12,.2f}元")

# 8. 检查M03勾稽
print("\n七、M03勾稽关系检查")
print("-" * 80)
m03_outflow = 632300.89
m03_goods = 221478.71
m03_labor = 228524.68
m03_tax = 124565.59
m03_other_m03 = 57731.91

print(f"M03 经营活动现金流出小计: {m03_outflow:>12,.2f}元")
print(f"  购买商品、接受劳务支付的现金: {m03_goods:>12,.2f}元")
print(f"  支付给职工及为职工支付的现金: {m03_labor:>12,.2f}元")
print(f"  支付的各项税费:               {m03_tax:>12,.2f}元")
print(f"  支付其他与经营活动有关的现金: {m03_other_m03:>12,.2f}元")
print(f"  小计:                         {m03_goods+m03_labor+m03_tax+m03_other_m03:>12,.2f}元")
print(f"  差异:                         {m03_outflow-(m03_goods+m03_labor+m03_tax+m03_other_m03):>12,.2f}元")
