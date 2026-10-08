import pandas as pd
import glob

print("=" * 80)
print("M03'支付其他与经营活动有关的现金' 57,731.91元组成分析")
print("=" * 80)

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# M03勾稽关系
m03_outflow = 632300.89
m03_goods = 221478.71
m03_labor = 228524.68
m03_tax = 124565.59
m03_other = 57731.91

print(f"""
M03 经营活动现金流出小计: {m03_outflow:>12,.2f}元
  购买商品、接受劳务支付的现金: {m03_goods:>12,.2f}元
  支付给职工及为职工支付的现金: {m03_labor:>12,.2f}元
  支付的各项税费:               {m03_tax:>12,.2f}元
  支付其他与经营活动有关的现金: {m03_other:>12,.2f}元
  小计:                         {m03_goods+m03_labor+m03_tax+m03_other:>12,.2f}元
""")

# 模板各项目汇总
print("\n一、模板各项目汇总")
print("-" * 80)
summary = df[df["模板项目"].notna() & (df["模板项目"].astype(str) != "nan") & (df["收支类型"] == "expense")].groupby("模板项目")["金额（元）"].sum()
for item, val in summary.sort_values(ascending=False).items():
    print(f"  {item}: {val:>12,.2f}元")
total_all = summary.sum()
print(f"  合计: {total_all:>12,.2f}元")

# 分析M03"支付其他"的可能组成
print("\n二、M03'支付其他' 57,731.91元 可能组成")
print("-" * 80)

# 从模板中筛选可能归入M03"支付其他"的项目
# 根据会计准则，"支付其他"通常包括：
# 1. 管理费用（行政费用）
# 2. 保证金/押金
# 3. 手续费
# 4. 诚意金/意向金退款
# 5. 其他经营性支出

# 1. 行政费用
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
total_xz = xz_items["金额（元）"].sum()
print(f"\n1. 行政费用: {total_xz:>12,.2f}元 ({len(xz_items)}笔)")
for _, row in xz_items.iterrows():
    print(f"   {row['日期']} | {row['核算账簿'][:15]} | {row['凭证号']} | {row['摘要'][:35]} | {row['金额（元）']:>10,.2f}")

# 2. 保证金支出
mask_bz = df["模板项目"].str.contains("保证金支出", na=False)
bz_items = df[mask_bz & (df["收支类型"] == "expense")]
total_bz = bz_items["金额（元）"].sum()
print(f"\n2. 保证金支出: {total_bz:>12,.2f}元 ({len(bz_items)}笔)")
for _, row in bz_items.iterrows():
    print(f"   {row['日期']} | {row['核算账簿'][:15]} | {row['凭证号']} | {row['摘要'][:35]} | {row['金额（元）']:>10,.2f}")

# 3. 其他业务支出
mask_qt = df["模板项目"].str.contains("其他业务支出", na=False)
qt_items = df[mask_qt & (df["收支类型"] == "expense")]
total_qt = qt_items["金额（元）"].sum()
print(f"\n3. 其他业务支出: {total_qt:>12,.2f}元 ({len(qt_items)}笔)")
for _, row in qt_items.iterrows():
    print(f"   {row['日期']} | {row['核算账簿'][:15]} | {row['凭证号']} | {row['摘要'][:35]} | {row['金额（元）']:>10,.2f}")

# 4. 租金支出（可能在M03中归入"支付其他"）
mask_zj = df["模板项目"].str.contains("租金支出", na=False)
zj_items = df[mask_zj & (df["收支类型"] == "expense")]
total_zj = zj_items["金额（元）"].sum()
print(f"\n4. 租金支出: {total_zj:>12,.2f}元 ({len(zj_items)}笔)")
for _, row in zj_items.iterrows():
    print(f"   {row['日期']} | {row['核算账簿'][:15]} | {row['凭证号']} | {row['摘要'][:35]} | {row['金额（元）']:>10,.2f}")

# 计算
tpl_other = total_xz + total_bz + total_qt
print(f"\n" + "=" * 80)
print("差异分析")
print("=" * 80)
print(f"""
模板(行政费用+保证金支出+其他业务支出) = {tpl_other:>12,.2f}元
M03 支付其他 = {m03_other:>12,.2f}元
差异 = {m03_other - tpl_other:>12,.2f}元

如果M03"支付其他"包含租金支出:
  M03支付其他(不含租金) = {m03_other} - {total_zj} = {m03_other-total_zj:>12,.2f}元
  与模板差异 = {m03_other-total_zj} - {tpl_other} = {m03_other-total_zj-tpl_other:>12,.2f}元

如果M03"支付其他"不包含租金支出:
  M03支付其他 = {m03_other:>12,.2f}元
  模板 = {tpl_other:>12,.2f}元
  差异 = {m03_other - tpl_other:>12,.2f}元
  差异率 = {(m03_other - tpl_other)/m03_other*100:.2f}%
""")

# 逐笔列出所有可能归入M03"支付其他"的项目
print("\n三、逐笔明细（行政费用+保证金支出+其他业务支出）")
print("-" * 80)
mask_all = (
    df["模板项目"].str.contains("行政费用", na=False) |
    df["模板项目"].str.contains("保证金支出", na=False) |
    df["模板项目"].str.contains("其他业务支出", na=False)
)
all_items = df[mask_all & (df["收支类型"] == "expense")].sort_values("金额（元）", ascending=False)

print(f"{'序号':>4} {'日期':<12} {'账簿':<18} {'凭证号':<8} {'摘要':<35} {'金额':>12} {'模板项目':<15}")
print("-" * 100)
for idx, (_, row) in enumerate(all_items.iterrows(), 1):
    print(f"{idx:>4} {str(row['日期'])[:10]:<12} {str(row['核算账簿'])[:16]:<18} {str(row['凭证号'])[:8]:<8} {str(row['摘要'])[:33]:<35} {row['金额（元）']:>12,.2f} {str(row['模板项目'])[:13]:<15}")

print("-" * 100)
print(f"{'合计':>84} {tpl_other:>12,.2f}")
print(f"{'M03支付其他':>84} {m03_other:>12,.2f}")
print(f"{'差异':>84} {m03_other-tpl_other:>12,.2f}")
