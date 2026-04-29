import pandas as pd
import glob

audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 查找2083元的流水
mask = df["金额（元）"].astype(float).between(2082, 2084)
items = df[mask]

print("=" * 80)
print("2,083元费用验证（删除付款申请规则后）")
print("=" * 80)

for _, row in items.iterrows():
    print(f"\n日期: {row['日期']}")
    print(f"摘要: {row['摘要']}")
    print(f"金额: {row['金额（元）']:,.2f}元")
    print(f"模板项目: {row['模板项目']}")
    print(f"命中规则: {row['命中规则']}")

# 检查是否还有被"付款申请"命中的
print("\n" + "=" * 80)
print("检查是否还有被'付款申请'规则命中的流水")
print("=" * 80)
mask_rule = df["命中规则"].str.contains("付款申请", na=False)
rule_items = df[mask_rule]
if len(rule_items) == 0:
    print("  ✅ 无被'付款申请'规则命中的流水")
else:
    print(f"  ⚠️  仍有{len(rule_items)}笔被'付款申请'规则命中:")
    for _, row in rule_items.iterrows():
        print(f"    {row['日期']} | {row['摘要'][:40]} | {row['金额（元）']:>10,.2f} | {row['模板项目']}")

# 检查行政费用汇总
print("\n" + "=" * 80)
print("行政费用汇总")
print("=" * 80)
mask_xz = df["模板项目"].str.contains("行政费用", na=False)
xz_items = df[mask_xz & (df["收支类型"] == "expense")]
print(f"  行政费用合计: {xz_items['金额（元）'].sum():,.2f}元 ({len(xz_items)}笔)")
