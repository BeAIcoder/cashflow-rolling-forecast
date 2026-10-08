import pandas as pd
import glob

print("=" * 80)
print("检查诚意金/意向金/预缴租金退款的实际归类")
print("=" * 80)

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 1. 查找包含"诚意金"、"意向金"、"预缴租金"的流水
print("\n一、包含'诚意金'、'意向金'、'预缴租金'的流水")
print("-" * 80)
mask_yj = df["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
yj_items = df[mask_yj & (df["收支类型"] == "expense")]

for _, row in yj_items.iterrows():
    print(f"  {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:50]}")
    print(f"    金额: {row['金额（元）']:>12,.2f} | 模板项目: {row['模板项目']} | 命中规则: {row['命中规则']}")
    print()

total_yj = yj_items["金额（元）"].sum()
print(f"  合计: {total_yj:>12,.2f}元")

# 2. 检查这些流水是否都正确归入了"其他业务支出"
print("\n二、归类正确性检查")
print("-" * 80)
correct = yj_items[yj_items["模板项目"] == "其他业务支出"]
incorrect = yj_items[yj_items["模板项目"] != "其他业务支出"]

print(f"  正确归入'其他业务支出': {len(correct)}笔, {correct['金额（元）'].sum():>12,.2f}元")
print(f"  错误归类: {len(incorrect)}笔, {incorrect['金额（元）'].sum():>12,.2f}元")

if len(incorrect) > 0:
    print("\n  错误归类明细:")
    for _, row in incorrect.iterrows():
        print(f"    {row['日期']} | {row['摘要'][:40]} | {row['金额（元）']:>10,.2f} | 当前归类: {row['模板项目']}")

# 3. 查看行政费用中是否还包含这些项目
print("\n三、行政费用中包含'诚意金'、'意向金'、'预缴租金'的流水")
print("-" * 80)
mask_xz_yj = (
    df["模板项目"].str.contains("行政费用", na=False) &
    df["摘要"].str.contains("诚意金|意向金|预缴租金", na=False)
)
xz_yj_items = df[mask_xz_yj & (df["收支类型"] == "expense")]

if len(xz_yj_items) > 0:
    print(f"  发现{len(xz_yj_items)}笔错误归类的流水:")
    for _, row in xz_yj_items.iterrows():
        print(f"    {row['日期']} | {row['核算账簿'][:20]} | {row['凭证号']} | {row['摘要'][:50]}")
        print(f"      金额: {row['金额（元）']:>12,.2f} | 模板项目: {row['模板项目']} | 命中规则: {row['命中规则']}")
        print()
else:
    print("  ✅ 未发现错误归类")

# 4. 查看当前规则
print("\n四、当前分类规则检查")
print("-" * 80)
rules_df = pd.read_csv("分类规则列表.csv", encoding="utf-8-sig")
print("  人工成本相关规则:")
print(rules_df[(rules_df["category_name"] == "人工成本") & (rules_df["rule_value"].str.contains("工会", na=False))].to_string(index=False))
print("\n  其他业务支出相关规则:")
print(rules_df[(rules_df["category_name"] == "其他业务支出") & (rules_df["rule_value"].str.contains("诚意金|意向金|预缴租金", na=False))].to_string(index=False))

# 5. 查看PRIMARY_RULES中的规则
print("\n五、PRIMARY_RULES规则检查（代码中）")
print("-" * 80)
print("  需要检查cashflow_autofill.py中的PRIMARY_RULES是否包含:")
print("  - 人工成本: ['工资', '薪酬', '社保', '公积金', '福利', '补偿金', '餐费', '工会费', '工会经费']")
print("  - 其他业务支出: ['诚意金', '意向金', '预缴租金', ...]")
