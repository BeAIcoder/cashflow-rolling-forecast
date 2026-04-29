import pandas as pd
import glob

# 读取复核工作簿
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

# 查找2083元的流水
mask = df["金额（元）"].astype(float).between(2082, 2084)
items = df[mask]

print("=" * 80)
print("2,083元费用详情")
print("=" * 80)

for _, row in items.iterrows():
    print(f"\n日期: {row['日期']}")
    print(f"核算账簿: {row['核算账簿']}")
    print(f"凭证号: {row['凭证号']}")
    print(f"摘要: {row['摘要']}")
    print(f"对方科目名称: {row.get('对方科目名称', 'N/A')}")
    print(f"对方科目编码: {row.get('对方科目编码', 'N/A')}")
    print(f"金额: {row['金额（元）']:,.2f}元")
    print(f"收支类型: {row['收支类型']}")
    print(f"模板项目: {row['模板项目']}")
    print(f"分类名称: {row.get('分类名称', 'N/A')}")
    print(f"命中规则: {row.get('命中规则', 'N/A')}")
    print(f"凭证辅助摘要: {row.get('凭证辅助摘要', 'N/A')}")
    print(f"账簿归属: {row.get('账簿归属', 'N/A')}")
    print(f"\n所有可用列: {list(row.index)}")
