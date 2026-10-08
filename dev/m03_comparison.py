import pandas as pd
import glob
from openpyxl import load_workbook

print("=" * 80)
print("M03现金流量表 vs 模板填报数据 详细对比分析")
print("=" * 80)

# M03 现金流量表数据（4月本月金额）- 从之前读取的数据
m03_data = {
    "销售商品、提供劳务收到的现金": 1306163.22,
    "收到其他与经营活动有关的现金": 14320.00,
    "经营活动现金流入小计": 1320483.22,
    "购买商品、接受劳务支付的现金": 221478.71,
    "支付给职工及为职工支付的现金": 228524.68,
    "支付的各项税费": 124565.59,
    "支付其他与经营活动有关的现金": 57731.91,
    "经营活动现金流出小计": 632300.89,
    "经营活动产生的现金流量净额": 688182.33,
    "支付其他与筹资活动有关的现金": 636420.07,
    "筹资活动现金流出小计": 636420.07,
    "筹资活动产生的现金流量净额": -636420.07,
    "五、现金及现金等价物净增加额": 51762.26,
    "加：期初现金及现金等价物余额": 3690788.83,
    "六、期末现金及现金等价物余额": 3742551.09,
}

print("\n【M03现金流量表 - 4月本月金额】")
print("-" * 80)
for item, amount in m03_data.items():
    print(f"  {item}: {amount:>15,.2f}元 = {amount/10000:>10.2f}万元")

# 模板填报数据
files = sorted(glob.glob(r"output\现金流量滚动预测_已填报_*.xlsx"))
latest = files[-1]
wb_tpl = load_workbook(latest, data_only=True)
ws_tpl = wb_tpl["2026年5-10月滚动预测"]

print("\n【模板填报数据 - 4月实际(N列)】")
print("-" * 80)
tpl_data = {}
for row in range(5, 29):
    project = ws_tpl.cell(row, 1).value or ws_tpl.cell(row, 2).value
    actual = ws_tpl.cell(row, 14).value  # N列=4月实际
    if project and actual is not None and actual != "":
        try:
            val = float(actual)
            if val != 0:
                proj_name = str(project).strip()
                print(f"  {proj_name}: {val:>15.2f}万元 = {val*10000:>15,.2f}元")
                tpl_data[proj_name] = val * 10000  # 转换为元
        except (ValueError, TypeError):
            pass

# 详细对比
print("\n" + "=" * 80)
print("M03行项目 vs 模板项目 映射关系与差异分析")
print("=" * 80)

# 经营活动现金流入
print("\n一、经营活动现金流入")
print("-" * 80)
m03_inflow = m03_data["经营活动现金流入小计"]
print(f"  M03 经营活动现金流入小计: {m03_inflow:>15,.2f}元")

tpl_income_items = {
    "乙方（云泰方）|租金/物业": tpl_data.get("乙方（云泰方）|租金/物业", 0),
    "联营收入": tpl_data.get("联营收入", 0),
}
tpl_income_total = sum(tpl_income_items.values())
print(f"  模板 租金/物业:           {tpl_income_items['乙方（云泰方）|租金/物业']:>15,.2f}元")
print(f"  模板 联营收入:            {tpl_income_items['联营收入']:>15,.2f}元")
print(f"  模板 收入合计:            {tpl_income_total:>15,.2f}元")
print(f"  差异:                     {m03_inflow - tpl_income_total:>15,.2f}元")
print(f"  说明: M03'销售商品、提供劳务收到的现金'=1,306,163.22元")
print(f"        M03'收到其他与经营活动有关的现金'=14,320.00元")
print(f"        模板'租金/物业'=134.12万(含租金+物业)")

# 经营活动现金流出
print("\n二、经营活动现金流出")
print("-" * 80)
m03_outflow = m03_data["经营活动现金流出小计"]
print(f"  M03 经营活动现金流出小计: {m03_outflow:>15,.2f}元")

# 购买商品、接受劳务支付的现金
m03_goods = m03_data["购买商品、接受劳务支付的现金"]
print(f"\n  M03 购买商品、接受劳务支付的现金: {m03_goods:>15,.2f}元")
print(f"  对应模板项目:")
tpl_expense_items = {
    "公共事业费": tpl_data.get("公共事业费", 0),
    "工程成本": tpl_data.get("工程成本", 0),
    "物业成本": tpl_data.get("物业成本", 0),
    "行政费用": tpl_data.get("行政费用", 0),
    "其他业务支出": tpl_data.get("其他业务支出", 0),
    "保证金支出": tpl_data.get("保证金支出", 0),
}
tpl_expense_total = sum(tpl_expense_items.values())
for name, val in tpl_expense_items.items():
    print(f"    {name}: {val:>15,.2f}元")
print(f"  模板 上述项目合计:        {tpl_expense_total:>15,.2f}元")
print(f"  差异:                     {m03_goods - tpl_expense_total:>15,.2f}元")

# 支付给职工
m03_labor = m03_data["支付给职工及为职工支付的现金"]
print(f"\n  M03 支付给职工及为职工支付的现金: {m03_labor:>15,.2f}元")
tpl_labor = tpl_data.get("人工成本", 0)
print(f"  模板 人工成本:              {tpl_labor:>15,.2f}元")
print(f"  差异:                       {m03_labor - tpl_labor:>15,.2f}元")
print(f"  差异原因: 模板人工成本包含外委服务费(164,481.52元)")
print(f"            M03将外委服务费归入'购买商品、接受劳务支付的现金'")

# 支付各项税费
m03_tax = m03_data["支付的各项税费"]
print(f"\n  M03 支付的各项税费:       {m03_tax:>15,.2f}元")
tpl_tax = tpl_data.get("税金支出", 0)
print(f"  模板 税金支出:            {tpl_tax:>15,.2f}元")
print(f"  差异:                     {m03_tax - tpl_tax:>15,.2f}元")

# 支付其他与经营活动有关的现金
m03_other = m03_data["支付其他与经营活动有关的现金"]
print(f"\n  M03 支付其他与经营活动有关的现金: {m03_other:>15,.2f}元")
print(f"  模板 其他业务支出:              {tpl_data.get('其他业务支出', 0):>15,.2f}元")
print(f"  模板 保证金支出:                {tpl_data.get('保证金支出', 0):>15,.2f}元")
print(f"  模板 行政费用:                  {tpl_data.get('行政费用', 0):>15,.2f}元")
tpl_other_total = tpl_data.get("其他业务支出", 0) + tpl_data.get("保证金支出", 0) + tpl_data.get("行政费用", 0)
print(f"  模板 上述项目合计:            {tpl_other_total:>15,.2f}元")
print(f"  差异:                         {m03_other - tpl_other_total:>15,.2f}元")

# 租金支出
print(f"\n  模板 租金支出:              {tpl_data.get('租金支出', 0):>15,.2f}元")
print(f"  说明: 租金支出在M03中可能归入'购买商品、接受劳务支付的现金'")

# 总额对比
print("\n" + "=" * 80)
print("总额勾稽校验")
print("=" * 80)
print(f"  M03 经营活动现金流出小计:     {m03_outflow:>15,.2f}元")
tpl_all_expense = sum(tpl_data.values())
print(f"  模板 所有支出项目合计:        {tpl_all_expense:>15,.2f}元")
print(f"  差异:                         {m03_outflow - tpl_all_expense:>15,.2f}元")

# 未分类流水
print("\n" + "=" * 80)
print("未分类流水检查")
print("=" * 80)
audit_files = sorted(glob.glob(r"output\现金流量滚动预测_计算取数复核_*.xlsx"))
df = pd.read_excel(audit_files[-1], sheet_name="计算取数明细")
for col in ["摘要", "对方科目名称", "凭证辅助摘要"]:
    if col in df.columns:
        df[col] = df[col].astype(str).fillna("")

mask_un = df["模板项目"].isna() | (df["模板项目"].astype(str) == "nan")
unclassified = df[mask_un & (df["收支类型"] == "expense")]
if len(unclassified) == 0:
    print("  ✅ 所有支出流水均已分类")
else:
    print(f"  ⚠️  仍有{len(unclassified)}条未分类支出:")
    for _, row in unclassified.iterrows():
        print(f"    {row['日期']} | {row['核算账簿']} | {row['凭证号']} | {row['摘要'][:50]} | {row['金额（元）']:,.2f}")

# 关键差异分析
print("\n" + "=" * 80)
print("关键差异分析")
print("=" * 80)
print(f"""
1. M03"购买商品、接受劳务支付的现金" = {m03_goods:,.2f}元
   模板项目合计 = {tpl_expense_total:,.2f}元
   差异 = {m03_goods - tpl_expense_total:,.2f}元
   
   可能原因:
   - 外委服务费(164,481.52元)在模板中归入"人工成本"，但M03归入"购买商品"
   - 租金支出(636,420.07元)在模板中单独列示，但M03可能归入"购买商品"

2. M03"支付给职工及为职工支付的现金" = {m03_labor:,.2f}元
   模板"人工成本" = {tpl_labor:,.2f}元
   差异 = {m03_labor - tpl_labor:,.2f}元
   
   原因: 模板人工成本包含外委服务费，M03不包含

3. M03"支付其他与经营活动有关的现金" = {m03_other:,.2f}元
   模板(其他业务支出+保证金支出+行政费用) = {tpl_other_total:,.2f}元
   差异 = {m03_other - tpl_other_total:,.2f}元
   
   原因: M03此行还包含其他未分类项目

4. M03"支付的各项税费" = {m03_tax:,.2f}元
   模板"税金支出" = {tpl_tax:,.2f}元
   差异 = {m03_tax - tpl_tax:,.2f}元
   
   原因: 需要检查是否有其他税费项目未归入模板
""")
