# rules_shared — 共享分类规则消费副本（方案丙/核心库化，2026-10-01）

## 架构：单一权威源 + 项目私有层

```
权威源（唯一可手改）                消费副本（自动生成，禁止手改）
../费用分类汇总系统-v2.0/   --sync-->  本目录 classification_rules.json
classification_rules.json            （+ .sync_state.json 同步状态）
```

- 同步/漂移检查：`python ../sync_classification_rules.py [--check]`（照 `税金底稿/sync_tax_core.py` 模式）
- 共享规则变更流程：改 v2.0 权威源 → 跑同步 → 两仓各自 commit
- 本副本为什么存在：V1 是本地仓（永不推远端），v2.0 是公开仓；V1 通过 vendored 副本消费同一套规则，物理不合并、数据不泄露（见《现金流V1与v2.0合并重构分析_2026-10-01.md》）

## V1 项目私有层（不进共享文件）

以下为 V1 特有业务规则，保留在 V1 仓内自行维护：
- **模板行键口径**：`EXPENSE_CSV_ROW_MAP`（cashflow_autofill.py:383，"乙方（云泰方）\|租金/物业" 等模板回填行位）
- **私有规则条目**：工会划拨、待确认款项、茶马/园城等项目定制词（现分布于 `PRIMARY_RULES` 硬编码 :111 与 `分类规则列表.csv` 双 tier）
- **加载逻辑**：CSV 层 `load_rule_table`（:1267）；共享层 `load_shared_rules`（:1274，R-5 接线）

## 引擎接线状态（R-5，2026-10-01 已接线，默认关）

`cashflow_autofill.py` 已支持消费本副本，但作为**显式开关**接入，默认行为零变化：

- CLI：`python cashflow_autofill.py --shared-rules`；GUI：高级选项中的"接入共享规则库"复选框（默认不勾）。
- 开启时分类链为：排除规则 → 一级规则（PRIMARY_RULES）→ **共享规则 tier** → CSV 规则；
  关闭时与接入前逐字节等价（A/B 基线回归 311 笔零差异）。
- 转译层：`SHARED_TO_V1_CATEGORY_MAP`（cashflow_autofill.py，映射表顶部有草案声明）
  把 28 个共享类别裁决为 V1 行键——接线 21 类、不接线 7 类（经营收入/资金划拨/税金划拨/
  税金调整/押金类/计提确认类/折旧费用，理由见映射表尾注释），
  招商费用/销售费用/营业外支出 3 类为草案映射，标 `# 待用户裁决`。
- 加载：`load_shared_rules()`（保持 json 文档顺序即优先级；大小写不敏感匹配，
  仅本 tier 使用，一级规则保持敏感）。
- A/B 对拍：`python dev_ab_shared_rules.py`（样本为 数据源/+2026.05.28/ 真实流水，只读）；
  2026-10-01 结果：311 笔分类差异 0，2 笔命中来源由 CSV 规则提前为共享规则（结果不变），
  报告在 `output/AB对拍_共享规则接线_*.md`（含真实摘要，output/ 已 gitignore 不入库）。
- **默认开启前提**：A/B 差异点经用户签字确认，且映射表中"待用户裁决"项全部定案。
