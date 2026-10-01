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
- **模板行键口径**：`EXPENSE_CSV_ROW_MAP`（cashflow_autofill.py:382，"乙方（云泰方）\|租金/物业" 等模板回填行位）
- **私有规则条目**：工会划拨、待确认款项、茶马/园城等项目定制词（现分布于 `PRIMARY_RULES` 硬编码 :110-351 与 `分类规则列表.csv` 双 tier）
- **加载逻辑**：`load_rule_table`（:1178）

## 后续任务（未完成，需 A/B 验证）

**引擎接线**：将 `cashflow_autofill.py` 的 PRIMARY_RULES/CSV 双 tier 分类改为消费本副本共享 json（叠加私有层）。未执行原因：V1 无功能测试套件（仅有 py_compile 冒烟），分类行为变化无法自动验证，直接热切换有正确性风险。执行前须先建立分类结果 A/B 快照比对（同一批银行流水样本改前改后输出一致才可上线）。
