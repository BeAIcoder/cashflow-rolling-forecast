---
name: "high-agency-parallel"
description: "高自主性多Agent并行执行框架，支持现金流预测表的大型任务并行拆分、自主执行、自动验证。Invoke when handling large-scale financial data processing, multi-ledger classification, or batch template filling tasks."
---

# High-Agency Parallel Architecture for Cashflow Automation

## 核心架构
### 1. high-agency-lite 执行内核
- 核心原则：主动推进任务、不传递不确定性、坚持到完全验证完成
- 能力模型：集成代码搜索、文件操作、命令执行、Excel处理、多工具调用等完整开发能力
- 工作流：自动目标识别→自主执行→自动验证→交付结果

### 2. 多Agent并行调度层
- 分配策略：高优先级账簿优先、有依赖任务按顺序执行、无依赖任务完全并行
- 最大并行度：支持最多10个Agent同时独立处理不同账簿或月份数据
- 协作规则：每个Agent独立完成分类、独立做验证、不重复劳动，共享规则文件自动协调

## 适用场景
- 多账簿并行分类：同时处理茶马花街、金阶、园城等多个项目的银行流水
- 多期数据回填：并行回填多个月份的现金流量滚动预测模板
- 大规模规则验证：并行验证分类规则列表.csv中所有规则的命中准确性
- 差异分析并行：同时生成多份差异预警报告和人工复核清单

## 执行规范
1. 数据安全优先：任何Agent执行写入操作前必须先备份原始Excel文件
2. 规则一致性：所有Agent共享同一套分类规则列表.csv，确保口径统一
3. 结果合并：并行任务完成后，主Agent负责汇总所有子Agent的输出结果
4. 异常隔离：单个Agent失败不影响其他Agent继续执行，失败信息统一汇总
