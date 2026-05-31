# Donglin Audit Workpaper Agent

这是一个面向东林所底稿自动填写的 agent build。核心目标是把东林所的底稿模板、索引体系、审计流程、逐列填表规则、VBA 勾稽关系和证据要求结构化，让 agent 能在本地 workspace 中自动执行账套标准化、模板路由、底稿写入、规则校验、证据状态管理和人工确认工作流。

请先阅读：

- [方法论与结构说明](docs/donglin_agent_methodology.md)
- [评估指标](knowledge/donglin/v1/evaluation_metrics.json)
- [东林规则覆盖指标](knowledge/donglin/v1/donglin_rule_coverage_metrics.json)
- [Workflow Definition](agents/donglin/workflow_definition.json)

## What is included

- `donglin_agent/`：agent 执行代码。
  - `workpaper_writer.py`：底稿写入，含 Z9/汇总表填写、动态sheet生成、非账套材料数据写入。
  - `material_parser.py`：非账套材料解析器（工资表、银行对账单、固定资产、账龄表、增值税申报表）。
  - `evidence.py`：材料识别 + 自动调用 material_parser 提取结构化数据。
- `agents/donglin/`：workflow、schema、prompt、validation suite。
- `knowledge/donglin/v1/`：结构化东林知识和 evaluation specs。
  - `source_docs/`：原始知识文档（VBA勾稽关系、索引体系、逐列填表指南、材料需求与流程）。
- `tools/`：知识抽取、模板映射、golden evaluation、规则覆盖评价工具。
- `docs/`：方法论和交接说明。

## What is intentionally excluded

本发布包不包含：

- 客户原始账套或客户资料。
- 人工 golden workbook。
- 生成的底稿 workbook。
- 本地 SQLite 数据库。
- `.env`、API key、GitHub token、Kimi/OpenAI key。
- 历史客户报告和本地运行缓存。

## Quick start

```bash
python -m pip install -r requirements.txt

python -m donglin_agent.cli init-project \
  --project-id demo \
  --name "客户名称" \
  --accounting-standard "企业会计制度" \
  --period-start 2025-01-01 \
  --period-end 2025-12-31

# 账套（eCPA/Excel/CSV）
python -m donglin_agent.cli register-input --project-id demo --kind ledger --path /path/to/ledger.zip

# 其他客户材料（工资表、银行对账单、合同等）
python -m donglin_agent.cli register-input --project-id demo --kind customer_file --path /path/to/payroll.xlsx
python -m donglin_agent.cli register-input --project-id demo --kind customer_file --path /path/to/bank_statement.xlsx

# 底稿模板（运行时提供，无需提前固定）
export DONGLIN_TEMPLATE1_PATH=/path/to/东林操作系统_项目名称.xlsm

python -m donglin_agent.cli run --project-id demo
python -m donglin_agent.cli list-confirmations --project-id demo
```

Golden evaluation:

```bash
AGENT_WORKBOOK=/path/to/agent_filled.xlsm \
GOLDEN_WORKBOOK=/path/to/golden.xlsx \
GOLDEN_EVAL_OUT=/path/to/eval_out \
python tools/evaluate_golden_workpaper.py
```

## 填写覆盖范围

| 材料来源 | 自动填写的底稿 |
|---------|-------------|
| 账套（eCPA） | KM、A1-2、A6-2、A9-2、B6-2、B11-2、A1-4、A8-2、A10-2、A24-3/7、B1-3、B7/9/10-2、D1/2/5/7、**Z9**、**Z9.2** |
| 工资表 | D2-2、D3-2 |
| 银行对账单 | A1-4（期末余额补充） |
| 固定资产明细表 | A24-3、A24 |
| 账龄分析表 | A6-3、B6-3、A9-3、B11-3 |
| 增值税申报表 | B17-2、S1、S2 |
| 动态sheet | A6-4\|5-N、A9-6\|7-N、B6-4\|5-N、B11-4\|5-N（自动按对象数创建） |

## Current known gaps

- 客户电子账套包内 `.ecpa` 已解析，但 TXT、Excel、嵌套 zip 尚未全部纳入标准化。
- 部分 metrics 仍需要审计师人工 labels（如函证对象选择、抽样范围）。
- Z9 列位置基于模板扫描推断，如模板结构特殊需在 `workpaper_writer.py` 中调整 `_detect_z9_columns`。
- 非账套材料解析依赖文件名关键词识别，同一类型多份文件会合并汇总（如多月工资表）。
- 证据深度理解、人工判断和审计结论仍需要更细规则与 confirmation 闭环。

