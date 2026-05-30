# Donglin Audit Workpaper Agent

这是一个面向东林所底稿自动填写的 agent build。核心目标是把东林所的底稿模板、索引体系、审计流程、逐列填表规则、VBA 勾稽关系和证据要求结构化，让 agent 能在本地 workspace 中自动执行账套标准化、模板路由、底稿写入、规则校验、证据状态管理和人工确认工作流。

请先阅读：

- [方法论与结构说明](docs/donglin_agent_methodology.md)
- [评估指标](knowledge/donglin/v1/evaluation_metrics.json)
- [东林规则覆盖指标](knowledge/donglin/v1/donglin_rule_coverage_metrics.json)
- [Workflow Definition](agents/donglin/workflow_definition.json)

## What is included

- `donglin_agent/`：agent 执行代码。
- `agents/donglin/`：workflow、schema、prompt、validation suite。
- `knowledge/donglin/v1/`：结构化东林知识和 evaluation specs。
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

python -m donglin_agent.cli register-input --project-id demo --kind ledger --path /path/to/ledger.zip
python -m donglin_agent.cli register-input --project-id demo --kind customer_file --path /path/to/customer_files.zip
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

## Current known gaps

- 客户电子账套包内 `.ecpa` 已解析，但 TXT、Excel、嵌套 zip 尚未全部纳入标准化。
- 部分 metrics 仍需要审计师人工 labels。
- 金额字段数值一致率、数字召回率、重点科目金额差异率和文本字段一致率仍需提升。
- 证据深度理解、人工判断和审计结论仍需要更细规则与 confirmation 闭环。

