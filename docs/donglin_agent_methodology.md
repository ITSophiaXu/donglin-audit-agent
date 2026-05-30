# 东林底稿填写 Agent 方法论与结构说明

本文说明当前东林底稿填写 agent 的方法论、知识体系、执行架构、评估体系和后续人工标注需求，方便后来者在现有 build 上继续细化。

## 1. 项目目标

目标不是让大模型自由发挥填写底稿，而是把东林所沉淀的底稿模板、填表流程、审计规则、勾稽关系和证据要求结构化，使 agent 能在 sandbox workspace 中自动完成：

- 账套标准化：读取客户电子账套、科目余额表、序时账等，生成标准化 CSV。
- 模板路由：根据科目、东林索引体系和模板知识判断应填哪些 sheet。
- 单元格写入：根据 `template_cell_mapping.json` 精确到 sheet/cell/range 写入。
- 审计规则执行：执行试算平衡、明细表回勾、公式保护等校验。
- 证据状态管理：识别客户提供资料，形成 available/missing 等状态。
- 人工确认工作流：对高风险判断、审计结论、重要性水平、重分类等事项阻断并要求审计师确认。
- Golden evaluation：与人工完成底稿对比，持续跟踪质量。

## 2. 方法论

当前方法采用“知识先结构化，再让 agent 执行”的路线。

1. 先抽取东林知识  
   将审计流程、索引体系、逐列填表指南、VBA/勾稽关系、模板目录和可写区域抽取为 JSON。

2. 再拆分 agent 执行层  
   不把所有工作交给 LLM 一次性完成，而是拆成确定性的 Python workflow：
   `project_intake -> ledger_normalize -> template_route -> workpaper_fill -> calculation_check -> evidence_request -> incremental_update -> closing_review`

3. LLM/opencode 作为执行代理和复核代理  
   opencode 用于读取 workspace、知识库和上下文，做补充判断、复核和下一步建议；确定性账套解析、写 Excel、规则校验仍由本地代码完成。

4. 高风险字段默认不自动硬填  
   审计结论、重要性水平、重分类、风险判断、审计调整等字段，写入前进入 confirmation queue。

5. 所有质量判断用 metrics track  
   不是只看生成的 Excel，而是同时评价账套读取、模板路由、单元格写入、规则执行、证据状态、人工确认和 golden 接近度。

## 3. 目录结构

核心目录：

- `donglin_agent/`：agent 执行代码。
- `agents/donglin/`：workflow、schema、prompt、validation suite。
- `knowledge/donglin/v1/`：东林知识库和 evaluation spec。
- `tools/`：知识抽取、模板映射生成、规则覆盖评价、golden 对比评价脚本。
- `docs/`：方法论和交接文档。
- `workspaces/`：运行时项目 workspace，本地使用；发布时不应包含客户数据、数据库、底稿输出。

发布或开源时应排除：

- `.env*`
- API key/token
- `workspaces/*.sqlite3`
- 客户原始账套 zip
- 客户资料 zip
- 生成的完整底稿 workbook
- `Uploaded_Report/` 等历史客户报告
- `.venv/`、`__pycache__/`

## 4. 东林知识体系

当前知识库在 `knowledge/donglin/v1/`。

主要文件：

- `knowledge_manifest.json`：知识库入口，声明各类知识文件。
- `template_cell_mapping.json`：模板 sheet/cell/range 级映射，告诉 writer 写哪里、哪些区域保护。
- `evaluation_metrics.json`：agent 完整验收指标，目前 53 个。
- `donglin_rule_inventory.json`：东林规则覆盖评价的稳定分母。
- `donglin_rule_coverage_metrics.json`：东林知识抽取/结构化/执行覆盖指标。
- `supplemental_knowledge.json`：补充知识文件抽取结果，包括工作逻辑、索引体系、逐列指南、VBA 勾稽。

东林知识被分成几类：

- 审计流程知识：项目承接、账套标准化、底稿填列、复核、归档。
- 模板索引知识：A/B/C/D/X/Y/Z/S/G/H 等 sheet family。
- 单元格/区域知识：metadata cell、writable range、formula range、conclusion range。
- 勾稽/公式知识：明细表合计回勾审定表、Z9/Z6/ZK 类自检。
- 证据资料知识：银行、合同、税表、工资、工商、诉讼、关联方等资料要求。
- 人工确认知识：会计政策、重要性水平、抽凭策略、往来工商核查等确认点。

最新东林知识覆盖评价：

- `29 pass / 0 fail`
- 可写区域抽取覆盖率：`98.40%`
- 证据需求结构化覆盖率：`100%`
- workflow 步骤执行覆盖率：`100%`
- label 可用率：`100%`

注意：label 文件目前是 seed labels，仍需要审计师复核后才能作为严格人工标准。

## 5. Agent 架构

### 5.1 数据库

使用 SQLite，主要表：

- `projects`：项目基本信息。
- `artifacts`：输入/输出文件登记。
- `workflow_runs` / `workflow_steps`：执行过程留痕。
- `client_data_mappings`：客户数据字段到标准字段映射。
- `workpaper_tasks`：模板路由后生成的填表任务。
- `validation_results`：规则执行结果。
- `evidence_items`：证据资料状态。
- `confirmation_queue`：人工确认事项。
- `workpaper_write_log`：写入底稿的单元格日志。

### 5.2 主要模块

- `ledger.py`  
  读取 `.ecpa`、Excel、CSV、zip，生成 `normalized/trial_balance.csv` 和 `normalized/journal_entries.csv`。当前也生成 `ledger_source_inventory.json`，用于评价客户账套源文件读取完整度。

- `ecpa.py`  
  使用 `mdbtools` 读取 ECPA/Access 表，抽取 `KM`、`PZ`、`PZFL`、`ZZ`，构造序时账和科目余额表。

- `router.py`  
  根据标准化科目余额表和东林索引知识生成 `workpaper_tasks`。

- `workpaper_writer.py`  
  基于模板和 `template_cell_mapping.json` 写入新底稿 workbook；保护公式、合并单元格和高风险字段。

- `rules.py`  
  执行借贷平衡、期间平衡、明细表回勾、公式保护等校验。

- `evidence.py`  
  根据东林资料清单生成证据状态，并匹配客户提供资料。

- `confirmation.py`  
  管理人工确认队列、高风险字段阻断、确认回答和局部续跑日志。

- `workflow.py`  
  串联完整 agent workflow。

- `opencode_adapter.py`  
  生成 opencode task package，可选自动调用 opencode 复核。

## 6. Agent 执行逻辑

典型运行流程：

1. 初始化项目  
   登记客户名称、期间、准则、账套包、客户资料包。

2. `project_intake`  
   创建基础人工确认项，例如会计政策、重要性、抽凭、工商核查。

3. `ledger_normalize`  
   解析电子账套，输出标准化 trial balance 和 journal entries，并记录源文件读取完整度。

4. `template_route`  
   根据科目代码、科目名称和东林索引体系，生成应填 sheet 的任务。

5. `workpaper_fill`  
   复制模板生成新的底稿 workbook，把账套数据写入 KM、审定表、明细表、动态 sheet 等。

6. `calculation_check`  
   执行规则校验，结果写入 `validation_results` 和 summary log。

7. `evidence_request`  
   对客户资料包做文件级匹配，形成证据状态。

8. `incremental_update` / `closing_review`  
   生成 opencode review task，供后续自动复核或人工复核使用。

人工确认命令：

```bash
python -m donglin_agent.cli list-confirmations --project-id <project_id>
python -m donglin_agent.cli answer-confirmation --id <id> --answer "<answer>" --rerun-affected
```

可见确认报告：

- `outputs/reports/open_confirmations.md`
- `outputs/reports/open_confirmations.csv`

## 7. 评估体系

完整评估 spec 在 `knowledge/donglin/v1/evaluation_metrics.json`，当前 53 个指标。

指标分组：

1. 账套标准化  
   账套解析成功率、客户电子账套源文件读取完整度、期间识别、科目标准化、叶子科目、借贷方向、试算平衡、数据血缘。

2. 模板路由  
   应填模板、不应填模板误触、动态 sheet、模板版本、科目到 sheet、路由可解释。

3. 单元格/区域填写  
   唯一写入、合法区域、落在 golden 非空区、公式保护、合并单元格安全、必填字段、单元格血缘。

4. 审计规则执行  
   勾稽覆盖、勾稽通过、公式一致、重要性/风险、异常识别、结论解释。

5. 证据状态管理  
   客户资料识别、证据到科目关联、使用记录、缺失证据、证据状态、证据血缘。

6. 人工确认工作流  
   确认项召回、低价值确认、结构化率、确认后续跑、决策留痕、未确认阻断。

7. Golden 接近度  
   sheet 数量、重点 sheet、非空单元格召回/精确、金额一致、重点金额差异、文本一致、KM 匹配、动态对象、差异解释。

另有东林知识覆盖评价：

- `tools/evaluate_donglin_rule_coverage.py`
- 评价知识是否被抽取、结构化、执行落地。

Golden 对比评价：

- `tools/evaluate_golden_workpaper.py`
- 输入 agent workbook 和人工 golden workbook。
- 输出 `evaluation_metrics.json/md`、sheet diff、cell diff、write log vs golden。

## 8. 最新无锡斑目评估结果

项目：无锡斑目信息技术有限公司  
期间：2015-2016 用户指定；附件实际读取到 2016-2025 的电子账套，未发现 2015 账套文件。  
准则：企业会计制度  
Golden：人工完成底稿 `东林操作系统_无锡斑目信息技术有限公司.xlsx`

最新总评估：

- `22 pass / 6 fail / 21 needs_labels / 4 not_available`
- sheet 数量：agent `457`，golden `457`
- 写入单元格：`3612`
- 高风险写入阻断：`1088`
- 规则校验：`6` 项执行，`0` 失败

关键通过项：

- 写入唯一单元格占比：`100%`
- 写入落在 golden 非空区域比例：`87.79%`
- 公式保护率：`100%`
- 合并单元格安全率：`100%`
- 非空单元格召回率：`87.41%`
- 非空单元格精确率：`97.21%`
- 数字单元格准确率：`96.31%`
- 重大数字准确率：`98.31%`
- KM 主要字段匹配率：`92.01%`

未通过项：

- 客户电子账套源文件读取完整度：`43.48%`，即 `10/23` 个可作为账套来源的非空文件进入标准化。
- 计算公式一致率：`74.39%`
- 金额字段数值一致率：`74.39%`
- 数字单元格召回率：`65.77%`
- 重点科目金额差异率：`19.83%`
- 文本字段一致率：`68.10%`

客户数据读取完整度说明：

- 已解析：2016-2025 共 10 个 `.ecpa` 文件。
- 标准化输出：序时账 `23,039` 行，科目余额表 `1,261` 行。
- 未纳入：2024 TXT 导出、2025 Excel 导出、2025 嵌套 zip 中的 TXT。
- 这说明 agent 已读取主 `.ecpa` 数据，但还没有完全采用附件电子账套包中的所有可用账套来源。

## 9. 需要进一步人工标注的数据

当前 `needs_labels` 的指标需要人工标准或复核标签，否则无法严肃判断。

### 9.1 账套标准化标签

需要文件：

- `period_golden_labels.json`
- `account_mapping_golden.json`

应标注：

- 每个源文件对应年度、月份、期初/期末口径。
- 原始科目到标准科目/东林模板科目的映射。
- 汇总科目和叶子科目的判断。
- 借贷方向/余额方向规则。

### 9.2 模板路由标签

需要文件：

- `route_golden_labels.json`
- `template_version_labels.json`

应标注：

- 每个科目应该路由到哪些 sheet。
- 哪些 sheet 不应该生成或不应该写入。
- 动态 sheet 的对象清单和数量。
- 模板版本选择规则。

### 9.3 必填字段标签

需要文件：

- `required_fields_by_sheet.json`

应标注：

- 每个 sheet 的必填字段。
- 可空字段。
- 公式字段。
- 需要人工判断字段。
- 不应写入字段。

### 9.4 审计规则标签

需要文件：

- `audit_rule_golden_labels.json`

应标注：

- 重要性水平计算规则。
- 风险判断规则。
- 异常波动、负数、重分类的识别标准。
- 审计结论是否可接受。
- 哪些规则失败可以解释，哪些必须阻断。

### 9.5 证据标签

需要文件：

- `evidence_golden_labels.json`

应标注：

- 客户资料文件分类。
- 文件与科目/底稿/程序的关联。
- 证据状态：used、available、insufficient、missing、rejected。
- 证据是否充分。
- 证据页码、表名、单元格、来源路径。

### 9.6 人工确认标签

需要文件：

- `confirmation_golden_labels.json`

应标注：

- 哪些事项必须问审计师。
- 哪些事项属于低价值打扰。
- 高风险字段未确认时是否必须阻断。
- 审计师回答后应重跑哪些 sheet/rule。

### 9.7 Dynamic Sheet 标签

需要文件：

- `dynamic_sheet_object_labels.json`

应标注：

- 函证对象。
- 替代测试对象。
- 抽凭对象。
- 动态复制 sheet 的数量和命名规则。

## 10. 当前最值得继续细化的方向

优先级从高到低：

1. 完成客户电子账套源文件读取完整度  
   支持同一个 zip 内 `.ecpa`、Excel、TXT、嵌套 zip 同时解析，并记录文件级血缘。

2. 建立账套血缘  
   每个标准化金额追溯到原始文件、表、行、字段。

3. 把 seed labels 变成审计师确认 labels  
   否则许多指标只能是 `needs_labels`。

4. 深化 TXT/Excel 账套解析  
   特别是 `JZPZ.TXT`、`KMYE.TXT`、`KJKM.TXT`、`凭证_2025.xlsx`、`总余额表_2025.xlsx`。

5. 提升数字召回和重点金额一致率  
   当前已填数字准确率高，但还有大量 golden 数字未填。

6. 提升文本字段一致率  
   人工说明、审计结论、检查过程、复核记录需要更细的规则和人工确认。

7. 完成合法区域评价  
   将 `AI填列说明` 的写入坐标与 `template_cell_mapping.json` 的 writable/protected region 做自动比对。

8. 完成确认后续跑验证  
   用真实审计师回答测试 `answer-confirmation --rerun-affected`。

## 11. 推荐交接方式

建议后来者先看：

1. `docs/donglin_agent_methodology.md`
2. `knowledge/donglin/v1/evaluation_metrics.json`
3. `knowledge/donglin/v1/template_cell_mapping.json`
4. `donglin_agent/workflow.py`
5. `donglin_agent/ledger.py`
6. `donglin_agent/workpaper_writer.py`
7. `tools/evaluate_golden_workpaper.py`

然后用一个新客户项目做最小闭环：

```bash
python -m donglin_agent.cli init-project --project-id demo --name "客户名称" --accounting-standard "企业会计制度" --period-start 2025-01-01 --period-end 2025-12-31
python -m donglin_agent.cli register-input --project-id demo --kind ledger --path /path/to/ledger.zip
python -m donglin_agent.cli register-input --project-id demo --kind customer_file --path /path/to/customer_files.zip
python -m donglin_agent.cli run --project-id demo
python -m donglin_agent.cli list-confirmations --project-id demo
```

如果有人工 golden workbook，再运行：

```bash
AGENT_WORKBOOK=/path/to/agent_filled.xlsm \
GOLDEN_WORKBOOK=/path/to/golden.xlsx \
GOLDEN_EVAL_OUT=/path/to/eval_out \
python tools/evaluate_golden_workpaper.py
```

