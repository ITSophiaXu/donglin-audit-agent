from __future__ import annotations

import csv
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "outputs" / "audit_workpaper_kb"
SHEET_CATALOG = OUT_DIR / "template_sheet_catalog.json"
DOC_CATALOG = OUT_DIR / "document_template_catalog.json"


TYPES = {
    "A_calculation_reconciliation": "A 计算/勾稽/测算类",
    "B_copy_aggregation": "B 搬运/归集/明细类",
    "C_procedure_evidence_judgment": "C 程序/证据/判断类",
    "D_system_mapping": "D 系统配置/索引映射类",
}


def clean(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, list):
        return " ".join(clean(x) for x in v)
    if isinstance(v, dict):
        return " ".join(clean(x) for x in v.values())
    return re.sub(r"\s+", " ", str(v))


def rec_text(rec: dict[str, Any]) -> str:
    return " ".join(
        [
            clean(rec.get("source")),
            clean(rec.get("sheet")),
            clean(rec.get("titles")),
            clean(rec.get("headers")),
            clean(rec.get("sample_rows")),
            clean(rec.get("labels")),
            clean(rec.get("excerpt")),
        ]
    )


def has_formula(rec: dict[str, Any], text: str) -> bool:
    if rec.get("sample_formula_cells", 0):
        return True
    formula_tokens = ["=SUM", "=IF", "=VLOOKUP", "=ROUND", "=首页", "='", "=+", "=C", "=B", "SUMIF", "COUNTIF"]
    return any(tok in text for tok in formula_tokens)


def classify(rec: dict[str, Any], is_doc: bool = False) -> tuple[str, list[str]]:
    text = rec_text(rec)
    source = clean(rec.get("source"))
    sheet = clean(rec.get("sheet"))
    reasons: list[str] = []

    system_keys = ["账号管理", "UPDATE", "KM", "索引", "目录", "首页", "表单", "使用说明", "缓存", "配置", "映射"]
    if not is_doc and (sheet in {"账号管理", "UPDATE", "KM", "首页", "表单"} or any(k == sheet or k in source for k in system_keys)):
        reasons.append("系统配置、索引或科目映射")
        return "D_system_mapping", reasons

    procedure_keys = [
        "审计目标",
        "选择程序",
        "实施程序",
        "程序表",
        "检查表",
        "抽凭",
        "替代测试",
        "函证",
        "询证函",
        "审计报告",
        "业务约定",
        "约定书",
        "管理层声明",
        "声明书",
        "复核记录",
        "独立性",
        "沟通",
        "审计结论",
        "审计说明",
        "风险评估",
        "控制",
    ]
    if any(k in text for k in procedure_keys):
        reasons.append("审计程序、证据、函证、报告或判断文本")
        return "C_procedure_evidence_judgment", reasons

    calculation_keys = [
        "审定表",
        "试算平衡",
        "调整分录",
        "审计调整",
        "重分类",
        "勾稽",
        "测算",
        "计算",
        "折旧",
        "摊销",
        "账龄",
        "坏账",
        "余额调节",
        "重要性",
        "资产负债表",
        "利润表",
        "现金流量表",
        "所有者权益",
        "财务指标",
        "变动幅度",
        "变动比例",
        "毛利",
        "周转",
        "利息",
        "所得税",
        "增值税",
        "纳税调整",
        "申报表",
        "附注",
        "报表分析",
    ]
    if has_formula(rec, text) or any(k in text for k in calculation_keys):
        reasons.append("含公式/测算/审定/报表勾稽/调整逻辑")
        return "A_calculation_reconciliation", reasons

    copy_keys = [
        "明细表",
        "清单",
        "基础信息",
        "基本情况",
        "名单",
        "余额",
        "本期发生",
        "期初",
        "期末",
        "客户",
        "供应商",
        "资产名称",
        "项目名称",
        "银行账号",
        "合同编号",
    ]
    if any(k in text for k in copy_keys):
        reasons.append("主要是从账套/客户资料归集明细或搬运字段")
        return "B_copy_aggregation", reasons

    reasons.append("未命中强规则，按搬运/归集类暂归")
    return "B_copy_aggregation", reasons


def pct(n: int, d: int) -> str:
    if d == 0:
        return "0.0%"
    return f"{n / d * 100:.1f}%"


def main() -> None:
    sheets = json.loads(SHEET_CATALOG.read_text(encoding="utf-8"))
    docs = json.loads(DOC_CATALOG.read_text(encoding="utf-8")) if DOC_CATALOG.exists() else []

    records = []
    for rec in sheets:
        typ, reasons = classify(rec, is_doc=False)
        records.append(
            {
                "kind": "sheet",
                "source": rec.get("source", ""),
                "sheet": rec.get("sheet", ""),
                "type": typ,
                "type_label": TYPES[typ],
                "reason": "; ".join(reasons),
            }
        )
    for rec in docs:
        typ, reasons = classify(rec, is_doc=True)
        records.append(
            {
                "kind": "document",
                "source": rec.get("path", ""),
                "sheet": "",
                "type": typ,
                "type_label": TYPES[typ],
                "reason": "; ".join(reasons),
            }
        )

    sheet_records = [r for r in records if r["kind"] == "sheet"]
    all_counter = Counter(r["type"] for r in records)
    sheet_counter = Counter(r["type"] for r in sheet_records)

    by_file: dict[str, set[str]] = defaultdict(set)
    for r in records:
        by_file[r["source"]].add(r["type"])
    primary_file_counter: Counter[str] = Counter()
    priority = ["A_calculation_reconciliation", "C_procedure_evidence_judgment", "B_copy_aggregation", "D_system_mapping"]
    for types in by_file.values():
        for p in priority:
            if p in types:
                primary_file_counter[p] += 1
                break

    out_json = {
        "method_note": "启发式分类。统计单位以 sheet 为主；文档模板按文档计。A/C/B/D 优先级用于文件级主类统计。",
        "type_definitions": TYPES,
        "sheet_total": len(sheet_records),
        "document_total": len(docs),
        "record_total": len(records),
        "sheet_counts": {TYPES[k]: {"count": v, "pct": pct(v, len(sheet_records))} for k, v in sheet_counter.items()},
        "all_record_counts": {TYPES[k]: {"count": v, "pct": pct(v, len(records))} for k, v in all_counter.items()},
        "file_primary_counts": {TYPES[k]: {"count": v, "pct": pct(v, len(by_file))} for k, v in primary_file_counter.items()},
        "classified_records": records,
    }
    (OUT_DIR / "audit_template_type_analysis.json").write_text(json.dumps(out_json, ensure_ascii=False, indent=2), encoding="utf-8")

    with (OUT_DIR / "audit_template_type_analysis.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["kind", "source", "sheet", "type_label", "reason"])
        writer.writeheader()
        for r in records:
            writer.writerow({k: r[k] for k in ["kind", "source", "sheet", "type_label", "reason"]})

    lines = [
        "# 东林所审计流程与底稿模板类型分析",
        "",
        "## 1. 分类口径",
        "",
        "| 类型 | 含义 | Agent执行重点 |",
        "|---|---|---|",
        "| A 计算/勾稽/测算类 | 审定表、调整表、试算平衡表、报表、税表、折旧/利息/账龄/坏账等测算表 | 需要公式、勾稽、重算、差异解释、校验日志 |",
        "| B 搬运/归集/明细类 | 从账套或客户资料搬运、汇总、分组形成明细清单 | 需要字段映射、数据清洗、汇总口径、来源追溯 |",
        "| C 程序/证据/判断类 | 审计程序表、检查表、抽凭、替代测试、函证、报告、声明、复核记录 | 需要证据清单、程序选择、文本生成、人工确认 |",
        "| D 系统配置/索引映射类 | 首页、目录、索引、KM科目映射、账号管理、UPDATE/宏逻辑 | 需要作为执行基础设施，不直接当作业务底稿填报 |",
        "",
        "## 2. 初步占比",
        "",
        f"统计单位：sheet 为主，共 {len(sheet_records)} 条；另有文档模板 {len(docs)} 个。该分类是启发式规则，适合做架构判断，后续做 cell-level mapping 时应再细分。",
        "",
        "### Sheet 口径",
        "",
        "| 类型 | 数量 | 占比 |",
        "|---|---:|---:|",
    ]
    for typ in ["A_calculation_reconciliation", "B_copy_aggregation", "C_procedure_evidence_judgment", "D_system_mapping"]:
        lines.append(f"| {TYPES[typ]} | {sheet_counter.get(typ, 0)} | {pct(sheet_counter.get(typ, 0), len(sheet_records))} |")
    lines.extend(
        [
            "",
            "### 文件主类口径",
            "",
            "| 类型 | 文件数 | 占比 |",
            "|---|---:|---:|",
        ]
    )
    for typ in ["A_calculation_reconciliation", "B_copy_aggregation", "C_procedure_evidence_judgment", "D_system_mapping"]:
        lines.append(f"| {TYPES[typ]} | {primary_file_counter.get(typ, 0)} | {pct(primary_file_counter.get(typ, 0), len(by_file))} |")
    lines.extend(
        [
            "",
            "## 3. 对你的知识假设的修正",
            "",
            "你的假设基本正确，但我建议把知识体系拆成 6 类，而不是 4 类：",
            "",
            "| 知识层 | 对应你的假设 | 内容 | 典型来源 |",
            "|---|---|---|---|",
            "| K1 审计流程与判断规则 | a 公有审计规则 + 东林所特定审计规则 | 阶段、七大循环、资料清单、重要性、抽凭策略、人工确认点 | 流程文档、审计准则、东林所经验 |",
            "| K2 计算/勾稽规则 | b 勾稽规则或计算公式 | 审定数、调整分录、坏账、折旧、利息、税费、账龄、报表勾稽 | 模板公式、VBA、审计规则 |",
            "| K3 底稿模板语义映射 | c 表单理解/表映射 | 每张底稿的用途、索引、字段、可写区、公式区、结论区 | 模板1/模板2 sheet catalog |",
            "| K4 客户数据语义映射 | d 客户数据表单理解/映射关系 | 客户科目余额表、序时账、辅助核算、固定资产表、银行对账单等标准化 | 客户资料、账套解析器 |",
            "| K5 证据与资料状态规则 | 对 a/c/d 的补充 | 函证、抽凭、OCR、补充材料、资料缺口、证据充分性 | 函证模板、替代测试表、资料清单 |",
            "| K6 执行状态与变更控制 | 必须新增 | 哪些已自动填、哪些人工确认、增量材料如何更新、不覆盖已确认底稿 | agent workflow、日志规范 |",
            "",
            "## 4. Agent/Skill 应该拆成的工作流",
            "",
            "1. `project_intake`：读取项目信息、会计制度、期间、模板类型。",
            "2. `ledger_normalize`：把客户账套转成标准科目余额表、序时账定表、辅助核算明细。",
            "3. `template_route`：用科目和模板索引定位要填写的底稿。",
            "4. `workpaper_fill`：按字段映射写入审定表、明细表、分月表。",
            "5. `calculation_check`：执行勾稽、测算和差异解释。",
            "6. `evidence_request`：生成资料清单、函证、抽凭建议、替代测试。",
            "7. `incremental_update`：收到补充材料后只更新受影响底稿。",
            "8. `closing_review`：汇总调整分录、未更正错报、审定报表、质量复核。",
            "",
            "## 5. 下一步最重要的结构化产物",
            "",
            "| 产物 | 解决的问题 |",
            "|---|---|",
            "| `template_cell_mapping.json` | 每个底稿 sheet 的可写区域、公式区、表头行、数据起始行、结论区 |",
            "| `client_data_schema.json` | 客户资料统一格式，避免每次重新理解客户表 |",
            "| `audit_rule_library.json` | 审计规则、东林所规则、计算公式、阈值、人工确认点 |",
            "| `workflow_state_schema.json` | agent 执行状态、材料状态、底稿状态、人工复核状态 |",
            "| `validation_suite.json` | 勾稽检查、合计检查、借贷平衡、报表一致性、公式保护 |",
        ]
    )
    (OUT_DIR / "东林所审计流程与模板类型分析.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(json.dumps({"sheet_total": len(sheet_records), "document_total": len(docs), "sheet_counts": out_json["sheet_counts"], "analysis_md": str(OUT_DIR / "东林所审计流程与模板类型分析.md")}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
