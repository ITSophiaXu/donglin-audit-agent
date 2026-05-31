from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

from .db import AgentDB, now
from .knowledge import KnowledgeBase
from .material_parser import parse_material
from .workspace import project_workspace


MATERIALS_BY_CYCLE = {
    "cash_bank": ["已开立银行结算账户清单", "各银行12月银行对账单", "银行余额调节表", "银行询证函回函"],
    "long_term_assets": ["固定资产明细表及折旧计算表", "本期新增/处置固定资产清单", "在建工程台账", "无形资产明细表", "租赁合同"],
    "sales_collection": ["前十大客户销售合同", "应收账款账龄分析表", "期后回款资料", "关联方清单及关联交易明细"],
    "purchase_payment": ["前十大供应商采购合同", "应付账款账龄分析表", "增值税申报表及企业所得税申报表"],
    "payroll_hr": ["工资表", "社保公积金缴纳明细", "员工花名册", "竞业限制及离职补偿协议"],
    "financing_investment": ["借款合同及担保合同", "投资合同", "银行询证函回函", "营业执照副本", "公司章程", "董事会或股东会决议", "重大诉讼仲裁资料", "政府补助文件"],
    "inventory_cost": ["存货盘点表", "存货库龄分析表", "成本计算表"],
}

EVIDENCE_KEYWORDS = {
    "已开立银行结算账户清单": ["账户清单", "开户", "银行账户"],
    "各银行12月银行对账单": ["对账单", "12月份", "12月"],
    "银行余额调节表": ["余额调节"],
    "银行询证函回函": ["询证函", "函证", "回函"],
    "固定资产明细表及折旧计算表": ["固定资产", "折旧"],
    "本期新增/处置固定资产清单": ["固定资产", "新增", "处置"],
    "在建工程台账": ["在建工程"],
    "无形资产明细表": ["无形资产"],
    "前十大客户销售合同": ["客户合同", "销售合同"],
    "应收账款账龄分析表": ["应收", "账龄"],
    "期后回款资料": ["期后", "回款"],
    "前十大供应商采购合同": ["供应商合同", "采购合同", "与供应商合同"],
    "应付账款账龄分析表": ["应付", "账龄"],
    "工资表": ["工资", "薪金"],
    "社保公积金缴纳明细": ["社保", "公积金", "权益单"],
    "员工花名册": ["花名册", "员工"],
    "借款合同及担保合同": ["借款合同", "担保合同"],
    "投资合同": ["理财", "信托", "投资合同", "认购确认书"],
    "存货盘点表": ["存货盘点", "库存"],
    "存货库龄分析表": ["库龄"],
    "成本计算表": ["成本计算", "成本"],
    "租赁合同": ["租赁合同", "租赁"],
    "关联方清单及关联交易明细": ["关联方", "关联交易"],
    "增值税申报表及企业所得税申报表": ["增值税", "所得税", "纳税申报", "申报表"],
    "竞业限制及离职补偿协议": ["竞业", "离职补偿", "补偿协议"],
    "营业执照副本": ["营业执照", "执照"],
    "公司章程": ["公司章程", "章程"],
    "董事会或股东会决议": ["董事会", "股东会", "决议"],
    "重大诉讼仲裁资料": ["诉讼", "仲裁", "判决", "和解"],
    "政府补助文件": ["政府补助", "补助"],
}


def build_evidence_state(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    created = 0
    matched = 0
    base = project_workspace(project_id)
    available_files = collect_input_files(base)
    existing = db.query("SELECT evidence_type, cycle_key FROM evidence_items WHERE project_id=?", [project_id])
    seen = {(row["cycle_key"], row["evidence_type"]) for row in existing}
    for cycle in kb.cycles():
        cycle_key = cycle["id"]
        for material in MATERIALS_BY_CYCLE.get(cycle_key, []):
            matches = match_evidence_files(material, available_files)
            status = "available" if matches else "missing"
            metadata = {"cycle_name": cycle["name"], "matched_files": [str(path) for path in matches[:20]]}
            if (cycle_key, material) in seen:
                if matches:
                    db.execute(
                        """
                        UPDATE evidence_items
                        SET status=?, metadata_json=?, updated_at=?
                        WHERE project_id=? AND cycle_key=? AND evidence_type=?
                        """,
                        [status, json.dumps(metadata, ensure_ascii=False), now(), project_id, cycle_key, material],
                    )
                    matched += 1
                continue
            db.insert(
                "evidence_items",
                {
                    "project_id": project_id,
                    "cycle_key": cycle_key,
                    "evidence_type": material,
                    "description": f"{cycle['name']}所需资料：{material}",
                    "status": status,
                    "metadata_json": metadata,
                    "created_at": now(),
                    "updated_at": now(),
                },
            )
            created += 1
            if matches:
                matched += 1
    summary = {"created_evidence_items": created, "matched_evidence_items": matched, "available_input_files": len(available_files)}
    (base / "logs" / "evidence_state_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    # Parse structured data out of non-ledger materials and save to normalized/
    parsed_count = _parse_and_save_materials(base, available_files)
    summary["parsed_material_count"] = parsed_count

    return summary


def collect_input_files(base: Path) -> list[Path]:
    roots = [base / "inputs"]
    files: list[Path] = []
    for root in roots:
        if not root.exists():
            continue
        for path in root.rglob("*"):
            if not path.is_file():
                continue
            files.append(path)
            if path.suffix.lower() == ".zip":
                files.extend(zip_members(path))
    return files


def zip_members(path: Path) -> list[Path]:
    members: list[Path] = []
    try:
        with zipfile.ZipFile(path) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                members.append(Path(f"{path.name}::{info.filename}"))
    except zipfile.BadZipFile:
        return []
    return members


def match_evidence_files(material: str, files: list[Path]) -> list[Path]:
    keywords = EVIDENCE_KEYWORDS.get(material, [material])
    matches: list[Path] = []
    for path in files:
        text = path.as_posix()
        if any(keyword in text for keyword in keywords):
            matches.append(path)
    return matches


def seed_required_confirmations(db: AgentDB, project_id: str) -> dict[str, Any]:
    questions = [
        (
            "会计政策",
            "请确认被审计单位适用的会计制度：企业会计准则/小企业会计准则/企业会计制度/民间非营利组织会计制度。",
            1,
            {"affected_scope": {"sheets": ["首页", "X5", "Y1", "Z9", "ZK3.1", "ZK3.2"], "rules": ["ledger_normalize", "template_route", "calculation_check"]}},
        ),
        (
            "重要性水平",
            "请确认整体重要性、实际执行重要性、明显微小错报临界值，或确认由AI建议后再复核。",
            1,
            {"affected_scope": {"sheets": ["Y3", "Y3.2", "Y3.3", "Z8"], "rules": ["materiality", "calculation_check"]}},
        ),
        (
            "抽凭策略",
            "请确认抽凭是否在科目余额表和序时账标准化后立即启动。",
            2,
            {"affected_scope": {"sheets": ["A6-4|5", "A9-6|7", "B6-4|5", "B11-4|5"], "rules": ["vouching"]}},
        ),
        (
            "往来工商核查",
            "请确认是否启用天眼查/企查查等外部工具查询往来单位工商信息和关联关系。",
            2,
            {"affected_scope": {"sheets": ["A6-99", "A6-2", "A9-2", "B6-2", "B11-2"], "rules": ["counterparty_check", "reclassification"]}},
        ),
    ]
    existing = db.query("SELECT topic, question FROM confirmation_queue WHERE project_id=?", [project_id])
    seen = {(row["topic"], row["question"]) for row in existing}
    created = 0
    for topic, question, priority, metadata in questions:
        if (topic, question) in seen:
            continue
        db.insert(
            "confirmation_queue",
            {
                "project_id": project_id,
                "topic": topic,
                "question": question,
                "priority": priority,
                "metadata_json": metadata,
                "created_at": now(),
                "updated_at": now(),
            },
        )
        created += 1
    return {"created_confirmations": created}


def _parse_and_save_materials(base: Path, files: list[Path]) -> int:
    """Parse non-ledger materials and save extracted data to normalized/materials/.

    For each parseable file, runs the appropriate material_parser and writes
    a JSON file under normalized/materials/{kind}/{stem}.json. The workpaper_writer
    can then read these to fill additional sheets (D2-2 payroll, A1-5 bank, etc.).

    Returns the number of files successfully parsed.
    """
    out_dir = base / "normalized" / "materials"
    out_dir.mkdir(parents=True, exist_ok=True)
    parsed = 0

    # Only process real files in inputs/ (skip zip member pseudo-paths)
    real_files = [f for f in files if "::" not in str(f) and f.suffix.lower() in
                  {".xlsx", ".xlsm", ".xls", ".csv"}]

    for path in real_files:
        try:
            result = parse_material(path)
        except Exception:
            continue
        if result is None:
            continue
        kind = result.get("kind", "unknown")
        kind_dir = out_dir / kind
        kind_dir.mkdir(parents=True, exist_ok=True)
        out_path = kind_dir / f"{path.stem}.json"
        out_path.write_text(
            json.dumps(result, ensure_ascii=False, indent=2, default=str),
            encoding="utf-8",
        )
        parsed += 1

    # Write index file listing all parsed materials
    index: list[dict[str, Any]] = []
    for json_file in sorted(out_dir.rglob("*.json")):
        if json_file.name == "materials_index.json":
            continue
        try:
            data = json.loads(json_file.read_text(encoding="utf-8"))
            index.append({
                "path": str(json_file.relative_to(base)),
                "kind": data.get("kind"),
                "source_file": data.get("source_file"),
            })
        except Exception:
            pass
    (out_dir / "materials_index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    return parsed
