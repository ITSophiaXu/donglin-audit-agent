from __future__ import annotations

import io
import json
import re
import sys
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

sys.path.insert(0, "/private/tmp/audit_kb_py")

import openpyxl
from openpyxl.utils import get_column_letter
import xlrd


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "outputs" / "audit_workpaper_kb"
KNOWLEDGE_DIR = ROOT / "knowledge" / "donglin" / "v1"

TEMPLATE1 = Path("templates/东林操作系统_项目名称.xlsm")
TEMPLATE2_ZIP = Path("templates/童中国_2026年质量检查整理底稿.zip")


FIELD_SYNONYMS: dict[str, list[str]] = {
    "sequence_no": ["序号", "行次", "编号"],
    "account_code": ["科目代码", "科目编码", "原科目码"],
    "account_name": ["科目名称", "会计科目", "科目", "项目", "项目名称"],
    "counterparty_name": ["往来单位", "往来单位名称", "客户", "客户名称", "供应商", "供应商名称", "单位名称", "对方单位", "被投资单位", "银行名称", "开户银行", "开户银行及账号", "资产名称"],
    "business_reason": ["往来事由", "摘要", "摘要内容", "调整内容", "备注", "说明"],
    "opening_balance": ["期初余额", "期初金额", "年初余额", "期初数", "上期审定数", "年初数"],
    "current_debit": ["本期借方", "借方发生", "借方金额", "借方累计", "本期累计发生借方"],
    "current_credit": ["本期贷方", "贷方发生", "贷方金额", "贷方累计", "本期累计发生贷方"],
    "ending_balance": ["期末余额", "期末未审数", "本期未审数", "期末数", "账面余额"],
    "unaudited_amount": ["未审数", "未审金额", "客户确认的报表数", "本期未审数核对", "期末未审数核对"],
    "audit_adjustment_debit": ["审计调整借方", "审计借方调整", "账项调整借方", "借项金额"],
    "audit_adjustment_credit": ["审计调整贷方", "审计贷方调整", "账项调整贷方", "贷项金额"],
    "audit_adjustment": ["审计调整", "账项调整", "调整数", "调整金额"],
    "reclassification": ["重分类调整", "重 分 类 调 整", "重分类"],
    "audited_amount": ["审定数", "本期审定数", "期末审定数", "审 定 数", "审核确认额"],
    "index_no": ["索引号", "索引"],
    "aging_within_1y": ["1年以下", "1年以内"],
    "aging_1_2y": ["1--2年", "1-2年", "1－2年"],
    "aging_2_3y": ["2--3年", "2-3年", "2－3年"],
    "aging_over_3y": ["3年以上", "3年及以上"],
    "voucher_month": ["月"],
    "voucher_day": ["日"],
    "voucher_no": ["凭证号", "凭证号数", "凭证字号"],
    "amount": ["金额", "发生额"],
    "proportion": ["比例", "结构比", "变动比例", "占比"],
    "variance": ["变动额", "差异", "差异金额"],
    "checked_mark": ["√", "是否一致", "是否相符", "异常否"],
    "conclusion": ["审计结论", "审计说明", "审计意见"],
}


META_LABELS: dict[str, list[str]] = {
    "client_name": ["被审计单位", "被审单位名称", "客户名称", "编制单位", "纳税人名称"],
    "period": ["会计期间", "项目基准日", "截止日", "纳税年度", "税款所属期"],
    "prepared_by": ["编制人", "编 制"],
    "reviewed_by": ["复核人", "复 核"],
    "prepared_date": ["编制日期", "日 期"],
    "reviewed_date": ["复核日期"],
    "index_no": ["索 引", "索引号"],
    "currency_unit": ["单位：", "金额单位"],
}


FOOTER_KEYS = [
    "审计说明",
    "审计结论",
    "编制人员",
    "编制说明",
    "复核说明",
    "合计",
    "小计",
    "注：",
    "说明：",
    "测试金额占",
]

PROCEDURE_KEYS = ["审计目标", "选择程序", "实施程序", "检查表", "程序表", "替代测试", "抽凭", "函证"]


def clean(v: Any) -> str:
    if v is None:
        return ""
    text = str(v).strip()
    text = re.sub(r"\s+", " ", text)
    return text


def decode_zip_name(name: str, utf8: bool) -> str:
    if utf8:
        return name
    for enc in ("gb18030", "gbk", "big5"):
        try:
            return name.encode("cp437").decode(enc)
        except UnicodeError:
            continue
    return name


def a1(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def range_a1(start_row: int, start_col: int, end_row: int, end_col: int) -> str:
    return f"{a1(start_row, start_col)}:{a1(end_row, end_col)}"


def match_semantic(text: str, dictionary: dict[str, list[str]]) -> str | None:
    compact = text.replace(" ", "")
    best: tuple[int, str] | None = None
    for field, aliases in dictionary.items():
        for alias in aliases:
            alias_compact = alias.replace(" ", "")
            if len(alias_compact) <= 2:
                matched = compact == alias_compact
            else:
                matched = alias_compact in compact
            if matched:
                score = len(alias_compact)
                if not best or score > best[0]:
                    best = (score, field)
    return best[1] if best else None


def infer_workpaper_type(source: str, sheet: str, text: str) -> str:
    hay = f"{source} {sheet} {text}"
    sheet_compact = sheet.replace(" ", "")
    source_name = Path(source).name
    if sheet_compact in {"首页", "目录", "索引", "索引_KJ", "索引_SW", "账号管理", "KM", "UPDATE", "表单", "使用说明"}:
        return "system_mapping"
    if source_name in {"目录.xls", "目录.xlsx"} or "使用说明" in sheet_compact:
        return "system_mapping"
    if "审定表" in hay:
        return "audit_schedule"
    if "明细表" in hay and "分月" in hay:
        return "monthly_detail_schedule"
    if "明细表" in hay:
        return "detail_schedule"
    if "账龄" in hay:
        return "aging_schedule"
    if "调整分录" in hay or "试算平衡" in hay:
        return "adjustment_trial_balance"
    if any(k in hay for k in PROCEDURE_KEYS):
        return "procedure_evidence"
    if any(k in hay for k in ["资产负债表", "利润表", "现金流量表", "所有者权益"]):
        return "financial_statement"
    if any(k in hay for k in ["折旧", "摊销", "利息测算", "纳税调整", "所得税", "增值税"]):
        return "calculation_schedule"
    return "unknown_schedule"


def classify_cell_role(text: str, is_formula: bool = False) -> str:
    if is_formula:
        return "formula"
    if any(k in text for k in FOOTER_KEYS):
        return "footer_or_conclusion"
    if match_semantic(text, META_LABELS):
        return "metadata_label"
    if match_semantic(text, FIELD_SYNONYMS):
        return "field_header"
    return "content"


def row_values_from_matrix(matrix: list[list[dict[str, Any]]], row_idx: int) -> list[str]:
    if row_idx < 1 or row_idx > len(matrix):
        return []
    return [cell["value"] for cell in matrix[row_idx - 1]]


def row_text(matrix: list[list[dict[str, Any]]], row_idx: int) -> str:
    return " ".join(v for v in row_values_from_matrix(matrix, row_idx) if v)


def nonempty_count(values: list[str]) -> int:
    return sum(1 for value in values if value)


def detect_header_rows(matrix: list[list[dict[str, Any]]]) -> list[dict[str, Any]]:
    candidates = []
    max_scan = min(len(matrix), 100)
    for row_idx in range(1, max_scan + 1):
        values = row_values_from_matrix(matrix, row_idx)
        fields = []
        for col_idx, value in enumerate(values, start=1):
            field = match_semantic(value, FIELD_SYNONYMS)
            if field:
                fields.append({"field": field, "column": col_idx, "header": value})
        text = row_text(matrix, row_idx)
        compact_text = text.replace(" ", "")
        metadata_like = any(k in compact_text for k in ["项目：", "项目:", "项目基准日", "日期：", "日期:", "索引：", "索引:", "编制：", "复核："])
        score = len(fields)
        if "审定表" in text or "明细表" in text:
            score += 1
        if metadata_like and len(fields) < 4:
            continue
        if nonempty_count(values) <= 3 and row_idx <= 8 and score < 3:
            continue
        if score >= 3 or (score >= 2 and nonempty_count(values) >= 4):
            candidates.append(
                {
                    "row": row_idx,
                    "score": score,
                    "fields": dedupe_fields(fields),
                    "raw_values": [v for v in values if v][:30],
                }
            )
    candidates.sort(key=lambda x: (-x["score"], x["row"]))
    return sorted(candidates[:6], key=lambda x: x["row"])


def dedupe_fields(fields: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen: set[tuple[str, int]] = set()
    result = []
    for item in fields:
        key = (item["field"], item["column"])
        if key not in seen:
            result.append(item)
            seen.add(key)
    return result


def detect_data_region(matrix: list[list[dict[str, Any]]], header: dict[str, Any]) -> dict[str, Any] | None:
    header_row = int(header["row"])
    if not header.get("fields"):
        return None
    columns = [int(f["column"]) for f in header["fields"]]
    start_col = max(1, min(columns))
    end_col = min(max(len(matrix[0]) if matrix else 1, max(columns)), max(columns) + 8)
    start_row = header_row + 1
    end_row = start_row
    for row_idx in range(start_row, len(matrix) + 1):
        text = row_text(matrix, row_idx)
        values = row_values_from_matrix(matrix, row_idx)
        if row_idx > start_row and any(k in text for k in FOOTER_KEYS):
            break
        if row_idx > start_row + 2 and nonempty_count(values[start_col - 1 : end_col]) == 0:
            break
        end_row = row_idx
    if end_row < start_row:
        return None
    return {
        "name": "main_table",
        "header_row": header_row,
        "range": range_a1(start_row, start_col, end_row, end_col),
        "start_row": start_row,
        "end_row": end_row,
        "start_col": start_col,
        "end_col": end_col,
        "field_columns": [
            {
                "field": f["field"],
                "header": f["header"],
                "column": get_column_letter(int(f["column"])),
                "column_index": int(f["column"]),
                "write_range": range_a1(start_row, int(f["column"]), end_row, int(f["column"])),
            }
            for f in header["fields"]
        ],
    }


def detect_metadata(matrix: list[list[dict[str, Any]]]) -> list[dict[str, Any]]:
    results = []
    max_rows = min(len(matrix), 40)
    for row_idx in range(1, max_rows + 1):
        row = matrix[row_idx - 1]
        for col_idx, cell in enumerate(row, start=1):
            value = cell["value"]
            field = match_semantic(value, META_LABELS)
            if not field:
                continue
            target_col = find_adjacent_target(row, col_idx)
            results.append(
                {
                    "field": field,
                    "label_cell": a1(row_idx, col_idx),
                    "label": value,
                    "target_cell": a1(row_idx, target_col) if target_col else None,
                    "target_current_value": row[target_col - 1]["value"] if target_col else None,
                    "confidence": 0.7 if target_col else 0.45,
                }
            )
    return dedupe_metadata(results)


def find_adjacent_target(row: list[dict[str, Any]], col_idx: int) -> int | None:
    for next_col in range(col_idx + 1, min(len(row), col_idx + 4) + 1):
        value = row[next_col - 1]["value"]
        if value and not match_semantic(value, META_LABELS):
            return next_col
    if col_idx + 1 <= len(row):
        return col_idx + 1
    return None


def dedupe_metadata(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen: set[tuple[str, str]] = set()
    result = []
    for item in items:
        key = (item["field"], item["label_cell"])
        if key not in seen:
            result.append(item)
            seen.add(key)
    return result


def collect_formula_cells(matrix: list[list[dict[str, Any]]]) -> set[tuple[int, int]]:
    return {(cell["row"], cell["col"]) for row in matrix for cell in row if cell["is_formula"]}


def detect_formula_ranges(matrix: list[list[dict[str, Any]]]) -> list[dict[str, Any]]:
    formula_cells = []
    for row in matrix:
        for cell in row:
            if cell["is_formula"]:
                formula_cells.append((cell["row"], cell["col"]))
    return compress_cells_to_ranges(formula_cells, "formula")


def compress_cells_to_ranges(cells: list[tuple[int, int]], role: str) -> list[dict[str, Any]]:
    by_col: dict[int, list[int]] = defaultdict(list)
    for row, col in cells:
        by_col[col].append(row)
    ranges = []
    for col, rows in by_col.items():
        rows = sorted(set(rows))
        if not rows:
            continue
        start = prev = rows[0]
        for row in rows[1:]:
            if row == prev + 1:
                prev = row
                continue
            ranges.append({"role": role, "range": range_a1(start, col, prev, col), "cell_count": prev - start + 1})
            start = prev = row
        ranges.append({"role": role, "range": range_a1(start, col, prev, col), "cell_count": prev - start + 1})
    ranges.sort(key=lambda r: (r["range"].split(":")[0]))
    return ranges[:80]


def detect_conclusion_ranges(matrix: list[list[dict[str, Any]]]) -> list[dict[str, Any]]:
    results = []
    max_col = len(matrix[0]) if matrix else 1
    for row_idx in range(1, len(matrix) + 1):
        text = row_text(matrix, row_idx)
        if any(k in text for k in ["审计说明", "审计结论", "审计意见", "编制说明"]):
            end_row = min(len(matrix), row_idx + 3)
            results.append({"role": "conclusion_or_narrative", "range": range_a1(row_idx, 1, end_row, min(max_col, 12)), "label": text[:120]})
    return results[:12]


def derive_writable_ranges(data_regions: list[dict[str, Any]], formula_cells: set[tuple[int, int]], workpaper_type: str) -> list[dict[str, Any]]:
    writable = []
    formula_heavy_fields = {"audited_amount", "variance", "proportion"}
    default_writable_fields = {
        "counterparty_name",
        "business_reason",
        "opening_balance",
        "current_debit",
        "current_credit",
        "ending_balance",
        "unaudited_amount",
        "audit_adjustment",
        "audit_adjustment_debit",
        "audit_adjustment_credit",
        "reclassification",
        "aging_within_1y",
        "aging_1_2y",
        "aging_2_3y",
        "aging_over_3y",
        "voucher_month",
        "voucher_day",
        "voucher_no",
        "amount",
        "checked_mark",
        "business_reason",
    }
    for region in data_regions:
        for col in region.get("field_columns", []):
            field = col["field"]
            column_index = int(col["column_index"])
            start_row = int(region["start_row"])
            end_row = int(region["end_row"])
            cell_count = max(1, end_row - start_row + 1)
            overlap = sum(1 for row_idx in range(start_row, end_row + 1) if (row_idx, column_index) in formula_cells)
            formula_ratio = overlap / cell_count
            if formula_ratio >= 0.5:
                confidence = 0.85
                action = "formula_protected_no_write"
            elif field in formula_heavy_fields and workpaper_type not in {"detail_schedule", "aging_schedule"}:
                confidence = 0.35
                action = "review_before_write"
            elif field in default_writable_fields:
                confidence = 0.75
                action = "write_allowed"
            else:
                confidence = 0.55
                action = "write_if_source_available"
            writable.append(
                {
                    "field": field,
                    "range": col["write_range"],
                    "header": col["header"],
                    "action": action,
                    "confidence": confidence,
                    "formula_overlap_count": overlap,
                    "formula_overlap_ratio": round(formula_ratio, 3),
                    "reason": "Derived from detected table header; protect formulas during actual write.",
                }
            )
    return writable


def sheet_mapping_from_matrix(source: str, file_type: str, sheet: str, matrix: list[list[dict[str, Any]]], merged_ranges: list[str] | None = None) -> dict[str, Any]:
    text = " ".join(row_text(matrix, idx) for idx in range(1, min(len(matrix), 20) + 1))
    workpaper_type = infer_workpaper_type(source, sheet, text)
    header_rows = detect_header_rows(matrix)
    data_regions = [region for header in header_rows if (region := detect_data_region(matrix, header))]
    formula_cells = collect_formula_cells(matrix)
    formula_ranges = detect_formula_ranges(matrix)
    mapping = {
        "template_source": source,
        "file_type": file_type,
        "sheet": sheet,
        "workpaper_type": workpaper_type,
        "dimensions": {"max_row": len(matrix), "max_column": len(matrix[0]) if matrix else 0},
        "metadata_cells": detect_metadata(matrix),
        "header_rows": header_rows,
        "data_regions": data_regions,
        "writable_ranges": derive_writable_ranges(data_regions, formula_cells, workpaper_type),
        "formula_ranges": formula_ranges,
        "conclusion_ranges": detect_conclusion_ranges(matrix),
        "merged_ranges": merged_ranges or [],
        "confidence": score_mapping_confidence(header_rows, data_regions, formula_ranges, workpaper_type),
        "notes": [],
    }
    if not mapping["writable_ranges"] and workpaper_type != "system_mapping":
        mapping["notes"].append("No writable range confidently detected; requires manual cell mapping review.")
    return mapping


def score_mapping_confidence(header_rows: list[dict[str, Any]], data_regions: list[dict[str, Any]], formula_ranges: list[dict[str, Any]], workpaper_type: str) -> float:
    score = 0.2
    if header_rows:
        score += 0.25
    if data_regions:
        score += 0.3
    if formula_ranges:
        score += 0.1
    if workpaper_type != "unknown_schedule":
        score += 0.1
    return round(min(score, 0.9), 2)


def openpyxl_matrix(ws: Any) -> tuple[list[list[dict[str, Any]]], list[str]]:
    max_row = min(ws.max_row or 0, 300)
    max_col = min(ws.max_column or 0, 60)
    matrix = []
    for row_idx in range(1, max_row + 1):
        row = []
        for col_idx in range(1, max_col + 1):
            value = ws.cell(row_idx, col_idx).value
            text = clean(value)
            row.append({"row": row_idx, "col": col_idx, "value": text, "is_formula": isinstance(value, str) and value.startswith("=")})
        matrix.append(row)
    merged = [str(rng) for rng in getattr(ws, "merged_cells", []).ranges] if hasattr(ws, "merged_cells") else []
    return matrix, merged


def xlrd_matrix(sh: Any) -> list[list[dict[str, Any]]]:
    max_row = min(sh.nrows, 300)
    max_col = min(sh.ncols, 60)
    matrix = []
    for r in range(max_row):
        row = []
        for c in range(max_col):
            value = sh.cell_value(r, c)
            row.append({"row": r + 1, "col": c + 1, "value": clean(value), "is_formula": False})
        matrix.append(row)
    return matrix


def inspect_template1() -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(TEMPLATE1, read_only=False, data_only=False, keep_links=False)
    mappings = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        matrix, merged = openpyxl_matrix(ws)
        mappings.append(sheet_mapping_from_matrix("模板1_东林操作系统_项目名称.xlsm", "xlsm", sheet_name, matrix, merged))
    wb.close()
    return mappings


def inspect_template2() -> list[dict[str, Any]]:
    mappings = []
    with zipfile.ZipFile(TEMPLATE2_ZIP) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            decoded = decode_zip_name(info.filename, bool(info.flag_bits & 0x800))
            ext = Path(decoded).suffix.lower()
            if ext not in {".xls", ".xlsx", ".xlsm"}:
                continue
            data = zf.read(info)
            try:
                if ext == ".xls":
                    book = xlrd.open_workbook(file_contents=data, formatting_info=False, on_demand=True)
                    for sheet_name in book.sheet_names():
                        sh = book.sheet_by_name(sheet_name)
                        mappings.append(sheet_mapping_from_matrix(decoded, "xls", sheet_name, xlrd_matrix(sh), []))
                        book.unload_sheet(sheet_name)
                else:
                    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=False, data_only=False, keep_links=False)
                    for sheet_name in wb.sheetnames:
                        ws = wb[sheet_name]
                        matrix, merged = openpyxl_matrix(ws)
                        mappings.append(sheet_mapping_from_matrix(decoded, ext.lstrip("."), sheet_name, matrix, merged))
                    wb.close()
            except Exception as exc:
                mappings.append(
                    {
                        "template_source": decoded,
                        "file_type": ext.lstrip("."),
                        "sheet": None,
                        "workpaper_type": "parse_error",
                        "dimensions": {},
                        "metadata_cells": [],
                        "header_rows": [],
                        "data_regions": [],
                        "writable_ranges": [],
                        "formula_ranges": [],
                        "conclusion_ranges": [],
                        "merged_ranges": [],
                        "confidence": 0,
                        "notes": [f"Parse error: {exc}"],
                    }
                )
    return mappings


def build_summary(mappings: list[dict[str, Any]]) -> dict[str, Any]:
    by_type: dict[str, int] = defaultdict(int)
    confidence_buckets: dict[str, int] = defaultdict(int)
    writable_count = 0
    for item in mappings:
        by_type[item["workpaper_type"]] += 1
        writable_count += len(item.get("writable_ranges", []))
        conf = item.get("confidence", 0)
        if conf >= 0.75:
            confidence_buckets["high"] += 1
        elif conf >= 0.5:
            confidence_buckets["medium"] += 1
        else:
            confidence_buckets["low"] += 1
    return {
        "mapping_count": len(mappings),
        "workpaper_type_counts": dict(sorted(by_type.items())),
        "confidence_buckets": dict(confidence_buckets),
        "writable_range_count": writable_count,
    }


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    KNOWLEDGE_DIR.mkdir(parents=True, exist_ok=True)
    mappings = inspect_template1() + inspect_template2()
    payload = {
        "version": "0.1",
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "method": "Heuristic cell mapping from template labels, table headers, formulas, and conclusion keywords. Requires human review before production writes.",
        "field_dictionary": FIELD_SYNONYMS,
        "metadata_dictionary": META_LABELS,
        "summary": build_summary(mappings),
        "sheets": mappings,
    }
    for path in [OUT_DIR / "template_cell_mapping.json", KNOWLEDGE_DIR / "template_cell_mapping.json"]:
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(payload["summary"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
