from __future__ import annotations

import csv
import io
import json
import re
import sys
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

sys.path.insert(0, "/private/tmp/audit_kb_py")

import openpyxl
import xlrd


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "outputs" / "audit_workpaper_kb"

FLOW_TXT = Path("source_docs/底稿业务流程.txt")
FLOW_MD = Path("source_docs/AI审计底稿自动填写工具_工作流程.md")
TEMPLATE1 = Path("templates/东林操作系统_项目名称.xlsm")
TEMPLATE2_ZIP = Path("templates/童中国_2026年质量检查整理底稿.zip")


CYCLES = [
    {
        "id": "purchase_payment",
        "name": "采购与付款",
        "accounts": ["应付账款", "预付账款", "应付票据", "其他应付款"],
        "workpapers": ["应付账款审定表", "应付账款明细表", "预付账款明细表", "应付票据明细表", "其他应付款明细表", "抽凭底稿"],
        "tests": ["供应商工商核查", "关联关系判定", "账龄分析", "采购截止性测试", "采购波动分析", "负数重分类", "并户处理"],
        "vouching": ["大额采购", "新增供应商", "关联方交易", "年末集中采购", "长期挂账应付款", "异常摘要"],
    },
    {
        "id": "payroll_hr",
        "name": "工薪与人事",
        "accounts": ["应付职工薪酬", "管理费用-工资", "管理费用-社保", "销售费用-工资", "生产成本-直接人工", "制造费用-人工"],
        "workpapers": ["应付职工薪酬审定表", "应付职工薪酬明细表", "薪酬分月分析表", "抽凭底稿"],
        "tests": ["工资合理性测试", "社保公积金测算", "人工成本归集检查", "税前扣除限额检查", "辞退福利/股份支付识别"],
        "vouching": ["大额工资发放", "1月和12月工资", "社保缴纳", "年终奖计提和发放"],
    },
    {
        "id": "inventory_cost",
        "name": "生产与仓储",
        "accounts": ["原材料", "在产品", "库存商品", "周转材料", "存货跌价准备", "主营业务成本"],
        "workpapers": ["存货审定表", "存货明细表", "存货分月明细表", "主营业务成本明细表", "抽凭底稿"],
        "tests": ["存货计价测试", "存货截止性测试", "跌价准备测算", "存货周转率分析", "库存与订单/销量匹配", "收入-存货-固定资产联动分析"],
        "vouching": ["大额入库", "大额出库", "年末集中出入库", "计价测试样本", "跌价准备涉及品种"],
    },
    {
        "id": "sales_collection",
        "name": "销售与收款",
        "accounts": ["主营业务收入", "其他业务收入", "应收账款", "应收票据", "合同资产", "合同负债", "预收账款", "坏账准备", "销售费用"],
        "workpapers": ["应收账款审定表", "应收账款明细表", "应收账款账龄分析表", "收入审定表", "主营业务收入明细表", "主营业务收入分月明细表", "合同负债/预收账款明细表", "销售费用明细表", "抽凭底稿"],
        "tests": ["客户工商核查", "关联关系判定", "收入截止性测试", "坏账准备测算", "毛利率分析", "收入变动驱动分析", "负数重分类"],
        "vouching": ["大额销售收入", "新增客户", "关联方销售", "年末集中发货/确认收入", "毛利率异常交易", "退货/折扣/返利", "长账龄应收"],
    },
    {
        "id": "financing_investment",
        "name": "筹资与投资",
        "accounts": ["短期借款", "长期借款", "应付利息", "财务费用-利息支出", "长期股权投资", "交易性金融资产", "其他权益工具投资", "投资收益", "应付债券", "长期应付款"],
        "workpapers": ["短期借款审定表", "短期借款明细表", "长期借款审定表", "长期借款明细表", "借款利息测算表", "担保信息表", "或有事项表", "长期股权投资审定表", "投资收益测算表", "抽凭底稿"],
        "tests": ["借款利息测算", "借款费用资本化检查", "银行函证核对", "担保/或有事项识别", "投资收益重算", "投资减值迹象识别", "持续经营指标分析"],
        "vouching": ["借款首笔放款", "每期付息", "大额还款", "借款展期/变更", "新增/处置投资", "宣告分红/实收分红"],
    },
    {
        "id": "long_term_assets",
        "name": "固定资产及其他长期资产",
        "accounts": ["固定资产", "累计折旧", "在建工程", "无形资产", "累计摊销", "长期待摊费用", "资产处置收益", "使用权资产", "租赁负债"],
        "workpapers": ["固定资产审定表", "固定资产明细表", "固定资产分月明细表", "在建工程审定表", "无形资产审定表", "长期待摊费用审定表", "资产处置收益明细表", "抽凭底稿"],
        "tests": ["折旧重新测算", "增减变动分析", "转固时点检查", "利息资本化检查", "摊销重新测算", "减值迹象识别", "租赁准则适用性检查"],
        "vouching": ["大额新增固定资产", "在建工程转固", "大额资产处置", "折旧/摊销异常月份"],
    },
    {
        "id": "cash_bank",
        "name": "货币资金",
        "accounts": ["库存现金", "银行存款", "其他货币资金"],
        "workpapers": ["货币资金审定表", "货币资金明细表", "银行余额调节表", "银行函证模板", "抽凭底稿"],
        "tests": ["银行对账单与账面逐户核对", "已开立银行账户清单交叉比对", "银行函证核对", "受限资金识别", "大额资金收付分析"],
        "vouching": ["大额资金收付", "年末异常收支", "现金收支", "银行间资金划转"],
    },
]


RECLASS_RULES = [
    {"from": "应收账款贷方余额", "to": "预收账款/合同负债", "type": "重分类", "basis": "销售与收款循环负数重分类"},
    {"from": "应付账款借方余额", "to": "预付账款", "type": "重分类", "basis": "采购与付款循环负数重分类"},
    {"from": "其他应收款贷方余额", "to": "其他应付款", "type": "重分类", "basis": "往来负数重分类"},
    {"from": "其他应付款借方余额", "to": "其他应收款", "type": "重分类", "basis": "往来负数重分类"},
]


def read_text(path: Path) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(errors="ignore")


def clean(v: Any) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def likely_header(row: list[str]) -> bool:
    text = "".join(row)
    keys = ["索引", "科目", "名称", "客户", "供应商", "金额", "期初", "本期", "期末", "审定", "未审", "调整", "账龄", "凭证", "摘要"]
    return sum(1 for k in keys if k in text) >= 2


def decode_zip_name(name: str, utf8: bool) -> str:
    if utf8:
        return name
    for enc in ("gb18030", "gbk", "big5"):
        try:
            return name.encode("cp437").decode(enc)
        except UnicodeError:
            pass
    return name


def extract_doc_structure(md: str) -> dict[str, Any]:
    headings = []
    for line in md.splitlines():
        m = re.match(r"^(#{1,4})\s+(.+?)\s*$", line)
        if m:
            headings.append({"level": len(m.group(1)), "title": m.group(2)})
    materials = []
    in_materials = False
    for line in md.splitlines():
        if "资料清单模板" in line:
            in_materials = True
            continue
        if in_materials and line.startswith("#"):
            break
        if in_materials and line.startswith("|") and "---" not in line and "循环" not in line:
            parts = [p.strip() for p in line.strip("|").split("|")]
            if len(parts) >= 3:
                materials.append({"cycle": parts[0], "name": parts[1], "purpose": parts[2]})
    return {"headings": headings, "materials": materials}


def inspect_openpyxl_workbook(path: Path | io.BytesIO, source_name: str, max_sheets: int | None = None) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    records = []
    sheet_names = wb.sheetnames[: max_sheets or len(wb.sheetnames)]
    for ws in (wb[name] for name in sheet_names):
        sample_rows: list[list[str]] = []
        title_candidates: list[str] = []
        formula_count = 0
        nonempty_count = 0
        header_rows: list[dict[str, Any]] = []
        max_row = min(ws.max_row or 0, 80)
        max_col = min(ws.max_column or 0, 30)
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col), start=1):
            vals = []
            for cell in row:
                val = clean(cell.value)
                if val:
                    nonempty_count += 1
                if str(cell.value).startswith("="):
                    formula_count += 1
                vals.append(val)
            compact = [v for v in vals if v]
            if compact:
                sample_rows.append(vals)
                if len("".join(compact)) <= 80:
                    title_candidates.append(" / ".join(compact[:4]))
                if likely_header(compact):
                    header_rows.append({"row": row_idx, "values": compact[:20]})
        records.append(
            {
                "source": source_name,
                "file_type": "xlsx/xlsm",
                "sheet": ws.title,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
                "sample_nonempty_cells": nonempty_count,
                "sample_formula_cells": formula_count,
                "titles": title_candidates[:5],
                "headers": header_rows[:6],
                "sample_rows": [[v for v in row if v][:12] for row in sample_rows[:8]],
            }
        )
    wb.close()
    return records


def inspect_xls_bytes(blob: bytes, source_name: str) -> list[dict[str, Any]]:
    book = xlrd.open_workbook(file_contents=blob, formatting_info=False, on_demand=True)
    records = []
    for sheet_name in book.sheet_names():
        sh = book.sheet_by_name(sheet_name)
        sample_rows: list[list[str]] = []
        title_candidates: list[str] = []
        header_rows: list[dict[str, Any]] = []
        for r in range(min(sh.nrows, 80)):
            vals = [clean(sh.cell_value(r, c)) for c in range(min(sh.ncols, 30))]
            compact = [v for v in vals if v]
            if compact:
                sample_rows.append(vals)
                if len("".join(compact)) <= 80:
                    title_candidates.append(" / ".join(compact[:4]))
                if likely_header(compact):
                    header_rows.append({"row": r + 1, "values": compact[:20]})
        records.append(
            {
                "source": source_name,
                "file_type": "xls",
                "sheet": sheet_name,
                "max_row": sh.nrows,
                "max_column": sh.ncols,
                "titles": title_candidates[:5],
                "headers": header_rows[:6],
                "sample_rows": [[v for v in row if v][:12] for row in sample_rows[:8]],
            }
        )
        book.unload_sheet(sheet_name)
    return records


def inspect_template2_zip(path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    inventory = []
    sheets = []
    with zipfile.ZipFile(path) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            decoded = decode_zip_name(info.filename, bool(info.flag_bits & 0x800))
            ext = Path(decoded).suffix.lower()
            inventory.append(
                {
                    "source": "模板2拆分底稿zip",
                    "path": decoded,
                    "extension": ext,
                    "size": info.file_size,
                    "modified": f"{info.date_time[0]:04d}-{info.date_time[1]:02d}-{info.date_time[2]:02d}",
                }
            )
            if ext not in (".xls", ".xlsx", ".xlsm"):
                continue
            try:
                data = zf.read(info)
                if ext == ".xls":
                    sheets.extend(inspect_xls_bytes(data, decoded))
                else:
                    sheets.extend(inspect_openpyxl_workbook(io.BytesIO(data), decoded))
            except Exception as exc:
                sheets.append({"source": decoded, "file_type": ext.lstrip("."), "error": str(exc)})
    return inventory, sheets


def infer_categories(records: list[dict[str, Any]]) -> dict[str, list[dict[str, str]]]:
    keywords = {
        "货币资金": ["货币资金", "银行存款", "现金", "银行余额", "对账单"],
        "销售与收款": ["应收", "收入", "客户", "合同负债", "预收", "坏账"],
        "采购与付款": ["应付", "预付", "供应商", "采购"],
        "生产与仓储": ["存货", "原材料", "库存商品", "主营业务成本", "跌价"],
        "工薪与人事": ["职工薪酬", "工资", "社保", "公积金"],
        "筹资与投资": ["借款", "投资", "利息", "担保", "长期股权"],
        "固定资产及其他长期资产": ["固定资产", "折旧", "在建工程", "无形资产", "长期待摊", "摊销"],
        "税费": ["应交税费", "增值税", "所得税", "税"],
        "收尾": ["调整", "重分类", "试算", "报表", "附注", "审计报告", "复核"],
    }
    categorized: dict[str, list[dict[str, str]]] = defaultdict(list)
    seen = set()
    for rec in records:
        hay = " ".join(
            [
                clean(rec.get("source")),
                clean(rec.get("sheet")),
                " ".join(" ".join(row) for row in rec.get("sample_rows", [])),
                " ".join(" ".join(h.get("values", [])) for h in rec.get("headers", [])),
            ]
        )
        for cat, kws in keywords.items():
            if any(k in hay for k in kws):
                key = (cat, rec.get("source", ""), rec.get("sheet", ""))
                if key not in seen:
                    categorized[cat].append({"source": rec.get("source", ""), "sheet": rec.get("sheet", ""), "hint": next(k for k in kws if k in hay)})
                    seen.add(key)
    return dict(categorized)


def write_csv(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: row.get(k, "") for k in fieldnames})


def build_markdown(kb: dict[str, Any], inventory: list[dict[str, Any]], sheets: list[dict[str, Any]], categories: dict[str, list[dict[str, str]]]) -> str:
    ext_counts = Counter(item["extension"] or "[no ext]" for item in inventory)
    lines = [
        "# 东林审计所底稿填写知识库 v0.1",
        "",
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "## 1. Agent 总体目标",
        "",
        "底稿填写 agent 应先读取客户账套、会计政策、工商/诉讼/关联方等外部信息和审计人员增量提交的资料，再按照东林审计所模板，把数据写入对应审定表、明细表、分月明细表、抽凭底稿、调整分录汇总和收尾底稿。所有自动填写都要保留来源、计算依据、异常标记和需审计人员确认事项。",
        "",
        "## 2. 工作流状态机",
        "",
        "| 阶段 | 关键输入 | AI产出 | 人工确认点 |",
        "|---|---|---|---|",
        "| 前置1 账套获取与清理 | 账套、期间、软件版本 | 账套质量报告、科目余额表、序时账、试算平衡表、未审报表、勾稽报告 | 审计期间、基础报表是否准确 |",
        "| 前置2 会计政策确认 | 会计制度、政策问卷反馈 | 会计政策档案 | 折旧、坏账、收入、存货计价、薪酬、税务等政策 |",
        "| 前置3 外部信息 | 营业执照、工商查询、诉讼查询 | 企业信息核查报告、风险提示、关联线索 | 工商信息与风险事项 |",
        "| 前置4 了解单位及环境 | 主营业务、客户/供应商、组织架构、特殊事项 | 被审计单位画像、初步分析性程序、异常领域 | 业务判断与职业怀疑 |",
        "| 前置5 风险评估与重要性 | 重要性基准、策略选择 | 重要性水平、风险矩阵、总体审计策略、计划阶段底稿 | 重要性金额、特别风险、是否控制测试 |",
        "| 前置6 资料清单 | 行业、规模、科目、风险 | 按循环分类的资料清单 | 补充资料需求和截止日 |",
        "| 实质性程序 | 账套、辅助核算、补充材料 | 七大循环审定表/明细表/测算表/抽凭底稿 | 抽凭执行结果、异常处理 |",
        "| 收尾 | 调整建议、底稿结论、审定数据 | 调整分录汇总、审定报表、附注、质量复核、报告初稿 | 调整是否接受、报告意见类型 |",
        "",
        "## 3. 七大循环知识",
        "",
    ]
    for cycle in kb["cycles"]:
        lines.extend(
            [
                f"### {cycle['name']}",
                "",
                f"- 涉及科目：{'、'.join(cycle['accounts'])}",
                f"- 应生成底稿：{'、'.join(cycle['workpapers'])}",
                f"- 必做分析/核查：{'、'.join(cycle['tests'])}",
                f"- 抽凭建议方向：{'、'.join(cycle['vouching'])}",
                "",
            ]
        )
    lines.extend(
        [
            "## 4. 往来单位工商核查与并户/重分类规则",
            "",
            "往来科目明细表包括但不限于：应收账款明细表<A6-2>、其他应收款明细表<A9-2>、应付账款明细表<B6-2>、其他应付款明细表<B11-2>、应收票据、合同资产、应付票据、预收账款/合同负债等。Agent 必须建立或回填“往来单位工商信息汇总及关联关系判定表<A6-99>”。",
            "",
            "<A6-99>至少包含字段：出现科目、原单位名称、工商全称、统一社会信用代码、经营状态、法人、地址、是否关联方、关联关系认定依据、并户建议、重分类建议、完整调整分录。",
            "",
            "| 原挂账/异常 | 目标列报 | 类型 |",
            "|---|---|---|",
        ]
    )
    for rule in RECLASS_RULES:
        lines.append(f"| {rule['from']} | {rule['to']} | {rule['type']} |")
    lines.extend(
        [
            "",
            "## 5. 增量材料处理规则",
            "",
            "补充材料不是一次性交付。Agent 收到新材料时，应只更新受影响底稿和待办清单，不全量覆盖已确认底稿。每次更新应记录：材料来源、接收时间、影响底稿、变更字段、是否需要人工复核、旧值与新值。",
            "",
            "## 6. 资料清单",
            "",
            "| 循环 | 资料 | 用途 |",
            "|---|---|---|",
        ]
    )
    for item in kb["materials"]:
        lines.append(f"| {item['cycle']} | {item['name']} | {item['purpose']} |")
    lines.extend(
        [
            "",
            "## 7. 模板清单概览",
            "",
            f"- 模板1：汇总式 `.xlsm`，抽取工作表 {kb['template1_sheet_count']} 张。",
            f"- 模板2：拆分式 zip，文件 {len(inventory)} 个，已抽取表格 sheet 记录 {len(sheets)} 条。",
            f"- 模板2扩展名分布：{', '.join(f'{k}: {v}' for k, v in sorted(ext_counts.items()))}",
            "",
            "### 按循环匹配到的模板线索",
            "",
        ]
    )
    for cat, refs in categories.items():
        lines.append(f"#### {cat}")
        for ref in refs[:25]:
            sheet = f" / {ref['sheet']}" if ref.get("sheet") else ""
            lines.append(f"- {ref['source']}{sheet}（命中：{ref['hint']}）")
        if len(refs) > 25:
            lines.append(f"- 另有 {len(refs) - 25} 条线索，见 `template_sheet_catalog.json`。")
        lines.append("")
    lines.extend(
        [
            "## 8. Agent 检索建议",
            "",
            "1. 先用项目阶段检索流程规则：前置、七大循环、其他底稿、收尾。",
            "2. 再用科目名称检索模板清单，定位审定表、明细表、分月表、抽凭底稿。",
            "3. 对往来单位，先写<A6-99>，再回填各往来科目明细表。",
            "4. 对测算类底稿，必须优先读取会计政策档案，例如折旧年限/残值率、坏账比例、存货计价方法、收入确认时点、借款利率。",
            "5. 对抽凭类底稿，账套清理后即可并行生成建议和底稿，不必等全部分析性底稿完成。",
            "6. 对收尾底稿，所有调整分录、重分类分录和未更正错报都要能追溯到具体循环和底稿。"
        ]
    )
    return "\n".join(lines) + "\n"


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    flow_txt = read_text(FLOW_TXT)
    flow_md = read_text(FLOW_MD)
    doc_structure = extract_doc_structure(flow_md)

    template1_sheets = inspect_openpyxl_workbook(TEMPLATE1, "模板1_东林操作系统_项目名称.xlsm")
    inventory, template2_sheets = inspect_template2_zip(TEMPLATE2_ZIP)
    all_sheets = template1_sheets + template2_sheets
    categories = infer_categories(all_sheets)

    kb = {
        "version": "0.1",
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "sources": {
            "flow_txt": str(FLOW_TXT),
            "flow_md": str(FLOW_MD),
            "template1": str(TEMPLATE1),
            "template2_zip": str(TEMPLATE2_ZIP),
        },
        "agent_goal": "按照东林审计所自有底稿模板、流程、审计规则和通用审计准则，读取客户账套和补充材料，自动填写审定表、明细表、测算表、抽凭底稿、调整分录和收尾底稿。",
        "source_flow_txt": flow_txt,
        "doc_headings": doc_structure["headings"],
        "materials": doc_structure["materials"],
        "cycles": CYCLES,
        "reclassification_rules": RECLASS_RULES,
        "incremental_update_policy": {
            "principle": "收到新材料时仅更新受影响底稿，不覆盖已确认内容。",
            "required_audit_trail_fields": ["材料名称", "接收时间", "影响底稿", "更新字段", "旧值", "新值", "来源页码/单元格", "是否需人工复核"],
        },
        "template1_sheet_count": len(template1_sheets),
        "template2_file_count": len(inventory),
        "template_sheet_record_count": len(all_sheets),
        "template_categories": categories,
    }

    (OUT_DIR / "audit_workpaper_agent_knowledge.json").write_text(json.dumps(kb, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "template_sheet_catalog.json").write_text(json.dumps(all_sheets, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "template2_file_inventory.json").write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding="utf-8")

    flat_rows = []
    for rec in all_sheets:
        flat_rows.append(
            {
                "source": rec.get("source", ""),
                "file_type": rec.get("file_type", ""),
                "sheet": rec.get("sheet", ""),
                "max_row": rec.get("max_row", ""),
                "max_column": rec.get("max_column", ""),
                "titles": " | ".join(rec.get("titles", [])),
                "headers": " | ".join(" / ".join(h.get("values", [])) for h in rec.get("headers", [])),
                "error": rec.get("error", ""),
            }
        )
    write_csv(OUT_DIR / "template_sheet_catalog.csv", flat_rows, ["source", "file_type", "sheet", "max_row", "max_column", "titles", "headers", "error"])
    write_csv(OUT_DIR / "template2_file_inventory.csv", inventory, ["source", "path", "extension", "size", "modified"])

    md = build_markdown(kb, inventory, all_sheets, categories)
    (OUT_DIR / "东林审计底稿填写知识库.md").write_text(md, encoding="utf-8")

    summary = {
        "output_dir": str(OUT_DIR),
        "template1_sheets": len(template1_sheets),
        "template2_files": len(inventory),
        "sheet_records": len(all_sheets),
        "category_counts": {k: len(v) for k, v in categories.items()},
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
