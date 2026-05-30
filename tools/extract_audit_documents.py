from __future__ import annotations

import json
import re
import subprocess
import tempfile
import zipfile
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "outputs" / "audit_workpaper_kb"
ZIP_PATH = Path("templates/童中国_2026年质量检查整理底稿.zip")


def decode_zip_name(name: str, utf8: bool) -> str:
    if utf8:
        return name
    for enc in ("gb18030", "gbk", "big5"):
        try:
            return name.encode("cp437").decode(enc)
        except UnicodeError:
            pass
    return name


def clean_text(text: str) -> str:
    text = text.replace("\x00", "")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def read_docx(blob: bytes) -> str:
    with tempfile.NamedTemporaryFile(suffix=".docx") as f:
        f.write(blob)
        f.flush()
        doc = Document(f.name)
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if cells:
                    parts.append(" | ".join(cells))
        return clean_text("\n".join(parts))


def read_doc(blob: bytes) -> str:
    with tempfile.TemporaryDirectory() as td:
        src = Path(td) / "input.doc"
        out = Path(td) / "input.txt"
        src.write_bytes(blob)
        result = subprocess.run(["/usr/bin/textutil", "-convert", "txt", "-output", str(out), str(src)], capture_output=True, text=True)
        if result.returncode != 0 or not out.exists():
            return ""
        return clean_text(out.read_text(encoding="utf-8", errors="ignore"))


def classify(text: str, path: str) -> list[str]:
    hay = path + "\n" + text[:3000]
    labels = []
    rules = {
        "审计报告": ["审计报告", "审计意见", "财务报表审计"],
        "管理层声明/沟通": ["管理层声明", "声明书", "沟通"],
        "业务约定/项目管理": ["业务约定", "项目组", "独立性", "复核"],
        "报表附注/说明": ["附注", "财务报表", "会计政策", "会计估计"],
    }
    for label, keys in rules.items():
        if any(k in hay for k in keys):
            labels.append(label)
    return labels or ["未分类文档模板"]


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    records = []
    with zipfile.ZipFile(ZIP_PATH) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            path = decode_zip_name(info.filename, bool(info.flag_bits & 0x800))
            ext = Path(path).suffix.lower()
            if ext not in (".doc", ".docx"):
                continue
            blob = zf.read(info)
            try:
                text = read_docx(blob) if ext == ".docx" else read_doc(blob)
                records.append(
                    {
                        "path": path,
                        "extension": ext,
                        "size": info.file_size,
                        "labels": classify(text, path),
                        "excerpt": text[:2000],
                        "char_count": len(text),
                    }
                )
            except Exception as exc:
                records.append({"path": path, "extension": ext, "size": info.file_size, "labels": ["读取失败"], "error": str(exc)})

    (OUT_DIR / "document_template_catalog.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = ["# 文档模板目录", ""]
    for rec in records:
        lines.append(f"## {rec['path']}")
        lines.append("")
        lines.append(f"- 类型：{', '.join(rec.get('labels', []))}")
        lines.append(f"- 字数：{rec.get('char_count', 0)}")
        if rec.get("excerpt"):
            lines.append("")
            lines.append("```text")
            lines.append(rec["excerpt"])
            lines.append("```")
        if rec.get("error"):
            lines.append(f"- 读取错误：{rec['error']}")
        lines.append("")
    (OUT_DIR / "文档模板目录.md").write_text("\n".join(lines), encoding="utf-8")
    print(json.dumps({"documents": len(records), "output": str(OUT_DIR / "document_template_catalog.json")}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
