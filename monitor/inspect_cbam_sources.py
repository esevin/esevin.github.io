from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parent
SOURCES = ROOT / "sources"
OUT = Path("/private/tmp/cbam_source_extract")
OUT.mkdir(parents=True, exist_ok=True)


def extract_docx(path: Path) -> dict:
    doc = Document(path)
    lines: list[str] = []
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            style = paragraph.style.name if paragraph.style else ""
            lines.append(f"[P|{style}] {text}")
    for table_no, table in enumerate(doc.tables, start=1):
        lines.append(f"[TABLE {table_no} START]")
        for row_no, row in enumerate(table.rows, start=1):
            values = [cell.text.replace("\n", " ").strip() for cell in row.cells]
            lines.append(f"[R{row_no}] " + "\t".join(values))
        lines.append(f"[TABLE {table_no} END]")
    target = OUT / f"{path.stem}.txt"
    target.write_text("\n".join(lines), encoding="utf-8")
    return {
        "file": path.name,
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "output": str(target),
    }


def inspect_xlsx(path: Path) -> dict:
    wb = load_workbook(path, read_only=True, data_only=False)
    sheets = []
    lines: list[str] = []
    for ws in wb.worksheets:
        sheets.append({"name": ws.title, "rows": ws.max_row, "cols": ws.max_column})
        lines.append(f"[SHEET {ws.title}] {ws.max_row}x{ws.max_column}")
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30), values_only=True):
            vals = ["" if v is None else str(v).replace("\n", " ") for v in row]
            lines.append("\t".join(vals))
    target = OUT / f"{path.stem}_xlsx.txt"
    target.write_text("\n".join(lines), encoding="utf-8")
    return {"file": path.name, "sheets": sheets, "output": str(target)}


def inspect_pdf(path: Path) -> dict:
    reader = PdfReader(path)
    samples: list[str] = []
    page_indexes = sorted(set([0, 1, max(0, len(reader.pages) - 2), max(0, len(reader.pages) - 1)]))
    for idx in page_indexes:
        try:
            text = reader.pages[idx].extract_text() or ""
        except Exception as exc:  # noqa: BLE001
            text = f"[EXTRACTION ERROR: {exc}]"
        samples.append(f"[PAGE {idx + 1}]\n{text[:12000]}")
    target = OUT / f"{path.stem}_pdf_sample.txt"
    target.write_text("\n\n".join(samples), encoding="utf-8")
    return {
        "file": path.name,
        "pages": len(reader.pages),
        "metadata": {str(k): str(v) for k, v in (reader.metadata or {}).items()},
        "output": str(target),
    }


records = []
for path in sorted(SOURCES.iterdir()):
    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            records.append(extract_docx(path))
        elif suffix == ".xlsx":
            records.append(inspect_xlsx(path))
        elif suffix == ".pdf":
            records.append(inspect_pdf(path))
    except Exception as exc:  # noqa: BLE001
        records.append({"file": path.name, "error": repr(exc)})

print(json.dumps(records, indent=2, ensure_ascii=False))
