"""Phân tích ma trận bảng biểu, spans, borders, shading, cell margins (dxa)."""
from pathlib import Path
from docx import Document

def scan_tables(docx_path: Path):
    doc = Document(str(docx_path))
    tables_meta = []
    for i, t in enumerate(doc.tables):
        rows = len(t.rows)
        cols = len(t.columns) if rows > 0 else 0
        tables_meta.append({"table_index": i, "rows": rows, "cols": cols})
    return tables_meta
