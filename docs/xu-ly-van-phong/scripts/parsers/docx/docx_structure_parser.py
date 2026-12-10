"""Bóc tách cấu trúc ngữ nghĩa AST của văn bản Word (Title, Headings, Paragraphs, Lists)."""
import sys
from pathlib import Path
from docx import Document

def parse_docx_structure(docx_path: Path):
    doc = Document(str(docx_path))
    ast = []
    for p in doc.paragraphs:
        if p.text.strip():
            ast.append({
                "type": "heading" if p.style.name.startswith("Heading") else "paragraph",
                "style": p.style.name,
                "text": p.text
            })
    return {"paragraphs_count": len(doc.paragraphs), "tables_count": len(doc.tables), "ast": ast}

if __name__ == "__main__":
    if len(sys.argv) > 1:
        res = parse_docx_structure(Path(sys.argv[1]))
        print(f"Parsed {res['paragraphs_count']} paragraphs, {res['tables_count']} tables.")
