from __future__ import annotations

import datetime as _dt
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, Union


PathLike = Union[str, os.PathLike]

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
S = f"{{{S_NS}}}"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R = f"{{{R_NS}}}"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
REL = f"{{{REL_NS}}}"

_HEADING_RE = re.compile(r"^Heading\s*([1-9])$", re.IGNORECASE)
_ND30_STRUCT_RE = re.compile(
    r"^(?:"
    r"(?:PHẦN|CHƯƠNG)\s+[IVXLCDM0-9]+|"
    r"Mục\s+[0-9IVXLCDM]+|"
    r"Điều\s+[0-9]+|"
    r"Khoản\s+[0-9]+|"
    r"[IVXLCDM]{1,6}\.\s+\S|"
    r"\d+(?:\.\d+){0,3}\.\s+\S"
    r")",
    re.UNICODE,
)
_ND30_TITLE_RE = re.compile(
    r"^(?:QUYẾT ĐỊNH|NGHỊ QUYẾT|CHỈ THỊ|THÔNG BÁO|TỜ TRÌNH|BÁO CÁO|KẾ HOẠCH|CÔNG VĂN|BIÊN BẢN)$",
    re.UNICODE,
)
_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$", re.IGNORECASE)
_BUILTIN_DATE_FMT_IDS = frozenset({14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47})


def _w_text(elem: ET.Element) -> str:
    """Extract concatenated live text from a WordprocessingML element (excluding w:delText)."""
    parts: List[str] = []
    for node in elem.iter():
        tag = node.tag
        if tag == f"{W}t":
            if node.text:
                parts.append(node.text)
        elif tag == f"{W}tab":
            parts.append("\t")
        elif tag in (f"{W}br", f"{W}cr"):
            parts.append("\n")
    return "".join(parts)


def _p_style(p: ET.Element) -> Optional[str]:
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        return None
    pstyle = ppr.find(f"{W}pStyle")
    if pstyle is None:
        return None
    return pstyle.attrib.get(f"{W}val")


def _twips_to_mm(val: Optional[str]) -> Optional[float]:
    if not val:
        return None
    try:
        return round(int(val) * 25.4 / 1440.0, 1)
    except ValueError:
        return None


def _sect_summary(sect_pr: ET.Element) -> Dict[str, Any]:
    pg_sz = sect_pr.find(f"{W}pgSz")
    pg_mar = sect_pr.find(f"{W}pgMar")
    orient = "portrait"
    if pg_sz is not None:
        if pg_sz.attrib.get(f"{W}orient") == "landscape":
            orient = "landscape"
        else:
            w_val = _twips_to_mm(pg_sz.attrib.get(f"{W}w"))
            h_val = _twips_to_mm(pg_sz.attrib.get(f"{W}h"))
            if w_val and h_val and w_val > h_val:
                orient = "landscape"
    margins: Dict[str, Optional[float]] = {}
    if pg_mar is not None:
        margins = {
            "top_mm": _twips_to_mm(pg_mar.attrib.get(f"{W}top")),
            "bottom_mm": _twips_to_mm(pg_mar.attrib.get(f"{W}bottom")),
            "left_mm": _twips_to_mm(pg_mar.attrib.get(f"{W}left")),
            "right_mm": _twips_to_mm(pg_mar.attrib.get(f"{W}right")),
        }
    return {"orientation": orient, "margins_mm": margins}


def _load_word_body(docx_path: PathLike) -> ET.Element:
    path = Path(docx_path)
    if not path.exists():
        raise FileNotFoundError(f"DOCX file not found: {path}")
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError(f"Invalid DOCX (missing word/document.xml): {path}")
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find(f"{W}body")
    if body is None:
        raise ValueError(f"Invalid DOCX (missing w:body): {path}")
    return body


def get_structure_map(docx_path: PathLike, preview_chars: int = 80) -> Dict[str, Any]:
    """Return a compact structure map of a DOCX file using pure stdlib XML.

    Canonical indexing:
    - ``paragraphIndex``: 0-based index of top-level ``<w:p>`` directly under ``<w:body>``.
    - ``tableIndex``: 0-based index of top-level ``<w:tbl>`` directly under ``<w:body>``.
    """
    body = _load_word_body(docx_path)
    blocks: List[Dict[str, Any]] = []
    p_idx = 0
    t_idx = 0
    sect_count = 0

    for child in body:
        if child.tag == f"{W}p":
            text = _w_text(child).strip()
            style = _p_style(child)
            preview = text[:preview_chars] + ("..." if len(text) > preview_chars else "")
            blocks.append(
                {
                    "type": "paragraph",
                    "paragraphIndex": p_idx,
                    "style": style,
                    "empty": len(text) == 0,
                    "preview": preview,
                }
            )
            ppr = child.find(f"{W}pPr")
            if ppr is not None:
                sect_pr = ppr.find(f"{W}sectPr")
                if sect_pr is not None:
                    sect_count += 1
                    info = _sect_summary(sect_pr)
                    info["type"] = "section_break"
                    info["sectionIndex"] = sect_count - 1
                    blocks.append(info)
            p_idx += 1
        elif child.tag == f"{W}tbl":
            rows = child.findall(f"{W}tr")
            num_rows = len(rows)
            num_cols = max((len(r.findall(f"{W}tc")) for r in rows), default=0)
            header_preview: List[str] = []
            if rows:
                for tc in rows[0].findall(f"{W}tc")[:8]:
                    cell_txt = " ".join(_w_text(p).strip() for p in tc.findall(f"{W}p")).strip()
                    header_preview.append(cell_txt[:40])
            blocks.append(
                {
                    "type": "table",
                    "tableIndex": t_idx,
                    "rows": num_rows,
                    "cols": num_cols,
                    "header_preview": header_preview,
                }
            )
            t_idx += 1
        elif child.tag == f"{W}sectPr":
            sect_count += 1
            info = _sect_summary(child)
            info["type"] = "section_final"
            info["sectionIndex"] = sect_count - 1
            blocks.append(info)

    return {
        "file": str(Path(docx_path)),
        "index_definition": "top-level <w:p> and <w:tbl> directly under <w:body> (0-based)",
        "summary": {
            "total_paragraphs": p_idx,
            "total_tables": t_idx,
            "total_sections": max(1, sect_count),
        },
        "blocks": blocks,
    }


def get_document_outline(docx_path: PathLike) -> Dict[str, Any]:
    """Extract headings and NĐ 30 structural markers (Chương/Mục/Điều/Khoản/La Mã)."""
    body = _load_word_body(docx_path)
    items: List[Dict[str, Any]] = []
    p_idx = 0

    for child in body:
        if child.tag != f"{W}p":
            continue
        text = _w_text(child).strip()
        style = _p_style(child)
        level: Optional[int] = None
        kind = "heading"

        if style:
            m = _HEADING_RE.match(style)
            if m:
                level = int(m.group(1))
            elif style.lower() in ("title", "subtitle"):
                level = 1 if style.lower() == "title" else 2

        if level is None and text and len(text) <= 200:
            if _ND30_TITLE_RE.match(text):
                kind = "nd30_title"
                level = 1
            elif _ND30_STRUCT_RE.match(text):
                kind = "nd30_section"
                if re.match(r"^(?:PHẦN|CHƯƠNG)\s+", text):
                    level = 1
                elif re.match(r"^(?:Mục|[IVXLCDM]{1,6}\.)\s+", text):
                    level = 2
                elif re.match(r"^Điều\s+\d+", text):
                    level = 3
                else:
                    level = 4

        if level is not None and text:
            items.append(
                {
                    "paragraphIndex": p_idx,
                    "level": level,
                    "kind": kind,
                    "style": style,
                    "text": text,
                }
            )
        p_idx += 1

    return {
        "file": str(Path(docx_path)),
        "total_paragraphs": p_idx,
        "outline": items,
    }


def read_paragraphs(
    docx_path: PathLike,
    start: int = 0,
    count: int = 20,
) -> Dict[str, Any]:
    """Read a slice of top-level paragraphs by canonical ``paragraphIndex``."""
    if start < 0 or count < 0:
        raise ValueError("start and count must be >= 0")
    body = _load_word_body(docx_path)
    all_ps = [c for c in body if c.tag == f"{W}p"]
    end = min(len(all_ps), start + count)
    result = []
    for idx in range(start, end):
        p = all_ps[idx]
        result.append(
            {
                "paragraphIndex": idx,
                "style": _p_style(p),
                "text": _w_text(p),
            }
        )
    return {
        "file": str(Path(docx_path)),
        "total_paragraphs": len(all_ps),
        "start": start,
        "count": len(result),
        "paragraphs": result,
    }


def _extract_tc_text(tc: ET.Element) -> str:
    """Extract text from a table cell, including any nested tables."""
    lines: List[str] = []
    for child in tc:
        if child.tag == f"{W}p":
            lines.append(_w_text(child))
        elif child.tag == f"{W}tbl":
            for n_tr in child.findall(f"{W}tr"):
                n_cells = [_extract_tc_text(n_tc) for n_tc in n_tr.findall(f"{W}tc")]
                lines.append(" | ".join(c for c in n_cells if c))
    return "\n".join(lines).strip()


def read_tables(
    docx_path: PathLike,
    table_index: int = 0,
    max_rows: int = 50,
) -> Dict[str, Any]:
    """Read rows of a top-level table by canonical ``tableIndex``."""
    if table_index < 0:
        raise ValueError("table_index must be >= 0")
    body = _load_word_body(docx_path)
    tables = [c for c in body if c.tag == f"{W}tbl"]
    if table_index >= len(tables):
        raise IndexError(f"tableIndex {table_index} out of range (total {len(tables)})")

    tbl = tables[table_index]
    tr_list = tbl.findall(f"{W}tr")
    rows_out: List[List[str]] = []
    max_cols = 0
    for tr in tr_list[:max_rows]:
        row_cells: List[str] = []
        for tc in tr.findall(f"{W}tc"):
            row_cells.append(_extract_tc_text(tc))
        max_cols = max(max_cols, len(row_cells))
        rows_out.append(row_cells)

    return {
        "file": str(Path(docx_path)),
        "tableIndex": table_index,
        "total_tables": len(tables),
        "total_rows": len(tr_list),
        "cols": max_cols,
        "rows": rows_out,
    }


# ---------------------------------------------------------------------------
# Excel (.xlsx) pure stdlib overview & range reader
# ---------------------------------------------------------------------------

def _col_to_num(col: str) -> int:
    num = 0
    for ch in col.upper():
        num = num * 26 + (ord(ch) - ord("A") + 1)
    return num


def _num_to_col(num: int) -> str:
    chars: List[str] = []
    while num > 0:
        num, rem = divmod(num - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _parse_cell_ref(ref: str) -> Tuple[int, int]:
    m = _CELL_REF_RE.match(ref.strip())
    if not m:
        raise ValueError(f"Invalid Excel cell reference: {ref!r}")
    return int(m.group(2)), _col_to_num(m.group(1))


def _parse_range_addr(range_addr: str) -> Tuple[int, int, int, int]:
    parts = range_addr.split(":", 1)
    r1, c1 = _parse_cell_ref(parts[0])
    if len(parts) == 2:
        r2, c2 = _parse_cell_ref(parts[1])
    else:
        r2, c2 = r1, c1
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _read_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: List[str] = []
    for si in root.findall(f"{S}si"):
        parts = [t.text or "" for t in si.iter(f"{S}t")]
        strings.append("".join(parts))
    return strings


def _workbook_sheet_entries(zf: zipfile.ZipFile) -> List[Dict[str, str]]:
    if "xl/workbook.xml" not in zf.namelist():
        raise ValueError("Invalid XLSX (missing xl/workbook.xml)")
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_map: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in zf.namelist():
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root.findall(f"{REL}Relationship"):
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid:
                norm = target.lstrip("/")
                if not norm.startswith("xl/"):
                    norm = f"xl/{norm}"
                rels_map[rid] = norm

    sheets: List[Dict[str, str]] = []
    sheets_el = wb_root.find(f"{S}sheets")
    if sheets_el is not None:
        for idx, sh in enumerate(sheets_el.findall(f"{S}sheet")):
            rid = sh.attrib.get(f"{R}id", "")
            target = rels_map.get(rid, f"xl/worksheets/sheet{idx + 1}.xml")
            sheets.append(
                {
                    "name": sh.attrib.get("name", f"Sheet{idx + 1}"),
                    "sheetId": sh.attrib.get("sheetId", str(idx + 1)),
                    "target": target,
                }
            )
    return sheets


def _read_date_style_indices(zf: zipfile.ZipFile) -> Set[int]:
    """Return 0-based cellXfs style indices that represent Excel date/time formats."""
    if "xl/styles.xml" not in zf.namelist():
        return set()
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except ET.ParseError:
        return set()

    custom_date_ids: Set[int] = set()
    num_fmts = root.find(f"{S}numFmts")
    if num_fmts is not None:
        for nf in num_fmts.findall(f"{S}numFmt"):
            fmt_id_str = nf.attrib.get("numFmtId")
            code = (nf.attrib.get("formatCode") or "").lower()
            if fmt_id_str and any(tok in code for tok in ("yy", "dd", "mm")):
                try:
                    custom_date_ids.add(int(fmt_id_str))
                except ValueError:
                    pass

    date_xf_indices: Set[int] = set()
    cell_xfs = root.find(f"{S}cellXfs")
    if cell_xfs is not None:
        for idx, xf in enumerate(cell_xfs.findall(f"{S}xf")):
            nf_id_str = xf.attrib.get("numFmtId")
            if nf_id_str:
                try:
                    nf_id = int(nf_id_str)
                    if nf_id in _BUILTIN_DATE_FMT_IDS or nf_id in custom_date_ids:
                        date_xf_indices.add(idx)
                except ValueError:
                    pass
    return date_xf_indices


def _read_cell_value(
    c: ET.Element,
    shared_strings: List[str],
    date_style_indices: Optional[Set[int]] = None,
) -> Tuple[Any, Optional[str]]:
    ctype = c.attrib.get("t")
    f_el = c.find(f"{S}f")
    formula = f"={f_el.text}" if f_el is not None and f_el.text else None
    v_el = c.find(f"{S}v")

    if ctype == "inlineStr":
        is_el = c.find(f"{S}is")
        if is_el is not None:
            return "".join(t.text or "" for t in is_el.iter(f"{S}t")), formula
        return "", formula

    if v_el is None or v_el.text is None:
        return None, formula

    raw = v_el.text
    if ctype == "s":
        try:
            return shared_strings[int(raw)], formula
        except (ValueError, IndexError):
            return raw, formula
    if ctype == "b":
        return raw == "1", formula
    if ctype in ("str", "e"):
        return raw, formula
    try:
        num = float(raw)
        style_str = c.attrib.get("s")
        if date_style_indices and style_str is not None:
            try:
                if int(style_str) in date_style_indices and num >= 1:
                    base = _dt.date(1899, 12, 30)
                    return (base + _dt.timedelta(days=int(num))).isoformat(), formula
            except ValueError:
                pass
        return int(num) if num.is_integer() else num, formula
    except ValueError:
        return raw, formula


def get_workbook_overview(xlsx_path: PathLike) -> Dict[str, Any]:
    """Return sheet list, used dimensions, and header previews for an XLSX file (stdlib)."""
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"XLSX file not found: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = _read_shared_strings(zf)
        date_styles = _read_date_style_indices(zf)
        sheet_defs = _workbook_sheet_entries(zf)
        sheets_out: List[Dict[str, Any]] = []

        for idx, sh in enumerate(sheet_defs):
            target = sh["target"]
            if target not in zf.namelist():
                continue
            ws_root = ET.fromstring(zf.read(target))
            dim_el = ws_root.find(f"{S}dimension")
            used_range = dim_el.attrib.get("ref") if dim_el is not None else None

            max_row = 0
            max_col = 0
            first_row_cells: Dict[int, Any] = {}
            sheet_data = ws_root.find(f"{S}sheetData")
            if sheet_data is not None:
                for row_el in sheet_data.findall(f"{S}row"):
                    for c_el in row_el.findall(f"{S}c"):
                        ref = c_el.attrib.get("r")
                        if not ref:
                            continue
                        r_num, c_num = _parse_cell_ref(ref)
                        max_row = max(max_row, r_num)
                        max_col = max(max_col, c_num)
                        if r_num == 1 and c_num <= 12:
                            val, _ = _read_cell_value(c_el, shared_strings, date_styles)
                            first_row_cells[c_num] = val

            if not used_range and max_row > 0 and max_col > 0:
                used_range = f"A1:{_num_to_col(max_col)}{max_row}"

            header_preview = [first_row_cells.get(c) for c in range(1, min(max_col, 12) + 1)]
            sheets_out.append(
                {
                    "index": idx,
                    "name": sh["name"],
                    "sheetId": sh["sheetId"],
                    "used_range": used_range,
                    "rows": max_row,
                    "cols": max_col,
                    "header_preview": header_preview,
                }
            )

    return {
        "file": str(path),
        "sheet_count": len(sheets_out),
        "sheets": sheets_out,
    }


def read_range(
    xlsx_path: PathLike,
    sheet: Optional[str] = None,
    range_addr: str = "A1:Z50",
) -> Dict[str, Any]:
    """Read cell values and formulas in ``range_addr`` from an XLSX file (stdlib)."""
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"XLSX file not found: {path}")

    r1, c1, r2, c2 = _parse_range_addr(range_addr)
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = _read_shared_strings(zf)
        date_styles = _read_date_style_indices(zf)
        sheet_defs = _workbook_sheet_entries(zf)
        if not sheet_defs:
            raise ValueError(f"Workbook has no sheets: {path}")

        chosen = sheet_defs[0]
        if sheet is not None:
            matches = [s for s in sheet_defs if s["name"] == sheet]
            if not matches:
                raise ValueError(f"Sheet not found: {sheet!r}")
            chosen = matches[0]

        ws_root = ET.fromstring(zf.read(chosen["target"]))
        cell_values: Dict[Tuple[int, int], Any] = {}
        formulas: Dict[str, str] = {}
        sheet_data = ws_root.find(f"{S}sheetData")
        if sheet_data is not None:
            for row_el in sheet_data.findall(f"{S}row"):
                for c_el in row_el.findall(f"{S}c"):
                    ref = c_el.attrib.get("r")
                    if not ref:
                        continue
                    rn, cn = _parse_cell_ref(ref)
                    if r1 <= rn <= r2 and c1 <= cn <= c2:
                        val, formula = _read_cell_value(c_el, shared_strings, date_styles)
                        cell_values[(rn, cn)] = val
                        if formula:
                            formulas[ref] = formula

    rows_out: List[List[Any]] = []
    for rn in range(r1, r2 + 1):
        rows_out.append([cell_values.get((rn, cn)) for cn in range(c1, c2 + 1)])

    return {
        "file": str(path),
        "sheet": chosen["name"],
        "range": f"{_num_to_col(c1)}{r1}:{_num_to_col(c2)}{r2}",
        "rows": rows_out,
        "formulas": formulas,
    }
