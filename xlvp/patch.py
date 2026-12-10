from __future__ import annotations

import copy
import os
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from .checkpoint import CheckpointManager
from .structure import get_workbook_overview
from .utils import resolve_binary_path


PathLike = Union[str, os.PathLike]


def _officecli_available(client: Any = None) -> bool:
    """Return True if an actual officecli executable is present on this machine."""
    bin_path = getattr(client, "binary_path", None) or resolve_binary_path()
    if bin_path in ("officecli", "officecli.exe"):
        return shutil.which(bin_path) is not None
    return Path(bin_path).exists()


def _set_paragraph_text_preserving_format(paragraph: Any, new_text: str) -> None:
    """Replace paragraph text while preserving paragraph & first-run formatting."""
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def _insert_paragraph_relative(
    doc: Any,
    anchor_p: Any,
    text: str,
    position: str,
    style: Optional[str] = None,
) -> None:
    """Insert a new paragraph before or after ``anchor_p`` preserving style/rPr."""
    from docx.oxml import OxmlElement
    from docx.text.paragraph import Paragraph

    new_p_el = OxmlElement("w:p")
    # Copy pPr from anchor if no explicit style override is given
    anchor_ppr = anchor_p._p.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr"
    )
    if anchor_ppr is not None and style is None:
        new_p_el.append(copy.deepcopy(anchor_ppr))

    if position == "before":
        anchor_p._p.addprevious(new_p_el)
    else:
        anchor_p._p.addnext(new_p_el)

    new_para = Paragraph(new_p_el, anchor_p._parent)
    if style is not None:
        new_para.style = style
    run = new_para.add_run(text)
    if anchor_p.runs:
        src_rpr = anchor_p.runs[0]._r.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr"
        )
        if src_rpr is not None:
            run._r.insert(0, copy.deepcopy(src_rpr))


def word_apply_patch(
    docx_path: PathLike,
    patches: List[Dict[str, Any]],
    checkpoint: bool = True,
    checkpoint_dir: Optional[PathLike] = None,
) -> Dict[str, Any]:
    """Apply localized patches to a DOCX file by canonical ``paragraphIndex``.

    Uses ``python-docx`` (cross-platform Windows & Linux), where ``doc.paragraphs``
    matches ``xlvp.structure.get_structure_map()`` 1-to-1 (0-based top-level
    ``<w:p>`` directly under ``<w:body>``), preserving all tables and sections.
    """
    try:
        from docx import Document
    except ImportError as exc:
        raise RuntimeError(
            "python-docx is required for word_apply_patch. "
            "Install via pip install python-docx or scripts/install_linux.sh."
        ) from exc

    path = Path(docx_path)
    if not path.exists():
        raise FileNotFoundError(f"DOCX file not found: {path}")

    def _apply() -> Dict[str, Any]:
        doc = Document(str(path))
        applied_details: List[Dict[str, Any]] = []

        # Resolve all target Paragraph references against the original document
        # BEFORE mutating, so insert/delete operations never shift later indices.
        resolved_ops: List[Tuple[Dict[str, Any], str, int, Any]] = []
        total_orig = len(doc.paragraphs)
        _ALLOWED_WORD_KEYS = frozenset(
            {"action", "paragraphIndex", "text", "old", "new", "style"}
        )
        for patch in patches:
            unknown = set(patch.keys()) - _ALLOWED_WORD_KEYS
            if unknown:
                raise ValueError(f"Unknown word patch key(s): {sorted(unknown)} in {patch}")
            action = patch.get("action", "replace_text")
            if "paragraphIndex" not in patch:
                raise ValueError(f"Patch missing paragraphIndex: {patch}")
            idx = int(patch["paragraphIndex"])
            if idx < 0 or idx >= total_orig:
                raise IndexError(
                    f"paragraphIndex {idx} out of range (total {total_orig})"
                )
            resolved_ops.append((patch, action, idx, doc.paragraphs[idx]))

        for patch, action, idx, p in resolved_ops:
            if action == "replace_text":
                _set_paragraph_text_preserving_format(p, str(patch.get("text", "")))
            elif action == "replace_substring":
                old = str(patch["old"])
                new = str(patch["new"])
                current = p.text
                if old not in current:
                    raise ValueError(
                        f"Substring {old!r} not found in paragraphIndex {idx}"
                    )
                _set_paragraph_text_preserving_format(p, current.replace(old, new))
            elif action == "insert_after":
                _insert_paragraph_relative(
                    doc, p, str(patch.get("text", "")), "after", patch.get("style")
                )
            elif action == "insert_before":
                _insert_paragraph_relative(
                    doc, p, str(patch.get("text", "")), "before", patch.get("style")
                )
            elif action == "delete":
                parent = p._p.getparent()
                if parent is not None:
                    parent.remove(p._p)
            else:
                raise ValueError(f"Unsupported word patch action: {action!r}")

            applied_details.append({"action": action, "paragraphIndex": idx})

        doc.save(str(path))
        return {
            "file": str(path),
            "backend": "python-docx",
            "applied": len(applied_details),
            "details": applied_details,
        }

    if checkpoint:
        mgr = CheckpointManager(checkpoint_dir=checkpoint_dir)
        with mgr.checkpoint(path, label="word_apply_patch"):
            return _apply()
    return _apply()


def excel_apply_patch(
    xlsx_path: PathLike,
    patches: List[Dict[str, Any]],
    sheet: Optional[str] = None,
    checkpoint: bool = True,
    checkpoint_dir: Optional[PathLike] = None,
    client: Any = None,
    use_officecli: Optional[bool] = None,
) -> Dict[str, Any]:
    """Apply cell value/formula patches to an XLSX file (Dual Backend).

    - Windows (when ``officecli`` is available and ``use_officecli`` is not False):
      uses ``XLVPClient.execute_batch()`` and falls back to ``openpyxl`` on error.
    - Linux (or when ``officecli`` is absent): uses ``openpyxl`` directly.
    """
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"XLSX file not found: {path}")

    _ALLOWED_EXCEL_KEYS = frozenset({"address", "value", "formula"})
    for patch in patches:
        unknown = set(patch.keys()) - _ALLOWED_EXCEL_KEYS
        if unknown:
            raise ValueError(f"Unknown excel patch key(s): {sorted(unknown)} in {patch}")

    should_try_officecli = (
        _officecli_available(client) if use_officecli is None else bool(use_officecli)
    )

    def _inspect_xlsx_features() -> Tuple[bool, bool]:
        has_vba = path.suffix.lower() == ".xlsm"
        has_pivot = False
        try:
            with zipfile.ZipFile(path, "r") as zf:
                names = zf.namelist()
                if any(n.endswith("vbaProject.bin") for n in names):
                    has_vba = True
                if any(n.startswith("xl/pivotTables/") for n in names):
                    has_pivot = True
        except zipfile.BadZipFile:
            pass
        return has_vba, has_pivot

    def _apply_openpyxl() -> Dict[str, Any]:
        try:
            import openpyxl
        except ImportError as exc:
            raise RuntimeError(
                "openpyxl is required for excel_apply_patch fallback. "
                "Install via pip install openpyxl or scripts/install_linux.sh."
            ) from exc

        has_vba, has_pivot = _inspect_xlsx_features()
        if has_pivot:
            print(
                f"[xlvp.patch] Warning: {path.name} contains PivotTable(s); "
                "openpyxl does not preserve PivotTables on save. Use officecli on Windows if needed.",
                file=sys.stderr,
            )

        wb = openpyxl.load_workbook(str(path), keep_vba=has_vba)
        ws = wb[sheet] if sheet is not None else wb.active
        target_sheet = ws.title
        for patch in patches:
            addr = patch.get("address")
            if not addr:
                raise ValueError(f"Excel patch missing 'address': {patch}")
            if "formula" in patch and patch["formula"] is not None:
                formula = str(patch["formula"])
                if not formula.startswith("="):
                    formula = f"={formula}"
                ws[addr] = formula
            else:
                ws[addr] = patch.get("value")
        wb.save(str(path))
        return {
            "file": str(path),
            "sheet": target_sheet,
            "backend": "openpyxl",
            "applied": len(patches),
        }

    def _resolve_default_sheet() -> str:
        if sheet:
            return sheet
        try:
            ov = get_workbook_overview(path)
            if ov.get("sheets"):
                return str(ov["sheets"][0]["name"])
        except Exception:
            pass
        return "Sheet1"

    def _apply() -> Dict[str, Any]:
        if should_try_officecli and client is not None:
            try:
                target_sheet = _resolve_default_sheet()
                cmds = []
                for patch in patches:
                    addr = patch.get("address")
                    if not addr:
                        raise ValueError(f"Excel patch missing 'address': {patch}")
                    props: Dict[str, Any] = {}
                    if "formula" in patch and patch["formula"] is not None:
                        props["formula"] = str(patch["formula"])
                    else:
                        props["value"] = patch.get("value")
                    cmds.append(
                        {
                            "command": "set",
                            "path": f"/{target_sheet}/{addr}",
                            "props": props,
                        }
                    )
                client.execute_batch(path, cmds, checkpoint=False)
                return {
                    "file": str(path),
                    "sheet": target_sheet,
                    "backend": "officecli",
                    "applied": len(patches),
                }
            except Exception as exc:
                print(
                    f"[xlvp.patch] officecli failed ({exc}); falling back to openpyxl.",
                    file=sys.stderr,
                )
        return _apply_openpyxl()

    if checkpoint:
        mgr = CheckpointManager(checkpoint_dir=checkpoint_dir)
        with mgr.checkpoint(path, label="excel_apply_patch"):
            return _apply()
    return _apply()
