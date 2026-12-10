from .checkpoint import CheckpointManager
from .client import XLVPClient
from .live_com import (
    LiveComUnavailableError,
    LiveExcelComAdapter,
    LiveWordComAdapter,
    detect_live_office,
)
from .patch import excel_apply_patch, word_apply_patch
from .script_runner import run_excel_script
from .structure import (
    get_document_outline,
    get_structure_map,
    get_workbook_overview,
    read_paragraphs,
    read_range,
    read_tables,
)

__all__ = [
    "XLVPClient",
    "CheckpointManager",
    "get_document_outline",
    "get_structure_map",
    "read_paragraphs",
    "read_tables",
    "get_workbook_overview",
    "read_range",
    "word_apply_patch",
    "excel_apply_patch",
    "run_excel_script",
    "detect_live_office",
    "LiveComUnavailableError",
    "LiveExcelComAdapter",
    "LiveWordComAdapter",
]
