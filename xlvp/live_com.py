from __future__ import annotations

import os
import sys
import threading
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, TypeVar, Union


PathLike = Union[str, os.PathLike]
T = TypeVar("T")


class LiveComUnavailableError(RuntimeError):
    """Raised when Live COM is requested on non-Windows or without pywin32."""


def _import_com_modules():
    """Lazy-import pywin32 modules strictly on Windows."""
    if sys.platform != "win32":
        raise LiveComUnavailableError(
            "Live COM chỉ hỗ trợ trên Windows; sử dụng chế độ Direct OOXML."
        )
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise LiveComUnavailableError(
            "Chưa cài pywin32 (cài bằng: pip install xlvp[windows-com])."
        ) from exc
    return pythoncom, win32com.client


def _run_in_sta(fn: Callable[[], T], timeout_sec: float = 15.0) -> T:
    """Execute a COM callback on a dedicated STA-initialized thread with timeout."""
    pythoncom, _ = _import_com_modules()
    result_box: Dict[str, Any] = {}
    error_box: Dict[str, BaseException] = {}

    def _runner() -> None:
        pythoncom.CoInitialize()
        try:
            result_box["value"] = fn()
        except BaseException as exc:  # noqa: BLE001
            error_box["error"] = exc
        finally:
            pythoncom.CoUninitialize()

    thread = threading.Thread(target=_runner, name="XLVP-COM-STA", daemon=True)
    thread.start()
    thread.join(timeout=timeout_sec)

    if thread.is_alive():
        raise TimeoutError(
            f"Office COM call timed out after {timeout_sec}s "
            "(Office may be waiting on a modal dialog)."
        )
    if "error" in error_box:
        raise error_box["error"]
    return result_box["value"]


def detect_live_office() -> Dict[str, Any]:
    """Detect running Microsoft Excel / Word COM instances on Windows.

    On Linux/macOS or when ``pywin32`` is not installed, returns a structured
    status dict with ``supported=False`` instead of raising an exception.
    """
    if sys.platform != "win32":
        return {
            "supported": False,
            "platform": sys.platform,
            "reason": "Live COM chỉ hỗ trợ trên Windows, tự động dùng chế độ Direct OOXML.",
            "excel": {"available": False, "workbooks": []},
            "word": {"available": False, "documents": []},
        }

    try:
        _, win32_client = _import_com_modules()
    except LiveComUnavailableError as exc:
        return {
            "supported": False,
            "platform": sys.platform,
            "reason": str(exc),
            "excel": {"available": False, "workbooks": []},
            "word": {"available": False, "documents": []},
        }

    def _probe() -> Dict[str, Any]:
        excel_info: Dict[str, Any] = {"available": False, "workbooks": []}
        word_info: Dict[str, Any] = {"available": False, "documents": []}

        try:
            excel_app = win32_client.GetActiveObject("Excel.Application")
            excel_info["available"] = True
            for wb in excel_app.Workbooks:
                excel_info["workbooks"].append(
                    {"name": str(wb.Name), "full_name": str(wb.FullName)}
                )
        except Exception:
            pass

        try:
            word_app = win32_client.GetActiveObject("Word.Application")
            word_info["available"] = True
            for doc in word_app.Documents:
                word_info["documents"].append(
                    {"name": str(doc.Name), "full_name": str(doc.FullName)}
                )
        except Exception:
            pass

        return {
            "supported": True,
            "platform": sys.platform,
            "reason": None,
            "excel": excel_info,
            "word": word_info,
        }

    return _run_in_sta(_probe)


class LiveExcelComAdapter:
    """Optional Windows COM adapter for interacting with a live Excel instance."""

    def _get_workbook(self, win32_client: Any, workbook: Optional[str] = None) -> Any:
        app = win32_client.GetActiveObject("Excel.Application")
        if workbook is None:
            wb = app.ActiveWorkbook
            if wb is None:
                raise RuntimeError("No active Excel workbook is open.")
            return app, wb
        for wb in app.Workbooks:
            if str(wb.Name) == workbook or str(wb.FullName) == workbook:
                return app, wb
        raise FileNotFoundError(f"Open Excel workbook not found: {workbook!r}")

    def get_selection(self, workbook: Optional[str] = None) -> Dict[str, Any]:
        _, win32_client = _import_com_modules()

        def _op() -> Dict[str, Any]:
            app, wb = self._get_workbook(win32_client, workbook)
            sel = app.Selection
            addr = str(sel.Address)
            sheet = str(sel.Worksheet.Name)
            val = sel.Value
            if not isinstance(val, tuple):
                rows = [[val]]
            else:
                rows = [list(r) if isinstance(r, tuple) else [r] for r in val]
            return {
                "workbook": str(wb.Name),
                "sheet": sheet,
                "address": addr,
                "values": rows,
            }

        return _run_in_sta(_op)

    def read_range(
        self,
        sheet: str,
        range_addr: str,
        workbook: Optional[str] = None,
    ) -> List[List[Any]]:
        _, win32_client = _import_com_modules()

        def _op() -> List[List[Any]]:
            _, wb = self._get_workbook(win32_client, workbook)
            ws = wb.Worksheets(sheet)
            val = ws.Range(range_addr).Value
            if not isinstance(val, tuple):
                return [[val]]
            return [list(r) if isinstance(r, tuple) else [r] for r in val]

        return _run_in_sta(_op)

    def write_range(
        self,
        sheet: str,
        range_addr: str,
        values: List[List[Any]],
        workbook: Optional[str] = None,
    ) -> int:
        _, win32_client = _import_com_modules()

        def _op() -> int:
            _, wb = self._get_workbook(win32_client, workbook)
            ws = wb.Worksheets(sheet)
            ws.Range(range_addr).Value = tuple(tuple(r) for r in values)
            return sum(len(r) for r in values)

        return _run_in_sta(_op)

    def create_chart(
        self,
        sheet: str,
        source_range: str,
        chart_type: int = 51,
        title: Optional[str] = None,
        workbook: Optional[str] = None,
    ) -> str:
        _, win32_client = _import_com_modules()

        def _op() -> str:
            _, wb = self._get_workbook(win32_client, workbook)
            ws = wb.Worksheets(sheet)
            chart_obj = ws.ChartObjects().Add(320, 40, 420, 260)
            chart = chart_obj.Chart
            chart.ChartType = chart_type
            chart.SetSourceData(ws.Range(source_range))
            if title:
                chart.HasTitle = True
                chart.ChartTitle.Text = title
            return str(chart_obj.Name)

        return _run_in_sta(_op)

    def create_pivot_table(
        self,
        source_sheet: str,
        source_range: str,
        dest_sheet: str,
        dest_cell: str = "A1",
        table_name: str = "XLVPPivotTable",
        workbook: Optional[str] = None,
    ) -> str:
        _, win32_client = _import_com_modules()

        def _op() -> str:
            _, wb = self._get_workbook(win32_client, workbook)
            src_ws = wb.Worksheets(source_sheet)
            dst_ws = wb.Worksheets(dest_sheet)
            cache = wb.PivotCaches().Create(SourceType=1, SourceData=src_ws.Range(source_range))
            pt = cache.CreatePivotTable(
                TableDestination=dst_ws.Range(dest_cell),
                TableName=table_name,
            )
            return str(pt.Name)

        return _run_in_sta(_op)

    def export_pdf(
        self,
        output_path: PathLike,
        workbook: Optional[str] = None,
    ) -> Path:
        _, win32_client = _import_com_modules()
        out = Path(output_path).expanduser().resolve(strict=False)
        out.parent.mkdir(parents=True, exist_ok=True)

        def _op() -> Path:
            _, wb = self._get_workbook(win32_client, workbook)
            wb.ExportAsFixedFormat(0, str(out))
            return out

        return _run_in_sta(_op)


class LiveWordComAdapter:
    """Optional Windows COM adapter for interacting with a live Word instance."""

    def _get_document(self, win32_client: Any, document: Optional[str] = None) -> Any:
        app = win32_client.GetActiveObject("Word.Application")
        if document is None:
            doc = app.ActiveDocument
            if doc is None:
                raise RuntimeError("No active Word document is open.")
            return app, doc
        for doc in app.Documents:
            if str(doc.Name) == document or str(doc.FullName) == document:
                return app, doc
        raise FileNotFoundError(f"Open Word document not found: {document!r}")

    def get_selection(self, document: Optional[str] = None) -> Dict[str, Any]:
        _, win32_client = _import_com_modules()

        def _op() -> Dict[str, Any]:
            app, doc = self._get_document(win32_client, document)
            sel = app.Selection
            return {
                "document": str(doc.Name),
                "text": str(sel.Text),
                "start": int(sel.Start),
                "end": int(sel.End),
            }

        return _run_in_sta(_op)

    def insert_content(self, text: str, document: Optional[str] = None) -> None:
        _, win32_client = _import_com_modules()

        def _op() -> None:
            app, _ = self._get_document(win32_client, document)
            app.Selection.TypeText(text)

        _run_in_sta(_op)

    def replace_selection(self, text: str, document: Optional[str] = None) -> None:
        _, win32_client = _import_com_modules()

        def _op() -> None:
            app, _ = self._get_document(win32_client, document)
            app.Selection.Text = text

        _run_in_sta(_op)

    def export_pdf(
        self,
        output_path: PathLike,
        document: Optional[str] = None,
    ) -> Path:
        _, win32_client = _import_com_modules()
        out = Path(output_path).expanduser().resolve(strict=False)
        out.parent.mkdir(parents=True, exist_ok=True)

        def _op() -> Path:
            _, doc = self._get_document(win32_client, document)
            doc.ExportAsFixedFormat(str(out), 17)  # 17 = wdExportFormatPDF
            return out

        return _run_in_sta(_op)
