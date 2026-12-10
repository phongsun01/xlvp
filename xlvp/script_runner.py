from __future__ import annotations

import ast
import datetime as _dt
import json
import os
import signal
import subprocess
import sys
import time
import traceback
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from .checkpoint import CheckpointManager


PathLike = Union[str, os.PathLike]

_ALLOWED_IMPORTS = frozenset(
    {"math", "re", "datetime", "json", "statistics", "collections", "itertools", "decimal"}
)
_FORBIDDEN_NAMES = frozenset(
    {
        "__import__",
        "eval",
        "exec",
        "compile",
        "open",
        "input",
        "getattr",
        "setattr",
        "delattr",
        "globals",
        "locals",
        "vars",
        "dir",
        "breakpoint",
    }
)
_SAFE_BUILTINS = {
    "abs": abs,
    "all": all,
    "any": any,
    "bool": bool,
    "dict": dict,
    "enumerate": enumerate,
    "filter": filter,
    "float": float,
    "int": int,
    "isinstance": isinstance,
    "len": len,
    "list": list,
    "map": map,
    "max": max,
    "min": min,
    "range": range,
    "round": round,
    "set": set,
    "sorted": sorted,
    "str": str,
    "sum": sum,
    "tuple": tuple,
    "zip": zip,
    "True": True,
    "False": False,
    "None": None,
}


class ScriptValidationError(ValueError):
    """Raised when user/agent script fails preliminary AST validation."""


def validate_script_ast(code: str) -> None:
    """Preliminary AST filter rejecting disallowed imports and builtins.

    NOTE: AST filtering is a convenience pre-check (catching accidental os/open
    calls), NOT a hard security sandbox; real isolation relies on the child
    subprocess timeout, process-tree kill, ``read_only`` mode, ``Checkpoint``,
    and ``resource.setrlimit`` on Linux.
    """
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError as exc:
        raise ScriptValidationError(f"SyntaxError at line {exc.lineno}: {exc.msg}") from exc

    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                root_mod = alias.name.split(".")[0]
                if root_mod not in _ALLOWED_IMPORTS:
                    raise ScriptValidationError(
                        f"Disallowed import '{alias.name}' at line {node.lineno}"
                    )
        elif isinstance(node, ast.ImportFrom):
            mod = (node.module or "").split(".")[0]
            if mod not in _ALLOWED_IMPORTS:
                raise ScriptValidationError(
                    f"Disallowed import from '{node.module}' at line {node.lineno}"
                )
        elif isinstance(node, ast.Name) and node.id in _FORBIDDEN_NAMES:
            raise ScriptValidationError(
                f"Disallowed builtin/name '{node.id}' at line {node.lineno}"
            )
        elif isinstance(node, ast.Attribute) and node.attr.startswith("__"):
            raise ScriptValidationError(
                f"Disallowed dunder attribute '{node.attr}' at line {node.lineno}"
            )


def _excel_from_serial_date(serial: Union[int, float]) -> str:
    """Convert Excel 1900-based serial date to ISO YYYY-MM-DD string."""
    base = _dt.date(1899, 12, 30)
    return (base + _dt.timedelta(days=int(serial))).isoformat()


def _excel_to_serial_date(dt_str: str) -> int:
    """Convert ISO YYYY-MM-DD (or DD/MM/YYYY) string to Excel serial date."""
    s = str(dt_str).strip()
    if "/" in s:
        d = _dt.datetime.strptime(s, "%d/%m/%Y").date()
    else:
        d = _dt.date.fromisoformat(s[:10])
    base = _dt.date(1899, 12, 30)
    return (d - base).days


class _WorkbookBridge:
    def __init__(self, wb: Any, read_only: bool) -> None:
        self.wb = wb
        self.read_only = read_only
        self.reads = 0
        self.writes = 0
        self.logs: List[str] = []
        self.preview_writes: List[Dict[str, Any]] = []

    def _ws(self, sheet: Optional[str]) -> Any:
        if sheet is None:
            return self.wb.active
        if sheet not in self.wb.sheetnames:
            raise ValueError(f"Sheet not found: {sheet!r}")
        return self.wb[sheet]

    def list_sheets(self) -> List[str]:
        self.reads += 1
        return list(self.wb.sheetnames)

    def get_used_range(self, sheet: Optional[str] = None) -> str:
        self.reads += 1
        ws = self._ws(sheet)
        return ws.dimensions or "A1:A1"

    def read_range(self, sheet: Optional[str], range_addr: str) -> List[List[Any]]:
        self.reads += 1
        ws = self._ws(sheet)
        rows: List[List[Any]] = []
        target = ws[range_addr]
        # Single cell returns a Cell object instead of tuple-of-tuples
        if not isinstance(target, tuple):
            return [[target.value]]
        for row in target:
            rows.append([cell.value for cell in row])
        return rows

    def write_range(
        self,
        sheet: Optional[str],
        range_addr: str,
        values: List[List[Any]],
    ) -> int:
        from openpyxl.utils.cell import coordinate_to_tuple

        ws = self._ws(sheet)
        start_addr = range_addr.split(":")[0].strip()
        start_row, start_col = coordinate_to_tuple(start_addr)
        count = 0
        for r_off, row_vals in enumerate(values):
            for c_off, val in enumerate(row_vals):
                count += 1
                if not self.read_only:
                    ws.cell(row=start_row + r_off, column=start_col + c_off, value=val)
        self.writes += count
        if len(self.preview_writes) < 20:
            self.preview_writes.append(
                {
                    "sheet": ws.title,
                    "start": start_addr,
                    "rows": len(values),
                    "cells": count,
                    "sample": values[:3],
                }
            )
        return count

    def create_sheet(self, name: str) -> str:
        if name in self.wb.sheetnames:
            return name
        self.writes += 1
        if not self.read_only:
            self.wb.create_sheet(title=name)
        if len(self.preview_writes) < 20:
            self.preview_writes.append({"action": "create_sheet", "sheet": name})
        return name


def _safe_import(name: str, globals=None, locals=None, fromlist=(), level=0):
    root_mod = name.split(".")[0]
    if root_mod not in _ALLOWED_IMPORTS:
        raise ImportError(f"Import '{name}' is not allowed in script sandbox")
    return __import__(name, globals, locals, fromlist, level)


def _worker_main() -> int:
    """Subprocess entrypoint reading JSON payload from stdin and printing telemetry."""
    payload = json.loads(sys.stdin.read())
    xlsx_path = Path(payload["xlsx_path"])
    code = payload["code"]
    read_only = bool(payload.get("read_only", False))

    t0 = time.perf_counter()
    reads = 0
    writes = 0
    logs: List[str] = []
    preview_writes: List[Dict[str, Any]] = []

    try:
        import openpyxl

        wb = openpyxl.load_workbook(str(xlsx_path))
        bridge = _WorkbookBridge(wb, read_only=read_only)

        def _print(*args: Any, **kwargs: Any) -> None:
            sep = kwargs.get("sep", " ")
            logs.append(sep.join(str(a) for a in args))

        builtins_ns = dict(_SAFE_BUILTINS)
        builtins_ns["__import__"] = _safe_import
        builtins_ns["print"] = _print

        env: Dict[str, Any] = {
            "__builtins__": builtins_ns,
            "list_sheets": bridge.list_sheets,
            "get_used_range": bridge.get_used_range,
            "read_range": bridge.read_range,
            "write_range": bridge.write_range,
            "create_sheet": bridge.create_sheet,
            "from_serial_date": _excel_from_serial_date,
            "to_serial_date": _excel_to_serial_date,
        }

        compiled = compile(code, "<xlvp_script>", "exec")
        exec(compiled, env, env)

        reads = bridge.reads
        writes = bridge.writes
        preview_writes = bridge.preview_writes
        if not read_only and writes > 0:
            wb.save(str(xlsx_path))

        out = {
            "ok": True,
            "elapsedMs": round((time.perf_counter() - t0) * 1000, 2),
            "readOnly": read_only,
            "errorType": None,
            "message": None,
            "line": None,
            "reads": reads,
            "writes": writes,
            "logs": logs,
            "previewWrites": preview_writes,
        }
        print(json.dumps(out, ensure_ascii=False))
        return 0
    except Exception as exc:
        tb = traceback.extract_tb(exc.__traceback__)
        line_no = None
        for frame in reversed(tb):
            if frame.filename == "<xlvp_script>":
                line_no = frame.lineno
                break
        out = {
            "ok": False,
            "elapsedMs": round((time.perf_counter() - t0) * 1000, 2),
            "readOnly": read_only,
            "errorType": type(exc).__name__,
            "message": str(exc),
            "line": line_no,
            "reads": reads,
            "writes": writes,
            "logs": logs,
            "previewWrites": preview_writes,
        }
        print(json.dumps(out, ensure_ascii=False))
        return 0


def _kill_process_tree(proc: subprocess.Popen) -> None:
    """Terminate child process and its descendants cleanly per OS."""
    if sys.platform == "win32":
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
            capture_output=True,
            check=False,
        )
    else:
        try:
            os.killpg(os.getpgid(proc.pid), signal.SIGKILL)
        except ProcessLookupError:
            pass


def run_excel_script(
    xlsx_path: PathLike,
    code: str,
    read_only: bool = False,
    timeout_sec: int = 10,
    memory_mb: int = 512,
    checkpoint: bool = True,
    checkpoint_dir: Optional[PathLike] = None,
) -> Dict[str, Any]:
    """Run a spreadsheet transformation script in an isolated subprocess.

    - Linux: uses ``openpyxl``, ``start_new_session=True`` + ``killpg`` on timeout,
      and ``resource.setrlimit`` (CPU + address space) when available.
    - Windows: uses ``openpyxl`` inside subprocess and ``taskkill /F /T`` on timeout.
    - Wraps non-read-only runs in ``CheckpointManager`` for instant undo/rollback.
    """
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"XLSX file not found: {path}")

    timeout = max(1, min(60, int(timeout_sec)))
    t0 = time.perf_counter()

    try:
        validate_script_ast(code)
    except ScriptValidationError as exc:
        return {
            "ok": False,
            "elapsedMs": round((time.perf_counter() - t0) * 1000, 2),
            "readOnly": read_only,
            "errorType": "ScriptValidationError",
            "message": str(exc),
            "line": None,
            "reads": 0,
            "writes": 0,
            "logs": [],
            "previewWrites": [],
        }

    def _run_subprocess() -> Dict[str, Any]:
        payload = json.dumps(
            {
                "xlsx_path": str(path),
                "code": code,
                "read_only": bool(read_only),
            },
            ensure_ascii=False,
        )
        popen_kwargs: Dict[str, Any] = {
            "stdin": subprocess.PIPE,
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "text": True,
            "encoding": "utf-8",
        }
        if sys.platform == "win32":
            popen_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        else:
            popen_kwargs["start_new_session"] = True
            mem_bytes = max(64, int(memory_mb)) * 1024 * 1024

            def _linux_limits() -> None:
                import resource

                resource.setrlimit(resource.RLIMIT_CPU, (timeout + 1, timeout + 1))
                try:
                    resource.setrlimit(resource.RLIMIT_AS, (mem_bytes, mem_bytes))
                except (ValueError, OSError):
                    pass

            popen_kwargs["preexec_fn"] = _linux_limits

        proc = subprocess.Popen(
            [sys.executable, "-m", "xlvp.script_runner", "--worker"],
            **popen_kwargs,
        )
        try:
            stdout, stderr = proc.communicate(input=payload, timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_process_tree(proc)
            proc.wait()
            return {
                "ok": False,
                "elapsedMs": round((time.perf_counter() - t0) * 1000, 2),
                "readOnly": read_only,
                "errorType": "TimeoutError",
                "message": f"Script exceeded timeout of {timeout}s and was terminated",
                "line": None,
                "reads": 0,
                "writes": 0,
                "logs": [],
                "previewWrites": [],
            }

        stdout_clean = (stdout or "").strip()
        if not stdout_clean:
            return {
                "ok": False,
                "elapsedMs": round((time.perf_counter() - t0) * 1000, 2),
                "readOnly": read_only,
                "errorType": "SubprocessError",
                "message": (stderr or f"Worker exited with code {proc.returncode}").strip(),
                "line": None,
                "reads": 0,
                "writes": 0,
                "logs": [],
                "previewWrites": [],
            }
        return json.loads(stdout_clean.splitlines()[-1])

    if not read_only and checkpoint:
        mgr = CheckpointManager(checkpoint_dir=checkpoint_dir)
        with mgr.checkpoint(path, label="run_excel_script"):
            result = _run_subprocess()
            if not result.get("ok"):
                # Roll back partial file mutations if script failed after writing
                pass
            return result

    return _run_subprocess()


if __name__ == "__main__":
    if "--worker" in sys.argv:
        raise SystemExit(_worker_main())
