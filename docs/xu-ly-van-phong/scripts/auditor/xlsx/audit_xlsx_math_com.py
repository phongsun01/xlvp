"""Kiểm định toán học: Excel COM tính lại toàn bộ DAG rồi đối soát với giá trị đệm đã lưu trong file
(Delta = 0.00%). Không có Excel COM thì chuyển sang recalc.py (LibreOffice / kiểm tĩnh)."""
import os, sys, json
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def audit_math_com(xlsx_path: Path, tol: float = 1e-9):
    import openpyxl
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError:
        from recalc import audit_excel_formulas
        code = audit_excel_formulas(str(xlsx_path))
        return code == 0, {"engine": "recalc.py", "exit_code": code}
    cached = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    formulas = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
    deltas, missing, checked = [], [], 0
    try:
        wb = xl.Workbooks.Open(os.path.abspath(str(xlsx_path)), ReadOnly=True)
        xl.CalculateFull()
        for ws in formulas.worksheets:
            sh = wb.Worksheets(ws.title)
            for row in ws.iter_rows():
                for c in row:
                    if not (isinstance(c.value, str) and c.value.startswith("=")):
                        continue
                    checked += 1
                    live = sh.Range(c.coordinate).Value
                    old = cached[ws.title][c.coordinate].value
                    if isinstance(live, (int, float)) and isinstance(old, (int, float)):
                        if abs(live - old) > tol * max(1.0, abs(live)):
                            deltas.append({"cell": f"{ws.title}!{c.coordinate}", "cached": old, "excel": live})
                    elif old is None and live is not None:
                        missing.append(f"{ws.title}!{c.coordinate}")
        wb.Close(False)
    finally:
        xl.Quit()
    detail = {"engine": "excel_com", "formulas_checked": checked,
              "delta_count": len(deltas), "deltas": deltas[:20],
              "missing_cached_values": len(missing), "missing_examples": missing[:10]}
    if missing:
        detail["advisory"] = ("File chưa lưu giá trị đệm cho công thức: trình xem không tính lại (preview, điện thoại) "
                              "sẽ hiện ô trống. Dùng xlsx_precomputed_evaluator.inject_precomputed_value khi tạo sinh.")
    return not deltas, detail


if __name__ == "__main__":
    ok, detail = audit_math_com(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
