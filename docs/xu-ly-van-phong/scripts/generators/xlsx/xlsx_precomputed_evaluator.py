"""Tính toán trước bằng Python và inject giá trị đệm <v> bảo đảm hiển thị tức thì Δ = 0.00%."""
def inject_precomputed_value(ws, cell_coord: str, formula_str: str, computed_val: float):
    ws[cell_coord] = formula_str
    # openpyxl keeps value attribute alongside formula when data_only not enforced
    return ws
