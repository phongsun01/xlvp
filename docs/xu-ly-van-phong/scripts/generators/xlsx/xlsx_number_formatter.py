"""Gán mask định dạng số học: Tiền tệ, tỷ lệ %, ngày tháng, số âm kế toán."""
def apply_number_formats(cell, format_type: str = "currency"):
    masks = {
        "currency": '#,##0 "₫"',
        "percent": "0.0%",
        "date": "DD/MM/YYYY",
        "accounting": '#,##0;[Red](#,##0);"-"'
    }
    cell.number_format = masks.get(format_type, "@")
    return cell
