"""Định dạng có điều kiện chuyên sâu: Data Bars mềm mại, Color Scales, cảnh báo rủi ro."""
from openpyxl.formatting.rule import DataBarRule

def add_soft_data_bars(ws, range_str: str, color_hex: str = "4F81BD"):
    rule = DataBarRule(start_type='num', start_value=0, end_type='max', color=color_hex, showValue="None", minLength=None, maxLength=None)
    ws.conditional_formatting.add(range_str, rule)
    return ws
