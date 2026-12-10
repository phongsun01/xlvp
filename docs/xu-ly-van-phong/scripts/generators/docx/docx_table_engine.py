"""Động cơ bảng biểu công thái học: P95 Soft-Clamping, cantSplit, tblHeader và xoay Section Landscape."""
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
import numpy as np

def apply_p95_soft_clamping(raw_lengths, max_margin_dxa=8900):
    p95 = float(np.percentile(raw_lengths, 95))
    clamped = [p95 + 10.0 * np.tanh((x - p95) / 10.0) if x > p95 else x for x in raw_lengths]
    total = sum(clamped)
    widths_dxa = [int(w / total * max_margin_dxa) for w in clamped]
    diff = max_margin_dxa - sum(widths_dxa)
    widths_dxa[-1] += diff
    return widths_dxa

def apply_table_safety(table):
    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if i == 0:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    return table
