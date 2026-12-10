"""Bóc tách Slide Master, Slide Layouts, Theme colors và Typography styles."""
from pptx import Presentation
from pathlib import Path

def inspect_masters(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    masters = []
    for sm in prs.slide_masters:
        layouts = [l.name for l in sm.slide_layouts]
        masters.append({"layouts": layouts})
    return {"slide_masters_count": len(prs.slide_masters), "masters": masters}
