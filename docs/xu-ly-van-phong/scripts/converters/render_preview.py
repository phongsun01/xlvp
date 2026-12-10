"""Render Preview: Extracts PDF and renders 2x PNG images for visual inspection."""
import sys
from pathlib import Path
try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

def render_pdf_to_images(pdf_path: Path, output_dir: Path, dpi: int = 150):
    if not fitz:
        raise ImportError("PyMuPDF (fitz) is required for PDF rendering.")
    pdf_path = Path(pdf_path).resolve()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    
    doc = fitz.open(str(pdf_path))
    images = []
    zoom = dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        out_file = output_dir / f"{pdf_path.stem}_page_{i+1}.png"
        pix.save(str(out_file))
        images.append(out_file)
    return images

if __name__ == "__main__":
    if len(sys.argv) > 2:
        render_pdf_to_images(Path(sys.argv[1]), Path(sys.argv[2]))
