"""LibreOffice Headless Bridge for Cross-Platform Document Conversion."""
import subprocess
import sys
from pathlib import Path

def convert_to_pdf(input_path: Path, output_dir: Path = None) -> Path:
    input_path = Path(input_path).resolve()
    if output_dir is None:
        output_dir = input_path.parent
    else:
        output_dir = Path(output_dir).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
    
    cmd = ["soffice", "--headless", "--convert-to", "pdf", str(input_path), "--outdir", str(output_dir)]
    res = subprocess.run(cmd, capture_output=True, text=True)
    expected_pdf = output_dir / f"{input_path.stem}.pdf"
    if expected_pdf.exists():
        return expected_pdf
    raise RuntimeError(f"Soffice conversion failed: {res.stderr}")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        out = convert_to_pdf(Path(sys.argv[1]))
        print(f"Converted: {out}")
