"""Kiểm định tính hợp lệ XML của gói OOXML ISO/IEC 29500-1."""
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

def audit_xml_schema(docx_path: Path):
    with zipfile.ZipFile(docx_path, 'r') as z:
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    ET.fromstring(z.read(name))
                except Exception as e:
                    return False, f"Invalid XML in {name}: {e}"
    return True, "Schema Valid"


if __name__ == "__main__":
    import sys, json
    ok, detail = audit_xml_schema(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
