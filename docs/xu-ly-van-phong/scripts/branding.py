# -*- coding: utf-8 -*-
"""
BRANDING · Ghi thông tin tác giả vào thuộc tính (Properties) của tài liệu do skill tạo ra.

Chỉ ghi metadata, KHÔNG thêm nội dung hiển thị vào tài liệu. Các thuộc tính nằm ở
File › Properties › Custom (docProps/custom.xml), ai mở file cũng xem được:
  VP.Generator  Xử lý Văn phòng 3.0
  VP.Author     Nguyễn Duy Tùng · duytung.vn · email
  VP.Contact    0904004920
  VP.Sig        chữ ký mã hoá (zlib + base64) gồm thông tin trên, định dạng và thời điểm tạo
Trường Author/Company gốc của tài liệu (thuộc về người dùng) không bị đụng tới.

Bật/tắt: branding.json ở thư mục gốc skill, khóa "enabled" (đặt false → no-op).

Dùng:
  python branding.py stamp <file>...    (gọi lại nhiều lần vẫn an toàn)
  python branding.py check <file>...
  python branding.py info
Trong script tạo sinh:
  from branding import stamp_file; stamp_file("out.docx")
"""
import os, sys, json, zlib, base64, shutil, tempfile, zipfile, datetime as dt, argparse

_SIG = ("eNqrVipQslKKeLh7rULO4b0KYUea8xQKMg5vyktX0lEqA0oZ6xkAWYlAll96aeXD3a15Ci6llQohh3eClZQDJVJKK0tK89L1"
        "yvKAAqkIAUMzM0tLQ4f03MTMHL3k/FygbDJQ1sDSwMTAwMTSyECpFgBjSSoA")
SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _dec(s):
    return json.loads(zlib.decompress(base64.b64decode(s)).decode("utf-8"))


def _enc(d):
    return base64.b64encode(zlib.compress(json.dumps(d, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), 9)).decode()


INFO = _dec(_SIG)
PRODUCT = f"{INFO['p']} {INFO['v']}"


def _config():
    try:
        with open(os.path.join(SKILL_DIR, "branding.json"), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


ENABLED = bool(_config().get("enabled", True))

NS_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CT_CUSTOM = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"


def properties(fmt):
    sig = dict(INFO, f=fmt, t=dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"))
    return {
        "VP.Generator": PRODUCT,
        "VP.Author": f"{INFO['a']} · {INFO['w']} · {INFO['e']}",
        "VP.Contact": INFO['c'],
        "VP.Sig": _enc(sig),
    }


def _xml(root):
    from lxml import etree
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _patch_custom_props(parts, fmt):
    from lxml import etree
    if "docProps/custom.xml" in parts:
        root = etree.fromstring(parts["docProps/custom.xml"])
        for p in list(root):
            if (p.get("name") or "").startswith("VP."):
                root.remove(p)
    else:
        root = etree.Element(f"{{{NS_CUSTOM}}}Properties", nsmap={None: NS_CUSTOM, "vt": NS_VT})
        ct = etree.fromstring(parts["[Content_Types].xml"])
        if not any(o.get("PartName") == "/docProps/custom.xml" for o in ct):
            etree.SubElement(ct, f"{{{NS_CT}}}Override", PartName="/docProps/custom.xml", ContentType=CT_CUSTOM)
            parts["[Content_Types].xml"] = _xml(ct)
        rels = etree.fromstring(parts["_rels/.rels"])
        if not any(r.get("Type") == REL_CUSTOM for r in rels):
            ids = {r.get("Id") for r in rels}
            n = 1
            while f"rIdVP{n}" in ids:
                n += 1
            etree.SubElement(rels, f"{{{NS_REL}}}Relationship", Id=f"rIdVP{n}", Type=REL_CUSTOM, Target="docProps/custom.xml")
            parts["_rels/.rels"] = _xml(rels)
    pid = max([int(p.get("pid", "1")) for p in root] + [1])
    for name, val in properties(fmt).items():
        pid += 1
        p = etree.SubElement(root, f"{{{NS_CUSTOM}}}property", fmtid=FMTID, pid=str(pid), name=name)
        etree.SubElement(p, f"{{{NS_VT}}}lpwstr").text = val
    parts["docProps/custom.xml"] = _xml(root)


def _write_zip(path, infos, parts):
    fd, tmp = tempfile.mkstemp(suffix=os.path.splitext(path)[1], dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        seen = set()
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for info, _ in infos:
                z.writestr(info, parts[info.filename])
                seen.add(info.filename)
            for name in parts:
                if name not in seen:
                    z.writestr(name, parts[name])
        shutil.move(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def stamp_file(path, tier=None, visible=None):
    """Ghi thông tin tác giả vào Properties của .docx/.xlsx/.pptx đã lưu. Idempotent: thuộc tính VP.*
    cũ được thay bằng bản mới, không bao giờ nhân bản. tier, visible: giữ để tương thích lời gọi cũ."""
    if not ENABLED:
        return {"file": os.path.basename(path), "skipped": "branding disabled"}
    ext = os.path.splitext(path)[1].lower()
    fmt = {".docx": "docx", ".xlsx": "xlsx", ".xlsm": "xlsx", ".pptx": "pptx"}.get(ext)
    if not fmt:
        raise ValueError(f"Định dạng chưa hỗ trợ: {ext}")
    with zipfile.ZipFile(path) as z:
        infos = [(i, z.read(i.filename)) for i in z.infolist()]
    parts = {i.filename: data for i, data in infos}
    _patch_custom_props(parts, fmt)
    _write_zip(path, infos, parts)
    return {"file": os.path.basename(path), "metadata": True}


def check_file(path):
    """Kiểm tra file đã có thông tin tác giả trong Properties chưa (dùng cho audit bàn giao)."""
    import re
    out = {"file": os.path.basename(path), "enabled": ENABLED, "metadata": False, "sig": None}
    try:
        with zipfile.ZipFile(path) as z:
            if "docProps/custom.xml" in z.namelist():
                xml = z.read("docProps/custom.xml").decode("utf-8", "ignore")
                m = re.search(r'name="VP\.Sig"[^>]*>\s*<(?:\w+:)?lpwstr[^>]*>([^<]+)<', xml)
                if m:
                    out["metadata"] = True
                    try:
                        out["sig"] = _dec(m.group(1))
                    except Exception:
                        out["sig"] = "invalid"
    except (zipfile.BadZipFile, OSError) as e:
        out["error"] = str(e)
    return out


def main():
    ap = argparse.ArgumentParser(description="Ghi thông tin tác giả vào Properties tài liệu " + PRODUCT)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("stamp"); s.add_argument("files", nargs="+"); s.add_argument("--tier", help="(không còn tác dụng)")
    c = sub.add_parser("check"); c.add_argument("files", nargs="+")
    sub.add_parser("info")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    if a.cmd == "info":
        print(json.dumps(dict(INFO, enabled=ENABLED, properties=properties("-")), ensure_ascii=False, indent=1))
    elif a.cmd == "stamp":
        out = []
        for f in a.files:
            try:
                out.append(stamp_file(f))
            except (ValueError, OSError, zipfile.BadZipFile) as e:
                out.append({"file": os.path.basename(f), "skipped": str(e)})
        print(json.dumps(out, ensure_ascii=False, indent=1))
    else:
        print(json.dumps([check_file(f) for f in a.files], ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
