# -*- coding: utf-8 -*-
"""
SƠ ĐỒ & BIỂU ĐỒ RASTER CHO DOCX (vẽ bằng Pillow + font TrueType có đủ glyph tiếng Việt).
- Vẽ ở hệ số 2x (Retina) để in sắc nét.
- Mọi chuỗi chữ được ghi lại -> style_gate.glyph_missing() kiểm cmap = 0 ký tự thiếu.
- Đường nối gãy góc 90°, nét đồng nhất, có mũi tên; không bo tròn (Lacuna); khối trọng tâm lớn hơn.
"""
import os, math
from PIL import Image, ImageDraw, ImageFont
import project_data as D
from style_profiles import PROFILES, fmt_num, fmt_pct

S = 2  # scale


def hexc(h):
    h = h.lstrip("#"); return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


class Canvas:
    def __init__(self, w, h, prof):
        self.p = prof["diagram"]; self.prof = prof
        self.img = Image.new("RGB", (w * S, h * S), hexc(self.p["bg"]))
        self.d = ImageDraw.Draw(self.img)
        self.strings = []
        self._fonts = {}
        self.tboxes = []   # (x0,y0,x1,y1) của chữ
        self.rboxes = []   # (x0,y0,x1,y1) của khối

    def font(self, size, bold=False):
        k = (size, bold)
        if k not in self._fonts:
            self._fonts[k] = ImageFont.truetype(self.p["ttf_bold"] if bold else self.p["ttf"], int(size * S))
        return self._fonts[k]

    def wrap(self, text, size, width, bold=False):
        f = self.font(size, bold); lines = []
        for para in text.split("\n"):
            cur = ""
            for w in para.split(" "):
                t = (cur + " " + w).strip()
                if f.getlength(t) <= width * S or not cur:
                    cur = t
                else:
                    lines.append(cur); cur = w
            lines.append(cur)
        return lines

    def text(self, x, y, text, size=11, bold=False, color=None, anchor="la", width=None, align="left", lh=1.25):
        """Vẽ chữ; nếu có width thì tự xuống dòng theo độ rộng đo thật. Trả về chiều cao đã dùng."""
        color = hexc(color or self.p["ink"])
        self.strings.append(text)
        f = self.font(size, bold)
        lines = self.wrap(text, size, width, bold) if width else text.split("\n")
        yy = y * S
        for ln in lines:
            if width and align == "center":
                xx = x * S + (width * S - f.getlength(ln)) / 2
            elif width and align == "right":
                xx = x * S + width * S - f.getlength(ln)
            else:
                xx = x * S
            self.d.text((xx, yy), ln, font=f, fill=color)
            bb = self.d.textbbox((xx, yy), ln, font=f)
            self.tboxes.append(tuple(v / S for v in bb))
            yy += size * S * lh
        return (yy - y * S) / S

    def rect(self, x, y, w, h, fill=None, outline=None, width=None, chamfer=0):
        width = (width or self.p["line_w"]) * S
        self.rboxes.append((x, y, x + w, y + h))
        pts = [(x, y), (x + w - chamfer, y), (x + w, y + chamfer), (x + w, y + h), (x, y + h)] if chamfer else \
              [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
        pts = [(a * S, b * S) for a, b in pts]
        self.d.polygon(pts, fill=hexc(fill) if fill else None)
        if outline:
            self.d.line(pts + [pts[0]], fill=hexc(outline), width=int(width), joint="curve")

    def line(self, pts, color=None, width=None, arrow=True, dash=False):
        color = hexc(color or self.p["ink"]); width = int((width or self.p["line_w"]) * S)
        P = [(a * S, b * S) for a, b in pts]
        if dash:
            for (x0, y0), (x1, y1) in zip(P, P[1:]):
                L = math.hypot(x1 - x0, y1 - y0); n = int(L // (8 * S))
                for k in range(0, n, 2):
                    a, b = k / n, min(1, (k + 1) / n)
                    self.d.line([(x0 + (x1 - x0) * a, y0 + (y1 - y0) * a), (x0 + (x1 - x0) * b, y0 + (y1 - y0) * b)], fill=color, width=width)
        else:
            self.d.line(P, fill=color, width=width, joint="curve")
        if arrow:
            (x0, y0), (x1, y1) = P[-2], P[-1]
            ang = math.atan2(y1 - y0, x1 - x0); L = 9 * S
            a1 = (x1 - L * math.cos(ang - 0.42), y1 - L * math.sin(ang - 0.42))
            a2 = (x1 - L * math.cos(ang + 0.42), y1 - L * math.sin(ang + 0.42))
            self.d.polygon([(x1, y1), a1, a2], fill=color)

    def collisions(self):
        """AABB: chữ đè chữ, hoặc chữ cắt ngang viền khối (không nằm trọn trong khối)."""
        n = 0; ex = []
        T = self.tboxes
        def inter(a, b):
            return min(a[2], b[2]) - max(a[0], b[0]) > 1 and min(a[3], b[3]) - max(a[1], b[1]) > 1
        def inside(a, b):
            return a[0] >= b[0] - 0.5 and a[1] >= b[1] - 0.5 and a[2] <= b[2] + 0.5 and a[3] <= b[3] + 0.5
        for i in range(len(T)):
            for j in range(i + 1, len(T)):
                if inter(T[i], T[j]):
                    n += 1; ex.append(("text-text", i, j))
            for r in self.rboxes:
                if inter(T[i], r) and not inside(T[i], r):
                    n += 1; ex.append(("text-box", i))
        return n, ex[:5]

    def save(self, path):
        self.img.save(path, dpi=(300, 300))
        n, ex = self.collisions()
        return {"path": path, "strings": self.strings, "ttf": [self.p["ttf"], self.p["ttf_bold"]], "collisions": n, "coll_ex": ex}


# ----------------------------------------------------------------------------- 1. Quy trình
def diagram_process(tier, path):
    P = PROFILES[tier]; c = Canvas(1200, 380, P); pd = P["diagram"]
    steps = [("01", "Nhiệm vụ quy hoạch", "Phê duyệt phạm vi, chỉ tiêu"),
             ("02", "Khảo sát hiện trạng", "Địa hình 1/500, địa chất, GIS"),
             ("03", "Lập đồ án 1/500", "Tổ chức không gian, hạ tầng"),
             ("04", "Lấy ý kiến cộng đồng", "Công bố, tổng hợp góp ý"),
             ("05", "Thẩm định, phê duyệt", "Hội đồng thẩm định cấp huyện"),
             ("06", "Công bố, cắm mốc", "Bàn giao hồ sơ, quản lý")]
    title = "Quy trình lập và phê duyệt đồ án quy hoạch chi tiết tỷ lệ 1/500"
    c.text(40, 26, title, 17, True)
    c.line([(40, 60), (1160, 60)], color=pd["ink"], width=1, arrow=False)
    bw, bh, gap, y0 = 168, 140, 22, 90
    for i, (n, t1, t2) in enumerate(steps):
        x = 40 + i * (bw + gap)
        key = (i == 2)  # khối trọng tâm
        fill = pd.get("accent") if (key and tier != "A") else pd["fill"]
        ink = "FFFFFF" if (key and tier != "A") else pd["ink"]
        c.rect(x, y0, bw, bh + (24 if key else 0), fill=fill, outline=pd["ink"], width=2 if key else 1.5,
               chamfer=14 if tier == "C" else 0)
        c.text(x + 14, y0 + 12, n, 22, True, color=(pd.get("accent2", pd["ink"]) if not key else ink) if tier != "A" else ink)
        c.text(x + 14, y0 + 48, t1, 13, True, color=ink, width=bw - 28)
        c.text(x + 14, y0 + 98, t2, 11, False, color=ink, width=bw - 28)
        if i < len(steps) - 1:
            yy = y0 + bh / 2
            c.line([(x + bw + 2, yy), (x + bw + gap - 2, yy)], color=pd["ink"], width=2)
    # phản hồi vòng lặp: 05 -> 03 (gãy góc 90°)
    x3 = 40 + 2 * (bw + gap) + bw / 2; x5 = 40 + 4 * (bw + gap) + bw / 2; yb = y0 + bh + 60
    c.line([(x5, y0 + bh), (x5, yb), (x3, yb), (x3, y0 + bh + 26)], color=pd.get("accent2", pd["ink"]), width=2, dash=True)
    c.text(x3 + 20, yb + 8, "Điều chỉnh theo ý kiến thẩm định (nếu có)", 11, False, width=420)
    return c.save(path)


# ----------------------------------------------------------------------------- 2. Phân khu (Donut Chart & Card Grid chuyên sâu)
def diagram_zoning(tier, path):
    P = PROFILES[tier]; pd = P["diagram"]; ns = P["number_style"]
    W_IMG, H_IMG = 1200, 520
    c = Canvas(W_IMG, H_IMG, P)
    
    # Bảng màu chuẩn quy hoạch theo QCVN 01:2021/BXD
    PALETTE_MAP = {
        "A": {
            "ONT": "F59E0B", "GT": "64748B", "CX": "10B981", "OCC": "EA580C",
            "CCDT": "DC2626", "GD": "EC4899", "TM": "8B5CF6", "HTKT": "0284C7"
        },
        "B": {
            "ONT": "D98E04", "GT": "52606D", "CX": "0F5B66", "OCC": "EA580C",
            "CCDT": "DC2626", "GD": "7FB5BB", "TM": "3B8A93", "HTKT": "1F2933"
        },
        "C": {
            "ONT": "F59E0B", "GT": "64748B", "CX": "10B981", "OCC": "EA580C",
            "CCDT": "EF4444", "GD": "EC4899", "TM": "8B5CF6", "HTKT": "0284C7"
        }
    }
    colors = PALETTE_MAP[tier]

    # 1. Thanh tiêu đề phụ (Sub-header banner)
    c.rect(30, 16, 1140, 36, fill=pd["fill"], outline=pd["ink"], width=1.5)
    banner_txt = f"QUY HOẠCH CHI TIẾT TỶ LỆ 1/500  ·  TỔNG DIỆN TÍCH: {fmt_num(D.PROJECT['area_ha'], 2, ns)} HA  ·  QUY MÔ DÂN SỐ: {fmt_num(D.PROJECT['population'], 0, ns)} NGƯỜI"
    c.text(30, 26, banner_txt, 11, bold=True, color=pd["ink"], width=1140, align="center")

    total = D.PROJECT["area_ha"]
    items = sorted(D.LAND_USE, key=lambda r: -r[2])

    # 2. Donut Chart bên trái (tâm 210, 280, R=140, r=80)
    cx, cy, R_out, R_in = 210, 280, 140, 80
    start_deg = -90.0
    for code, name, area, dens, hgt in items:
        sweep = (area / total) * 360.0
        end_deg = start_deg + sweep
        # Vẽ lát quạt ngoài bằng Pillow
        bbox = [(cx - R_out) * S, (cy - R_out) * S, (cx + R_out) * S, (cy + R_out) * S]
        fill_col = hexc(colors[code])
        c.d.pieslice(bbox, start=start_deg, end=end_deg, fill=fill_col, outline=hexc(pd["bg"]), width=int(2*S))
        start_deg = end_deg

    # Lỗ rỗng trong của Donut
    inner_bbox = [(cx - R_in) * S, (cy - R_in) * S, (cx + R_in) * S, (cy + R_in) * S]
    c.d.ellipse(inner_bbox, fill=hexc(pd["bg"]), outline=hexc(pd["ink"]), width=int(1.5*S))
    
    # Chữ ở tâm Donut
    c.text(cx - R_in, cy - 22, f"{fmt_num(total, 1, ns)} ha", 16, bold=True, color=pd["ink"], width=2*R_in, align="center")
    c.text(cx - R_in, cy + 6, "100 %", 12, bold=False, color=pd["ink"], width=2*R_in, align="center")

    # 3. Card Grid 8 phân khu bên phải (2 cột x 4 hàng)
    card_x0 = 420
    card_w = 360
    card_h = 92
    gap_x = 20
    gap_y = 12
    card_y0 = 70

    for idx, (code, name, area, dens, hgt) in enumerate(items):
        col_i = idx // 4   # 0 hoặc 1
        row_i = idx % 4    # 0, 1, 2, 3
        x = card_x0 + col_i * (card_w + gap_x)
        y = card_y0 + row_i * (card_h + gap_y)

        # Khung card
        c.rect(x, y, card_w, card_h, fill=pd["fill"], outline=pd["ink"], width=1.5)

        # Badge màu mã hiệu (bên trái card)
        badge_w = 54
        c.rect(x, y, badge_w, card_h, fill=colors[code], outline=pd["ink"], width=1.5)
        # Chữ mã hiệu màu trắng hoặc đen tùy độ sáng
        is_dark = sum(hexc(colors[code])) < 420
        c.text(x, y + 34, code, 13, bold=True, color="FFFFFF" if is_dark else "000000", width=badge_w, align="center")

        # Nội dung chi tiết bên phải badge
        tx = x + badge_w + 12
        tw = card_w - badge_w - 20
        # Dòng 1: Tên chức năng
        c.text(tx, y + 8, name, 12, bold=True, color=pd["ink"], width=tw)
        # Dòng 2: Diện tích & Tỷ lệ
        pct_val = fmt_pct(area / total, 1, ns)
        area_val = f"{fmt_num(area, 2, ns)} ha"
        c.text(tx, y + 34, f"Diện tích: {area_val} ({pct_val})", 11.5, bold=False, color=pd["ink"], width=tw)
        # Dòng 3: Mật độ & Tầng cao
        dens_txt = f"Mật độ: {dens} %" if dens > 0 else "Mật độ: —"
        hgt_txt = f"Tầng cao: {hgt}" if hgt != "—" else "Tầng cao: —"
        c.text(tx, y + 58, f"{dens_txt}  ·  {hgt_txt}", 11, bold=False, color="4B5563" if tier != "A" else "222222", width=tw)

    # 4. Chân sơ đồ: Ghi chú tiêu chuẩn
    c.text(30, 490, "Ghi chú: Cơ cấu sử dụng đất và mật độ xây dựng tuân thủ Quy chuẩn kỹ thuật quốc gia QCVN 01:2021/BXD về Quy hoạch xây dựng.", 9.5, bold=False, color="6B7280" if tier != "A" else "000000", width=1140)

    return c.save(path)


# ----------------------------------------------------------------------------- 3. Mạng thoát nước mưa
def diagram_drainage(tier, path):
    P = PROFILES[tier]; c = Canvas(1200, 470, P); pd = P["diagram"]; ns = P["number_style"]
    c.text(40, 26, "Sơ đồ nguyên lý mạng thoát nước mưa về hồ điều hòa trung tâm", 17, True)
    hy = {h["seg"]: h for h in D.HYDRO}
    NW, NH = 76, 40
    def node(x, y, label, key=False):
        w, h = (NW, NH) if not key else (180, 110)
        fill = (pd.get("accent") if tier != "A" else pd["fill2"]) if key else pd["fill"]
        ink = "FFFFFF" if key and tier != "A" else pd["ink"]
        c.rect(x - w / 2, y - h / 2, w, h, fill=fill, outline=pd["ink"], width=2 if key else 1.5, chamfer=10 if tier == "C" else 0)
        c.text(x - w / 2, y - (9 if not key else 24), label, 13 if not key else 15, True, color=ink, width=w, align="center")
    step = 158
    xs = [80 + k * step for k in range(6)]
    lake = (1090, 255)
    acc2 = pd.get("accent2", pd["ink"]) if tier != "A" else pd["ink"]
    for row, (prefix, segs, y) in enumerate((("C", ["C1-C2", "C2-C3", "C3-C4", "C4-C5", "C5-C6", "C6-HĐH"], 140),
                                              ("D", ["D1-D2", "D2-D3", "D3-D4", "D4-HĐH"], 370))):
        n = len(segs)
        for i in range(n):
            node(xs[i], y, f"{prefix}{i + 1}")
            h = hy[segs[i]]
            x_from = xs[i] + NW / 2 + 2
            if i < n - 1:
                x_to = xs[i + 1] - NW / 2 - 2
                c.line([(x_from, y), (x_to, y)], width=2)
            else:
                x_to = lake[0] - 50
                c.line([(x_from, y), (x_to, y), (x_to, lake[1] + (-57 if row == 0 else 57))], width=2)
            lw = min(step - NW - 6, x_to - x_from - 4)
            c.text(x_from + 2, y - 44, f"D{h['D']}", 11, True, color=acc2, width=lw, align="center")
            c.text(x_from + 2, y - 26, f"{fmt_num(h['Q'], 0, ns)} l/s", 10, False, width=lw, align="center")
    node(lake[0], lake[1], "HỒ ĐIỀU HÒA\n25 ha", key=True)
    c.text(40, 430, "Ghi chú: D – đường kính cống (mm); số dưới đường kính là lưu lượng tính toán của đoạn cống (l/s), tính theo phương pháp cường độ giới hạn.", 10.5, False, color=pd["ink"], width=1120)
    return c.save(path)


# ----------------------------------------------------------------------------- 4. Sơ đồ tổ chức
def diagram_org(tier, path):
    P = PROFILES[tier]; c = Canvas(1200, 470, P); pd = P["diagram"]
    c.text(40, 26, "Mô hình tổ chức quản lý dự án (Ban QLDA chuyên trách)", 17, True)
    def box(x, y, w, h, t1, t2, key=False):
        fill = (pd.get("accent") if tier != "A" else pd["fill2"]) if key else pd["fill"]
        ink = "FFFFFF" if key and tier != "A" else pd["ink"]
        c.rect(x, y, w, h, fill=fill, outline=pd["ink"], width=2 if key else 1.5, chamfer=10 if tier == "C" else 0)
        c.text(x, y + 12, t1, 13, True, color=ink, width=w, align="center")
        c.text(x + 8, y + 36, t2, 10.5, False, color=ink, width=w - 16, align="center")
    box(470, 80, 260, 70, "CHỦ ĐẦU TƯ", "Công ty CP Đầu tư Đô thị Hồ Xanh", key=True)
    box(470, 200, 260, 70, "BAN QUẢN LÝ DỰ ÁN", "Giám đốc dự án và 4 phòng chức năng")
    c.line([(600, 150), (600, 200)], width=2)
    subs = [("Kỹ thuật – Thiết kế", "BIM, thẩm tra, giám sát"), ("Kế hoạch – Hợp đồng", "Tiến độ, đấu thầu, thanh toán"),
            ("Tài chính – Kế toán", "Dòng tiền, quyết toán"), ("An toàn – Môi trường", "HSE, quan trắc")]
    xs = [40, 330, 620, 910]
    c.line([(600, 270), (600, 300)], width=2, arrow=False)
    c.line([(xs[0] + 125, 300), (xs[-1] + 125, 300)], width=2, arrow=False)
    for x, (t1, t2) in zip(xs, subs):
        c.line([(x + 125, 300), (x + 125, 330)], width=2)
        box(x, 330, 250, 80, t1, t2)
    # tư vấn giám sát – nét đứt (quan hệ phối hợp)
    box(910, 80, 250, 70, "TƯ VẤN GIÁM SÁT", "Độc lập, báo cáo Chủ đầu tư")
    c.line([(730, 115), (910, 115)], width=1.5, dash=True, color=pd.get("accent2", pd["ink"]))
    return c.save(path)


# ----------------------------------------------------------------------------- 5. Biểu đồ cơ cấu TMĐT (thanh ngang)
def chart_tmdt(tier, path):
    P = PROFILES[tier]; c = Canvas(1200, 520, P); pd = P["diagram"]; ns = P["number_style"]
    c.text(40, 26, "Cơ cấu tổng mức đầu tư (tỷ đồng)", 17, True)
    rows = sorted([(r[1], r[2] / 1000) for r in D.TMDT], key=lambda t: -t[1])
    mx = max(v for _, v in rows); x0, w = 470, 600; y = 80; bh = 34; gap = 16
    for name, v in rows:
        c.text(40, y + 7, name, 12, False, width=410, align="right")
        L = w * v / mx
        fill = P["color"].get("ibcs_ac", pd.get("accent", "000000")) if tier == "C" else (pd.get("accent") if tier == "B" else "595959")
        c.rect(x0, y, L, bh, fill=fill, outline=None)
        c.text(x0 + L + 10, y + 7, fmt_num(v, 1, ns), 12, True)
        y += bh + gap
    c.line([(x0, 72), (x0, y - gap + 6)], width=1.5, arrow=False)
    c.text(40, y + 6, f"Tổng: {fmt_num(D.TMDT_TOTAL / 1000, 1, ns)} tỷ đồng", 12, True)
    return c.save(path)


# ----------------------------------------------------------------------------- 6. Dòng tiền + lũy kế
def chart_cashflow(tier, path):
    P = PROFILES[tier]; c = Canvas(1200, 560, P); pd = P["diagram"]; ns = P["number_style"]
    c.text(40, 26, "Dòng tiền thuần hằng năm và lũy kế (tỷ đồng)", 17, True)
    ncf = [x / 1000 for x in D.NCF]; cum = []; s = 0
    for v in ncf: s += v; cum.append(s)
    lo, hi = min(min(ncf), min(cum)), max(max(ncf), max(cum))
    X0, Y0, W, H = 110, 80, 1040, 400
    def yv(v): return Y0 + H * (hi - v) / (hi - lo)
    for k in range(-3000, 5001, 1000):
        if lo <= k <= hi:
            c.line([(X0, yv(k)), (X0 + W, yv(k))], color=P["color"]["rule"] if tier != "A" else "BFBFBF", width=1, arrow=False)
            c.text(30, yv(k) - 8, fmt_num(k, 0, ns), 10.5, False, width=70, align="right")
    c.line([(X0, yv(0)), (X0 + W, yv(0))], width=2, arrow=False)
    n = len(ncf); slot = W / n; bw = slot * 0.55
    pos = P["color"]["pos"] if tier != "A" else "404040"; neg = P["color"]["neg"] if tier != "A" else "A6A6A6"
    pts = []
    for i, v in enumerate(ncf):
        x = X0 + i * slot + (slot - bw) / 2
        y1, y2 = sorted([yv(0), yv(v)])
        c.rect(x, y1, bw, max(1, y2 - y1), fill=pos if v >= 0 else neg)
        c.text(x - 10, (y1 - 20) if v >= 0 else (y2 + 4), fmt_num(v, 0, ns), 10, True, width=bw + 20, align="center")
        c.text(x - 10, Y0 + H + 8, str(D.YEARS[i]), 10.5, False, width=bw + 20, align="center")
        pts.append((X0 + i * slot + slot / 2, yv(cum[i])))
    c.line(pts, color=pd.get("accent", "000000") if tier != "A" else "000000", width=2.5, arrow=False)
    for x, y in pts:
        c.rect(x - 4, y - 4, 8, 8, fill=pd.get("accent", "000000") if tier != "A" else "000000")
    c.text(X0, Y0 + H + 34, "Cột: dòng tiền thuần năm · Đường: dòng tiền lũy kế · Lãi suất chiết khấu 10 %/năm", 10.5, False, width=W)
    return c.save(path)


ALL = [("process", diagram_process), ("zoning", diagram_zoning), ("drainage", diagram_drainage),
       ("org", diagram_org), ("tmdt", chart_tmdt), ("cashflow", chart_cashflow)]

def build_all(tier, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    return {k: f(tier, os.path.join(out_dir, f"{tier}_{k}.png")) for k, f in ALL}


if __name__ == "__main__":
    import sys, json
    from style_gate import glyph_missing
    for t in "ABC":
        res = build_all(t, "assets")
        for k, v in res.items():
            miss = set()
            for f in v["ttf"]:
                miss |= set(glyph_missing(f, v["strings"]))
            print(t, k, "glyph_missing =", len(miss), "".join(sorted(miss)), "| collisions =", v["collisions"], v["coll_ex"][:3])
