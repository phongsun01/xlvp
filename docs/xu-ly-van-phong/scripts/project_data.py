# -*- coding: utf-8 -*-
"""
NGUỒN DỮ LIỆU DUY NHẤT (Single Source of Truth) cho bộ mẫu Phase 6.
Mọi con số trong DOCX / XLSX / PPTX đều lấy từ module này -> không lệch chéo giữa các file.
Đơn vị tiền: triệu đồng (trđ) nếu không ghi khác.
Lưu ý: dự án, địa danh, chủ đầu tư là GIẢ ĐỊNH phục vụ kiểm thử; tham số kỹ thuật lấy theo
dạng công thức của TCVN 7957:2008 nhưng giá trị tham số mưa là giả định minh họa.
"""
import math, random, datetime as dt

PROJECT = {
    "name": "Khu đô thị sinh thái Hồ Xanh",
    "name_upper": "KHU ĐÔ THỊ SINH THÁI HỒ XANH",
    "scale": "1/500",
    "location": "xã Tân Lập, huyện Đan Phượng (địa danh giả định)",
    "investor": "Công ty Cổ phần Đầu tư Đô thị Hồ Xanh",
    "investor_short": "HỒ XANH",
    "consultant": "Viện Quy hoạch và Kiến trúc Đô thị Bắc Hà",
    "agency_parent": "UBND HUYỆN ĐAN PHƯỢNG",
    "agency": "PHÒNG QUẢN LÝ ĐÔ THỊ",
    "doc_no": "125/TM-QLĐT",
    "doc_no_company": "125/2026/TM-HX",
    "place": "Đan Phượng",
    "date": dt.date(2026, 10, 5),
    "area_ha": 125.6,
    "population": 18500,
    "wacc": 0.10,
    "tax": 0.20,
}

LEGAL_BASIS = [  # sắp theo thứ bậc hiệu lực: Luật -> NĐ -> TT -> QĐ -> QCVN/TCVN
    ("Luật", "Căn cứ Luật Quy hoạch đô thị ngày 17 tháng 6 năm 2009"),
    ("Luật", "Căn cứ Luật Xây dựng ngày 18 tháng 6 năm 2014; Luật sửa đổi, bổ sung một số điều của Luật Xây dựng ngày 17 tháng 6 năm 2020"),
    ("Nghị định", "Căn cứ Nghị định số 37/2010/NĐ-CP ngày 07 tháng 4 năm 2010 của Chính phủ về lập, thẩm định, phê duyệt và quản lý quy hoạch đô thị"),
    ("Nghị định", "Căn cứ Nghị định số 10/2021/NĐ-CP ngày 09 tháng 02 năm 2021 của Chính phủ về quản lý chi phí đầu tư xây dựng"),
    ("Thông tư", "Căn cứ Thông tư số 04/2022/TT-BXD ngày 24 tháng 10 năm 2022 của Bộ Xây dựng quy định về hồ sơ của nhiệm vụ và đồ án quy hoạch xây dựng vùng liên huyện, quy hoạch xây dựng vùng huyện, quy hoạch đô thị, quy hoạch xây dựng khu chức năng và quy hoạch nông thôn"),
    ("Quyết định", "Căn cứ Quyết định số 2186/QĐ-UBND ngày 12 tháng 3 năm 2026 của Ủy ban nhân dân huyện về việc phê duyệt nhiệm vụ quy hoạch chi tiết tỷ lệ 1/500 (văn bản giả định)"),
    ("Quy chuẩn", "Căn cứ Quy chuẩn kỹ thuật quốc gia QCVN 01:2021/BXD về Quy hoạch xây dựng"),
]

LAND_USE = [  # (mã, loại đất, diện tích ha, mật độ XD %, tầng cao)
    ("ONT", "Đất nhóm nhà ở thấp tầng (liền kề, biệt thự)", 38.40, 60, "3–5"),
    ("OCC", "Đất nhóm nhà ở chung cư, hỗn hợp", 9.80, 40, "15–25"),
    ("CCDT", "Đất công trình công cộng đô thị", 6.20, 40, "2–5"),
    ("GD", "Đất trường học (mầm non, tiểu học, THCS)", 5.60, 40, "2–4"),
    ("CX", "Đất cây xanh, công viên, mặt nước", 27.30, 5, "1"),
    ("GT", "Đất giao thông (đường, bãi đỗ xe)", 31.10, 0, "—"),
    ("HTKT", "Đất hạ tầng kỹ thuật (trạm XLNT, trạm điện)", 2.90, 30, "1–2"),
    ("TM", "Đất thương mại, dịch vụ", 4.30, 50, "5–12"),
]
assert abs(sum(r[2] for r in LAND_USE) - PROJECT["area_ha"]) < 0.01

# ---------------------------------------------------------------- BOQ (đơn giá đồng)
BOQ_GROUPS = [
    ("A", "SAN NỀN VÀ CHUẨN BỊ KỸ THUẬT", [
        ("AB.11312", "Đào xúc đất hữu cơ, đất phong hóa bằng máy đào ≤ 1,25 m³, đất cấp II", "100 m³", 3_850.0, 1_965_000),
        ("AB.31123", "Đắp cát công trình bằng máy đầm 16 T, độ chặt yêu cầu K = 0,95", "100 m³", 11_200.0, 26_480_000),
        ("AB.65110", "Vận chuyển đất thải ra bãi đổ cự ly 7 km bằng ô tô tự đổ 12 T", "100 m³", 3_850.0, 3_410_000),
        ("AL.16201", "Rải vải địa kỹ thuật gia cố nền đất yếu khu vực ven hồ điều hòa", "100 m²", 1_640.0, 2_185_000),
    ]),
    ("B", "GIAO THÔNG", [
        ("AD.11212", "Làm móng cấp phối đá dăm loại I, lớp dưới dày 30 cm, đường trục chính B = 36 m", "100 m³", 1_120.0, 52_300_000),
        ("AD.23224", "Rải thảm mặt đường bê tông nhựa chặt C12,5 dày 7 cm bằng máy rải", "100 m²", 2_610.0, 31_750_000),
        ("AD.24231", "Tưới nhựa dính bám tiêu chuẩn 0,5 kg/m² giữa các lớp bê tông nhựa", "100 m²", 2_610.0, 1_380_000),
        ("AF.11313", "Bó vỉa bê tông đúc sẵn mác 250 kích thước 23 × 26 × 100 cm", "m", 46_800.0, 412_000),
        ("AK.95110", "Lát gạch terrazzo vỉa hè 40 × 40 cm trên lớp vữa xi măng mác 75", "m²", 118_500.0, 395_000),
    ]),
    ("C", "THOÁT NƯỚC MƯA", [
        ("BB.33116", "Lắp đặt cống tròn bê tông cốt thép D1000, tải trọng H30, nối bằng gioăng cao su", "m", 9_850.0, 6_850_000),
        ("BB.33118", "Lắp đặt cống tròn bê tông cốt thép D1500, tải trọng H30, nối bằng gioăng cao su", "m", 4_320.0, 11_960_000),
        ("BB.34210", "Cống hộp bê tông cốt thép 2,0 × 2,0 m đổ tại chỗ đoạn cửa xả vào hồ điều hòa", "m", 860.0, 48_200_000),
        ("AE.22120", "Xây hố ga thu nước mưa kết hợp thăm, tấm đan và lưới chắn rác gang", "cái", 486.0, 27_400_000),
    ]),
    ("D", "THOÁT NƯỚC THẢI VÀ XỬ LÝ NƯỚC THẢI", [
        ("BB.11420", "Lắp đặt ống HDPE gân xoắn D400 thoát nước thải tự chảy, độ dốc tối thiểu 1/D", "m", 12_400.0, 2_960_000),
        ("BB.21310", "Trạm bơm nước thải chuyển bậc công suất 120 m³/h, kèm tủ điều khiển", "trạm", 4.0, 3_850_000_000),
        ("TB.MBR15", "Trạm xử lý nước thải công nghệ MBR công suất 3.600 m³/ngđ (thiết bị và lắp đặt)", "trạm", 1.0, 86_500_000_000),
    ]),
    ("E", "CẤP NƯỚC, CẤP ĐIỆN VÀ CHIẾU SÁNG", [
        ("BA.18310", "Lắp đặt ống HDPE PE100 D200 cấp nước phân phối, áp lực PN10", "m", 15_600.0, 1_480_000),
        ("BA.19120", "Lắp đặt trụ cứu hỏa D100 kèm van chặn và hộp bảo vệ", "trụ", 96.0, 24_600_000),
        ("BA.21510", "Trạm biến áp kios 22/0,4 kV công suất 1.000 kVA, kèm tủ hạ thế", "trạm", 14.0, 1_920_000_000),
        ("BA.24410", "Kéo cáp ngầm trung thế 24 kV Cu/XLPE 3 × 240 mm² trong ống HDPE", "m", 9_800.0, 2_260_000),
        ("BA.31120", "Cột đèn chiếu sáng thép mạ kẽm cao 10 m, đèn LED 150 W điều khiển IoT", "cột", 1_240.0, 18_750_000),
    ]),
    ("F", "CÂY XANH VÀ HẠ TẦNG SỐ", [
        ("AL.31110", "Trồng cây bóng mát đường phố đường kính gốc 15–20 cm, bảo dưỡng 12 tháng", "cây", 3_650.0, 4_850_000),
        ("AL.32120", "Trồng thảm cỏ lá gừng và cây bụi công viên trung tâm", "m²", 142_000.0, 186_000),
        ("TB.IOT01", "Hệ thống cảm biến mực nước, camera giám sát và trung tâm điều hành đô thị thông minh", "hệ", 1.0, 38_400_000_000),
    ]),
]
BOQ = []
for g, gname, items in BOQ_GROUPS:
    for code, desc, unit, qty, price in items:
        BOQ.append({"group": g, "group_name": gname, "code": code, "desc": desc, "unit": unit,
                    "qty": qty, "price": price, "amount": round(qty * price)})
BOQ_TOTAL = sum(r["amount"] for r in BOQ)               # đồng
BOQ_TOTAL_TR = BOQ_TOTAL / 1e6                           # trđ
EQUIP_CODES = {"BB.21310", "TB.MBR15", "BA.21510", "TB.IOT01"}
EQUIP_TR = sum(r["amount"] for r in BOQ if r["code"] in EQUIP_CODES) / 1e6
BUILD_TR = BOQ_TOTAL_TR - EQUIP_TR

# ---------------------------------------------------------------- TMĐT (trđ) theo NĐ 10/2021
_gpmb = 350_000.0
_landfee = 2_400_000.0
_base = BUILD_TR + EQUIP_TR
TMDT = [
    ("1", "Chi phí bồi thường, hỗ trợ và tái định cư", _gpmb, "Theo phương án GPMB sơ bộ"),
    ("2", "Tiền sử dụng đất nộp ngân sách (dự kiến)", _landfee, "Tạm tính theo bảng giá đất"),
    ("3", "Chi phí xây dựng", BUILD_TR, "Tổng hợp từ bảng khối lượng"),
    ("4", "Chi phí thiết bị", EQUIP_TR, "Trạm XLNT, trạm bơm, TBA, IoT"),
    ("5", "Chi phí quản lý dự án", _base * 0.0185, "1,85 % × (3 + 4)"),
    ("6", "Chi phí tư vấn đầu tư xây dựng", _base * 0.0320, "3,20 % × (3 + 4)"),
    ("7", "Chi phí khác", _base * 0.0150, "1,50 % × (3 + 4)"),
]
_sub = sum(r[2] for r in TMDT) - _landfee
TMDT.append(("8", "Chi phí dự phòng", _sub * 0.10, "10 % × (1 + 3 ÷ 7)"))
TMDT_TOTAL = sum(r[2] for r in TMDT)

# ---------------------------------------------------------------- Dòng tiền 2026–2035 (trđ)
YEARS = list(range(2026, 2036))
CAPEX_SPLIT = [0.34, 0.36, 0.20, 0.10, 0, 0, 0, 0, 0, 0]
SALE_M2 = [0, 30_000, 48_000, 56_000, 52_000, 40_000, 24_000, 10_000, 0, 0]    # m² đất ở bán ra
PRICE_TR_M2 = [0, 24.0, 25.5, 27.0, 28.4, 29.8, 31.3, 32.9, 0, 0]               # trđ/m²
SERVICE_REV = [0, 0, 12_000, 26_000, 38_000, 46_000, 52_000, 56_000, 58_000, 60_000]
CASHFLOW = []
for i, y in enumerate(YEARS):
    rev = SALE_M2[i] * PRICE_TR_M2[i] + SERVICE_REV[i]
    capex = TMDT_TOTAL * CAPEX_SPLIT[i]
    opex = rev * 0.06 + (18_000 if i >= 2 else 4_000)
    ebit = rev - opex - (TMDT_TOTAL * 0.75 / 8 if 1 <= i <= 8 else 0)  # giá vốn phân bổ
    tax = max(0.0, ebit) * PROJECT["tax"]
    ncf = rev - opex - capex - tax
    CASHFLOW.append({"year": y, "revenue": rev, "capex": capex, "opex": opex, "tax": tax, "ncf": ncf})

def npv(rate, flows):
    return sum(f / (1 + rate) ** t for t, f in enumerate(flows))

def irr(flows, lo=-0.9, hi=1.5):
    for _ in range(200):
        mid = (lo + hi) / 2
        if npv(mid, flows) > 0: lo = mid
        else: hi = mid
    return (lo + hi) / 2

NCF = [c["ncf"] for c in CASHFLOW]
NPV = npv(PROJECT["wacc"], NCF)
IRR = irr(NCF)
_cum, PAYBACK = 0.0, None
for i, f in enumerate(NCF):
    prev = _cum; _cum += f
    if PAYBACK is None and _cum >= 0 and i > 0:
        PAYBACK = i + (-prev / f)   # số năm kể từ đầu năm 2026
TOTAL_REVENUE = sum(c["revenue"] for c in CASHFLOW)

# Độ nhạy NPV: giá bán ±10 %, chi phí ±10 %
def _npv_scn(price_k, cost_k):
    flows = []
    for i, c in enumerate(CASHFLOW):
        rev = SALE_M2[i] * PRICE_TR_M2[i] * price_k + SERVICE_REV[i]
        capex = c["capex"] * cost_k
        opex = rev * 0.06 + (18_000 if i >= 2 else 4_000)
        ebit = rev - opex - (TMDT_TOTAL * cost_k * 0.75 / 8 if 1 <= i <= 8 else 0)
        flows.append(rev - opex - capex - max(0, ebit) * PROJECT["tax"])
    return npv(PROJECT["wacc"], flows)
SENS_PRICE = [0.90, 0.95, 1.00, 1.05, 1.10]
SENS_COST = [0.90, 1.00, 1.10]
SENSITIVITY = [[_npv_scn(p, c) for p in SENS_PRICE] for c in SENS_COST]

# ---------------------------------------------------------------- Thủy lực thoát nước mưa
RAIN = {"A": 5890, "C": 0.65, "b": 20, "n": 0.84, "P": 5}   # tham số minh họa
MANNING_N = 0.013
STD_D = [600, 800, 1000, 1250, 1500, 1800, 2000]
def rain_q(t):
    r = RAIN
    return r["A"] * (1 + r["C"] * math.log10(r["P"])) / (t + r["b"]) ** r["n"]
def pipe_full(d_mm, slope):
    d = d_mm / 1000; R = d / 4
    v = (1 / MANNING_N) * R ** (2 / 3) * slope ** 0.5
    return v, v * math.pi * d * d / 4 * 1000  # m/s, l/s
HYDRO = []
_segments = [("C1-C2", 4.2, 0.62, 10.0, 0.0030), ("C2-C3", 7.9, 0.60, 12.5, 0.0028), ("C3-C4", 12.6, 0.58, 15.0, 0.0025),
             ("C4-C5", 18.4, 0.57, 17.8, 0.0022), ("C5-C6", 24.1, 0.55, 20.4, 0.0020), ("C6-HĐH", 31.5, 0.55, 23.1, 0.0018),
             ("D1-D2", 3.6, 0.65, 10.0, 0.0032), ("D2-D3", 8.8, 0.62, 13.2, 0.0027), ("D3-D4", 15.2, 0.60, 16.5, 0.0024),
             ("D4-HĐH", 21.7, 0.58, 19.6, 0.0021)]
for seg, F, Cc, t, i_s in _segments:
    q = rain_q(t); Q = q * Cc * F
    D = next(d for d in STD_D if pipe_full(d, i_s)[1] >= Q)
    v, Qc = pipe_full(D, i_s)
    HYDRO.append({"seg": seg, "F": F, "C": Cc, "t": t, "q": q, "Q": Q, "D": D, "i": i_s * 1000, "v": v, "Qc": Qc,
                  "fill": Q / Qc})

# ---------------------------------------------------------------- Tiến độ WBS
_W = [
    ("1", "Chuẩn bị đầu tư và phê duyệt", None, "2026-01-05", 120, 100),
    ("1.1", "Lập, thẩm định đồ án quy hoạch 1/500", "1", "2026-01-05", 75, 100),
    ("1.2", "Báo cáo nghiên cứu khả thi và thẩm định TMĐT", "1", "2026-03-10", 55, 100),
    ("2", "Bồi thường, giải phóng mặt bằng", None, "2026-03-01", 300, 72),
    ("2.1", "Kiểm đếm, lập phương án bồi thường", "2", "2026-03-01", 90, 100),
    ("2.2", "Chi trả, bàn giao mặt bằng giai đoạn 1", "2", "2026-06-01", 120, 85),
    ("2.3", "Bàn giao mặt bằng giai đoạn 2", "2", "2026-09-15", 150, 25),
    ("3", "San nền và chuẩn bị kỹ thuật", None, "2026-07-01", 240, 48),
    ("3.1", "Xử lý nền đất yếu ven hồ điều hòa", "3", "2026-07-01", 120, 70),
    ("3.2", "San lấp cát đến cao độ thiết kế", "3", "2026-08-15", 195, 38),
    ("4", "Hạ tầng kỹ thuật ngầm", None, "2026-11-01", 420, 6),
    ("4.1", "Cống thoát nước mưa D1000–D1500 và cống hộp", "4", "2026-11-01", 240, 10),
    ("4.2", "Mạng thoát nước thải và trạm bơm", "4", "2027-01-10", 210, 0),
    ("4.3", "Cấp nước, cáp ngầm trung thế", "4", "2027-03-01", 240, 0),
    ("5", "Giao thông và hoàn thiện", None, "2027-05-01", 360, 0),
    ("5.1", "Móng, mặt đường trục chính B = 36 m", "5", "2027-05-01", 180, 0),
    ("5.2", "Vỉa hè, bó vỉa, chiếu sáng IoT", "5", "2027-09-01", 180, 0),
    ("6", "Trạm XLNT MBR 3.600 m³/ngđ", None, "2027-02-01", 330, 0),
    ("7", "Cây xanh, công viên và nghiệm thu", None, "2028-01-15", 150, 0),
]
WBS = []
for wid, name, parent, start, dur, pct in _W:
    s = dt.date.fromisoformat(start)
    WBS.append({"id": wid, "name": name, "parent": parent, "start": s, "dur": dur,
                "end": s + dt.timedelta(days=dur - 1), "pct": pct / 100})
STATUS_DATE = dt.date(2026, 10, 1)

# ---------------------------------------------------------------- Kho vật tư
STOCK = [
    ("VT-XM01", "Xi măng PCB40 bao 50 kg", "tấn", 420, 1_850, 1_690, 350, 1_620_000),
    ("VT-CAT02", "Cát vàng bê tông mô đun ≥ 2,0", "m³", 1_200, 6_400, 6_020, 900, 385_000),
    ("VT-DA03", "Đá dăm 1 × 2 cm", "m³", 980, 5_200, 4_870, 800, 410_000),
    ("VT-TH04", "Thép thanh vằn CB400-V D16", "tấn", 86, 410, 392, 60, 15_450_000),
    ("VT-TH05", "Thép thanh vằn CB300-V D10", "tấn", 54, 260, 241, 40, 15_120_000),
    ("VT-CO06", "Cống BTCT D1000 L = 4 m tải trọng H30", "đốt", 120, 1_460, 1_310, 150, 9_850_000),
    ("VT-CO07", "Cống BTCT D1500 L = 4 m tải trọng H30", "đốt", 40, 520, 488, 60, 21_400_000),
    ("VT-GI08", "Gioăng cao su nối cống D1000", "cái", 300, 1_500, 1_380, 200, 285_000),
    ("VT-HD09", "Ống HDPE gân xoắn D400", "m", 1_800, 6_000, 5_240, 1_500, 612_000),
    ("VT-HD10", "Ống HDPE PE100 D200 PN10", "m", 2_400, 8_000, 7_150, 2_000, 438_000),
    ("VT-VD11", "Vải địa kỹ thuật không dệt 12 kN/m", "m²", 9_000, 64_000, 61_500, 8_000, 18_500),
    ("VT-NH12", "Nhựa đường 60/70 phuy", "tấn", 35, 180, 171, 30, 18_900_000),
    ("VT-BV13", "Bó vỉa BT đúc sẵn 23 × 26 × 100", "cái", 2_200, 9_500, 8_640, 2_000, 268_000),
    ("VT-GT14", "Gạch terrazzo 40 × 40 cm", "m²", 6_500, 24_000, 26_800, 5_000, 142_000),
    ("VT-DL15", "Đèn LED 150 W chiếu sáng đường", "bộ", 80, 420, 395, 60, 6_850_000),
]

# ---------------------------------------------------------------- Chấm công tháng 10/2026
random.seed(20261005)
STAFF = [("NV%03d" % (i + 1), n, r) for i, (n, r) in enumerate([
    ("Nguyễn Văn An", "Chỉ huy trưởng"), ("Trần Thị Bích", "Kỹ sư QA/QC"), ("Lê Quang Cường", "Kỹ sư hiện trường"),
    ("Phạm Minh Đức", "Kỹ sư hiện trường"), ("Hoàng Thu Hà", "Kế toán công trường"), ("Vũ Đình Hải", "Giám sát an toàn"),
    ("Đặng Văn Khoa", "Trắc đạc"), ("Bùi Thị Lan", "Thủ kho"), ("Đỗ Văn Long", "Tổ trưởng cốp pha"),
    ("Ngô Thị Mai", "Hành chính"), ("Dương Văn Nam", "Lái máy đào"), ("Lý Văn Phúc", "Lái máy lu"),
    ("Mai Xuân Quang", "Thợ hàn"), ("Trịnh Văn Sơn", "Thợ điện"), ("Phan Thị Thảo", "Thí nghiệm viên"),
    ("Cao Văn Tùng", "Tổ trưởng cống"), ("Hà Minh Vũ", "Lái xe"), ("Kiều Thị Yến", "Kỹ sư dự toán")])]
DAYS = 31
TIMESHEET = []
for sid, name, role in STAFF:
    row = []
    for d in range(1, DAYS + 1):
        wd = dt.date(2026, 10, d).weekday()
        if wd == 6:
            row.append("CN")
        else:
            r = random.random()
            row.append("P" if r < 0.03 else ("N/2" if r < 0.07 else ("TC" if r > 0.93 else "X")))
    TIMESHEET.append((sid, name, role, row))

# ---------------------------------------------------------------- Phiếu báo giá tư vấn
QUOTE = [
    ("TV-01", "Khảo sát địa hình tỷ lệ 1/500, đường đồng mức 0,5 m", "ha", 125.6, 18_500_000),
    ("TV-02", "Khảo sát địa chất công trình, 42 hố khoan sâu trung bình 35 m", "m", 1_470, 1_250_000),
    ("TV-03", "Lập đồ án quy hoạch chi tiết tỷ lệ 1/500", "ha", 125.6, 46_800_000),
    ("TV-04", "Lập báo cáo nghiên cứu khả thi đầu tư xây dựng", "gói", 1, 2_850_000_000),
    ("TV-05", "Thiết kế kỹ thuật hạ tầng giao thông và san nền", "gói", 1, 4_620_000_000),
    ("TV-06", "Thiết kế kỹ thuật hệ thống thoát nước mưa, nước thải", "gói", 1, 3_180_000_000),
    ("TV-07", "Thiết kế trạm xử lý nước thải MBR 3.600 m³/ngđ", "gói", 1, 1_960_000_000),
    ("TV-08", "Thiết kế cấp điện, chiếu sáng và hạ tầng IoT", "gói", 1, 1_740_000_000),
    ("TV-09", "Lập dự toán và hồ sơ mời thầu xây lắp", "gói", 1, 1_380_000_000),
    ("TV-10", "Mô hình BIM hạ tầng LOD 300 và bản đồ số GIS", "gói", 1, 2_250_000_000),
    ("TV-11", "Đánh giá tác động môi trường (ĐTM)", "gói", 1, 1_120_000_000),
    ("TV-12", "Giám sát tác giả trong quá trình thi công 24 tháng", "tháng", 24, 85_000_000),
]
VAT = 0.08

# ---------------------------------------------------------------- BOM (định mức vật liệu / 1 đơn vị)
BOM = [
    ("BB.33116", "Cống BTCT D1000 (1 m dài)", [
        ("VT-CO06", "Cống BTCT D1000 L = 4 m", "đốt", 0.25), ("VT-GI08", "Gioăng cao su D1000", "cái", 0.25),
        ("VT-CAT02", "Cát đệm móng cống", "m³", 0.62), ("VT-DA03", "Đá dăm lót móng", "m³", 0.18)]),
    ("AE.22120", "Hố ga thu nước mưa (1 cái)", [
        ("VT-XM01", "Xi măng PCB40", "tấn", 1.35), ("VT-CAT02", "Cát vàng", "m³", 2.40), ("VT-DA03", "Đá dăm 1 × 2", "m³", 3.10),
        ("VT-TH05", "Thép CB300-V D10", "tấn", 0.21)]),
    ("AD.23224", "Mặt đường BTN C12,5 (100 m²)", [
        ("VT-NH12", "Nhựa đường 60/70", "tấn", 0.98), ("VT-DA03", "Đá dăm các loại", "m³", 8.40), ("VT-CAT02", "Cát nghiền", "m³", 3.20)]),
]
BOQ_BY_CODE = {r["code"]: r for r in BOQ}


def kpis():
    return {
        "TMĐT (tỷ đồng)": TMDT_TOTAL / 1000,
        "NPV @10 % (tỷ đồng)": NPV / 1000,
        "IRR": IRR,
        "Hoàn vốn (năm)": PAYBACK,
        "Diện tích (ha)": PROJECT["area_ha"],
        "Dân số (người)": PROJECT["population"],
        "Giá trị khối lượng xây lắp (tỷ đồng)": BOQ_TOTAL / 1e9,
    }


if __name__ == "__main__":
    import json
    for k, v in kpis().items():
        print(f"{k:40s} {v:,.3f}")
    print("BOQ items", len(BOQ), "hydro", [(h["seg"], round(h["Q"]), h["D"], round(h["fill"], 2)) for h in HYDRO])
    print("NCF", [round(x) for x in NCF])
