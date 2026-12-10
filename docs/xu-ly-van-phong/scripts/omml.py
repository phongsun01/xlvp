# -*- coding: utf-8 -*-
"""Bộ dựng công thức OMML (Office Math) gốc — chỉnh sửa được trong Word/PowerPoint."""
from xml.sax.saxutils import escape

M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def r(t, plain=False):
    """Run toán: biến số in nghiêng (mặc định), plain=True cho chữ/hằng số đứng."""
    pr = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ""
    return f'<m:r>{pr}<m:t xml:space="preserve">{escape(t)}</m:t></m:r>'

def t(s):  # chữ đứng
    return r(s, plain=True)

def f(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"

def sup(base, e):
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{e}</m:sup></m:sSup>"

def sub(base, s):
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{s}</m:sub></m:sSub>"

def subsup(base, s, e):
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{s}</m:sub><m:sup>{e}</m:sup></m:sSubSup>"

def rad(x, deg=None):
    if deg is None:
        return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{x}</m:e></m:rad>'
    return f"<m:rad><m:deg>{deg}</m:deg><m:e>{x}</m:e></m:rad>"

def paren(x, beg="(", end=")"):
    return f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{x}</m:e></m:d>'

def func(name, arg):
    return f"<m:func><m:fName>{t(name)}</m:fName><m:e>{arg}</m:e></m:func>"

def nary(ch, lo, hi, body):
    return (f'<m:nary><m:naryPr><m:chr m:val="{ch}"/><m:limLoc m:val="undOvr"/></m:naryPr>'
            f"<m:sub>{lo}</m:sub><m:sup>{hi}</m:sup><m:e>{body}</m:e></m:nary>")

def omath(*parts):
    return f"<m:oMath {M}>" + "".join(parts) + "</m:oMath>"


# ------------------------------------------------------------- công thức dùng trong thuyết minh
def eq_rain_intensity():
    # q = A(1 + C lg P) / (t + b)^n
    return omath(r("q"), t(" = "), f(r("A") + paren(t("1 + ") + r("C") + t(" ") + func("lg", r("P"))),
                                     sup(paren(r("t") + t(" + ") + r("b")), r("n"))))

def eq_rational():
    # Q = q · C · F
    return omath(r("Q"), t(" = "), r("q"), t(" · "), r("C"), t(" · "), r("F"))

def eq_manning():
    # v = (1/n) R^(2/3) i^(1/2)
    return omath(r("v"), t(" = "), f(t("1"), r("n")), t(" · "), sup(r("R"), f(t("2"), t("3"))), t(" · "), sup(r("i"), f(t("1"), t("2"))))

def eq_capacity():
    # Q_c = v · π D² / 4
    return omath(sub(r("Q"), t("c")), t(" = "), r("v"), t(" · "), f(t("π") + t(" ") + sup(r("D"), t("2")), t("4")))

def eq_water_demand():
    # Q_ngđ = Σ q_i N_i / 1000 · k_ngđ
    return omath(sub(r("Q"), t("ngđ")), t(" = "), f(nary("∑", r("i") + t("=1"), r("m"), sub(r("q"), r("i")) + t(" · ") + sub(r("N"), r("i"))), t("1000")),
                 t(" · "), sub(r("k"), t("ngđ")))

def eq_power():
    # P_tt = k_dt · Σ P_i / cosφ
    return omath(sub(r("P"), t("tt")), t(" = "), sub(r("k"), t("đt")), t(" · "),
                 f(nary("∑", r("i") + t("=1"), r("m"), sub(r("P"), r("i"))), t("cos") + r("φ")))

def eq_npv():
    # NPV = Σ_{t=0}^{T} CF_t / (1 + r)^t
    return omath(t("NPV = "), nary("∑", r("t") + t("=0"), r("T"), f(sub(t("CF"), r("t")), sup(paren(t("1 + ") + r("r")), r("t")))))

def eq_irr():
    return omath(nary("∑", r("t") + t("=0"), r("T"), f(sub(t("CF"), r("t")), sup(paren(t("1 + IRR")), r("t")))), t(" = 0"))
