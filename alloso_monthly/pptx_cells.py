"""PPT 표 셀에 서식을 유지한 채 값 쓰기 + 숫자 포맷(기존 셀 스타일 모방)."""
import copy
import re
from decimal import Decimal, ROUND_HALF_UP
from lxml import etree
from pptx.oxml.ns import qn

UP_COLOR = "FF0000"    # ▲ 빨강
DOWN_COLOR = "0000FF"  # ▼ 파랑
BLANKS = {"", "　", " "}


# ---------------------------------------------------------------- cell text
def cell_text(cell):
    return cell.text.replace("\n", " ").strip()


def set_cell(cell, text, color=None):
    """첫 run 서식을 유지하고 텍스트만 교체. color 지정 시 글자색 변경."""
    tf = cell.text_frame
    ps = tf.paragraphs
    p0 = ps[0]
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    runs = p0.runs
    if runs:
        # 숨김용 '*' 같은 짧은 run 이 앞에 있는 경우가 있어 가장 긴 run 의 서식을 사용
        r0 = max(runs, key=lambda r: len(r.text.strip()))
        for r in runs:
            if r is not r0:
                r._r.getparent().remove(r._r)
    else:
        # 빈 셀: endParaRPr 서식을 복사해 run 생성
        r0 = p0.add_run()
        epr = p0._p.find(qn("a:endParaRPr"))
        if epr is not None:
            rpr = copy.deepcopy(epr)
            rpr.tag = qn("a:rPr")
            old = r0._r.find(qn("a:rPr"))
            if old is not None:
                r0._r.remove(old)
            r0._r.insert(0, rpr)
    # 줄바꿈 요소 제거
    for br in p0._p.findall(qn("a:br")):
        p0._p.remove(br)
    r0.text = text
    if color:
        rpr = r0._r.get_or_add_rPr()
        for f in rpr.findall(qn("a:solidFill")):
            rpr.remove(f)
        sf = etree.SubElement(rpr, qn("a:solidFill"))
        clr = etree.SubElement(sf, qn("a:srgbClr"))
        clr.set("val", color)
        # solidFill 은 rPr 의 앞쪽(ln 다음)에 있어야 스키마상 유효
        rpr.remove(sf)
        ln = rpr.find(qn("a:ln"))
        rpr.insert(1 if ln is not None else 0, sf)


# ---------------------------------------------------------------- formats
def rnd(v, dec=0):
    """엑셀과 같은 사사오입"""
    q = Decimal(1).scaleb(-dec)
    return float(Decimal(repr(v)).quantize(q, rounding=ROUND_HALF_UP))


def _decimals(s):
    m = re.search(r"\.(\d+)", s)
    return len(m.group(1)) if m else 0


def fmt_value(v, is_rate, old, name=""):
    """old(기존 셀 텍스트)의 스타일을 따라 값 v 를 문자열로."""
    old = old.strip()
    if v is None:
        return "-"
    if is_rate:
        dec = _decimals(old) if "%" in old else (0 if name.startswith("ROAS") else 2)
        return f"{rnd(v * 100, dec):.{dec}f}%"
    if "원" in old:
        return f" {rnd(v):,.0f}원 "
    return f"{rnd(v):,.0f}"


def fmt_cmp(cur, prev, is_rate, old):
    """전월/전년 비교 셀. 비율지표는 %P 차이, 그 외는 % 증감(기존이 절대값 표기면 절대값 차이)."""
    old = old.strip()
    plus = not re.match(r"^[▲▼][0-9]", old)  # '▲22.69%' 처럼 부호 없는 스타일
    if cur is None and prev is None:
        return ("-", None)
    elif is_rate:
        diff = ((cur or 0) - (prev or 0)) * 100
        suffix = "%P"
    elif old and "%" not in old and not old.startswith("#") and re.search(r"[0-9]", old):
        diff = (cur or 0) - (prev or 0)  # 절대값 차이 (예: CPM ▼-532)
        suffix = ""
    else:
        if not prev:
            return ("-", None)
        diff = ((cur or 0) / prev - 1) * 100
        suffix = "%"
    dec = 0 if suffix == "" else 2
    if rnd(abs(diff), dec) == 0:
        return (f"{0:.{dec}f}{suffix}", "000000")  # 반올림 시 0 → 화살표 없이 검정
    arrow = "▲" if diff >= 0 else "▼"
    color = UP_COLOR if diff > 0 else (DOWN_COLOR if diff < 0 else "000000")
    num = f"{rnd(abs(diff), dec):,.{dec}f}"
    sign = ("+" if diff >= 0 else "-") if plus else ""
    return (f"{arrow}{sign}{num}{suffix}", color)


# ---------------------------------------------------------------- table rows
def headers(table, row=0):
    return [cell_text(c) for c in table.rows[row].cells]


def fill_row(table, r, d, hdr, start, metric, is_rate, skip_blank=True):
    for c in range(start, len(hdr)):
        name = hdr[c]
        if not name:
            continue
        cell = table.cell(r, c)
        old = cell_text(cell)
        if skip_blank and old in BLANKS:
            continue
        try:
            v = metric(d, name)
        except KeyError:
            continue
        set_cell(cell, fmt_value(v, is_rate(name), cell.text, name))


def fill_cmp(table, r, cur, prev, hdr, start, metric, is_rate, skip_blank=True):
    for c in range(start, len(hdr)):
        name = hdr[c]
        if not name:
            continue
        cell = table.cell(r, c)
        old = cell_text(cell)
        if skip_blank and old in BLANKS:
            continue
        try:
            a, b = metric(cur, name), metric(prev, name)
        except KeyError:
            continue
        txt, color = fmt_cmp(a, b, is_rate(name), old)
        set_cell(cell, txt, color)
