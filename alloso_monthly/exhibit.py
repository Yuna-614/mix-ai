"""온사팀 기획전별 슬라이드: 매체별 DATA 표(PPT 기본 표)를 RAW 로 생성.

events JSON 예시 (기획전 순서대로):
[
  {"title": "[네이버 퍼패페] : 9/23 ~ 10/19", "세부": "퍼패페", "bullets": ["...", "..."]},
  ...
]
기존 표삽입본의 '... 온라인사업팀 기획전' 슬라이드(표 없는 이미지 슬라이드)를 순서대로 재사용한다.
"""
from lxml import etree
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import data as D
from pptx_cells import fmt_value

COLS = ["노출수", "클릭수", "광고비", "CTR", "CPC", "CPM", "전환수", "매출", "장바구니",
        "장바구니전환매출액", "CVR", "객단가", "ROAS(%)", "CPA(구매 당 비용)"]
GFA_ORDER = ["GFA (애드부스트)", "GFA (카탈로그)", "GFA (전환)", "GFA (트래픽)"]
FONT = "Pretendard"
HEAD_FILL, SUB_FILL, TOTAL_FILL, GRAND_FILL = "595959", "F2F2F2", "D9D9D9", "BFBFBF"


def _metric(d, name):
    if name == "장바구니전환매출액":
        return d["cartrev"]
    return D.metric(d, name)


def _fmt(d, name):
    v = _metric(d, name)
    if name.startswith("ROAS"):
        return "-" if v is None else f"{round(v * 100):,}%"
    if name in ("CTR", "CVR"):
        return fmt_value(v, True, "0.00%")
    return fmt_value(v, False, "0")


def plan_rows(df):
    """[(kind, group, detail, d)] kind: row / total / grand"""
    rows = []
    gfa = df[df["매체"] == "GFA"]
    if len(gfa):
        keys = [k for k in GFA_ORDER if k in set(gfa["쇼핑검색광고"])] + \
               sorted(set(gfa["쇼핑검색광고"]) - set(GFA_ORDER))
        for k in keys:
            rows.append(("row", "GFA", k, D.agg(gfa[gfa["쇼핑검색광고"] == k])))
        rows.append(("total", "GFA", "GFA TOTAL", D.agg(gfa)))
    sns = df[df["매체"] == "SNS"]
    if len(sns):
        for k in sorted(set(sns["디바이스"].astype(str))):
            rows.append(("row", "SNS", k, D.agg(sns[sns["디바이스"].astype(str) == k])))
        rows.append(("total", "SNS", "SNS TOTAL", D.agg(sns)))
    etc = df[~df["매체"].isin(["GFA", "SNS"])]
    if len(etc):
        for k in sorted(set(etc["매체"].astype(str))):
            rows.append(("row", "이외 매체", k, D.agg(etc[etc["매체"].astype(str) == k])))
        rows.append(("total", "이외 매체", "이외 매체 TOTAL", D.agg(etc)))
    if sum(1 for r in rows if r[0] == "total") > 1:
        rows.append(("grand", "", "합계", D.agg(df)))
    return rows


# ------------------------------------------------------------ table styling
def _border(tc, color="BFBFBF", w=6350):
    tcPr = tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    # 스키마 순서: lnL lnR lnT lnB ... solidFill
    for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        ln = etree.Element(qn(tag), w=str(w), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
        etree.SubElement(ln, qn("a:prstDash"), val="solid")
        tcPr.insert(i, ln)


def _write(cell, text, bold=False, color="000000", fill=None, size=8):
    cell.margin_left = cell.margin_right = Emu(6000)
    cell.margin_top = cell.margin_bottom = Emu(0)
    cell.vertical_anchor = 3  # middle
    tf = cell.text_frame
    p = tf.paragraphs[0]
    p.alignment = 2  # center
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    run = p.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = FONT
    f.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    ea = etree.SubElement(rpr, qn("a:ea"))
    ea.set("typeface", FONT)
    if fill:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        cell.fill.background()
    _border(cell._tc)


def add_media_table(slide, df, left, top, width, row_h=Emu(185000)):
    rows = plan_rows(df)
    n = len(rows) + 1
    ncol = 2 + len(COLS)
    gf = slide.shapes.add_table(n, ncol, left, top, width, row_h * n)
    gf.name = "매체별 DATA"
    t = gf.table
    # 표 스타일 밴딩 끄기
    tblPr = t._tbl.tblPr
    for a in ("firstRow", "bandRow"):
        tblPr.set(a, "0")
    # 열 너비
    w_group, w_detail = int(width * 0.05), int(width * 0.085)
    weights = [1.1, 1, 1.1, 0.9, 0.8, 0.9, 0.8, 1.3, 0.9, 1.5, 0.9, 1.1, 1, 1.1]
    unit = (width - w_group - w_detail) / sum(weights)
    t.columns[0].width, t.columns[1].width = w_group, w_detail
    for c, wt in enumerate(weights, start=2):
        t.columns[c].width = int(unit * wt)
    for r in range(n):
        t.rows[r].height = row_h
    # 헤더
    _write(t.cell(0, 0), "매체별", True, "FFFFFF", HEAD_FILL)
    _write(t.cell(0, 1), "", True, "FFFFFF", HEAD_FILL)
    for j, h in enumerate(COLS):
        _write(t.cell(0, 2 + j), h, True, "FFFFFF", HEAD_FILL)
    t.cell(0, 0).merge(t.cell(0, 1))
    # 본문
    for i, (kind, group, detail, d) in enumerate(rows, start=1):
        fill = {"row": None, "total": TOTAL_FILL, "grand": GRAND_FILL}[kind]
        if kind == "row":
            first = i == 1 or rows[i - 2][0] != "row" or rows[i - 2][1] != group
            _write(t.cell(i, 0), group if first else "", fill=SUB_FILL)
            _write(t.cell(i, 1), detail)
        else:
            _write(t.cell(i, 0), detail, bold=(kind == "grand"), fill=fill)
            _write(t.cell(i, 1), "", fill=fill)
        for j, h in enumerate(COLS):
            _write(t.cell(i, 2 + j), _fmt(d, h), bold=(kind == "grand"), fill=fill)
    # 병합: 그룹명 세로, TOTAL/합계 가로
    i = 1
    while i <= len(rows):
        kind, group = rows[i - 1][0], rows[i - 1][1]
        if kind == "row":
            j = i
            while j + 1 <= len(rows) and rows[j][0] == "row" and rows[j][1] == group:
                j += 1
            if j > i:
                t.cell(i, 0).merge(t.cell(j, 0))
            i = j + 1
        else:
            t.cell(i, 0).merge(t.cell(i, 1))
            i += 1
    return gf, rows


def is_exhibit_slide(slide, label_of, tables):
    return label_of(slide).endswith("기획전") and not tables(slide)
