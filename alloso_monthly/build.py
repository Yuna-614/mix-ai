"""알로소 월간리뷰: 표 삽입본 PPT + RAW 엑셀 → 당월 표 갱신 PPT.

사용법:
  python build.py --raw RAW.xlsx --ppt 전월_표삽입본.pptx --year 26 --month 9 \
                  --out out.pptx [--texts texts.json] [--facts facts.md] [--drop-care]

  * 표 값: RAW 로 당월/전월 재계산해서 덮어씀 (서식 유지)
  * 라벨: 'N월. 알로소 BM팀_', 'BM팀 N월 운영성과', 표지 날짜 등 당월로 변경
  * --texts: 슬라이드별 상단문구(제목/불릿) JSON 을 적용
  * --facts: 상단문구 작성용 숫자 요약(md)을 출력
"""
import argparse
import copy
import io
import json
import re
import sys
from collections import OrderedDict

from pptx import Presentation
from pptx.oxml.ns import qn

import data as D
from pptx_cells import (BLANKS, cell_text, fill_cmp, fill_row, fmt_cmp,
                        fmt_value, headers, set_cell)

M, R = D.metric, D.is_rate
NOTES = []  # 수작업 확인 필요 사항


def note(msg):
    NOTES.append(msg)


# ====================================================================== data
class Ctx:
    def __init__(self, raw_path, year, month):
        self.y, self.m = year, month
        self.pm = month - 1 if month > 1 else 12
        self.py = year if month > 1 else year - 1
        self.cur_lbl = D.month_label(self.y, self.m)
        self.prev_lbl = D.month_label(self.py, self.pm)
        self.raw = D.load_raw(raw_path)
        self.meta = D.load_meta(raw_path)
        self.kw = D.load_naver_kw(raw_path)

    # --- RAW 시트 -----------------------------------------------------
    def r(self, lbl, **flt):
        df = self.raw[self.raw["월별"] == lbl]
        for k, v in flt.items():
            if isinstance(v, (list, tuple, set)):
                df = df[df[k].isin(v)]
            else:
                df = df[df[k] == v]
        return df

    def bm(self, lbl):
        return D.agg(self.r(lbl, 구분="BM"))

    def online(self, lbl):
        return D.agg(self.r(lbl, 구분="기획전"))

    def total(self, lbl):
        return D.add(self.bm(lbl), self.online(lbl))

    def agenda(self, lbl, 세부=None, 아젠다=None):
        f = {"구분": "BM"}
        if 세부 is not None:
            f["세부"] = 세부
        if 아젠다 is not None:
            f["아젠다"] = 아젠다
        return D.agg(self.r(lbl, **f))

    def platform(self, lbl, name):
        return D.agg(self.r(lbl, 구분="기획전", **{"기획전 구분": name}))

    # --- 제품인지 시트 -------------------------------------------------
    def mt(self, lbl, **flt):
        df = self.meta[self.meta["년/월"] == lbl]
        for k, v in flt.items():
            df = df[df[k].isin(v)] if isinstance(v, (list, tuple, set)) else df[df[k] == v]
        return df


# ================================================================ helpers
def label_of(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.placeholder_format.idx == 13:
            return sh.text_frame.text.strip()
        if sh.has_text_frame and sh.name.startswith("텍스트 개체 틀"):
            return sh.text_frame.text.strip()
    return ""


def tables(slide):
    return [sh.table for sh in slide.shapes if sh.has_table]


def set_month_cells(t, col, rows_prev, rows_cur, ctx, fmt=None):
    for r in rows_prev:
        set_cell(t.cell(r, col), fmt(ctx.prev_lbl) if fmt else ctx.prev_lbl)
    for r in rows_cur:
        set_cell(t.cell(r, col), fmt(ctx.cur_lbl) if fmt else ctx.cur_lbl)


def three_rows(t, top, cur, prev, ctx, start, month_col=None, fmt=None):
    """[전월, 당월, 비교] 3행 블록 채우기"""
    h = headers(t)
    if month_col is not None:
        set_month_cells(t, month_col, [top], [top + 1], ctx, fmt)
    fill_row(t, top, prev, h, start, M, R)
    fill_row(t, top + 1, cur, h, start, M, R)
    fill_cmp(t, top + 2, cur, prev, h, start, M, R)


# ================================================================ slides
def do_mom_total(s, ctx):
    t1, t2 = tables(s)
    three_rows(t1, 1, ctx.total(ctx.cur_lbl), ctx.total(ctx.prev_lbl), ctx, 2, 1)
    three_rows(t2, 1, ctx.bm(ctx.cur_lbl), ctx.bm(ctx.prev_lbl), ctx, 2, 1)
    three_rows(t2, 4, ctx.online(ctx.cur_lbl), ctx.online(ctx.prev_lbl), ctx, 2, 1)


def do_yoy(s, ctx, yoy):
    """전년 동월 데이터는 RAW 에 없음 → yoy.json 으로 받거나 비워둠."""
    t1, t2 = tables(s)
    ly = f"{ctx.y - 1}년 {ctx.m}월"
    blocks = [(t1, 1, "", ctx.total(ctx.cur_lbl), "total"),
              (t2, 1, "BM팀 ", ctx.bm(ctx.cur_lbl), "bm"),
              (t2, 4, "온라인사업팀 ", ctx.online(ctx.cur_lbl), "online")]
    for t, top, pre, cur, key in blocks:
        h = headers(t)
        set_cell(t.cell(top, 0), f"{pre}{ly}")
        set_cell(t.cell(top + 1, 0), f"{pre}{ctx.cur_lbl}")
        fill_row(t, top + 1, cur, h, 1, M, R)
        prev = (yoy or {}).get(key)
        if prev:
            prev = D.add(prev)
            fill_row(t, top, prev, h, 1, M, R)
            fill_cmp(t, top + 2, cur, prev, h, 1, M, R)
        else:
            for c in range(1, len(h)):
                set_cell(t.cell(top, c), "")
                set_cell(t.cell(top + 2, c), "")
    if not yoy:
        note(f"[YoY] {ly} 데이터가 RAW에 없어 전년 행/전년비교 행을 비워둠 → yoy.json 으로 넣거나 직접 입력")


def do_target(s, ctx, ytd=None):
    t = tables(s)[0]
    d = ctx.bm(ctx.cur_lbl)
    if ytd:
        y = D.add(ytd)
        for r, name in {1: "CTR", 2: "CPC", 3: "CPM", 4: "CPV", 5: "ROAS"}.items():
            cell = t.cell(r, 2)
            v = M(y, name)
            set_cell(cell, f"{v * 100:.2f}%" if name == "ROAS" else fmt_value(v, R(name), cell.text))
    set_cell(t.cell(0, 3), f"{ctx.cur_lbl} 달성")
    rows = {1: "CTR", 2: "CPC", 3: "CPM", 4: "CPV", 5: "ROAS"}
    for r, name in rows.items():
        cell = t.cell(r, 3)
        v = M(d, name)
        if name == "ROAS":
            set_cell(cell, f"{v * 100:.2f}%")
        else:
            set_cell(cell, fmt_value(v, R(name), cell.text))
    if not ytd:
        note("[BM 목표] '26년 달성'(연간 누적) 열은 1~5월 RAW가 없어 갱신하지 않음 → yoy.json 의 bm_ytd 로 입력")


BM_GROUPS = OrderedDict([
    ("브랜드검색", dict(세부="브랜드검색")),
    ("리테인", dict(세부="리테인")),
    ("서비스", dict(아젠다=["클리닝 서비스", "케어워런티"])),
    ("케어프로모션", dict(세부="케어프로모션")),
    ("케어프로모션_우수", dict(세부="케어프로모션_우수")),
    ("리뷰계정", dict(세부="리뷰계정")),
])


def bm_group(ctx, lbl, name):
    f = BM_GROUPS[name]
    df = ctx.r(lbl, 구분="BM", **f)
    if name == "리테인":
        df = df[df["아젠다"] != "브랜드검색"]
    return D.agg(df)


def do_agenda_mom(s, ctx):
    t = tables(s)[0]
    for i in range(1, len(t.rows), 3):
        name = cell_text(t.cell(i, 0)).strip("*")
        key = name if name in BM_GROUPS else next((k for k in BM_GROUPS if k in name), None)
        if not key:
            continue
        three_rows(t, i, bm_group(ctx, ctx.cur_lbl, key), bm_group(ctx, ctx.prev_lbl, key), ctx, 2, 1)


def do_agenda_detail(s, ctx):
    """아젠다별 DATA (당월 단일): 행 라벨(col0/col1)로 항목을 찾아 채움"""
    t = tables(s)[0]
    h = headers(t)
    lbl = ctx.cur_lbl
    item = {
        "검색광고": dict(세부="리테인", 아젠다="검색광고"),
        "제품인지": dict(세부="리테인", 아젠다="제품인지"),
        "인플루언서": dict(세부="리테인", 아젠다="인플루언서"),
        "클리닝 서비스": dict(아젠다="클리닝 서비스"),
        "케어프로모션": dict(세부="케어프로모션"),
        "케어프로모션_우수": dict(세부="케어프로모션_우수"),
        "케어워런티": dict(아젠다="케어워런티"),
        "롯데백화점인천": dict(아젠다="롯데백화점인천"),
        "콘텐츠 끌어오기": dict(세부="리뷰계정", 아젠다="콘텐츠 끌어오기"),
        "유튜브 인스트림": dict(세부="리뷰계정", 아젠다="유튜브 인스트림"),
    }
    subtotal = {
        "브랜드검색": dict(세부="브랜드검색"),
        "리테인": None,  # 아래에서 리테인 3개 합
        "서비스": dict(아젠다=["클리닝 서비스", "케어워런티"]),
        "별도 MIX (팝업/매장)": dict(세부="별도 MIX (팝업/매장)"),
        "리뷰계정": dict(세부="리뷰계정"),
    }
    listed = []
    for r in range(1, len(t.rows)):
        c0, c1 = cell_text(t.cell(r, 0)), cell_text(t.cell(r, 1))
        d = None
        if c1 in item:
            d = D.agg(ctx.r(lbl, 구분="BM", **item[c1]))
            listed.append(d)
        elif c0 == "합계":
            d = ctx.bm(lbl)  # 표에 없는 잔여 아젠다(예: 비용 0 전환) 포함 BM 전체
        elif c0 in subtotal and c1 in ("", "*"):
            if c0 == "리테인":
                d = D.add(*[D.agg(ctx.r(lbl, 구분="BM", **item[k])) for k in ("검색광고", "제품인지", "인플루언서")])
            else:
                d = D.agg(ctx.r(lbl, 구분="BM", **subtotal[c0]))
            if c0 == "브랜드검색":
                listed.append(d) if c1 == "" else None
        if d is not None:
            fill_row(t, r, d, h, 2, M, R)


def do_bs_device(s, ctx):
    t1, t2 = tables(s)
    g = lambda lbl, dev=None: D.agg(ctx.r(lbl, 아젠다="브랜드검색", **({"디바이스": dev} if dev else {})))
    three_rows(t1, 1, g(ctx.cur_lbl), g(ctx.prev_lbl), ctx, 2, 1)
    three_rows(t2, 1, g(ctx.cur_lbl, "PC"), g(ctx.prev_lbl, "PC"), ctx, 2, 1)
    three_rows(t2, 4, g(ctx.cur_lbl, "MO"), g(ctx.prev_lbl, "MO"), ctx, 2, 1)


def do_bs_keyword(s, ctx):
    t = tables(s)[0]
    kw = ctx.kw
    set_cell(t.cell(0, 1), f"{ctx.pm}월")
    set_cell(t.cell(0, 7), f"{ctx.m}월")
    cols = ["imp", "clk", "conv", "rev", "cart", "cartrev"]

    def row(m, k=None):
        df = kw[kw["m"] == m]
        if k is not None:
            df = df[df["키워드"] == k]
        return [float(df[c].sum()) for c in cols]

    known = set()
    last = len(t.rows) - 1
    for r in range(2, len(t.rows)):
        k = cell_text(t.cell(r, 0))
        if not k:
            continue
        is_total = k.lower() == "total"
        a = row(ctx.pm, None if is_total else k)
        b = row(ctx.m, None if is_total else k)
        known.add(k)
        for j, v in enumerate(a + b):
            set_cell(t.cell(r, 1 + j), f"{v:,.0f}")
        txt, color = fmt_cmp(b[0], a[0], False, "▲+0.00%")
        set_cell(t.cell(r, 13), txt, color)
    cur_kws = kw[kw["m"] == ctx.m].groupby("키워드")["imp"].sum()
    new = [k for k, v in cur_kws.items() if v > 0 and k not in known]
    if new:
        note(f"[브랜드검색 키워드] 표에 없는 신규 키워드: {', '.join(new)} (Total 에는 포함됨)")
    replace_chart(s, ctx)


def replace_chart(s, ctx):
    """오른쪽 '일자별 쿼리/전환수 추이' 그림을 당월 데이터 차트로 교체"""
    try:
        from chart import brand_search_daily_png
    except ImportError:
        note("[브랜드검색 키워드] matplotlib 미설치로 일자별 추이 그래프 갱신 안 됨")
        return
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    if not pics:
        return
    pic = max(pics, key=lambda p: p.width * p.height)
    png = brand_search_daily_png(ctx.kw, ctx.m)
    from pptx.parts.image import Image
    img_part, rid = s.part.get_or_add_image_part(io.BytesIO(png))
    pic._element.blipFill.blip.rEmbed = rid


def meta_type(ctx, lbl, typ):
    return D.agg(ctx.mt(lbl, type=typ))


def do_pa_total(s, ctx):
    t1, t2 = tables(s)
    both = lambda lbl: D.agg(ctx.mt(lbl, type=["트래픽", "전환"]))
    three_rows(t1, 1, both(ctx.cur_lbl), both(ctx.prev_lbl), ctx, 1, 0)
    three_rows(t2, 1, meta_type(ctx, ctx.cur_lbl, "트래픽"), meta_type(ctx, ctx.prev_lbl, "트래픽"), ctx, 2, 1)
    three_rows(t2, 4, meta_type(ctx, ctx.cur_lbl, "전환"), meta_type(ctx, ctx.prev_lbl, "전환"), ctx, 2, 1)


def _clear_merge(tr):
    for tc in tr.findall(qn("a:tc")):
        for a in ("rowSpan", "gridSpan", "vMerge", "hMerge"):
            if a in tc.attrib:
                del tc.attrib[a]


def do_pa_creative(s, ctx):
    """제품인지 소재 DATA: 당월 소재 목록으로 행을 다시 구성"""
    t = tables(s)[0]
    h = headers(t)
    tbl = t._tbl
    trs = tbl.findall(qn("a:tr"))
    data_tpl = copy.deepcopy(trs[2])
    total_tpl = None
    for tr in trs:
        if "total" in "".join(tr.itertext()).lower():
            total_tpl = copy.deepcopy(tr)
            break
    for tpl in (data_tpl, total_tpl):
        _clear_merge(tpl)
    for tr in trs[1:]:
        tbl.remove(tr)
    _clear_merge(trs[0])

    df = ctx.mt(ctx.cur_lbl, type=["전환", "트래픽"])
    plan = []  # (kind, typ, product, creative, d)
    for typ in ("전환", "트래픽"):
        sub = df[df["type"] == typ]
        g = sub.groupby(["product", "creative"], sort=True)
        for (prod, cre), x in g:
            d = D.agg(x)
            if d["imp"] == 0 and d["cost"] == 0:
                continue
            plan.append(("row", typ, prod, cre, d))
        plan.append(("total", typ, None, None, D.agg(sub)))

    for kind, typ, prod, cre, d in plan:
        tr = copy.deepcopy(data_tpl if kind == "row" else total_tpl)
        tbl.append(tr)
    # 행 객체 다시 읽기
    from pptx.table import Table
    t = Table(tbl, t._graphic_frame)
    # 1) 병합 먼저 (python-pptx merge 는 병합 셀 텍스트를 원점으로 모으므로 텍스트는 나중에)
    i = 1
    while i <= len(plan):
        kind, typ = plan[i - 1][0], plan[i - 1][1]
        if kind == "row":
            j = i
            while j + 1 <= len(plan) and plan[j][0] == "row" and plan[j][1] == typ:
                j += 1
            k = i
            while k <= j:
                prod = plan[k - 1][2]
                e = k
                while e + 1 <= j and plan[e][2] == prod:
                    e += 1
                if e > k:
                    t.cell(k, 1).merge(t.cell(e, 1))
                k = e + 1
            if j > i:
                t.cell(i, 0).merge(t.cell(j, 0))
            i = j + 1
        else:
            t.cell(i, 0).merge(t.cell(i, 2))
            i += 1
    # 2) 텍스트/값
    for i, (kind, typ, prod, cre, d) in enumerate(plan, start=1):
        for c in range(3):
            set_cell(t.cell(i, c), "")
    for i, (kind, typ, prod, cre, d) in enumerate(plan, start=1):
        if kind == "row":
            if i == 1 or plan[i - 2][1] != typ or plan[i - 2][0] != "row":
                set_cell(t.cell(i, 0), typ)
            if i == 1 or plan[i - 2][2] != prod or plan[i - 2][0] != "row":
                set_cell(t.cell(i, 1), prod)
            set_cell(t.cell(i, 2), cre)
        else:
            set_cell(t.cell(i, 0), f"{typ} total")
        fill_row(t, i, d, h, 3, M, R, skip_blank=False)
    # 병합/빈 셀에서 생성된 run 은 기본 글꼴 크기가 커서, 데이터 셀 크기로 통일
    sz = None
    for r_ in t._tbl.iter(qn("a:rPr")):
        if r_.get("sz"):
            sz = r_.get("sz")
            break
    trs_ = t._tbl.findall(qn("a:tr"))
    for ri, tr_ in enumerate(trs_):
        for ci, tc_ in enumerate(tr_.findall(qn("a:tc"))):
            for r_ in tc_.iter(qn("a:rPr")):
                # 광고그룹/광고명은 줄바꿈으로 표가 길어지지 않게 한 단계 작게
                r_.set("sz", "500" if (ri > 0 and ci in (1, 2)) else (sz or "600"))
            tcpr = tc_.find(qn("a:tcPr"))
            if tcpr is not None:
                tcpr.set("anchor", "ctr")
    # 행 높이를 기존 표 높이에 맞춰 축소
    n = len(plan) + 1
    frame = t._graphic_frame
    total_h = frame.height
    row_h = int(total_h / n)
    for tr in tbl.findall(qn("a:tr")):
        tr.set("h", str(row_h))
    if n > 27:
        note(f"[제품인지 소재] 소재 행이 {n - 1}개로 많아 표가 길어짐 → 슬라이드 확인 필요")


def do_influencer(s, ctx):
    t1, t2 = tables(s)
    inf = lambda lbl, name=None: D.agg(ctx.mt(lbl, type="인플루언서", **({"infl": name} if name else {})))
    three_rows(t1, 1, inf(ctx.cur_lbl), inf(ctx.prev_lbl), ctx, 1, 0)
    cur_names = (ctx.mt(ctx.cur_lbl, type="인플루언서").groupby("infl")["imp"].sum())
    cur_names = [k for k, v in cur_names.sort_values(ascending=False).items() if v > 0 and k != "협력광고"]
    existing = [cell_text(t2.cell(i, 0)).strip("*") for i in range(1, len(t2.rows), 3)]
    # 당월 운영 인플루언서 기준으로 슬롯 배정(기존 순서 유지, 빠진 자리는 신규로 대체)
    slots = [n if n in cur_names else None for n in existing]
    rest = [n for n in cur_names if n not in slots]
    for i, n in enumerate(slots):
        if n is None and rest:
            slots[i] = rest.pop(0)
    for i, n in enumerate(slots):
        top = 1 + i * 3
        if n is None:
            n = existing[i]
        set_cell(t2.cell(top, 0), n)
        three_rows(t2, top, inf(ctx.cur_lbl, n), inf(ctx.prev_lbl, n), ctx, 2, 1)
    if rest:
        note(f"[인플루언서] 표 슬롯 부족으로 빠진 인플루언서: {', '.join(rest)}")
    return slots


def do_service(s, ctx):
    t1, t2 = tables(s)
    svc = lambda lbl, a=None: D.agg(ctx.r(lbl, 구분="BM", 아젠다=a or ["클리닝 서비스", "케어워런티"]))
    three_rows(t1, 1, svc(ctx.cur_lbl), svc(ctx.prev_lbl), ctx, 1, 0)
    for top in (1, 4):
        name = cell_text(t2.cell(top, 0))
        a = "케어워런티" if "케어" in name else "클리닝 서비스"
        set_cell(t2.cell(top, 1), f"{ctx.pm}월")
        set_cell(t2.cell(top + 1, 1), f"{ctx.m}월")
        h = headers(t2)
        fill_row(t2, top, svc(ctx.prev_lbl, a), h, 2, M, R)
        fill_row(t2, top + 1, svc(ctx.cur_lbl, a), h, 2, M, R)
        fill_cmp(t2, top + 2, svc(ctx.cur_lbl, a), svc(ctx.prev_lbl, a), h, 2, M, R)
    note("[서비스] 우수소재 이미지·CTR 캡션은 수동 교체 필요")


def do_online(s, ctx):
    t1, t2 = tables(s)
    three_rows(t1, 1, ctx.online(ctx.cur_lbl), ctx.online(ctx.prev_lbl), ctx, 1, 0)
    for top in range(1, len(t2.rows), 3):
        name = cell_text(t2.cell(top, 0))
        three_rows(t2, top, ctx.platform(ctx.cur_lbl, name), ctx.platform(ctx.prev_lbl, name), ctx, 2, 1)


# ================================================================ labels
LABEL_RULES = [
    (r"\d{1,2}월\. 알로소", lambda c: f"{c.m}월. 알로소"),
    (r"BM팀 \d{1,2}월 운영성과", lambda c: f"BM팀 {c.m}월 운영성과"),
    (r"온라인사업팀 \d{1,2}월 운영성과", lambda c: f"온라인사업팀 {c.m}월 운영성과"),
    (r"Alloso \d{1,2}월 운영", lambda c: f"Alloso {c.m}월 운영"),
    (r"\d{2}\.\d{2}월", lambda c: f"{c.y}.{c.m:02d}월"),
    (r"20\d{2}년 \d{2}월", lambda c: f"20{c.y}년 {c.m:02d}월"),
    (r"(?<!20)\d{2}년 \d{2}월", lambda c: f"{c.y}년 {c.m:02d}월"),
]


def replace_in_paragraph(p, pattern, repl):
    runs = list(p.runs)
    if not runs:
        return
    text = "".join(r.text for r in runs)
    m = re.search(pattern, text)
    if not m:
        return
    a, b = m.span()
    pos = 0
    first = True
    for r in runs:
        t = r.text
        s, e = pos, pos + len(t)
        pos = e
        if e <= a or s >= b:
            continue
        lo, hi = max(a, s) - s, min(b, e) - s
        r.text = t[:lo] + (repl if first else "") + t[hi:]
        first = False


def update_labels(prs, ctx):
    for s in prs.slides:
        if label_of(s).endswith("기획전") and not tables(s):
            note(f"[온사 기획전] '{label_of(s)}' 슬라이드는 전월 기획전 이미지라 그대로 둠 → 당월 기획전으로 교체 필요")
            continue
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            if sh.is_placeholder and sh.placeholder_format.idx == 0:
                continue
            for p in sh.text_frame.paragraphs:
                for pat, f in LABEL_RULES:
                    replace_in_paragraph(p, pat, f(ctx))


# ================================================================ texts
def body_shape(slide):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.name.startswith("내용 개체 틀"):
            return sh
    return None


def title_shape(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.placeholder_format.idx == 0:
            return sh
    return None


def set_paragraph_text(p, text):
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run().text = text


def apply_texts(slide, spec):
    if "title" in spec and title_shape(slide) is not None:
        set_paragraph_text(title_shape(slide).text_frame.paragraphs[0], spec["title"])
    if "bullets" in spec and body_shape(slide) is not None:
        tf = body_shape(slide).text_frame
        ps = list(tf.paragraphs)
        bullets = spec["bullets"]
        # 문단 수 맞추기 (첫 문단 서식 복제)
        while len(ps) < len(bullets):
            new = copy.deepcopy(ps[0]._p)
            ps[-1]._p.addnext(new)
            ps = list(tf.paragraphs)
        for p in ps[len(bullets):]:
            p._p.getparent().remove(p._p)
        for p, txt in zip(tf.paragraphs, bullets):
            set_paragraph_text(p, txt)


# ================================================================ exhibits
def drop_slides(prs, slides):
    sld = prs.slides._sldIdLst
    for s in slides:
        for sid in list(sld):
            if prs.part.related_part(sid.get(qn("r:id"))) is s.part:
                prs.part.drop_rel(sid.get(qn("r:id")))
                sld.remove(sid)


def do_exhibits(prs, ctx, events):
    from pptx.util import Emu, Pt
    from exhibit import add_media_table, is_exhibit_slide
    slides = [s for s in prs.slides if is_exhibit_slide(s, label_of, tables)]
    if len(events) > len(slides):
        note(f"[온사 기획전] 기획전 {len(events)}개 > 슬라이드 {len(slides)}장 → 앞에서부터 {len(slides)}개만 생성")
    for s, ev in zip(slides, events):
        df = ctx.r(ctx.cur_lbl, 구분="기획전", 세부=ev["세부"])
        if "기획전 구분" in ev:
            df = df[df["기획전 구분"] == ev["기획전 구분"]]
        pics = [sh for sh in s.shapes if sh.shape_type == 13]
        wide = max(pics, key=lambda p: p.width) if pics else None
        left, top, width = (wide.left, wide.top, wide.width) if wide else (Emu(609600), Emu(5300000), Emu(11000000))
        for p in pics:
            if p is not wide:
                tb = s.shapes.add_textbox(Emu(609600), Emu(2600000), p.width, Emu(300000))
                tb.text_frame.text = "[소재별 DATA 삽입 예정]"
                tb.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
                tb.text_frame.paragraphs[0].runs[0].font.color.rgb = __import__("pptx").dml.color.RGBColor(0x99, 0x99, 0x99)
            p._element.getparent().remove(p._element)
        gf, rows = add_media_table(s, df, left, top, width)
        # 표가 슬라이드 아래로 넘치면 위로 당김
        bottom = prs.slide_height - Emu(250000)
        if gf.top + gf.height > bottom:
            gf.top = max(Emu(2000000), bottom - gf.height)
        apply_texts(s, {k: v for k, v in ev.items() if k in ("title", "bullets")})
    drop_slides(prs, slides[len(events):])


# ================================================================ main
def classify(slide):
    lab = label_of(slide)
    ts = tables(slide)
    if "운영 주요 아젠다" in lab:
        return "calendar"
    if not ts:
        return None
    h0 = cell_text(ts[0].cell(0, 0))
    if lab == "TOTAL SUMMARY":
        return "target" if h0 == "상세구분" else "mom_total"
    if lab.startswith("Total YoY"):
        return "yoy"
    if "BM팀 아젠다" in lab:
        return "agenda_mom" if h0 == "월별" else "agenda_detail"
    if lab.endswith("브랜드검색"):
        return "bs_keyword" if h0 == "키워드" else "bs_device"
    if lab.endswith("제품인지"):
        return "pa_creative" if h0 == "캠페인" else "pa_total"
    if lab.endswith("인플루언서"):
        return "influencer"
    if lab.endswith("서비스"):
        return "service"
    if "온사팀 아젠다" in lab:
        return "online"
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", required=True)
    ap.add_argument("--ppt", required=True)
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--month", type=int, required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--texts")
    ap.add_argument("--yoy")
    ap.add_argument("--drop-care", action="store_true", help="케어프로모션 섹션 슬라이드 삭제")
    ap.add_argument("--events", help="온사 기획전 슬라이드 설정 JSON (exhibit.py 참고)")
    a = ap.parse_args()

    ctx = Ctx(a.raw, a.year, a.month)
    prs = Presentation(a.ppt)
    yoy = json.load(open(a.yoy, encoding="utf-8")) if a.yoy else None
    texts = json.load(open(a.texts, encoding="utf-8")) if a.texts else {}

    kinds = []
    for idx, s in enumerate(prs.slides, start=1):
        k = classify(s)
        kinds.append(k)
        if k == "mom_total":
            do_mom_total(s, ctx)
        elif k == "yoy":
            do_yoy(s, ctx, yoy)
        elif k == "target":
            do_target(s, ctx, (yoy or {}).get("bm_ytd"))
        elif k == "agenda_mom":
            do_agenda_mom(s, ctx)
        elif k == "agenda_detail":
            do_agenda_detail(s, ctx)
        elif k == "bs_device":
            do_bs_device(s, ctx)
        elif k == "bs_keyword":
            do_bs_keyword(s, ctx)
        elif k == "pa_total":
            do_pa_total(s, ctx)
        elif k == "pa_creative":
            do_pa_creative(s, ctx)
        elif k == "influencer":
            do_influencer(s, ctx)
        elif k == "service":
            do_service(s, ctx)
        elif k == "online":
            do_online(s, ctx)
        spec = texts.get(k) if k else None
        spec = texts.get(str(idx), spec)
        if spec:
            apply_texts(s, spec)

    if a.events:
        do_exhibits(prs, ctx, json.load(open(a.events, encoding="utf-8")))
    update_labels(prs, ctx)
    from compare import fix_all
    fix_all(prs)

    if a.drop_care:
        sld = prs.slides._sldIdLst
        ids = list(sld)
        drop = []
        for i, s in enumerate(prs.slides):
            txt = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)
            is_cover = "MONTHLY REVIEW" in txt
            if "케어프로모션" in label_of(s) or (is_cover and ("케어프로모션" in txt or "테일러프로모션" in txt)):
                drop.append(i)
        for i in reversed(drop):
            rid = ids[i].get(qn("r:id"))
            prs.part.drop_rel(rid)
            sld.remove(ids[i])
        print(f"케어프로모션 슬라이드 {len(drop)}장 삭제: {[i + 1 for i in drop]}")

    prs.save(a.out)
    print("slide kinds:", {i + 1: k for i, k in enumerate(kinds) if k})
    print("\n확인 필요:")
    for n in dict.fromkeys(NOTES):
        print(" -", n)


if __name__ == "__main__":
    main()
