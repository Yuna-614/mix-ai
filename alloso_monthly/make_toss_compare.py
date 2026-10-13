"""토스 LG 기획전 8월 vs 9월 비교 1장 (월간리뷰 서식).

입력: 토스애즈 맞춤보고서 CSV (일자·소재 단위, 광고 진입/랜딩 직전 지표 포함)
  python make_toss_compare.py 기준.pptx toss.csv out.pptx [--split 2026-08-29]
- 8월은 CTR 급변 시점(--split) 전/후로 나눠 보여줌
"""
import copy
import sys

import pandas as pd
from pptx import Presentation
from pptx.util import Emu

import build as B
from exhibit import GRAND_FILL, HEAD_FILL, SUB_FILL, TOTAL_FILL, _write
from pptx_cells import fmt_cmp, rnd

SRC, CSV, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
SPLIT = pd.Timestamp(sys.argv[sys.argv.index("--split") + 1]) if "--split" in sys.argv else pd.Timestamp("2026-08-29")

d = pd.read_csv(CSV).rename(columns={
    "집행 비용 (VAT 제외) (₩)": "cost", "주요 노출 수": "imp", "주요 클릭 수": "clk",
    "광고 진입 페이지 도달 수": "reach", "광고 진입 페이지 노출 수": "e_imp", "랜딩 직전 페이지 노출 수": "l_imp",
    "광고 진입 클릭 수": "e_clk", "랜딩 직전 클릭 수": "l_clk"})
d["date"] = pd.to_datetime(d["이벤트 발생 날짜"])
same_basis = bool((d.imp == d.e_imp).all() and (d.imp == d.l_imp).all() and (d.clk == d.e_clk).all() and (d.clk == d.l_clk).all())


def agg(x):
    return dict(cost=float(x.cost.sum()), imp=float(x.imp.sum()), clk=float(x.clk.sum()),
                reach=float(x.reach.sum()), days=int(x.date.nunique()))


def fmt(v, kind):
    if kind == "pct":
        return f"{rnd(v, 2):.2f}%"
    if kind == "dec1":
        return f"{rnd(v, 1):.1f}"
    return f"{rnd(v):,.0f}"


def row_vals(a):
    return [fmt(a["cost"], "i"), fmt(a["imp"], "i"), fmt(a["clk"], "i"), fmt(a["clk"] / a["imp"] * 100, "pct"),
            fmt(a["cost"] / a["clk"], "i"), fmt(a["cost"] / a["imp"] * 1000, "i"),
            fmt(a["reach"] / a["days"], "i"), fmt(a["imp"] / a["reach"], "dec1")]


def per(x):
    return f"{x.date.min().month}/{x.date.min().day} ~ {x.date.max().month}/{x.date.max().day}"


aug = d[d.date.dt.month == 8]
sep = d[d.date.dt.month == 9]
a1, a2 = aug[aug.date < SPLIT], aug[aug.date >= SPLIT]
A, A1, A2, S = agg(aug), agg(a1), agg(a2), agg(sep)
aug_name = aug["캠페인명"].iloc[0].split("_")[0]
plan = [("8월", aug_name, per(a1), A1, None), ("", aug_name, per(a2), A2, None),
        ("8월 합계", aug_name, per(aug), A, TOTAL_FILL)]
camps = list(dict.fromkeys(sep["캠페인명"]))
for i, cname in enumerate(camps):
    x = sep[sep["캠페인명"] == cname]
    plan.append(("9월" if i == 0 else "", cname, per(x), agg(x), None))
plan.append(("9월 합계", sep["광고세트명"].iloc[0], per(sep), S, TOTAL_FILL))

COLS = ["구분", "캠페인", "기간", "광고비", "노출수", "클릭수", "CTR", "CPC", "CPM", "일평균 도달", "평균 빈도"]

p = Presentation(SRC)
slides = list(p.slides)
base = next(s for s in slides if "모수 확보" in B.label_of(s))
svc = next(s for s in slides if B.label_of(s).endswith("서비스"))
tri = next(sh for sh in svc.shapes if sh.has_text_frame and "▶" in sh.text_frame.text)
B.drop_slides(p, [s for s in slides if s is not base])
s = base
for sh in list(s.shapes):
    if sh.has_table or (sh.has_text_frame and not sh.is_placeholder and sh.text_frame.text.strip().endswith("DATA")):
        sh._element.getparent().remove(sh._element)
for sh in s.shapes:
    if sh.has_text_frame and sh.name.startswith("텍스트 개체 틀"):
        B.set_paragraph_text(sh.text_frame.paragraphs[0], "9월. 알로소 온라인사업팀 기획전_ 토스")
ctr = lambda a: a["clk"] / a["imp"] * 100
day_before = d[d.date == SPLIT - pd.Timedelta(days=1)]
day_split = d[d.date == SPLIT]
B.apply_texts(s, {
    "title": "토스 LG 기획전, 광고비 33% 절감 속 8월 후반 수준 CTR 유지",
    "bullets": [
        f"9월 광고비 {S['cost'] / 1e4:,.0f}만원(-33%)으로 노출 {S['imp'] / 1e4:,.0f}만 회 확보, 보눔 긴·짧은 버전 CTR 1.3~1.4%로 고르게 집계",
        f"토스 CTR은 {SPLIT.month}/{SPLIT.day}부터 동일 소재·예산에서도 1%대로 형성"
        f"({SPLIT.month}/{SPLIT.day - 1} {ctr(agg(day_before)):.2f}% → {SPLIT.month}/{SPLIT.day} {ctr(agg(day_split)):.2f}%), 8월 후반과 유사 수준",
        f"9월은 일평균 도달 {S['reach'] / S['days'] / 1e3:.1f}천 명·빈도 {S['imp'] / S['reach']:.1f}회로 노출 집중, 타겟 모수 확대 시 CPC 개선 여지",
    ]})
el = copy.deepcopy(tri._element)
s.shapes._spTree.append(el)
lab = s.shapes[-1]
lab.left, lab.top, lab.width = Emu(338137), Emu(2500000), Emu(4500000)
B.set_paragraph_text(lab.text_frame.paragraphs[0], "▶ 토스 LG 기획전 8월 vs 9월 비교 DATA")

n = len(plan) + 2
w = Emu(11350000)
gf = s.shapes.add_table(n, len(COLS), Emu(420000), Emu(2850000), w, Emu(250000) * n)
t = gf.table
t._tbl.tblPr.set("firstRow", "0")
t._tbl.tblPr.set("bandRow", "0")
widths = [0.075, 0.17, 0.095] + [0.66 / 8] * 8
for c, f in enumerate(widths):
    t.columns[c].width = int(w * f)
for c, h in enumerate(COLS):
    _write(t.cell(0, c), h, True, "FFFFFF", HEAD_FILL, size=9)
for i, (g, name, pr, a, fill) in enumerate(plan, start=1):
    for c, v in enumerate([g, name, pr] + row_vals(a)):
        _write(t.cell(i, c), v, fill=fill or (SUB_FILL if c == 0 else None), size=9)
r = n - 1
_write(t.cell(r, 0), "전월 비교 (합계)", True, fill=GRAND_FILL, size=9)
for c in (1, 2):
    _write(t.cell(r, c), "", fill=GRAND_FILL, size=9)
t.cell(r, 0).merge(t.cell(r, 2))
calc = [("cost", False), ("imp", False), ("clk", False), ("ctr", True), ("cpc", False), ("cpm", False), ("reach_d", False), ("freq", False)]
fn = {"ctr": lambda a: a["clk"] / a["imp"], "cpc": lambda a: a["cost"] / a["clk"], "cpm": lambda a: a["cost"] / a["imp"] * 1000,
      "reach_d": lambda a: a["reach"] / a["days"], "freq": lambda a: a["imp"] / a["reach"]}
for j, (k, rate) in enumerate(calc):
    cur, prev = (fn[k](S), fn[k](A)) if k in fn else (S[k], A[k])
    txt, color = fmt_cmp(cur, prev, rate, "▲+0.00%P" if rate else "▲+0.00%")
    _write(t.cell(r, 3 + j), txt, True, color or "000000", GRAND_FILL, size=9)
# 구분 열 병합 (8월 전·후반 / 9월 캠페인들)
t.cell(1, 0).merge(t.cell(2, 0))
first9, last9 = 4, 3 + len(camps)
if last9 > first9:
    t.cell(first9, 0).merge(t.cell(last9, 0))
p.save(OUT)
print("same basis (주요=광고진입=랜딩직전):", same_basis)
for g, name, pr, a, _ in plan:
    print(g or "  ", pr, row_vals(a))
