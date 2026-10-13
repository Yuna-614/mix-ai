"""토스 LG 기획전 8월 vs 9월 비교 1장 (월간리뷰 서식). 입력: 토스 광고 리포트 CSV."""
import copy
import csv
import sys

from pptx import Presentation
from pptx.util import Emu

import build as B
from exhibit import GRAND_FILL, HEAD_FILL, SUB_FILL, TOTAL_FILL, _write
from pptx_cells import fmt_cmp, rnd

SRC, CSV, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rows = list(csv.DictReader(open(CSV, encoding="utf-8-sig")))


def rec(r):
    return dict(cost=float(r["집행 비용 (VAT 제외) (₩)"]), imp=float(r["주요 노출 수"]), clk=float(r["주요 클릭 수"]))


aug = [(r["캠페인명"], rec(r)) for r in rows if "0818" in r["캠페인명"]]
sep = [(r["캠페인명"], rec(r)) for r in rows if "09" in r["캠페인명"].split("_")[-1][:2]]
tot = lambda xs: {k: sum(x[1][k] for x in xs) for k in ("cost", "imp", "clk")}
A, S = tot(aug), tot(sep)

COLS = ["구분", "캠페인", "기간", "광고비", "노출수", "클릭수", "CTR", "CPC", "CPM"]


def vals(d):
    return [f"{rnd(d['cost']):,.0f}", f"{rnd(d['imp']):,.0f}", f"{rnd(d['clk']):,.0f}",
            f"{rnd(d['clk'] / d['imp'] * 100, 2):.2f}%", f"{rnd(d['cost'] / d['clk']):,.0f}",
            f"{rnd(d['cost'] / d['imp'] * 1000):,.0f}"]


def period(name):
    p = name.split("_")[-1]
    return f"{int(p[:2])}/{int(p[2:4])} ~ {int(p[5:7])}/{int(p[7:9])}"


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
ctr_a, ctr_s = A["clk"] / A["imp"] * 100, S["clk"] / S["imp"] * 100
B.apply_texts(s, {
    "title": "토스 LG 기획전, 광고비 33% 효율화 속 노출 89만 회 확보",
    "bullets": [
        f"9월 LG 연계행사 기획전 {len(sep)}개 캠페인 운영, 광고비 {S['cost'] / 1e4:,.0f}만원으로 노출 {S['imp'] / 1e4:,.0f}만 회 확보 (CPM {S['cost'] / S['imp'] * 1000:,.0f}원)",
        f"토스 클릭 집계 방식 변경으로 CTR {ctr_a:.2f}% → {ctr_s:.2f}%로 하향 집계 (기존 10%대 → 1~2%대)",
        "캠페인별로는 9/18 시작 캠페인 CTR 1.60%, 9/22 시작 캠페인 CPM 1,295원으로 각각 클릭·노출 효율 우수",
    ]})
el = copy.deepcopy(tri._element)
s.shapes._spTree.append(el)
lab = s.shapes[-1]
lab.left, lab.top, lab.width = Emu(338137), Emu(2500000), Emu(4500000)
B.set_paragraph_text(lab.text_frame.paragraphs[0], "▶ 토스 LG 기획전 8월 vs 9월 비교 DATA")

plan = [("8월", aug[0][0], period(aug[0][0]), A, None)]
for name, d in sep:
    plan.append(("9월", name, period(name), d, None))
plan.append(("9월 합계", "LG 연계행사 기획전", "9/18 ~ 9/30", S, TOTAL_FILL))
n = len(plan) + 2
w = Emu(11350000)
gf = s.shapes.add_table(n, len(COLS), Emu(420000), Emu(2850000), w, Emu(260000) * n)
t = gf.table
t._tbl.tblPr.set("firstRow", "0")
t._tbl.tblPr.set("bandRow", "0")
widths = [0.09, 0.22, 0.11] + [0.58 / 6] * 6
for c, f in enumerate(widths):
    t.columns[c].width = int(w * f)
for c, h in enumerate(COLS):
    _write(t.cell(0, c), h, True, "FFFFFF", HEAD_FILL, size=10)
for i, (g, name, per, d, fill) in enumerate(plan, start=1):
    if i > 1 and plan[i - 2][0] == g:
        g = ""  # 병합될 셀은 비워둠(병합 시 텍스트가 합쳐지지 않도록)
    for c, v in enumerate([g, name, per] + vals(d)):
        _write(t.cell(i, c), v, fill=fill or (SUB_FILL if c == 0 else None), size=10)
# 증감 행 (9월 합계 vs 8월)
r = n - 1
_write(t.cell(r, 0), "전월 비교", True, fill=GRAND_FILL, size=10)
for c in (1, 2):
    _write(t.cell(r, c), "", fill=GRAND_FILL, size=10)
t.cell(r, 0).merge(t.cell(r, 2))
pairs = [("cost", False, "%"), ("imp", False, "%"), ("clk", False, "%"), ("ctr", True, "%P"), ("cpc", False, "%"), ("cpm", False, "%")]
calc = {"ctr": lambda d: d["clk"] / d["imp"], "cpc": lambda d: d["cost"] / d["clk"], "cpm": lambda d: d["cost"] / d["imp"] * 1000}
for j, (k, rate, suf) in enumerate(pairs):
    a, b = (calc[k](S), calc[k](A)) if k in calc else (S[k], A[k])
    txt, color = fmt_cmp(a, b, rate, "▲+0.00" + suf)
    _write(t.cell(r, 3 + j), txt, True, color or "000000", GRAND_FILL, size=10)
# 9월 행 구분 병합
first9 = 2
last9 = 1 + len(sep)
if last9 > first9:
    t.cell(first9, 0).merge(t.cell(last9, 0))
p.save(OUT)
print({"8월": A, "9월": S})
