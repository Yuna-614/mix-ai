"""10월 사티베베 아젠다 운영 현황 1장짜리 PPT (월간리뷰 서식)."""
import copy
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt

import build as B
from exhibit import HEAD_FILL, _write

SRC, IMG, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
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
        B.set_paragraph_text(sh.text_frame.paragraphs[0], "10월. 알로소 사티베베 아젠다 운영 현황")
B.apply_texts(s, {
    "title": "10월 사티베베 집중 운영 중, BM·온사 전반에서 안정적인 반응 확보",
    "bullets": [
        "제품인지: '아지트(블랙)' 구매 6건·ROAS 1,128%로 성과 최다, '출입' 소재 CTR 8.88%·구매 3건",
        "온사팀: 사티베베 활용 소재 초반 CTR 7%대로 높게 시작해 현재 4~5%대로 안정적으로 유지",
        "리뷰계정: 사티베베 솔업 영상 유튜브 인스트림 운영, 참여율 8.34%·CPV 65원으로 효율적 조회 확보",
    ]})


def label(text, x, y, w=Emu(4500000)):
    el = copy.deepcopy(tri._element)
    s.shapes._spTree.append(el)
    sh = s.shapes[-1]
    sh.left, sh.top, sh.width = x, y, w
    B.set_paragraph_text(sh.text_frame.paragraphs[0], text)


M = Emu
top = M(2520000)
label("▶ 사티베베 소재별 DATA (10월 운영 중)", M(338137), top)
img = s.shapes.add_picture(f"{IMG}/25.png", M(420000), top + M(290000), width=M(11350000))
img.line.color.rgb = RGBColor(0xD9, 0xD9, 0xD9)
img.line.width = Pt(0.75)
y2 = img.top + img.height + M(130000)
label("▶ 리뷰계정 사티베베 솔업영상 유튜브 인스트림 성과", M(338137), y2, M(5500000))

# 구글 애즈 열 이름 기준 (최적화 점수 7.4%는 성과 지표가 아니라 제외)
cols = ["캠페인", "노출수", "TrueView 조회수", "상호작용 수", "상호작용 발생률", "클릭수", "비용",
        "평균 CPM", "TrueView 평균 CPV", "평균 비용", "CTR"]
imp, view, eng, clk, cost = 7448, 307, 621, 0, 20039
vals = ["BM_리뷰계정_유튜브_노출_26.10_사티베베_솔업영상", f"{imp:,}", f"{view:,}", f"{eng:,} (참여수)",
        f"{eng / imp:.2%}", f"{clk:,}", f"₩{cost:,}", f"₩{round(cost / imp * 1000):,}",
        f"₩{round(cost / view):,}", f"₩{round(cost / eng):,}", f"{clk / imp:.2%}"]
w = M(11350000)
gf = s.shapes.add_table(2, len(cols), M(420000), y2 + M(290000), w, M(185000) * 2)
t = gf.table
t._tbl.tblPr.set("firstRow", "0")
t._tbl.tblPr.set("bandRow", "0")
first = int(w * 0.27)
rest = (w - first) // (len(cols) - 1)
t.columns[0].width = first
for c in range(1, len(cols)):
    t.columns[c].width = rest
for c, h in enumerate(cols):
    _write(t.cell(0, c), h, True, "FFFFFF", HEAD_FILL)
    _write(t.cell(1, c), vals[c])
print("table bottom", gf.top + gf.height, "slide", p.slide_height)
p.save(OUT)
