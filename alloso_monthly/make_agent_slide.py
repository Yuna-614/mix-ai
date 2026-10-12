"""소재 제작 AI 에이전트 소개 1장짜리 PPT (월간리뷰 서식 그대로)."""
import copy
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt

import build as B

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
        B.set_paragraph_text(sh.text_frame.paragraphs[0], "AI 소재 제작 에이전트 소개")
B.apply_texts(s, {
    "title": "캘리버 팀 자체 개발 AI 에이전트, 소재 제작부터 채널 운영까지",
    "bullets": [
        "자사 개발팀(캘리버 팀)이 개발, 등록된 실제 제품 사진 기반으로 광고 소재 이미지 제작",
        "소비자 검색 키워드 기반 장면 연출, 매체별 규격·장수·로고 위치 선택해 한 번에 생성",
        "인스타·블로그 게시글 제작, 인스타그램 댓글 모니터링, 캠페인 일정 관리까지 지원",
    ]})


def label(text, x, y, w=Emu(3000000)):
    el = copy.deepcopy(tri._element)
    s.shapes._spTree.append(el)
    sh = s.shapes[-1]
    sh.left, sh.top, sh.width = x, y, w
    B.set_paragraph_text(sh.text_frame.paragraphs[0], text)


def pic(name, x, y, w=None, h=None):
    sh = s.shapes.add_picture(f"{IMG}/{name}.png", x, y, w, h)
    sh.line.color.rgb = RGBColor(0xD9, 0xD9, 0xD9)
    sh.line.width = Pt(0.75)
    return sh


M = Emu
top = M(2520000)
label("▶ 제품 카탈로그", M(338137), top)
a = pic("20", M(420000), top + M(290000), w=M(4800000))
y2 = a.top + a.height + M(110000)
label("▶ 이미지 스튜디오", M(338137), y2)
pic("21", M(420000), y2 + M(290000), w=M(4800000))
label("▶ 키워드·규격·로고 설정", M(5450000), top, M(2400000))
pic("22", M(5530000), top + M(290000), h=M(3780000))
label("▶ 통합 스튜디오 (블로그·인스타)", M(7900000), top, M(4000000))
d = pic("24", M(7980000), top + M(290000), w=M(3900000))
y4 = d.top + d.height + M(130000)
label("▶ 운영 관리 기능", M(7900000), y4)
tb = s.shapes.add_textbox(M(7980000), y4 + M(280000), M(3900000), M(1300000))
tf = tb.text_frame
tf.word_wrap = True
for k, txt in enumerate(["인스타그램 · 블로그 게시글 제작", "인스타그램 댓글 모니터링",
                         "캠페인 일정 관리 (캠페인 캘린더)", "콘텐츠 보관함 · 컨펌 대기함 · 메일링 자동화"]):
    para = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
    r = para.add_run()
    r.text = "• " + txt
    r.font.size = Pt(11)
    r.font.name = "Pretendard"
p.save(OUT)
