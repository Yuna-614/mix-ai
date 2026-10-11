"""이미 사람이 손본 PPT(예: v3)에 부분 갱신만 적용.

python patch_deck.py --raw RAW.xlsx --ppt v3.pptx --year 26 --month 9 --out v4.pptx \
    --texts texts/2026-09.json [--only agenda_mom,agenda_detail]
  - --only 에 지정한 종류의 표만 RAW 로 다시 채움 (기본: agenda_mom,agenda_detail)
  - 모든 표의 비교행 재계산 + ▲빨강/▼파랑 통일
  - texts 의 상단문구 적용 (기획전 슬라이드는 첫 불릿만 events 로 교체 가능)
"""
import argparse
import json

from pptx import Presentation

import build as B
from compare import fix_all


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", required=True)
    ap.add_argument("--ppt", required=True)
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--month", type=int, required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--texts")
    ap.add_argument("--events")
    ap.add_argument("--only", default="agenda_mom,agenda_detail")
    a = ap.parse_args()
    ctx = B.Ctx(a.raw, a.year, a.month)
    prs = Presentation(a.ppt)
    only = set(a.only.split(",")) if a.only else set()
    texts = json.load(open(a.texts, encoding="utf-8")) if a.texts else {}
    events = json.load(open(a.events, encoding="utf-8")) if a.events else []
    handlers = {"agenda_mom": B.do_agenda_mom, "agenda_detail": B.do_agenda_detail,
                "bs_device": B.do_bs_device, "mom_total": B.do_mom_total, "online": B.do_online}
    for s in prs.slides:
        k = B.classify(s)
        if k in only and k in handlers:
            handlers[k](s, ctx)
        if k in texts:
            B.apply_texts(s, texts[k])
        title = B.title_shape(s)
        if events and title is not None:
            for ev in events:
                if title.text_frame.text.strip() == ev["title"] and ev.get("bullets") and B.body_shape(s):
                    B.set_paragraph_text(B.body_shape(s).text_frame.paragraphs[0], ev["bullets"][0])
    n = fix_all(prs)
    prs.save(a.out)
    print(f"비교 셀 {n}개 재계산, 저장: {a.out}")


if __name__ == "__main__":
    main()
