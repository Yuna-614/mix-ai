"""수기 추가 장표 처리: 케어프로모션 우수소재 비교행, 제품별 모수 확보 표."""
import json

import build as B
from compare import fix_table
from pptx_cells import set_cell


def fill_audience(slide, spec):
    t = [sh for sh in slide.shapes if sh.has_table][0].table
    set_cell(t.cell(0, 1), "타겟 (구매자 제외)")
    set_cell(t.cell(0, 2), "모수 규모")
    rows = spec["rows"]
    body = len(t.rows) - 2  # 헤더, Total 제외
    if len(rows) > body:
        B.note(f"[제품별 모수] 표 행 {body}개 < 제품 {len(rows)}개")
    for i in range(body):
        name, size = rows[i] if i < len(rows) else ("", "")
        set_cell(t.cell(i + 1, 0), name)
        set_cell(t.cell(i + 1, 1), spec["target"] if name else "")
        set_cell(t.cell(i + 1, 2), size)
    set_cell(t.cell(len(t.rows) - 1, 2), spec.get("total", ""))
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().endswith("DATA") and not sh.is_placeholder:
            B.set_paragraph_text(sh.text_frame.paragraphs[0], "제품별 모수 확보 현황 DATA")


def apply_extra(prs, audience=None, texts=None):
    texts = texts or {}
    for s in prs.slides:
        lab = B.label_of(s)
        if "우수소재" in lab:
            for sh in s.shapes:
                if sh.has_table:
                    fix_table(sh.table)
            if "care_best" in texts:
                B.apply_texts(s, texts["care_best"])
        elif "모수 확보" in lab:
            if audience:
                fill_audience(s, audience)
            if "audience" in texts:
                B.apply_texts(s, texts["audience"])
