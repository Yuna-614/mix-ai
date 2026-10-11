"""표 안의 비교행(전월/전년 비교)을 바로 위 두 행 값으로 다시 계산하고 ▲빨강/▼파랑으로 통일.

엑셀에서 붙여넣은 표(#DIV/0!, ▲+00, 색상 뒤섞임)도 이 함수로 정리된다.
"""
import re

import data as D
from pptx_cells import DOWN_COLOR, UP_COLOR, cell_text, fmt_cmp, set_cell

SKIP_HEAD = {"키워드"}


def _num(txt, rate):
    t = txt.replace(",", "").replace("원", "").replace(" ", "").replace("%P", "").replace("%", "")
    if t in ("", "-", "　") or t.startswith("#"):
        return None
    try:
        v = float(t)
    except ValueError:
        return None
    return v / 100 if rate else v


def _is_cmp_row(cells):
    label = " ".join(cells[:3])
    if "비교" in label:
        return True
    vals = [c for c in cells[1:] if c not in ("", "　")]
    return bool(vals) and sum(c.startswith(("▲", "▼", "#")) for c in vals) >= len(vals) * 0.6


def _header(t):
    h = [cell_text(c) for c in t.rows[0].cells]
    return h


def fix_table(t):
    h = _header(t)
    if not h or h[0] in SKIP_HEAD:
        return 0
    n = 0
    for r in range(3, len(t.rows) + 1):
        if r >= len(t.rows):
            break
        cells = [cell_text(c) for c in t.rows[r].cells]
        if not _is_cmp_row(cells):
            continue
        for c, name in enumerate(h):
            old = cells[c]
            if not name or not (old.startswith(("▲", "▼", "#")) or old == "-"):
                continue
            try:
                rate = D.is_rate(name)
                D.metric({k: 1 for k in D.SUM_KEYS}, name)
            except KeyError:
                if name not in ("장바구니전환매출액", "장바구니매출"):
                    continue
                rate = False
            a = _num(cell_text(t.cell(r - 1, c)), rate)
            b = _num(cell_text(t.cell(r - 2, c)), rate)
            broken = old.startswith("#") or re.fullmatch(r"[▲▼][+-]?0+", old) is not None
            if a is None and b is None:
                txt, color = "-", "000000"
            elif not rate and not b:
                txt, color = "-", "000000"  # 전월 0 → 신규
            elif broken or (a is not None and b is not None and
                            ((a > b and old.startswith("▼")) or (a < b and old.startswith("▲")))):
                txt, color = fmt_cmp(a or 0.0, b or 0.0, rate, old if not old.startswith("#") else "▲+0.00%")
            else:
                txt = old  # 정상 값은 유지(반올림 전 원값 기준으로 계산된 값), 색상만 통일
                # 단위 표기 오류 정리: 비율지표는 %P, 그 외는 %
                if rate and txt.endswith("%") and not txt.endswith("%P"):
                    txt += "P"
                elif not rate and txt.endswith("%P"):
                    txt = txt[:-1]
                zero = re.fullmatch(r"[▲▼][+-]?0(\.0+)?(%P|%)?", txt) is not None
                if zero:
                    txt = re.sub(r"^[▲▼][+-]?", "", txt)
                color = "000000" if zero or old == "-" else (UP_COLOR if old.startswith("▲") else DOWN_COLOR)
            set_cell(t.cell(r, c), txt, color)
            n += 1
    return n


def recolor_all(prs):
    """남은 ▲/▼ 셀(예: 키워드 노출수증감 열) 색상만 부호에 맞춤, 엑셀 오류값(#DIV/0! 등)은 '-'"""
    for s in prs.slides:
        for sh in s.shapes:
            if not sh.has_table:
                continue
            for row in sh.table.rows:
                for cell in row.cells:
                    t = cell_text(cell)
                    if t.startswith("#") and t.endswith("!"):
                        set_cell(cell, "-")
                        continue
                    if not t.startswith(("▲", "▼")):
                        continue
                    zero = re.fullmatch(r"[▲▼][+-]?0(\.0+)?(%P|%)?", t) is not None
                    if zero:
                        t = re.sub(r"^[▲▼][+-]?", "", t)
                    color = "000000" if zero else (UP_COLOR if t[0] == "▲" else DOWN_COLOR)
                    set_cell(cell, t, color)


def fix_all(prs):
    n = 0
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_table:
                n += fix_table(sh.table)
    recolor_all(prs)
    return n
