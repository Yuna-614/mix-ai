"""RAW 엑셀 → 집계용 DataFrame 로딩 + 지표 계산.

RAW 파일 시트 구성(26년 기준):
  - RAW                : 일자×아젠다×매체 단위 성과 (BM / 기획전)
  - 제품인지 RAW 데이터 : 메타 광고(소재) 단위 성과
  - 네이버K데이터       : 브랜드검색 키워드 단위 성과
"""
import re
import pandas as pd

# 공통 지표 키
SUM_KEYS = ["imp", "clk", "cost", "view", "conv", "rev", "cart", "cartrev", "reg"]


def month_label(y, m):
    """(26, 9) -> '26년 9월'"""
    return f"{y}년 {m}월"


# ---------------------------------------------------------------- loaders
def load_raw(path):
    r = pd.read_excel(path, sheet_name="RAW")
    r = r[r["월별"].notna()].copy()
    r = r.rename(columns={
        "노출수": "imp", "클릭수": "clk", "VAT제외": "cost", "조회수": "view",
        "전환": "conv", "전환 매출": "rev", "장바구니": "cart",
        "장바구니전환매출": "cartrev", "등록 완료": "reg",
    })
    for k in SUM_KEYS:
        r[k] = pd.to_numeric(r[k], errors="coerce").fillna(0)
    r["세부"] = r["세부 기획전/ BM 아젠다"].astype(str)
    r["아젠다"] = r["아젠다"].astype(str)
    # 브랜드검색은 월에 따라 '세부'가 리테인으로 잘못 들어간 경우가 있어 아젠다 기준으로 보정
    r.loc[r["아젠다"] == "브랜드검색", "세부"] = "브랜드검색"
    return r


def classify_meta_ad(ad):
    """제품인지 RAW 시트의 '트래픽/전환구분' 열은 월에 따라 수식이 밀려 신뢰할 수 없으므로
    광고 이름으로 직접 판별한다."""
    ad = str(ad)
    if ad.startswith("BM_인플루언서"):
        return "인플루언서"
    if ad.startswith("BM_제품인지"):
        if "_전환_" in ad:
            return "전환"
        if "_트래픽_" in ad:
            return "트래픽"
    if ad.startswith("BM_서비스"):
        return "서비스"
    return "기타"


def influencer_name(ad):
    """'BM_인플루언서_..._관심사_농도_사티모션_영상_...' -> '농도'"""
    ad = str(ad)
    m = re.search(r"관심사_([^_]+)_", ad)
    if "협력광고" in ad:
        return "협력광고"
    return m.group(1) if m else "기타"


def load_meta(path):
    p = pd.read_excel(path, sheet_name="제품인지 RAW 데이터").iloc[:, :19]
    p = p[p["년/월"].notna()].copy()
    p = p.rename(columns={
        "노출": "imp", "링크 클릭": "clk", "지출금액": "cost", "조회수": "view",
        "공유 항목이 포함된 구매": "conv", "공유 항목의 구매 전환값": "rev",
        "공유 항목이 포함된 장바구니에 담기": "cart",
        "공유 항목의 장바구니에 담기 전환값": "cartrev", "등록완료": "reg",
    })
    for k in SUM_KEYS:
        p[k] = pd.to_numeric(p[k], errors="coerce").fillna(0)
    p["type"] = p["광고 이름"].map(classify_meta_ad)
    p["infl"] = p["광고 이름"].map(influencer_name)
    p["product"] = p["제품인지 제품명"].astype(str)
    p["creative"] = p["제품인지 소재명"].astype(str)
    return p


def load_naver_kw(path):
    n = pd.read_excel(path, sheet_name="네이버K데이터")
    n = n[n["월별"].notna() & n["키워드"].notna()].copy()
    n = n.rename(columns={
        "노출수": "imp", "클릭수": "clk", "총비용(VAT포함,원)": "cost",
        "전환수": "conv", "전환매출액(원)": "rev", "장바구니전환": "cart",
        "장바구니전환매출액": "cartrev",
    })
    for k in ["imp", "clk", "cost", "conv", "rev", "cart", "cartrev"]:
        n[k] = pd.to_numeric(n[k], errors="coerce").fillna(0)
    n["m"] = n["월별"].astype(str).str.replace("월", "").astype(int)
    n["day"] = pd.to_datetime(n["일별"].astype(str).str.rstrip("."), format="%Y.%m.%d", errors="coerce")
    return n


# ---------------------------------------------------------------- metrics
def agg(df):
    """DataFrame -> 합계 dict (SUM_KEYS 중 존재하는 것)"""
    out = {}
    for k in SUM_KEYS:
        out[k] = float(df[k].sum()) if k in df else 0.0
    return out


def add(*ds):
    out = {k: 0.0 for k in SUM_KEYS}
    for d in ds:
        for k in SUM_KEYS:
            out[k] += d.get(k, 0.0)
    return out


def div(a, b):
    return a / b if b else None


def metric(d, name):
    """표 헤더 이름 → 값. 비율 지표는 ratio(0.0528) 그대로 반환."""
    n = name.replace(" ", "")
    if n in ("노출수", "노출"):
        return d["imp"]
    if n in ("클릭수", "클릭"):
        return d["clk"]
    if n in ("광고비", "비용"):
        return d["cost"]
    if n in ("조회수", "동영상조회"):
        return d["view"]
    if n in ("구매전환", "전환수"):
        return d["conv"]
    if n in ("매출", "전환매출액", "전환매출액(원)"):
        return d["rev"]
    if n in ("장바구니", "장바구니전환"):
        return d["cart"]
    if n in ("장바구니매출", "장바구니전환매출액"):
        return d["cartrev"]
    if n == "CTR":
        return div(d["clk"], d["imp"])
    if n == "CPC":
        return div(d["cost"], d["clk"])
    if n == "CPM":
        return div(d["cost"] * 1000, d["imp"])
    if n == "CPV":
        return div(d["cost"], d["view"])
    if n == "CVR":
        return div(d["conv"], d["clk"])
    if n == "객단가":
        return div(d["rev"], d["conv"])
    if n.startswith("ROAS"):
        return div(d["rev"], d["cost"])
    if n.startswith("CPA") or n == "구매CPA":
        return div(d["cost"], d["conv"])
    raise KeyError(name)


RATE_METRICS = {"CTR", "CVR", "ROAS"}


def is_rate(name):
    n = name.replace(" ", "")
    return n in ("CTR", "CVR") or n.startswith("ROAS")
