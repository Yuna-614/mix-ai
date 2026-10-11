"""브랜드검색 일자별 쿼리(노출)/전환수 추이 차트 PNG 생성 (기존 엑셀 차트 스타일 모방)."""
import io

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

KO_FONTS = ["Pretendard", "Malgun Gothic", "AppleGothic", "NanumGothic", "Noto Sans CJK KR",
            "WenQuanYi Zen Hei"]


def _font():
    names = {f.name for f in font_manager.fontManager.ttflist}
    for n in KO_FONTS:
        if n in names:
            return n
    return None


def brand_search_daily_png(kw_df, month):
    df = kw_df[kw_df["m"] == month].groupby("day")[["imp", "conv"]].sum().sort_index()
    f = _font()
    if f:
        plt.rcParams["font.family"] = f
    plt.rcParams["axes.unicode_minus"] = False
    fig, ax = plt.subplots(figsize=(13.04, 6.53), dpi=100)
    x = range(len(df))
    ax.bar(x, df["imp"], width=0.3, color="#A6A6A6", label="합계 : 노출")
    ax2 = ax.twinx()
    ax2.plot(x, df["conv"], color="#1F5C99", linewidth=4, label="합계 : 전환")
    ax.set_xticks(list(x))
    ax.set_xticklabels([d.strftime("%Y-%m-%d") for d in df.index], rotation=45, ha="right", fontsize=10)
    ax.set_ylim(0, max(df["imp"].max() * 1.15, 1))
    ax2.set_ylim(min(-5, -df["conv"].max() * 0.2), max(df["conv"].max() * 1.3, 5))
    ax.grid(axis="y", color="#D9D9D9")
    ax.set_axisbelow(True)
    for a in (ax, ax2):
        for s in ("top", "left", "right"):
            a.spines[s].set_visible(False)
    ax2.spines["right"].set_visible(True)
    ax2.spines["right"].set_color("#1F5C99")
    ax.spines["bottom"].set_color("#D9D9D9")
    ax.set_title("브랜드검색 일자별 쿼리 / 전환수 추이", fontsize=24, fontweight="bold", color="#404040", pad=20)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper center", bbox_to_anchor=(0.5, -0.22), ncol=2, frameon=False, fontsize=12)
    fig.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor="white")
    plt.close(fig)
    return buf.getvalue()
