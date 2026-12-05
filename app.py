"""삼성닷컴 냉장고 모니터링 대시보드

실행:  streamlit run app.py
기획:  대시보드_UIUX_기획서.md
"""
import glob
import os
import re
from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

BASE = os.path.dirname(os.path.abspath(__file__))
CHANGE_XLS = os.path.join(BASE, "변경사항", "변경사항.xlsx")

# 검증된 범주형 팔레트 (고정 순서) / 다이버징 / 중립
SERIES = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300", "#6250d6", "#e34948"]
DIV_NEG, DIV_POS, NEUTRAL = "#2a78d6", "#e34948", "#9a9993"

st.set_page_config(page_title="삼성닷컴 냉장고 모니터링", page_icon="🧊", layout="wide")


# ── 파일 찾기 / 읽기 ─────────────────────────────────────────
def find_db():
    """최신 날짜 DB → 없으면 날짜 없는 DB 파일."""
    dated = []
    for f in glob.glob(os.path.join(BASE, "삼성닷컴Product_DB*.xlsx")):
        m = re.search(r"삼성닷컴Product_DB_?(\d{4})_(\d{2})_(\d{2})\.xlsx$", os.path.basename(f))
        if m:
            dated.append(("".join(m.groups()), f))
    if dated:
        return max(dated)[1]
    for name in ["삼성닷컴Product_DB.xlsx", "삼성닷컴_ProductDB.xlsx"]:
        p = os.path.join(BASE, name)
        if os.path.exists(p):
            return p
    return None


def mall_files():
    files = glob.glob(os.path.join(BASE, "*", "수집", "*_data_*.xlsx"))
    return sorted(f for f in files if not os.path.basename(f).startswith("~$"))


@st.cache_data(show_spinner=False)
def load_excel(path, mtime):
    """mtime 을 캐시 키로 받아 파일이 바뀌면 다시 읽는다."""
    return pd.read_excel(path)


def read(path):
    return load_excel(path, os.path.getmtime(path))


def norm(s):
    return re.sub(r"[^0-9A-Z]", "", str(s).upper())


def to_num(s):
    return pd.to_numeric(pd.Series(s).fillna("").astype(str).str.replace(r"[^0-9.]", "", regex=True),
                         errors="coerce")


def empty_note(msg="표시할 데이터가 없습니다"):
    st.info(msg)


def style(fig, height=360):
    fig.update_layout(
        height=height, margin=dict(l=8, r=8, t=8, b=8),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, title=None),
        barcornerradius=4, bargap=0.25, bargroupgap=0.08,
        hoverlabel=dict(font_size=13),
        font=dict(family="Pretendard, Malgun Gothic, sans-serif"),
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.15)", zeroline=False)
    return fig


# ── 데이터 준비 ──────────────────────────────────────────────
DB_PATH = find_db()
if DB_PATH is None:
    st.error("삼성닷컴 Product DB 파일을 찾지 못했습니다.")
    st.stop()

db = read(DB_PATH).copy()
db["모델명"] = db["모델명"].fillna("").astype(str).str.strip()
db["가격"] = to_num(db.get("가격")).values
db["리뷰"] = to_num(db.get("리뷰")).fillna(0).values
db["용량L"] = db["용량"].fillna("").astype(str).apply(
    lambda s: sum(float(x) for x in re.findall(r"\d+(?:\.\d+)?", s)) if re.search(r"\d", s) else None)
db["제품라인"] = db["상품명"].fillna("").astype(str).map(
    lambda s: "Bespoke AI" if "Bespoke AI" in s else ("Infinite AI" if "Infinite AI" in s else "기타"))
db["도어타입"] = db["상품명"].fillna("").astype(str).map(
    lambda s: (m.group(1) + "도어") if (m := re.search(r"(\d)도어", s)) else "기타")
samsung_price = db.dropna(subset=["가격"]).groupby("모델명")["가격"].min()

# 변경사항
if os.path.exists(CHANGE_XLS):
    chg = read(CHANGE_XLS).copy()
else:
    chg = pd.DataFrame(columns=["날짜", "변동사항(신규/단종)", "상품명", "모델명", "용량"])
kind_col = next((c for c in chg.columns if str(c).startswith("변동사항")), "변동사항(신규/단종)")
chg = chg.rename(columns={kind_col: "변동"})
chg["일자"] = pd.to_datetime(chg["날짜"].fillna("").astype(str).str[:8], format="%Y%m%d", errors="coerce")
chg = chg.dropna(subset=["일자"])
for c in ["변동", "상품명", "모델명", "용량"]:
    chg[c] = chg[c].fillna("").astype(str).str.strip()

# 외부 쇼핑몰 (변경사항 모델명이 상품명에 그대로 들어있는 것만)
frames = []
for f in mall_files():
    d = read(f).copy()
    if "상품명" not in d or "할인가" not in d:
        continue
    d["쇼핑몰"] = d["쇼핑몰"] if "쇼핑몰" in d else os.path.basename(f).split("_data_")[0]
    d["파일"] = os.path.basename(f)
    keep = [c for c in ["쇼핑몰", "상품명", "할인가", "별점", "리뷰수", "상품URL", "파일"] if c in d]
    frames.append(d[keep])
mall = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(
    columns=["쇼핑몰", "상품명", "할인가", "별점", "리뷰수", "상품URL", "파일"])
mall = mall.dropna(subset=["상품명"])
mall["할인가"] = to_num(mall["할인가"]).values

chg_models = {norm(m): m for m in chg.loc[chg["모델명"] != "", "모델명"].unique()}


def match_model(name):
    n = norm(name)
    hits = [m for k, m in chg_models.items() if k and k in n]
    return max(hits, key=len) if hits else None


mall["모델명"] = mall["상품명"].map(match_model)
matched = mall.dropna(subset=["모델명"]).drop_duplicates(subset=["쇼핑몰", "상품명", "할인가"]).copy()
matched["삼성닷컴가"] = matched["모델명"].map(samsung_price)
matched["가격차%"] = (matched["할인가"] / matched["삼성닷컴가"] - 1) * 100

CHANNELS = ["삼성닷컴"] + sorted(mall["쇼핑몰"].dropna().unique().tolist())
CH_COLOR = {ch: SERIES[i % len(SERIES)] for i, ch in enumerate(CHANNELS)}

# ── 사이드바 ─────────────────────────────────────────────────
with st.sidebar:
    st.header("필터")
    if len(chg):
        dmin, dmax = chg["일자"].min().date(), chg["일자"].max().date()
        rng = st.date_input("변경 이력 기간", (dmin, dmax), min_value=dmin, max_value=dmax)
        d0, d1 = (rng if isinstance(rng, (list, tuple)) and len(rng) == 2 else (dmin, dmax))
    else:
        d0 = d1 = None
    malls_all = CHANNELS[1:]
    malls_sel = st.multiselect("쇼핑몰", malls_all, default=malls_all)

    st.divider()
    st.caption("데이터 소스")
    st.caption(f"현재 상품: `{os.path.basename(DB_PATH)}`")
    st.caption(f"변경 이력: `변경사항/변경사항.xlsx`")
    st.caption("외부몰: " + (", ".join(f"`{os.path.basename(f)}`" for f in mall_files()) or "없음"))

chg_f = chg if d0 is None else chg[(chg["일자"].dt.date >= d0) & (chg["일자"].dt.date <= d1)]
matched_f = matched[matched["쇼핑몰"].isin(malls_sel)]
new_f = chg_f[chg_f["변동"] == "신규"]
gone_f = chg_f[chg_f["변동"] == "단종"]
last_day = chg_f["일자"].max() if len(chg_f) else None
last = chg_f[chg_f["일자"] == last_day] if last_day is not None else chg_f.iloc[0:0]
n_new_last = int((last["변동"] == "신규").sum())
n_gone_last = int((last["변동"] == "단종").sum())

# ── 헤더 ─────────────────────────────────────────────────────
st.title("삼성닷컴 냉장고 모니터링")
st.caption(
    f"기준 DB `{os.path.basename(DB_PATH)}` · "
    f"최근 변경일 {last_day:%Y-%m-%d}" if last_day is not None else f"기준 DB `{os.path.basename(DB_PATH)}`"
)

# ── KPI ──────────────────────────────────────────────────────
k1, k2, k3, k4 = st.columns(4)
k1.metric("현재 판매 모델 수", f"{db['모델명'].nunique():,}",
          f"{n_new_last - n_gone_last:+d} (최근 변경일 순증감)", delta_color="off", border=True)
k2.metric("신규 상품 (최근 변경일)", f"{n_new_last:,}", f"기간 누적 {len(new_f):,}",
          delta_color="off", delta_arrow="off", border=True)
k3.metric("단종 상품 (최근 변경일)", f"{n_gone_last:,}", f"기간 누적 {len(gone_f):,}",
          delta_color="off", delta_arrow="off", border=True)
gap = matched_f["가격차%"].mean()
k4.metric("외부몰 동일상품", f"{len(matched_f):,}",
          f"삼성닷컴 대비 평균 {gap:+.1f}%" if pd.notna(gap) else "삼성닷컴 가격 없음 (비교 불가)",
          delta_color="off", delta_arrow="off", border=True)

# ── 차트 ① 그룹막대 / ② 라인 ─────────────────────────────────
c1, c2 = st.columns(2)
with c1:
    st.subheader("① 신상품 채널별 가격")
    rows = []
    for m in new_f["모델명"].unique():
        if m in samsung_price:
            rows.append({"모델명": m, "채널": "삼성닷컴", "가격": samsung_price[m]})
        for ch, g in matched_f[matched_f["모델명"] == m].groupby("쇼핑몰"):
            rows.append({"모델명": m, "채널": ch, "가격": g["할인가"].min()})
    bar = pd.DataFrame(rows)
    if bar.empty:
        empty_note("신상품의 삼성닷컴 가격 또는 외부몰 동일상품이 없습니다")
    else:
        fig = px.bar(bar, x="모델명", y="가격", color="채널", barmode="group",
                     color_discrete_map=CH_COLOR,
                     category_orders={"채널": [c for c in CHANNELS if c in bar["채널"].unique()]})
        fig.update_traces(hovertemplate="%{x}<br>%{fullData.name}: %{y:,.0f}원<extra></extra>",
                          marker_line_width=0)
        fig.update_yaxes(title=None, tickformat=",")
        fig.update_xaxes(title=None)
        fig = style(fig)
        n_bars = len(bar)
        fig.update_layout(bargap=0.75 if n_bars <= 2 else (0.5 if n_bars <= 4 else 0.25))
        st.plotly_chart(fig, width="stretch")
        missing = [m for m in new_f["모델명"].unique() if m not in samsung_price]
        st.caption("가격 = 채널별 최저가 (외부몰은 동일 모델 상품의 최저 할인가)"
                   + (f" · 삼성닷컴 DB에 가격 없는 신상품: {', '.join(missing)}" if missing else ""))

with c2:
    st.subheader("② 일자별 신규 / 단종 추이")
    if chg_f.empty:
        empty_note()
    else:
        days = pd.date_range(chg_f["일자"].min(), chg_f["일자"].max(), freq="D")
        cnt = (chg_f[chg_f["변동"].isin(["신규", "단종"])]
               .groupby(["일자", "변동"]).size().unstack(fill_value=0)
               .reindex(columns=["신규", "단종"], fill_value=0))
        cnt = cnt.reindex(days, fill_value=0)
        line = cnt.reset_index().rename(columns={"index": "일자"}).melt(
            id_vars="일자", var_name="변동", value_name="건수")
        fig = px.line(line, x="일자", y="건수", color="변동", markers=True,
                      color_discrete_map={"신규": SERIES[0], "단종": SERIES[1]})
        fig.update_traces(line_width=2, marker_size=8,
                          hovertemplate="%{x|%Y-%m-%d}<br>%{fullData.name}: %{y}건<extra></extra>")
        fig.update_yaxes(title=None, rangemode="tozero", dtick=1)
        pad = pd.Timedelta(hours=12)
        fig.update_xaxes(title=None, tickformat="%m-%d", dtick=86400000,
                         range=[days.min() - pad, days.max() + pad])
        fig.update_layout(hovermode="x unified")
        st.plotly_chart(style(fig), width="stretch")
        if len(days) == 1:
            st.caption("변경 이력이 하루치뿐이라 점 하나로 표시됩니다. 이력이 쌓이면 추이선이 됩니다.")

# ── 차트 ③ 다이버징 / ④ 산점도 ───────────────────────────────
c3, c4 = st.columns(2)
with c3:
    st.subheader("③ 외부몰 가격차 (삼성닷컴 대비)")
    div = matched_f.dropna(subset=["가격차%"]).copy()
    if div.empty:
        empty_note("삼성닷컴 가격과 비교할 수 있는 외부몰 동일상품이 없습니다")
    else:
        div["항목"] = div["쇼핑몰"] + " · " + div["상품명"].str.slice(0, 28)
        div = div.sort_values("가격차%")
        fig = go.Figure(go.Bar(
            x=div["가격차%"], y=div["항목"], orientation="h",
            marker_color=[DIV_NEG if v < 0 else DIV_POS for v in div["가격차%"]],
            customdata=div[["모델명", "할인가", "삼성닷컴가"]].values,
            hovertemplate=("%{y}<br>모델 %{customdata[0]}<br>외부몰 %{customdata[1]:,.0f}원 · "
                           "삼성닷컴 %{customdata[2]:,.0f}원<br>차이 %{x:+.1f}%<extra></extra>"),
        ))
        fig.add_vline(x=0, line_color=NEUTRAL, line_width=1)
        fig.update_xaxes(title=None, ticksuffix="%", gridcolor="rgba(128,128,128,0.15)", showgrid=True)
        fig.update_yaxes(title=None, showgrid=False)
        st.plotly_chart(style(fig, height=max(240, 40 * len(div) + 80)), width="stretch")
        st.caption("◀ 파랑: 외부몰이 더 쌈 · 빨강: 외부몰이 더 비쌈 ▶")

with c4:
    st.subheader("④ 용량 vs 가격 (현재 상품)")
    sc = db.dropna(subset=["가격", "용량L"])
    if sc.empty:
        empty_note()
    else:
        lines = ["Bespoke AI", "Infinite AI", "기타"]
        fig = px.scatter(sc, x="용량L", y="가격", color="제품라인", size="리뷰", size_max=22,
                         color_discrete_map=dict(zip(lines, SERIES[:3])),
                         category_orders={"제품라인": lines},
                         custom_data=["상품명", "모델명", "리뷰"])
        fig.update_traces(marker=dict(line=dict(width=1, color="white"), sizemin=5, opacity=0.85),
                          hovertemplate=("%{customdata[0]}<br>%{customdata[1]}<br>"
                                         "용량 %{x:,.0f}L · %{y:,.0f}원 · 리뷰 %{customdata[2]:,.0f}"
                                         "<extra></extra>"))
        fig.update_xaxes(title="용량 (L, 결합상품은 합계)", showgrid=True,
                         gridcolor="rgba(128,128,128,0.15)")
        fig.update_yaxes(title=None, tickformat=",")
        st.plotly_chart(style(fig), width="stretch")
        st.caption(f"가격이 표시된 {len(sc):,}개 모델 · 점 크기 = 리뷰 수")

# ── 차트 ⑤ 도넛 / 신규·단종 목록 ─────────────────────────────
c5, c6 = st.columns(2)
with c5:
    st.subheader("⑤ 도어 타입 구성")
    door = db.drop_duplicates("모델명")["도어타입"].value_counts()
    # 색은 순위가 아니라 도어 타입에 고정 (필터로 조각이 빠져도 색이 바뀌지 않게)
    DOOR_COLOR = {"4도어": SERIES[0], "3도어": SERIES[1], "2도어": SERIES[2], "1도어": SERIES[3], "기타": NEUTRAL}
    order = [d for d in DOOR_COLOR if d in door.index]
    door = door.reindex(order)
    fig = go.Figure(go.Pie(
        labels=door.index, values=door.values, hole=0.62, sort=False,
        marker=dict(colors=[DOOR_COLOR[d] for d in door.index], line=dict(color="white", width=2)),
        textinfo="label+percent", textposition="outside",
        hovertemplate="%{label}: %{value}개 (%{percent})<extra></extra>",
    ))
    fig.add_annotation(text=f"<b>{int(door.sum()):,}</b><br>모델", showarrow=False, font_size=18)
    fig.update_layout(showlegend=False)
    st.plotly_chart(style(fig), width="stretch")

with c6:
    st.subheader("신규 · 단종 상품 확인")
    t1, t2 = st.tabs([f"신규 {len(new_f)}", f"단종 {len(gone_f)}"])
    cols = ["일자", "상품명", "모델명", "용량"]
    for tab, d in [(t1, new_f), (t2, gone_f)]:
        with tab:
            if d.empty:
                empty_note("해당 기간에 없습니다")
            else:
                st.dataframe(d[cols].sort_values("일자", ascending=False), hide_index=True,
                             width="stretch", column_config={"일자": st.column_config.DateColumn(format="YYYY-MM-DD")})

# ── 상세 데이터 ──────────────────────────────────────────────
with st.expander("상세 데이터"):
    st.markdown("**외부몰 동일상품** (상품명에 변경사항 모델명이 포함된 상품만)")
    if matched_f.empty:
        empty_note()
    else:
        st.dataframe(matched_f[["쇼핑몰", "모델명", "상품명", "할인가", "삼성닷컴가", "가격차%", "별점", "리뷰수", "상품URL"]],
                     hide_index=True, width="stretch",
                     column_config={"상품URL": st.column_config.LinkColumn("상품URL", display_text="열기"),
                                    "할인가": st.column_config.NumberColumn(format="localized"),
                                    "삼성닷컴가": st.column_config.NumberColumn(format="localized"),
                                    "가격차%": st.column_config.NumberColumn(format="%+.1f%%")})
    st.markdown("**현재 상품 DB**")
    st.dataframe(db.drop(columns=["용량L"]), hide_index=True, width="stretch")

st.caption(f"화면 갱신 {datetime.now():%Y-%m-%d %H:%M:%S} · 파일이 바뀌면 새로고침 시 자동 반영")
