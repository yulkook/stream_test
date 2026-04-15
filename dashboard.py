import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

# ──────────────────────────────────────────────
# 페이지 기본 설정
# ──────────────────────────────────────────────
st.set_page_config(
    page_title="비즈니스 대시보드",
    page_icon="📊",
    layout="wide",
)

# ──────────────────────────────────────────────
# 커스텀 CSS (프리미엄 스타일)
# ──────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@300;400;500;700;900&display=swap');

html, body, [class*="css"] {
    font-family: 'Noto Sans KR', sans-serif;
}

/* 배경 */
.stApp {
    background: linear-gradient(135deg, #0f0c29, #302b63, #24243e);
    min-height: 100vh;
}

/* 헤더 영역 */
.dashboard-header {
    background: linear-gradient(90deg, rgba(255,255,255,0.08), rgba(255,255,255,0.02));
    border: 1px solid rgba(255,255,255,0.12);
    border-radius: 16px;
    padding: 24px 32px;
    margin-bottom: 28px;
    backdrop-filter: blur(10px);
}
.dashboard-header h1 {
    color: #ffffff;
    font-size: 2rem;
    font-weight: 700;
    margin: 0 0 4px 0;
}
.dashboard-header p {
    color: rgba(255,255,255,0.5);
    margin: 0;
    font-size: 0.9rem;
}

/* 섹션 타이틀 */
.section-title {
    color: rgba(255,255,255,0.85);
    font-size: 1rem;
    font-weight: 600;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    margin: 0 0 16px 4px;
}

/* KPI 카드 */
.kpi-card {
    background: rgba(255,255,255,0.06);
    border: 1px solid rgba(255,255,255,0.10);
    border-radius: 16px;
    padding: 24px;
    backdrop-filter: blur(12px);
    transition: transform 0.25s ease, box-shadow 0.25s ease;
    height: 100%;
}
.kpi-card:hover {
    transform: translateY(-4px);
    box-shadow: 0 12px 40px rgba(0,0,0,0.35);
}
.kpi-icon {
    font-size: 2rem;
    margin-bottom: 12px;
    display: block;
}
.kpi-label {
    color: rgba(255,255,255,0.55);
    font-size: 0.8rem;
    font-weight: 500;
    letter-spacing: 0.06em;
    text-transform: uppercase;
    margin-bottom: 6px;
}
.kpi-value {
    color: #ffffff;
    font-size: 2rem;
    font-weight: 800;
    line-height: 1;
    margin-bottom: 8px;
}
.kpi-delta {
    font-size: 0.78rem;
    font-weight: 500;
    padding: 3px 10px;
    border-radius: 20px;
    display: inline-block;
}
.delta-up   { background: rgba(52,211,153,0.15); color: #34d399; }
.delta-down { background: rgba(248,113,113,0.15); color: #f87171; }
.delta-warn { background: rgba(251,191,36,0.15);  color: #fbbf24; }
.delta-blue { background: rgba(96,165,250,0.18);  color: #60a5fa; }

/* 구분선 */
.divider {
    border: none;
    border-top: 1px solid rgba(255,255,255,0.08);
    margin: 24px 0;
}

/* 차트 컨테이너 */
.chart-container {
    background: rgba(255,255,255,0.05);
    border: 1px solid rgba(255,255,255,0.09);
    border-radius: 16px;
    padding: 20px;
    backdrop-filter: blur(10px);
}

/* 푸터 */
.footer {
    text-align: center;
    color: rgba(255,255,255,0.3);
    font-size: 0.75rem;
    margin-top: 40px;
    padding-top: 20px;
    border-top: 1px solid rgba(255,255,255,0.07);
}

/* streamlit 기본 요소 오버라이드 */
div[data-testid="stMetric"] {
    background: transparent !important;
}
</style>
""", unsafe_allow_html=True)


# ──────────────────────────────────────────────
# 데이터 로드
# ──────────────────────────────────────────────
@st.cache_data
def load_data():
    xls = pd.ExcelFile("sample_dashboard_data.xlsx")
    customers = pd.read_excel(xls, sheet_name="고객정보")
    purchases = pd.read_excel(xls, sheet_name="구매정보")
    inventory = pd.read_excel(xls, sheet_name="재고정보")
    return customers, purchases, inventory

try:
    df_cust, df_purch, df_inv = load_data()
except FileNotFoundError:
    st.error("❌ 'sample_dashboard_data.xlsx' 파일을 찾을 수 없습니다. `create_sample_data.py`를 먼저 실행해 주세요.")
    st.stop()


# ──────────────────────────────────────────────
# KPI 계산
# ──────────────────────────────────────────────
# 고객
total_customers    = len(df_cust)
vip_customers      = len(df_cust[df_cust["등급"] == "VIP"])
gold_customers     = len(df_cust[df_cust["등급"] == "Gold"])
new_customers_pct  = round(vip_customers / total_customers * 100, 1)

# 매출
total_revenue      = df_purch["총금액(원)"].sum()
avg_order_value    = df_purch["총금액(원)"].mean()
completed_orders   = len(df_purch[df_purch["주문상태"] == "배송완료"])
cancel_rate        = round(len(df_purch[df_purch["주문상태"] == "주문취소"]) / len(df_purch) * 100, 1)

# 재고
total_products     = len(df_inv)
low_stock          = len(df_inv[df_inv["재고상태"] == "부족"])
total_stock_value  = (df_inv["현재재고(개)"] * df_inv["단가(원)"]).sum()
normal_stock_pct   = round((total_products - low_stock) / total_products * 100, 1)


# ──────────────────────────────────────────────
# 헤더
# ──────────────────────────────────────────────
st.markdown("""
<div class="dashboard-header">
    <h1>📊 비즈니스 대시보드</h1>
    <p>고객 · 매출 · 재고 현황을 한눈에 확인하세요</p>
</div>
""", unsafe_allow_html=True)


# ──────────────────────────────────────────────
# KPI 섹션 1 — 고객 정보
# ──────────────────────────────────────────────
st.markdown('<p class="section-title">👥 고객 현황</p>', unsafe_allow_html=True)

c1, c2, c3, c4 = st.columns(4)

with c1:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">👥</span>
        <div class="kpi-label">전체 고객 수</div>
        <div class="kpi-value">{total_customers:,}명</div>
        <span class="kpi-delta delta-blue">전체 등록 고객</span>
    </div>""", unsafe_allow_html=True)

with c2:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">👑</span>
        <div class="kpi-label">VIP 고객</div>
        <div class="kpi-value">{vip_customers:,}명</div>
        <span class="kpi-delta delta-up">전체의 {new_customers_pct}%</span>
    </div>""", unsafe_allow_html=True)

with c3:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">🥇</span>
        <div class="kpi-label">Gold 고객</div>
        <div class="kpi-value">{gold_customers:,}명</div>
        <span class="kpi-delta delta-up">우수 등급</span>
    </div>""", unsafe_allow_html=True)

with c4:
    regions_top = df_cust["지역"].value_counts().index[0]
    regions_top_cnt = df_cust["지역"].value_counts().iloc[0]
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">📍</span>
        <div class="kpi-label">최다 고객 지역</div>
        <div class="kpi-value">{regions_top}</div>
        <span class="kpi-delta delta-blue">{regions_top_cnt}명 거주</span>
    </div>""", unsafe_allow_html=True)

st.markdown('<hr class="divider">', unsafe_allow_html=True)


# ──────────────────────────────────────────────
# KPI 섹션 2 — 매출 정보
# ──────────────────────────────────────────────
st.markdown('<p class="section-title">💰 매출 현황</p>', unsafe_allow_html=True)

m1, m2, m3, m4 = st.columns(4)

with m1:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">💵</span>
        <div class="kpi-label">총 매출</div>
        <div class="kpi-value">₩{total_revenue/1e8:.2f}억</div>
        <span class="kpi-delta delta-up">▲ 전체 누적</span>
    </div>""", unsafe_allow_html=True)

with m2:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">🧾</span>
        <div class="kpi-label">평균 주문금액</div>
        <div class="kpi-value">₩{avg_order_value:,.0f}</div>
        <span class="kpi-delta delta-blue">주문 건당 평균</span>
    </div>""", unsafe_allow_html=True)

with m3:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">✅</span>
        <div class="kpi-label">배송 완료 건수</div>
        <div class="kpi-value">{completed_orders:,}건</div>
        <span class="kpi-delta delta-up">정상 처리 완료</span>
    </div>""", unsafe_allow_html=True)

with m4:
    delta_cls = "delta-warn" if cancel_rate > 10 else "delta-up"
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">❌</span>
        <div class="kpi-label">주문 취소율</div>
        <div class="kpi-value">{cancel_rate}%</div>
        <span class="kpi-delta {delta_cls}">{'⚠ 관리 필요' if cancel_rate > 10 else '정상 범위'}</span>
    </div>""", unsafe_allow_html=True)

st.markdown('<hr class="divider">', unsafe_allow_html=True)


# ──────────────────────────────────────────────
# KPI 섹션 3 — 재고 정보
# ──────────────────────────────────────────────
st.markdown('<p class="section-title">📦 재고 현황</p>', unsafe_allow_html=True)

i1, i2, i3, i4 = st.columns(4)

with i1:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">📦</span>
        <div class="kpi-label">총 상품 종류</div>
        <div class="kpi-value">{total_products:,}종</div>
        <span class="kpi-delta delta-blue">등록 상품 전체</span>
    </div>""", unsafe_allow_html=True)

with i2:
    warn_cls = "delta-down" if low_stock > 5 else "delta-warn"
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">⚠️</span>
        <div class="kpi-label">재고 부족 상품</div>
        <div class="kpi-value">{low_stock:,}종</div>
        <span class="kpi-delta {warn_cls}">{'즉시 발주 필요' if low_stock > 5 else '주의 필요'}</span>
    </div>""", unsafe_allow_html=True)

with i3:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">✔️</span>
        <div class="kpi-label">재고 정상 상품</div>
        <div class="kpi-value">{total_products - low_stock:,}종</div>
        <span class="kpi-delta delta-up">정상 {normal_stock_pct}%</span>
    </div>""", unsafe_allow_html=True)

with i4:
    st.markdown(f"""
    <div class="kpi-card">
        <span class="kpi-icon">💼</span>
        <div class="kpi-label">총 재고 자산</div>
        <div class="kpi-value">₩{total_stock_value/1e8:.2f}억</div>
        <span class="kpi-delta delta-blue">현재 재고 가치</span>
    </div>""", unsafe_allow_html=True)

st.markdown('<hr class="divider">', unsafe_allow_html=True)


# ──────────────────────────────────────────────
# 차트 섹션
# ──────────────────────────────────────────────
st.markdown('<p class="section-title">📈 상세 분석</p>', unsafe_allow_html=True)

col_left, col_right = st.columns(2)

# 고객 등급 분포 (도넛 차트)
with col_left:
    grade_counts = df_cust["등급"].value_counts().reset_index()
    grade_counts.columns = ["등급", "인원수"]
    color_map = {"VIP": "#a78bfa", "Gold": "#fbbf24", "Silver": "#94a3b8", "Bronze": "#c97b4b"}
    fig_grade = px.pie(
        grade_counts, names="등급", values="인원수",
        hole=0.6,
        color="등급",
        color_discrete_map=color_map,
        title="고객 등급 분포"
    )
    fig_grade.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="white", family="Noto Sans KR"),
        title_font_size=14,
        legend=dict(font=dict(color="rgba(255,255,255,0.7)")),
        margin=dict(t=50, b=10, l=10, r=10),
    )
    fig_grade.update_traces(textfont_color="white")
    st.plotly_chart(fig_grade, use_container_width=True)

# 지역별 고객 수 (막대 차트)
with col_right:
    region_counts = df_cust["지역"].value_counts().reset_index()
    region_counts.columns = ["지역", "인원수"]
    fig_region = px.bar(
        region_counts, x="지역", y="인원수",
        color="인원수",
        color_continuous_scale=["#6366f1", "#a78bfa", "#c4b5fd"],
        title="지역별 고객 수"
    )
    fig_region.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="white", family="Noto Sans KR"),
        title_font_size=14,
        xaxis=dict(gridcolor="rgba(255,255,255,0.08)", color="rgba(255,255,255,0.6)"),
        yaxis=dict(gridcolor="rgba(255,255,255,0.08)", color="rgba(255,255,255,0.6)"),
        coloraxis_showscale=False,
        margin=dict(t=50, b=10, l=10, r=10),
    )
    st.plotly_chart(fig_region, use_container_width=True)


col_left2, col_right2 = st.columns(2)

# 결제수단별 매출 (수평 막대)
with col_left2:
    pay_rev = df_purch.groupby("결제수단")["총금액(원)"].sum().reset_index()
    pay_rev.columns = ["결제수단", "매출합계"]
    pay_rev = pay_rev.sort_values("매출합계", ascending=True)
    fig_pay = px.bar(
        pay_rev, x="매출합계", y="결제수단",
        orientation="h",
        color="매출합계",
        color_continuous_scale=["#0ea5e9", "#22d3ee", "#a78bfa"],
        title="결제수단별 매출 합계"
    )
    fig_pay.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="white", family="Noto Sans KR"),
        title_font_size=14,
        xaxis=dict(gridcolor="rgba(255,255,255,0.08)", color="rgba(255,255,255,0.6)"),
        yaxis=dict(gridcolor="rgba(255,255,255,0.08)", color="rgba(255,255,255,0.6)"),
        coloraxis_showscale=False,
        margin=dict(t=50, b=10, l=10, r=10),
    )
    st.plotly_chart(fig_pay, use_container_width=True)

# 재고 부족 상품 목록
with col_right2:
    st.markdown("**⚠️ 재고 부족 상품 목록**")
    low_stock_df = df_inv[df_inv["재고상태"] == "부족"][
        ["상품명", "창고", "현재재고(개)", "최소재고(개)", "공급업체"]
    ].sort_values("현재재고(개)")

    if low_stock_df.empty:
        st.success("모든 상품의 재고가 정상입니다! ✅")
    else:
        st.dataframe(
            low_stock_df.reset_index(drop=True),
            use_container_width=True,
            hide_index=True,
        )


# ──────────────────────────────────────────────
# 푸터
# ──────────────────────────────────────────────
st.markdown("""
<div class="footer">
    📊 Business Dashboard &nbsp;|&nbsp; Sample Data Demo &nbsp;|&nbsp; Built with Streamlit
</div>
""", unsafe_allow_html=True)
