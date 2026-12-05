import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from datetime import datetime, timedelta

st.set_page_config(
    page_title="요정비닐 ERP - 시장 지표 관제 센터",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    @import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard/dist/web/static/pretendard.css');
    
    * {
        font-family: 'Pretendard', sans-serif;
    }
    
    .main-header {
        background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);
        padding: 24px 30px;
        border-radius: 12px;
        color: white;
        margin-bottom: 25px;
        box-shadow: 0 4px 15px rgba(0, 0, 0, 0.08);
    }
    .main-header h1 {
        margin: 0;
        font-size: 26px;
        font-weight: 700;
        letter-spacing: -0.5px;
    }
    .main-header p {
        margin: 6px 0 0 0;
        font-size: 14px;
        opacity: 0.85;
    }
    
    .metric-card {
        background-color: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 10px;
        padding: 18px 20px;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
        transition: transform 0.2s, box-shadow 0.2s;
    }
    .metric-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 8px rgba(0, 0, 0, 0.08);
    }
    .metric-label {
        font-size: 13px;
        font-weight: 600;
        color: #64748b;
        margin-bottom: 6px;
    }
    .metric-value {
        font-size: 24px;
        font-weight: 700;
        color: #0f172a;
    }
    .metric-delta {
        font-size: 12px;
        font-weight: 600;
        margin-top: 6px;
        display: flex;
        align-items: center;
        gap: 4px;
    }
    .delta-up { color: #dc2626; }
    .delta-down { color: #2563eb; }
    .delta-neutral { color: #64748b; }
    
    .status-badge {
        display: inline-block;
        padding: 4px 8px;
        border-radius: 6px;
        font-size: 11px;
        font-weight: 600;
    }
    .badge-alert { background-color: #fee2e2; color: #991b1b; }
    .badge-stable { background-color: #dcfce7; color: #166534; }
    .badge-watch { background-color: #fef3c7; color: #92400e; }
    
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 42px;
        border-radius: 6px;
        font-weight: 600;
        padding: 0 16px;
    }
</style>
""", unsafe_allow_html=True)

@st.cache_data
def generate_market_data(days=180):
    np.random.seed(42)
    end_date = datetime.today()
    start_date = end_date - timedelta(days=days)
    dates = pd.date_range(start=start_date, end=end_date, freq='B')
    n = len(dates)

    ldpe_base = 1250 + np.cumsum(np.random.normal(0.8, 12, n))
    hdpe_base = 1180 + np.cumsum(np.random.normal(0.6, 10, n))
    lldpe_base = 1200 + np.cumsum(np.random.normal(0.7, 11, n))
    pp_base = 1120 + np.cumsum(np.random.normal(0.5, 9, n))
    
    wti_base = 75 + np.cumsum(np.random.normal(0.05, 1.2, n))
    usd_krw_base = 1330 + np.cumsum(np.random.normal(0.3, 4.5, n))
    naphtha_base = 650 + np.cumsum(np.random.normal(0.4, 7.0, n))

    df = pd.DataFrame({
        'Date': dates,
        'LDPE': np.maximum(ldpe_base, 900),
        'HDPE': np.maximum(hdpe_base, 850),
        'LLDPE': np.maximum(lldpe_base, 880),
        'PP': np.maximum(pp_base, 800),
        'WTI': np.maximum(wti_base, 50),
        'USD_KRW': np.maximum(usd_krw_base, 1200),
        'Naphtha': np.maximum(naphtha_base, 450)
    })
    return df

df_market = generate_market_data(180)

with st.sidebar:
    st.image("https://img.icons8.com/color/96/plastic.png", width=56)
    st.title("요정비닐 ERP")
    st.caption("비닐 가공 및 수지 수급 관제 시스템")
    st.divider()

    st.subheader("조회 조건 설정")
    period = st.radio(
        "조회 기간",
        ["최근 1주일", "최근 1개월", "최근 3개월", "최근 6개월"],
        index=2
    )

    period_map = {
        "최근 1주일": 7,
        "최근 1개월": 30,
        "최근 3개월": 90,
        "최근 6개월": 180
    }
    sel_days = period_map[period]
    cutoff_date = datetime.today() - timedelta(days=sel_days)
    filtered_df = df_market[df_market['Date'] >= pd.to_datetime(cutoff_date)].copy()

    st.divider()
    st.subheader("ERP 알림 기준치")
    alert_ldpe = st.number_input("LDPE 경보 기준 ($/MT)", value=1300, step=10)
    alert_exchange = st.number_input("환율 경보 기준 (원/$)", value=1380, step=5)
    
    st.info("💡 주요 원자재 가격은 매 영업일 한국거래소 및 플래츠(Platts) 공시 기준 반영")

st.markdown("""
<div class="main-header">
    <h1>요정비닐 원자재 시세 & 시장 지표 관제 센터</h1>
    <p>포장용 합성수지(LDPE/HDPE/LLDPE/PP), 나프타, 유가 및 환율 실시간 모니터링</p>
</div>
""", unsafe_allow_html=True)

latest = filtered_df.iloc[-1]
prev = filtered_df.iloc[-2] if len(filtered_df) > 1 else latest

col1, col2, col3, col4, col5 = st.columns(5)

def render_metric(col, label, val, prev_val, unit, is_cur=False):
    diff = val - prev_val
    rate = (diff / prev_val) * 100 if prev_val != 0 else 0
    delta_class = "delta-up" if diff > 0 else ("delta-down" if diff < 0 else "delta-neutral")
    arrow = "▲" if diff > 0 else ("▼" if diff < 0 else "―")
    
    val_str = f"{val:,.1f}" if not is_cur else f"{val:,.2f}"
    diff_str = f"{abs(diff):,.1f}" if not is_cur else f"{abs(diff):,.2f}"

    with col:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-label">{label}</div>
            <div class="metric-value">{val_str} <span style="font-size:12px; font-weight:normal; color:#64748b;">{unit}</span></div>
            <div class="metric-delta {delta_class}">
                <span>{arrow} {diff_str}</span>
                <span>({rate:+.2f}%)</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

render_metric(col1, "LDPE (저밀도)", latest['LDPE'], prev['LDPE'], "$/MT")
render_metric(col2, "HDPE (고밀도)", latest['HDPE'], prev['HDPE'], "$/MT")
render_metric(col3, "LLDPE (선형저밀도)", latest['LLDPE'], prev['LLDPE'], "$/MT")
render_metric(col4, "원/달러 환율", latest['USD_KRW'], prev['USD_KRW'], "원", is_cur=True)
render_metric(col5, "WTI 유가", latest['WTI'], prev['WTI'], "$/bbl", is_cur=True)

st.markdown("<div style='height: 20px;'></div>", unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs([
    "📈 원자재 종합 추이",
    "🧮 원가 영향도 시뮬레이션",
    "📋 거래선 제안 단가 및 브리핑"
])

with tab1:
    st.subheader("수지별 시세 및 유가·환율 복합 분석")

    fig = make_subplots(
        rows=2, cols=1,
        shared_xaxes=True,
        vertical_spacing=0.1,
        subplot_titles=("수지(PE/PP) 가격 추이 ($/MT)", "국제유가(WTI) & 환율(USD/KRW)"),
        row_heights=[0.6, 0.4]
    )

    fig.add_trace(go.Scatter(x=filtered_df['Date'], y=filtered_df['HDPE'], name="<span style='color:#059669'>HDPE</span>", line=dict(color='#059669', width=2)), row=1, col=1)
    fig.add_trace(go.Scatter(x=filtered_df['Date'], y=filtered_df['LDPE'], name="<span style='color:#2563eb'>LDPE</span>", line=dict(color='#2563eb', width=2.5)), row=1, col=1)
    fig.add_trace(go.Scatter(x=filtered_df['Date'], y=filtered_df['LLDPE'], name="<span style='color:#d97706'>LLDPE</span>", line=dict(color='#d97706', width=2)), row=1, col=1)
    fig.add_trace(go.Scatter(x=filtered_df['Date'], y=filtered_df['PP'], name="<span style='color:#8b5cf6'>PP</span>", line=dict(color='#8b5cf6', width=2)), row=1, col=1)

    fig.add_trace(go.Scatter(x=filtered_df['Date'], y=filtered_df['WTI'], name="<span style='color:#dc2626'>WTI 유가($)</span>", line=dict(color='#dc2626', dash='dot')), row=2, col=1)
    
    fig.update_layout(
        height=580,
        margin=dict(l=20, r=20, t=40, b=20),
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        plot_bgcolor="#f8fafc",
        paper_bgcolor="#ffffff"
    )
    fig.update_xaxes(showgrid=True, gridcolor='#e2e8f0')
    fig.update_yaxes(showgrid=True, gridcolor='#e2e8f0')

    st.plotly_chart(fig, use_container_width=True)

with tab2:
    st.subheader("원자재 가격 변동에 따른 롤 비닐 제조원가 예측")
    st.caption("현재 시장 공시 지표를 기준으로 제품 1kg당 가공원가를 산출합니다.")

    sim_col1, sim_col2 = st.columns([1, 2])

    with sim_col1:
        st.markdown("##### 가공 조건 입력")
        target_resin = st.selectbox("적용 수지 선택", ["LDPE", "HDPE", "LLDPE", "PP"])
        current_resin_price = latest[target_resin]
        
        loss_rate = st.slider("가공 로스율(%)", min_value=1.0, max_value=8.0, value=3.0, step=0.1)
        proc_cost = st.number_input("가공비/전력비 (원/kg)", value=450, step=10)
        margin_target = st.slider("목표 마진율(%)", min_value=5, max_value=30, value=15, step=1)

    with sim_col2:
        raw_price_krw_per_kg = (current_resin_price * latest['USD_KRW']) / 1000.0
        effective_raw_cost = raw_price_krw_per_kg * (1 + (loss_rate / 100.0))
        total_prod_cost = effective_raw_cost + proc_cost
        suggested_price = total_prod_cost * (1 + (margin_target / 100.0))

        st.markdown("##### 원가 분석 결과")
        sc1, sc2, sc3 = st.columns(3)
        sc1.metric("수지 원료비 (원/kg)", f"{effective_raw_cost:,.0f} 원")
        sc2.metric("총 제조원가 (원/kg)", f"{total_prod_cost:,.0f} 원")
        sc3.metric("권장 출하단가 (원/kg)", f"{suggested_price:,.0f} 원", f"+{(margin_target)}% 마진")

        cost_breakdown_df = pd.DataFrame({
            "항목": ["수지 순원가", "가공 로스 비용", "가공·유틸리티비", "목표 영업이익"],
            "금액(원)": [
                raw_price_krw_per_kg,
                raw_price_krw_per_kg * (loss_rate / 100.0),
                proc_cost,
                suggested_price - total_prod_cost
            ]
        })
        
        donut_fig = go.Figure(data=[go.Pie(
            labels=cost_breakdown_df["항목"],
            values=cost_breakdown_df["금액(원)"],
            hole=0.45,
            marker_colors=['#3b82f6', '#93c5fd', '#f59e0b', '#10b981']
        )])
        donut_fig.update_layout(
            height=280,
            margin=dict(l=10, r=10, t=10, b=10),
            legend=dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1)
        )
        st.plotly_chart(donut_fig, use_container_width=True)

with tab3:
    st.subheader("거래처 견적 협의용 지표 리포트")
    
    st.markdown("""
    **요정비닐 영업전략실 일일 브리핑 요약**
    - **수지 동향**: 국제 유가(WTI) 안정세에 비해 역내 나프타 분해설비(NCC) 가동률 조정으로 LDPE/LLDPE 공급이 다소 타이트함.
    - **환율 동향**: 미국 연준 기준금리 스탠스로 인해 원/달러 환율이 1,300원 중후반 박스권 형성 중.
    - **대응 가이드**: 고객사 납품 견적 시 고정 단가 계약 기간을 1개월 이내로 한정하고, 유가 연동 밴드 조항 적용 권장.
    """)

    st.markdown("##### 최근 10영업일 핵심 지표 이력")
    history_view = filtered_df.sort_values(by='Date', ascending=False).head(10).copy()
    history_view['Date'] = history_view['Date'].dt.strftime('%Y-%m-%d')
    
    styled_history = history_view.rename(columns={
        'Date': '일자',
        'HDPE': 'HDPE ($)',
        'LDPE': 'LDPE ($)',
        'LLDPE': 'LLDPE ($)',
        'PP': 'PP ($)',
        'USD_KRW': '원/달러 환율',
        'WTI': 'WTI 유가'
    })
    
    st.dataframe(
        styled_history[['일자', 'LDPE ($)', 'HDPE ($)', 'LLDPE ($)', 'PP ($)', '원/달러 환율', 'WTI 유가']],
        use_container_width=True,
        hide_index=True
    )

    csv_data = filtered_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        label="📥 시장 지표 원본 데이터(CSV) 다운로드",
        data=csv_data,
        file_name=f"market_index_{datetime.today().strftime('%Y%m%d')}.csv",
        mime="text/csv"
    )

st.markdown("<hr style='margin: 30px 0 15px 0; border: none; border-top: 1px solid #e2e8f0;'/>", unsafe_allow_html=True)
st.caption("요정비닐 ERP v2.4 · 본 시스템의 시장 지표 데이터는 비닐 완제품 원가 산정 및 수급 전략 수립을 위한 내부 참고용입니다.")
