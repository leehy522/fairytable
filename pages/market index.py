import streamlit as st
from auth import check_password
import pandas as pd
import numpy as np
import yfinance as yf
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from datetime import datetime, timedelta

try:
    st.set_page_config(
        page_title="요정비닐 ERP - HDPE 시장 지표 관제 센터",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded"
    )
except Exception:
    pass

if not check_password():
    st.stop()

st.markdown("""
<style>
    @import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard/dist/web/static/pretendard.css');
    
    * {
        font-family: 'Pretendard', sans-serif;
    }
    
    .main-header {
        background: linear-gradient(135deg, #065f46 0%, #059669 100%);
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
        opacity: 0.9;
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

@st.cache_data(ttl=3600, show_spinner="실시간 환율 및 유가 데이터를 불러오는 중...")
def fetch_real_market_data(days=180):
    end_date = datetime.today()
    start_date = end_date - timedelta(days=days + 10)
    
    try:
        # Yahoo Finance 실시간 환율(KRW=X) 및 WTI 원유 선물(CL=F) 수집
        tickers = yf.download(["KRW=X", "CL=F"], start=start_date, end=end_date, progress=False)
        close_df = tickers['Close'].copy()
        close_df.columns = ['WTI', 'USD_KRW'] if list(close_df.columns)[0] == 'CL=F' else ['USD_KRW', 'WTI']
        
        close_df = close_df.ffill().dropna().reset_index()
        close_df.rename(columns={'Date': 'Date'}, inplace=True)
        close_df['Date'] = pd.to_datetime(close_df['Date']).dt.tz_localize(None)
        
        # 최근 N일 필터링
        cutoff = end_date - timedelta(days=days)
        close_df = close_df[close_df['Date'] >= cutoff].copy()
        return close_df, True
    except Exception as e:
        # 네트워크 오류 시 비상 폴백 데이터
        dates = pd.date_range(end=end_date, periods=30, freq='B')
        fallback_df = pd.DataFrame({
            'Date': dates,
            'USD_KRW': [1400.0] * len(dates),
            'WTI': [70.0] * len(dates)
        })
        return fallback_df, False

df_market, is_live = fetch_real_market_data(180)

with st.sidebar:
    st.image("https://img.icons8.com/color/96/plastic.png", width=56)
    st.title("요정비닐 ERP")
    st.caption("HDPE 압출 가공 및 수급 관제 시스템")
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
    if filtered_df.empty:
        filtered_df = df_market.tail(5).copy()

    st.divider()
    st.subheader("HDPE 기준 단가 & 경보 설정")
    hdpe_usd_mt = st.number_input("현재 HDPE 기준 오퍼가 ($/MT)", value=1440, step=10, help="국내 석유화학사(GS/대한유화) 공시 및 매입 기준 국제 환산 단가")
    alert_exchange = st.number_input("환율 경보 기준 (원/$)", value=1420, step=5)
    
    # HDPE 원화 환산 시계열 컬럼 생성
    filtered_df['HDPE_USD'] = hdpe_usd_mt
    filtered_df['HDPE_KRW_KG'] = (hdpe_usd_mt * filtered_df['USD_KRW']) / 1000.0

    if is_live:
        st.success("✅ 실시간 환율·WTI 데이터 연동 중 (1시간 주기 갱신)")
    else:
        st.warning("⚠️ 실시간 시세 서버 지연으로 기본값을 표시합니다.")

st.markdown("""
<div class="main-header">
    <h1>요정비닐 HDPE 원자재 시세 & 시장 지표 관제 센터</h1>
    <p>고밀도 폴리에틸렌(HDPE XF07A / F600) 원가 변동 요인(환율 · WTI 국제유가) 실시간 모니터링</p>
</div>
""", unsafe_allow_html=True)

latest = filtered_df.iloc[-1]
prev = filtered_df.iloc[-2] if len(filtered_df) > 1 else latest

col1, col2, col3, col4 = st.columns(4)

def render_metric(col, label, val, prev_val, unit, is_cur=False):
    diff = val - prev_val
    rate = (diff / prev_val) * 100 if prev_val != 0 else 0
    delta_class = "delta-up" if diff > 0 else ("delta-down" if diff < 0 else "delta-neutral")
    arrow = "▲" if diff > 0 else ("▼" if diff < 0 else "―")
    
    val_str = f"{val:,.0f}" if not is_cur else f"{val:,.2f}"
    diff_str = f"{abs(diff):,.0f}" if not is_cur else f"{abs(diff):,.2f}"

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

render_metric(col1, "HDPE 환산 원료가", latest['HDPE_KRW_KG'], prev['HDPE_KRW_KG'], "원/kg")
render_metric(col2, "HDPE 기준 시세", latest['HDPE_USD'], prev['HDPE_USD'], "$/MT")
render_metric(col3, "원/달러 환율 (실시간)", latest['USD_KRW'], prev['USD_KRW'], "원", is_cur=True)
render_metric(col4, "WTI 국제유가 (실시간)", latest['WTI'], prev['WTI'], "$/bbl", is_cur=True)

if latest['USD_KRW'] >= alert_exchange:
    st.error(f"🚨 **환율 경보 발령:** 현재 원/달러 환율({latest['USD_KRW']:,.2f}원)이 설정한 경보 기준({alert_exchange:,}원)을 초과했습니다. HDPE 매입 단가 인상 압력에 대비하세요.")

st.markdown("<div style='height: 16px;'></div>", unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs([
    "📈 HDPE 환산가 및 유가·환율 추이",
    "🧮 HDPE 압출 원가 시뮬레이션",
    "📋 거래선 견적 기준 및 시세 이력"
])

with tab1:
    st.subheader("HDPE 원화 환산가 및 환율 · WTI 유가 실측 추이")

    fig = make_subplots(
        rows=2, cols=1,
        shared_xaxes=True,
        vertical_spacing=0.12,
        subplot_titles=("HDPE 원화 환산 단가 (원/kg) & 원/달러 환율 추이", "국제유가 WTI ($/bbl)"),
        row_heights=[0.6, 0.4],
        specs=[[{"secondary_y": True}], [{"secondary_y": False}]]
    )

    # 1행: HDPE 원화 환산가 (좌측 축) & 원/달러 환율 (우측 축)
    fig.add_trace(
        go.Scatter(
            x=filtered_df['Date'],
            y=filtered_df['HDPE_KRW_KG'],
            name="<span style='color:#059669'>HDPE 환산가 (원/kg)</span>",
            line=dict(color='#059669', width=2.5)
        ),
        row=1, col=1, secondary_y=False
    )
    fig.add_trace(
        go.Scatter(
            x=filtered_df['Date'],
            y=filtered_df['USD_KRW'],
            name="<span style='color:#2563eb'>원/달러 환율 (원)</span>",
            line=dict(color='#2563eb', width=1.8, dash='dash')
        ),
        row=1, col=1, secondary_y=True
    )

    # 2행: WTI 국제유가
    fig.add_trace(
        go.Scatter(
            x=filtered_df['Date'],
            y=filtered_df['WTI'],
            name="<span style='color:#dc2626'>WTI 유가 ($/bbl)</span>",
            line=dict(color='#dc2626', width=2)
        ),
        row=2, col=1
    )
    
    fig.update_layout(
        height=560,
        margin=dict(l=20, r=20, t=45, b=20),
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        plot_bgcolor="#f8fafc",
        paper_bgcolor="#ffffff"
    )
    fig.update_xaxes(showgrid=True, gridcolor='#e2e8f0')
    fig.update_yaxes(showgrid=True, gridcolor='#e2e8f0')
    fig.update_yaxes(title_text="원/kg", row=1, col=1, secondary_y=False)
    fig.update_yaxes(title_text="원/$", row=1, col=1, secondary_y=True)
    fig.update_yaxes(title_text="$/bbl", row=2, col=1)

    st.plotly_chart(fig, use_container_width=True)

with tab2:
    st.subheader("HDPE(XF07A + F600) 압출 제품 1kg당 제조원가 산출")
    st.caption(f"적용 기준: HDPE {hdpe_usd_mt:,} $/MT × 실시간 환율 {latest['USD_KRW']:,.2f} 원/$")

    sim_col1, sim_col2 = st.columns([1, 2])

    with sim_col1:
        st.markdown("##### 압출 가공 조건 입력")
        mb_cost = st.number_input("유백 마스터배치 및 첨가제 비용 (원/kg)", value=80, step=10)
        loss_rate = st.slider("압출·가공 로스율 (%)", min_value=1.0, max_value=8.0, value=3.0, step=0.1)
        proc_cost = st.number_input("가공비 · 전력비 · 인건비 (원/kg)", value=450, step=10)
        margin_target = st.slider("목표 영업이익률 (%)", min_value=5, max_value=30, value=15, step=1)

    with sim_col2:
        raw_price_krw_per_kg = latest['HDPE_KRW_KG'] + mb_cost
        effective_raw_cost = raw_price_krw_per_kg * (1 + (loss_rate / 100.0))
        total_prod_cost = effective_raw_cost + proc_cost
        suggested_price = total_prod_cost * (1 + (margin_target / 100.0))

        st.markdown("##### 원가 분석 결과")
        sc1, sc2, sc3 = st.columns(3)
        sc1.metric("총 원료비 (로스 포함)", f"{effective_raw_cost:,.0f} 원/kg")
        sc2.metric("총 제조원가", f"{total_prod_cost:,.0f} 원/kg")
        sc3.metric("권장 출하단가", f"{suggested_price:,.0f} 원/kg", f"+{margin_target}% 마진")

        cost_breakdown_df = pd.DataFrame({
            "항목": ["HDPE 순원료비", "마스터배치·첨가제", "가공 로스 비용", "압출 가공·유틸리티비", "목표 영업이익"],
            "금액(원)": [
                latest['HDPE_KRW_KG'],
                mb_cost,
                raw_price_krw_per_kg * (loss_rate / 100.0),
                proc_cost,
                suggested_price - total_prod_cost
            ]
        })
        
        donut_fig = go.Figure(data=[go.Pie(
            labels=cost_breakdown_df["항목"],
            values=cost_breakdown_df["금액(원)"],
            hole=0.45,
            marker_colors=['#059669', '#34d399', '#93c5fd', '#f59e0b', '#3b82f6']
        )])
        donut_fig.update_layout(
            height=280,
            margin=dict(l=10, r=10, t=10, b=10),
            legend=dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1)
        )
        st.plotly_chart(donut_fig, use_container_width=True)

with tab3:
    st.subheader("거래처 견적 협의용 HDPE 지표 리포트")
    
    st.markdown(f"""
    **요정비닐 영업전략실 일일 브리핑 요약 ({latest['Date'].strftime('%Y-%m-%d')} 기준)**
    - **환율 연동 원가:** 현재 원/달러 환율 **{latest['USD_KRW']:,.2f}원** 반영 시 HDPE 기준 원료가는 **kg당 {latest['HDPE_KRW_KG']:,.0f}원** 수준입니다.
    - **유가(WTI) 동향:** 국제유가는 배럴당 **${latest['WTI']:,.2f}**를 기록하고 있으며, 나프타 및 에틸렌 스프레드에 따라 익월 국내 정유·화학사(GS칼텍스·대한유화) 공급 단가 변동 가능성이 있습니다.
    - **견적 가이드:** B2B 납품 단가 협의 시 장기 고정가 계약을 지양하고, 원/달러 환율 및 HDPE 매입가 3% 이상 변동 시 단가 재협의 조항을 명시하십시오.
    """)

    st.markdown("##### 최근 10영업일 실측 시장 지표 이력")
    history_view = filtered_df.sort_values(by='Date', ascending=False).head(10).copy()
    history_view['Date'] = history_view['Date'].dt.strftime('%Y-%m-%d')
    history_view['HDPE_KRW_KG'] = history_view['HDPE_KRW_KG'].round(0).astype(int)
    history_view['USD_KRW'] = history_view['USD_KRW'].round(2)
    history_view['WTI'] = history_view['WTI'].round(2)
    
    styled_history = history_view.rename(columns={
        'Date': '일자',
        'HDPE_USD': 'HDPE 기준 ($/MT)',
        'HDPE_KRW_KG': 'HDPE 환산가 (원/kg)',
        'USD_KRW': '원/달러 환율 (원)',
        'WTI': 'WTI 유가 ($/bbl)'
    })
    
    st.dataframe(
        styled_history[['일자', 'HDPE 기준 ($/MT)', 'HDPE 환산가 (원/kg)', '원/달러 환율 (원)', 'WTI 유가 ($/bbl)']],
        use_container_width=True,
        hide_index=True
    )

    csv_data = filtered_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        label="📥 HDPE 시장 지표 원본 데이터(CSV) 다운로드",
        data=csv_data,
        file_name=f"hdpe_market_index_{datetime.today().strftime('%Y%m%d')}.csv",
        mime="text/csv"
    )

st.markdown("<hr style='margin: 30px 0 15px 0; border: none; border-top: 1px solid #e2e8f0;'/>", unsafe_allow_html=True)
st.caption("요정비닐 ERP · 실시간 환율(KRW=X) 및 WTI(CL=F) 공시 시세 연동 (1시간 주기 자동 갱신)")
