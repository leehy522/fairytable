import json
import streamlit as st
import pandas as pd
from agent_logic import (
    naver_get_campaigns_and_stats,
    naver_get_adgroups_by_campaign,
    naver_update_campaign_status_and_budget,
    naver_update_adgroup_bid_and_status,
    analyze_order_data,
)

try:
    st.set_page_config(
        page_title="네이버 검색광고 관리 | 요정비닐 ERP",
        page_icon="📢",
        layout="wide",
    )
except Exception:
    pass

st.title("📢 네이버 검색광고 실시간 관리")
st.caption("요정비닐 · 페어리테이블 검색광고 캠페인 성과 조회 및 ON/OFF · 일예산 · 입찰가 원클릭 제어")

# 세션 상태 초기화
if "naver_campaigns_data" not in st.session_state:
    st.session_state.naver_campaigns_data = []
if "naver_adgroups_data" not in st.session_state:
    st.session_state.naver_adgroups_data = []

# ==============================================================================
# 상단 컨트롤 바: 조회 기간 및 새로고침
# ==============================================================================
col_period, col_filter, col_btn = st.columns([2, 2, 1])

with col_period:
    days_option = st.selectbox(
        "성과 조회 기간",
        options=[1, 7, 14, 30],
        index=1,
        format_func=lambda x: f"어제 하루 (1일)" if x == 1 else f"최근 {x}일",
    )

with col_filter:
    show_active_only = st.checkbox("운영중(ON) 또는 광고비 발생 캠페인만 보기", value=True)

with col_btn:
    st.write("")
    st.write("")
    refresh_clicked = st.button("🔄 성과 조회", use_container_width=True, type="primary")


def load_campaigns(days: int):
    with st.spinner("네이버 검색광고 서버에서 최신 데이터를 불러오는 중..."):
        raw = naver_get_campaigns_and_stats(days=days)
        try:
            parsed = json.loads(raw)
            if isinstance(parsed, list):
                st.session_state.naver_campaigns_data = parsed
            else:
                st.error(str(parsed))
        except json.JSONDecodeError:
            st.error(raw)


# 최초 진입 시 자동 1회 로드 또는 버튼 클릭 시 갱신
if refresh_clicked or not st.session_state.naver_campaigns_data:
    load_campaigns(days_option)

campaigns = st.session_state.naver_campaigns_data

if not campaigns:
    st.info("조회된 캠페인 데이터가 없습니다. 상단 '성과 조회' 버튼을 눌러주세요.")
    st.stop()

df_all = pd.DataFrame(campaigns)

# 요약 KPI 지표 계산
total_cost = int(df_all["cost_KRW"].sum())
total_sales = int(df_all["conversionSales_KRW"].sum())
total_conv = int(df_all["conversions"].sum())
total_clicks = int(df_all["clicks"].sum())
overall_roas = round((total_sales / total_cost) * 100, 1) if total_cost > 0 else 0.0

kpi1, kpi2, kpi3, kpi4 = st.columns(4)
kpi1.metric("총 광고비", f"{total_cost:,}원")
kpi2.metric("총 전환매출", f"{total_sales:,}원", delta=f"전환 {total_conv:,}건")
kpi3.metric("통합 ROAS", f"{overall_roas:,.1f}%")
kpi4.metric("총 클릭수", f"{total_clicks:,}회")

st.divider()

# ==============================================================================
# 1. 캠페인별 성과 테이블
# ==============================================================================
st.subheader("📊 캠페인별 운영 현황 및 성과")

if show_active_only:
    df_view = df_all[
        df_all["state"].str.contains("운영중", na=False) | (df_all["cost_KRW"] > 0)
    ].copy()
    if df_view.empty:
        df_view = df_all.copy()
else:
    df_view = df_all.copy()

display_df = df_view[
    [
        "name",
        "state",
        "dailyBudget",
        "impressions",
        "clicks",
        "cost_KRW",
        "conversions",
        "conversionSales_KRW",
        "ROAS_percent",
    ]
].rename(
    columns={
        "name": "캠페인명",
        "state": "상태",
        "dailyBudget": "일예산(원)",
        "impressions": "노출수",
        "clicks": "클릭수",
        "cost_KRW": "광고비(원)",
        "conversions": "전환수",
        "conversionSales_KRW": "전환매출(원)",
        "ROAS_percent": "ROAS(%)",
    }
)

st.dataframe(
    display_df.style.format(
        {
            "일예산(원)": "{:,}",
            "노출수": "{:,}",
            "클릭수": "{:,}",
            "광고비(원)": "{:,}",
            "전환수": "{:,}",
            "전환매출(원)": "{:,}",
            "ROAS(%)": "{:,.1f}%",
        }
    ),
    use_container_width=True,
    hide_index=True,
)

st.divider()

# ==============================================================================
# 2. 캠페인 ON/OFF 및 일예산 원클릭 제어
# ==============================================================================
col_camp_ctrl, col_ag_ctrl = st.columns(2)

with col_camp_ctrl:
    st.subheader("⚙️ 캠페인 상태 · 일예산 수정")

    camp_options = {
        f"{c['name']} ({c['state']} | 예산 {c['dailyBudget']:,}원)": c
        for c in campaigns
    }
    selected_camp_label = st.selectbox("대상 캠페인 선택", options=list(camp_options.keys()))
    selected_camp = camp_options[selected_camp_label]

    is_currently_paused = "일시중지" in selected_camp["state"]
    status_choice = st.radio(
        "운영 상태 설정",
        options=["운영중(ON)", "일시중지(OFF)"],
        index=1 if is_currently_paused else 0,
        horizontal=True,
    )

    new_budget = st.number_input(
        "일예산 (원 단위, 0 = 무제한)",
        min_value=0,
        max_value=500000,
        value=int(selected_camp.get("dailyBudget", 0)),
        step=10000,
    )

    if st.button("💾 캠페인 설정 반영", use_container_width=True, type="primary"):
        pause_flag = status_choice == "일시중지(OFF)"
        with st.spinner("네이버 검색광고에 캠페인 변경사항을 반영하는 중..."):
            result_msg = naver_update_campaign_status_and_budget(
                campaign_id=selected_camp["campaignId"],
                pause=pause_flag,
                daily_budget=int(new_budget),
            )
        if "완료" in result_msg:
            st.success(result_msg)
            load_campaigns(days_option)
            st.rerun()
        else:
            st.error(result_msg)

# ==============================================================================
# 3. 선택 캠페인의 하위 광고그룹 입찰가 제어
# ==============================================================================
with col_ag_ctrl:
    st.subheader("🎯 하위 광고그룹 입찰가 수정")

    if st.button("📂 선택한 캠페인의 광고그룹 불러오기", use_container_width=True):
        with st.spinner("광고그룹 목록 조회 중..."):
            ag_raw = naver_get_adgroups_by_campaign(selected_camp["campaignId"])
            try:
                ag_parsed = json.loads(ag_raw)
                if isinstance(ag_parsed, list):
                    st.session_state.naver_adgroups_data = ag_parsed
                else:
                    st.warning(str(ag_parsed))
            except json.JSONDecodeError:
                st.warning(ag_raw)

    adgroups = st.session_state.naver_adgroups_data
    if adgroups:
        ag_options = {
            f"{ag['name']} ({ag['status']} | 기본입찰 {ag['bidAmt']:,}원)": ag
            for ag in adgroups
        }
        selected_ag_label = st.selectbox("광고그룹 선택", options=list(ag_options.keys()))
        selected_ag = ag_options[selected_ag_label]

        ag_paused = "일시중지" in selected_ag["status"]
        ag_status_choice = st.radio(
            "광고그룹 상태",
            options=["운영중(ON)", "일시중지(OFF)"],
            index=1 if ag_paused else 0,
            horizontal=True,
        )

        new_bid = st.number_input(
            "기본 입찰가 (원 단위, 10원 단위 권장)",
            min_value=70,
            max_value=50000,
            value=max(70, int(selected_ag.get("bidAmt", 70))),
            step=10,
        )

        if st.button("💾 광고그룹 입찰가 반영", use_container_width=True):
            ag_pause_flag = ag_status_choice == "일시중지(OFF)"
            with st.spinner("광고그룹 설정 반영 중..."):
                ag_res = naver_update_adgroup_bid_and_status(
                    adgroup_id=selected_ag["adgroupId"],
                    bid_amt=int(new_bid),
                    pause=ag_pause_flag,
                )
            if "완료" in ag_res:
                st.success(ag_res)
                st.session_state.naver_adgroups_data = []
                st.rerun()
            else:
                st.error(ag_res)
    else:
        st.caption("왼쪽에서 캠페인을 선택한 뒤 '광고그룹 불러오기' 버튼을 누르면 하위 그룹의 기본 입찰가를 수정할 수 있습니다.")

st.divider()

# ==============================================================================
# 4. AI 원클릭 진단 리포트
# ==============================================================================
st.subheader("🤖 AI 광고 효율 진단")
if st.button("✨ 현재 성과 기준 AI 최적화 제안 받기"):
    with st.spinner("AI 에이전트가 캠페인 효율을 분석 중입니다..."):
        prompt = (
            f"최근 {days_option}일간 네이버 검색광고 성과를 분석하고, "
            "현재 운영 중인 캠페인의 일예산 및 입찰가 조정 전략을 구체적으로 제안해줘."
        )
        advice = analyze_order_data(api_key="", user_prompt=prompt)
        st.markdown(advice)
