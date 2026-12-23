import os
import streamlit as st
from auth import check_password
import importlib.util
from agent_logic import generate_and_create_pr, analyze_order_data

# 1. 페이지 기본 설정
st.set_page_config(page_title="요정비닐 통합 시스템", page_icon="🏭", layout="wide")

# 2. 보안 인증 체크
if not check_password():
    st.stop()

# Streamlit 기본 영문 멀티페이지 네비게이션 숨김 (커스텀 한글 메뉴만 표시)
st.markdown(
    """
    <style>
        [data-testid="stSidebarNav"] { display: none !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

# 3. secrets.toml에서 API 키와 깃허브 토큰을 자동 로드 (수동 입력 불필요)
try:
    gemini_api_key = st.secrets["GEMINI_API_KEY"]
    github_token = st.secrets["GITHUB_TOKEN"]
except Exception as e:
    st.error("❌ `secrets.toml` 파일에 `GEMINI_API_KEY` 또는 `GITHUB_TOKEN`이 설정되지 않았습니다. 설정을 확인해주세요!")
    st.stop()

# 4. 강제 라우팅 메뉴 구성
MENU_MAP = {
    "🏠 홈": None,
    "🤖 AI 시스템 아키텍트": "ai_architect",
    "🏷️ 상품 실시간 현황": "product_status.py",
    "📋 생산 작업 지시서": "production_order.py",
    "📦 택배 송장 변환": "invoice.py",
    "🚚 밀크런 PPT 변환": "milkrun_ppt.py",
    "🏭 원가 시뮬레이터": "cost_simulator.py",
    "🛡️ 마진 정밀 시뮬레이터": "margin_calc.py",
    "🛍️ 오픈마켓 수익 분석": "openmarket_calc.py",
    "📈 시장 지표 분석": "market index.py",
    "🏛️ 나라장터 입찰": "narajangte.py",
    "📢 네이버 검색광고 관리": "naver_ads.py",
}

# 5. 간소화된 사이드바 렌더링 (보안 상태 표시)
st.sidebar.title("🚀 요정비닐 관리자")
st.sidebar.markdown("**접속자:** 관리자")
st.sidebar.divider()

st.sidebar.success("🔑 시크릿 보안 인증 완료\n(API 키 & 깃허브 토큰 연동됨)")

st.sidebar.divider()
selection = st.sidebar.radio("메뉴 이동", list(MENU_MAP.keys()))

st.sidebar.divider()
if st.sidebar.button("🔒 시스템 로그아웃"):
    st.session_state.password_correct = False
    st.rerun()

# 6. 동적 페이지 로딩 함수
def load_page(file_name):
    if not file_name:
        return

    base_dir = os.path.dirname(os.path.abspath(__file__))
    file_path = os.path.join(base_dir, "pages", file_name)

    try:
        spec = importlib.util.spec_from_file_location("page_module", file_path)
        page_module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(page_module)
    except Exception as e:
        st.error(f"❌ 페이지를 불러오는 중 오류가 발생했습니다.\n\n파일: {file_name}\n오류내용: {e}")

# 7. 메인 화면 조건부 렌더링
if selection == "🏠 홈":
    st.title("🚀 요정비닐 통합 관리 대시보드")
    st.success("✅ 시스템 인증이 완료되었습니다. 안전한 업무 환경입니다.")

    col1, col2 = st.columns(2)
    with col1:
        st.info("💡 **안내**\n좌측 사이드바에서 원하는 업무 메뉴를 선택하십시오. 각 메뉴는 독립된 모듈로 작동합니다.")
    with col2:
        st.warning("⚠️ **주의**\n업무 종료 시 반드시 로그아웃을 클릭하여 세션을 종료하십시오.")

elif selection == "🤖 AI 시스템 아키텍트":
    st.title("🤖 요정비닐 AI 시스템 아키텍트")
    st.caption("수정할 타겟 파일을 선택하고, 이미지 및 요구사항을 입력하여 정밀 설계 후 GitHub PR로 상신합니다.")

    # 수정 대상 파일 직접 선택 UI (멀티셀렉트)
    target_files_options = [
        "app.py",
        "agent_logic.py",
        "naver_ads_client.py",
        "sheet_data.py",
        "auth.py",
        "pages/cost_simulator.py",
        "pages/invoice.py",
        "pages/margin_calc.py",
        "pages/openmarket_calc.py",
        "pages/market index.py",
        "pages/milkrun_ppt.py",
        "pages/narajangte.py",
        "pages/naver_ads.py",
        "pages/product_status.py",
        "pages/production_order.py",
    ]

    col_f1, col_f2 = st.columns([2, 1])
    with col_f1:
        selected_target_files = st.multiselect(
            "🎯 수정할 타겟 파일 선택 (복수 선택 가능)",
            options=target_files_options,
            default=[],
        )
    with col_f2:
        uploaded_image = st.file_uploader("🖼️ 참고 이미지 첨부 (선택)", type=["png", "jpg", "jpeg"])

    if "messages" not in st.session_state:
        st.session_state.messages = [
            {"role": "model", "content": "안녕하세요 대표님! 수정할 파일을 지정하고 질문해주시면 해당 파일을 타겟으로 정밀 분석 및 PR 코드를 생성해 드리겠습니다."}
        ]

    for msg in st.session_state.messages:
        with st.chat_message("ai" if msg["role"] == "model" else "user"):
            st.markdown(msg["content"])

    if prompt := st.chat_input("타겟 파일 수정 및 개선 요청 사항을 입력하세요..."):
        # 선택된 파일이 있을 때만 프롬프트에 자동 주입 (불필요한 GitHub 파일 조회 방지)
        if selected_target_files:
            full_prompt = f"[타겟 파일 목록: {', '.join(selected_target_files)}]\n\n{prompt}"
        else:
            full_prompt = prompt

        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)
            if uploaded_image:
                st.image(uploaded_image, caption="첨부된 이미지", use_column_width=True)

        with st.chat_message("ai"):
            with st.spinner("아키텍트가 타겟 파일을 분석하고 코드를 생성 중입니다..."):
                ai_response = analyze_order_data(gemini_api_key, full_prompt, image=uploaded_image)
                st.markdown(ai_response)
                st.session_state.messages.append({"role": "model", "content": ai_response})

    # 대화 내용을 바탕으로 바로 GitHub PR 상신
    last_user_msg = next(
        (m["content"] for m in reversed(st.session_state.messages) if m["role"] == "user"),
        "",
    )
    last_ai_msg = next(
        (m["content"] for m in reversed(st.session_state.messages) if m["role"] == "model"),
        "",
    )
    if last_user_msg:
        target_header = (
            f"[수정 대상 파일: {', '.join(selected_target_files)}]\n\n"
            if selected_target_files
            else ""
        )
        default_pr_task = (
            f"{target_header}"
            f"[사용자 요청]\n{last_user_msg}\n\n"
            f"[아키텍트 분석 및 제안]\n{last_ai_msg}"
        )
    else:
        default_pr_task = "원가 시뮬레이터 모듈에 예외 처리 로직과 UI 디자인 개선 코드를 추가해줘."

    st.divider()
    with st.expander("🚀 대화 내용으로 GitHub PR 상신하기", expanded=False):
        editable_files = [
            "pages/cost_simulator.py",
            "pages/margin_calc.py",
            "pages/openmarket_calc.py",
            "pages/product_status.py",
            "pages/production_order.py",
            "pages/invoice.py",
            "pages/milkrun_ppt.py",
            "pages/market index.py",
            "pages/narajangte.py",
            "pages/naver_ads.py",
            "app.py",
            "auth.py",
            "agent_logic.py",
            "naver_ads_client.py",
            "sheet_data.py",
            "(신규 파일 생성)",
        ]

        # 멀티셀렉트에서 첫 번째로 선택된 파일이 있다면 기본값으로 우선 지정
        default_idx = 0
        if selected_target_files and selected_target_files[0] in editable_files:
            default_idx = editable_files.index(selected_target_files[0])

        selected_target = st.selectbox("수정할 대상 파일 선택", options=editable_files, index=default_idx)
        target_path = None if selected_target == "(신규 파일 생성)" else selected_target

        pr_task_input = st.text_area(
            "GitHub PR 작업 지시서 (최신 대화 내용이 자동 입력되며 수정 가능합니다)",
            value=default_pr_task,
            height=220,
        )

        if st.button("🚀 이 내용으로 PR 생성 실행", type="primary"):
            if not pr_task_input.strip():
                st.warning("작업 지시서를 입력해 주세요.")
            else:
                with st.spinner("AI 아키텍트가 코드를 작성하고 깃허브에 PR을 올리는 중입니다..."):
                    success, result_msg, generated_code = generate_and_create_pr(
                        gemini_api_key, github_token, pr_task_input, target_file_path=target_path
                    )

                if success:
                    st.success("🎉 AI 아키텍트가 성공적으로 코드를 작성하고 결재 서류(PR)를 올렸습니다!")
                    st.markdown(f"👉 **생성된 깃허브 PR 확인하기:** [바로 가기 링크]({result_msg})")
                    with st.expander("📝 에이전트가 작성한 실무 코드 보기"):
                        st.code(generated_code, language="python")
                else:
                    st.error(f"❌ 깃허브 PR 생성 실패: {result_msg}")

else:
    load_page(MENU_MAP[selection])
