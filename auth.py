import hmac
import time

import streamlit as st

MAX_LOGIN_ATTEMPTS = 5
LOCKOUT_SECONDS = 60


def _credentials():
    """secrets에서 로그인 정보를 읽습니다. 없거나 비어 있으면 None을 반환합니다."""
    try:
        user_id = str(st.secrets["USER_ID"])
        user_pw = str(st.secrets["USER_PW"])
    except Exception:
        return None
    if not user_id or not user_pw:
        return None
    return user_id, user_pw


def check_password() -> bool:
    """
    로그인 여부를 확인합니다.
    - 이미 로그인 됐으면 True 반환
    - 아니면 로그인 폼을 그린 후 False 반환
    - secrets가 설정되지 않았으면 시스템을 잠급니다(fail-closed)
    """
    if "password_correct" not in st.session_state:
        st.session_state["password_correct"] = False

    # 1. 로그인 성공 상태: 숨김 속성을 파괴하고 flex 구조로 강제 복원
    if st.session_state["password_correct"]:
        st.markdown("""
            <style>
                [data-testid="stSidebar"] { display: flex !important; visibility: visible !important; }
                [data-testid="collapsedControl"] { display: flex !important; visibility: visible !important; }
            </style>
        """, unsafe_allow_html=True)
        return True

    # 2. 미인증 대기 상태: 사이드바 원천 차단 CSS 주입
    st.markdown("""
        <style>
           [data-testid="stSidebar"] { display: none !important; }
           [data-testid="collapsedControl"] { display: none !important; }
        </style>
    """, unsafe_allow_html=True)

    # 3. 보안 키 검증 (Fail-Closed)
    credentials = _credentials()
    if credentials is None:
        st.error("⚠️ 서버에 보안 자격 증명(secrets.toml)이 설정되지 않아 시스템을 잠급니다.")
        return False
    user_id, user_pw = credentials

    # 4. 로그인 시도 제한
    attempts = st.session_state.get("login_attempts", 0)
    locked_until = st.session_state.get("login_locked_until", 0)
    remaining = int(locked_until - time.time())

    st.title("🔐 요정비닐 시스템 접속")
    col_l, _ = st.columns([1, 2])

    with col_l:
        if remaining > 0:
            st.error(f"❌ 로그인 시도가 너무 많습니다. {remaining}초 후 다시 시도하세요.")
            return False

        with st.form("login_form"):
            input_id = st.text_input("ID", placeholder="아이디 입력")
            input_pw = st.text_input("Password", type="password", placeholder="비밀번호 입력")

            submit = st.form_submit_button("로그인 실행")

            if submit:
                if hmac.compare_digest(input_id, user_id) and hmac.compare_digest(input_pw, user_pw):
                    st.session_state["password_correct"] = True
                    st.session_state["login_attempts"] = 0
                    st.rerun()
                else:
                    attempts += 1
                    st.session_state["login_attempts"] = attempts
                    if attempts >= MAX_LOGIN_ATTEMPTS:
                        st.session_state["login_locked_until"] = time.time() + LOCKOUT_SECONDS
                        st.session_state["login_attempts"] = 0
                        st.error(f"❌ 로그인 시도가 너무 많습니다. {LOCKOUT_SECONDS}초 후 다시 시도하세요.")
                    else:
                        st.error("❌ 정보가 일치하지 않습니다.")

    return False
