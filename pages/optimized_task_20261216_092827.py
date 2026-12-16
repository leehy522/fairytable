import streamlit as st
import pandas as pd
import io

try:
    st.set_page_config(
        page_title="요정비닐 ERP 시스템",
        page_icon="📦",
        layout="wide",
        initial_sidebar_state="expanded"
    )
except Exception:
    pass

def check_password():
    if "password_correct" not in st.session_state:
        st.session_state["password_correct"] = False

    if st.session_state["password_correct"]:
        return True

    st.subheader("로그인이 필요합니다")
    password = st.text_input("비밀번호를 입력하세요", type="password")
    if st.button("로그인"):
        if password == st.secrets.get("PASSWORD", "1234"):
            st.session_state["password_correct"] = True
            st.rerun()
        else:
            st.error("비밀번호가 틀렸습니다.")
    return False

if not check_password():
    st.stop()

st.title("요정비닐 ERP 시스템 고도화 대시보드")
st.sidebar.success("인증 완료 및 시스템 정상 가동 중")

st.markdown("""
### 환영합니다!
좌측 사이드바에서 원하는 메뉴를 선택하여 업무를 진행해 주세요.
- **주문서 통합 처리 (invoice)**: 쿠팡, 스마트스토어, 테무 등 주요 오픈마켓 주문서 엑셀 파일을 업로드하고 컬럼을 자동으로 매핑합니다.
- **네이버 광고 관리 (naver_ads)**: 네이버 광고 성과 데이터를 확인하고 효율을 분석합니다.
""")

uploaded_file = st.file_uploader("통합 주문서 엑셀 업로드 테스트", type=["xlsx", "xls"])
if uploaded_file is not None:
    try:
        src_df = pd.read_excel(uploaded_file)
        st.write("업로드된 데이터 미리보기:", src_df.head())
        
        # 컬럼 매핑 로직 예시 (invoice.py 대응)
        quantity_candidates = ['구매 수량', '수량', 'Quantity', '주문수량', 'EA']
        matched_col = None
        for col in quantity_candidates:
            if col in src_df.columns:
                matched_col = col
                break
        
        if matched_col:
            st.success(f"수량 컬럼 감지됨: '{matched_col}'")
        else:
            st.warning("표준 수량 컬럼을 찾지 못했습니다. 수동 매핑을 확인하세요.")
            
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            src_df.to_excel(writer, index=False, sheet_name='Sheet1')
        processed_data = output.getvalue()
        
        st.download_button(
            label="처리된 엑셀 다운로드",
            data=processed_data,
            file_name="processed_orders.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        st.error(f"파일 처리 중 오류 발생: {e}")