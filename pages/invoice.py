import io
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from auth import check_password

try:
    import msoffcrypto
except ImportError:
    msoffcrypto = None

# 1. 페이지 설정 및 보안
try:
    st.set_page_config(page_title="택배 송장 변환", page_icon="📦", layout="wide")
except Exception:
    pass

if not check_password():
    st.stop()

# ── 롯데택배 A-type 고정 출력 양식 ────────────────
_TARGET_COLUMNS = [
    "주문번호", "받는사람", "전화번호1", "전화번호2", "우편번호", 
    "주소", "상품명1", "수량1"
]

# 다중 키 매핑 사전 (알리익스프레스, 테무, 토스, 스마트스토어, 쿠팡 등 지원)
_COLUMN_MAP = {
    "주문번호": [
        "주문번호", "주문 번호", "주문 ID", "Order ID", "주문서번호", 
        "No", "Order Number", "Order No"
    ],
    "받는사람": [
        "받는사람", "받는 사람", "받는 분", "받는분", "수령인", "수령인명", 
        "수령인 이름", "수령인이름", "수취인", "수취인명", "수취인 이름", 
        "수취인이름", "Receiver name", "Receiver Name", "Recipient Name", 
        "Contact Name", "Contact name", "이름"
    ],
    "전화번호1": [
        "전화번호", "전화번호1", "전화번호 1", "휴대폰", "휴대폰번호", 
        "휴대전화", "연락처", "수령인 전화번호", "수령인 연락처", "수령인휴대폰", 
        "수취인 전화번호", "수취인 연락처", "수취인전화번호", "수취인휴대폰", 
        "받는 분 연락처", "받는사람 연락처", "Mobile", "모바일", "Phone Number", 
        "Phone number", "Tel"
    ],
    "전화번호2": [
        "전화번호2", "전화번호 2", "기타연락처", "보조연락처", "비상연락처"
    ],
    "우편번호": [
        "우편번호", "배송지우편번호", "배송지 우편번호", "수취인우편번호", 
        "수취인 우편번호", "배송 우편번호(다음 우편번호로 발송해야 합니다.)", 
        "Zip Code", "ZipCode", "Zip code", "Zip", "POST", "Postal Code"
    ],
    "기본주소": [
        "기본주소", "기본 주소", "배송지", "배송지주소", "배송지 주소", 
        "배송지 기본주소", "수취인 주소", "수취인주소", "배송 주소", "주소"
    ],
    "상세주소": [
        "상세주소", "상세 주소", "배송지 상세주소", "배송지상세주소", 
        "수취인 상세주소", "수취인상세주소", "상세주소(동/호수)", "Detailed address", 
        "Address line 2", "주소2", "배송 주소 2"
    ],
    "상품명": [
        "상품명", "주문상품", "옵션정보", "옵션명", "상품명/옵션정보", "품목명", 
        "품명", "Product Information", "Product Name", "Product Title", 
        "Item Title", "제품 정보", "선택 사항", "선택사항", "Item", "SKU Title"
    ],
    "수량1": [
        "수량", "수량(개)", "수량1", "구매 수량", "구매수량", "발송할 수량", 
        "주문수량", "주문 수량", "Quantity", "주문건수"
    ]
}

_CITY_CANDIDATES = ["City", "city", "도시", "시", "시/군/구", "주소1", "배송 도시", "Province", "State"]

def _read_single_file(uploaded_file, password: str = "") -> pd.DataFrame:
    """단일 업로드 파일을 판다스 DataFrame으로 로드합니다 (암호화 엑셀 포함)."""
    file_name = uploaded_file.name.lower()
    uploaded_file.seek(0)
    file_bytes = uploaded_file.read()
    bio = io.BytesIO(file_bytes)

    # 1. CSV 파일 처리
    if file_name.endswith(".csv"):
        for enc in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
            try:
                bio.seek(0)
                return pd.read_csv(bio, dtype=str, encoding=enc)
            except UnicodeDecodeError:
                continue
        bio.seek(0)
        return pd.read_csv(bio, dtype=str, encoding="utf-8-sig", errors="replace")

    # 2. 엑셀 파일 처리 (비밀번호 복호화 시도 포함)
    if msoffcrypto is not None:
        try:
            bio.seek(0)
            office_file = msoffcrypto.OfficeFile(bio)
            if office_file.is_encrypted():
                if not password:
                    raise ValueError(f"'{uploaded_file.name}' 파일이 암호화되어 있습니다. 화면 상단에 엑셀 비밀번호를 입력해주세요.")
                decrypted = io.BytesIO()
                office_file.load_key(password=password.strip())
                office_file.decrypt(decrypted)
                decrypted.seek(0)
                return pd.read_excel(decrypted, dtype=str)
        except Exception as e:
            if "암호화되어 있습니다" in str(e):
                raise e
            if "Invalid password" in str(e) or "password" in str(e).lower():
                raise ValueError(f"'{uploaded_file.name}' 비밀번호가 일치하지 않습니다.")

    # 일반 엑셀 로드
    bio.seek(0)
    engine = "openpyxl" if file_name.endswith(".xlsx") else None
    return pd.read_excel(bio, dtype=str, engine=engine)

def _convert_auto(src: pd.DataFrame) -> pd.DataFrame:
    """다중 키를 순차적으로 탐색하여 표준 롯데택배 양식으로 변환합니다."""
    out = pd.DataFrame(columns=_TARGET_COLUMNS)

    # 유연한 추출 도우미 함수
    def get_val(key_list):
        for k in key_list:
            if k in src.columns:
                return src[k].fillna("").astype(str).str.strip()
        return pd.Series([""] * len(src))

    # 1. 기본 매핑
    out["주문번호"] = get_val(_COLUMN_MAP["주문번호"])
    out["받는사람"] = get_val(_COLUMN_MAP["받는사람"])

    # 2. 전화번호 처리 (0010, +82, 82 접두어 표준 010 포맷 보정)
    phone_raw = get_val(_COLUMN_MAP["전화번호1"])
    phone_clean = phone_raw.str.replace(r'^\+?82[-\s]*0*', '0', regex=True)
    phone_clean = phone_clean.str.replace(r'^0010', '010', regex=True)
    out["전화번호1"] = phone_clean

    phone2_raw = get_val(_COLUMN_MAP["전화번호2"])
    phone2_clean = phone2_raw.str.replace(r'^\+?82[-\s]*0*', '0', regex=True)
    phone2_clean = phone2_clean.str.replace(r'^0010', '010', regex=True)
    # 2번 연락처가 비어있으면 1번 연락처 복사
    out["전화번호2"] = phone2_clean.where(phone2_clean.str.strip() != "", phone_clean)

    out["우편번호"] = get_val(_COLUMN_MAP["우편번호"])

    # 3. 주소 합성 로직 (테무, 토스, 알리, 국내 오픈마켓 지원)
    temu_cols = ["배송 주", "배송 도시", "배송 주소 1", "배송 주소 2"]
    if any(c in src.columns for c in temu_cols):
        # 테무 4단 주소 결합
        addr_parts = []
        for col in temu_cols:
            if col in src.columns:
                addr_parts.append(src[col].fillna("").astype(str).str.strip())
            else:
                addr_parts.append(pd.Series([""] * len(src)))
        combined = addr_parts[0] + " " + addr_parts[1] + " " + addr_parts[2] + " " + addr_parts[3]
        out["주소"] = combined.str.replace(r'\s+', ' ', regex=True).str.strip()
    else:
        # 일반 쇼핑몰 및 토스/알리 주소 결합
        base_addr = get_val(_COLUMN_MAP["기본주소"])
        detail_addr = get_val(_COLUMN_MAP["상세주소"])
        
        # 도시 컬럼이 별도로 있고 기본주소에 도시가 없을 경우 보정
        city_col = next((c for c in _CITY_CANDIDATES if c in src.columns and c not in _COLUMN_MAP["기본주소"]), None)
        city_part = src[city_col].fillna("").astype(str).str.strip() if city_col else pd.Series([""] * len(src))

        full_addr = city_part + " " + base_addr + " " + detail_addr
        out["주소"] = full_addr.str.replace(r'\s+', ' ', regex=True).str.strip()

    # 4. 상품명 및 수량 처리
    out["상품명1"] = get_val(_COLUMN_MAP["상품명"])
    qty_series = get_val(_COLUMN_MAP["수량1"])
    out["수량1"] = qty_series.replace(["", "nan", "None", "0"], "1")

    # 빈 행(주문번호와 받는사람 모두 없는 행) 제거
    valid_mask = (out["주문번호"] != "") | (out["받는사람"] != "")
    out = out[valid_mask].reset_index(drop=True)

    return out[_TARGET_COLUMNS]

# ── 메인 UI ────────────────
st.title("📦 택배 송장 지능형 통합 변환")
st.info("💡 알리익스프레스, 테무, 토스 등 복수의 발주서(Excel/CSV)를 한 번에 업로드하여 표준 롯데택배 송장 양식으로 일괄 변환합니다.")

col_pw, _ = st.columns([1, 1])
with col_pw:
    toss_password = st.text_input(
        "🔑 문서 비밀번호 (토스 발주서 등 암호화 엑셀용)", 
        type="password", 
        placeholder="암호화된 파일이 있을 경우 입력하세요",
        help="토스 발주서처럼 비밀번호로 보호된 엑셀 파일이 포함된 경우 입력해주세요."
    )

input_files = st.file_uploader(
    "원본 주문 엑셀/CSV 파일 선택 (다중 선택 가능)", 
    type=["xlsx", "xls", "csv"], 
    accept_multiple_files=True
)

if input_files:
    st.write(f"📁 총 **{len(input_files)}개**의 파일이 선택되었습니다:")
    for f in input_files:
        st.caption(f"- {f.name}")

    if st.button("🚀 일괄 변환 실행", type="primary"):
        processed_dfs = []
        errors = []

        with st.spinner("발주서 데이터 통합 및 포맷 변환 중..."):
            for uploaded_file in input_files:
                try:
                    src_df = _read_single_file(uploaded_file, password=toss_password)
                    src_df.columns = [str(c).strip() for c in src_df.columns]
                    converted_df = _convert_auto(src_df)
                    
                    if not converted_df.empty:
                        processed_dfs.append(converted_df)
                    else:
                        errors.append(f"⚠️ '{uploaded_file.name}': 유효한 데이터 행을 찾을 수 없습니다.")
                except Exception as e:
                    errors.append(f"❌ '{uploaded_file.name}' 처리 실패: {e}")

        if errors:
            for err in errors:
                st.warning(err)

        if processed_dfs:
            final_df = pd.concat(processed_dfs, ignore_index=True)

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                final_df.to_excel(writer, index=False)

            st.success(f"✅ 변환 완료! 총 {len(processed_dfs)}개 파일에서 **{len(final_df)}건**의 데이터를 통합 변환했습니다.")
            
            st.download_button(
                label="📥 변환된 롯데택배 송장 엑셀 다운로드",
                data=output.getvalue(),
                file_name=f"요정비닐_통합송장_{datetime.now().strftime('%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            st.subheader("👀 통합 변환 결과 미리보기 (앞 10건)")
            st.dataframe(final_df.head(10), use_container_width=True)
        else:
            st.error("변환 가능한 데이터가 없습니다. 업로드 파일과 비밀번호를 다시 확인해주세요.")