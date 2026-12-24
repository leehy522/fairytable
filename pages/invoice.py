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

# 다중 키 매핑 사전 ("구매 수량"은 수량1에만 유지)
_COLUMN_MAP = {
    "주문번호": ["Order ID", "주문 ID", "주문번호", "No", "Order Number"],
    "받는사람": ["Receiver name", "Receiver Name", "수취인 이름", "받는사람", "수령인", "이름", "수령인 이름", "수령인명"],
    "전화번호1": ["Mobile", "모바일", "전화번호", "전화번호1", "연락처", "휴대폰", "수령인 전화번호", "수령인 연락처"],
    "전화번호2": ["전화번호2", "연락처2", "보조연락처", "안심번호", "수령인 전화번호2"],
    "우편번호": ["Zip Code", "우편번호", "Zip", "POST", "배송 우편번호(다음 우편번호로 발송해야 합니다.)"],
    "기본주소": ["주소1", "기본주소", "기본 주소", "배송지주소"],
    "상세주소": ["Detailed address", "상세 주소", "상세주소", "주소2", "배송지", "배송 주소 1"],
    "상품명": ["Product Information", "제품 정보", "옵션명", "상품명", "품명", "Item", "선택 사항"],
    "수량1": ["구매 수량", "발송할 수량", "수량", "주문수량", "Quantity", "수량(개)", "주문건수"],
}

# "주소1"은 _COLUMN_MAP["기본주소"]로 이동하여 중복 병합 방지
_CITY_CANDIDATES = ["City", "city", "도시", "시", "시/군/구"]

# 헤더 행 자동 탐지용 키워드 세트
_HEADER_KEYWORDS = {
    k.strip()
    for vals in _COLUMN_MAP.values()
    for k in vals
} | {"배송 주", "배송 도시", "배송 주소 1", "배송 주소 2", "주문상품번호", "주문상태"}


def _clean_phone_series(series: pd.Series) -> pd.Series:
    """전화번호 정규화 (+82 제거 및 nan/None/-/공백 청소)."""
    cleaned = series.fillna("").astype(str).str.strip()
    cleaned = cleaned.replace({"nan": "", "NaN": "", "None": "", "none": "", "-": ""})
    cleaned = cleaned.str.replace(r"^\+82[-\s]*0*", "0", regex=True)
    return cleaned.str.strip()


def _join_address_columns(df: pd.DataFrame, col_names: list[str]) -> pd.Series:
    """여러 주소 컬럼을 행 단위로 안전하게 공백 병합합니다."""
    existing = [c for c in col_names if c in df.columns]
    if not existing:
        return pd.Series([""] * len(df), index=df.index)

    addr_df = df[existing].fillna("").astype(str).apply(lambda col: col.str.strip())

    def _merge_row(row):
        parts = []
        for val in row:
            if not val or val.lower() in ("nan", "none"):
                continue
            if val not in parts:
                parts.append(val)
        return re.sub(r"\s+", " ", " ".join(parts)).strip()

    return addr_df.apply(_merge_row, axis=1)


def _apply_header_and_filter_meta_rows(raw_df: pd.DataFrame) -> pd.DataFrame:
    """상단 안내문/병합셀이 있는 엑셀(토스 등)에서 실제 헤더 행을 자동 탐지하고
    '수정 불가' / '수정 가능' 같은 안내 행을 제거합니다.
    """
    if raw_df.empty:
        return raw_df

    best_idx = 0
    best_score = -1
    scan_limit = min(15, len(raw_df))

    for i in range(scan_limit):
        row_vals = [str(v).strip() for v in raw_df.iloc[i].tolist() if pd.notna(v)]
        score = sum(1 for v in row_vals if v in _HEADER_KEYWORDS)
        if score > best_score:
            best_score = score
            best_idx = i

    if best_score >= 2:
        headers = [
            str(v).strip() if pd.notna(v) else f"unnamed_{col_i}"
            for col_i, v in enumerate(raw_df.iloc[best_idx].tolist())
        ]
        df = raw_df.iloc[best_idx + 1:].copy().reset_index(drop=True)
        df.columns = headers
    else:
        headers = [
            str(v).strip() if pd.notna(v) else f"unnamed_{col_i}"
            for col_i, v in enumerate(raw_df.iloc[0].tolist())
        ]
        df = raw_df.iloc[1:].copy().reset_index(drop=True)
        df.columns = headers

    # 토스 등 플랫폼의 메타 안내 행('수정 불가', '수정 가능'만 반복되는 행) 제거
    def _is_meta_row(row) -> bool:
        vals = [str(v).strip() for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
        if not vals:
            return True
        meta_count = sum(1 for v in vals if v in ("수정 불가", "수정 가능"))
        return meta_count >= max(3, len(vals) // 2)

    mask = ~df.apply(_is_meta_row, axis=1)
    return df.loc[mask].reset_index(drop=True)


def _read_excel_maybe_encrypted(file_obj, file_name: str, password: str = "") -> pd.DataFrame:
    """암호화된 토스 엑셀 발주서를 안전하게 복호화하고 헤더 행을 자동 탐지해 읽습니다.
    복호화에 실패하면 조용히 pd.read_excel()로 넘어가지 않고 ValueError를 발생시킵니다.
    """
    raw_bytes = file_obj.getvalue()
    bio = io.BytesIO(raw_bytes)
    engine = "openpyxl" if file_name.endswith(".xlsx") else None

    if msoffcrypto is not None:
        try:
            office_file = msoffcrypto.OfficeFile(bio)
            is_enc = office_file.is_encrypted()
        except Exception:
            is_enc = False

        if is_enc:
            if not password:
                raise ValueError(
                    f"'{file_name}' 파일이 암호로 보호되어 있습니다. 비밀번호를 입력한 뒤 다시 변환해 주세요."
                )
            decrypted = io.BytesIO()
            try:
                bio.seek(0)
                office_file = msoffcrypto.OfficeFile(bio)
                office_file.load_key(password=password)
                office_file.decrypt(decrypted)
            except Exception as exc:
                raise ValueError(
                    f"'{file_name}' 파일 복호화에 실패했습니다. 비밀번호를 확인해 주세요. ({exc})"
                ) from exc
            decrypted.seek(0)
            bio = decrypted
            engine = "openpyxl"
    else:
        if file_name.endswith(".xlsx") and raw_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            raise ValueError(
                "암호화된 엑셀 파일을 열기 위해 'msoffcrypto-tool' 패키지가 필요합니다. "
                "requirements.txt에 msoffcrypto-tool>=5.4.0이 포함되어 있는지 확인해 주세요."
            )

    bio.seek(0)
    raw_df = pd.read_excel(bio, dtype=str, header=None, engine=engine)
    return _apply_header_and_filter_meta_rows(raw_df)


def _convert_auto(src: pd.DataFrame) -> pd.DataFrame:
    """다중 키를 순차적으로 탐색하여 데이터를 추출하고 롯데택배 포맷으로 보정합니다."""
    src = src.reset_index(drop=True)
    out = pd.DataFrame(index=src.index, columns=_TARGET_COLUMNS)

    def get_val(key_list):
        for k in key_list:
            if k in src.columns:
                return src[k].fillna("").astype(str).str.strip()
        return pd.Series([""] * len(src), index=src.index)

    # 1. 기본 데이터 매핑
    out["주문번호"] = get_val(_COLUMN_MAP["주문번호"])
    out["받는사람"] = get_val(_COLUMN_MAP["받는사람"])

    # 2. 전화번호 처리 (+82 방어 + nan/None/- 정제)
    phone1 = _clean_phone_series(get_val(_COLUMN_MAP["전화번호1"]))
    phone2 = _clean_phone_series(get_val(_COLUMN_MAP["전화번호2"]))
    out["전화번호1"] = phone1
    out["전화번호2"] = phone2.where(phone2 != "", phone1)

    out["우편번호"] = get_val(_COLUMN_MAP["우편번호"])

    # 3. 주소 합성 로직
    # 테무 4단 주소 포맷은 "배송 도시"가 아닌 "배송 주소 1" 존재 여부로 판별
    if "배송 주소 1" in src.columns:
        temu_addr_cols = ["배송 주", "배송 도시", "배송 주소 1", "배송 주소 2"]
        out["주소"] = _join_address_columns(src, temu_addr_cols)
    else:
        city_col = next((c for c in _CITY_CANDIDATES if c in src.columns), None)
        base_col = next((c for c in _COLUMN_MAP["기본주소"] if c in src.columns), None)
        detail_col = next((c for c in _COLUMN_MAP["상세주소"] if c in src.columns), None)

        merge_cols = []
        if city_col:
            merge_cols.append(city_col)
        if base_col and base_col not in merge_cols:
            merge_cols.append(base_col)
        if detail_col and detail_col not in merge_cols:
            merge_cols.append(detail_col)

        out["주소"] = _join_address_columns(src, merge_cols)

    # 4. 상품명 및 수량 처리
    out["상품명1"] = get_val(_COLUMN_MAP["상품명"])
    qty_series = get_val(_COLUMN_MAP["수량1"]).replace({"": "1", "nan": "1", "None": "1"})
    out["수량1"] = qty_series

    return out[_TARGET_COLUMNS]


# ── 메인 UI ────────────────
st.title("📦 택배 송장 지능형 변환 (롯데택배 일괄 병합)")
st.info("💡 테무(CSV), 스마트스토어/쿠팡/토스(Excel) 발주서 여러 개를 한 번에 올려 롯데택배 표준 양식 1개로 병합합니다.")

input_files = st.file_uploader(
    "원본 주문 엑셀/CSV 선택 (다중 업로드 가능)",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
)
excel_password = st.text_input(
    "🔒 엑셀 비밀번호 (토스 등 암호화 파일이 포함된 경우 입력)",
    type="password",
    placeholder="암호 없는 파일만 업로드할 경우 비워두세요",
)

if input_files:
    if st.button("🚀 일괄 변환 및 병합 실행", type="primary"):
        converted_frames = []
        errors = []

        for uploaded_file in input_files:
            file_name = uploaded_file.name
            lower_name = file_name.lower()
            try:
                if lower_name.endswith(".csv"):
                    try:
                        src_df = pd.read_csv(uploaded_file, dtype=str, encoding="utf-8-sig")
                    except UnicodeDecodeError:
                        uploaded_file.seek(0)
                        src_df = pd.read_csv(uploaded_file, dtype=str, encoding="cp949")
                    src_df.columns = [str(c).strip() for c in src_df.columns]
                else:
                    src_df = _read_excel_maybe_encrypted(
                        uploaded_file, lower_name, password=excel_password.strip()
                    )

                converted_df = _convert_auto(src_df)
                converted_frames.append(converted_df)
            except Exception as e:
                errors.append(f"- **{file_name}**: {e}")

        if errors:
            st.error("❌ 일부 파일 처리 중 오류가 발생했습니다:\n" + "\n".join(errors))

        if converted_frames:
            final_df = pd.concat(converted_frames, ignore_index=True)

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                final_df.to_excel(writer, index=False)

            st.success(
                f"✅ 변환 완료! {len(converted_frames)}개 파일에서 총 {len(final_df)}건을 병합했습니다."
            )
            st.download_button(
                label="📥 롯데택배 통합 송장 다운로드 (.xlsx)",
                data=output.getvalue(),
                file_name=f"요정비닐_롯데택배_통합송장_{datetime.now().strftime('%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            st.subheader("👀 변환 결과 미리보기 (앞 10건)")
            st.dataframe(final_df.head(10), use_container_width=True)
