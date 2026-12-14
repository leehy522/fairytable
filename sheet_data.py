"""비공개 구글 스프레드시트를 서비스 계정으로 읽는 공통 로더.

시트 ID는 코드에 넣지 않고 secrets의 PRODUCT_SHEET_ID에서 읽습니다.
서비스 계정 정보는 기존 [connections.gsheets] 설정을 그대로 사용합니다.
스프레드시트는 서비스 계정 이메일에만 공유하고, 링크 공개는 끄세요.
"""

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]


def _client():
    conf = dict(st.secrets["connections"]["gsheets"])
    # st-gsheets-connection 전용 키는 서비스 계정 정보가 아니므로 제거
    conf.pop("spreadsheet", None)
    conf.pop("worksheet", None)
    creds = Credentials.from_service_account_info(conf, scopes=_SCOPES)
    return gspread.authorize(creds)


@st.cache_data(ttl=300, show_spinner=False)
def load_sheet_df(worksheet_name: str) -> pd.DataFrame:
    """PRODUCT_SHEET_ID 스프레드시트의 워크시트를 DataFrame으로 반환합니다."""
    sheet_id = str(st.secrets.get("PRODUCT_SHEET_ID", "")).strip()
    if not sheet_id:
        raise RuntimeError(
            "secrets에 PRODUCT_SHEET_ID가 설정되지 않았습니다. "
            "Streamlit Secrets에 스프레드시트 ID를 추가하세요."
        )
    spreadsheet = _client().open_by_key(sheet_id)
    values = spreadsheet.worksheet(worksheet_name).get_all_values()
    if not values:
        return pd.DataFrame()
    header, rows = values[0], values[1:]
    return pd.DataFrame(rows, columns=header)
