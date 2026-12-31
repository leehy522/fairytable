import datetime
import logging
import os
import re
import time

import pandas as pd
import streamlit as st
from github import Github
from google import genai
from google.genai import types

from naver_ads_client import (  # noqa: F401  (pages/naver_ads.py가 이 모듈을 통해 재사용)
    NAVER_AD_TOOLS,
    naver_get_campaigns_and_stats,
    naver_get_adgroups_by_campaign,
    naver_update_campaign_status_and_budget,
    naver_update_adgroup_bid_and_status,
)
from sheet_data import _client as _sheet_client

logger = logging.getLogger(__name__)


# ==============================================================================
# 설정(Config) 헬퍼: st.secrets → 환경변수 순서로 조회 (Streamlit 외 환경에서도 동작)
# ==============================================================================
def _get_config(key: str, default: str = "") -> str:
    """st.secrets → os.environ 순서로 값을 조회합니다.

    secrets.toml이 없는 환경(CLI, GitHub Actions, pytest)에서는
    st.secrets 접근 자체가 예외를 던지므로 안전하게 환경변수로 대체합니다.
    """
    try:
        val = st.secrets.get(key, "")
    except Exception:
        val = ""
    if val is None or str(val).strip() == "":
        val = os.environ.get(key, "")
    val = str(val).strip()
    return val if val else default


def _get_model_id(secret_key: str, default_model: str) -> str:
    return _get_config(secret_key, default_model)


# 비용 절감: 일반 채팅은 lite, 실제 PR 코드 작성에만 상위 모델 사용
CHAT_MODEL_ID = _get_model_id("GEMINI_CHAT_MODEL", "gemini-3.5-flash-lite")
CODING_MODEL_ID = _get_model_id("GEMINI_CODING_MODEL", "gemini-3.8-flash")
MAX_CHAT_MESSAGES = 12  # 6턴 초과 시 입력 토큰 누적 방지를 위해 세션 자동 초기화
MAX_CODEGEN_ATTEMPTS = 2  # 문법 오류 시 오류 메시지를 넘겨 1회 자동 재수정
MAX_PR_BODY_CHARS = 60000  # GitHub PR 본문 최대 65,536자 제한 대비

DEFAULT_REPO = "leehy522/fairytable"
DEFAULT_BRANCH = "develop"

KEYWORD_FILE_MAP = {
    "나라장터": ["pages/narajangte.py"],
    "입찰": ["pages/narajangte.py"],
    "조달": ["pages/narajangte.py"],
    "밀크런": ["pages/milkrun_ppt.py"],
    "파레트": ["pages/milkrun_ppt.py"],
    "팔레트": ["pages/milkrun_ppt.py"],
    "송장": ["pages/invoice.py"],
    "인보이스": ["pages/invoice.py"],
    "택배": ["pages/invoice.py"],
    "원가": ["pages/cost_simulator.py"],
    "마진": ["pages/margin_calc.py", "pages/openmarket_calc.py"],
    "오픈마켓": ["pages/openmarket_calc.py"],
    "스마트스토어": ["pages/openmarket_calc.py", "pages/invoice.py"],
    "알리": ["pages/openmarket_calc.py"],
    "생산": ["pages/production_order.py"],
    "작업지시": ["pages/production_order.py"],
    "재고": ["pages/product_status.py"],
    "상품목록": ["pages/product_status.py"],
    "환율": ["pages/market index.py"],
    "유가": ["pages/market index.py"],
    "시세": ["pages/market index.py"],
    "광고": ["pages/naver_ads.py", "naver_ads_client.py"],
    "캠페인": ["pages/naver_ads.py", "naver_ads_client.py"],
    "ROAS": ["pages/naver_ads.py", "naver_ads_client.py"],
    "입찰가": ["pages/naver_ads.py", "naver_ads_client.py"],
    "로그인": ["auth.py", "app.py"],
    "인증": ["auth.py", "app.py"],
    "비밀번호": ["auth.py"],
    "시트": ["sheet_data.py"],
    "사이드바": ["app.py"],
    "메뉴": ["app.py"],
    "아키텍트": ["app.py", "agent_logic.py"],
    "에이전트": ["app.py", "agent_logic.py"],
    "PR": ["app.py", "agent_logic.py"],
}

SHEET_TRIGGER_KEYWORDS = ("시트", "가격", "단가", "납품가", "판매가", "원가", "마진", "수익", "재고", "상품", "sku", "월별")
TARGET_SHEET_TABS = ("상품목록", "월별납품가", "네이버 판매가", "원가기준", "월별SKU수익")
SHARED_HELPER_FILES = ("auth.py", "sheet_data.py", "naver_ads_client.py")

AD_ACTION_KEYWORDS = ("광고", "캠페인", "ROAS", "입찰가", "예산", "검색광고", "ADVoost")
DEV_KEYWORDS = ("오류", "버그", "에러", "코드", "수정", "파일", "PR", "커밋", "깃허브", "사이드바", "UI")
AD_OPERATION_VERBS = ("조회", "중지", "변경", "올려", "줄여", "성과")

RETRYABLE_ERROR_MARKERS = ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "500", "INTERNAL", "DEADLINE_EXCEEDED", "timed out")


# ==============================================================================
# 공통 유틸
# ==============================================================================
def _contains_keyword(text: str, keyword: str) -> bool:
    """키워드 포함 여부 판별.

    영문/숫자 키워드(PR, UI, ROAS, sku 등)는 단어 경계를 적용해
    'product', 'print', 'guide' 같은 단어에 잘못 매칭되지 않도록 합니다.
    한글 키워드는 조사가 붙으므로 부분 문자열로 비교합니다.
    """
    if not text or not keyword:
        return False
    if keyword.isascii():
        pattern = rf"(?<![A-Za-z0-9_]){re.escape(keyword)}(?![A-Za-z0-9_])"
        return re.search(pattern, text, flags=re.IGNORECASE) is not None
    return keyword in text


def _contains_any(text: str, keywords) -> bool:
    return any(_contains_keyword(text, kw) for kw in keywords)


def _normalize_repo_path(path: str) -> str:
    """'./pages/a.py' → 'pages/a.py'.

    str.lstrip("./")는 문자 집합을 제거하므로 '.github/...'가 'github/...'로
    손상되는 버그가 있어 접두어 단위로 제거합니다.
    """
    p = (path or "").strip().replace("\\", "/")
    while p.startswith("./"):
        p = p[2:]
    return p.lstrip("/")


def _is_retryable_error(error_str: str) -> bool:
    return any(marker in error_str for marker in RETRYABLE_ERROR_MARKERS)


def _get_secret(key: str) -> str:
    val = _get_config(key)
    if not val:
        raise ValueError(f"보안 설정 누락: st.secrets(또는 환경변수)에 '{key}'가 등록되지 않았습니다.")
    return val


def _resolve_api_key(api_key: str = None) -> str:
    candidate = api_key.strip() if isinstance(api_key, str) else ""
    if not candidate:
        candidate = _get_config("GEMINI_API_KEY")

    if not candidate:
        raise ValueError("GEMINI_API_KEY가 입력되지 않았으며 st.secrets에도 없습니다.")
    if not candidate.isascii():
        raise ValueError("API 키에 한글 또는 비ASCII 문자가 포함되어 있습니다. 호출 인자 순서 또는 Secrets 값을 확인해주세요.")
    return candidate


def _repo_settings() -> tuple:
    return _get_config("GITHUB_REPO", DEFAULT_REPO), _get_config("GITHUB_BRANCH", DEFAULT_BRANCH)


def _finish_reason_name(response) -> str:
    try:
        fr = response.candidates[0].finish_reason
    except Exception:
        return ""
    return str(getattr(fr, "name", fr) or "")


# ==============================================================================
# Google Sheets & GitHub 경량 컨텍스트 로더
# ==============================================================================
def _needs_sheet_data(user_prompt: str) -> bool:
    return _contains_any(user_prompt, SHEET_TRIGGER_KEYWORDS)


def _open_spreadsheet():
    """sheet_data.py와 동일한 인증 경로 사용. PRODUCT_SHEET_ID 우선, 없으면 기존 connections URL로 대체."""
    gc = _sheet_client()
    sheet_id = _get_config("PRODUCT_SHEET_ID")
    if sheet_id:
        return gc.open_by_key(sheet_id)
    sheet_url = str(st.secrets["connections"]["gsheets"].get("spreadsheet", "")).strip()
    if not sheet_url:
        raise RuntimeError("PRODUCT_SHEET_ID 또는 connections.gsheets.spreadsheet 설정이 필요합니다.")
    return gc.open_by_url(sheet_url)


@st.cache_data(ttl=600, show_spinner=False)
def _list_sheet_tabs() -> list:
    return [ws.title for ws in _open_spreadsheet().worksheets()]


@st.cache_data(ttl=600, show_spinner=False)
def _load_sheet_tab(tab_name: str) -> list:
    # 예외는 st.cache_data에 캐시되지 않으므로 실패 시 다음 요청에서 즉시 재시도됩니다.
    return _open_spreadsheet().worksheet(tab_name).get_all_values()


def _choose_sheet_tabs(user_prompt: str, available_titles: list, max_tabs: int) -> list:
    tabs = [t for t in TARGET_SHEET_TABS if t in available_titles and t in user_prompt]
    if not tabs:
        try:
            configured_ws = str(st.secrets["connections"]["gsheets"].get("worksheet", "") or "").strip()
        except Exception:
            configured_ws = ""
        if configured_ws and configured_ws in available_titles:
            tabs.append(configured_ws)
    if not tabs:
        tabs = [t for t in ("상품목록", "월별납품가") if t in available_titles]
    if not tabs and available_titles:
        tabs.append(available_titles[0])
    return tabs[:max_tabs]


def get_sheet_data(user_prompt: str = "", max_rows_per_tab: int = 15, max_tabs: int = 2) -> str:
    """질문과 관련된 시트 탭만 소량으로 로드해 토큰 소모를 최소화.

    기존에는 user_prompt 전체를 캐시 키로 사용해 질문마다 캐시가 무효화되고,
    실패 메시지까지 10분간 캐시되는 문제가 있어 탭 단위 캐시로 변경했습니다.
    """
    try:
        available_titles = _list_sheet_tabs()
    except Exception as e:
        logger.warning("시트 탭 목록 로드 실패: %s", e)
        return f"시트 데이터 로드 실패: {e}"

    sections = [f"[시트 탭 목록]: {', '.join(available_titles)}"]
    for tab_name in _choose_sheet_tabs(user_prompt, available_titles, max_tabs):
        try:
            values = _load_sheet_tab(tab_name)
            if not values:
                continue
            header = values[0]
            rows = [r[: len(header)] + [""] * (len(header) - len(r)) for r in values[1 : max_rows_per_tab + 1]]
            df = pd.DataFrame(rows, columns=header)
            total_rows = max(len(values) - 1, 0)
            note = f" (상위 {len(rows)}/{total_rows}행)" if total_rows > len(rows) else f" (전체 {total_rows}행)"
            sections.append(f"### 탭: {tab_name}{note}\n{df.to_string(index=False)}")
        except Exception as te:
            logger.warning("시트 탭 '%s' 로드 실패: %s", tab_name, te)
            sections.append(f"### 탭: {tab_name} (로드 실패: {te})")

    return "\n\n".join(sections)


def _get_repo(token: str = None):
    repo_name, _ = _repo_settings()
    return Github(token or _get_secret("GITHUB_TOKEN")).get_repo(repo_name)


@st.cache_data(ttl=600, show_spinner=False)
def _list_repo_files() -> list:
    """Git Tree API 1회 호출로 전체 파일 목록 조회 (기존: 1단계 하위 폴더만, 폴더 수만큼 API 호출)."""
    _, branch_name = _repo_settings()
    repo = _get_repo()
    tree = repo.get_git_tree(branch_name, recursive=True)
    return sorted(el.path for el in tree.tree if el.type == "blob")


@st.cache_data(ttl=600, show_spinner=False)
def _fetch_repo_file(file_path: str, max_chars: int = 8000) -> str:
    _, branch_name = _repo_settings()
    f_content = _get_repo().get_contents(file_path, ref=branch_name)
    decoded = f_content.decoded_content.decode("utf-8")
    if len(decoded) > max_chars:
        return decoded[:max_chars] + f"\n... (생략: 총 {len(decoded)}자)"
    return decoded


def _select_relevant_files(user_prompt: str, file_list: list, max_files: int = 2) -> list:
    selected = []
    prompt_lower = user_prompt.lower()

    # 1순위: 경로 또는 파일명이 질문에 직접 언급된 파일
    for path in file_list:
        if not path.endswith(".py"):
            continue
        basename = path.split("/")[-1]
        stem = basename.rsplit(".", 1)[0]
        if path.lower() in prompt_lower or basename.lower() in prompt_lower or (
            len(stem) >= 4 and _contains_keyword(user_prompt, stem)
        ):
            if path not in selected:
                selected.append(path)

    # 2순위: 업무 키워드 매핑
    for keyword, paths in KEYWORD_FILE_MAP.items():
        if _contains_keyword(user_prompt, keyword):
            for p in paths:
                if p in file_list and p not in selected:
                    selected.append(p)

    return selected[:max_files]


def get_github_context(user_prompt: str = "", target_files: tuple = None, include_files: bool = True) -> str:
    """저장소 구조와 꼭 필요한 핵심 파일 최대 2개만 경량 로드"""
    try:
        _, branch_name = _repo_settings()
        file_list = _list_repo_files()
        py_files = [f for f in file_list if f.endswith(".py")]
        context = f"\n\n[깃허브({branch_name}) 파이썬 파일 목록]: {py_files}"

        if not include_files:
            return context

        if target_files:
            normalized = [_normalize_repo_path(f) for f in target_files]
            chosen_files = [f for f in normalized if f in file_list][:2]
        else:
            chosen_files = _select_relevant_files(user_prompt, file_list, max_files=2)

        if not chosen_files:
            return context

        context += f"\n[로드된 파일]: {chosen_files}"
        for file_name in chosen_files:
            try:
                content = _fetch_repo_file(file_name, max_chars=8000)
                context += f"\n\n--- [{file_name}] ---\n{content}"
            except Exception as fe:
                logger.warning("GitHub 파일 로드 실패 (%s): %s", file_name, fe)
                context += f"\n\n--- [{file_name}] --- (로드 실패: {fe})"
        return context
    except Exception as e:
        logger.warning("GitHub 컨텍스트 로드 실패: %s", e)
        return f"\n\n[깃허브 연동 참고]: 스캔 예외 ({e})"


# ==============================================================================
# Gemini 세션 및 메인 분석 / PR 생성 엔트리포인트
# ==============================================================================
def get_chat_session(api_key: str = None):
    try:
        resolved_key = _resolve_api_key(api_key)
    except ValueError as ve:
        st.session_state.init_error = str(ve)
        return None

    turn_count = st.session_state.get("gemini_turn_count", 0)
    need_refresh = (
        "gemini_client" not in st.session_state
        or st.session_state.get("gemini_chat_session") is None
        or st.session_state.get("current_api_key") != resolved_key
        or st.session_state.get("current_model_id") != CHAT_MODEL_ID
        or turn_count >= MAX_CHAT_MESSAGES
    )

    if need_refresh:
        try:
            client = genai.Client(api_key=resolved_key)
            st.session_state.gemini_client = client
            st.session_state.current_api_key = resolved_key
            st.session_state.current_model_id = CHAT_MODEL_ID
            st.session_state.gemini_chat_session = client.chats.create(model=CHAT_MODEL_ID)
            st.session_state.gemini_turn_count = 0
        except Exception as e:
            logger.exception("Gemini 세션 생성 실패")
            st.session_state.init_error = str(e)
            return None

    return st.session_state.get("gemini_chat_session")


def _classify_request(user_prompt: str) -> tuple:
    """(광고 도구 사용 여부, 순수 개발 질문 여부) 반환"""
    is_ad_related = _contains_any(user_prompt, AD_ACTION_KEYWORDS)
    is_pure_dev_question = _contains_any(user_prompt, DEV_KEYWORDS) and not _contains_any(user_prompt, AD_OPERATION_VERBS)
    use_ad_tools = is_ad_related and not is_pure_dev_question
    return use_ad_tools, is_pure_dev_question


def _extract_response_text(response) -> str:
    text = None
    try:
        text = response.text
    except Exception as e:  # 일부 SDK 버전은 텍스트 파트가 없으면 예외 발생
        logger.warning("응답 텍스트 추출 실패: %s", e)
    if text and text.strip():
        return text
    reason = _finish_reason_name(response)
    if reason in ("SAFETY", "PROHIBITED_CONTENT", "BLOCKLIST", "RECITATION"):
        return f"⚠️ 모델이 안전 정책({reason})으로 응답을 생성하지 않았습니다. 질문을 바꿔 다시 시도해주세요."
    return f"⚠️ 모델이 빈 응답을 반환했습니다.{f' (finish_reason: {reason})' if reason else ''} 잠시 후 다시 시도해주세요."


def ask_architect(api_key: str, user_prompt: str, image=None) -> str:
    """ERP AI 아키텍트 대화 + 네이버 검색광고 도구 호출 엔트리포인트."""
    if st.session_state.get("init_error"):
        err = st.session_state.init_error
        st.session_state.init_error = None
        return f"❌ [초기화 실패 에러]: {err}"

    user_prompt = user_prompt or ""
    if not user_prompt.strip() and image is None:
        return "⚠️ 질문 내용을 입력해주세요."

    chat_session = get_chat_session(api_key)
    if not chat_session:
        err = st.session_state.get("init_error") or "API 키 또는 Secrets 설정을 확인해주세요."
        st.session_state.init_error = None
        return f"❌ 제미나이 API 연결 실패: {err}"

    use_ad_tools, is_pure_dev_question = _classify_request(user_prompt)
    tools_to_use = NAVER_AD_TOOLS if use_ad_tools else None

    # 순수 광고 조회 시 코드 본문을 제외해 토큰 절약
    github_code_context = get_github_context(
        user_prompt=user_prompt,
        include_files=(tools_to_use is None or is_pure_dev_question),
    )

    # 가격·마진·재고·시트 관련 질문일 때만 시트 데이터 첨부
    live_sheet_data = ""
    if _needs_sheet_data(user_prompt):
        live_sheet_data = f"\n\n--- [구글 시트 요약 데이터] ---\n{get_sheet_data(user_prompt)}"

    base_instruction = (
        "당신은 요정비닐(Fairy Dream Co., Ltd.) ERP AI 아키텍트입니다. "
        "로드된 코드와 데이터만 근거로 간결하고 실행 가능하게 답변하세요. "
        "근거가 부족하면 추측하지 말고 필요한 파일/데이터를 명시하세요.\n"
    )

    if tools_to_use:
        dynamic_system_instruction = (
            base_instruction
            + "네이버 검색광고 API 도구를 직접 호출해 성과 조회 및 상태·예산·입찰가 제어를 수행하세요. "
            "변경 전에는 반드시 `naver_get_campaigns_and_stats`를 호출하고, 결과는 마크다운 표로 간결히 보고하세요."
            f"{github_code_context}{live_sheet_data}"
        )
    else:
        dynamic_system_instruction = (
            base_instruction
            + "일반 업무/기술 문의입니다. 네이버 검색광고 API 도구를 호출하지 말고 질문에만 정확히 답변하세요."
            f"{github_code_context}{live_sheet_data}"
        )

    message_content = user_prompt
    if image is not None:
        if hasattr(image, "getvalue"):
            mime = getattr(image, "type", None) or "image/png"
            message_content = [
                user_prompt,
                types.Part.from_bytes(data=image.getvalue(), mime_type=mime),
            ]
        else:
            message_content = [user_prompt, image]

    config = types.GenerateContentConfig(
        system_instruction=dynamic_system_instruction,
        tools=tools_to_use,
        automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=False) if tools_to_use else None,
        temperature=0.1,
    )

    max_retries = 3
    wait_time = 2
    for attempt in range(max_retries):
        try:
            response = chat_session.send_message(message_content, config=config)
            st.session_state.gemini_turn_count = st.session_state.get("gemini_turn_count", 0) + 2
            return _extract_response_text(response)
        except Exception as e:
            error_str = str(e)
            if _is_retryable_error(error_str) and attempt < max_retries - 1:
                logger.info("Gemini 일시 오류, %s초 후 재시도 (%s/%s): %s", wait_time, attempt + 1, max_retries, error_str)
                time.sleep(wait_time)
                wait_time *= 2
                continue
            logger.error("Gemini 호출 실패: %s", error_str)
            return f"❌ [API 통신 중 에러 발생]: {error_str}"
    return "❌ [API 통신 중 에러 발생]: 재시도 횟수를 초과했습니다."


def analyze_order_data(api_key: str, user_prompt: str, image=None) -> str:
    """하위 호환용 이름 (app.py, pages/naver_ads.py에서 호출). 신규 코드는 ask_architect 사용 권장."""
    return ask_architect(api_key, user_prompt, image=image)


def _build_helper_context(existing_code: str, target_file_path: str = None) -> str:
    helpers_text = []
    for helper in SHARED_HELPER_FILES:
        if helper == target_file_path:
            continue
        module_name = helper.rsplit(".", 1)[0]
        if re.search(rf"^\s*(from\s+{module_name}\s+import|import\s+{module_name}\b)", existing_code, flags=re.MULTILINE):
            try:
                content = _fetch_repo_file(helper, max_chars=4000)
                helpers_text.append(f"--- [참고 모듈: {helper}] ---\n{content}")
            except Exception as e:
                logger.warning("참고 모듈 로드 실패 (%s): %s", helper, e)
    return "\n\n".join(helpers_text)


_CODE_FENCE_RE = re.compile(r"```[ \t]*(?:python|py|python3)?[ \t]*\n(.*?)```", re.DOTALL | re.IGNORECASE)


def _strip_code_fences(text: str) -> str:
    """모델 응답에서 순수 코드만 추출. 코드 블록 앞뒤 설명 문장이 섞여도 처리합니다."""
    text = (text or "").strip()
    blocks = _CODE_FENCE_RE.findall(text)
    if blocks:
        return max(blocks, key=len).strip()
    if text.startswith("```"):
        text = text.split("\n", 1)[1] if "\n" in text else ""
    if text.endswith("```"):
        text = text[:-3]
    return text.strip()


def _validate_python(code: str, filename: str):
    """문법 오류가 없으면 None, 있으면 오류 메시지 반환"""
    try:
        compile(code, filename or "<string>", "exec")
        return None
    except SyntaxError as se:
        return f"{se.msg} (line {se.lineno}): {(se.text or '').strip()}"


def _quote_markdown(text: str) -> str:
    return "\n".join(f"> {line}" for line in (text or "").splitlines()) or "> (내용 없음)"


def _generate_code(client, prompt: str, target_label: str, check_syntax: bool) -> tuple:
    """코드 생성 + 문법 검증 + 자가 수정 루프. (성공 여부, 코드 또는 오류 메시지, 마지막 코드) 반환"""
    current_prompt = prompt
    new_code = ""
    last_error = ""
    for attempt in range(1, MAX_CODEGEN_ATTEMPTS + 1):
        response = client.models.generate_content(
            model=CODING_MODEL_ID,
            contents=current_prompt,
            config=types.GenerateContentConfig(temperature=0.1),
        )
        if _finish_reason_name(response) == "MAX_TOKENS":
            return False, "AI 응답이 출력 길이 제한으로 잘렸습니다. 작업 범위를 줄이거나 파일을 나눠 요청해주세요.", ""

        try:
            raw = response.text or ""
        except Exception:
            raw = ""
        new_code = _strip_code_fences(raw)
        if not new_code:
            last_error = "AI가 빈 코드를 반환했습니다."
            continue

        if not check_syntax:
            return True, new_code, new_code

        syntax_error = _validate_python(new_code, target_label)
        if syntax_error is None:
            return True, new_code, new_code

        last_error = f"문법 오류: {syntax_error}"
        logger.warning("생성 코드 문법 오류 (시도 %s/%s): %s", attempt, MAX_CODEGEN_ATTEMPTS, syntax_error)
        current_prompt = (
            f"{prompt}\n\n"
            f"[이전 출력의 문법 오류]\n{syntax_error}\n"
            "위 오류를 수정한 **순수 파이썬 전체 코드만** 다시 출력하세요. (설명 및 마크다운 코드 블록 제외)"
        )

    return False, f"AI 생성 코드 검증 실패로 PR 생성 중단 ({MAX_CODEGEN_ATTEMPTS}회 시도): {last_error}", new_code


def generate_and_create_pr(api_key: str, github_token: str, task_description: str, target_file_path: str = None):
    new_branch = None
    repo = None
    try:
        if not (task_description or "").strip():
            return False, "작업 지시서가 비어 있습니다.", ""

        resolved_api_key = _resolve_api_key(api_key)
        resolved_gh_token = (github_token.strip() if isinstance(github_token, str) else "") or _get_secret("GITHUB_TOKEN")
        _, branch_name = _repo_settings()

        client = genai.Client(api_key=resolved_api_key)
        repo = _get_repo(resolved_gh_token)

        existing_code = ""
        is_update = False
        file_sha = None

        if target_file_path:
            target_file_path = _normalize_repo_path(target_file_path)
            if not target_file_path:
                return False, "대상 파일 경로가 올바르지 않습니다.", ""
            try:
                f_content = repo.get_contents(target_file_path, ref=branch_name)
                existing_code = f_content.decoded_content.decode("utf-8")
                file_sha = f_content.sha
                is_update = True
            except Exception as e:
                return False, f"대상 파일('{target_file_path}')을 '{branch_name}' 브랜치에서 찾지 못했습니다: {e}", ""

        helper_context = _build_helper_context(existing_code, target_file_path)
        helper_section = f"\n\n[연동 모듈 참고 (수정 금지)]:\n{helper_context}\n" if helper_context else ""

        if is_update:
            prompt = (
                f"기존 파일({target_file_path})의 전체 코드입니다:\n{existing_code}\n"
                f"{helper_section}\n"
                f"작업 지시사항:\n> {task_description}\n\n"
                "기존 기능과 호출 규격(함수명·인자·import되는 이름)을 유지하며, 지시와 무관한 코드는 생략하거나 삭제하지 마세요. "
                "수정된 **순수 파이썬 전체 코드만** 출력하세요. (설명 및 마크다운 코드 블록 제외)"
            )
        else:
            prompt = (
                f"작업 지시사항:\n> {task_description}\n\n"
                "Streamlit 기반의 완성도 높은 파이썬 코드를 작성하세요. (`st.set_page_config()`는 try/except 처리) "
                "마크다운 코드 블록 없이 **순수 파이썬 코드만** 출력하세요."
            )

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        final_path = target_file_path if target_file_path else f"pages/optimized_task_{timestamp}.py"
        check_syntax = final_path.endswith(".py")

        ok, result, new_code = _generate_code(client, prompt, final_path, check_syntax)
        if not ok:
            return False, result, new_code

        if is_update and new_code.strip() == existing_code.strip():
            return False, "AI가 기존 코드와 동일한 결과를 반환해 PR을 생성하지 않았습니다. 지시사항을 더 구체적으로 작성해주세요.", new_code

        if not new_code.endswith("\n"):
            new_code += "\n"

        # 기존 로직 누락 의심 경고 (대용량 파일 재생성 시 일부 코드가 빠지는 경우 대비)
        shrink_warning = ""
        if is_update:
            old_lines = len(existing_code.splitlines())
            new_lines = len(new_code.splitlines())
            if old_lines >= 50 and new_lines < old_lines * 0.6:
                shrink_warning = (
                    f"\n- ⚠️ **검토 필요:** 코드 줄 수가 {old_lines} → {new_lines}줄로 크게 줄었습니다. "
                    "기존 로직 누락 여부를 확인하세요."
                )

        new_branch = f"feature/ai-architect-{timestamp}"
        base_ref = repo.get_git_ref(f"heads/{branch_name}")
        repo.create_git_ref(ref=f"refs/heads/{new_branch}", sha=base_ref.object.sha)

        if is_update:
            commit_msg = f"🤖 AI System Architect: {final_path} 코드 개선"
            repo.update_file(final_path, commit_msg, new_code, file_sha, branch=new_branch)
        else:
            commit_msg = f"🤖 AI System Architect: 신규 모듈 생성 ({final_path})"
            repo.create_file(final_path, commit_msg, new_code, branch=new_branch)

        pr_title = f"🤖 [AI Architect PR] {final_path} 고도화 요청 - {timestamp}"
        quoted_task = _quote_markdown(task_description)
        if len(quoted_task) > MAX_PR_BODY_CHARS:
            quoted_task = quoted_task[:MAX_PR_BODY_CHARS] + "\n> ... (지시사항이 길어 일부 생략)"
        pr_body = (
            f"### 📝 작업 지시사항\n{quoted_task}\n\n"
            f"- **대상 파일:** `{final_path}` ({'기존 파일 수정' if is_update else '신규 파일 생성'})\n"
            f"- **사용 모델:** `{CODING_MODEL_ID}`\n"
            f"- **문법 검증:** {'Python `compile()` 통과 완료' if check_syntax else '해당 없음 (비 Python 파일)'}"
            f"{shrink_warning}"
        )

        pr = repo.create_pull(title=pr_title, body=pr_body, head=new_branch, base=branch_name)
        new_branch = None  # PR 생성 성공 → 브랜치 정리 대상 아님

        return True, pr.html_url, new_code

    except Exception as e:
        logger.exception("PR 생성 실패")
        return False, str(e), ""
    finally:
        # 브랜치 생성 후 커밋/PR 단계에서 실패하면 고아 브랜치를 정리
        if new_branch and repo is not None:
            try:
                repo.get_git_ref(f"heads/{new_branch}").delete()
            except Exception as ce:
                logger.warning("실패한 PR 브랜치 정리 실패 (%s): %s", new_branch, ce)
