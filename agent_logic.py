from google import genai
from google.genai import types
from google.oauth2.service_account import Credentials
from github import Github
import gspread
import streamlit as st
import time
import datetime
import pandas as pd

from naver_ads_client import (
    NAVER_AD_TOOLS,
    naver_get_campaigns_and_stats,
    naver_get_adgroups_by_campaign,
    naver_update_campaign_status_and_budget,
    naver_update_adgroup_bid_and_status,
)


def _get_model_id(secret_key: str, default_model: str) -> str:
    try:
        val = str(st.secrets.get(secret_key, "")).strip()
        return val if val else default_model
    except Exception:
        return default_model


# 비용 절감: 일반 채팅은 lite, 실제 PR 코드 작성에만 상위 모델 사용
CHAT_MODEL_ID = _get_model_id("GEMINI_CHAT_MODEL", "gemini-3.5-flash-lite")
CODING_MODEL_ID = _get_model_id("GEMINI_CODING_MODEL", "gemini-3.8-flash")
MAX_CHAT_MESSAGES = 12  # 6턴 초과 시 입력 토큰 누적 방지를 위해 세션 자동 초기화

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


def _get_secret(key: str) -> str:
    val = st.secrets.get(key, "")
    if not val:
        raise ValueError(f"보안 설정 누락: st.secrets에 '{key}'가 등록되지 않았습니다.")
    return str(val).strip()


def _resolve_api_key(api_key: str = None) -> str:
    candidate = api_key.strip() if isinstance(api_key, str) else ""
    if not candidate:
        candidate = str(st.secrets.get("GEMINI_API_KEY", "")).strip()

    if not candidate:
        raise ValueError("GEMINI_API_KEY가 입력되지 않았으며 st.secrets에도 없습니다.")
    if not candidate.isascii():
        raise ValueError("API 키에 한글 또는 비ASCII 문자가 포함되어 있습니다. 호출 인자 순서 또는 Secrets 값을 확인해주세요.")
    return candidate


# ==============================================================================
# Google Sheets & GitHub 경량 컨텍스트 로더
# ==============================================================================
def _needs_sheet_data(user_prompt: str) -> bool:
    prompt_lower = user_prompt.lower()
    return any(kw in prompt_lower for kw in SHEET_TRIGGER_KEYWORDS)


@st.cache_data(ttl=600, show_spinner=False)
def get_sheet_data(user_prompt: str = "", max_rows_per_tab: int = 15, max_tabs: int = 2) -> str:
    """질문과 관련된 시트 탭만 소량으로 로드해 토큰 소모를 최소화"""
    try:
        gs_conf = dict(st.secrets["connections"]["gsheets"])
        sheet_url = gs_conf.pop("spreadsheet")
        configured_ws = gs_conf.pop("worksheet", None)

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets.readonly",
            "https://www.googleapis.com/auth/drive.readonly",
        ]
        creds = Credentials.from_service_account_info(gs_conf, scopes=scopes)
        gc = gspread.authorize(creds)

        sh = gc.open_by_url(sheet_url)
        available_titles = [ws.title for ws in sh.worksheets()]

        tabs_to_read = []
        for tab in TARGET_SHEET_TABS:
            if tab in available_titles and tab in user_prompt:
                tabs_to_read.append(tab)
        if not tabs_to_read and configured_ws and configured_ws in available_titles:
            tabs_to_read.append(configured_ws)
        if not tabs_to_read:
            for tab in ("상품목록", "월별납품가"):
                if tab in available_titles:
                    tabs_to_read.append(tab)
        if not tabs_to_read and available_titles:
            tabs_to_read.append(available_titles[0])

        tabs_to_read = tabs_to_read[:max_tabs]
        sections = [f"[시트 탭 목록]: {', '.join(available_titles)}"]

        for tab_name in tabs_to_read:
            try:
                ws = sh.worksheet(tab_name)
                values = ws.get_all_values()
                if not values:
                    continue
                header = values[0]
                rows = values[1 : max_rows_per_tab + 1]
                df = pd.DataFrame(rows, columns=header)
                total_rows = max(len(values) - 1, 0)
                note = f" (상위 {len(rows)}/{total_rows}행)" if total_rows > len(rows) else f" (전체 {total_rows}행)"
                sections.append(f"### 탭: {tab_name}{note}\n{df.to_string(index=False)}")
            except Exception as te:
                sections.append(f"### 탭: {tab_name} (로드 실패: {te})")

        return "\n\n".join(sections)

    except Exception as e:
        return f"시트 데이터 로드 실패: {e}"


@st.cache_data(ttl=600, show_spinner=False)
def _list_repo_files() -> list:
    gh_token = _get_secret("GITHUB_TOKEN")
    repo_name = st.secrets.get("GITHUB_REPO", "leehy522/fairytable")
    branch_name = st.secrets.get("GITHUB_BRANCH", "develop")

    g = Github(gh_token)
    repo = g.get_repo(repo_name)
    contents = repo.get_contents("", ref=branch_name)
    file_list = []
    for c in contents:
        if c.type == "dir":
            sub_contents = repo.get_contents(c.path, ref=branch_name)
            file_list.extend([sc.path for sc in sub_contents])
        else:
            file_list.append(c.path)
    return file_list


@st.cache_data(ttl=600, show_spinner=False)
def _fetch_repo_file(file_path: str, max_chars: int = 8000) -> str:
    gh_token = _get_secret("GITHUB_TOKEN")
    repo_name = st.secrets.get("GITHUB_REPO", "leehy522/fairytable")
    branch_name = st.secrets.get("GITHUB_BRANCH", "develop")

    g = Github(gh_token)
    repo = g.get_repo(repo_name)
    f_content = repo.get_contents(file_path, ref=branch_name)
    decoded = f_content.decoded_content.decode("utf-8")
    if len(decoded) > max_chars:
        return decoded[:max_chars] + f"\n... (생략: 총 {len(decoded)}자)"
    return decoded


def _select_relevant_files(user_prompt: str, file_list: list, max_files: int = 2) -> list:
    selected = []
    prompt_lower = user_prompt.lower()

    for path in file_list:
        basename = path.split("/")[-1].lower()
        stem = basename.rsplit(".", 1)[0]
        if path.lower() in prompt_lower or (len(stem) >= 3 and stem in prompt_lower):
            if path not in selected:
                selected.append(path)

    for keyword, paths in KEYWORD_FILE_MAP.items():
        if keyword.lower() in prompt_lower:
            for p in paths:
                if p in file_list and p not in selected:
                    selected.append(p)

    return selected[:max_files]


def get_github_context(user_prompt: str = "", target_files: tuple = None, include_files: bool = True) -> str:
    """저장소 구조와 꼭 필요한 핵심 파일 최대 2개만 경량 로드"""
    try:
        branch_name = st.secrets.get("GITHUB_BRANCH", "develop")
        file_list = _list_repo_files()
        context = f"\n\n[깃허브({branch_name}) 파일 목록]: {file_list}"

        if not include_files:
            return context

        if target_files:
            chosen_files = [f for f in target_files if f in file_list][:2]
        else:
            chosen_files = _select_relevant_files(user_prompt, file_list, max_files=2)

        if not chosen_files:
            return context

        context += f"\n[로드된 파일]: {chosen_files}"
        for file_name in chosen_files:
            try:
                content = _fetch_repo_file(file_name, max_chars=8000)
                context += f"\n\n--- [{file_name}] ---\n{content}"
            except Exception:
                pass
        return context
    except Exception as e:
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
            st.session_state.init_error = str(e)
            return None

    return st.session_state.get("gemini_chat_session")


def analyze_order_data(api_key: str, user_prompt: str, image=None) -> str:
    if st.session_state.get("init_error"):
        err = st.session_state.init_error
        st.session_state.init_error = None
        return f"❌ [초기화 실패 에러]: {err}"

    chat_session = get_chat_session(api_key)
    if not chat_session:
        err = st.session_state.get("init_error", "API 키 또는 Secrets 설정을 확인해주세요.")
        st.session_state.init_error = None
        return f"❌ 제미나이 API 연결 실패: {err}"

    ad_action_keywords = ["광고", "캠페인", "ROAS", "입찰가", "예산", "검색광고", "ADVoost"]
    dev_keywords = ["오류", "버그", "에러", "코드", "수정", "파일", "PR", "커밋", "깃허브", "사이드바", "UI"]
    is_ad_related = any(kw.lower() in user_prompt.lower() for kw in ad_action_keywords)
    is_pure_dev_question = any(kw.lower() in user_prompt.lower() for kw in dev_keywords) and not any(
        kw in user_prompt for kw in ["조회", "중지", "변경", "올려", "줄여", "성과"]
    )
    tools_to_use = NAVER_AD_TOOLS if (is_ad_related and not is_pure_dev_question) else None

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
        "로드된 코드와 데이터만 근거로 간결하고 실행 가능하게 답변하세요.\n"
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

    max_retries = 3
    wait_time = 2

    for attempt in range(max_retries):
        try:
            response = chat_session.send_message(
                message_content,
                config=types.GenerateContentConfig(
                    system_instruction=dynamic_system_instruction,
                    tools=tools_to_use,
                    automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=False) if tools_to_use else None,
                    temperature=0.1,
                ),
            )
            st.session_state.gemini_turn_count = st.session_state.get("gemini_turn_count", 0) + 2
            return response.text
        except Exception as e:
            error_str = str(e)
            if ("503" in error_str or "UNAVAILABLE" in error_str) and attempt < max_retries - 1:
                time.sleep(wait_time)
                wait_time *= 2
                continue
            return f"❌ [API 통신 중 에러 발생]: {error_str}"


def _build_helper_context(existing_code: str, target_file_path: str = None) -> str:
    helpers_text = []
    for helper in SHARED_HELPER_FILES:
        if helper == target_file_path:
            continue
        module_name = helper.rsplit(".", 1)[0]
        if f"import {module_name}" in existing_code or f"from {module_name}" in existing_code:
            try:
                content = _fetch_repo_file(helper, max_chars=4000)
                helpers_text.append(f"--- [참고 모듈: {helper}] ---\n{content}")
            except Exception:
                pass
    return "\n\n".join(helpers_text)


def generate_and_create_pr(api_key: str, github_token: str, task_description: str, target_file_path: str = None):
    try:
        resolved_api_key = _resolve_api_key(api_key)
        resolved_gh_token = (github_token.strip() if isinstance(github_token, str) and github_token.strip() else "") or _get_secret("GITHUB_TOKEN")
        repo_name = st.secrets.get("GITHUB_REPO", "leehy522/fairytable")
        branch_name = st.secrets.get("GITHUB_BRANCH", "develop")

        client = genai.Client(api_key=resolved_api_key)
        g = Github(resolved_gh_token)
        repo = g.get_repo(repo_name)

        existing_code = ""
        is_update = False
        file_sha = None

        if target_file_path:
            target_file_path = target_file_path.strip().lstrip("./")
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
                "기존 기능과 호출 규격을 유지하며 수정된 **순수 파이썬 전체 코드만** 출력하세요. (마크다운 코드 블록 제외)"
            )
        else:
            prompt = (
                f"작업 지시사항:\n> {task_description}\n\n"
                "Streamlit 기반의 완성도 높은 파이썬 코드를 작성하세요. (`st.set_page_config()`는 try/except 처리) "
                "마크다운 코드 블록 없이 **순수 파이썬 코드만** 출력하세요."
            )

        response = client.models.generate_content(
            model=CODING_MODEL_ID,
            contents=prompt,
            config=types.GenerateContentConfig(temperature=0.1),
        )
        new_code = response.text.strip()
        if new_code.startswith("```python"):
            new_code = new_code[9:]
        elif new_code.startswith("```"):
            new_code = new_code[3:]
        if new_code.endswith("```"):
            new_code = new_code[:-3]
        new_code = new_code.strip()

        try:
            compile(new_code, "<string>", "exec")
        except SyntaxError as se:
            return False, f"AI 생성 코드 문법 오류로 PR 생성 중단: {se}", new_code

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        new_branch = f"feature/ai-architect-{timestamp}"

        base_ref = repo.get_git_ref(f"heads/{branch_name}")
        repo.create_git_ref(ref=f"refs/heads/{new_branch}", sha=base_ref.object.sha)

        if is_update and target_file_path:
            commit_msg = f"🤖 AI System Architect: {target_file_path} 코드 개선"
            repo.update_file(target_file_path, commit_msg, new_code, file_sha, branch=new_branch)
            final_path = target_file_path
        else:
            final_path = target_file_path if target_file_path else f"pages/optimized_task_{timestamp}.py"
            commit_msg = f"🤖 AI System Architect: 신규 모듈 생성 ({final_path})"
            repo.create_file(final_path, commit_msg, new_code, branch=new_branch)

        pr_title = f"🤖 [AI Architect PR] {final_path} 고도화 요청 - {timestamp}"
        pr_body = (
            f"### 📝 작업 지시사항\n> {task_description}\n\n"
            f"- **대상 파일:** `{final_path}` ({'기존 파일 수정' if is_update else '신규 파일 생성'})\n"
            f"- **사용 모델:** `{CODING_MODEL_ID}`\n"
            f"- **문법 검증:** Python `compile()` 통과 완료"
        )

        pr = repo.create_pull(title=pr_title, body=pr_body, head=new_branch, base=branch_name)

        return True, pr.html_url, new_code

    except Exception as e:
        return False, str(e), ""
