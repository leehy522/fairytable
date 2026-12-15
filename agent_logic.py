from google import genai
from google.genai import types
from google.oauth2.service_account import Credentials
from github import Github
from concurrent.futures import ThreadPoolExecutor, as_completed
import gspread
import streamlit as st
import requests
import hashlib
import hmac
import base64
import json
import time
import datetime
import pandas as pd

MODEL_ID = "gemini-3.5-flash-lite"
NAVER_AD_BASE_URL = "https://api.searchad.naver.com"


def _get_secret(key: str) -> str:
    """st.secrets에서 필수 보안 키를 안전하게 로드"""
    val = st.secrets.get(key, "")
    if not val:
        raise ValueError(f"보안 설정 누락: st.secrets에 '{key}'가 등록되지 않았습니다.")
    return str(val).strip()


def _get_first_secret(keys: tuple) -> str:
    """여러 후보 키 이름 중 st.secrets에 등록된 첫 번째 값을 반환"""
    for k in keys:
        val = st.secrets.get(k, "")
        if val and str(val).strip():
            return str(val).strip()
    raise ValueError(f"보안 설정 누락: st.secrets에 다음 키 중 하나가 필요합니다 -> {keys}")


def _resolve_api_key(api_key: str = None) -> str:
    """UI 입력값 또는 st.secrets에서 유효한 영문/숫자 API 키를 추출"""
    candidate = api_key.strip() if isinstance(api_key, str) else ""
    if not candidate:
        candidate = str(st.secrets.get("GEMINI_API_KEY", "")).strip()

    if not candidate:
        raise ValueError("GEMINI_API_KEY가 입력되지 않았으며 st.secrets에도 없습니다.")
    if not candidate.isascii():
        raise ValueError("API 키에 한글 또는 비ASCII 문자가 포함되어 있습니다. 호출 인자 순서 또는 Secrets 값을 확인해주세요.")
    return candidate


# ==============================================================================
# 네이버 검색광고 API 연동 모듈 (병렬 경량화 및 분리 PUT 제어)
# ==============================================================================
def _naver_ad_headers(method: str, uri: str) -> dict:
    """네이버 검색광고 API 인증용 HMAC-SHA256 서명 헤더 생성"""
    customer_id = _get_first_secret(("NAVER_AD_CUSTOMER_ID", "CUSTOMER_ID", "NAVER_CUSTOMER_ID"))
    access_license = _get_first_secret(("NAVER_AD_ACCESS_LICENSE", "NAVER_AD_API_KEY", "API_LICENSE", "ACCESS_LICENSE"))
    secret_key = _get_first_secret(("NAVER_AD_SECRET_KEY", "SECRET_KEY", "NAVER_SECRET_KEY"))

    timestamp = str(int(time.time() * 1000))
    message = f"{timestamp}.{method}.{uri}"
    signature = hmac.new(
        secret_key.encode("utf-8"),
        message.encode("utf-8"),
        hashlib.sha256
    ).digest()
    encoded_sig = base64.b64encode(signature).decode("utf-8")

    return {
        "Content-Type": "application/json; charset=UTF-8",
        "X-Timestamp": timestamp,
        "X-API-KEY": access_license,
        "X-Customer": str(customer_id),
        "X-Signature": encoded_sig,
    }


def _naver_ad_request(method: str, uri: str, params: dict = None, body: dict = None):
    """네이버 검색광고 REST API 공통 호출 헬퍼"""
    url = f"{NAVER_AD_BASE_URL}{uri}"
    headers = _naver_ad_headers(method, uri)
    resp = requests.request(
        method=method,
        url=url,
        headers=headers,
        params=params,
        json=body,
        timeout=8
    )
    if not resp.ok:
        raise RuntimeError(f"네이버 광고 API 오류 ({resp.status_code}): {resp.text}")
    return resp.json() if resp.text else {}


def _fetch_single_campaign_stat(camp: dict, time_range: str, period_str: str) -> dict:
    """단일 캠페인의 통계를 조회하는 병렬 워커 함수"""
    cid = camp.get("nccCampaignId")
    stat_params = {
        "id": cid,
        "fields": '["impCnt","clkCnt","salesAmt","ccnt","convAmt"]',
        "timeRange": time_range
    }
    try:
        stat_res = _naver_ad_request("GET", "/stats", params=stat_params)
        data_list = stat_res.get("data", [])
        imp = sum(d.get("impCnt", 0) for d in data_list)
        clk = sum(d.get("clkCnt", 0) for d in data_list)
        cost = sum(d.get("salesAmt", 0) for d in data_list)
        conv_cnt = sum(d.get("ccnt", 0) for d in data_list)
        conv_amt = sum(d.get("convAmt", 0) for d in data_list)
    except Exception:
        imp = clk = cost = conv_cnt = conv_amt = 0

    roas = round((conv_amt / cost) * 100, 1) if cost > 0 else 0.0
    budget_val = camp.get("budget", camp.get("dailyBudget", 0))
    return {
        "campaignId": cid,
        "name": camp.get("name"),
        "type": camp.get("campaignTp"),
        "state": "일시중지(OFF)" if camp.get("userLock", False) else f"운영중({camp.get('status')})",
        "dailyBudget": budget_val,
        "period": period_str,
        "impressions": imp,
        "clicks": clk,
        "cost_KRW": cost,
        "conversions": conv_cnt,
        "conversionSales_KRW": conv_amt,
        "ROAS_percent": roas,
    }


def naver_get_campaigns_and_stats(days: int = 7) -> str:
    """
    네이버 검색광고의 전체 캠페인 목록과 최근 N일간 핵심 성과(노출수, 클릭수, 광고비, 전환매출, ROAS)를 병렬로 고속 조회합니다.
    Args:
        days: 조회할 최근 일수 (기본값 7일, 어제 하루는 1)
    """
    try:
        campaigns = _naver_ad_request("GET", "/ncc/campaigns")
        if not campaigns:
            return "등록된 네이버 검색광고 캠페인이 없습니다."

        end_dt = datetime.date.today() - datetime.timedelta(days=1)
        start_dt = end_dt - datetime.timedelta(days=max(1, days) - 1)
        time_range = json.dumps({
            "since": start_dt.strftime("%Y-%m-%d"),
            "until": end_dt.strftime("%Y-%m-%d")
        })
        period_str = f"{start_dt} ~ {end_dt}"

        results = []
        with ThreadPoolExecutor(max_workers=min(10, len(campaigns))) as executor:
            futures = [
                executor.submit(_fetch_single_campaign_stat, camp, time_range, period_str)
                for camp in campaigns
            ]
            for future in as_completed(futures):
                results.append(future.result())

        results.sort(key=lambda x: x["cost_KRW"], reverse=True)
        return json.dumps(results, ensure_ascii=False)
    except Exception as e:
        return f"네이버 검색광고 캠페인/성과 조회 실패: {e}"


def naver_get_adgroups_by_campaign(campaign_id: str) -> str:
    """
    특정 캠페인에 속한 하위 광고그룹 목록과 기본 입찰가, ON/OFF 상태를 조회합니다.
    Args:
        campaign_id: 조회할 캠페인 ID (예: 'cmp-a001-02-...')
    """
    try:
        adgroups = _naver_ad_request("GET", "/ncc/adgroups", params={"nccCampaignId": campaign_id})
        if not adgroups:
            return f"캠페인({campaign_id})에 등록된 광고그룹이 없습니다."

        ag_list = [
            {
                "adgroupId": ag.get("nccAdgroupId"),
                "name": ag.get("name"),
                "status": "일시중지(OFF)" if ag.get("userLock") else "운영중(ON)",
                "bidAmt": ag.get("bidAmt", 0)
            }
            for ag in adgroups
        ]
        return json.dumps(ag_list, ensure_ascii=False)
    except Exception as e:
        return f"광고그룹 조회 실패 ({campaign_id}): {e}"


def naver_update_campaign_status_and_budget(
    campaign_id: str,
    pause: bool = None,
    daily_budget: int = None
) -> str:
    """
    특정 네이버 검색광고 캠페인의 운영 상태(ON/OFF) 또는 일예산(원)을 수정합니다.
    네이버 PUT API 규격에 맞춰 예산은 fields=budget(본문 budget/dailyBudget), 상태는 fields=userLock으로 분리 호출합니다.
    Args:
        campaign_id: 캠페인 ID (예: 'cmp-a001-02-...')
        pause: True면 캠페인 일시중지(OFF), False면 운영 재개(ON), None이면 상태 유지
        daily_budget: 변경할 하루 예산(원 단위 정수, 0이면 무제한, 최대 500000원 안전 제한)
    """
    try:
        current = _naver_ad_request("GET", f"/ncc/campaigns/{campaign_id}")
        current_budget = current.get("budget", current.get("dailyBudget", 0))
        base_payload = {
            "nccCampaignId": campaign_id,
            "name": current.get("name"),
            "campaignTp": current.get("campaignTp"),
            "deliveryMethod": current.get("deliveryMethod", "STANDARD"),
            "usePeriod": current.get("usePeriod", False),
            "userLock": current.get("userLock", False),
            "budget": current_budget,
            "dailyBudget": current_budget,
            "useDailyBudget": current.get("useDailyBudget", True),
        }

        updated = current

        # 1. 일예산 변경 요청 (fields=budget)
        if daily_budget is not None:
            budget_int = int(daily_budget)
            if budget_int < 0 or budget_int > 500000:
                return "안전 제한 초과: 일예산은 0원(무제한) ~ 500,000원 사이로만 설정할 수 있습니다."

            budget_payload = dict(base_payload)
            budget_payload["budget"] = budget_int
            budget_payload["dailyBudget"] = budget_int
            budget_payload["useDailyBudget"] = budget_int > 0

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/campaigns/{campaign_id}",
                params={"fields": "budget"},
                body=budget_payload
            )
            applied_budget = updated.get("budget", updated.get("dailyBudget", budget_int))
            base_payload["budget"] = applied_budget
            base_payload["dailyBudget"] = applied_budget
            base_payload["useDailyBudget"] = updated.get("useDailyBudget", budget_int > 0)

        # 2. 운영 상태(ON/OFF) 변경 요청 (fields=userLock)
        if pause is not None:
            lock_payload = dict(base_payload)
            lock_payload["userLock"] = bool(pause)

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/campaigns/{campaign_id}",
                params={"fields": "userLock"},
                body=lock_payload
            )

        if daily_budget is None and pause is None:
            return "변경할 항목(pause 또는 daily_budget)이 지정되지 않았습니다."

        state_str = "일시중지(OFF)" if updated.get("userLock") else "운영중(ON)"
        final_budget = updated.get("budget", updated.get("dailyBudget", 0))
        return (
            f"캠페인 수정 완료: [{updated.get('name')}] | "
            f"상태: {state_str} | 일예산: {int(final_budget):,}원"
        )
    except Exception as e:
        return f"캠페인 수정 실패 ({campaign_id}): {e}"


def naver_update_adgroup_bid_and_status(
    adgroup_id: str,
    bid_amt: int = None,
    pause: bool = None
) -> str:
    """
    특정 광고그룹의 기본 입찰가(원) 또는 운영 상태(ON/OFF)를 수정합니다.
    (네이버 API 규격에 맞춰 bidAmt와 userLock을 각각 분리하여 PUT 요청)
    Args:
        adgroup_id: 광고그룹 ID (예: 'grp-a001-02-...')
        bid_amt: 변경할 기본 입찰가(원 단위, 10원 단위 권장, 70 ~ 50000원 안전 제한)
        pause: True면 광고그룹 일시중지(OFF), False면 운영 재개(ON), None이면 상태 유지
    """
    try:
        current = _naver_ad_request("GET", f"/ncc/adgroups/{adgroup_id}")
        base_payload = {
            "nccAdgroupId": adgroup_id,
            "nccCampaignId": current.get("nccCampaignId"),
            "name": current.get("name"),
            "bidAmt": current.get("bidAmt", 70),
            "userLock": current.get("userLock", False),
        }

        updated = current

        if bid_amt is not None:
            bid_int = int(bid_amt)
            if bid_int < 70 or bid_int > 50000:
                return "안전 제한 초과: 기본 입찰가는 70원 ~ 50,000원 사이로만 설정할 수 있습니다."

            bid_payload = dict(base_payload)
            bid_payload["bidAmt"] = bid_int

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/adgroups/{adgroup_id}",
                params={"fields": "bidAmt"},
                body=bid_payload
            )
            base_payload["bidAmt"] = updated.get("bidAmt", bid_int)

        if pause is not None:
            lock_payload = dict(base_payload)
            lock_payload["userLock"] = bool(pause)

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/adgroups/{adgroup_id}",
                params={"fields": "userLock"},
                body=lock_payload
            )

        if bid_amt is None and pause is None:
            return "변경할 항목(bid_amt 또는 pause)이 지정되지 않았습니다."

        state_str = "일시중지(OFF)" if updated.get("userLock") else "운영중(ON)"
        return (
            f"광고그룹 수정 완료: [{updated.get('name')}] | "
            f"상태: {state_str} | 기본 입찰가: {updated.get('bidAmt'):,}원"
        )
    except Exception as e:
        return f"광고그룹 수정 실패 ({adgroup_id}): {e}"


# ==============================================================================
# Google Sheets & GitHub 컨텍스트 로더
# ==============================================================================
@st.cache_data(ttl=300, show_spinner=False)
def get_sheet_data() -> str:
    """기존 [connections.gsheets] 설정을 그대로 사용하여 비공개 시트 로드"""
    try:
        gs_conf = dict(st.secrets["connections"]["gsheets"])
        sheet_url = gs_conf.pop("spreadsheet")
        worksheet_name = gs_conf.pop("worksheet", None)

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets.readonly",
            "https://www.googleapis.com/auth/drive.readonly",
        ]
        creds = Credentials.from_service_account_info(gs_conf, scopes=scopes)
        gc = gspread.authorize(creds)

        sh = gc.open_by_url(sheet_url)
        worksheet = sh.worksheet(worksheet_name) if worksheet_name else sh.get_worksheet(0)

        records = worksheet.get_all_records()
        df = pd.DataFrame(records)
        return df.to_string(index=False)

    except Exception as e:
        return f"시트 데이터 로드 실패: {e}"


@st.cache_data(ttl=300, show_spinner=False)
def get_github_context(target_files: tuple = ("app.py", "pages/invoice.py", "pages/cost_simulator.py")) -> str:
    """st.secrets의 GITHUB_TOKEN과 REPO 정보를 이용해 저장소 스캔"""
    try:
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

        context = f"\n\n[현재 깃허브({branch_name}) 저장소 전체 파일 구조]: {file_list}"

        for file_name in target_files:
            try:
                f_content = repo.get_contents(file_name, ref=branch_name)
                decoded_content = f_content.decoded_content.decode("utf-8")
                context += f"\n\n--- [깃허브 파일 내용: {file_name}] ---\n{decoded_content[:4000]}"
            except Exception:
                pass
        return context
    except Exception as e:
        return f"\n\n[깃허브 연동 참고]: 코드 스캔 중 예외 발생 ({e})"


# ==============================================================================
# Gemini 세션 및 메인 분석 / PR 생성 엔트리포인트
# ==============================================================================
def get_chat_session(api_key: str = None):
    """API 키 또는 MODEL_ID가 변경되면 세션을 새로 생성"""
    try:
        resolved_key = _resolve_api_key(api_key)
    except ValueError as ve:
        st.session_state.init_error = str(ve)
        return None

    need_refresh = (
        "gemini_client" not in st.session_state
        or st.session_state.get("current_api_key") != resolved_key
        or st.session_state.get("current_model_id") != MODEL_ID
    )

    if need_refresh:
        try:
            client = genai.Client(api_key=resolved_key)
            st.session_state.gemini_client = client
            st.session_state.current_api_key = resolved_key
            st.session_state.current_model_id = MODEL_ID

            chat = client.chats.create(model=MODEL_ID)
            st.session_state.gemini_chat_session = chat
        except Exception as e:
            st.session_state.init_error = str(e)
            return None

    return st.session_state.get("gemini_chat_session")


def analyze_order_data(api_key: str, user_prompt: str) -> str:
    """기존 app.py 호출 순서(api_key, user_prompt)와 호환 + 네이버 검색광고 고속 제어 지원"""
    if st.session_state.get("init_error"):
        err = st.session_state.init_error
        st.session_state.init_error = None
        return f"❌ [초기화 실패 에러]: {err}"

    chat_session = get_chat_session(api_key)
    if not chat_session:
        err = st.session_state.get("init_error", "API 키 또는 Secrets 설정을 확인해주세요.")
        st.session_state.init_error = None
        return f"❌ 제미나이 API 연결 실패: {err}"

    github_code_context = get_github_context()
    live_sheet_data = get_sheet_data()

    dynamic_system_instruction = (
        "당신은 요정비닐(Fairy Dream Co., Ltd.) 및 페어리테이블의 스마트 팩토리 ERP AI 에이전트입니다. "
        "등록된 네이버 검색광고 API 도구를 직접 실행하여 캠페인 성과를 조회하고 상태(ON/OFF)·일예산·입찰가를 제어할 수 있습니다.\n"
        "[필수 응답 규칙]:\n"
        "1. 도구를 실행하기 전에 '조회해 오겠습니다', '잠시만 기다려 주세요' 같은 예고 멘트나 새 코드 작성을 절대 먼저 출력하지 말고 즉시 도구를 호출하세요.\n"
        "2. 광고 상태를 변경하기 전 반드시 `naver_get_campaigns_and_stats`를 먼저 호출해 실제 캠페인 ID와 성과를 확인하세요.\n"
        "3. 애드부스트(ADVoost) 등 ROAS가 300% 미만인 비효율 캠페인은 일시중지(pause=True) 또는 예산 축소를 우선 검토하고, "
        "ROAS가 1,000% 이상인 고효율 캠페인은 예산 집중 또는 입찰가 상향을 제안·실행하세요.\n"
        "4. 조회 또는 수정 실행이 완료되면 결과를 마크다운 표로 간결하게 보고하세요.\n"
        f"{github_code_context}\n\n"
        f"--- [구글 스프레드시트 실시간 상품 데이터] ---\n"
        f"{live_sheet_data}"
    )

    naver_ad_tools = [
        naver_get_campaigns_and_stats,
        naver_get_adgroups_by_campaign,
        naver_update_campaign_status_and_budget,
        naver_update_adgroup_bid_and_status,
    ]

    max_retries = 3
    wait_time = 2

    for attempt in range(max_retries):
        try:
            response = chat_session.send_message(
                user_prompt,
                config=types.GenerateContentConfig(
                    system_instruction=dynamic_system_instruction,
                    tools=naver_ad_tools,
                    automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=False),
                    temperature=0.1,
                )
            )
            return response.text
        except Exception as e:
            error_str = str(e)
            if ("503" in error_str or "UNAVAILABLE" in error_str) and attempt < max_retries - 1:
                time.sleep(wait_time)
                wait_time *= 2
                continue
            else:
                return f"❌ [API 통신 중 에러 발생]: {error_str}"


def generate_and_create_pr(api_key: str, github_token: str, task_description: str, target_file_path: str = None):
    """기존 app.py 호출 순서(api_key, github_token, task_description, target_file_path)와 호환되는 PR 생성 함수"""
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
            try:
                f_content = repo.get_contents(target_file_path, ref=branch_name)
                existing_code = f_content.decoded_content.decode("utf-8")
                file_sha = f_content.sha
                is_update = True
            except Exception:
                is_update = False

        if is_update:
            prompt = (
                f"기존 파일({target_file_path})의 전체 코드입니다:\n{existing_code}\n\n"
                f"요정비닐 ERP 시스템 고도화 작업 지시사항:\n> {task_description}\n\n"
                "위 요구사항을 반영하여 기존 기능을 유지하면서 수정된 **전체 파이썬 코드**를 작성해주세요. "
                "마크다운 코드 블록(```python 등)이나 부연 설명을 제외하고, **순수 파이썬 코드만** 출력하세요."
            )
        else:
            prompt = (
                f"요정비닐 ERP 시스템 고도화 작업 지시사항:\n> {task_description}\n\n"
                "위 요구사항을 해결하기 위한 Streamlit 기반의 완성도 높은 파이썬 코드를 작성해주세요. "
                "마크다운 코드 블록(```python 등)이나 부연 설명을 제외하고, **순수 파이썬 코드만** 출력하세요."
            )

        response = client.models.generate_content(
            model=MODEL_ID,
            contents=prompt,
            config=types.GenerateContentConfig(temperature=0.1)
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
            return False, f"AI가 생성한 코드에 문법 오류가 감지되어 PR 생성을 중단했습니다: {se}", new_code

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
            f"- **문법 검증:** Python `compile()` 통과 완료"
        )

        pr = repo.create_pull(title=pr_title, body=pr_body, head=new_branch, base=branch_name)

        return True, pr.html_url, new_code

    except Exception as e:
        return False, str(e), ""
