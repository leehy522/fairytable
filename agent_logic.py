import os
import sys
import json
import time
import hmac
import base64
import hashlib
import datetime
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed
from google import genai
from google.genai import types

MODEL_ID = "gemini-3.5-flash-lite"
NAVER_AD_BASE_URL = "[https://api.searchad.naver.com](https://api.searchad.naver.com)"


def _get_env_first(keys: tuple) -> str:
    for k in keys:
        val = os.environ.get(k, "").strip()
        if val:
            return val
    raise ValueError(f"환경변수 누락: GitHub Secrets에 다음 키 중 하나가 필요합니다 -> {keys}")


def _naver_ad_headers(method: str, uri: str) -> dict:
    customer_id = _get_env_first(("NAVER_AD_CUSTOMER_ID", "CUSTOMER_ID", "NAVER_CUSTOMER_ID"))
    access_license = _get_env_first(("NAVER_AD_ACCESS_LICENSE", "NAVER_AD_API_KEY", "API_LICENSE", "ACCESS_LICENSE"))
    secret_key = _get_env_first(("NAVER_AD_SECRET_KEY", "SECRET_KEY", "NAVER_SECRET_KEY"))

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
    return {
        "campaignId": cid,
        "name": camp.get("name"),
        "type": camp.get("campaignTp"),
        "state": "일시중지(OFF)" if camp.get("userLock", False) else f"운영중({camp.get('status')})",
        "dailyBudget": camp.get("dailyBudget", 0),
        "period": period_str,
        "impressions": imp,
        "clicks": clk,
        "cost_KRW": cost,
        "conversions": conv_cnt,
        "conversionSales_KRW": conv_amt,
        "ROAS_percent": roas,
    }


def naver_get_campaigns_and_stats(days: int = 7) -> str:
    """네이버 검색광고 전체 캠페인 목록과 최근 N일간 성과를 병렬 고속 조회합니다."""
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
    """특정 캠페인의 하위 광고그룹 목록과 기본 입찰가, ON/OFF 상태를 조회합니다."""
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
    """특정 캠페인의 운영 상태(ON/OFF) 또는 일예산(원)을 분리 PUT 요청으로 수정합니다."""
    try:
        current = _naver_ad_request("GET", f"/ncc/campaigns/{campaign_id}")
        base_payload = {
            "nccCampaignId": campaign_id,
            "name": current.get("name"),
            "campaignTp": current.get("campaignTp"),
            "deliveryMethod": current.get("deliveryMethod", "STANDARD"),
            "usePeriod": current.get("usePeriod", False),
            "userLock": current.get("userLock", False),
            "dailyBudget": current.get("dailyBudget", 0),
            "useDailyBudget": current.get("useDailyBudget", True),
        }

        updated = current

        if daily_budget is not None:
            budget_int = int(daily_budget)
            if budget_int < 0 or budget_int > 500000:
                return "안전 제한 초과: 일예산은 0원 ~ 500,000원 사이로만 설정할 수 있습니다."

            budget_payload = dict(base_payload)
            budget_payload["dailyBudget"] = budget_int
            budget_payload["useDailyBudget"] = budget_int > 0

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/campaigns/{campaign_id}",
                params={"fields": "dailyBudget"},
                body=budget_payload
            )
            base_payload["dailyBudget"] = updated.get("dailyBudget", budget_int)
            base_payload["useDailyBudget"] = updated.get("useDailyBudget", budget_int > 0)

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
            return "변경할 항목이 지정되지 않았습니다."

        state_str = "일시중지(OFF)" if updated.get("userLock") else "운영중(ON)"
        return (
            f"캠페인 수정 완료: [{updated.get('name')}] | "
            f"상태: {state_str} | 일예산: {updated.get('dailyBudget'):,}원"
        )
    except Exception as e:
        return f"캠페인 수정 실패 ({campaign_id}): {e}"


def naver_update_adgroup_bid_and_status(
    adgroup_id: str,
    bid_amt: int = None,
    pause: bool = None
) -> str:
    """특정 광고그룹의 기본 입찰가(원) 또는 운영 상태(ON/OFF)를 분리 PUT 요청으로 수정합니다."""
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
            return "변경할 항목이 지정되지 않았습니다."

        state_str = "일시중지(OFF)" if updated.get("userLock") else "운영중(ON)"
        return (
            f"광고그룹 수정 완료: [{updated.get('name')}] | "
            f"상태: {state_str} | 기본 입찰가: {updated.get('bidAmt'):,}원"
        )
    except Exception as e:
        return f"광고그룹 수정 실패 ({adgroup_id}): {e}"


def run_weekly_optimization():
    gemini_api_key = _get_env_first(("GEMINI_API_KEY",))
    client = genai.Client(api_key=gemini_api_key)

    system_instruction = (
        "당신은 요정비닐(Fairy Dream Co., Ltd.) 및 페어리테이블의 네이버 검색광고 자동 최적화 에이전트입니다. "
        "매주 월요일 아침 무인 정기 점검을 수행합니다.\n"
        "[필수 실행 규칙]:\n"
        "1. 먼저 `naver_get_campaigns_and_stats(days=7)`를 호출하여 지난 7일간 전체 캠페인 성과를 조회하세요.\n"
        "2. 애드부스트(ADVoost) 등 자동화 캠페인이 운영 중이고 ROAS가 300% 미만이라면 `naver_update_campaign_status_and_budget`으로 일시중지(pause=True) 처리하세요.\n"
        "3. `01_비닐봉투_스스` 등 운영 중인 캠페인의 ROAS가 800% 이상이고 최근 7일 평균 일 소진액이 현재 일예산의 70% 이상이라면, "
        "일예산을 기존 대비 +20% (최대 100,000원 한도, 만원 단위 반올림) 보수적으로 상향하세요.\n"
        "4. 운영 중인 캠페인의 하위 광고그룹을 `naver_get_adgroups_by_campaign`으로 확인하여, 비정상적으로 과다 책정된 입찰가나 70원 미만 항목이 있는지 점검하세요.\n"
        "5. 모든 조회 및 수정 실행 완료 후, 변경 전/후 수치와 주간 성과 요약을 마크다운 표로 보고하세요."
    )

    tools = [
        naver_get_campaigns_and_stats,
        naver_get_adgroups_by_campaign,
        naver_update_campaign_status_and_budget,
        naver_update_adgroup_bid_and_status,
    ]

    user_prompt = (
        f"[{datetime.date.today().isoformat()} 주간 정기 점검] "
        "지난 7일간의 네이버 검색광고 운영 현황을 조회하고, 최적화 규칙에 따라 필요한 캠페인·광고그룹 수정을 실행한 뒤 최종 리포트를 작성해줘."
    )

    response = client.models.generate_content(
        model=MODEL_ID,
        contents=user_prompt,
        config=types.GenerateContentConfig(
            system_instruction=system_instruction,
            tools=tools,
            automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=False),
            temperature=0.1,
        )
    )

    report_text = response.text or "응답 본문이 비어 있습니다."
    print("=" * 60)
    print(report_text)
    print("=" * 60)

    summary_path = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary_path:
        with open(summary_path, "a", encoding="utf-8") as f:
            f.write(f"## 📊 주간 네이버 검색광고 자동 점검 리포트 ({datetime.date.today().isoformat()})\n\n")
            f.write(report_text + "\n")


if __name__ == "__main__":
    try:
        run_weekly_optimization()
    except Exception as err:
        print(f"❌ 주간 광고 자동 최적화 실패: {err}", file=sys.stderr)
        sys.exit(1)
