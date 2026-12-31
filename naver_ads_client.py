import os
import json
import time
import hmac
import base64
import hashlib
import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests

NAVER_AD_BASE_URL = "https://api.searchad.naver.com"


def _get_config_value(keys: tuple) -> str:
    """GitHub Actions 환경변수(os.environ) 또는 Streamlit Secrets(st.secrets)에서 키를 조회"""
    for k in keys:
        env_val = os.environ.get(k, "")
        if env_val and str(env_val).strip():
            return str(env_val).strip()

    try:
        import streamlit as st
        for k in keys:
            sec_val = st.secrets.get(k, "")
            if sec_val and str(sec_val).strip():
                return str(sec_val).strip()
    except Exception:
        pass

    raise ValueError(f"네이버 검색광고 설정 누락: 다음 키 중 하나가 필요합니다 -> {keys}")


def _naver_ad_headers(method: str, uri: str) -> dict:
    """네이버 검색광고 API 인증용 HMAC-SHA256 서명 헤더 생성"""
    customer_id = _get_config_value(("NAVER_AD_CUSTOMER_ID", "CUSTOMER_ID", "NAVER_CUSTOMER_ID"))
    access_license = _get_config_value(("NAVER_AD_ACCESS_LICENSE", "NAVER_AD_API_KEY", "API_LICENSE", "ACCESS_LICENSE"))
    secret_key = _get_config_value(("NAVER_AD_SECRET_KEY", "SECRET_KEY", "NAVER_SECRET_KEY"))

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
        timeout=8,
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
        "timeRange": time_range,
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


def fetch_campaign_stats(days: int = 7) -> list:
    """캠페인별 성과를 구조화된 list[dict]로 반환 (오류 시 예외 발생). 자동 최적화 스크립트에서 사용."""
    campaigns = _naver_ad_request("GET", "/ncc/campaigns")
    if not campaigns:
        return []

    end_dt = datetime.date.today() - datetime.timedelta(days=1)
    start_dt = end_dt - datetime.timedelta(days=max(1, days) - 1)
    time_range = json.dumps({
        "since": start_dt.strftime("%Y-%m-%d"),
        "until": end_dt.strftime("%Y-%m-%d"),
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
    return results


def naver_get_campaigns_and_stats(days: int = 7) -> str:
    """
    네이버 검색광고의 전체 캠페인 목록과 최근 N일간 핵심 성과(노출수, 클릭수, 광고비, 전환매출, ROAS)를 병렬로 고속 조회합니다.
    Args:
        days: 조회할 최근 일수 (기본값 7일, 어제 하루는 1)
    """
    try:
        results = fetch_campaign_stats(days)
        if not results:
            return "등록된 네이버 검색광고 캠페인이 없습니다."
        return json.dumps(results, ensure_ascii=False)
    except Exception as e:
        return f"네이버 검색광고 캠페인/성과 조회 실패: {e}"


def fetch_adgroups(campaign_id: str) -> list:
    """캠페인 하위 광고그룹 원본 목록 반환 (오류 시 예외 발생)."""
    return _naver_ad_request("GET", "/ncc/adgroups", params={"nccCampaignId": campaign_id}) or []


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
                "bidAmt": ag.get("bidAmt", 0),
            }
            for ag in adgroups
        ]
        return json.dumps(ag_list, ensure_ascii=False)
    except Exception as e:
        return f"광고그룹 조회 실패 ({campaign_id}): {e}"


def naver_update_campaign_status_and_budget(
    campaign_id: str,
    pause: bool = None,
    daily_budget: int = None,
) -> str:
    """
    특정 네이버 검색광고 캠페인의 운영 상태(ON/OFF) 또는 일예산(원)을 수정합니다.
    네이버 PUT API 규격에 맞춰 예산은 fields=budget, 상태는 fields=userLock으로 분리 호출합니다.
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
                params={"fields": "dailyBudget,useDailyBudget"},
                body=budget_payload,
            )
            applied_budget = updated.get("budget", updated.get("dailyBudget", budget_int))
            base_payload["budget"] = applied_budget
            base_payload["dailyBudget"] = applied_budget
            base_payload["useDailyBudget"] = updated.get("useDailyBudget", budget_int > 0)

        if pause is not None:
            lock_payload = dict(base_payload)
            lock_payload["userLock"] = bool(pause)

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/campaigns/{campaign_id}",
                params={"fields": "userLock"},
                body=lock_payload,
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
    pause: bool = None,
) -> str:
    """
    특정 광고그룹의 기본 입찰가(원) 또는 운영 상태(ON/OFF)를 수정합니다.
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
                body=bid_payload,
            )
            base_payload["bidAmt"] = updated.get("bidAmt", bid_int)

        if pause is not None:
            lock_payload = dict(base_payload)
            lock_payload["userLock"] = bool(pause)

            updated = _naver_ad_request(
                "PUT",
                f"/ncc/adgroups/{adgroup_id}",
                params={"fields": "userLock"},
                body=lock_payload,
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


NAVER_AD_TOOLS = [
    naver_get_campaigns_and_stats,
    naver_get_adgroups_by_campaign,
    naver_update_campaign_status_and_budget,
    naver_update_adgroup_bid_and_status,
]
