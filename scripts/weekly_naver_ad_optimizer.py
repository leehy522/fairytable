"""매주 월요일 09:00(KST) 네이버 검색광고 자동 최적화 (목표 ROAS 800%).

LLM 호출 없이 규칙 기반으로 일예산/광고그룹 기본 입찰가를 조정하고,
실제 API 호출 결과를 로그와 GitHub Step Summary에 기록한다.

환경변수:
  DRY_RUN=1            실제 수정 없이 계획만 출력
  TARGET_ROAS          목표 ROAS(%) 기본 800
"""
import os
import sys
import datetime

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import naver_ads_client as nc

TARGET_ROAS = float(os.environ.get("TARGET_ROAS", "800"))
PAUSE_ROAS = 300.0          # ADVoost 등 자동화 캠페인 중지 기준
DAYS = 7
BUDGET_UP, BUDGET_DOWN = 1.2, 0.8
BUDGET_MIN, BUDGET_MAX = 10_000, 100_000
BID_UP, BID_DOWN = 1.1, 0.9
BID_MIN, BID_MAX = 70, 5_000   # 자동 조정 입찰가 범위(API 안전 한도 50,000보다 보수적)
UTIL_THRESHOLD = 0.7
MIN_COST_FOR_JUDGE = 10_000    # 7일 광고비가 이 미만이면 표본 부족으로 판단 보류
DRY_RUN = os.environ.get("DRY_RUN", "").strip().lower() in ("1", "true", "yes")


def _round(v: float, unit: int) -> int:
    return int(round(v / unit) * unit)


def _is_automated(camp: dict) -> bool:
    text = f"{camp.get('name', '')} {camp.get('type', '')}".lower()
    return "advoost" in text or "애드부스트" in text


def decide_campaign(camp: dict, days: int = DAYS) -> dict:
    """캠페인 단위 결정. action: pause / budget_up / budget_down / hold"""
    roas, cost = camp["ROAS_percent"], camp["cost_KRW"]
    budget = int(camp.get("dailyBudget") or 0)
    avg_cost = cost / days
    if camp["state"].startswith("일시중지"):
        return {"action": "hold", "reason": "이미 일시중지"}
    if cost < MIN_COST_FOR_JUDGE:
        return {"action": "hold", "reason": f"표본 부족(7일 광고비 {cost:,}원)"}
    if _is_automated(camp) and roas < PAUSE_ROAS:
        return {"action": "pause", "reason": f"자동화 캠페인 ROAS {roas}% < {PAUSE_ROAS:.0f}%"}
    if budget <= 0:
        return {"action": "hold", "reason": "일예산 무제한(자동 조정 제외)"}
    if roas >= TARGET_ROAS and avg_cost >= budget * UTIL_THRESHOLD:
        new = min(BUDGET_MAX, _round(budget * BUDGET_UP, 1000))
        if new > budget:
            return {"action": "budget_up", "new_budget": new,
                    "reason": f"ROAS {roas}% ≥ {TARGET_ROAS:.0f}%, 소진율 {avg_cost / budget:.0%}"}
        return {"action": "hold", "reason": "일예산 상한 도달"}
    if roas < TARGET_ROAS:
        new = max(BUDGET_MIN, _round(budget * BUDGET_DOWN, 1000))
        if new < budget:
            return {"action": "budget_down", "new_budget": new,
                    "reason": f"ROAS {roas}% < 목표 {TARGET_ROAS:.0f}%"}
        return {"action": "hold", "reason": "일예산 하한 도달"}
    return {"action": "hold", "reason": "목표 달성, 소진율 낮아 유지"}


def decide_bid(current_bid: int, direction: str) -> int | None:
    """direction: up / down. 변경 불필요하면 None"""
    if direction == "up":
        new = min(BID_MAX, _round(current_bid * BID_UP, 10))
    else:
        new = max(BID_MIN, _round(current_bid * BID_DOWN, 10))
    return new if new != current_bid else None


def run_weekly_optimization() -> str:
    lines = []
    failures = 0

    def log(msg: str):
        print(msg)
        lines.append(msg)

    stats = nc.fetch_campaign_stats(DAYS)
    log(f"- 모드: {'DRY-RUN(미반영)' if DRY_RUN else '실제 반영'} | 목표 ROAS {TARGET_ROAS:.0f}% | 캠페인 {len(stats)}개\n")
    log("| 캠페인 | 7일 광고비 | ROAS | 일예산 | 조치 | 결과 |")
    log("|---|---:|---:|---:|---|---|")

    adgroup_lines = []
    for camp in stats:
        d = decide_campaign(camp)
        result = "-"
        if d["action"] != "hold" and not DRY_RUN:
            if d["action"] == "pause":
                result = nc.naver_update_campaign_status_and_budget(camp["campaignId"], pause=True)
            else:
                result = nc.naver_update_campaign_status_and_budget(camp["campaignId"], daily_budget=d["new_budget"])
            if "실패" in result or "초과" in result:
                failures += 1
        elif d["action"] != "hold":
            result = "dry-run"
        label = d["action"] + (f" → {d['new_budget']:,}원" if "new_budget" in d else "")
        log(f"| {camp['name']} | {camp['cost_KRW']:,} | {camp['ROAS_percent']}% | {int(camp.get('dailyBudget') or 0):,} | {label} ({d['reason']}) | {result} |")

        # 광고그룹 기본 입찰가: 운영 중이고 표본이 충분한 캠페인만, 캠페인 ROAS 기준
        if camp["state"].startswith("일시중지") or d["action"] == "pause" or camp["cost_KRW"] < MIN_COST_FOR_JUDGE:
            continue
        direction = "down" if camp["ROAS_percent"] < TARGET_ROAS else (
            "up" if d["action"] == "budget_up" else None)
        if direction is None:
            continue
        try:
            groups = nc.fetch_adgroups(camp["campaignId"])
        except Exception as e:
            failures += 1
            adgroup_lines.append(f"| {camp['name']} | 광고그룹 조회 실패: {e} | | |")
            continue
        for ag in groups:
            if ag.get("userLock"):
                continue
            cur = int(ag.get("bidAmt") or 0)
            new = decide_bid(cur, direction) if cur >= BID_MIN else None
            if new is None:
                continue
            res = "dry-run" if DRY_RUN else nc.naver_update_adgroup_bid_and_status(ag["nccAdgroupId"], bid_amt=new)
            if "실패" in res or "초과" in res:
                failures += 1
            adgroup_lines.append(f"| {camp['name']} / {ag.get('name')} | {cur:,} → {new:,}원 | {direction} | {res} |")

    if adgroup_lines:
        log("\n**광고그룹 기본 입찰가 조정**\n")
        log("| 캠페인/광고그룹 | 입찰가 | 방향 | 결과 |")
        log("|---|---|---|---|")
        for l in adgroup_lines:
            log(l)
    else:
        log("\n광고그룹 입찰가 조정 대상 없음.")
    log("\n> 참고: 키워드별 개별 입찰가가 설정된 경우 광고그룹 기본 입찰가 변경은 해당 키워드에 적용되지 않습니다.")

    report = "\n".join(lines)
    summary_path = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary_path:
        with open(summary_path, "a", encoding="utf-8") as f:
            f.write(f"## 📊 주간 네이버 검색광고 자동 최적화 ({datetime.date.today().isoformat()})\n\n{report}\n")
    if failures:
        raise RuntimeError(f"API 수정 실패 {failures}건 — 위 로그 확인")
    return report


if __name__ == "__main__":
    try:
        run_weekly_optimization()
    except Exception as err:
        print(f"❌ 주간 광고 자동 최적화 실패: {err}", file=sys.stderr)
        sys.exit(1)
