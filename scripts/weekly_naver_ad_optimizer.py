import os
import sys
import datetime
from google import genai
from google.genai import types

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from naver_ads_client import NAVER_AD_TOOLS

MODEL_ID = "gemini-3.5-flash-lite"


def _get_gemini_api_key() -> str:
    val = os.environ.get("GEMINI_API_KEY", "").strip()
    if not val:
        raise ValueError("환경변수 누락: GitHub Secrets에 GEMINI_API_KEY가 필요합니다.")
    return val


def run_weekly_optimization():
    client = genai.Client(api_key=_get_gemini_api_key())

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

    user_prompt = (
        f"[{datetime.date.today().isoformat()} 주간 정기 점검] "
        "지난 7일간의 네이버 검색광고 운영 현황을 조회하고, 최적화 규칙에 따라 필요한 캠페인·광고그룹 수정을 실행한 뒤 최종 리포트를 작성해줘."
    )

    response = client.models.generate_content(
        model=MODEL_ID,
        contents=user_prompt,
        config=types.GenerateContentConfig(
            system_instruction=system_instruction,
            tools=NAVER_AD_TOOLS,
            automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=False),
            temperature=0.1,
        ),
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
