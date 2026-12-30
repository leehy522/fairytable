# 요정비닐 스마트 시스템

## 📁 프로젝트 구조

```
fairytable/
│
├── app.py                      ← 진입점 (로그인 체크, 사이드바 메뉴, 라우팅, AI 시스템 아키텍트)
├── auth.py                     ← 로그인 인증 모듈
├── agent_logic.py              ← Gemini 기반 AI 아키텍트 / GitHub PR 생성 로직
├── naver_ads_client.py         ← 네이버 검색광고 API 클라이언트 및 도구 정의
├── sheet_data.py               ← 구글 스프레드시트 공통 로더 (서비스 계정)
├── requirements.txt            ← 패키지 목록
│
├── pages/                      ← 메뉴별 페이지 모듈
│   ├── product_status.py       ← 🏷️ 상품 실시간 현황
│   ├── production_order.py     ← 📋 생산 작업 지시서
│   ├── invoice.py              ← 📦 택배 송장 변환
│   ├── milkrun_ppt.py          ← 🚚 밀크런 PPT 변환
│   ├── 밀크런_양식.pptx         ← 밀크런 PPT 변환용 템플릿
│   ├── cost_simulator.py       ← 🏭 원가 시뮬레이터
│   ├── margin_calc.py          ← 🛡️ 마진 정밀 시뮬레이터
│   ├── openmarket_calc.py      ← 🛍️ 오픈마켓 수익 분석
│   ├── market index.py         ← 📈 시장 지표 분석 (파일명에 공백 포함)
│   ├── narajangte.py           ← 🏛️ 나라장터 입찰
│   └── naver_ads.py            ← 📢 네이버 검색광고 관리
│
├── scripts/
│   └── weekly_naver_ad_optimizer.py  ← 주간 네이버 검색광고 자동 최적화 스크립트
│
├── tests/
│   └── smoke_test.py           ← 스모크 테스트 (pytest)
│
├── .github/workflows/          ← GitHub Actions
│   ├── claude.yml              ← Claude Code 연동
│   ├── gemini-dispatch.yml     ← Gemini CLI 디스패치
│   ├── gemini-pr-review.yml    ← Gemini 자동 PR 리뷰
│   ├── weekly_code_check.yml   ← 주간 코드 점검 (ruff + pytest)
│   └── weekly_naver_ad.yml     ← 주간 네이버 광고 최적화 실행
│
└── .devcontainer/
    └── devcontainer.json       ← 개발 컨테이너 설정 (Python 3.11)
```

## ▶️ 실행 방법

```bash
# 패키지 설치
pip install -r requirements.txt

# 앱 실행
streamlit run app.py
```

## 🔑 설계 원칙

| 파일 | 역할 |
|------|------|
| `app.py` | 페이지 설정, 로그인 체크, 사이드바 메뉴, 라우팅 + 🤖 AI 시스템 아키텍트 화면 |
| `auth.py` | 로그인 UI + 세션 관리만 담당 |
| `agent_logic.py` / `naver_ads_client.py` / `sheet_data.py` | AI·외부 API·구글 시트 연동 로직 (페이지에서 import해서 사용) |
| `pages/*.py` | 각 메뉴는 독립 실행 스크립트. `app.py`의 `load_page()`가 파일을 통째로 실행하므로 `render()` 같은 진입 함수를 따로 노출하지 않음 |

### 페이지 로딩 방식

- `MENU_MAP`의 값은 모듈이 아니라 **`pages/` 기준 파일 이름 문자열**입니다 (`None`은 홈, `"ai_architect"`는 `app.py` 내부 화면).
- 메뉴를 선택하면 `load_page(file_name)`이 `importlib.util.spec_from_file_location`으로 `pages/<file_name>`을 불러와 실행합니다. 그래서 파일명에 공백이 있어도(`market index.py`) 동작합니다.
- 각 페이지는 보통 아래처럼 파일 끝에서 화면 함수를 직접 호출합니다.

```python
import streamlit as st
from auth import check_password

try:
    st.set_page_config(page_title="새 메뉴", page_icon="🆕", layout="wide")
except Exception:
    pass  # app.py에서 이미 호출했으면 무시

def show_new_menu():
    st.title("🆕 새 메뉴")
    ...

if check_password():
    show_new_menu()
```

## 🛠️ 메뉴 추가 방법

1. `pages/` 아래 새 파일 생성 (예: `pages/new_menu.py`) — 위 예시처럼 파일을 실행하면 화면이 그려지도록 작성
2. `app.py`의 `MENU_MAP`에 `"메뉴 이름": "파일 이름"` 항목 추가
3. (선택) AI 시스템 아키텍트가 이 파일을 수정할 수 있게 하려면 `app.py`의 `target_files_options`와 `editable_files` 목록에 `"pages/new_menu.py"` 추가

```python
# app.py MENU_MAP 예시
MENU_MAP = {
    ...
    "🆕 새 메뉴": "new_menu.py",
}
```

> `pages/__init__.py`는 없고 필요하지도 않습니다. 따로 import를 등록하지 않아도 됩니다.

## ⚙️ 주요 변경 사항 (v기존 → 분리 버전)

- **단일 파일 → 모듈 분리**: 900줄 단일 파일을 7개 파일로 분리
- **중복 함수 제거**: `load_google_sheet_data` 중복 정의 제거
- **auth 분리**: 로그인 로직을 `auth.py`로 독립
- **내부 헬퍼 은닉**: `_`prefix로 모듈 내부 함수와 공개 API 구분
- **밀크런 PPT 리팩토링**: `_extract_pdf_data`, `_build_pptx` 함수로 분리하여 테스트 가능하게 구성
