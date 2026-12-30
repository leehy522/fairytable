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
| `app.py` | 페이지 설정, 로그인 체크, 사이드바 메뉴(`MENU_MAP`), 동적 라우팅(`load_page()`), 홈·AI 시스템 아키텍트 화면 |
| `auth.py` | 로그인 UI + 세션 관리만 담당 (`check_password()`) |
| `pages/*.py` | 각 메뉴는 **독립 실행형 Streamlit 스크립트**로, 별도의 `render()` 함수 없이 파일 최상위 코드가 곧 화면을 그림 |
| `agent_logic.py` / `naver_ads_client.py` / `sheet_data.py` | AI 아키텍트, 네이버 광고 API, 구글 시트 로딩 등 공통 로직 |

### 페이지 로딩 방식

- 사이드바에서 메뉴를 선택하면 `app.py`의 `load_page()`가 `MENU_MAP`에 적힌 **파일 이름 문자열**로 `pages/<파일명>` 경로를 만들고, `importlib.util.spec_from_file_location()` → `exec_module()`로 해당 파일을 통째로 실행합니다.
- 따라서 `pages/__init__.py`나 import 등록 과정은 필요 없습니다.
- 페이지 파일은 단독 실행도 고려해 최상단에서 `st.set_page_config()`를 `try/except`로 감싸 호출하고(`app.py`에서 이미 호출된 경우 예외 무시), `check_password()`로 인증을 한 번 더 확인합니다.

## 🛠️ 메뉴 추가 방법

1. `pages/` 아래 새 파일 생성 (예: `pages/new_menu.py`)
2. 파일 최상위에 화면 코드를 작성 (아래 템플릿 참고, `render()` 함수 불필요)
3. `app.py`의 `MENU_MAP`에 `"메뉴 이름": "파일명.py"` 항목 추가
4. (선택) AI 시스템 아키텍트에서 수정 대상으로 고를 수 있도록 `app.py`의 `target_files_options`, `editable_files` 목록에도 `"pages/new_menu.py"` 추가

```python
# pages/new_menu.py 템플릿
import streamlit as st
from auth import check_password

try:
    st.set_page_config(page_title="새 메뉴", page_icon="🆕", layout="wide")
except Exception:
    pass

if not check_password():
    st.stop()

st.title("🆕 새 메뉴")
# ... 화면 코드 ...
```

```python
# app.py MENU_MAP 예시 (값은 모듈이 아니라 pages/ 기준 파일 이름 문자열)
MENU_MAP = {
    ...
    "🆕 새 메뉴": "new_menu.py",
}
```

> 💡 파일 이름은 그대로 경로로 쓰이므로 공백이 있어도 동작하지만(예: `market index.py`), 새 파일은 `snake_case`로 만드는 것을 권장합니다.

## ⚙️ 주요 변경 사항 (v기존 → 분리 버전)

- **단일 파일 → 모듈 분리**: 900줄 단일 파일을 7개 파일로 분리
- **중복 함수 제거**: `load_google_sheet_data` 중복 정의 제거
- **auth 분리**: 로그인 로직을 `auth.py`로 독립
- **내부 헬퍼 은닉**: `_`prefix로 모듈 내부 함수와 공개 API 구분
- **밀크런 PPT 리팩토링**: `_extract_pdf_data`, `_build_pptx` 함수로 분리하여 테스트 가능하게 구성
