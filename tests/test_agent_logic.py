"""agent_logic.py 순수 헬퍼 함수 단위 테스트.

외부 의존성(streamlit, google-genai, PyGithub, gspread 등)이 설치되지 않은
CI 환경에서도 실행되도록 최소 스텁 모듈을 주입한 뒤 import 합니다.
"""

import importlib
import sys
import types
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent


def _install_stubs():
    def stub(name, **attrs):
        if name in sys.modules:
            return sys.modules[name]
        mod = types.ModuleType(name)
        for k, v in attrs.items():
            setattr(mod, k, v)
        sys.modules[name] = mod
        return mod

    class _Secrets(dict):
        pass

    def _cache_data(*args, **kwargs):
        if args and callable(args[0]):
            return args[0]
        return lambda f: f

    try:
        import streamlit  # noqa: F401
    except ImportError:
        stub("streamlit", secrets=_Secrets(), session_state={}, cache_data=_cache_data)

    try:
        import pandas  # noqa: F401
    except ImportError:
        stub("pandas", DataFrame=object)

    try:
        from google import genai  # noqa: F401
        from google.genai import types as _t  # noqa: F401
    except ImportError:
        google = stub("google")
        genai_mod = stub("google.genai", Client=object)
        genai_types = stub("google.genai.types")
        genai_mod.types = genai_types
        google.genai = genai_mod
        oauth2 = stub("google.oauth2")
        sa = stub("google.oauth2.service_account", Credentials=object)
        oauth2.service_account = sa
        google.oauth2 = oauth2

    for name, attrs in (("github", {"Github": object}), ("gspread", {"authorize": None})):
        try:
            importlib.import_module(name)
        except ImportError:
            stub(name, **attrs)

    try:
        importlib.import_module("naver_ads_client")
    except Exception:
        stub(
            "naver_ads_client",
            NAVER_AD_TOOLS=[],
            naver_get_campaigns_and_stats=None,
            naver_get_adgroups_by_campaign=None,
            naver_update_campaign_status_and_budget=None,
            naver_update_adgroup_bid_and_status=None,
        )


@pytest.fixture(scope="module")
def al():
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    _install_stubs()
    return importlib.import_module("agent_logic")


def test_ascii_keyword_uses_word_boundary(al):
    assert al._contains_keyword("PR 올려줘", "PR")
    assert al._contains_keyword("이 pr로 진행", "PR")
    assert not al._contains_keyword("pages/production_order.py 확인", "PR")
    assert not al._contains_keyword("price 확인", "PR")
    assert not al._contains_keyword("guide 문서", "UI")
    assert al._contains_keyword("광고비 줄여줘", "광고")


def test_target_file_prefix_does_not_force_dev_mode(al):
    # 타겟 파일 경로에 'pr'이 포함되어도 순수 개발 질문으로 오분류되면 안 됨
    use_tools, is_dev = al._classify_request("[타겟 파일 목록: pages/product_status.py]\n\n광고 캠페인 성과 조회해줘")
    assert use_tools is True
    assert is_dev is False

    use_tools, is_dev = al._classify_request("광고 페이지 코드에 버그가 있어")
    assert use_tools is False
    assert is_dev is True


def test_select_relevant_files_no_false_pr_match(al):
    files = ["app.py", "agent_logic.py", "pages/production_order.py", "pages/naver_ads.py", "naver_ads_client.py"]
    selected = al._select_relevant_files("[타겟 파일 목록: pages/production_order.py]\n\n작업지시서 수정", files)
    assert selected == ["pages/production_order.py"]
    # stem 'naver_ads'가 'naver_ads_client'에 부분 매칭되지 않아야 함
    assert al._select_relevant_files("naver_ads_client.py 점검", files) == ["naver_ads_client.py"]


def test_normalize_repo_path_keeps_dot_directories(al):
    assert al._normalize_repo_path("./pages/a.py") == "pages/a.py"
    assert al._normalize_repo_path(".github/workflows/x.yml") == ".github/workflows/x.yml"
    assert al._normalize_repo_path("  /app.py ") == "app.py"


def test_strip_code_fences(al):
    assert al._strip_code_fences("```python\nx = 1\n```") == "x = 1"
    assert al._strip_code_fences("설명입니다.\n```py\ny = 2\n```\n끝") == "y = 2"
    assert al._strip_code_fences("z = 3") == "z = 3"


def test_validate_python(al):
    assert al._validate_python("a = 1\n", "a.py") is None
    err = al._validate_python("def f(:\n  pass\n", "a.py")
    assert err and "line" in err


def test_retryable_errors(al):
    assert al._is_retryable_error("503 UNAVAILABLE")
    assert al._is_retryable_error("429 RESOURCE_EXHAUSTED")
    assert not al._is_retryable_error("400 INVALID_ARGUMENT")


def test_quote_markdown_quotes_every_line(al):
    assert al._quote_markdown("a\nb") == "> a\n> b"


# ------------------------------------------------------------------------------
# PR 생성 엔진: 자가 수정 루프 / 실패 시 브랜치 정리 (네트워크 없이 가짜 객체로 검증)
# ------------------------------------------------------------------------------
class _FakeResponse:
    def __init__(self, text, finish="STOP"):
        self.text = text
        self.candidates = [types.SimpleNamespace(finish_reason=types.SimpleNamespace(name=finish))]


class _FakeClient:
    def __init__(self, outputs):
        self._outputs = list(outputs)
        self.prompts = []
        self.models = self

    def generate_content(self, model, contents, config=None):
        self.prompts.append(contents)
        return self._outputs.pop(0)


class _FakeRef:
    def __init__(self, repo, name):
        self.repo, self.name = repo, name
        self.object = types.SimpleNamespace(sha="base-sha")

    def delete(self):
        self.repo.deleted.append(self.name)


class _FakeRepo:
    def __init__(self, existing="x = 1\n", fail_pr=False):
        self.existing, self.fail_pr = existing, fail_pr
        self.created, self.deleted, self.updated = [], [], []

    def get_contents(self, path, ref=None):
        return types.SimpleNamespace(decoded_content=self.existing.encode(), sha="file-sha")

    def get_git_ref(self, name):
        return _FakeRef(self, name)

    def create_git_ref(self, ref, sha):
        self.created.append(ref)

    def update_file(self, path, msg, content, sha, branch):
        self.updated.append((path, content, branch))

    def create_file(self, path, msg, content, branch):
        self.updated.append((path, content, branch))

    def create_pull(self, title, body, head, base):
        if self.fail_pr:
            raise RuntimeError("PR API error")
        return types.SimpleNamespace(html_url="https://example/pr/1")


@pytest.fixture
def patched(al, monkeypatch):
    monkeypatch.setattr(al, "types", types.SimpleNamespace(GenerateContentConfig=lambda **k: k))
    monkeypatch.setattr(al, "_resolve_api_key", lambda k=None: "key")
    monkeypatch.setattr(al, "_build_helper_context", lambda *a, **k: "")
    monkeypatch.setattr(al, "_repo_settings", lambda: ("o/r", "develop"))

    def setup(client, repo):
        monkeypatch.setattr(al, "genai", types.SimpleNamespace(Client=lambda api_key: client))
        monkeypatch.setattr(al, "_get_repo", lambda token=None: repo)

    return setup


def test_self_healing_retries_on_syntax_error(al, patched):
    client = _FakeClient([_FakeResponse("def f(:\n  pass"), _FakeResponse("```python\nx = 2\n```")])
    repo = _FakeRepo()
    patched(client, repo)
    ok, url, code = al.generate_and_create_pr("k", "t", "x를 2로", target_file_path="./app.py")
    assert ok, url
    assert code == "x = 2\n"
    assert "이전 출력의 문법 오류" in client.prompts[1]
    assert repo.updated[0][0] == "app.py"


def test_truncated_response_aborts_before_branch(al, patched):
    repo = _FakeRepo()
    patched(_FakeClient([_FakeResponse("x = 2", finish="MAX_TOKENS")]), repo)
    ok, msg, _ = al.generate_and_create_pr("k", "t", "작업", target_file_path="app.py")
    assert not ok and "잘렸습니다" in msg
    assert repo.created == []


def test_unchanged_code_aborts(al, patched):
    repo = _FakeRepo(existing="x = 1\n")
    patched(_FakeClient([_FakeResponse("x = 1")]), repo)
    ok, msg, _ = al.generate_and_create_pr("k", "t", "작업", target_file_path="app.py")
    assert not ok and "동일" in msg
    assert repo.created == []


def test_branch_cleaned_up_when_pr_fails(al, patched):
    repo = _FakeRepo(fail_pr=True)
    patched(_FakeClient([_FakeResponse("x = 3")]), repo)
    ok, msg, _ = al.generate_and_create_pr("k", "t", "작업", target_file_path="app.py")
    assert not ok and "PR API error" in msg
    assert len(repo.created) == 1
    assert repo.deleted and repo.deleted[0].startswith("heads/feature/ai-architect-")
