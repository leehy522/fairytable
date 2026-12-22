import ast
from pathlib import Path
import pytest
import yaml

ROOT = Path(__file__).resolve().parent.parent


def _parse_file(path: Path) -> ast.AST:
    return ast.parse(path.read_text(encoding="utf-8"), filename=str(path))


def _get_func_signatures(path: Path) -> dict[str, dict]:
    """파일 최상위 함수 정의와 허용 인자(위치/키워드)를 추출"""
    tree = _parse_file(path)
    sigs = {}
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            args = [a.arg for a in node.args.posonlyargs + node.args.args]
            kwonly = [a.arg for a in node.args.kwonlyargs]
            sigs[node.name] = {
                "args": args,
                "kwonly": kwonly,
                "has_vararg": node.args.vararg is not None,
                "has_kwarg": node.args.kwarg is not None,
            }
    return sigs


def test_workflow_yaml_valid():
    """모든 GitHub Actions YAML 파일 문법 검증"""
    workflows_dir = ROOT / ".github" / "workflows"
    if not workflows_dir.exists():
        pytest.skip(".github/workflows 폴더 없음")

    yaml_files = list(workflows_dir.glob("*.yml")) + list(workflows_dir.glob("*.yaml"))
    assert yaml_files, "워크플로우 YAML 파일이 없습니다."
    for yf in yaml_files:
        data = yaml.safe_load(yf.read_text(encoding="utf-8"))
        assert isinstance(data, dict), f"{yf.name}: YAML 최상위 구조가 올바르지 않습니다."


def test_app_calls_match_agent_logic_signatures():
    """app.py가 호출하는 agent_logic 함수 인자가 실제 정의와 맞는지 검증"""
    app_path = ROOT / "app.py"
    agent_path = ROOT / "agent_logic.py"
    if not app_path.exists() or not agent_path.exists():
        pytest.skip("app.py 또는 agent_logic.py 없음")

    sigs = _get_func_signatures(agent_path)
    tree = _parse_file(app_path)
    targets = {"analyze_order_data", "generate_and_create_pr"}
    errors = []

    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in targets:
            name = node.func.id
            if name not in sigs:
                errors.append(f"app.py:{node.lineno} - agent_logic.py에 '{name}' 함수가 없습니다.")
                continue
            sig = sigs[name]
            allowed_kw = set(sig["args"]) | set(sig["kwonly"])
            if not sig["has_kwarg"]:
                for kw in node.keywords:
                    if kw.arg is not None and kw.arg not in allowed_kw:
                        errors.append(
                            f"app.py:{node.lineno} - {name}()에 허용되지 않는 인자 '{kw.arg}' 전달됨 "
                            f"(허용: {sorted(allowed_kw)})"
                        )
            if not sig["has_vararg"] and len(node.args) > len(sig["args"]):
                errors.append(
                    f"app.py:{node.lineno} - {name}() 위치 인자 개수 초과 "
                    f"(전달: {len(node.args)}, 최대: {len(sig['args'])})"
                )

    assert not errors, "\n".join(errors)


def test_local_imports_exist():
    """로컬 모듈 import가 실제 저장소 파일로 존재하는지 검증"""
    known_local = {"auth", "agent_logic", "sheet_data", "naver_ads_client"}
    py_files = (
        list(ROOT.glob("*.py"))
        + list((ROOT / "pages").glob("*.py"))
        + list((ROOT / "scripts").glob("*.py"))
    )
    errors = []

    for py_file in py_files:
        tree = _parse_file(py_file)
        for node in ast.walk(tree):
            if isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                top = node.module.split(".")[0]
                if top in known_local and not (ROOT / f"{top}.py").exists():
                    errors.append(f"{py_file.name}:{node.lineno} - 로컬 모듈 '{top}.py' 없음")
            elif isinstance(node, ast.Import):
                for alias in node.names:
                    top = alias.name.split(".")[0]
                    if top in known_local and not (ROOT / f"{top}.py").exists():
                        errors.append(f"{py_file.name}:{node.lineno} - 로컬 모듈 '{top}.py' 없음")

    assert not errors, "\n".join(errors)


def test_no_duplicate_test_page():
    """중복 파일 pages/test.py 재유입 방지"""
    assert not (ROOT / "pages" / "test.py").exists(), "pages/test.py 중복 파일이 존재합니다."


def test_xlsxwriter_in_requirements():
    """margin_calc.py가 사용하는 xlsxwriter 의존성 누락 방지"""
    req_path = ROOT / "requirements.txt"
    assert req_path.exists(), "requirements.txt 파일이 없습니다."
    lines = [
        line.strip().lower()
        for line in req_path.read_text(encoding="utf-8").splitlines()
        if line.strip() and not line.strip().startswith("#")
    ]
    assert any(
        line == "xlsxwriter" or line.startswith(("xlsxwriter=", "xlsxwriter>", "xlsxwriter<", "xlsxwriter~"))
        for line in lines
    ), "requirements.txt에 xlsxwriter가 누락되었거나 주석 처리되어 있습니다."
