"""載せた先（Streamlit Cloud・Cloud Run）では、パスワードが無ければ画面を開かない（2026-12-23 検査役の指摘）。
app.py を import すると画面が動くので、on_cloud だけを取り出して試す。"""
import ast
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _on_cloud():
    src = open(os.path.join(ROOT, "app.py"), encoding="utf-8").read()
    fn = next(n for n in ast.parse(src).body if isinstance(n, ast.FunctionDef) and n.name == "on_cloud")
    ns = {"os": os}
    exec(compile(ast.Module(body=[fn], type_ignores=[]), "app.py", "exec"), ns)
    return ns["on_cloud"]


def test_cloud_run_is_cloud_even_without_flag():
    assert _on_cloud()({"K_SERVICE": "client-c-36kyotei-take-demo"}, "/app") is True


def test_streamlit_cloud_and_flag():
    f = _on_cloud()
    assert f({}, "/mount/src/repo") is True
    assert f({"KYOTEI_PRODUCTION": "1"}, "/app") is True


def test_local_dev_is_not_cloud():
    assert _on_cloud()({}, "/home/dev/repo") is False


def test_password_gate_uses_on_cloud():
    src = open(os.path.join(ROOT, "app.py"), encoding="utf-8").read()
    body = src.split("def check_password", 1)[1].split("\ndef ", 1)[0]
    assert "if on_cloud():" in body


def test_dockerfile_marks_production():
    df = open(os.path.join(ROOT, "tools", "demo_cloudrun", "Dockerfile"), encoding="utf-8").read()
    assert "KYOTEI_PRODUCTION=1" in df
