import json

import pytest

from kami_excel.cli import main
from kami_excel import xai


def test_cli_end_to_end(tmp_path, capsys):
    assert main(["demo", "--out", str(tmp_path)]) == 0
    demo = tmp_path / "kami_demo.xlsx"
    assert main(["diagnose", str(demo)]) == 0
    out = capsys.readouterr().out
    assert "L1-12" in out and "根拠" in out
    assert main(["diagnose", str(demo), "--json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["issues"] and all("rule" in i for i in data["issues"])
    assert main(["fix", str(demo), "-o", str(tmp_path / "f")]) == 0
    assert (tmp_path / "f" / "kami_demo_tidy.xlsx").exists()
    capsys.readouterr()
    assert main(["score", str(demo), "--compare", "--json"]) == 0
    s = json.loads(capsys.readouterr().out)
    assert s["after"]["levels"]["L2"]["score"] == 60
    assert main(["score", str(demo), "--compare", "--variants", "all", "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["after"]["levels"]["L2"]["score"] == 100
    assert main(["explain", str(demo)]) == 0
    assert "自動で直しました" in capsys.readouterr().out
    assert main(["rules"]) == 0


def test_strict_exit_code(tmp_path):
    main(["demo", "--out", str(tmp_path)])
    assert main(["diagnose", str(tmp_path / "kami_demo.xlsx"), "--strict"]) == 1


def test_xai_requires_key_and_never_calls_network(monkeypatch):
    monkeypatch.delenv("XAI_API_KEY", raising=False)

    def boom(*a, **k):
        raise AssertionError("network must not be used in tests")
    monkeypatch.setattr(xai.urllib.request, "urlopen", boom)
    with pytest.raises(RuntimeError):
        xai.explain_with_xai({"x": 1})
