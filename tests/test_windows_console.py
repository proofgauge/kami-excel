"""Japanese output must work when stdout uses a legacy code page (Windows cp932 / charmap)."""
import os
import subprocess
import sys


def run(enc, args, tmp_path):
    env = dict(os.environ, PYTHONIOENCODING=enc)
    return subprocess.run([sys.executable, "-m", "kami_excel", *args], capture_output=True, env=env, cwd=tmp_path)


def test_demo_and_score_survive_charmap_and_cp932(tmp_path):
    for enc in ("charmap", "cp932", "ascii"):
        r = run(enc, ["demo", "--out", "d"], tmp_path)
        assert r.returncode == 0, (enc, r.stderr.decode("utf-8", "replace"))
        r = run(enc, ["score", "d/kami_demo.xlsx", "--compare"], tmp_path)
        assert r.returncode == 0, (enc, r.stderr.decode("utf-8", "replace"))
        assert "レベル1" in r.stdout.decode("utf-8")


def test_error_message_survives_charmap(tmp_path):
    r = run("charmap", ["diagnose", "ない.xlsx"], tmp_path)
    assert r.returncode == 2 and b"kami:" in r.stderr
