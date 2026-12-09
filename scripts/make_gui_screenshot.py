"""Render the GUI page (empty + with the demo result) to PNG with headless Chrome/Chromium.
The result data is real: it comes from gui.run_job() on the bundled demo file.  Developer helper only."""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from kami_excel.gui import PAGE, run_job
from kami_excel.samples import make_demo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "demo" / "screenshots"
chrome = next((c for c in ("google-chrome", "chromium", "chromium-browser", "chrome") if shutil.which(c)), None)
if not chrome:
    sys.exit("Chrome/Chromium not found")
work = Path(tempfile.mkdtemp(prefix="kami-shot-"))
(work / "in").mkdir()
make_demo(work / "in" / "kami_demo.xlsx")
res = run_job(work)
OUT.mkdir(parents=True, exist_ok=True)


def shot(html: str, name: str, height: int):
    f = work / f"{name}.html"
    f.write_text(html, encoding="utf-8")
    subprocess.run([chrome, "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars", f"--window-size=980,{height}",
                    f"--screenshot={OUT / name}.png", f"file://{f}"], check=True, capture_output=True)


base = PAGE.replace("__TOKEN__", "x")
shot(base, "gui-1", 640)
filled = base.replace("</body>", "<script>document.getElementById('files').textContent='kami_demo.xlsx';"
                      f"render({json.dumps(res, ensure_ascii=False)},'demo');</script></body>")
shot(filled, "gui-2", 1500)
print("wrote", OUT / "gui-1.png", OUT / "gui-2.png")
