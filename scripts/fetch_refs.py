"""Download the guideline PDFs (and the 常用漢字表 used for the 旧字体 table) into refs/ (gitignored) and extract per-page text
for tests/test_sources.py.  Needs `pdftotext` (poppler-utils)."""
import json
import subprocess
import unicodedata
import urllib.request
from pathlib import Path

REFS = Path(__file__).resolve().parents[1] / "refs"
DOCS = {
    "gyousei": "https://www.cas.go.jp/jp/seisaku/digital_gyozaikaikaku/pdf/gyouseidata_rule.pdf",
    "soumu": "https://www.soumu.go.jp/main_content/000723626.pdf",
    "joyo": "https://www.bunka.go.jp/kokugo_nihongo/sisaku/joho/joho/kijun/naikaku/pdf/joyokanjihyo_20101130.pdf",
}


def main():
    REFS.mkdir(exist_ok=True)
    pages = {}
    for key, url in DOCS.items():
        pdf = REFS / f"{key}.pdf"
        if not pdf.exists():
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (kami-excel fetch_refs)"})
            pdf.write_bytes(urllib.request.urlopen(req, timeout=60).read())
        info = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout
        n = int(next(l.split()[-1] for l in info.splitlines() if l.startswith("Pages:")))
        pages[key] = [unicodedata.normalize("NFKC", subprocess.run(
            ["pdftotext", "-f", str(p), "-l", str(p), "-layout", str(pdf), "-"],
            capture_output=True, text=True).stdout) for p in range(1, n + 1)]
        print(f"{key}: {n} pages")
    (REFS / "pages.json").write_text(json.dumps(pages, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
