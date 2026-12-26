"""Download the guideline PDFs (and the 常用漢字表 used for the 旧字体 table) into refs/ (gitignored) and extract per-page text
for tests/test_sources.py.  Needs `pdftotext` (poppler-utils)."""
import json
import subprocess
import sys
import tempfile
import unicodedata
import urllib.request
from pathlib import Path

REFS = Path(__file__).resolve().parents[1] / "refs"
DOCS = {
    "gyousei": "https://www.cas.go.jp/jp/seisaku/digital_gyozaikaikaku/pdf/gyouseidata_rule.pdf",
    "soumu": "https://www.soumu.go.jp/main_content/000723626.pdf",
    "joyo": "https://www.bunka.go.jp/kokugo_nihongo/sisaku/joho/joho/kijun/naikaku/pdf/joyokanjihyo_20101130.pdf",
}


def extract(pdf: Path) -> list[str]:
    """Use Poppler's form-feed separators, retaining blank pages for citations."""
    result = subprocess.run(
        ["pdftotext", "-enc", "UTF-8", "-layout", str(pdf), "-"],
        capture_output=True, check=True, timeout=120,
    )
    text = result.stdout.decode("utf-8").removesuffix("\f")
    if not text.strip():
        raise ValueError(f"No text in {pdf.name}")
    return [unicodedata.normalize("NFKC", page) for page in text.split("\f")]


def get_pages(key: str, url: str, work: Path) -> list[str]:
    pdf = REFS / f"{key}.pdf"
    if pdf.exists():
        return extract(pdf)
    temp = work / pdf.name
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (kami-excel fetch_refs)"})
    with urllib.request.urlopen(req, timeout=60) as response:
        content = response.read()
    if not content.startswith(b"%PDF-"):
        raise ValueError("Expected PDF content")
    temp.write_bytes(content)
    pages = extract(temp)
    temp.replace(pdf)
    return pages


def main() -> int:
    REFS.mkdir(exist_ok=True)
    pages = {}
    with tempfile.TemporaryDirectory(dir=REFS) as tmp:
        work = Path(tmp)
        for key, url in DOCS.items():
            try:
                pages[key] = get_pages(key, url, work)
            except (OSError, ValueError, subprocess.SubprocessError) as exc:
                print(f"{key}: {exc} ({url})", file=sys.stderr)
                continue
            print(f"{key}: {len(pages[key])} pages")
        output = work / "pages.json"
        output.write_text(json.dumps(pages, ensure_ascii=False), encoding="utf-8")
        output.replace(REFS / output.name)
    # Test the available documents and still signal missing evidence.
    return 0 if len(pages) == len(DOCS) else 1


if __name__ == "__main__":
    sys.exit(main())
