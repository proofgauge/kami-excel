"""Optional: ask Grok (xAI API) to rewrite the diagnosis as a friendlier explanation.

Never used by default and never called in tests.  Requires the environment
variable XAI_API_KEY.  Only the diagnosis summary (rule IDs, cell addresses and
short value snippets) is sent, not the workbook itself.  This costs API credits.
"""
from __future__ import annotations

import json
import os
import urllib.request

API_URL = "https://api.x.ai/v1/chat/completions"
DEFAULT_MODEL = os.environ.get("KAMI_XAI_MODEL", "grok-4.7")

SYSTEM = (
    "あなたは行政データの機械可読性の専門家です。与えられた診断結果(JSON)だけを根拠に、"
    "Excelに詳しくない担当者向けに、何が問題で、kami が何を直し、人が何を確認すべきかを"
    "やさしい日本語で300字程度で説明してください。JSONにないルールや数字を作らないこと。"
)


def explain_with_xai(payload: dict, model: str | None = None, timeout: int = 60) -> str:
    key = os.environ.get("XAI_API_KEY")
    if not key:
        raise RuntimeError("--xai には環境変数 XAI_API_KEY が必要です(API料金がかかります)。")
    body = {
        "model": model or DEFAULT_MODEL,
        "messages": [
            {"role": "system", "content": SYSTEM},
            {"role": "user", "content": json.dumps(payload, ensure_ascii=False)[:60000]},
        ],
    }
    req = urllib.request.Request(API_URL, data=json.dumps(body).encode(), method="POST",
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:  # noqa: S310 (fixed https URL)
        data = json.load(resp)
    return data["choices"][0]["message"]["content"]
