"""Optional controlled phrasing for computed remarks, never free-text completion."""
from __future__ import annotations

import json
import math
import os
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

DEFAULT_BASE_URL = "http://127.0.0.1:11434/v1"
DEFAULT_MODEL = "qwen2.5:3b"
GENERATION_TEMPLATE = "规则模板"
GENERATION_LLM = "大模型辅助排版（事实来自规则）"
_STYLES = {
    "neutral": "",
    "summary": "学情概况：",
    "review": "阶段回顾：",
}
_NUMERIC_FACTS = frozenset(
    {"rank", "ranked_subjects", "batch_count", "best_rate", "weakest_rate", "trend_delta"}
)


class _NoRedirect(HTTPRedirectHandler):
    """Do not forward an authorization header to redirect targets."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def llm_ready() -> bool:
    return bool(os.getenv("LLM_API_KEY", "").strip())


def _request_style(facts: dict[str, float]) -> str:
    key = os.getenv("LLM_API_KEY", "").strip()
    if not key:
        return ""
    base = os.getenv("LLM_BASE_URL", DEFAULT_BASE_URL).strip().rstrip("/")
    model = os.getenv("LLM_MODEL", DEFAULT_MODEL).strip()
    target = urlsplit(base)
    allowed = target.scheme == "https" or (
        target.scheme == "http" and target.hostname in {"localhost", "127.0.0.1", "::1"}
    )
    if (not allowed or not target.hostname or not model or target.username or target.password
            or target.query or target.fragment):
        return ""
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": (
                "你只负责为已核算的学情事实选择一种评语语气。"
                "仅返回 neutral、summary 或 review 其中之一，不得补写事实、解释或编造数字。"
            )},
            {"role": "user", "content": json.dumps(facts, ensure_ascii=False)},
        ],
        "temperature": 0,
    }
    req = Request(f"{base}/chat/completions", data=json.dumps(payload).encode("utf-8"),
                  headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                  method="POST")
    with build_opener(_NoRedirect()).open(req, timeout=8) as reply:
        content = json.loads(reply.read(64 * 1024))
    style = content["choices"][0]["message"]["content"]
    return style.strip().lower() if isinstance(style, str) else ""


def generate_comment(template: str, facts: dict, *, use_llm: bool = False) -> tuple[str, str]:
    """Return a factual comment plus its source; a model chooses only an allowlisted framing."""
    if not use_llm or not llm_ready():
        return template, GENERATION_TEMPLATE
    safe_facts = {}
    for field in _NUMERIC_FACTS:
        value = facts.get(field)
        if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value):
            safe_facts[field] = value
    if not safe_facts:
        return template, GENERATION_TEMPLATE
    try:
        style = _request_style(safe_facts)
        if style in _STYLES:
            return _STYLES[style] + template, GENERATION_LLM
    except (OSError, URLError, HTTPError, ValueError, KeyError, IndexError, TypeError):
        pass  # Never disclose endpoint errors, response text or secrets to the page.
    return template, GENERATION_TEMPLATE
