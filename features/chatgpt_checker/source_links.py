"""Extract source URLs by scanning the complete live ChatGPT page HTML.

The caller invokes this only after wait_for_new_answer() reports that the new
answer has finished. We intentionally inspect document.documentElement.outerHTML
instead of relying on a particular assistant-message selector or clicking the
Sources/citation UI. The scan also includes open shadow roots and same-origin
iframe documents when the browser permits access.
"""
from __future__ import annotations

import html as html_lib
import re
import time
from typing import Callable
from urllib.parse import urlsplit, unquote


# Match absolute URLs in HTML, text nodes, attributes, JSON payloads and scripts.
# The trailing punctuation/balanced-bracket cleanup is handled separately.
_HTTP_URL_RE = re.compile(r"https?://[^\s\"'<>`]+", re.IGNORECASE)
_ENCODED_HTTP_URL_RE = re.compile(
    r"https?%3a%2f%2f[^\s\"'<>`]+", re.IGNORECASE
)
_JS_UNICODE_RE = re.compile(r"\\u([0-9a-fA-F]{4})")
_JS_HEX_RE = re.compile(r"\\x([0-9a-fA-F]{2})")
_JS_CODEPOINT_RE = re.compile(r"\\u\{([0-9a-fA-F]{1,6})\}")


FULL_DOCUMENT_HTML_SCRIPT = r"""
const prompt = String(arguments[0] || '');
const chunks = [];
const root = document.documentElement;
if (root) chunks.push(root.outerHTML || '');

// outerHTML does not serialize shadow-root contents. Include open shadow roots
// because modern web applications may render source metadata inside them.
let shadowRootCount = 0;
try {
  for (const el of document.querySelectorAll('*')) {
    if (el.shadowRoot) {
      chunks.push(el.shadowRoot.innerHTML || '');
      shadowRootCount += 1;
    }
  }
} catch (_) {}

// Include same-origin iframe HTML. Cross-origin frames are intentionally skipped
// because the browser security model does not allow reading their documents.
let iframeDocumentCount = 0;
try {
  for (const frame of document.querySelectorAll('iframe')) {
    try {
      const frameDoc = frame.contentDocument;
      if (frameDoc && frameDoc.documentElement) {
        chunks.push(frameDoc.documentElement.outerHTML || '');
        iframeDocumentCount += 1;
      }
    } catch (_) {}
  }
} catch (_) {}

const bodyText = document.body ? (document.body.innerText || '') : '';
return {
  html: chunks.join('\n'),
  pageUrl: String(location.href || ''),
  answerFound: !!document.querySelector(
    '[data-message-author-role="assistant"], [data-turn="assistant"], article[data-testid^="conversation-turn-"]'
  ),
  promptFound: !!prompt && bodyText.includes(prompt),
  shadowRoots: shadowRootCount,
  iframeDocuments: iframeDocumentCount
};
"""


def _decode_js_escapes(value: str) -> str:
    """Decode common JSON/JavaScript escapes without evaluating page scripts."""
    text = str(value or "").replace(r"\/", "/")

    def replace_codepoint(match: re.Match[str]) -> str:
        try:
            codepoint = int(match.group(1), 16)
            if codepoint <= 0x10FFFF:
                return chr(codepoint)
        except (TypeError, ValueError, OverflowError):
            pass
        return match.group(0)

    text = _JS_CODEPOINT_RE.sub(replace_codepoint, text)
    text = _JS_UNICODE_RE.sub(replace_codepoint, text)
    text = _JS_HEX_RE.sub(replace_codepoint, text)
    return text


def _text_variants(raw_html: str, max_decode_rounds: int = 3) -> list[str]:
    """Return raw and progressively decoded forms of the full HTML document."""
    variants = [str(raw_html or "")]
    current = variants[0]

    for _ in range(max(0, int(max_decode_rounds))):
        decoded = html_lib.unescape(current)
        decoded = _decode_js_escapes(decoded)
        if decoded == current:
            break
        variants.append(decoded)
        current = decoded

    return variants


def _trim_url(raw_url: str) -> str:
    """Remove punctuation accidentally captured after a URL."""
    value = str(raw_url or "").strip()
    if not value:
        return ""

    # These characters are sentence/markup delimiters in the contexts we scan.
    while value and value[-1] in ".,;:!?\"'`":
        value = value[:-1]

    # Keep balanced parentheses/brackets/braces that legitimately occur in URLs,
    # but remove unmatched closing delimiters introduced by surrounding text.
    pairs = ((")", "("), ("]", "["), ("}", "{"))
    changed = True
    while value and changed:
        changed = False
        for closing, opening in pairs:
            if value.endswith(closing) and value.count(closing) > value.count(opening):
                value = value[:-1]
                changed = True

    return value


def extract_urls_from_html(raw_html: str) -> list[str]:
    """Find unique absolute HTTP(S) URLs anywhere in a complete HTML string.

    The search covers the original HTML plus HTML-entity and JavaScript-escape
    variants, and separately decodes URL values whose scheme is percent-encoded.
    It does not execute scripts or request URLs.
    """
    urls: list[str] = []
    seen: set[str] = set()

    for variant in _text_variants(raw_html):
        candidates = [match.group(0) for match in _HTTP_URL_RE.finditer(variant)]

        # Some page state stores a complete URL as a percent-encoded string,
        # including the scheme. Decode that URL value once, not the entire HTML:
        # globally unquoting HTML could corrupt nested %26/%3D query values.
        for match in _ENCODED_HTTP_URL_RE.finditer(variant):
            try:
                candidates.append(unquote(match.group(0), errors="replace"))
            except Exception:
                continue

        for raw_candidate in candidates:
            candidate = _trim_url(html_lib.unescape(_decode_js_escapes(raw_candidate)))
            if not candidate:
                continue
            try:
                parsed = urlsplit(candidate)
                if parsed.scheme.lower() not in {"http", "https"} or not parsed.hostname:
                    continue
            except Exception:
                continue
            if candidate not in seen:
                seen.add(candidate)
                urls.append(candidate)

    return urls


def collect_source_url_candidates(
    driver,
    prompt: str,
    is_target_link: Callable[[str], bool] | None = None,
    *,
    sleep: Callable[[float], None] = time.sleep,
    max_clicks: int = 100,
    settle_attempts: int = 4,
    settle_interval: float = 0.4,
) -> tuple[list[str], dict]:
    """Scan the entire live HTML after the answer is returned.

    ``is_target_link`` and ``max_clicks`` are retained for compatibility with
    existing engine versions. The callback is used only for diagnostics; final
    domain filtering/canonicalization remains in engine.extract_reference_links.
    No citation buttons are clicked and no URL is fetched over the network.
    """
    del max_clicks  # Kept in the public signature for backward compatibility.

    all_urls: list[str] = []
    seen: set[str] = set()
    diagnostics: dict = {
        "answerFound": False,
        "promptFound": False,
        "buttons": 0,
        "payloads": 0,
        "htmlChars": 0,
        "urlCandidates": 0,
        "targetMatches": 0,
        "shadowRoots": 0,
        "iframeDocuments": 0,
        "scanScope": "full_document_html",
        "scanAttempts": 0,
    }

    attempts = max(1, int(settle_attempts))
    for attempt in range(attempts):
        try:
            payload = driver.execute_script(FULL_DOCUMENT_HTML_SCRIPT, prompt) or {}
            if not isinstance(payload, dict):
                payload = {}

            raw_html = str(payload.get("html") or "")
            diagnostics["scanAttempts"] = attempt + 1
            diagnostics["htmlChars"] = max(
                diagnostics["htmlChars"], len(raw_html)
            )
            diagnostics["answerFound"] = (
                diagnostics["answerFound"] or bool(payload.get("answerFound"))
            )
            diagnostics["promptFound"] = (
                diagnostics["promptFound"] or bool(payload.get("promptFound"))
            )
            diagnostics["shadowRoots"] = max(
                diagnostics["shadowRoots"], int(payload.get("shadowRoots") or 0)
            )
            diagnostics["iframeDocuments"] = max(
                diagnostics["iframeDocuments"],
                int(payload.get("iframeDocuments") or 0),
            )

            found_this_scan = extract_urls_from_html(raw_html)
            diagnostics["urlCandidates"] = max(
                diagnostics["urlCandidates"], len(found_this_scan)
            )
            for url in found_this_scan:
                if url in seen:
                    continue
                seen.add(url)
                all_urls.append(url)
                if is_target_link is not None:
                    try:
                        if is_target_link(url):
                            diagnostics["targetMatches"] += 1
                    except Exception as exc:
                        diagnostics["filterError"] = f"{type(exc).__name__}: {exc}"

        except Exception as exc:
            diagnostics["lastError"] = f"{type(exc).__name__}: {exc}"

        if attempt + 1 < attempts:
            sleep(max(0.0, float(settle_interval)))

    diagnostics["urlCandidates"] = len(all_urls)
    return all_urls, diagnostics
