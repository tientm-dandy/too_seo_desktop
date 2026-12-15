"""Gemini uses the same full-HTML URL collector and URL rules as ChatGPT."""
from urllib.parse import urlparse

from features.chatgpt_checker.source_links import collect_source_url_candidates


def extract_links(driver, prompt='', domains=()):
    from features.chatgpt_checker.engine import (
        normalize_reference_domain, _unwrap_reference_candidate,
        _reference_url_matches_domain, _canonicalize_reference_url,
    )
    domains = list(dict.fromkeys(normalize_reference_domain(d) for d in domains if str(d).strip()))
    internal = {'gemini.google.com', 'accounts.google.com', 'myaccount.google.com',
                'chatgpt.com', 'www.chatgpt.com'}

    def useful(url):
        try:
            parsed = urlparse(url)
            host = (parsed.hostname or '').lower().rstrip('.')
            return (parsed.scheme in {'http', 'https'} and bool(host) and host not in internal
                    and (not domains or any(_reference_url_matches_domain(url, d) for d in domains)))
        except ValueError:
            return False

    def candidates(raw):
        try:
            # Prefer the resolved destination over a Google redirect wrapper.
            return list(reversed(_unwrap_reference_candidate(str(raw))))
        except ValueError:
            return []

    urls, diag = collect_source_url_candidates(driver, prompt,
        lambda raw: any(useful(url) for url in candidates(raw)))
    links, seen = [], set()
    for raw in urls:
        for url in candidates(raw):
            if not useful(url):
                continue
            cleaned = _canonicalize_reference_url(url)
            if cleaned not in seen:
                links.append(cleaned)
                seen.add(cleaned)
            break
    if diag.get('lastError') and not diag.get('htmlChars'):
        return links, 'Cần xác minh nguồn: không đọc được HTML trang'
    note = (f'Đã quét HTML toàn trang: {len(links)} link nguồn'
            + (f' theo {len(domains)} website' if domains else ' (tất cả website ngoài Gemini)'))
    return links, note
