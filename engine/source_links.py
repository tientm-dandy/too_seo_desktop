"""Capture citation/source URLs from the *current* ChatGPT assistant answer.

Runs in the browser's DOM, not in screen pixels.  Supports regular links,
source metadata, and citation/source drawers.  No network scraping or fake URLs.
"""
from __future__ import annotations

import time
from urllib.parse import urlparse
from typing import Callable


# The same script is invoked with an action; the prompt/turn resolution stays
# identical between collecting links and opening a citation panel.
SOURCE_DOM_SCRIPT = r"""
const action = String(arguments[0] || 'collect');
const prompt = String(arguments[1] || '');
const clickIndex = Number(arguments[2] || 0);
const norm = s => String(s || '').normalize('NFC')
  .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/gu, '')
  .replace(/[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]+/gu, ' ').trim();
const target = norm(prompt);
const app = document.querySelector('main') || document.body;
const after = (a,b) => !!(a && b && (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING));
const visible = el => {
  if (!el || el.closest('[hidden],[aria-hidden="true"]')) return false;
  const st = getComputedStyle(el);
  if (st.display === 'none' || st.visibility === 'hidden') return false;
  const r = el.getBoundingClientRect();
  return r.width > 0 && r.height > 0;
};
const asTurn = el => el?.closest('article[data-testid^="conversation-turn-"]') ||
  el?.closest('[data-turn]') || el?.closest('article') || el;
const unique = elements => [...new Set(elements.filter(Boolean))];
const userElems = unique([
  ...app.querySelectorAll('[data-message-author-role="user"], [data-turn="user"]'),
  ...[...app.querySelectorAll('article[data-testid^="conversation-turn-"]')]
    .filter(a => a.querySelector('[data-message-author-role="user"]'))
]);
let userTurn = null;
for (const u of userElems) {
  const text = norm(u.innerText || u.textContent || '');
  // Allow the user-message toolbar to add a little extra text around the prompt.
  if (target && (text === target || (text.includes(target) && text.length <= target.length + 180))) {
    const candidate = asTurn(u);
    if (!userTurn || after(userTurn, candidate)) userTurn = candidate;
  }
}
const assistantElems = unique([
  ...app.querySelectorAll('[data-message-author-role="assistant"], [data-turn="assistant"]'),
  ...[...app.querySelectorAll('article[data-testid^="conversation-turn-"]')]
    .filter(a => a.querySelector('[data-message-author-role="assistant"]'))
]);
const answers = unique(assistantElems.map(asTurn));
let answer = userTurn ? answers.find(a => after(userTurn, a)) : null;
if (!answer && answers.length) answer = answers[answers.length - 1];
const payloadNodes = answer ? answer.querySelectorAll('[data-assistant-sources-payload]') : [];
const found = Boolean(answer);
const urls = [];
const seen = new Set();
const add = raw => {
  let v = String(raw || '').trim().replace(/\\\//g, '/').replace(/&amp;/gi, '&');
  if (!v) return;
  const options = [v];
  for (let i=0; i<2; i++) {
    try { const decoded = decodeURIComponent(options[options.length-1]);
      if (decoded !== options[options.length-1]) options.push(decoded);
    } catch (_) { break; }
  }
  for (const item of options) {
    const matches = item.match(/https?:\/\/[^\s"'<>\\)\]\}]+/gi) || [];
    for (let u of matches) {
      u = u.replace(/[.,;]+$/g, '');
      if (!seen.has(u)) { seen.add(u); urls.push(u); }
    }
  }
};
const walkPayload = (obj, depth=0) => {
  if (depth > 7 || obj == null) return;
  if (typeof obj === 'string') {
    add(obj);
    if ((obj.startsWith('{') || obj.startsWith('[')) && obj.length < 500000) {
      try { walkPayload(JSON.parse(obj), depth + 1); } catch (_) {}
    }
    return;
  }
  if (Array.isArray(obj)) { for (const v of obj) walkPayload(v, depth + 1); return; }
  if (typeof obj === 'object') {
    for (const [k,v] of Object.entries(obj)) {
      if (typeof v === 'string' && /(url|link|href|target|source)/i.test(k)) add(v);
      else if (typeof v === 'object') walkPayload(v, depth + 1);
    }
  }
};
const scan = (scope, includeHidden=false) => {
  if (!scope) return;
  for (const el of [scope, ...scope.querySelectorAll('*')]) {
    if (!includeHidden && !visible(el)) continue;
    if (el.tagName === 'A') add(el.href || el.getAttribute('href'));
    if (el.hasAttribute('data-assistant-sources-payload')) {
      const payload = el.getAttribute('data-assistant-sources-payload') || '';
      try { walkPayload(JSON.parse(payload)); } catch (_) { add(payload); }
    }
    for (const attr of ['data-href','data-url','data-source-url','data-citation-url','data-source','data-sources','data-citation']) {
      if (el.hasAttribute(attr)) add(el.getAttribute(attr));
    }
  }
};
const isCitationButton = el => {
  const hint = norm([el.innerText, el.getAttribute('aria-label'), el.getAttribute('title'),
     el.getAttribute('data-testid')].join(' ')).toLowerCase();
  return /(?:^|\s)(nguồn|sources?|references?|citations?|tham khảo)(?:\s|$|\d)/i.test(hint)
    || el.hasAttribute('data-assistant-sources-payload')
    || /citation|source/i.test(el.getAttribute('data-testid') || '');
};
const buttons = answer ? [...answer.querySelectorAll('button,[role="button"]')]
  .filter(el => visible(el) && isCitationButton(el)) : [];
buttons.sort((a,b) => {
  const priority = el => /nguồn|sources?|references?|tham khảo/i.test(
    norm([el.innerText, el.getAttribute('aria-label'), el.getAttribute('title')].join(' '))) ? 0 : 1;
  return priority(a) - priority(b);
});
if (action === 'click') {
  if (clickIndex < 0 || clickIndex >= buttons.length) return false;
  const button = buttons[clickIndex];
  try { button.click(); return true; } catch (_) {
    try { button.dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true,view:window})); return true; }
    catch (_) { return false; }
  }
}
if (action === 'overlay') {
  // Scan only an open citation portal/drawer, not all links in the conversation.
  const selectors = [
    '[role="dialog"]', '[role="menu"]', '[data-radix-popper-content-wrapper]',
    '[data-radix-portal]', '[data-state="open"][data-side]',
    '[data-testid*="sources"]', '[data-testid*="citation"]'
  ];
  for (const el of unique(selectors.flatMap(s => [...document.body.querySelectorAll(s)]))) {
    if (visible(el) && !el.closest('nav,aside,header,footer')) scan(el, false);
  }
  // Some tooltips are mounted outside the answer in an unlabelled portal.
  for (const el of document.body.querySelectorAll('[role="tooltip"]')) {
    if (visible(el)) scan(el, false);
  }
  return {urls, answerFound:found, promptFound:Boolean(userTurn), buttons:buttons.length,
          payloads:payloadNodes.length};
}
if (answer) scan(answer, true);
return {urls, answerFound:found, promptFound:Boolean(userTurn), buttons:buttons.length,
        payloads:payloadNodes.length};
"""


def collect_source_url_candidates(
    driver,
    prompt: str,
    is_target_link: Callable[[str], bool],
    *,
    sleep: Callable[[float], None] = time.sleep,
    max_clicks: int = 6,
) -> tuple[list[str], dict]:
    """Read assistant citations once, then optionally open its source buttons.

    Every URL comes from the browser DOM for the current answer or a source UI
    opened by that answer.  A zero result is reported, not fabricated.
    """
    all_urls: list[str] = []
    seen: set[str] = set()
    diagnostics: dict = {"answerFound": False, "promptFound": False, "buttons": 0, "payloads": 0}

    def merge(payload: object) -> None:
        if not isinstance(payload, dict):
            return
        for key in ("answerFound", "promptFound"):
            diagnostics[key] = diagnostics[key] or bool(payload.get(key))
        for key in ("buttons", "payloads"):
            diagnostics[key] = max(diagnostics[key], int(payload.get(key, 0) or 0))
        for value in payload.get("urls", []) or []:
            item = str(value or '').strip()
            if item and item not in seen:
                seen.add(item)
                all_urls.append(item)

    # Citation metadata may arrive after the answer text finished rendering.
    for attempt in range(5):
        try:
            merge(driver.execute_script(SOURCE_DOM_SCRIPT, 'collect', prompt, 0))
        except Exception as exc:
            diagnostics['lastError'] = f'{type(exc).__name__}: {exc}'
        if any(is_target_link(url) for url in all_urls) or attempt == 4:
            break
        sleep(.35)

    # A single Sources drawer may include more URLs than inline citation chips.
    # Try each citation button at most once, and always close the portal.
    if diagnostics['answerFound']:
        clicks = min(max_clicks, diagnostics['buttons'])
        for idx in range(clicks):
            opened = False
            try:
                opened = bool(driver.execute_script(SOURCE_DOM_SCRIPT, 'click', prompt, idx))
                if not opened:
                    continue
                for _ in range(3):
                    sleep(.24)
                    merge(driver.execute_script(SOURCE_DOM_SCRIPT, 'overlay', prompt, 0))
                    # In some ChatGPT UIs the opened source list is appended
                    # directly inside the answer, rather than an external portal.
                    merge(driver.execute_script(SOURCE_DOM_SCRIPT, 'collect', prompt, 0))
                    if any(is_target_link(url) for url in all_urls):
                        break
            except Exception as exc:
                diagnostics['lastError'] = f'{type(exc).__name__}: {exc}'
            finally:
                if opened:
                    try:
                        # Selenium key API; avoid importing Selenium at module import time.
                        from selenium.webdriver.common.by import By
                        from selenium.webdriver.common.keys import Keys
                        driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.ESCAPE)
                    except Exception:
                        pass
    return all_urls, diagnostics
