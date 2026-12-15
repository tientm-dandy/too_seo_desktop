"""Compose genuine Chrome URL bar + WebDriver viewport + real Windows taskbar.

We reuse GPT's Win32 browser/taskbar capture functions. Unlike a full Chrome
window screenshot, the WebDriver viewport excludes Chrome's non-page automation
notification. The URL bar and taskbar still come from actual Windows pixels:
no artificial URL, painted-over message, fake date, or forged taskbar.
"""
from __future__ import annotations

import os
from PIL import Image


def compose_browser_bar_and_viewport(bar: Image.Image, viewport: Image.Image) -> Image.Image:
    """Stitch two genuine screenshots at the same pixel width, with no gap."""
    body = viewport.convert('RGB')
    header = bar.convert('RGB')
    if header.width != body.width:
        new_h = max(1, round(header.height * body.width / header.width))
        scaled = header.resize((body.width, new_h), Image.Resampling.LANCZOS)
        header.close()
        header = scaled
    try:
        result = Image.new('RGB', (body.width, header.height + body.height), 'white')
        result.paste(header, (0, 0))
        result.paste(body, (0, header.height))
        return result
    finally:
        header.close()
        body.close()


def capture_gpt_style(driver, *, draw_clock_box: bool = True):
    if os.name != 'nt':
        raise RuntimeError('Windows PrintWindow là bắt buộc cho ảnh GPT-style')
    # Import lazily to keep other modules' behavior unchanged.
    from engine.gpt_checker_v33 import (
        capture_real_chrome_url_bar,
        capture_browser_viewport,
        capture_windows_taskbar_with_clock,
        draw_taskbar_clock_box,
        compose_full_chrome_and_taskbar,
    )
    viewport = capture_browser_viewport(driver)
    try:
        bar = capture_real_chrome_url_bar(driver, target_width=viewport.width, crop_tabs_height=0)
        try:
            # The automation infobar belongs to browser UI, NOT the viewport:
            # it cannot appear between these two real captured regions.
            chrome = compose_browser_bar_and_viewport(bar, viewport)
        finally:
            bar.close()
    finally:
        viewport.close()
    try:
        taskbar, clock_rect = capture_windows_taskbar_with_clock()
    except Exception:
        return chrome, 'GPT_STYLE_URL_VIEWPORT'
    try:
        if taskbar.width != chrome.width:
            original_width, original_height = taskbar.size
            new_height = max(1, round(original_height * chrome.width / original_width))
            sx = chrome.width / original_width
            sy = new_height / original_height
            scaled = taskbar.resize((chrome.width, new_height), Image.Resampling.LANCZOS)
            taskbar.close()
            taskbar = scaled
            if clock_rect is not None:
                x1, y1, x2, y2 = clock_rect
                clock_rect = (round(x1*sx), round(y1*sy), round(x2*sx), round(y2*sy))
        evidence_taskbar = draw_taskbar_clock_box(taskbar, clock_rect=clock_rect) if draw_clock_box else taskbar.copy()
        try:
            result = compose_full_chrome_and_taskbar(chrome, evidence_taskbar)
            return result, ('GPT_STYLE_URL_VIEWPORT_TASKBAR_CLOCK' if draw_clock_box
                            else 'GPT_STYLE_URL_VIEWPORT_TASKBAR_NO_BOX')
        finally:
            evidence_taskbar.close()
    finally:
        taskbar.close()
        chrome.close()
