import os
import re
import argparse
import json
import io
import html
import zipfile
import tempfile
import threading
from contextlib import contextmanager, nullcontext
from pathlib import Path
import requests
import xml.etree.ElementTree as ET

from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

from openpyxl import load_workbook
from PIL import Image, ImageOps
try:
    from features.faq_docx_generator.download_control import (
        AccessDenied, ImageDiskCache, PacedSession, RateLimitPaused,
        RateLimitReceived, RequestGovernor, StopRequested, read_image_limited,
    )
except ModuleNotFoundError:
    # Cho phép chạy engine.py trực tiếp từ thư mục tính năng.
    from download_control import (
        AccessDenied, ImageDiskCache, PacedSession, RateLimitPaused,
        RateLimitReceived, RequestGovernor, StopRequested, read_image_limited,
    )


# =========================================================
# CẤU HÌNH
# =========================================================

# Excel có header ở dòng 1; dữ liệu luôn bắt đầu từ dòng 2:
#   Cột A = tiêu đề
#   Cột B = danh sách link ibb.co / prnt.sc
EXCEL_FILE = r"D:\tool_seo\input_2926.xlsx"

# Đổi tên file DOC mẫu thành template.docx và đặt cùng thư mục
TEMPLATE_FILE = r"D:\tool_seo\Mau_Template_FAQ.docx"

# Thư mục chứa DOCX sinh ra
OUTPUT_DIR = r"D:\tool_seo\generated_docs"

# Dòng 1 là header; dữ liệu luôn bắt đầu từ dòng 2
START_ROW = 2

# Mỗi job tải tối đa 5 ảnh song song
MAX_WORKERS = 2

# Retry riêng từng ảnh
PER_IMAGE_RETRY = 2

# Sau khi chạy xong một job, thử lại riêng các ảnh còn lỗi
FAILED_ROUND_RETRY = 1

# Thời gian chờ retry
RETRY_DELAY = 2

# Nếu template có 10 ảnh thì mỗi dòng Excel phải có đúng 10 link.
# Đặt False nếu muốn cho phép ít link hơn (chỉ thay các ảnh đầu tiên).
REQUIRE_EXACT_IMAGE_COUNT = True


# =========================================================
# HTTP
# =========================================================

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/152.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "image/avif,image/webp,*/*;q=0.8"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


# Chỉ giới hạn tối thiểu; không cam kết dịch vụ lưu trữ ảnh cho phép mọi lượt.
REQUEST_INTERVAL = 1.0
MAX_RATE_LIMIT_WAIT = 90.0
USE_IMAGE_CACHE = True
RESUME_COMPLETED = True
STOP_FILE = ""
GOVERNOR = None
IMAGE_CACHE = None
DELETE_CACHE_ON_SUCCESS = True
CACHE_MAX_MB = 1024
DOWNLOAD_POOL = None
_HTTP_SESSION_LOCAL = threading.local()
_OPEN_HTTP_SESSIONS = []
_HTTP_SESSION_LOCK = threading.Lock()


def stop_requested():
    return bool(STOP_FILE and os.path.exists(STOP_FILE))


def create_session():
    global GOVERNOR
    if GOVERNOR is None:
        GOVERNOR = RequestGovernor(REQUEST_INTERVAL, stop_requested)
    return PacedSession(GOVERNOR, HEADERS)


def get_thread_session():
    """Một session/worker trong cả batch 100 DOCX, tái dùng TCP keep-alive.

    Session của Requests không dùng chung đồng thời giữa nhiều worker.
    """
    session = getattr(_HTTP_SESSION_LOCAL, "session", None)
    if session is None:
        session = create_session()
        _HTTP_SESSION_LOCAL.session = session
        with _HTTP_SESSION_LOCK:
            _OPEN_HTTP_SESSIONS.append(session)
    return session


@contextmanager
def borrowed_session():
    """Không đóng session sau mỗi ảnh; sẽ đóng sau khi executor đã ngừng."""
    yield get_thread_session()


def close_download_sessions():
    with _HTTP_SESSION_LOCK:
        active = list(_OPEN_HTTP_SESSIONS)
        _OPEN_HTTP_SESSIONS.clear()
    for session in active:
        try:
            session.close()
        except Exception:
            pass
    # Nhánh chạy kiểm thử trực tiếp trên main thread.
    if hasattr(_HTTP_SESSION_LOCAL, "session"):
        del _HTTP_SESSION_LOCAL.session


# =========================================================
# LINK PARSING
# =========================================================


def extract_links(text):
    if text is None:
        return []

    text = str(text)

    pattern = (
        r"https?://(?:"
        r"ibb\.co/[A-Za-z0-9]+"
        r"|"
        r"prnt\.sc/[A-Za-z0-9_-]+"
        r")"
    )

    links = re.findall(pattern, text, flags=re.IGNORECASE)

    # Xóa trùng nhưng giữ thứ tự
    return list(dict.fromkeys(links))


def detect_link_type(url):
    hostname = urlparse(url).netloc.lower()

    if hostname in ("ibb.co", "www.ibb.co"):
        return "ibb"

    if hostname in ("prnt.sc", "www.prnt.sc"):
        return "prnt"

    return "unknown"


# =========================================================
# LẤY DIRECT IMAGE URL
# =========================================================


def find_og_image(page_html):
    patterns = [
        (
            r'<meta[^>]+property=["\']og:image["\'][^>]+'
            r'content=["\']([^"\']+)["\']'
        ),
        (
            r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+'
            r'property=["\']og:image["\']'
        ),
    ]

    for pattern in patterns:
        match = re.search(pattern, page_html, flags=re.IGNORECASE)
        if match:
            return html.unescape(match.group(1))

    return None


def detect_guard_page(page_html, page_url):
    """Một số dịch vụ trả HTML 200 chứa thông báo giới hạn/xác minh.

    Chỉ gọi khi HTML không có URL ảnh hợp lệ để giảm báo nhầm.
    """
    lower = page_html.lower()
    if any(text in lower for text in (
        "too many requests", "rate limit exceeded", "quota exceeded",
        "you have been rate limited", "you are being rate limited",
    )):
        message = f"Trang ảnh thông báo rate limit: {page_url}"
        if GOVERNOR is not None:
            GOVERNOR.pause(message)
        raise RateLimitPaused(message)
    if any(text in lower for text in (
        "verify you are human", "checking your browser before accessing",
        "<title>just a moment", "<title>attention required", "captcha",
    )):
        raise AccessDenied(
            f"Trang ảnh yêu cầu xác minh/CAPTCHA: {page_url}. "
            "Vui lòng kiểm tra quyền truy cập hợp lệ bằng trình duyệt."
        )


def get_ibb_image_url(session, page_url):
    response = session.get(page_url, timeout=(10, 30))
    response.raise_for_status()
    page_html = response.text

    image_url = find_og_image(page_html)
    if image_url and "i.ibb.co" in image_url:
        return image_url

    match = re.search(
        r'https?://i\.ibb\.co/[^"\'>\s]+',
        page_html,
        flags=re.IGNORECASE,
    )

    if match:
        return html.unescape(match.group(0))

    detect_guard_page(page_html, page_url)
    return None


def get_prnt_image_url(session, page_url):
    response = session.get(page_url, timeout=(10, 30))
    response.raise_for_status()
    page_html = response.text

    image_url = find_og_image(page_html)

    if image_url and (
        "img.lightshot.app" in image_url
        or "image.prntscr.com" in image_url
    ):
        return image_url

    # Lightshot domain mới
    match = re.search(
        r'https?://img\.lightshot\.app/[^"\'>\s]+',
        page_html,
        flags=re.IGNORECASE,
    )

    if match:
        return html.unescape(match.group(0))

    # Lightshot domain cũ
    match = re.search(
        r'https?://image\.prntscr\.com/[^"\'>\s]+',
        page_html,
        flags=re.IGNORECASE,
    )

    if match:
        return html.unescape(match.group(0))

    detect_guard_page(page_html, page_url)
    return None


def get_direct_image_url(session, page_url):
    link_type = detect_link_type(page_url)

    if link_type == "ibb":
        return get_ibb_image_url(session, page_url)

    if link_type == "prnt":
        return get_prnt_image_url(session, page_url)

    raise RuntimeError(f"Không hỗ trợ link: {page_url}")


# =========================================================
# TẢI ẢNH QUA SESSION TÁI SỬ DỤNG + CACHE TẠM TRÊN ĐĨA
# =========================================================


def download_image_bytes(index, page_url):
    """Tải một ảnh, dùng cache và retry có điều kiện. Không spam khi bị 429."""
    last_error = "Unknown error"
    transient_failure = False
    link_type = detect_link_type(page_url).upper()

    if stop_requested():
        return index, False, None, page_url, "STOP_REQUESTED: Đã nhận yêu cầu dừng"
    if USE_IMAGE_CACHE and IMAGE_CACHE is not None:
        raw = IMAGE_CACHE.get(page_url)
        if raw is not None:
            print(f"      [{index:02d}] CACHE HIT: {page_url}", flush=True)
            return index, True, raw, page_url, ""

    with borrowed_session() as session:
        image_url = None
        for attempt in range(1, PER_IMAGE_RETRY + 1):
            try:
                print(f"      [{index:02d}] {link_type} thử {attempt}/{PER_IMAGE_RETRY}", flush=True)
                if image_url is None:
                    image_url = get_direct_image_url(session, page_url)
                if not image_url:
                    raise RuntimeError("Không tìm thấy URL ảnh thật (trang có thể thay đổi hoặc yêu cầu xác minh)")
                raw = read_image_limited(session, image_url, page_url)
                if GOVERNOR is not None:
                    GOVERNOR.image_success(page_url)
                if USE_IMAGE_CACHE and IMAGE_CACHE is not None:
                    try:
                        IMAGE_CACHE.put(page_url, raw)
                    except OSError as cache_exc:
                        print(f"      [{index:02d}] Cảnh báo ghi cache: {cache_exc}", flush=True)
                return index, True, raw, page_url, ""
            except StopRequested as exc:
                return index, False, None, page_url, "STOP_REQUESTED: " + str(exc)
            except RateLimitReceived as exc:
                print(f"      [{index:02d}] {exc}", flush=True)
                if exc.wait_seconds > MAX_RATE_LIMIT_WAIT or exc.strikes >= 2 or attempt == PER_IMAGE_RETRY:
                    GOVERNOR.pause(str(exc))
                    return index, False, None, page_url, "RATE_LIMIT: " + str(exc)
                # Cooldown đã được cài cho tất cả thread; lần thử tiếp theo
                # tuân theo governor, không tạo thêm yêu cầu trong lúc chờ.
                last_error = str(exc)
            except RateLimitPaused as exc:
                return index, False, None, page_url, "RATE_LIMIT: " + str(exc)
            except AccessDenied as exc:
                if GOVERNOR is not None:
                    GOVERNOR.pause(str(exc))  # dừng các ảnh tiếp theo khi bị từ chối truy cập
                return index, False, None, page_url, "ACCESS_DENIED: " + str(exc)
            except requests.HTTPError as exc:
                code = exc.response.status_code if exc.response is not None else 0
                last_error = f"HTTP {code}: {exc}"
                print(f"      [{index:02d}] {last_error}", flush=True)
                if code in (400, 404, 410, 422):
                    return index, False, None, page_url, last_error
                transient_failure = code >= 500
            except (requests.Timeout, requests.ConnectionError) as exc:
                transient_failure = True
                last_error = f"{type(exc).__name__}: {exc}"
                print(f"      [{index:02d}] LỖI KẾT NỐI: {last_error}", flush=True)
            except Exception as exc:
                last_error = str(exc)
                print(f"      [{index:02d}] LỖI: {last_error}", flush=True)

            if attempt < PER_IMAGE_RETRY:
                # Retry cho lỗi kết nối/5xx: tăng dần, tránh gửi đồng loạt.
                if "RATE_LIMIT" not in last_error and GOVERNOR is not None:
                    wait_time = RETRY_DELAY * (2 ** (attempt - 1))
                    try:
                        GOVERNOR.sleep(wait_time)
                    except StopRequested as exc:
                        return index, False, None, page_url, "STOP_REQUESTED: " + str(exc)
                    except RateLimitPaused as exc:
                        return index, False, None, page_url, "RATE_LIMIT: " + str(exc)
                print(f"      [{index:02d}] Thử lại khi được phép", flush=True)

    if transient_failure and GOVERNOR is not None:
        try:
            GOVERNOR.image_transient_failure(page_url)
        except RateLimitPaused as exc:
            return index, False, None, page_url, "RATE_LIMIT: " + str(exc)
    return index, False, None, page_url, last_error


def run_download_round(link_items):
    success = {}
    failed = []
    # Dùng executor bền xuyên suốt 100 tài liệu; ở chế độ test dùng pool tạm.
    local_pool = DOWNLOAD_POOL is None
    context = ThreadPoolExecutor(max_workers=MAX_WORKERS) if local_pool else nullcontext(DOWNLOAD_POOL)
    try:
        with context as executor:
            futures = {
                executor.submit(download_image_bytes, index, link): (index, link)
                for index, link in link_items
            }
            for future in as_completed(futures):
                index, link = futures[future]
                try:
                    idx, ok, image_bytes, returned_link, error = future.result()
                except Exception as exc:
                    idx, ok, image_bytes, returned_link, error = index, False, None, link, str(exc)
                if ok:
                    success[idx] = image_bytes
                    print(f"      [{idx:02d}] OK", flush=True)
                else:
                    failed.append((idx, returned_link, error))
    finally:
        if local_pool:
            close_download_sessions()
    return success, failed


def download_all_images(links):
    link_items = list(enumerate(links, start=1))
    all_success = {}
    success, failed = run_download_round(link_items)
    all_success.update(success)

    # Dừng an toàn nếu máy chủ đã chặn hoặc user đã nhấn Dừng.
    stop_errors = [str(error) for _, _, error in failed if str(error).startswith("STOP_REQUESTED:")]
    if stop_errors:
        raise StopRequested(stop_errors[0])
    limited = [(idx, link, error) for idx, link, error in failed if str(error).startswith("RATE_LIMIT:")]
    if limited:
        raise RateLimitPaused("Nhà cung cấp ảnh đã báo giới hạn. Dừng batch để tránh tiếp tục yêu cầu. "
                              + "; ".join(f"Ảnh {idx}: {error}" for idx, _, error in limited))
    denied = [(idx, link, error) for idx, link, error in failed if str(error).startswith("ACCESS_DENIED:")]
    if denied:
        raise RateLimitPaused("Máy chủ từ chối truy cập/yêu cầu xác minh, tạm dừng an toàn: "
                              + "; ".join(f"Ảnh {idx}: {error}" for idx, _, error in denied))

    for retry_round in range(1, FAILED_ROUND_RETRY + 1):
        if not failed:
            break
        print(f"   RETRY ảnh lỗi - vòng {retry_round}/{FAILED_ROUND_RETRY}", flush=True)
        # Không retry các lỗi từ chối truy cập hoặc URL đã mất.
        retry_items = [(idx, link) for idx, link, error in failed
                       if not str(error).startswith("ACCESS_DENIED:") and not str(error).startswith("HTTP 404:")]
        if not retry_items:
            break
        permanent = [(idx, link, error) for idx, link, error in failed if (idx, link) not in retry_items]
        success, next_failed = run_download_round(retry_items)
        all_success.update(success)
        failed = permanent + next_failed
        stop_errors = [str(error) for _, _, error in failed if str(error).startswith("STOP_REQUESTED:")]
        if stop_errors:
            raise StopRequested(stop_errors[0])
        limited = [(idx, link, error) for idx, link, error in failed if str(error).startswith("RATE_LIMIT:")]
        if limited:
            raise RateLimitPaused("Nhà cung cấp ảnh đã báo giới hạn. "
                                  + "; ".join(f"Ảnh {idx}: {error}" for idx, _, error in limited))

    if failed:
        detail = "\n".join(f"Ảnh {idx}: {link} -> {error}" for idx, link, error in failed)
        raise RuntimeError("Vẫn còn ảnh tải lỗi:\n" + detail)
    return [all_success[i] for i in range(1, len(links) + 1)]


# =========================================================
# DOCX TEMPLATE - ẢNH GIỮ ĐÚNG TỈ LỆ, KHÔNG BỊ ÉP FORM
# =========================================================

DOC_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def normalize_zip_path(path):
    parts = []
    for part in path.replace("\\", "/").split("/"):
        if part in ("", "."):
            continue
        if part == "..":
            if parts:
                parts.pop()
        else:
            parts.append(part)
    return "/".join(parts)


def get_template_image_slots(template_file):
    """
    Đọc template và trả về từng vị trí ảnh theo đúng thứ tự xuất hiện.

    Mỗi slot gồm:
      - rid: relationship id của ảnh
      - target: word/media/imageX.xxx
      - max_cx / max_cy: khung tối đa của ảnh trong template (EMU)

    max_cx/max_cy được dùng như "hộp chứa". Ảnh mới sẽ được SCALE TO FIT
    vào hộp này nhưng luôn giữ nguyên aspect ratio, nên không còn bị kéo méo.
    """

    with zipfile.ZipFile(template_file, "r") as zf:
        document_xml = zf.read("word/document.xml").decode("utf-8")
        rels_xml = zf.read("word/_rels/document.xml.rels")

    rel_root = ET.fromstring(rels_xml)

    rid_to_target = {}
    for rel in rel_root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        rel_type = rel.attrib.get("Type", "")

        if rid and target and rel_type.endswith("/image"):
            rid_to_target[rid] = normalize_zip_path("word/" + target)

    # Lấy từng <w:drawing> để đọc rId và kích thước khung gốc.
    drawing_blocks = re.findall(
        r"<w:drawing\b.*?</w:drawing>",
        document_xml,
        flags=re.DOTALL,
    )

    slots = []

    for drawing in drawing_blocks:
        rid_match = re.search(r'r:embed="([^"]+)"', drawing)
        if not rid_match:
            continue

        rid = rid_match.group(1)
        target = rid_to_target.get(rid)
        if not target:
            continue

        extent_match = re.search(
            r'<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"[^>]*/?>',
            drawing,
        )

        # Phòng trường hợp thứ tự attribute cx/cy bị đảo.
        if not extent_match:
            extent_tag = re.search(r'<wp:extent\b[^>]*/?>', drawing)
            if not extent_tag:
                raise RuntimeError(
                    f"Không đọc được kích thước ảnh template cho {target}"
                )

            tag = extent_tag.group(0)
            cx_m = re.search(r'\bcx="(\d+)"', tag)
            cy_m = re.search(r'\bcy="(\d+)"', tag)

            if not cx_m or not cy_m:
                raise RuntimeError(
                    f"Không đọc được cx/cy của ảnh template cho {target}"
                )

            max_cx = int(cx_m.group(1))
            max_cy = int(cy_m.group(1))
        else:
            max_cx = int(extent_match.group(1))
            max_cy = int(extent_match.group(2))

        slots.append(
            {
                "rid": rid,
                "target": target,
                "max_cx": max_cx,
                "max_cy": max_cy,
            }
        )

    if len(set(slot["target"] for slot in slots)) != len(slots):
        raise RuntimeError(
            "Template có một media image được dùng lặp ở nhiều vị trí. "
            "Hãy dùng template mà mỗi vị trí ảnh là một ảnh riêng biệt."
        )

    return slots


def get_template_image_targets(template_file):
    """Giữ tương thích với phần main cũ."""
    return [slot["target"] for slot in get_template_image_slots(template_file)]


# =========================================================
# CHUYỂN ẢNH TẢI VỀ SANG FORMAT MEDIA CỦA TEMPLATE
# =========================================================


def convert_image_for_target(raw_bytes, target_path):
    ext = os.path.splitext(target_path)[1].lower()

    with Image.open(io.BytesIO(raw_bytes)) as img:
        img = ImageOps.exif_transpose(img)

        output = io.BytesIO()

        if ext == ".png":
            img.save(output, format="PNG", optimize=True)

        elif ext in (".jpg", ".jpeg"):
            if img.mode not in ("RGB", "L"):
                background = Image.new("RGB", img.size, "white")
                if "A" in img.getbands():
                    background.paste(img, mask=img.getchannel("A"))
                    img = background
                else:
                    img = img.convert("RGB")
            img.save(output, format="JPEG", quality=95)

        elif ext == ".webp":
            img.save(output, format="WEBP", quality=95)

        elif ext == ".gif":
            img.save(output, format="GIF")

        else:
            raise RuntimeError(
                f"Định dạng ảnh template chưa được hỗ trợ: {ext}"
            )

        return output.getvalue()


def get_image_pixel_size(raw_bytes):
    """Trả về width/height thật sau khi áp dụng EXIF orientation."""
    with Image.open(io.BytesIO(raw_bytes)) as img:
        img = ImageOps.exif_transpose(img)
        return img.width, img.height


def fit_inside_box(pixel_w, pixel_h, max_cx, max_cy):
    """
    Scale ảnh theo kiểu CONTAIN:
      - không crop
      - không kéo giãn
      - không vượt khung ảnh gốc của template
      - dùng kích thước lớn nhất có thể trong khung
    """

    if pixel_w <= 0 or pixel_h <= 0:
        raise RuntimeError("Kích thước ảnh không hợp lệ")

    image_ratio = pixel_w / pixel_h
    box_ratio = max_cx / max_cy

    if image_ratio >= box_ratio:
        # Ảnh tương đối rộng -> dùng full chiều rộng của khung
        new_cx = max_cx
        new_cy = round(max_cx / image_ratio)
    else:
        # Ảnh tương đối cao -> dùng full chiều cao của khung
        new_cy = max_cy
        new_cx = round(max_cy * image_ratio)

    new_cx = max(1, min(int(new_cx), int(max_cx)))
    new_cy = max(1, min(int(new_cy), int(max_cy)))

    return new_cx, new_cy


def _replace_xml_attr(tag_text, attr_name, new_value):
    """Thay một attribute trong XML tag nhưng giữ nguyên các attribute khác."""
    pattern = rf'(\b{re.escape(attr_name)}=")[^"]*(")'
    return re.sub(pattern, rf'\g<1>{new_value}\g<2>', tag_text, count=1)


def force_one_verification_per_page(xml_text):
    """
    Template gốc có thể đang tách trang nhờ ảnh đủ cao, không phải page break thật.
    Khi ảnh mới có tỉ lệ rộng hơn và được thu thấp lại, heading kế tiếp có thể bị kéo
    lên cùng trang. Hàm này ép "Lần kiểm chứng thứ 2..10" luôn bắt đầu ở trang mới.

    Không đổi font/style/nội dung; chỉ thêm w:pageBreakBefore vào paragraph heading.
    """

    verification_count = 0

    def patch_paragraph(match):
        nonlocal verification_count
        paragraph = match.group(0)

        texts = re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', paragraph, flags=re.DOTALL)
        visible_text = "".join(texts)
        visible_text = re.sub(r'<[^>]+>', '', visible_text)
        visible_text = html.unescape(visible_text).strip()

        if not visible_text.lower().startswith("lần kiểm chứng thứ"):
            return paragraph

        verification_count += 1

        # Trang đầu giữ nguyên. Từ lần kiểm chứng thứ 2 trở đi -> trang mới.
        if verification_count <= 1:
            return paragraph

        if '<w:pageBreakBefore' in paragraph:
            return paragraph

        ppr_match = re.search(r'<w:pPr\b[^>]*>.*?</w:pPr>', paragraph, flags=re.DOTALL)

        if ppr_match:
            ppr = ppr_match.group(0)
            new_ppr = ppr.replace('</w:pPr>', '<w:pageBreakBefore/></w:pPr>', 1)
            paragraph = (
                paragraph[:ppr_match.start()]
                + new_ppr
                + paragraph[ppr_match.end():]
            )
        else:
            open_p = re.match(r'<w:p\b[^>]*>', paragraph)
            if open_p:
                insert_at = open_p.end()
                paragraph = (
                    paragraph[:insert_at]
                    + '<w:pPr><w:pageBreakBefore/></w:pPr>'
                    + paragraph[insert_at:]
                )

        return paragraph

    return re.sub(
        r'<w:p\b.*?</w:p>',
        patch_paragraph,
        xml_text,
        flags=re.DOTALL,
    )


def patch_document_image_sizes(document_xml_bytes, slots, image_bytes_list):
    """
    Sửa kích thước shape của từng ảnh trong word/document.xml.

    Quan trọng:
    - template vẫn giữ nguyên paragraph/page break/căn lề
    - chỉ thay cx/cy của ảnh
    - bỏ crop cũ (srcRect) để hiển thị TOÀN BỘ ảnh mới
    - không reserialize toàn bộ XML bằng ElementTree để tránh đổi namespace
      prefix của Word document.xml
    """

    xml_text = document_xml_bytes.decode("utf-8")

    geometry_by_rid = {}

    for slot, raw_bytes in zip(slots, image_bytes_list):
        pixel_w, pixel_h = get_image_pixel_size(raw_bytes)

        new_cx, new_cy = fit_inside_box(
            pixel_w,
            pixel_h,
            slot["max_cx"],
            slot["max_cy"],
        )

        geometry_by_rid[slot["rid"]] = (new_cx, new_cy)

    def patch_drawing(match):
        drawing = match.group(0)

        rid_match = re.search(r'r:embed="([^"]+)"', drawing)
        if not rid_match:
            return drawing

        rid = rid_match.group(1)
        geometry = geometry_by_rid.get(rid)

        if not geometry:
            return drawing

        new_cx, new_cy = geometry

        # 1) Kích thước ngoài của drawing
        def replace_wp_extent(ext_match):
            tag = ext_match.group(0)
            tag = _replace_xml_attr(tag, "cx", new_cx)
            tag = _replace_xml_attr(tag, "cy", new_cy)
            return tag

        drawing = re.sub(
            r'<wp:extent\b[^>]*/?>',
            replace_wp_extent,
            drawing,
            count=1,
        )

        # 2) Kích thước hình bên trong DrawingML
        def replace_a_extent(ext_match):
            tag = ext_match.group(0)
            tag = _replace_xml_attr(tag, "cx", new_cx)
            tag = _replace_xml_attr(tag, "cy", new_cy)
            return tag

        drawing = re.sub(
            r'<a:ext\b[^>]*/?>',
            replace_a_extent,
            drawing,
            count=1,
        )

        # 3) Template cũ có crop nhẹ trái/phải để vừa ảnh cũ.
        #    Ảnh mới phải giữ nguyên toàn bộ nội dung -> bỏ crop.
        if re.search(r'<a:srcRect\b[^>]*/>', drawing):
            drawing = re.sub(
                r'<a:srcRect\b[^>]*/>',
                '<a:srcRect/>',
                drawing,
                count=1,
            )
        elif re.search(r'<a:srcRect\b[^>]*>.*?</a:srcRect>', drawing, re.DOTALL):
            drawing = re.sub(
                r'<a:srcRect\b[^>]*>.*?</a:srcRect>',
                '<a:srcRect/>',
                drawing,
                count=1,
                flags=re.DOTALL,
            )

        return drawing

    xml_text = re.sub(
        r'<w:drawing\b.*?</w:drawing>',
        patch_drawing,
        xml_text,
        flags=re.DOTALL,
    )

    # Đảm bảo mỗi lần kiểm chứng vẫn nằm trên một trang riêng, kể cả khi
    # ảnh mới có tỉ lệ rộng hơn và chiều cao hiển thị ngắn hơn ảnh mẫu.
    xml_text = force_one_verification_per_page(xml_text)

    return xml_text.encode("utf-8")


# =========================================================
# TẠO DOCX MỚI TỪ TEMPLATE
# =========================================================


def build_docx_from_template(
    template_file,
    image_bytes_list,
    output_file
):
    slots = get_template_image_slots(template_file)

    if REQUIRE_EXACT_IMAGE_COUNT:
        if len(image_bytes_list) != len(slots):
            raise RuntimeError(
                f"Template có {len(slots)} vị trí ảnh nhưng job có "
                f"{len(image_bytes_list)} ảnh."
            )
    else:
        if len(image_bytes_list) > len(slots):
            raise RuntimeError(
                f"Template chỉ có {len(slots)} vị trí ảnh nhưng job có "
                f"{len(image_bytes_list)} ảnh."
            )

        # Nếu chỉ thay một số ảnh đầu, chỉ patch đúng số slot đó.
        slots = slots[:len(image_bytes_list)]

    replacements = {}

    for slot, raw_bytes in zip(slots, image_bytes_list):
        target = slot["target"]
        replacements[target] = convert_image_for_target(raw_bytes, target)

    # Copy nguyên template; chỉ thay media và document.xml geometry.
    with zipfile.ZipFile(template_file, "r") as src_zip:
        original_document_xml = src_zip.read("word/document.xml")

        patched_document_xml = patch_document_image_sizes(
            original_document_xml,
            slots,
            image_bytes_list,
        )

        with zipfile.ZipFile(
            output_file,
            "w",
            compression=zipfile.ZIP_DEFLATED,
        ) as dst_zip:
            for item in src_zip.infolist():
                data = src_zip.read(item.filename)

                if item.filename == "word/document.xml":
                    data = patched_document_xml

                elif item.filename in replacements:
                    data = replacements[item.filename]

                dst_zip.writestr(item, data)

# =========================================================
# WINDOWS SAFE FILE NAME + KHÔNG GHI ĐÈ
# =========================================================


def sanitize_file_name(name):
    name = str(name).strip()
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    name = name.rstrip(". ")

    if not name:
        name = "Untitled"

    # Tránh path quá dài trên Windows
    return name[:150]


def unique_output_file(output_dir, title):
    safe_title = sanitize_file_name(title)
    base_name = f"FAQ ChatGPT - {safe_title}"
    candidate = os.path.join(output_dir, base_name + ".docx")

    if not os.path.exists(candidate):
        return candidate

    counter = 1

    while True:
        candidate = os.path.join(
            output_dir,
            f"{base_name}_{counter}.docx",
        )

        if not os.path.exists(candidate):
            return candidate

        counter += 1


# =========================================================
# ĐỌC EXCEL
# =========================================================


def read_jobs(excel_file):
    workbook = load_workbook(excel_file)
    sheet = workbook.active
    jobs = []

    for row in range(START_ROW, sheet.max_row + 1):
        title = sheet.cell(row=row, column=1).value
        link_cell = sheet.cell(row=row, column=2)
        link_text = link_cell.value

        if not title:
            continue

        if not link_text and link_cell.hyperlink:
            link_text = link_cell.hyperlink.target

        links = extract_links(link_text)

        jobs.append(
            {
                "row": row,
                "title": str(title).strip(),
                "links": links,
            }
        )

    return workbook, sheet, jobs


# =========================================================
# MAIN
# =========================================================
# =========================================================
# CLI / TOOL INTEGRATION
# =========================================================

def save_result_workbook(workbook, result_excel):
    """Lưu Excel qua file tạm để không làm hỏng kết quả trước nếu bị gián đoạn."""
    dest = Path(result_excel)
    dest.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(prefix=".faq_result_", suffix=".xlsx", dir=str(dest.parent))
    os.close(handle)
    try:
        workbook.save(temporary)
        os.replace(temporary, dest)
    finally:
        if os.path.isfile(temporary):
            os.unlink(temporary)


def save_generated_docx(template_file, images, output_file):
    """Không để lại DOCX hỏng/thiếu ảnh nếu đang ghi mà có lỗi."""
    dest = Path(output_file)
    handle, temporary = tempfile.mkstemp(prefix=".faq_build_", suffix=".docx", dir=str(dest.parent))
    os.close(handle)
    try:
        build_docx_from_template(template_file, images, temporary)
        if not zipfile.is_zipfile(temporary):
            raise RuntimeError("DOCX được tạo không phải ZIP hợp lệ")
        os.replace(temporary, dest)
    finally:
        if os.path.isfile(temporary):
            os.unlink(temporary)


def load_previous_successes(result_excel, jobs, template_file):
    """Giữ những DOCX đã tạo ở lần chạy trước nếu input và file vẫn khớp.

    Không sử dụng tên file dự đoán: lấy đường dẫn thực từ workbook kết quả.
    Nếu template mới hơn file DOCX thì không reuse.
    """
    completed = {}
    if not RESUME_COMPLETED or not os.path.isfile(result_excel):
        return completed
    try:
        old = load_workbook(result_excel, read_only=True, data_only=True)
        try:
            sheet = old.active
            template_mtime = os.path.getmtime(template_file)
            for job in jobs:
                row = job["row"]
                prior_title = sheet.cell(row, 1).value
                prior_links = extract_links(sheet.cell(row, 2).value)
                filepath = str(sheet.cell(row, 3).value or "")
                prior_status = str(sheet.cell(row, 5).value or "")
                if prior_title is None or str(prior_title).strip() != job["title"]:
                    continue
                if prior_links != job["links"] or prior_status != "OK":
                    continue
                if os.path.isfile(filepath) and os.path.getsize(filepath) > 0 and os.path.getmtime(filepath) >= template_mtime and zipfile.is_zipfile(filepath):
                    completed[row] = filepath
        finally:
            old.close()
    except Exception as exc:
        print(f"Cảnh báo: không thể đọc kết quả trước để Resume: {exc}", flush=True)
    return completed


EVENT_PREFIX = "@@FAQ_EVENT@@"


def emit_event(event_type, **payload):
    """Structured event consumed by the Qt page; also harmless in console mode."""
    data = {"type": event_type, **payload}
    print(EVENT_PREFIX + json.dumps(data, ensure_ascii=False), flush=True)


def parse_arguments(argv=None):
    parser = argparse.ArgumentParser(
        description="Tạo FAQ ChatGPT DOCX từ Excel + template DOCX + link ảnh ibb.co/prnt.sc."
    )
    parser.add_argument("excel_file", help="Excel: cột A = tiêu đề, cột B = danh sách link ảnh")
    parser.add_argument("template_file", help="Template DOCX có sẵn các vị trí ảnh")
    parser.add_argument("output_dir", help="Thư mục chứa DOCX được sinh ra")
    parser.add_argument("--max-workers", type=int, default=2, help="Số ảnh tải song song, mặc định 2")
    parser.add_argument("--per-image-retry", type=int, default=2, help="Retry cho từng ảnh, mặc định 2")
    parser.add_argument("--failed-round-retry", type=int, default=1, help="Số vòng retry các ảnh còn lỗi, mặc định 1")
    parser.add_argument("--retry-delay", type=float, default=2.0, help="Độ trễ retry cơ sở (giây), mặc định 2")
    parser.add_argument(
        "--allow-fewer-images",
        action="store_true",
        help="Cho phép số link ít hơn số slot ảnh trong template (chỉ thay các ảnh đầu tiên)",
    )
    parser.add_argument("--request-interval", type=float, default=1.0,
                        help="Khoảng cách tối thiểu giữa các request đến cùng dịch vụ ảnh, giây")
    parser.add_argument("--max-rate-limit-wait", type=float, default=90.0,
                        help="Nếu máy chủ yêu cầu chờ lâu hơn mức này, dừng an toàn")
    parser.add_argument("--no-image-cache", action="store_true", help="Không dùng cache ảnh trên ổ cứng")
    parser.add_argument("--keep-image-cache", action="store_true",
                        help="Giữ cache sau khi hoàn tất (mặc định tự xóa khi đủ DOCX thành công)")
    parser.add_argument("--cache-max-mb", type=int, default=1024,
                        help="Dung lượng cache tối đa, mặc định 1024 MB")
    parser.add_argument("--no-resume", action="store_true", help="Tạo lại cả những DOCX đã hoàn tất")
    parser.add_argument("--stop-file", default="", help="File yêu cầu dừng do giao diện tạo")
    return parser.parse_args(argv)


def main(argv=None):
    global EXCEL_FILE, TEMPLATE_FILE, OUTPUT_DIR
    global MAX_WORKERS, PER_IMAGE_RETRY, FAILED_ROUND_RETRY, RETRY_DELAY
    global REQUIRE_EXACT_IMAGE_COUNT, REQUEST_INTERVAL, MAX_RATE_LIMIT_WAIT
    global USE_IMAGE_CACHE, RESUME_COMPLETED, STOP_FILE, GOVERNOR, IMAGE_CACHE
    global DELETE_CACHE_ON_SUCCESS, CACHE_MAX_MB, DOWNLOAD_POOL

    args = parse_arguments(argv)
    EXCEL_FILE = os.path.abspath(args.excel_file)
    TEMPLATE_FILE = os.path.abspath(args.template_file)
    OUTPUT_DIR = os.path.abspath(args.output_dir)
    MAX_WORKERS = max(1, int(args.max_workers))
    PER_IMAGE_RETRY = max(1, int(args.per_image_retry))
    FAILED_ROUND_RETRY = max(0, int(args.failed_round_retry))
    RETRY_DELAY = max(0.0, float(args.retry_delay))
    REQUIRE_EXACT_IMAGE_COUNT = not bool(args.allow_fewer_images)
    REQUEST_INTERVAL = max(0.0, float(args.request_interval))
    MAX_RATE_LIMIT_WAIT = max(0.0, float(args.max_rate_limit_wait))
    USE_IMAGE_CACHE = not bool(args.no_image_cache)
    RESUME_COMPLETED = not bool(args.no_resume)
    DELETE_CACHE_ON_SUCCESS = not bool(args.keep_image_cache)
    CACHE_MAX_MB = max(1, int(args.cache_max_mb))
    STOP_FILE = str(Path(args.stop_file or (Path(OUTPUT_DIR) / ".faq_docx_stop.request")).resolve())
    try:
        Path(STOP_FILE).unlink(missing_ok=True)
    except OSError:
        pass
    GOVERNOR = RequestGovernor(REQUEST_INTERVAL, stop_requested)
    IMAGE_CACHE = ImageDiskCache(Path(OUTPUT_DIR) / ".faq_image_cache", max_cache_mb=CACHE_MAX_MB) if USE_IMAGE_CACHE else None

    print()
    print("=" * 72)
    print("EXCEL -> FAQ CHATGPT DOCX GENERATOR")
    print("=" * 72)

    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"Không tìm thấy Excel: {EXCEL_FILE}")

    if not os.path.exists(TEMPLATE_FILE):
        raise FileNotFoundError(f"Không tìm thấy template DOCX: {TEMPLATE_FILE}")

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    template_image_count = len(get_template_image_targets(TEMPLATE_FILE))

    print(f"Excel          : {EXCEL_FILE}")
    print(f"Template       : {TEMPLATE_FILE}")
    print(f"Output         : {OUTPUT_DIR}")
    print(f"Ảnh/template   : {template_image_count}")
    print("Dữ liệu Excel  : từ dòng 2 (dòng 1 = tiêu đề)")
    print(f"Tải song song  : {MAX_WORKERS} ảnh")
    print(f"Giãn request   : {REQUEST_INTERVAL}s / dịch vụ ảnh")
    print(f"Cache ảnh      : {'Bật' if USE_IMAGE_CACHE else 'Tắt'}")
    print(f"Giới hạn cache : {CACHE_MAX_MB} MB")
    print(f"Dọn cache      : {'Sau khi hoàn tất 100% không lỗi' if DELETE_CACHE_ON_SUCCESS else 'Giữ nguyên'}")
    print(f"Resume DOCX    : {'Bật' if RESUME_COMPLETED else 'Tắt'}")
    print(f"Retry/ảnh      : {PER_IMAGE_RETRY}")
    print(f"Retry vòng lỗi : {FAILED_ROUND_RETRY}")
    print(f"Đúng số ảnh    : {'Có' if REQUIRE_EXACT_IMAGE_COUNT else 'Không'}")

    workbook, sheet, jobs = read_jobs(EXCEL_FILE)

    print(f"Số job         : {len(jobs)}")
    print()

    result_excel = os.path.splitext(EXCEL_FILE)[0] + "_doc_result.xlsx"
    previous_successes = load_previous_successes(result_excel, jobs, TEMPLATE_FILE)
    if previous_successes:
        print(f"Resume: tìm thấy {len(previous_successes)} DOCX đã hoàn tất", flush=True)
    emit_event(
        "ready",
        total_jobs=len(jobs),
        template_image_count=template_image_count,
        result_excel=result_excel,
        output_dir=OUTPUT_DIR,
    )

    ok_count = 0
    error_count = 0
    paused_reason = ""
    stop_reason = ""

    # Chỉ tạo MAX_WORKERS session và tái sử dụng xuyên suốt 100 DOCX.
    try:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            DOWNLOAD_POOL = executor
            # Dòng 1 là header; ghi kết quả C/D/E cùng dòng dữ liệu từ dòng 2 trở đi.
            for job_no, job in enumerate(jobs, start=1):
                if stop_requested():
                    stop_reason = "Đã nhận yêu cầu dừng từ giao diện."
                    break
                row = job["row"]
                title = job["title"]
                links = job["links"]

                print("=" * 72)
                print(f"JOB {job_no}/{len(jobs)}")
                print(f"Tiêu đề: {title}")
                print(f"Số link: {len(links)}")
                print("=" * 72)
                emit_event(
                    "job_started",
                    job_no=job_no,
                    total_jobs=len(jobs),
                    row=row,
                    title=title,
                    link_count=len(links),
                )

                try:
                    if row in previous_successes:
                        output_file = previous_successes[row]
                        print(f"   -> RESUME: giữ DOCX cũ {output_file}", flush=True)
                        sheet.cell(row=row, column=3, value=output_file)
                        sheet.cell(row=row, column=4, value=len(links))
                        sheet.cell(row=row, column=5, value="OK")
                        ok_count += 1
                        emit_event("job_done", job_no=job_no, total_jobs=len(jobs), row=row,
                                   title=title, link_count=len(links), output_file=output_file, resumed=True)
                        save_result_workbook(workbook, result_excel)
                        print()
                        continue
                    if REQUIRE_EXACT_IMAGE_COUNT and len(links) != template_image_count:
                        raise RuntimeError(
                            f"Cần đúng {template_image_count} link nhưng đang có {len(links)}."
                        )

                    if not links:
                        raise RuntimeError("Không tìm thấy link ibb.co / prnt.sc trong cột B.")

                    images = download_all_images(links)
                    output_file = unique_output_file(OUTPUT_DIR, title)
                    save_generated_docx(TEMPLATE_FILE, images, output_file)

                    print(f"   -> ĐÃ TẠO: {output_file}")
                    sheet.cell(row=row, column=3, value=output_file)
                    sheet.cell(row=row, column=4, value=len(links))
                    sheet.cell(row=row, column=5, value="OK")
                    ok_count += 1
                    emit_event(
                        "job_done",
                        job_no=job_no,
                        total_jobs=len(jobs),
                        row=row,
                        title=title,
                        link_count=len(links),
                        output_file=output_file,
                    )

                except (RateLimitPaused, StopRequested) as exc:
                    paused_reason = str(exc) if isinstance(exc, RateLimitPaused) else ""
                    stop_reason = str(exc) if isinstance(exc, StopRequested) else ""
                    error = "TẠM DỪNG: " + str(exc)
                    print(f"   -> {error}", flush=True)
                    sheet.cell(row=row, column=3, value="")
                    sheet.cell(row=row, column=4, value=len(links))
                    sheet.cell(row=row, column=5, value=error[:30000])
                    save_result_workbook(workbook, result_excel)
                    emit_event("paused", job_no=job_no, row=row, reason=error,
                               result_excel=result_excel)
                    break
                except Exception as exc:
                    error = str(exc)
                    print(f"   -> ERROR: {error}")
                    sheet.cell(row=row, column=3, value="")
                    sheet.cell(row=row, column=4, value=len(links))
                    sheet.cell(row=row, column=5, value="ERROR: " + error)
                    error_count += 1
                    emit_event(
                        "job_error",
                        job_no=job_no,
                        total_jobs=len(jobs),
                        row=row,
                        title=title,
                        link_count=len(links),
                        error=error,
                    )

                # Save sau từng job: nếu dừng giữa chừng vẫn còn log/kết quả đã làm.
                save_result_workbook(workbook, result_excel)
                print()

    finally:
        DOWNLOAD_POOL = None
        close_download_sessions()

    save_result_workbook(workbook, result_excel)

    if paused_reason or stop_reason:
        print("DỪNG AN TOÀN: " + (paused_reason or stop_reason), flush=True)
        emit_event("finished", total_jobs=len(jobs), ok_count=ok_count,
                   error_count=error_count, result_excel=result_excel,
                   output_dir=OUTPUT_DIR, paused=True,
                   reason=paused_reason or stop_reason)
        return 3 if paused_reason else 130

    print("=" * 72)
    print("HOÀN TẤT")
    print("=" * 72)
    print(f"DOCX output : {OUTPUT_DIR}")
    print(f"Excel result: {result_excel}")
    print(f"OK           : {ok_count}")
    print(f"Lỗi          : {error_count}")
    print()

    # Chỉ xóa cache nếu TOÀN BỘ job đã thành công. Khi có lỗi, quota,
    # dừng hoặc mất điện: giữ cache để Resume, không tải lại 1000 ảnh.
    if error_count == 0 and ok_count == len(jobs) and DELETE_CACHE_ON_SUCCESS:
        try:
            count, bytes_deleted = ImageDiskCache(Path(OUTPUT_DIR) / ".faq_image_cache").clear()
            print(f"ĐÃ DỌN CACHE: {count} ảnh, {bytes_deleted / 1048576:.1f} MB", flush=True)
            emit_event("cache_cleaned", count=count, bytes_deleted=bytes_deleted)
        except Exception as exc:
            print(f"CẢNH BÁO: Chưa dọn được cache: {exc}", flush=True)
    elif error_count or ok_count < len(jobs):
        print("Giữ cache ảnh vì còn DOCX lỗi; có thể sửa lỗi và chạy Resume.", flush=True)

    emit_event(
        "finished",
        total_jobs=len(jobs),
        ok_count=ok_count,
        error_count=error_count,
        result_excel=result_excel,
        output_dir=OUTPUT_DIR,
    )
    return 0 if error_count == 0 else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print()
        print("=" * 72)
        print("LỖI CHƯƠNG TRÌNH")
        print("=" * 72)
        print(str(exc))
        print()
        emit_event("fatal_error", error=str(exc))
        raise SystemExit(2)
