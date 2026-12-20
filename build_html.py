# -*- coding: utf-8 -*-
"""
HTML 教学课件构建工具

普通模式：
    python build_html.py

HTML + PPTX 模式：
    python build_html.py --ppt

功能：
1. 读取 source.html 和 images.json
2. 下载远程图片并检查格式、尺寸和完整性
3. SHA256 校验
4. Base64 编码和回验
5. 将图片嵌入 HTML
6. 下载失败时在原位置显示原始网址
7. 支持 img src、data-image-id、srcset、poster、CSS url()
8. 自动生成带标题和时间戳的 HTML
9. --ppt 时每10页拆分一个 HTML
10. 使用 Playwright 自动打开 SlideBeaver 转换
11. 使用 Windows PowerPoint COM 合并 PPTX
12. 检查每段 PPTX 和最终 PPTX 的页数
"""

import re
import os
import sys
import json
import base64
import hashlib
import html as html_lib
import ipaddress
import socket
import shutil
import subprocess
import zipfile
import argparse

from pathlib import Path
from datetime import datetime
from urllib.parse import urlparse, urljoin
from io import BytesIO

import requests
from PIL import Image


# ============================================================
# 一、目录配置
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

SOURCE_HTML = BASE_DIR / "source.html"
IMAGES_JSON = BASE_DIR / "images.json"

IMAGE_DIR = BASE_DIR / "images"
OUTPUT_DIR = BASE_DIR / "output"
URL_CACHE_FILE = IMAGE_DIR / "url_cache.json"
URL_CACHE = {}
FORCE_REFRESH_IMAGES = False

SLIDEBEAVER_URL = "https://www.html-to-pptx.com/editor"

MAX_SIZE = 15 * 1024 * 1024
MAX_PIXELS = 40_000_000

MAX_REDIRECTS = 5
REQUEST_TIMEOUT = (10, 30)

PAGES_PER_HTML = 10

ALLOWED_FORMATS = {
    "JPEG": "image/jpeg",
    "PNG": "image/png",
    "WEBP": "image/webp",
    "GIF": "image/gif",
}

REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 "
        "(KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
}


# ============================================================
# 二、正则表达式
# ============================================================

IMG_TAG_RE = re.compile(
    r"<img\b[^>]*?/?>",
    re.IGNORECASE | re.DOTALL
)

SRC_ATTR_RE = re.compile(
    r"""(\bsrc\s*=\s*)(?:"([^"]*)"|'([^']*)'|([^\s>]+))""",
    re.IGNORECASE
)

SRCSET_ATTR_RE = re.compile(
    r"""(\bsrcset\s*=\s*)(["'])(.*?)\2""",
    re.IGNORECASE | re.DOTALL
)

URL_IN_SRCSET_RE = re.compile(
    r"https?://[^\s,]+",
    re.IGNORECASE
)

POSTER_ATTR_RE = re.compile(
    r"""(\bposter\s*=\s*)(["'])(https?://[^"']+)\2""",
    re.IGNORECASE
)

# 不使用 re.VERBOSE，避免 HTML 实体中的 # 被解释为注释
CSS_URL_RE = re.compile(
    r"""url\(\s*(?:["']|&quot;|&#39;|&#x27;)?\s*(https?://[^"'\)\s]+?)\s*(?:["']|&quot;|&#39;|&#x27;)?\s*\)""",
    re.IGNORECASE
)

STYLE_BLOCK_RE = re.compile(
    r"""(<style\b[^>]*>)(.*?)(</style>)""",
    re.IGNORECASE | re.DOTALL
)

STYLE_ATTR_RE = re.compile(
    r"""(\bstyle\s*=\s*)(["'])(.*?)\2""",
    re.IGNORECASE | re.DOTALL
)

DATA_IMAGE_ID_RE = re.compile(
    r"""\bdata-image-id\s*=\s*(["'])(.*?)\1""",
    re.IGNORECASE | re.DOTALL
)


# ============================================================
# 三、基础工具
# ============================================================

def safe_filename(name):

    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    name = re.sub(r"\s+", "_", name)
    name = name.strip("._ ")

    return name[:60] if name else "教学课件"


def get_cover_title(source):

    match = re.search(
        r"<h1\b[^>]*>(.*?)</h1>",
        source,
        re.IGNORECASE | re.DOTALL
    )

    if match:

        title = re.sub(r"<[^>]+>", "", match.group(1))
        title = html_lib.unescape(title).strip()

        if title:
            return safe_filename(title)

    match = re.search(
        r"<title\b[^>]*>(.*?)</title>",
        source,
        re.IGNORECASE | re.DOTALL
    )

    if match:

        title = html_lib.unescape(match.group(1)).strip()

        if title:
            return safe_filename(title)

    return "教学课件"


def unique_path(path):

    path = Path(path)

    if not path.exists():
        return path

    index = 2

    while True:

        candidate = path.with_name(
            f"{path.stem}_{index}{path.suffix}"
        )

        if not candidate.exists():
            return candidate

        index += 1


def write_json(path, data):

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    temp = path.with_suffix(path.suffix + ".tmp")

    temp.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

    temp.replace(path)


# ============================================================
# 四、URL 安全检查
# ============================================================

def validate_url(url):

    try:

        parsed = urlparse(url)

        if parsed.scheme.lower() != "https":
            return False, "只允许 HTTPS 图片地址"

        if not parsed.hostname:
            return False, "URL 缺少主机名"

        if parsed.username or parsed.password:
            return False, "不允许带账号密码的 URL"

        if parsed.port not in (None, 443):
            return False, "不允许非标准 HTTPS 端口"

        host = parsed.hostname.lower().rstrip(".")

        forbidden = {
            "localhost",
            "metadata",
            "metadata.google.internal",
            "instance-data",
        }

        if host in forbidden:
            return False, "禁止访问本机或云元数据地址"

        if host.endswith(".localhost") or host.endswith(".local"):
            return False, "禁止访问本地网络域名"

        try:

            ip = ipaddress.ip_address(host)

            if not ip.is_global:
                return False, "禁止访问非公网 IP"

        except ValueError:

            addresses = socket.getaddrinfo(
                host,
                443,
                type=socket.SOCK_STREAM
            )

            if not addresses:
                return False, "域名无法解析"

            for address in addresses:

                ip = ipaddress.ip_address(address[4][0])

                if not ip.is_global:
                    return False, f"域名解析到非公网 IP：{ip}"

        return True, ""

    except Exception as exc:

        return False, f"URL 检查失败：{exc}"


# ============================================================
# 五、下载图片
# ============================================================

def download_content(url):

    session = requests.Session()
    session.trust_env = True

    current_url = url

    try:

        for redirect_count in range(MAX_REDIRECTS + 1):

            valid, reason = validate_url(current_url)

            if not valid:
                raise ValueError(reason)

            parsed = urlparse(current_url)

            headers = dict(REQUEST_HEADERS)

            headers["Referer"] = (
                f"{parsed.scheme}://{parsed.netloc}/"
            )

            response = session.get(
                current_url,
                headers=headers,
                timeout=REQUEST_TIMEOUT,
                allow_redirects=False,
                stream=True
            )

            if response.status_code in (301, 302, 303, 307, 308):

                location = response.headers.get("Location")
                response.close()

                if not location:
                    raise ValueError("重定向缺少 Location")

                if redirect_count >= MAX_REDIRECTS:
                    raise ValueError("重定向次数超过限制")

                current_url = urljoin(current_url, location)
                continue

            if response.status_code != 200:

                status = response.status_code
                response.close()

                raise ValueError(f"HTTP 状态码：{status}")

            content = bytearray()

            for chunk in response.iter_content(
                chunk_size=64 * 1024
            ):

                if not chunk:
                    continue

                content.extend(chunk)

                if len(content) > MAX_SIZE:

                    response.close()
                    raise ValueError("图片超过15MB限制")

            content_type = response.headers.get(
                "Content-Type",
                ""
            )

            response.close()

            if not content:
                raise ValueError("服务器返回空文件")

            return bytes(content), content_type

        raise ValueError("重定向处理失败")

    finally:

        session.close()


# ============================================================
# 六、图片检查和 Base64
# ============================================================

def load_url_cache():
    """读取跨运行持久化的 URL -> 本地图片缓存。"""
    global URL_CACHE
    if not URL_CACHE_FILE.exists():
        URL_CACHE = {}
        return
    try:
        data = json.loads(URL_CACHE_FILE.read_text(encoding="utf-8"))
        URL_CACHE = data if isinstance(data, dict) else {}
    except Exception as exc:
        print(f"[警告] 图片缓存索引无法读取，将重新建立：{exc}")
        URL_CACHE = {}


def save_url_cache():
    write_json(URL_CACHE_FILE, URL_CACHE)


def build_cached_result(url, record):
    """验证缓存文件后重建与下载结果兼容的资源对象；缓存无效返回 None。"""
    try:
        filename = record.get("saved_as")
        if not filename:
            return None
        # 只允许缓存文件位于 images 目录内，避免索引路径穿越。
        image_path = (IMAGE_DIR / filename).resolve()
        if image_path.parent != IMAGE_DIR.resolve() or not image_path.is_file():
            return None
        content = image_path.read_bytes()
        if not content or len(content) > MAX_SIZE:
            return None
        sha = hashlib.sha256(content).hexdigest()
        if sha != record.get("sha256"):
            return None
        img = Image.open(BytesIO(content))
        fmt = img.format
        if fmt not in ALLOWED_FORMATS:
            return None
        width, height = img.size
        if width <= 0 or height <= 0 or width * height > MAX_PIXELS:
            return None
        img.verify()
        img2 = Image.open(BytesIO(content))
        img2.load()
        mime = ALLOWED_FORMATS[fmt]
        b64 = base64.b64encode(content).decode("ascii")
        if base64.b64decode(b64) != content:
            return None
        return {
            "url": url,
            "status": "success",
            "reason": "",
            "content_type": record.get("content_type", ""),
            "format": fmt,
            "mime_type": mime,
            "width": width,
            "height": height,
            "size_bytes": len(content),
            "sha256": sha,
            "base64_verified": True,
            "saved_as": filename,
            "local_path": str(image_path),
            "data_uri": f"data:{mime};base64,{b64}",
            "from_cache": True,
        }
    except Exception:
        return None


def fetch_image(url):

    result = {
        "url": url,
        "status": "failed",
        "reason": "",
        "content_type": "",
        "format": None,
        "mime_type": None,
        "width": None,
        "height": None,
        "size_bytes": None,
        "sha256": None,
        "base64_verified": False,
        "saved_as": None,
        "local_path": None,
    }

    try:

        if not FORCE_REFRESH_IMAGES:
            cached_record = URL_CACHE.get(url)
            if isinstance(cached_record, dict):
                cached_result = build_cached_result(url, cached_record)
                if cached_result is not None:
                    print(f"[缓存命中] {cached_result['saved_as']}（不重复下载）")
                    return cached_result
                print("[缓存失效] 本地图片不存在或校验失败，准备重新下载")

        content, content_type = download_content(url)

        result["content_type"] = content_type
        result["size_bytes"] = len(content)

        img = Image.open(BytesIO(content))

        fmt = img.format

        if fmt not in ALLOWED_FORMATS:
            raise ValueError(f"不支持的图片格式：{fmt}")

        width, height = img.size

        if width <= 0 or height <= 0:
            raise ValueError("图片尺寸无效")

        if width * height > MAX_PIXELS:
            raise ValueError(
                f"图片像素过大：{width}x{height}"
            )

        img.verify()

        img2 = Image.open(BytesIO(content))
        img2.load()

        mime = ALLOWED_FORMATS[fmt]

        result["format"] = fmt
        result["mime_type"] = mime
        result["width"] = width
        result["height"] = height

        sha = hashlib.sha256(content).hexdigest()

        result["sha256"] = sha

        b64 = base64.b64encode(content).decode("ascii")

        if base64.b64decode(b64) != content:
            raise ValueError("Base64 回验失败")

        result["base64_verified"] = True

        ext = "jpg" if fmt == "JPEG" else fmt.lower()

        filename = f"{sha[:16]}.{ext}"

        save_path = IMAGE_DIR / filename

        save_path.parent.mkdir(parents=True, exist_ok=True)
        save_path.write_bytes(content)

        result["saved_as"] = filename
        result["local_path"] = str(save_path)

        result["status"] = "success"

        result["data_uri"] = (
            f"data:{mime};base64,{b64}"
        )
        result["from_cache"] = False

        URL_CACHE[url] = {
            "saved_as": filename,
            "sha256": sha,
            "format": fmt,
            "mime_type": mime,
            "width": width,
            "height": height,
            "size_bytes": len(content),
            "content_type": content_type,
            "cached_at": datetime.now().isoformat(timespec="seconds"),
        }
        save_url_cache()

        return result

    except Exception as exc:

        result["reason"] = str(exc)

        return result


# ============================================================
# 七、图片资源缓存
# ============================================================

def get_resource(url, cache, report_images, source):

    url = url.strip()

    if url not in cache:

        print(f"[下载] {url}")

        cache[url] = fetch_image(url)

        result = cache[url]
        result["source"] = source

        report_images.append({
            key: value
            for key, value in result.items()
            if key != "data_uri"
        })

        if result["status"] == "success":

            print(
                f"[成功] {result['format']} "
                f"{result['width']}x{result['height']}"
            )

        else:

            print(f"[失败] {result['reason']}")

    return cache[url]


# ============================================================
# 八、读取 images.json
# ============================================================

def load_manifest():

    if not IMAGES_JSON.exists():

        raise FileNotFoundError(
            f"找不到图片清单：{IMAGES_JSON}"
        )

    data = json.loads(
        IMAGES_JSON.read_text(encoding="utf-8")
    )

    if isinstance(data, list):

        image_list = data

    elif isinstance(data, dict):

        image_list = data.get("images", [])

    else:

        raise ValueError("images.json 格式不正确")

    if not isinstance(image_list, list):
        raise ValueError("images 必须是数组")

    manifest = {}

    for item in image_list:

        if not isinstance(item, dict):
            raise ValueError("图片清单项目必须是对象")

        image_id = item.get("image_id")
        url = item.get("url")

        if not isinstance(image_id, str) or not image_id.strip():
            raise ValueError("存在无效 image_id")

        if not isinstance(url, str) or not url.strip():
            raise ValueError(f"{image_id} 缺少图片 URL")

        image_id = image_id.strip()

        if image_id in manifest:
            raise ValueError(f"图片编号重复：{image_id}")

        manifest[image_id] = item

    return manifest


# ============================================================
# 九、图片失败时显示原始网址
# ============================================================

def make_url_fallback(url, alt="图片"):

    safe_url = html_lib.escape(url, quote=True)
    safe_alt = html_lib.escape(alt or "图片")

    if url:

        link = (
            f'<a href="{safe_url}" target="_blank" '
            f'rel="noopener">{safe_url}</a>'
        )

    else:

        link = "请检查 images.json 中的图片编号"

    return (
        '<div class="image-download-fallback">'
        f'<strong>{safe_alt}加载失败</strong>'
        '<div>原始图片地址：</div>'
        f'{link}'
        '</div>'
    )


# ============================================================
# 十、处理 img 标签
# ============================================================

def process_img_tag(
    tag,
    manifest,
    cache,
    report_images,
    match_report
):

    id_match = DATA_IMAGE_ID_RE.search(tag)

    if id_match:

        image_id = id_match.group(2).strip()

        match_report["used_ids"].add(image_id)

        if image_id not in manifest:

            match_report["missing_ids"].add(image_id)

            return make_url_fallback(
                "",
                f"图片编号不存在：{image_id}"
            )

        url = manifest[image_id]["url"].strip()

        result = get_resource(
            url,
            cache,
            report_images,
            f"manifest:{image_id}"
        )

        if result["status"] != "success":

            match_report["failed_ids"].add(image_id)

            return make_url_fallback(
                url,
                image_id
            )

        tag = DATA_IMAGE_ID_RE.sub(
            "",
            tag,
            count=1
        )

        data_uri = result["data_uri"]

        if SRC_ATTR_RE.search(tag):

            tag = SRC_ATTR_RE.sub(
                lambda m: m.group(1) + '"' + data_uri + '"',
                tag,
                count=1
            )

        else:

            pos = tag.rfind(">")

            tag = (
                tag[:pos]
                + ' src="' + data_uri + '"'
                + tag[pos:]
            )

    src_match = SRC_ATTR_RE.search(tag)

    if src_match:

        url = (
            src_match.group(2)
            or src_match.group(3)
            or src_match.group(4)
            or ""
        )

        if url.lower().startswith("https://"):

            result = get_resource(
                url,
                cache,
                report_images,
                "img-src"
            )

            if result["status"] == "success":

                tag = SRC_ATTR_RE.sub(
                    lambda m: (
                        m.group(1)
                        + '"'
                        + result["data_uri"]
                        + '"'
                    ),
                    tag,
                    count=1
                )

            else:

                alt_match = re.search(
                    r"""\balt\s*=\s*["']([^"']*)["']""",
                    tag,
                    re.IGNORECASE
                )

                alt = (
                    alt_match.group(1)
                    if alt_match
                    else "图片"
                )

                return make_url_fallback(url, alt)

    return tag


# ============================================================
# 十一、处理 srcset
# ============================================================

def process_srcset(html, cache, report_images):

    def attr_replace(match):

        prefix = match.group(1)
        quote = match.group(2)
        value = match.group(3)

        def url_replace(url_match):

            url = url_match.group(0)

            result = get_resource(
                url,
                cache,
                report_images,
                "srcset"
            )

            if result["status"] == "success":
                return result["data_uri"]

            return url

        value = URL_IN_SRCSET_RE.sub(
            url_replace,
            value
        )

        return prefix + quote + value + quote

    return SRCSET_ATTR_RE.sub(attr_replace, html)


# ============================================================
# 十二、处理 poster
# ============================================================

def process_poster(html, cache, report_images):

    def replace(match):

        prefix = match.group(1)
        quote = match.group(2)
        url = match.group(3)

        result = get_resource(
            url,
            cache,
            report_images,
            "poster"
        )

        value = (
            result["data_uri"]
            if result["status"] == "success"
            else url
        )

        return prefix + quote + value + quote

    return POSTER_ATTR_RE.sub(replace, html)


# ============================================================
# 十三、处理 CSS url()
# ============================================================

def process_css_urls(css, cache, report_images):

    def replace(match):

        url = match.group(1)

        result = get_resource(
            url,
            cache,
            report_images,
            "css-url"
        )

        if result["status"] == "success":

            return f'url("{result["data_uri"]}")'

        return match.group(0)

    return CSS_URL_RE.sub(replace, css)


def process_css_scope(html, cache, report_images):

    def block_replace(match):

        return (
            match.group(1)
            + process_css_urls(
                match.group(2),
                cache,
                report_images
            )
            + match.group(3)
        )

    html = STYLE_BLOCK_RE.sub(
        block_replace,
        html
    )

    def attr_replace(match):

        return (
            match.group(1)
            + match.group(2)
            + process_css_urls(
                match.group(3),
                cache,
                report_images
            )
            + match.group(2)
        )

    return STYLE_ATTR_RE.sub(attr_replace, html)


# ============================================================
# 十四、构建最终 HTML
# ============================================================

def build_html():

    print("\n" + "=" * 60)
    print("第一阶段：HTML 图片下载和嵌入")
    print("=" * 60)

    if not SOURCE_HTML.exists():

        raise FileNotFoundError(
            f"找不到源 HTML：{SOURCE_HTML}"
        )

    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    load_url_cache()
    print(f"图片缓存索引：{URL_CACHE_FILE}")
    print(f"已有缓存记录：{len(URL_CACHE)} 条")

    source = SOURCE_HTML.read_text(
        encoding="utf-8"
    )

    manifest = load_manifest()

    print(f"图片清单数量：{len(manifest)}")

    cache = {}
    report_images = []

    match_report = {
        "used_ids": set(),
        "missing_ids": set(),
        "failed_ids": set(),
    }

    # 处理 img 标签
    pieces = []
    last = 0

    for match in IMG_TAG_RE.finditer(source):

        pieces.append(source[last:match.start()])

        pieces.append(
            process_img_tag(
                match.group(0),
                manifest,
                cache,
                report_images,
                match_report
            )
        )

        last = match.end()

    pieces.append(source[last:])

    source = "".join(pieces)

    # 处理其他图片资源
    source = process_srcset(
        source,
        cache,
        report_images
    )

    source = process_poster(
        source,
        cache,
        report_images
    )

    source = process_css_scope(
        source,
        cache,
        report_images
    )

    fallback_css = """
<style id="image-download-fallback-style">
.image-download-fallback {
    box-sizing: border-box;
    width: 100%;
    min-height: 100px;
    padding: 14px;
    border: 1px dashed #d97706;
    border-radius: 8px;
    background: #fff7ed;
    color: #92400e;
    font-size: 13px;
    overflow-wrap: anywhere;
}
.image-download-fallback a {
    color: #2563eb;
    text-decoration: underline;
}
</style>
"""

    if re.search(r"</head\s*>", source, re.IGNORECASE):

        source = re.sub(
            r"</head\s*>",
            lambda m: fallback_css + m.group(0),
            source,
            count=1,
            flags=re.IGNORECASE
        )

    else:

        source = fallback_css + source

    title = get_cover_title(source)

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    output_html = unique_path(
        OUTPUT_DIR
        / f"final_{title}_{timestamp}.html"
    )

    output_html.write_text(
        source,
        encoding="utf-8"
    )

    success = sum(
        1
        for item in cache.values()
        if item["status"] == "success"
    )

    failed = sum(
        1
        for item in cache.values()
        if item["status"] == "failed"
    )

    unused_ids = sorted(
        set(manifest.keys())
        - match_report["used_ids"]
    )

    remaining_ids = re.findall(
        r"""data-image-id\s*=\s*["']([^"']+)["']""",
        source,
        re.IGNORECASE
    )

    report = {
        "generated_at": datetime.now().isoformat(
            timespec="seconds"
        ),
        "source_html": str(SOURCE_HTML),
        "images_json": str(IMAGES_JSON),
        "output_html": str(output_html),
        "manifest_image_count": len(manifest),
        "total_remote_images": len(cache),
        "success": success,
        "failed": failed,
        "image_id_matching": {
            "used_ids": sorted(match_report["used_ids"]),
            "missing_ids": sorted(match_report["missing_ids"]),
            "failed_ids": sorted(match_report["failed_ids"]),
            "unused_ids": unused_ids,
        },
        "remaining_image_ids": remaining_ids,
        "images": report_images,
    }

    report_file = output_html.with_name(
        output_html.stem + "_download_report.json"
    )

    write_json(report_file, report)

    print("\nHTML 构建完成")
    print(f"图片清单数量：{len(manifest)}")
    print(f"实际下载数量：{len(cache)}")
    print(f"成功下载：{success}")
    print(f"下载失败：{failed}")
    print(f"编号匹配失败：{len(match_report['missing_ids'])}")
    print(f"编号对应图片下载失败：{len(match_report['failed_ids'])}")
    print(f"未使用图片编号：{len(unused_ids)}")
    print(f"残留图片编号：{len(remaining_ids)}")

    print(f"\n最终 HTML：{output_html}")
    print(f"下载报告：{report_file}")

    has_errors = (
        failed > 0
        or bool(match_report["missing_ids"])
        or bool(match_report["failed_ids"])
        or bool(remaining_ids)
    )

    return output_html, report, has_errors


# ============================================================
# 十五、识别幻灯片
# ============================================================

def find_slides(soup):
    """
    只识别 #stage 的直接子级 .slide。

    不再使用全页面通用选择器，避免把 .slide 内部的卡片、
    子区域或其他带 slide 类名的元素误判为独立幻灯片。
    """

    stage = soup.find(id="stage")

    if stage is None:
        raise RuntimeError(
            "没有找到 id='stage' 的幻灯片舞台。"
            "为避免错误拆分，已停止 PPTX 导出。"
        )

    slides = [
        node
        for node in stage.find_all(recursive=False)
        if getattr(node, "name", None)
        and "slide" in (node.get("class") or [])
    ]

    if not slides:
        raise RuntimeError(
            "没有找到 #stage 的直接子级 .slide。"
            "当前脚本要求课件结构为 #stage > .slide；"
            "不会猜测其他节点，以免再次拆乱布局。"
        )

    return slides, "#stage > .slide"


# ============================================================
# 十六、拆分 HTML
# ============================================================

def split_html(html_path, ppt_work_dir):
    """
    按每10页拆分 HTML，保留原始 head、CSS、JS、图片和幻灯片 DOM。

    关键修复：
    1. 只处理 #stage 的直接子级 .slide，不误删内部内容。
    2. 不再给所有幻灯片强制 display:flex。
    3. 普通幻灯片使用 display:block，封面 .slide.cover 保留 flex。
    4. 将绝对定位幻灯片改为固定 16:9 的文档流页面，避免重叠。
    5. 不改动原始最终 HTML，只生成 PPT 专用副本。
    """

    from bs4 import BeautifulSoup

    html_path = Path(html_path)
    ppt_work_dir = Path(ppt_work_dir)

    if not html_path.exists():
        raise FileNotFoundError(
            f"找不到待拆分 HTML：{html_path}"
        )

    original = html_path.read_text(encoding="utf-8")

    original_soup = BeautifulSoup(
        original,
        "html.parser"
    )

    slides, selector = find_slides(original_soup)
    total_pages = len(slides)

    print("\n" + "=" * 60)
    print("第二阶段：HTML 按每10页拆分")
    print("=" * 60)
    print(f"识别方式：{selector}")
    print(f"总页数：{total_pages}")

    html_dir = ppt_work_dir / "html_parts"
    html_dir.mkdir(parents=True, exist_ok=True)

    # 页面尺寸固定为 16:9。普通页恢复为文档流中的 block；
    # 封面如果原本依赖 flex 居中，则单独保留 flex。
    export_css = r"""
<style id="ppt-static-export-style">
html, body {
    width: auto !important;
    height: auto !important;
    min-height: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
    overflow: visible !important;
    background: #ffffff !important;
}
body {
    display: block !important;
}
#app {
    display: block !important;
    width: auto !important;
    height: auto !important;
    min-height: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
    overflow: visible !important;
}
#stage {
    display: block !important;
    position: static !important;
    width: 13.333333in !important;
    height: auto !important;
    min-height: 0 !important;
    max-width: none !important;
    aspect-ratio: auto !important;
    margin: 0 !important;
    padding: 0 !important;
    overflow: visible !important;
    border: 0 !important;
    border-radius: 0 !important;
    box-shadow: none !important;
}
#stage > .slide {
    display: block !important;
    position: relative !important;
    inset: auto !important;
    float: none !important;
    clear: both !important;
    box-sizing: border-box !important;
    width: 13.333333in !important;
    min-width: 13.333333in !important;
    max-width: 13.333333in !important;
    height: 7.5in !important;
    min-height: 7.5in !important;
    max-height: 7.5in !important;
    margin: 0 !important;
    page-break-after: always !important;
    break-after: page !important;
    overflow: hidden !important;
}
/* 封面可能使用 Flex 布局，不能一律覆盖为 block。 */
#stage > .slide.cover {
    display: flex !important;
}
/* 仅隐藏外围操作控件，不隐藏幻灯片内容。 */
#toolbar, #progress, #toc, #lightbox, #rotate {
    display: none !important;
}
@page {
    size: 13.333333in 7.5in;
    margin: 0;
}
@media print {
    html, body, #app {
        width: auto !important;
        height: auto !important;
        overflow: visible !important;
    }
    #stage {
        width: 13.333333in !important;
        height: auto !important;
        overflow: visible !important;
    }
    #stage > .slide {
        page-break-after: always !important;
        break-after: page !important;
    }
}
</style>
"""

    part_files = []

    for start in range(0, total_pages, PAGES_PER_HTML):

        end = min(start + PAGES_PER_HTML, total_pages)

        # 每一段都从原始 HTML 重新解析，互不影响。
        part_soup = BeautifulSoup(
            original,
            "html.parser"
        )

        part_slides, _ = find_slides(part_soup)
        keep_indexes = set(range(start, end))

        for index, slide in enumerate(part_slides):

            if index not in keep_indexes:
                slide.decompose()

            else:
                # 清除隐藏标记，避免源 HTML 中某页被标记为隐藏。
                slide.attrs.pop("hidden", None)
                slide.attrs.pop("aria-hidden", None)
                slide.attrs.pop("inert", None)

        head = part_soup.head

        if head is None:
            raise RuntimeError(
                "源 HTML 缺少 <head>，无法安全添加 PPT 导出样式。"
            )

        # 避免源文件已经含有同名样式时重复插入。
        old_export_style = part_soup.find(
            id="ppt-static-export-style"
        )

        if old_export_style:
            old_export_style.decompose()

        head.append(
            BeautifulSoup(export_css, "html.parser")
        )

        part_number = len(part_files) + 1

        filename = (
            f"part_{part_number:03d}_"
            f"pages_{start + 1:03d}-{end:03d}.html"
        )

        output_file = html_dir / filename

        output_file.write_text(
            "<!DOCTYPE html>\n" + str(part_soup),
            encoding="utf-8"
        )

        # 输出后重新解析，确认保留的幻灯片数量准确。
        check_soup = BeautifulSoup(
            output_file.read_text(encoding="utf-8"),
            "html.parser"
        )

        check_slides, _ = find_slides(check_soup)
        expected_pages = end - start

        if len(check_slides) != expected_pages:
            raise RuntimeError(
                f"拆分校验失败：{filename} 预期 {expected_pages} 页，"
                f"实际 {len(check_slides)} 页。"
            )

        # 检查本次注入的导出样式：普通幻灯片必须是 block，
        # 只有封面选择器可以被设置为 flex。
        export_style = check_soup.find(
            id="ppt-static-export-style"
        )
        if export_style is None:
            raise RuntimeError(
                f"拆分校验失败：{filename} 缺少 PPT 导出样式。"
            )

        export_css_text = export_style.get_text("\n")
        if "#stage > .slide {" not in export_css_text:
            raise RuntimeError(
                f"拆分校验失败：{filename} 缺少幻灯片布局规则。"
            )
        if "#stage > .slide.cover" not in export_css_text:
            raise RuntimeError(
                f"拆分校验失败：{filename} 缺少封面布局规则。"
            )
        if "#stage > .slide {\n    display: flex" in export_css_text:
            raise RuntimeError(
                f"拆分校验失败：{filename} 普通幻灯片被错误设置为 flex。"
            )

        part_files.append({
            "file": output_file,
            "part": part_number,
            "start_page": start + 1,
            "end_page": end,
            "expected_pages": expected_pages,
        })

        print(
            f"[拆分完成并校验] 第 {part_number} 段："
            f"第 {start + 1} - {end} 页，文件：{filename}"
        )

    print(f"拆分 HTML 数量：{len(part_files)}")
    print(f"拆分文件目录：{html_dir}")

    return total_pages, part_files


# ============================================================
# 十七、Playwright 转换 HTML 为 PPTX
# ============================================================

def convert_html_to_pptx(html_file, output_file):

    from playwright.sync_api import sync_playwright

    html_file = Path(html_file)
    output_file = Path(output_file)

    print(f"\n正在转换：{html_file.name}")

    with sync_playwright() as playwright:

        browser = playwright.chromium.launch(
            headless=False
        )

        context = browser.new_context(
            accept_downloads=True
        )

        page = context.new_page()

        try:

            page.goto(
                SLIDEBEAVER_URL,
                wait_until="domcontentloaded",
                timeout=90000
            )

            page.wait_for_timeout(2000)

            file_input = page.locator(
                'input[type="file"]'
            ).first

            if file_input.count() == 0:

                raise RuntimeError(
                    "网站没有找到文件上传控件，"
                    "可能是网页界面发生变化。"
                )

            file_input.set_input_files(
                str(html_file.resolve())
            )

            page.wait_for_timeout(5000)

            button_names = [
                re.compile(r"Export\s*PPTX", re.I),
                re.compile(r"Export.*PowerPoint", re.I),
                re.compile(r"Download\s*PPTX", re.I),
                re.compile(r"导出.*PPTX", re.I),
                re.compile(r"导出.*PowerPoint", re.I),
            ]

            export_button = None

            for name in button_names:

                locator = page.get_by_role(
                    "button",
                    name=name
                )

                if locator.count() > 0:

                    export_button = locator.first
                    break

            if export_button is None:

                locator = page.get_by_text(
                    re.compile(
                        r"Export PPTX|Download PPTX|导出 PPTX",
                        re.I
                    )
                )

                if locator.count() > 0:
                    export_button = locator.first

            if export_button is None:

                raise RuntimeError(
                    "找不到 Export PPTX 按钮，"
                    "网站界面可能发生变化。"
                )

            output_file.parent.mkdir(
                parents=True,
                exist_ok=True
            )

            with page.expect_download(
                timeout=180000
            ) as download_info:

                export_button.click()

            download = download_info.value

            download.save_as(
                str(output_file.resolve())
            )

            if not output_file.exists():
                raise RuntimeError("下载文件不存在")

            if output_file.stat().st_size < 1000:
                raise RuntimeError("下载的 PPTX 文件过小")

            print(f"[下载成功] {output_file}")

        except Exception:

            print("\n自动转换失败，请查看当前浏览器页面。")
            raise

        finally:

            context.close()
            browser.close()


# ============================================================
# 十八、检查 PPTX
# ============================================================

def inspect_pptx(path):

    from pptx import Presentation

    path = Path(path)

    if not path.exists():
        raise FileNotFoundError(path)

    if not zipfile.is_zipfile(path):

        raise RuntimeError(
            f"不是有效的 PPTX 文件：{path}"
        )

    with zipfile.ZipFile(path, "r") as archive:

        bad_file = archive.testzip()

        if bad_file:

            raise RuntimeError(
                f"PPTX 内部文件损坏：{bad_file}"
            )

    presentation = Presentation(str(path))

    return len(presentation.slides)


# ============================================================
# 十九、PowerPoint COM 合并 PPTX
# ============================================================

def merge_with_powerpoint(pptx_files, output_file):
    """
    使用 Microsoft PowerPoint COM 合并 PPTX。

    修复内容：
    1. 检查 PowerPoint.Application 对象。
    2. 检查 Presentation 对象。
    3. 检查 Slides 集合。
    4. 每次插入前重新取得目标 Slides 集合。
    5. 先读取源 PPTX 页数，再插入。
    6. 插入后核对实际增加页数。
    7. 保存后由 Python 再次检查最终文件。
    """

    pptx_files = [
        Path(item).resolve()
        for item in pptx_files
    ]

    output_file = Path(output_file).resolve()

    if not pptx_files:
        raise RuntimeError("没有可合并的 PPTX 文件")

    for path in pptx_files:

        if not path.exists():
            raise FileNotFoundError(
                f"PPTX 文件不存在：{path}"
            )

        if not zipfile.is_zipfile(path):
            raise RuntimeError(
                f"不是有效的 PPTX 文件：{path}"
            )

    if len(pptx_files) == 1:

        shutil.copy2(
            pptx_files[0],
            output_file
        )

        return output_file

    def ps_quote(value):

        return "'" + str(value).replace("'", "''") + "'"

    first_file = ps_quote(pptx_files[0])
    output_path = ps_quote(output_file)

    additional_files = ",\n".join(
        ps_quote(path)
        for path in pptx_files[1:]
    )

    powershell_script = f"""
$ErrorActionPreference = "Stop"

$app = $null
$presentation = $null

try {{

    Write-Host "正在启动 PowerPoint..."

    $app = New-Object -ComObject PowerPoint.Application

    if ($null -eq $app) {{
        throw "PowerPoint.Application 创建失败。请确认已安装桌面版 Microsoft PowerPoint。"
    }}

    $app.Visible = -1

    $firstFile = {first_file}

    if (-not (Test-Path -LiteralPath $firstFile)) {{
        throw "第一个 PPTX 文件不存在：$firstFile"
    }}

    Write-Host "正在打开第一个 PPTX：$firstFile"

    # Open(ReadOnly, Untitled, WithWindow)
    $presentation = $app.Presentations.Open(
        $firstFile,
        0,
        0,
        -1
    )

    if ($null -eq $presentation) {{
        throw "打开第一个 PPTX 后没有返回 Presentation 对象。"
    }}

    $slides = $presentation.Slides

    if ($null -eq $slides) {{
        throw "无法取得目标演示文稿的 Slides 集合。"
    }}

    Write-Host "第一个文件页数：$($slides.Count)"

    $files = @(
        {additional_files}
    )

    foreach ($file in $files) {{

        if (-not (Test-Path -LiteralPath $file)) {{
            throw "待合并文件不存在：$file"
        }}

        Write-Host "正在读取源文件：$file"

        $sourcePresentation = $null

        try {{

            # 以只读方式打开源文件
            $sourcePresentation = $app.Presentations.Open(
                $file,
                -1,
                0,
                0
            )

            if ($null -eq $sourcePresentation) {{
                throw "无法打开源 PPTX：$file"
            }}

            $sourceSlideCount = [int]$sourcePresentation.Slides.Count

            if ($sourceSlideCount -le 0) {{
                throw "源 PPTX 没有幻灯片：$file"
            }}

        }}
        finally {{

            if ($null -ne $sourcePresentation) {{
                $sourcePresentation.Close()
                $sourcePresentation = $null
            }}
        }}

        # 重新取得目标 Slides 集合
        $slides = $presentation.Slides

        if ($null -eq $slides) {{
            throw "目标 Slides 集合为空，无法继续合并。"
        }}

        $currentCount = [int]$slides.Count

        Write-Host "目标当前页数：$currentCount"
        Write-Host "待插入页数：$sourceSlideCount"

        if ($currentCount -le 0) {{
            throw "目标演示文稿没有可用的插入位置。"
        }}

        # Index 表示插入到该页之后
        $insertIndex = $currentCount

        Write-Host "正在插入幻灯片..."

        [void]$slides.InsertFromFile(
            [string]$file,
            [int]$insertIndex,
            [int]1,
            [int]$sourceSlideCount
        )

        $newCount = [int]$presentation.Slides.Count

        $addedCount = $newCount - $currentCount

        if ($addedCount -ne $sourceSlideCount) {{
            throw "插入页数异常：预期 $sourceSlideCount 页，实际增加 $addedCount 页。"
        }}

        Write-Host "合并成功，当前总页数：$newCount"
    }}

    $outputFile = {output_path}

    Write-Host "正在保存最终 PPTX：$outputFile"

    # ppSaveAsOpenXMLPresentation = 24
    $presentation.SaveAs(
        $outputFile,
        24
    )

    $presentation.Close()
    $presentation = $null

    Write-Output "MERGE_SUCCESS"
}}
catch {{

    Write-Host "合并过程发生错误："
    Write-Host $_.Exception.Message

    throw
}}
finally {{

    if ($null -ne $presentation) {{
        try {{
            $presentation.Close()
        }}
        catch {{}}
    }}

    if ($null -ne $app) {{
        try {{
            $app.Quit()
        }}
        catch {{}}
    }}

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
"""

    ps_file = output_file.with_suffix(".merge.ps1")

    ps_file.write_text(
        powershell_script,
        encoding="utf-8-sig"
    )

    print("\n正在调用 Microsoft PowerPoint 合并文件……")

    try:

        result = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(ps_file)
            ],
            capture_output=True,
            text=True,
            timeout=600
        )

        if result.stdout:
            print(result.stdout)

        if result.stderr:
            print(result.stderr)

        if result.returncode != 0:

            raise RuntimeError(
                "PowerPoint 合并失败：\n"
                + result.stdout
                + "\n"
                + result.stderr
            )

        if not output_file.exists():
            raise RuntimeError(
                "PowerPoint 没有生成最终文件"
            )

        if output_file.stat().st_size < 1000:
            raise RuntimeError(
                "合并后的 PPTX 文件异常"
            )

        print("[合并完成]")

        return output_file

    finally:

        try:
            ps_file.unlink(missing_ok=True)
        except Exception:
            pass


# ============================================================
# 二十、PPTX 自动转换流程
# ============================================================

def run_ppt_pipeline(html_file):

    print("\n" + "=" * 60)
    print("开始 HTML → PPTX 自动转换")
    print("=" * 60)

    title = Path(html_file).stem

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    ppt_work_dir = (
        OUTPUT_DIR
        / "ppt"
        / f"{title}_{timestamp}"
    )

    html_dir = ppt_work_dir / "html_parts"
    ppt_dir = ppt_work_dir / "ppt_parts"

    html_dir.mkdir(parents=True, exist_ok=True)
    ppt_dir.mkdir(parents=True, exist_ok=True)

    total_pages, parts = split_html(
        html_file,
        ppt_work_dir
    )

    pptx_files = []
    conversion_report = []

    for part in parts:

        part_number = part["part"]

        pptx_file = (
            ppt_dir
            / f"part_{part_number:03d}.pptx"
        )

        record = {
            "part": part_number,
            "html": str(part["file"]),
            "pptx": str(pptx_file),
            "start_page": part["start_page"],
            "end_page": part["end_page"],
            "expected_pages": part["expected_pages"],
            "status": "failed",
            "actual_pages": None,
            "error": None,
        }

        try:

            convert_html_to_pptx(
                part["file"],
                pptx_file
            )

            actual_pages = inspect_pptx(
                pptx_file
            )

            record["actual_pages"] = actual_pages

            if actual_pages != part["expected_pages"]:

                raise RuntimeError(
                    f"预期 {part['expected_pages']} 页，"
                    f"实际导出 {actual_pages} 页。"
                )

            record["status"] = "success"

            pptx_files.append(pptx_file)

            print(
                f"[检查通过] 第 {part_number} 段："
                f"{actual_pages} 页"
            )

        except Exception as exc:

            record["error"] = str(exc)

            conversion_report.append(record)

            write_json(
                ppt_work_dir / "ppt_report.json",
                {
                    "total_html_pages": total_pages,
                    "completed_parts": len(pptx_files),
                    "parts": conversion_report,
                    "status": "failed",
                }
            )

            raise RuntimeError(
                f"第 {part_number} 段转换失败：{exc}"
            )

        conversion_report.append(record)

    if not pptx_files:
        raise RuntimeError(
            "没有成功生成任何 PPTX 文件"
        )

    # 合并 PPTX
    final_pptx = unique_path(
        ppt_work_dir
        / f"final_{title}_{timestamp}.pptx"
    )

    merge_with_powerpoint(
        pptx_files,
        final_pptx
    )

    # 检查最终 PPTX
    final_pages = inspect_pptx(final_pptx)

    if final_pages != total_pages:

        raise RuntimeError(
            f"最终页数不一致：HTML {total_pages} 页，"
            f"PPTX {final_pages} 页。"
        )

    report = {
        "generated_at": datetime.now().isoformat(
            timespec="seconds"
        ),
        "source_html": str(html_file),
        "total_html_pages": total_pages,
        "pages_per_html": PAGES_PER_HTML,
        "total_parts": len(parts),
        "successful_parts": len(pptx_files),
        "final_pptx": str(final_pptx),
        "final_pptx_pages": final_pages,
        "parts": conversion_report,
        "status": "success",
    }

    write_json(
        ppt_work_dir / "ppt_report.json",
        report
    )

    print("\n" + "=" * 60)
    print("PPTX 转换全部完成")
    print("=" * 60)

    print(f"HTML 总页数：{total_pages}")
    print(f"拆分段数：{len(parts)}")
    print(f"成功转换：{len(pptx_files)}")
    print(f"最终 PPTX 页数：{final_pages}")
    print(f"最终文件：{final_pptx}")
    print(
        f"转换报告：{ppt_work_dir / 'ppt_report.json'}"
    )

    return final_pptx


# ============================================================
# 二十一、检查 PPT 模式依赖
# ============================================================

def check_ppt_dependencies():

    missing = []

    modules = [
        ("bs4", "beautifulsoup4"),
        ("playwright", "playwright"),
        ("pptx", "python-pptx"),
    ]

    for module_name, package_name in modules:

        try:

            __import__(module_name)

        except ImportError:

            missing.append(package_name)

    if missing:

        raise RuntimeError(
            "PPT 模式缺少以下依赖：\n"
            + "\n".join(missing)
            + "\n\n请执行：\n"
            "py -m pip install "
            + " ".join(missing)
        )


# ============================================================
# 二十二、主程序
# ============================================================

def main():

    parser = argparse.ArgumentParser(
        description="HTML 教学课件构建和 PPTX 转换工具"
    )

    parser.add_argument(
        "--ppt",
        action="store_true",
        help="构建 HTML 后自动拆分并转换 PPTX"
    )
    parser.add_argument(
        "--refresh-images",
        action="store_true",
        help="忽略本地图片缓存，强制重新下载全部远程图片"
    )

    args = parser.parse_args()
    global FORCE_REFRESH_IMAGES
    FORCE_REFRESH_IMAGES = args.refresh_images

    print("=" * 60)
    print("HTML 教学课件构建工具")
    print("=" * 60)

    print(f"Python 版本：{sys.version.split()[0]}")
    print(f"工作目录：{BASE_DIR}")
    print(f"图片缓存模式：{'强制重新下载' if FORCE_REFRESH_IMAGES else '优先复用本地缓存'}")

    try:

        if args.ppt:
            check_ppt_dependencies()

        # 第一阶段：构建 HTML
        html_file, html_report, has_image_errors = build_html()

        print("\nHTML 文件已经生成。")

        # 第二阶段：PPT 转换
        if args.ppt:

            print("\n检测到 --ppt 参数。")

            final_pptx = run_ppt_pipeline(
                html_file
            )

            print("\n最终 PPTX：")
            print(final_pptx)

        else:

            print("\n未指定 --ppt。")
            print("本次只生成 HTML，不执行 PPTX 转换。")

        if has_image_errors:

            print("\n[警告] 图片处理存在未解决的问题。")
            print(
                "请查看 HTML 对应的 "
                "download_report.json。"
            )

            return 2

        print("\n[成功] 构建流程结束。")

        return 0

    except KeyboardInterrupt:

        print("\n用户中断操作。")

        return 130

    except Exception as exc:

        print("\n" + "=" * 60)
        print("[错误] 程序执行失败")
        print("=" * 60)

        print(str(exc))

        return 1


# ============================================================
# 二十三、程序入口
# ============================================================

if __name__ == "__main__":
    raise SystemExit(main())