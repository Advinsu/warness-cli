"""Watermark-filtered web image search (Openverse + Wikimedia + Bing) with RGB PNG normalization."""
import base64
import html
import io
import json
import re
from typing import Any, Dict, List, Optional, Tuple

import requests
from PIL import Image, ImageOps

# 屏蔽国内外带可见水印的商业图库域名，避免生成的演示文稿出现侵权水印图
WATERMARK_BLOCKLIST = (
    "shutterstock.", "gettyimages.", "istockphoto.", "123rf.", "depositphotos.",
    "dreamstime.", "alamy.", "veer.com", "vcg.com", "nipic.com", "699pic.com",
    "58pic.com", "ibaotu.com", "tukuppt.com", "ooopic.com", "quanjing.com",
    "photophoto.cn", "redocn.com", "sucai999.com", "vjshi.com", "hellorf.com",
)
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"


def _is_blocked_url(url: str) -> bool:
    low = (url or "").lower()
    if not low.startswith(("http://", "https://")):
        return True
    if any(dom in low for dom in WATERMARK_BLOCKLIST):
        return True
    return low.endswith((".svg", ".gif", ".ico", ".bmp"))


def _search_openverse(query: str, limit: int = 8) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    try:
        resp = requests.get(
            "https://api.openverse.org/v1/images/",
            params={"q": query, "page_size": min(20, limit * 2), "aspect_ratio": "wide"},
            headers={"User-Agent": USER_AGENT},
            timeout=6,
        )
        if resp.status_code == 200:
            for item in resp.json().get("results") or []:
                url = item.get("url") or ""
                w, h = int(item.get("width") or 0), int(item.get("height") or 0)
                if _is_blocked_url(url) or (w and w < 700) or (h and h < 400):
                    continue
                results.append({
                    "url": url,
                    "title": (item.get("title") or query)[:120],
                    "source": "openverse",
                    "license": item.get("license") or "cc",
                    "width": w,
                    "height": h,
                })
    except Exception:
        pass
    return results


def _search_wikimedia(query: str, limit: int = 8) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    try:
        resp = requests.get(
            "https://commons.wikimedia.org/w/api.php",
            params={
                "action": "query",
                "generator": "search",
                "gsrsearch": f"{query} filetype:bitmap",
                "gsrnamespace": 6,
                "gsrlimit": min(15, limit * 2),
                "prop": "imageinfo",
                "iiprop": "url|dimensions",
                "iiurlwidth": 1600,
                "format": "json",
            },
            headers={"User-Agent": "WarnessOfficeWorker/1.0 (https://localhost; local-agent)"},
            timeout=6,
        )
        if resp.status_code == 200:
            pages = (resp.json().get("query") or {}).get("pages") or {}
            for page in pages.values():
                infos = page.get("imageinfo") or []
                if not infos:
                    continue
                info = infos[0]
                url = info.get("thumburl") or info.get("url") or ""
                w = int(info.get("thumbwidth") or info.get("width") or 0)
                h = int(info.get("thumbheight") or info.get("height") or 0)
                if _is_blocked_url(url) or w < 700 or h < 400:
                    continue
                results.append({
                    "url": url,
                    "title": re.sub(r"^File:", "", page.get("title") or query)[:120],
                    "source": "wikimedia",
                    "license": "wikimedia-commons",
                    "width": w,
                    "height": h,
                })
    except Exception:
        pass
    return results


def _search_bing_filtered(query: str, limit: int = 10) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    try:
        resp = requests.get(
            "https://cn.bing.com/images/async",
            params={"q": query, "first": 0, "count": 25, "qft": "+filterui:imagesize-large+filterui:photo-photo"},
            headers={"User-Agent": USER_AGENT, "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8"},
            timeout=6,
        )
        if resp.status_code == 200:
            for raw_m in re.findall(r'm="(\{[^"]+\})"', resp.text):
                try:
                    meta = json.loads(html.unescape(raw_m))
                except Exception:
                    continue
                murl, purl, title = meta.get("murl") or "", meta.get("purl") or "", meta.get("t") or ""
                if _is_blocked_url(murl) or _is_blocked_url(purl):
                    continue
                if any(w_kw in title for w_kw in ("水印", "摄图", "视觉中国", "千图", "昵图", "包图", "模板")):
                    continue
                results.append({"url": murl, "title": title[:120], "source": "bing-web", "license": "web-editorial"})
                if len(results) >= limit:
                    break
    except Exception:
        pass
    return results


def _download_and_normalize(url: str, min_w: int = 680, min_h: int = 380, max_px: int = 1920) -> Optional[Tuple[bytes, int, int]]:
    try:
        resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=8, stream=True)
        if resp.status_code != 200:
            return None
        raw = resp.raw.read(12 * 1024 * 1024 + 1, decode_content=True)
        # 过滤 <8 KiB 的占位/报错小图与 >12 MiB 的超大原图
        if len(raw) > 12 * 1024 * 1024 or len(raw) < 8192:
            return None
        with Image.open(io.BytesIO(raw)) as im:
            im = ImageOps.exif_transpose(im)
            w, h = im.size
            # 限制宽高比在 [0.55, 3.4]，排除细长广告横幅或竖条拼接图
            if w < min_w or h < min_h or not (0.55 <= w / float(max(1, h)) <= 3.4):
                return None
            if max(w, h) > max_px:
                sc = max_px / float(max(w, h))
                w, h = max(1, int(round(w * sc))), max(1, int(round(h * sc)))
                im = im.resize((w, h), getattr(getattr(Image, "Resampling", Image), "LANCZOS"))
            out = io.BytesIO()
            # 统一转码为 RGB PNG，规避 WebP/CMYK/渐进式 JPEG 导致 python-pptx 嵌入失败或偏色
            im.convert("RGB").save(out, format="PNG", optimize=True)
            return out.getvalue(), w, h
    except Exception:
        return None


def search_and_fetch_web_image(params: Dict[str, Any]) -> Dict[str, Any]:
    query = str(params.get("query") or "").strip()
    en_query = str(params.get("englishQuery") or "").strip()
    if not query:
        raise ValueError("Missing image search query")
    min_w, min_h = int(params.get("minWidth") or 720), int(params.get("minHeight") or 420)
    q_open = en_query or query
    # 优先检索 CC/开放协议图源（Openverse、Wikimedia），再降级到去水印过滤的 Bing 摄影图
    candidates = _search_openverse(q_open, 6) + _search_wikimedia(q_open, 5) + _search_bing_filtered(query, 10)
    if en_query and en_query.lower() != query.lower():
        candidates.extend(_search_bing_filtered(en_query, 6))

    seen = set()
    for idx, cand in enumerate(candidates):
        u = cand["url"]
        if u in seen:
            continue
        seen.add(u)
        if idx >= 14:
            break
        fetched = _download_and_normalize(u, min_w=min_w, min_h=min_h)
        if fetched is not None:
            png_bytes, w, h = fetched
            return {
                "contentBase64": base64.b64encode(png_bytes).decode("ascii"),
                "mimeType": "image/png",
                "width": w,
                "height": h,
                "sourceUrl": u,
                "sourceProvider": cand.get("source", "web"),
                "license": cand.get("license", "unknown"),
                "title": cand.get("title", query),
            }
    raise ValueError(f"NO_SUITABLE_WEB_IMAGE_FOUND: Could not fetch a clean >= {min_w}x{min_h} image for '{query}'")
