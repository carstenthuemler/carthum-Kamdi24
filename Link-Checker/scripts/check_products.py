#!/usr/bin/env python3
"""
Weekly product-update email link & content checker.

Parses .msg (MIME/EML or binary Outlook OLE2), .eml, .html, or .txt files,
extracts all product links (with category & display title), fetches each
product page via curl, and validates 6 quality checks:
  1. Link works (HTTP 200, valid product page, not 404/soft-404)
  2. Description present (non-empty product description text)
  3. Price > 0
  4. At least 1 product image (excluding logos/placeholders)
  5. Brand / manufacturer present
  6. Available (not OutOfStock / "nicht mehr verfügbar")

Generates a formatted Excel (.xlsx) report and can send it directly via macOS
Apple Mail. Zero external Python dependencies (uses Python 3 stdlib + curl).
"""

from __future__ import annotations

import argparse
import concurrent.futures
from datetime import datetime
import email
from email import policy
from html import unescape
from html.parser import HTMLParser
import json
from pathlib import Path
import re
import subprocess
import sys
import time
from typing import Any
from urllib.parse import urlparse

from send_mail import send_via_apple_mail
from xlsx_writer import write_product_report_xlsx


USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

PLACEHOLDER_IMAGE_PATTERNS = (
    "logo",
    "placeholder",
    "no-image",
    "no_image",
    "noimage",
    "default-product",
    "default_product",
    "dummy",
    "spacer",
    "blank.gif",
    "data:image/svg",
)

IGNORED_EMAIL_URL_SUBSTRINGS = (
    "schemas.microsoft.com",
    "w3.org",
    "unsubscribe",
    "mailto:",
    "tel:",
)

CLOUDFLARE_BLOCK_MARKERS = (
    "cf-browser-verification",
    "Attention Required! | Cloudflare",
    "Just a moment...",
    "Checking your browser before accessing",
)

UNAVAILABLE_TEXT_RE = re.compile(
    r"(nicht\s+mehr\s+verf[üu]gbar|derzeit\s+nicht\s+verf[üu]gbar|"
    r"aktuell\s+nicht\s+verf[üu]gbar|momentan\s+nicht\s+verf[üu]gbar|"
    r"nicht\s+verf[üu]gbar|nicht\s+lieferbar|ausverkauft)",
    re.IGNORECASE,
)

UNAVAILABLE_SCHEMA_VALUES = {"outofstock", "discontinued", "soldout"}


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", unescape(text or "")).strip()


# ---------------------------------------------------------------------------
# 1. Email / File Link Extraction
# ---------------------------------------------------------------------------


class EmailHTMLParser(HTMLParser):
    """Extracts (category, title, url) items and notes from HTML email body."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.items: list[dict[str, str]] = []
        self.notes: list[str] = []
        self.current_category: str = ""
        self._block_tag: str | None = None
        self._block_text: list[str] = []
        self._block_links: list[tuple[str, str]] = []
        self._block_has_bold: bool = False
        self._in_a: bool = False
        self._a_href: str = ""
        self._a_text: list[str] = []
        self._in_b: bool = False
        self._in_style_or_script: bool = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t in ("style", "script", "head"):
            self._in_style_or_script = True
            return
        if self._in_style_or_script:
            return
        if t in ("p", "li", "h1", "h2", "h3", "h4", "tr"):
            self._flush_block()
            self._block_tag = t
            self._block_text = []
            self._block_links = []
            self._block_has_bold = t in ("h1", "h2", "h3", "h4")
        elif t in ("b", "strong"):
            self._in_b = True
            self._block_has_bold = True
        elif t == "a":
            href = attr_map.get("href", "").strip()
            if href:
                self._in_a = True
                self._a_href = href
                self._a_text = []

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("style", "script", "head"):
            self._in_style_or_script = False
            return
        if self._in_style_or_script:
            return
        if t == "a" and self._in_a:
            link_text = normalize_ws("".join(self._a_text))
            self._block_links.append((self._a_href, link_text))
            self._in_a = False
            self._a_href = ""
            self._a_text = []
        elif t in ("b", "strong"):
            self._in_b = False
        elif t == self._block_tag:
            self._flush_block()

    def handle_data(self, data: str) -> None:
        if self._in_style_or_script:
            return
        if self._block_tag is not None:
            self._block_text.append(data)
        if self._in_a:
            self._a_text.append(data)

    def _flush_block(self) -> None:
        if self._block_tag is None:
            return
        full_text = normalize_ws("".join(self._block_text))
        # Strip leading bullet chars like "●", "•", "*"
        clean_text = re.sub(r"^[●•*\-\s]+", "", full_text).strip()

        if self._block_links:
            for href, link_text in self._block_links:
                if not is_product_candidate_url(href):
                    continue
                # If a single link exists in the block, full block text often includes
                # brand prefix placed outside <a> (e.g. "Wamsler<a> 109-6F...</a>")
                title = clean_text if len(self._block_links) == 1 and clean_text else link_text
                self.items.append(
                    {
                        "url": href,
                        "title": title or href,
                        "category": self.current_category,
                    }
                )
        elif clean_text:
            if clean_text.lower().startswith("anmerkung"):
                self.notes.append(clean_text)
            elif self._block_has_bold and len(clean_text) < 160:
                self.current_category = clean_text

        self._block_tag = None
        self._block_text = []
        self._block_links = []
        self._block_has_bold = False

    def close(self) -> None:
        self._flush_block()
        super().close()


def is_product_candidate_url(url: str) -> bool:
    u = url.strip()
    if not u.startswith(("http://", "https://")):
        return False
    low = u.lower()
    if any(marker in low for marker in IGNORED_EMAIL_URL_SUBSTRINGS):
        return False
    parsed = urlparse(u)
    if not parsed.netloc:
        return False
    return True


def deduplicate_items(items: list[dict[str, str]]) -> list[dict[str, str]]:
    seen: set[str] = set()
    unique: list[dict[str, str]] = []
    for item in items:
        url = item["url"].strip()
        if url not in seen:
            seen.add(url)
            unique.append(item)
    return unique


def extract_links_from_file(file_path: Path) -> dict[str, Any]:
    raw = file_path.read_bytes()
    meta: dict[str, Any] = {
        "file": str(file_path),
        "subject": "",
        "from": "",
        "date": "",
        "notes": [],
        "items": [],
    }

    # Case A: Real binary Outlook OLE2 .msg file (D0 CF 11 E0 A1 B1 1A E1)
    if raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        # Optional extract_msg if installed
        try:
            import extract_msg  # type: ignore

            m = extract_msg.Message(str(file_path))
            meta["subject"] = m.subject or ""
            meta["from"] = m.sender or ""
            meta["date"] = str(m.date or "")
            if m.htmlBody:
                html_str = (
                    m.htmlBody.decode("utf-8", errors="ignore")
                    if isinstance(m.htmlBody, bytes)
                    else str(m.htmlBody)
                )
                parser = EmailHTMLParser()
                parser.feed(html_str)
                parser.close()
                meta["items"] = deduplicate_items(parser.items)
                meta["notes"] = parser.notes
                return meta
        except Exception:
            pass

        # Pure-Python fallback for binary OLE2 .msg: scan UTF-16LE & UTF-8 URLs
        urls_16 = re.findall(
            r"https?://[^\s<>\"'\x00-\x1f\)\]]+",
            raw.decode("utf-16-le", errors="ignore"),
        )
        urls_8 = re.findall(
            r"https?://[^\s<>\"'\x00-\x1f\)\]]+",
            raw.decode("latin-1", errors="ignore"),
        )
        items = [
            {"url": u, "title": u, "category": ""}
            for u in (urls_16 + urls_8)
            if is_product_candidate_url(u)
        ]
        meta["items"] = deduplicate_items(items)
        return meta

    # Case B: Plain HTML file
    head_sample = raw[:1024].lstrip().lower()
    if file_path.suffix.lower() in (".html", ".htm") or head_sample.startswith(
        (b"<!doctype html", b"<html")
    ):
        html_str = raw.decode("utf-8", errors="ignore")
        parser = EmailHTMLParser()
        parser.feed(html_str)
        parser.close()
        meta["items"] = deduplicate_items(parser.items)
        meta["notes"] = parser.notes
        return meta

    # Case C: Standard RFC-822 / MIME email (.eml or MIME-saved .msg)
    msg = email.message_from_bytes(raw, policy=policy.default)
    if msg["Subject"] or msg["From"] or msg.is_multipart():
        meta["subject"] = str(msg["Subject"] or "")
        meta["from"] = str(msg["From"] or "")
        meta["date"] = str(msg["Date"] or "")

        html_parts: list[str] = []
        plain_parts: list[str] = []
        for part in msg.walk():
            ctype = part.get_content_type()
            if ctype == "text/html":
                try:
                    html_parts.append(part.get_content())
                except Exception:
                    payload = part.get_payload(decode=True) or b""
                    html_parts.append(payload.decode("utf-8", errors="ignore"))
            elif ctype == "text/plain":
                try:
                    plain_parts.append(part.get_content())
                except Exception:
                    payload = part.get_payload(decode=True) or b""
                    plain_parts.append(payload.decode("utf-8", errors="ignore"))

        if html_parts:
            parser = EmailHTMLParser()
            parser.feed("\n".join(html_parts))
            parser.close()
            meta["items"] = deduplicate_items(parser.items)
            meta["notes"] = parser.notes
            if meta["items"]:
                return meta

        if plain_parts:
            text = "\n".join(plain_parts)
            urls = re.findall(r"https?://[^\s<>\"'\)\]]+", text)
            meta["items"] = deduplicate_items(
                [
                    {"url": u, "title": u, "category": ""}
                    for u in urls
                    if is_product_candidate_url(u)
                ]
            )
            return meta

    # Case D: Plain text list of URLs
    text = raw.decode("utf-8", errors="ignore")
    urls = re.findall(r"https?://[^\s<>\"'\)\]]+", text)
    meta["items"] = deduplicate_items(
        [
            {"url": u, "title": u, "category": ""}
            for u in urls
            if is_product_candidate_url(u)
        ]
    )
    return meta


# ---------------------------------------------------------------------------
# 2. Product Page HTML Parser (Shopware 6 / Schema.org / JSON-LD)
# ---------------------------------------------------------------------------


def parse_price_value(raw: str | float | int | None) -> float | None:
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip()
    if not s:
        return None
    # Keep digits, comma, dot
    m = re.search(r"(\d[\d\.,]*)", s)
    if not m:
        return None
    num = m.group(1)
    # Handle German format "1.147,25" vs English format "1147.25"
    if "," in num and "." in num:
        if num.rfind(",") > num.rfind("."):
            num = num.replace(".", "").replace(",", ".")
        else:
            num = num.replace(",", "")
    elif "," in num:
        # e.g. "1147,25" or "59,90"
        parts = num.split(",")
        if len(parts[-1]) in (1, 2):
            num = num.replace(",", ".")
        else:
            num = num.replace(",", "")
    try:
        return float(num)
    except ValueError:
        return None


def is_valid_product_image(url: str) -> bool:
    u = (url or "").strip()
    if not u:
        return False
    low = u.lower()
    if any(pat in low for pat in PLACEHOLDER_IMAGE_PATTERNS):
        return False
    return u.startswith(("http://", "https://", "/"))


class ProductPageParser(HTMLParser):
    """
    Parses a Shopware 6 / Schema.org Product page.
    Restricts microdata collection to the primary schema.org/Product scope
    and stops collecting main-product price/brand/images once cross-selling
    sections begin.
    """

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.has_product_schema: bool = False
        self.product_name: str = ""
        self.prices: list[float] = []
        self.buy_box_prices: list[float] = []
        self.brands: list[str] = []
        self.images: list[str] = []
        self.availability: str = ""
        self.delivery_texts: list[str] = []
        self.has_unavailable_class: bool = False
        self.description_chunks: list[str] = []
        self.json_ld_blocks: list[str] = []

        # OpenGraph / product meta tags (from <head>)
        self.meta_product_brand: str = ""
        self.meta_product_price: float | None = None
        self.meta_og_image: str = ""

        # State tracking
        self._tag_depth: int = 0
        self._product_depth: int | None = None
        self._in_cross_selling_depth: int | None = None
        self._brand_depth: int | None = None
        self._brand_text: list[str] = []
        self._buy_box_brand_depth: int | None = None
        self._buy_box_price_depth: int | None = None
        self._buy_box_price_text: list[str] = []
        self._delivery_depth: int | None = None
        self._delivery_buf: list[str] = []
        self._desc_depth: int | None = None
        self._h1_depth: int | None = None
        self._h1_text: list[str] = []
        self._in_json_ld: bool = False
        self._json_ld_buf: list[str] = []
        self._skip_text_depth: int | None = None

    @property
    def _in_main_product(self) -> bool:
        return self._product_depth is not None and self._in_cross_selling_depth is None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        void_tags = {
            "area", "base", "br", "col", "embed", "hr", "img", "input",
            "link", "meta", "param", "source", "track", "wbr",
        }
        is_void = t in void_tags
        if not is_void:
            self._tag_depth += 1

        attr_map = {k.lower(): (v or "") for k, v in attrs}
        cls = attr_map.get("class", "")
        cls_tokens = set(cls.split())
        itemprop = attr_map.get("itemprop", "").strip()
        itemtype = attr_map.get("itemtype", "").strip()

        # Skip script/style content inside description
        if t in ("script", "style"):
            if t == "script" and attr_map.get("type", "").lower() == "application/ld+json":
                self._in_json_ld = True
                self._json_ld_buf = []
            elif self._skip_text_depth is None and not is_void:
                self._skip_text_depth = self._tag_depth
            return

        # Head meta tags
        if t == "meta":
            prop = attr_map.get("property", "").lower()
            content = attr_map.get("content", "").strip()
            if prop == "product:brand" and content and not self.meta_product_brand:
                self.meta_product_brand = content
            elif prop == "product:price:amount" and content and self.meta_product_price is None:
                self.meta_product_price = parse_price_value(content)
            elif prop == "og:image" and content and not self.meta_og_image:
                self.meta_og_image = content

        # Detect start of primary schema.org/Product
        if self._product_depth is None and "schema.org/product" in itemtype.lower():
            self.has_product_schema = True
            self._product_depth = self._tag_depth

        # Detect cross-selling / recommendation sections so we ignore their prices/brands/images
        if (
            self._product_depth is not None
            and self._in_cross_selling_depth is None
            and not is_void
            and any(
                k in cls.lower()
                for k in (
                    "product-detail-cross-selling",
                    "cross-selling",
                    "cms-element-cross-selling",
                    "product-slider",
                    "product-box",
                )
            )
        ):
            self._in_cross_selling_depth = self._tag_depth

        if not self._in_main_product:
            return

        # Product title (h1)
        if t == "h1" and not self.product_name and self._h1_depth is None and not is_void:
            self._h1_depth = self._tag_depth
            self._h1_text = []

        # Brand microdata / buy-box brand / hidden brand input
        if itemprop == "brand" or "schema.org/brand" in itemtype.lower():
            if not is_void and self._brand_depth is None:
                self._brand_depth = self._tag_depth
                self._brand_text = []
            content = attr_map.get("content", "").strip()
            if content:
                self.brands.append(content)
        elif self._brand_depth is not None and itemprop == "name":
            content = attr_map.get("content", "").strip()
            if content:
                self.brands.append(content)

        if "ck-buy-box__brand" in cls_tokens or "product-detail-manufacturer" in cls_tokens:
            if not is_void and self._buy_box_brand_depth is None:
                self._buy_box_brand_depth = self._tag_depth
        if self._buy_box_brand_depth is not None:
            for k in ("title", "alt"):
                val = attr_map.get(k, "").strip()
                if val:
                    self.brands.append(val)

        if t == "input" and attr_map.get("name", "").lower() == "brand-name":
            val = attr_map.get("value", "").strip()
            if val:
                self.brands.append(val)

        # Price microdata & buy-box price
        if itemprop == "price":
            content = attr_map.get("content", "").strip()
            p = parse_price_value(content)
            if p is not None:
                self.prices.append(p)
        if (
            any(
                c in cls_tokens
                for c in ("ck-buy-box__price", "product-detail-price")
            )
            and self._buy_box_price_depth is None
            and not is_void
        ):
            self._buy_box_price_depth = self._tag_depth
            self._buy_box_price_text = []

        # Availability & delivery status
        if itemprop == "availability" and not self.availability:
            href = attr_map.get("href", "") or attr_map.get("content", "")
            if href:
                self.availability = href.rsplit("/", 1)[-1]
        if any(
            c in cls_tokens
            for c in ("delivery-not-available", "delivery-soldout", "is-not-available")
        ):
            self.has_unavailable_class = True
        if (
            self._delivery_depth is None
            and not is_void
            and any(
                c in cls_tokens
                for c in ("delivery-information", "product-delivery-information")
            )
        ):
            self._delivery_depth = self._tag_depth
            self._delivery_buf = []

        # Product images (gallery <img> with itemprop="image" or data-full-image)
        if t == "img":
            is_product_img = (
                itemprop == "image"
                or "gallery-slider-image" in cls_tokens
                or "data-full-image" in attr_map
            )
            if is_product_img:
                for k in ("data-full-image", "src", "data-src"):
                    u = attr_map.get(k, "").strip()
                    if is_valid_product_image(u):
                        if u not in self.images:
                            self.images.append(u)
                        break

        # Product description container
        if (
            self._desc_depth is None
            and not is_void
            and (
                itemprop == "description"
                or "product-detail-description-text" in cls_tokens
            )
        ):
            self._desc_depth = self._tag_depth

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        void_tags = {
            "area", "base", "br", "col", "embed", "hr", "img", "input",
            "link", "meta", "param", "source", "track", "wbr",
        }
        if t in void_tags:
            return

        if t == "script" and self._in_json_ld:
            self.json_ld_blocks.append("".join(self._json_ld_buf))
            self._in_json_ld = False
            self._json_ld_buf = []
            self._tag_depth = max(0, self._tag_depth - 1)
            return

        if self._skip_text_depth is not None and self._tag_depth == self._skip_text_depth:
            self._skip_text_depth = None

        if self._h1_depth is not None and self._tag_depth == self._h1_depth:
            text = normalize_ws("".join(self._h1_text))
            if text:
                self.product_name = text
            self._h1_depth = None

        if self._brand_depth is not None and self._tag_depth == self._brand_depth:
            text = normalize_ws("".join(self._brand_text))
            if text:
                self.brands.append(text)
            self._brand_depth = None

        if self._buy_box_brand_depth is not None and self._tag_depth == self._buy_box_brand_depth:
            self._buy_box_brand_depth = None

        if self._buy_box_price_depth is not None and self._tag_depth == self._buy_box_price_depth:
            p = parse_price_value("".join(self._buy_box_price_text))
            if p is not None:
                self.buy_box_prices.append(p)
            self._buy_box_price_depth = None

        if self._delivery_depth is not None and self._tag_depth == self._delivery_depth:
            text = normalize_ws("".join(self._delivery_buf))
            if text:
                self.delivery_texts.append(text)
            self._delivery_depth = None

        if self._desc_depth is not None and self._tag_depth == self._desc_depth:
            self._desc_depth = None

        if (
            self._in_cross_selling_depth is not None
            and self._tag_depth == self._in_cross_selling_depth
        ):
            self._in_cross_selling_depth = None

        if self._product_depth is not None and self._tag_depth == self._product_depth:
            self._product_depth = None

        self._tag_depth = max(0, self._tag_depth - 1)

    def handle_data(self, data: str) -> None:
        if self._in_json_ld:
            self._json_ld_buf.append(data)
            return
        if self._skip_text_depth is not None:
            return
        if self._h1_depth is not None:
            self._h1_text.append(data)
        if self._brand_depth is not None:
            self._brand_text.append(data)
        if self._buy_box_price_depth is not None:
            self._buy_box_price_text.append(data)
        if self._delivery_depth is not None:
            self._delivery_buf.append(data)
        if self._desc_depth is not None:
            self.description_chunks.append(data)


def extract_json_ld_product(blocks: list[str]) -> dict[str, Any] | None:
    for blk in blocks:
        try:
            data = json.loads(blk)
        except Exception:
            continue
        candidates = data if isinstance(data, list) else [data]
        for obj in candidates:
            if not isinstance(obj, dict):
                continue
            if "@graph" in obj and isinstance(obj["@graph"], list):
                candidates.extend(obj["@graph"])
            t = obj.get("@type")
            types = t if isinstance(t, list) else [t]
            if any(str(x).lower() == "product" for x in types if x):
                return obj
    return None


def fetch_url_curl(url: str, timeout: int = 25, retries: int = 2) -> tuple[int, str, str, str]:
    """
    Returns (http_status, final_url, body, error_message).
    """
    last_err = ""
    for attempt in range(retries + 1):
        cmd = [
            "curl",
            "-sS",
            "-L",
            "--compressed",
            "--max-time",
            str(timeout),
            "-A",
            USER_AGENT,
            "-H",
            "Accept: text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "-H",
            "Accept-Language: de-DE,de;q=0.9,en;q=0.8",
            "-w",
            "\n__CURL_META__%{http_code}\t%{url_effective}",
            url,
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, timeout=timeout + 5)
        except subprocess.TimeoutExpired:
            last_err = "Timeout"
            time.sleep(0.8 * (attempt + 1))
            continue
        except Exception as exc:
            last_err = str(exc)
            time.sleep(0.8 * (attempt + 1))
            continue

        if proc.returncode != 0:
            last_err = proc.stderr.decode("utf-8", errors="ignore").strip() or f"curl exit {proc.returncode}"
            if attempt < retries:
                time.sleep(0.8 * (attempt + 1))
                continue
            return 0, url, "", last_err

        raw_out = proc.stdout.decode("utf-8", errors="ignore")
        body, sep, meta = raw_out.rpartition("\n__CURL_META__")
        if not sep:
            last_err = "Unexpected curl output"
            continue

        parts = meta.strip().split("\t", 1)
        try:
            status = int(parts[0])
        except ValueError:
            status = 0
        final_url = parts[1] if len(parts) > 1 else url

        # Retry transient 429 / 5xx
        if status in (429, 500, 502, 503, 504) and attempt < retries:
            time.sleep(1.5 * (attempt + 1))
            continue

        return status, final_url, body, ""

    return 0, url, "", last_err or "Request failed"


def check_single_product(item: dict[str, str], min_desc_chars: int = 20) -> dict[str, Any]:
    url = item["url"]
    status, final_url, html, fetch_err = fetch_url_curl(url)

    result: dict[str, Any] = {
        "url": url,
        "final_url": final_url,
        "title": item.get("title", ""),
        "category": item.get("category", ""),
        "http_status": status,
        "fetch_error": fetch_err,
        "link_ok": False,
        "description_ok": False,
        "description_len": 0,
        "price_ok": False,
        "price": None,
        "image_ok": False,
        "image_count": 0,
        "brand_ok": False,
        "brand": "",
        "available_ok": False,
        "availability": "",
        "delivery_text": "",
        "issues": [],
    }

    if fetch_err or status != 200:
        reason = f"HTTP {status}" if status else f"Netzwerkfehler ({fetch_err})"
        result["issues"].append(f"Link fehlerhaft ({reason})")
        return result

    if any(marker in html for marker in CLOUDFLARE_BLOCK_MARKERS):
        result["issues"].append("Blockiert (Cloudflare/Bot-Schutz)")
        return result

    parser = ProductPageParser()
    parser.feed(html)
    parser.close()

    ld_product = extract_json_ld_product(parser.json_ld_blocks)

    # 1. Verify it's actually a product page (avoid soft-404s or homepage redirects)
    is_product_page = (
        parser.has_product_schema
        or ld_product is not None
        or "product-detail-description" in html
        or "ck-buy-box__title" in html
    )
    if not is_product_page:
        result["issues"].append("Link führt nicht auf eine Produktseite (Soft-404/Weiterleitung)")
        return result

    result["link_ok"] = True
    if parser.product_name and not result["title"]:
        result["title"] = parser.product_name
    result["availability"] = parser.availability

    # 2. Description check
    desc_text = normalize_ws(" ".join(parser.description_chunks))
    if not desc_text and ld_product:
        ld_desc = ld_product.get("description")
        if isinstance(ld_desc, str):
            desc_text = normalize_ws(re.sub(r"<[^>]+>", " ", ld_desc))
    result["description_len"] = len(desc_text)
    result["description_ok"] = len(desc_text) >= min_desc_chars
    if not result["description_ok"]:
        result["issues"].append(
            f"Keine Beschreibung ({result['description_len']} Zeichen)"
        )

    # 3. Price > 0 check
    price: float | None = None
    if parser.prices:
        price = parser.prices[0]
    elif parser.buy_box_prices:
        price = parser.buy_box_prices[0]
    elif parser.meta_product_price is not None:
        price = parser.meta_product_price
    elif ld_product:
        offers = ld_product.get("offers")
        if isinstance(offers, list) and offers:
            offers = offers[0]
        if isinstance(offers, dict):
            price = parse_price_value(offers.get("price") or offers.get("lowPrice"))

    result["price"] = price
    result["price_ok"] = price is not None and price > 0
    if not result["price_ok"]:
        if price is None:
            result["issues"].append("Kein Preis gefunden")
        else:
            result["issues"].append(f"Preis <= 0 ({price:.2f} €)")

    # 4. At least 1 product image
    images = list(parser.images)
    if not images and ld_product:
        ld_img = ld_product.get("image")
        if isinstance(ld_img, str) and is_valid_product_image(ld_img):
            images.append(ld_img)
        elif isinstance(ld_img, list):
            for u in ld_img:
                if isinstance(u, str) and is_valid_product_image(u):
                    images.append(u)
    result["image_count"] = len(images)
    result["image_ok"] = len(images) >= 1
    if not result["image_ok"]:
        result["issues"].append("Kein Produktbild")

    # 5. Brand / manufacturer check
    brand = ""
    invalid_brands = {"", "-", "–", "n/a", "unbekannt", "keine", "none", "null"}
    for candidate in parser.brands:
        c = normalize_ws(candidate)
        if c.lower() not in invalid_brands:
            brand = c
            break
    if not brand and parser.meta_product_brand:
        c = normalize_ws(parser.meta_product_brand)
        if c.lower() not in invalid_brands:
            brand = c
    if not brand and ld_product:
        ld_brand = ld_product.get("brand")
        if isinstance(ld_brand, dict):
            c = normalize_ws(str(ld_brand.get("name", "")))
        elif isinstance(ld_brand, str):
            c = normalize_ws(ld_brand)
        else:
            c = ""
        if c.lower() not in invalid_brands:
            brand = c

    result["brand"] = brand
    result["brand_ok"] = bool(brand)
    if not result["brand_ok"]:
        result["issues"].append("Keine Marke genannt")

    # 6. Availability check ("Status nicht verfügbar" / OutOfStock)
    availability = parser.availability
    if not availability and ld_product:
        offers = ld_product.get("offers")
        if isinstance(offers, list) and offers:
            offers = offers[0]
        if isinstance(offers, dict):
            avail_raw = str(offers.get("availability", "") or "")
            if avail_raw:
                availability = avail_raw.rsplit("/", 1)[-1]
    delivery_text = normalize_ws(" | ".join(parser.delivery_texts))
    result["availability"] = availability
    result["delivery_text"] = delivery_text

    is_unavailable = (
        availability.lower() in UNAVAILABLE_SCHEMA_VALUES
        or parser.has_unavailable_class
        or bool(UNAVAILABLE_TEXT_RE.search(delivery_text))
    )
    result["available_ok"] = not is_unavailable
    if not result["available_ok"]:
        detail = delivery_text or availability or "nicht verfügbar"
        result["issues"].append(f"Status nicht verfügbar ({detail})")

    return result


# ---------------------------------------------------------------------------
# 3. CLI & Reporting
# ---------------------------------------------------------------------------


def find_latest_mail_file(root: Path) -> Path | None:
    candidates: list[Path] = []
    for ext in ("*.msg", "*.eml"):
        candidates.extend(root.rglob(ext))
    # Filter out hidden directories
    candidates = [p for p in candidates if not any(part.startswith(".") for part in p.relative_to(root).parts)]
    if not candidates:
        return None
    return max(candidates, key=lambda p: p.stat().st_mtime)


def load_config(workspace_root: Path) -> dict[str, Any]:
    cfg_path = workspace_root / "config.json"
    if not cfg_path.is_file():
        return {}
    try:
        return json.loads(cfg_path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def build_default_xlsx_path(workspace_root: Path, mail_path: Path, reports_dir: str = "Reports") -> Path:
    stem = re.sub(r"[^A-Za-z0-9ÄÖÜäöüß_-]+", "_", mail_path.stem).strip("_")
    stamp = datetime.now().strftime("%Y-%m-%d")
    return workspace_root / reports_dir / f"Pruefbericht_{stem}_{stamp}.xlsx"


def format_markdown_report(
    meta: dict[str, Any],
    results: list[dict[str, Any]],
    elapsed_sec: float,
    xlsx_path: Path | None = None,
) -> str:
    total = len(results)
    ok_items = [r for r in results if not r["issues"]]
    err_items = [r for r in results if r["issues"]]

    cnt_link_fail = sum(1 for r in results if not r["link_ok"])
    cnt_desc_fail = sum(1 for r in results if r["link_ok"] and not r["description_ok"])
    cnt_price_fail = sum(1 for r in results if r["link_ok"] and not r["price_ok"])
    cnt_img_fail = sum(1 for r in results if r["link_ok"] and not r["image_ok"])
    cnt_brand_fail = sum(1 for r in results if r["link_ok"] and not r["brand_ok"])
    cnt_avail_fail = sum(1 for r in results if r["link_ok"] and not r["available_ok"])

    lines: list[str] = []
    subject = meta.get("subject") or Path(meta["file"]).name
    lines.append(f"# Prüfbericht: {subject}")
    lines.append("")
    lines.append(f"- **Datei:** `{meta['file']}`")
    if meta.get("date"):
        lines.append(f"- **Datum:** {meta['date']}")
    if xlsx_path:
        lines.append(f"- **Excel-Report:** `{xlsx_path}`")
    lines.append(f"- **Geprüfte Links:** {total} (Dauer: {elapsed_sec:.1f}s)")
    lines.append(f"- **Vollständig OK:** {len(ok_items)} / {total}")
    lines.append(f"- **Mit Auffälligkeiten:** {len(err_items)}")
    lines.append("")

    if meta.get("notes"):
        lines.append("## Hinweise aus der Mail")
        for note in meta["notes"]:
            lines.append(f"- {note}")
        lines.append("")

    lines.append("## Übersicht nach Prüfkriterium")
    lines.append("")
    lines.append("| Prüfkriterium | Fehler |")
    lines.append("| :--- | :---: |")
    lines.append(f"| Link funktioniert (HTTP 200 / Produktseite) | {cnt_link_fail} |")
    lines.append(f"| Beschreibung vorhanden | {cnt_desc_fail} |")
    lines.append(f"| Preis > 0 € | {cnt_price_fail} |")
    lines.append(f"| Mindestens 1 Produktbild | {cnt_img_fail} |")
    lines.append(f"| Marke genannt | {cnt_brand_fail} |")
    lines.append(f"| Status verfügbar (nicht „nicht verfügbar“) | {cnt_avail_fail} |")
    lines.append("")

    if not err_items:
        lines.append("Alle geprüften Produkte erfüllen sämtliche 6 Kriterien.")
    else:
        lines.append(f"## Fehlerhafte Produkte ({len(err_items)})")
        lines.append("")
        lines.append("| # | Kategorie | Produkt | Probleme | Link |")
        lines.append("| :---: | :--- | :--- | :--- | :--- |")
        for idx, r in enumerate(err_items, 1):
            cat = (r["category"] or "–").replace("|", "\\|")
            title = (r["title"] or "–").replace("|", "\\|")
            issues = ", ".join(r["issues"]).replace("|", "\\|")
            lines.append(f"| {idx} | {cat} | {title} | {issues} | {r['url']} |")

    return "\n".join(lines)


def format_email_body(
    meta: dict[str, Any],
    results: list[dict[str, Any]],
    elapsed_sec: float,
    xlsx_path: Path,
) -> str:
    total = len(results)
    ok_count = sum(1 for r in results if not r["issues"])
    err_items = [r for r in results if r["issues"]]

    cnt_link_fail = sum(1 for r in results if not r["link_ok"])
    cnt_desc_fail = sum(1 for r in results if r["link_ok"] and not r["description_ok"])
    cnt_price_fail = sum(1 for r in results if r["link_ok"] and not r["price_ok"])
    cnt_img_fail = sum(1 for r in results if r["link_ok"] and not r["image_ok"])
    cnt_brand_fail = sum(1 for r in results if r["link_ok"] and not r["brand_ok"])
    cnt_avail_fail = sum(1 for r in results if r["link_ok"] and not r["available_ok"])

    subject = meta.get("subject") or Path(meta["file"]).name
    lines = [
        f"Hallo,",
        "",
        f"anbei der automatische Prüfbericht für „{subject}“ als Excel-Datei ({xlsx_path.name}).",
        "",
        "Kurzübersicht:",
        f"- Geprüfte Links: {total} (Dauer: {elapsed_sec:.1f} s)",
        f"- Vollständig OK: {ok_count} / {total}",
        f"- Mit Auffälligkeiten: {len(err_items)}",
        "",
        "Fehler nach Prüfkriterium:",
        f"- Link fehlerhaft (HTTP/404): {cnt_link_fail}",
        f"- Keine Beschreibung: {cnt_desc_fail}",
        f"- Preis <= 0 € / fehlt: {cnt_price_fail}",
        f"- Kein Produktbild: {cnt_img_fail}",
        f"- Keine Marke genannt: {cnt_brand_fail}",
        f"- Status nicht verfügbar: {cnt_avail_fail}",
    ]
    if meta.get("notes"):
        lines.append("")
        lines.append("Hinweise aus der Original-Mail:")
        for note in meta["notes"]:
            lines.append(f"- {note}")

    if err_items:
        lines.append("")
        lines.append("Übersicht der fehlerhaften Produkte (Details im Anhang, Tab „Fehler“):")
        for idx, r in enumerate(err_items[:30], 1):
            lines.append(f"{idx}. {r['title']} – {', '.join(r['issues'])} ({r['url']})")
        if len(err_items) > 30:
            lines.append(f"... und {len(err_items) - 30} weitere (siehe Excel-Anhang).")

    return "\n".join(lines)


def main() -> int:
    workspace_root = Path(__file__).resolve().parent.parent
    cfg = load_config(workspace_root)

    ap = argparse.ArgumentParser(
        description="Prüft Produkt-Links aus einer wöchentlichen Mail auf 6 Kriterien, erstellt einen Excel-Bericht und versendet ihn optional über Apple Mail."
    )
    ap.add_argument(
        "input_file",
        nargs="?",
        help="Pfad zur Mail-Datei (.msg, .eml, .html, .txt). Wenn leer, wird automatisch die neueste .msg/.eml im Projektordner gesucht.",
    )
    ap.add_argument("--workers", type=int, default=6, help="Anzahl paralleler Abrufe (Standard: 6)")
    ap.add_argument("--min-desc-chars", type=int, default=20, help="Mindestlänge für gültige Beschreibung (Standard: 20)")
    ap.add_argument("--limit", type=int, default=0, help="Optional: nur erste N Links prüfen (für Schnelltests)")
    ap.add_argument("--format", choices=("markdown", "json"), default="markdown", help="Ausgabeformat")
    ap.add_argument("--json-out", help="Optional: vollständige Rohdaten als JSON speichern")
    ap.add_argument("--xlsx-out", help="Pfad für den Excel-Report (.xlsx). Standard: Reports/Pruefbericht_<Name>_<Datum>.xlsx")
    ap.add_argument("--no-xlsx", action="store_true", help="Keinen Excel-Report erzeugen")
    ap.add_argument("--send-mail", action="store_true", help="Excel-Report per Apple Mail versenden")
    ap.add_argument("--mail-to", default="", help="Empfänger-E-Mail-Adresse (überschreibt config.json)")
    ap.add_argument("--mail-sender", default="", help="Optionale Absender-Adresse in Apple Mail (überschreibt config.json)")
    ap.add_argument("--mail-draft", action="store_true", help="Mail nur als Entwurf in Apple Mail öffnen statt direkt senden")
    args = ap.parse_args()

    if args.input_file:
        target = Path(args.input_file).expanduser().resolve()
    else:
        target = find_latest_mail_file(workspace_root)
        if target is None:
            print("Fehler: Keine .msg- oder .eml-Datei im Projektordner gefunden.", file=sys.stderr)
            return 2

    if not target.is_file():
        print(f"Fehler: Datei nicht gefunden: {target}", file=sys.stderr)
        return 2

    meta = extract_links_from_file(target)
    items = meta["items"]
    if not items:
        print(f"Fehler: Keine Produkt-Links in {target} gefunden.", file=sys.stderr)
        return 3

    if args.limit > 0:
        items = items[: args.limit]

    t0 = time.time()
    print(f"Prüfe {len(items)} Links aus '{target.name}' (Workers: {args.workers}) ...", file=sys.stderr)

    results: list[dict[str, Any]] = [None] * len(items)  # type: ignore
    done_count = 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
        future_map = {
            pool.submit(check_single_product, item, args.min_desc_chars): idx
            for idx, item in enumerate(items)
        }
        for fut in concurrent.futures.as_completed(future_map):
            idx = future_map[fut]
            try:
                results[idx] = fut.result()
            except Exception as exc:
                results[idx] = {
                    "url": items[idx]["url"],
                    "final_url": items[idx]["url"],
                    "title": items[idx].get("title", ""),
                    "category": items[idx].get("category", ""),
                    "http_status": 0,
                    "fetch_error": str(exc),
                    "link_ok": False,
                    "description_ok": False,
                    "description_len": 0,
                    "price_ok": False,
                    "price": None,
                    "image_ok": False,
                    "image_count": 0,
                    "brand_ok": False,
                    "brand": "",
                    "available_ok": False,
                    "availability": "",
                    "delivery_text": "",
                    "issues": [f"Interner Prüffehler: {exc}"],
                }
            done_count += 1
            if done_count % 25 == 0 or done_count == len(items):
                print(f"  Fortschritt: {done_count}/{len(items)}", file=sys.stderr)

    elapsed = time.time() - t0

    xlsx_path: Path | None = None
    if not args.no_xlsx:
        if args.xlsx_out:
            xlsx_path = Path(args.xlsx_out).expanduser().resolve()
        else:
            reports_dir = str(cfg.get("reports_dir") or "Reports")
            xlsx_path = build_default_xlsx_path(workspace_root, target, reports_dir)
        write_product_report_xlsx(xlsx_path, meta, results, elapsed)
        print(f"Excel-Report erstellt: {xlsx_path}", file=sys.stderr)

    if args.json_out:
        out_path = Path(args.json_out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(
            json.dumps(
                {
                    "meta": meta,
                    "elapsed_sec": round(elapsed, 2),
                    "xlsx_path": str(xlsx_path) if xlsx_path else "",
                    "results": results,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

    if args.send_mail:
        recipient = args.mail_to.strip() or str(cfg.get("recipient_email") or "").strip()
        sender = args.mail_sender.strip() or str(cfg.get("sender_email") or "").strip()
        draft_only = args.mail_draft or (str(cfg.get("send_mode") or "send").lower() == "draft")
        if not recipient:
            print(
                "Fehler: Keine Empfänger-E-Mail-Adresse angegeben (--mail-to oder recipient_email in config.json).",
                file=sys.stderr,
            )
            return 4
        if xlsx_path is None:
            print("Fehler: --send-mail benötigt einen Excel-Report (nicht mit --no-xlsx kombinieren).", file=sys.stderr)
            return 4

        err_count = sum(1 for r in results if r["issues"])
        base_subject = meta.get("subject") or target.stem
        mail_subject = f"Prüfbericht {base_subject} ({err_count} Auffälligkeiten)"
        mail_body = format_email_body(meta, results, elapsed, xlsx_path)
        send_via_apple_mail(
            to_addr=recipient,
            subject=mail_subject,
            body=mail_body,
            attachment=xlsx_path,
            sender=sender,
            draft_only=draft_only,
        )
        action_txt = "als Entwurf geöffnet" if draft_only else "versendet"
        print(f"Mail erfolgreich über Apple Mail {action_txt} an: {recipient}", file=sys.stderr)

    if args.format == "json":
        print(
            json.dumps(
                {
                    "meta": meta,
                    "elapsed_sec": round(elapsed, 2),
                    "xlsx_path": str(xlsx_path) if xlsx_path else "",
                    "results": results,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
    else:
        print(format_markdown_report(meta, results, elapsed, xlsx_path=xlsx_path))

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
