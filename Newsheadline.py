import base64
import html
import json
import mimetypes
import os
import re
import smtplib
import ssl
import sys
import threading
import time

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta, timezone
from difflib import SequenceMatcher
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import parsedate_to_datetime
from io import BytesIO
from urllib.parse import parse_qs, unquote, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

try:
    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

# --- Configuration ---
MAX_TOTAL = 160
DEDUP_SIMILAR_TITLES = True
DEDUP_THRESHOLD = 0.75
EMAIL_SUBJECT_PREFIX = "Daily News Headlines"
SEND_EMAIL = False

# Optional LLM briefing (OpenAI-compatible /v1/chat/completions).
LLM_API_KEY = (
    os.environ.get("LLM_API_KEY")
    or os.environ.get("DEEPSEEK_API_KEY")
    or os.environ.get("OPENAI_API_KEY")
    or ""
).strip()
LLM_BASE_URL = (
    os.environ.get("LLM_BASE_URL")
    or os.environ.get("VECTIS_BASE_URL")
    or "https://api.openai.com/v1"
).strip().rstrip("/")
LLM_MODEL = os.environ.get("LLM_MODEL", "deepseek-v4-pro").strip()
LLM_REASONING_EFFORT = os.environ.get("LLM_REASONING_EFFORT", "high").strip()
# Stage 1 prep model: clusters/extracts all 100+ articles into a compact fact sheet.
LLM_PREP_MODEL = os.environ.get("LLM_PREP_MODEL", "deepseek-flash").strip()
LLM_PREP_EFFORT = os.environ.get("LLM_PREP_EFFORT", "high").strip()
# Cap digest size; keep streaming enabled for high-effort / reasoning models.
LLM_BRIEFING_MAX_HEADLINES = int(os.environ.get("LLM_BRIEFING_MAX_HEADLINES", "120"))
LLM_BRIEFING_RETRIES = int(os.environ.get("LLM_BRIEFING_RETRIES", "1"))
LLM_STREAM = os.environ.get("LLM_STREAM", "1").strip().lower() not in {"0", "false", "no"}
# Trafilatura body excerpts for grounding (1 representative per cluster keeps cost bounded).
TRAFILATURA_MAX_ARTICLES = int(os.environ.get("TRAFILATURA_MAX_ARTICLES", "36"))
TRAFILATURA_CHARS_PER_ARTICLE = int(os.environ.get("TRAFILATURA_CHARS_PER_ARTICLE", "850"))
TRAFILATURA_TOTAL_CHARS = int(os.environ.get("TRAFILATURA_TOTAL_CHARS", "20000"))
# Keep Chinese/HK sources in the LLM digest even when Bloomberg dominates the scrape list.
BRIEFING_SOURCE_QUOTAS = {
    "Bloomberg": 35,
    "Reuters": 25,
    "Yahoo Finance": 12,
    "Financial Times": 8,
    "CNBC": 8,
    "Seeking Alpha": 6,
    "華爾街見聞": 10,
    "香港經濟日報": 8,
    "信報財經": 8,
}
CHINESE_SOURCES = {"華爾街見聞", "香港經濟日報", "信報財經"}
SOURCE_AUTHORITY = {
    "Bloomberg": 10,
    "Reuters": 9,
    "Financial Times": 8,
    "Yahoo Finance": 7,
    "華爾街見聞": 7,
    "香港經濟日報": 6,
    "信報財經": 6,
    "CNBC": 6,
    "Seeking Alpha": 5,
}
# Prefer archive.ph / r.jina.ai for paywalled Bloomberg bodies when direct fetch fails.
BLOOMBERG_BODY_ARCHIVE_LIMIT = int(os.environ.get("BLOOMBERG_BODY_ARCHIVE_LIMIT", "12"))
BLOOMBERG_BODY_READER_LIMIT = int(os.environ.get("BLOOMBERG_BODY_READER_LIMIT", "14"))
# Resume same-day scrape/briefing from .run_cache/ instead of starting over.
RESUME = os.environ.get("RESUME", "1").strip().lower() not in {"0", "false", "no"}
FORCE_RESCRAPE = os.environ.get("FORCE_RESCRAPE", "").strip().lower() in {"1", "true", "yes"}
FORCE_BRIEFING = os.environ.get("FORCE_BRIEFING", "").strip().lower() in {"1", "true", "yes"}
FORCE_BODIES = os.environ.get("FORCE_BODIES", "").strip().lower() in {"1", "true", "yes"}
FORCE_PREP = os.environ.get("FORCE_PREP", "").strip().lower() in {"1", "true", "yes"}

# Edit this prompt to change how the 24h summary & commentary is written.
# Prefer Trafilatura body excerpts when present; otherwise RSS/meta summaries + headlines.
BRIEFING_SYSTEM_PROMPT = (
    "You are a senior institutional global macro and financial markets analyst. "
    "Write a crisp, factual 24-hour markets briefing using ONLY the provided source digest "
    "and MARKET PERFORMANCE table. "
    "Prioritize full article text over RSS summaries and headlines. "
    "Digest Chinese and Hong Kong sources (華爾街見聞, 香港經濟日報, 信報財經) fully and "
    "present their facts in clear English. "
    "Never invent figures, quotes, catalysts, or outcomes not present in the supplied material. "
    "Merge overlapping stories into single bullets and omit all source labels or article citations."
)

BRIEFING_USER_INSTRUCTIONS = """\
Write a crisp, concise 24-hour global markets briefing for {date_str} based strictly on the supplied source material.

CONTENT RULES:
- Focus on the last 24 hours: index performance, macro data, central banks/rates, earnings, policy/geopolitics, and notable industry/sector developments.
- Merge overlapping stories across outlets into a single point.
- Keep figures, percentages, and dates accurate to the source material; do not guess missing numbers.
- Do NOT include any source names, outlet tags, URLs, or article IDs anywhere in the output (no "Sources:", no "(Bloomberg #1)", no "[WSCN]").
- Translate Chinese/HK source facts into natural English.
- Keep sentences short and punchy — avoid bulky, multi-clause sentences.

OUTPUT FORMAT (use bullet points throughout; bold the first sentence of every bullet):

Market Overview:
- **Opening summary of 24h market tone and equity moves.** Quote exact 1D / MTD / YTD figures from the MARKET PERFORMANCE table where relevant. Treasury yields present in bps move instead of percentage move..
- **Rates, FX, commodities, and VIX snapshot.** Add brief cross-asset context from the past 24 hours.
- (Up to 3 concise bullets.)

Key Themes:

US:
- **Short first sentence on the top US market/macro development.** Optional brief follow-up sentence on key detail or impact.
- (Up to 4 bullets, ranked by impact, highest first.)

Asia:
- **Short first sentence on the top Asia / China / HK development.** Optional brief follow-up sentence on key detail or impact.
- (Up to 4 bullets, ranked by impact, highest first.)

EU:
- **Short first sentence on the top European development.** Optional brief follow-up sentence on key detail or impact.
- (Up to 3 bullets, ranked by impact, highest first.)

Others:
- **Short first sentence on the top EM / Rest of World development.** Optional brief follow-up sentence on key detail or impact.
- (Up to 3 bullets, ranked by impact, highest first. Omit only if empty.)

Geopolitics:
- **Short first sentence on a notable geopolitical, trade, defense, or sanctions development.** Brief context on why it matters.
- (Up to 4 bullets covering interesting geopolitical stories from the sources.)

Industry News:
- **Deals and industry:** Group notable M&A, capex, restructuring, or corporate moves (e.g., orders, plant closures, IPOs, layoffs) into 1-2 tight sentences.
- **AI, tech, and sector themes:** Group notable product launches, chip/cloud moves, cybersecurity, energy, or consumer trends into 1-2 tight sentences.
- (Up to 3 opportunistic bullets for interesting sector/corporate stories not already covered above.)

Sentiment Breakdown:
- **Bullish:** Short, precise comma-separated or semicolon-separated list of the main market-positive drivers from the above.
- **Bearish:** Short, precise comma-separated or semicolon-separated list of the main market-negative risks/headwinds from the above.

STYLE:
- Bullet points only under each heading.
- Wrap ONLY the first sentence (or label before the colon in Industry News / Sentiment Breakdown) in **double asterisks**.
- Keep sentences tight and scannable; target ~500-700 words total.
- Use standard UTF-8 punctuation; avoid broken characters.
"""


def _llm_endpoint_candidates(base_url):
    """Return plausible OpenAI-compatible chat completion URLs for a base URL."""
    from urllib.parse import urlparse

    base = (base_url or "").strip().rstrip("/")
    if not base:
        return []
    parsed = urlparse(base)
    # If the secret already points at .../chat/completions, use it as-is.
    if parsed.path.rstrip("/").endswith("/chat/completions"):
        return [base]
    candidates = [f"{base}/chat/completions"]
    # Many gateways expect .../v1 as the OpenAI base_url.
    if not parsed.path.rstrip("/").endswith("/v1"):
        candidates.append(f"{base}/v1/chat/completions")
    # Deduplicate while preserving order.
    seen = set()
    ordered = []
    for url in candidates:
        if url not in seen:
            seen.add(url)
            ordered.append(url)
    return ordered


def _safe_llm_host(base_url):
    from urllib.parse import urlparse

    parsed = urlparse((base_url or "").strip())
    return f"{parsed.scheme}://{parsed.netloc}{parsed.path}".rstrip("/") or "(empty)"

# Email: set EMAIL_USER + EMAIL_PASS (Gmail App Password) to send via SMTP.
# Falls back to local Outlook on Windows when SMTP secrets are not set.
EMAIL_TO = os.environ.get("EMAIL_TO", "hchan@penjing-am.com")
EMAIL_USER = os.environ.get("EMAIL_USER", "").strip()
EMAIL_PASS = os.environ.get("EMAIL_PASS", "").replace(" ", "").strip()
EMAIL_FROM = os.environ.get("EMAIL_FROM", EMAIL_USER).strip()
EMAIL_CC = os.environ.get("EMAIL_CC", "").strip()
SMTP_HOST = os.environ.get("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
# Display size in the email. File is 2x so it stays sharp on phone screens.
THUMB_DISPLAY_PX = 56
THUMB_FILE_PX = 112

SOURCE_LIMITS = {
    "Bloomberg": 50,
    "Reuters": 60,
    "Financial Times": 10,
    "Seeking Alpha": 10,
    "CNBC": 10,
    "Yahoo Finance": 15,
    "華爾街見聞": 10,
    "香港經濟日報": 10,
    "信報財經": 10,
}

LOGOS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logos")

# User-provided logos — never auto-generate placeholders for these.
CUSTOM_LOGO_FILES = {"bloomberg.png", "reuters.png", "hket.png"}

SOURCE_LOGO_SPECS = {
    "Bloomberg": ("bloomberg.png", "Bloomberg", "#2800FF", "#FFFFFF"),
    "Reuters": ("reuters.png", "Reuters", "#FF8000", "#FFFFFF"),
    "Financial Times": ("financial_times.png", "Financial Times", "#FFF1E5", "#333333"),
    "CNBC": ("cnbc.png", "CNBC", "#005594", "#FFFFFF"),
    "Seeking Alpha": ("seeking_alpha.png", "Seeking Alpha", "#FF7200", "#FFFFFF"),
    "Yahoo Finance": ("yahoo_finance.png", "Yahoo Finance", "#6001D2", "#FFFFFF"),
    "華爾街見聞": ("wallstreetcn.png", "华尔街见闻", "#C41E3A", "#FFFFFF"),
    "香港經濟日報": ("hket.png", "香港經濟日報", "#003366", "#FFFFFF"),
    "信報財經": ("hkej.png", "信報財經", "#8B0000", "#FFFFFF"),
}

# Same request the Most Popular tab on /latest makes. maxAge is 24 hours in ms.
BLOOMBERG_POPULAR_URL = (
    "https://personalization.bloomberg.com/popular/resources"
    "?minAge=0&maxAge=86400000&limit=50&facets=Story%7CAll"
)
BLOOMBERG_LATEST_URL = "https://www.bloomberg.com/latest"
BLOOMBERG_SUMMARY_FEEDS = (
    "https://feeds.bloomberg.com/markets/news.rss",
    "https://feeds.bloomberg.com/economics/news.rss",
    "https://feeds.bloomberg.com/politics/news.rss",
    "https://feeds.bloomberg.com/technology/news.rss",
    "https://feeds.bloomberg.com/industries/news.rss",
    "https://feeds.bloomberg.com/wealth/news.rss",
)
# Existing archive.ph snapshots only. Submitting new captures hits a captcha and rate limit.
ARCHIVE_SUMMARY_LIMIT = 8
# Public reader fallback when Bloomberg and archive.ph both have no text yet.
READER_SUMMARY_LIMIT = 12

BLOOMBERG_SKIP_TITLE_PATTERNS = (
    r"^Latest ",
    r"Podcast$",
    r"^Odd Lots:",
    r"MLIV$",
)
BLOOMBERG_SKIP_URL_PATTERNS = (
    r"/news/videos/",
    r"/news/audio/",
    r"/news/newsletters/",
)

today = date.today().strftime("%d %b %Y")
headers = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
results = []
seen_titles = []
_seen_title_keys = set()
_RESULTS_LOCK = threading.Lock()
filePath = os.path.dirname(os.path.abspath(__file__))
_LOCAL_IMAGE_CACHE = {}
_THREAD_LOCAL = threading.local()
_CACHE_DAY = date.today().isoformat()
CACHE_DIR = os.path.join(filePath, ".run_cache", _CACHE_DAY)
ARTICLES_CACHE_PATH = os.path.join(CACHE_DIR, "articles.json")
SOURCES_DONE_PATH = os.path.join(CACHE_DIR, "sources_done.json")
BODIES_CACHE_PATH = os.path.join(CACHE_DIR, "bodies.json")
PREP_CACHE_PATH = os.path.join(CACHE_DIR, "prep_notes.txt")
BRIEFING_CACHE_PATH = os.path.join(CACHE_DIR, "briefing.txt")


def _ensure_cache_dir():
    os.makedirs(CACHE_DIR, exist_ok=True)


def _load_json(path, default):
    try:
        if os.path.isfile(path):
            with open(path, "r", encoding="utf-8") as handle:
                return json.load(handle)
    except Exception as exc:
        print(f"Cache load skipped ({os.path.basename(path)}): {exc}")
    return default


def _save_json(path, payload):
    _ensure_cache_dir()
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def restore_results_from_articles(articles_list):
    """Rebuild global results/seen_titles from a cached article list."""
    global results, seen_titles, _seen_title_keys
    with _RESULTS_LOCK:
        results = []
        seen_titles = []
        _seen_title_keys = set()
        for article in articles_list or []:
            title = (article.get("title") or "").strip()
            if not title:
                continue
            key = normalize_title(title)
            results.append(
                {
                    "source": article.get("source", ""),
                    "title": title,
                    "url": article.get("url", ""),
                    "summary": article.get("summary", ""),
                    "image_url": article.get("image_url", ""),
                    "body": article.get("body", ""),
                }
            )
            seen_titles.append(title)
            _seen_title_keys.add(key)


def get_http_session():
    session = getattr(_THREAD_LOCAL, "session", None)
    if session is None:
        session = requests.Session()
        retry = Retry(
            total=2,
            backoff_factor=0.4,
            status_forcelist=(500, 502, 503, 504),
            allowed_methods=frozenset({"GET", "HEAD"}),
        )
        adapter = HTTPAdapter(pool_connections=16, pool_maxsize=16, max_retries=retry)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        _THREAD_LOCAL.session = session
    return session


def http_get(url, **kwargs):
    kwargs.setdefault("headers", headers)
    kwargs.setdefault("timeout", 25)
    return get_http_session().get(url, **kwargs)


def ensure_logos():
    os.makedirs(LOGOS_DIR, exist_ok=True)
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return

    for _source, (filename, label, bg, fg) in SOURCE_LOGO_SPECS.items():
        if filename in CUSTOM_LOGO_FILES:
            continue
        path = os.path.join(LOGOS_DIR, filename)
        if os.path.isfile(path):
            continue
        img = Image.new("RGB", (400, 200), bg)
        draw = ImageDraw.Draw(img)
        try:
            font = ImageFont.truetype("arial.ttf", 28)
        except OSError:
            font = ImageFont.load_default()
        bbox = draw.textbbox((0, 0), label, font=font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        draw.text(
            ((400 - text_width) / 2, (200 - text_height) / 2),
            label,
            fill=fg,
            font=font,
        )
        img.save(path)


ensure_logos()

DEFAULT_IMAGES = {
    source: os.path.join(LOGOS_DIR, spec[0]) for source, spec in SOURCE_LOGO_SPECS.items()
}


def is_remote_image_url(image_url):
    return image_url.startswith("http://") or image_url.startswith("https://")


def local_image_to_data_uri(image_path):
    if image_path in _LOCAL_IMAGE_CACHE:
        return _LOCAL_IMAGE_CACHE[image_path]
    if not image_path or not os.path.isfile(image_path):
        return ""
    mime_type = mimetypes.guess_type(image_path)[0] or "image/png"
    with open(image_path, "rb") as image_file:
        encoded = base64.b64encode(image_file.read()).decode("ascii")
    data_uri = f"data:{mime_type};base64,{encoded}"
    _LOCAL_IMAGE_CACHE[image_path] = data_uri
    return data_uri


def extract_page_summary(soup):
    candidates = []

    for prop in ("og:description",):
        meta = soup.find("meta", property=prop)
        if meta and meta.get("content"):
            candidates.append(meta["content"].strip())

    for name in ("twitter:description", "description"):
        meta = soup.find("meta", attrs={"name": name})
        if meta and meta.get("content"):
            candidates.append(meta["content"].strip())

    for script in soup.find_all("script", type="application/ld+json"):
        if not script.string:
            continue
        try:
            data = json.loads(script.string)
        except json.JSONDecodeError:
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            if isinstance(item, dict):
                for key in ("description", "abstract"):
                    value = item.get(key)
                    if isinstance(value, str) and value.strip():
                        candidates.append(value.strip())

    for selector in (
        ".o-topper__standfirst",
        "[data-trackable='standfirst']",
        "div[data-trackable='body'] p",
        ".article__content-body p",
        ".article-body__content p",
        "[data-testid='paragraph']",
    ):
        element = soup.select_one(selector)
        if element:
            text = element.get_text(" ", strip=True)
            if len(text) >= 40:
                candidates.append(text)

    seen = set()
    best = ""
    for candidate in candidates:
        normalized = " ".join(candidate.split())
        key = normalized.lower()
        if key in seen or len(normalized) < 20:
            continue
        seen.add(key)
        if len(normalized) > len(best):
            best = normalized
    return best


def extract_bing_news_url(bing_link):
    query = parse_qs(urlparse(bing_link).query)
    return unquote(query.get("url", [""])[0]).strip()


def is_weak_summary(summary, title):
    if not summary:
        return True
    normalized_summary = " ".join(summary.lower().split())
    normalized_title = " ".join(title.lower().split())
    if normalized_summary == normalized_title:
        return True
    if normalized_summary == f"{normalized_title} reuters":
        return True
    if normalized_summary.startswith(normalized_title) and len(normalized_summary) <= len(
        normalized_title
    ) + 12:
        return True
    return False


def normalize_title(title):
    return " ".join(title.lower().split())


def is_duplicate_title(title):
    normalized = normalize_title(title)
    if normalized in _seen_title_keys:
        return True
    if not DEDUP_SIMILAR_TITLES:
        return False
    for seen in seen_titles:
        if SequenceMatcher(None, normalized, normalize_title(seen)).ratio() >= DEDUP_THRESHOLD:
            return True
    return False


def add_result(source, title, url, summary="", image_url=""):
    title = title.strip()
    url = url.strip()
    summary = summary.strip()
    image_url = image_url.strip()
    if not title or not url:
        return False
    with _RESULTS_LOCK:
        if is_duplicate_title(title):
            return False
        seen_titles.append(title)
        _seen_title_keys.add(normalize_title(title))
        results.append(
            {
                "source": source,
                "title": title,
                "url": url,
                "summary": summary,
                "image_url": image_url or DEFAULT_IMAGES.get(source, ""),
            }
        )
        return True


def fetch_soup(url, parser="html.parser"):
    response = http_get(url, timeout=30)
    response.raise_for_status()
    parsers = ["xml", "html.parser"] if parser == "xml" else [parser]
    last_error = None
    for name in parsers:
        try:
            soup = BeautifulSoup(response.content, name)
        except Exception as exc:
            last_error = exc
            continue
        if parser == "xml" and name == "html.parser":
            if not (soup.find("item") or soup.find("url") or soup.find("entry")):
                continue
        return soup
    if last_error:
        raise last_error
    return BeautifulSoup(response.content, "html.parser")


def strip_html(text):
    if not text:
        return ""
    if "<" not in text and "&" not in text:
        return " ".join(text.split())
    return BeautifulSoup(text, "html.parser").get_text(" ", strip=True)


def should_skip_bloomberg_item(title, url):
    for pattern in BLOOMBERG_SKIP_TITLE_PATTERNS:
        if re.search(pattern, title, re.IGNORECASE):
            return True
    for pattern in BLOOMBERG_SKIP_URL_PATTERNS:
        if re.search(pattern, url, re.IGNORECASE):
            return True
    return False


def normalize_bloomberg_url(url):
    if url.startswith("/"):
        url = "https://www.bloomberg.com" + url
    return url.split("?")[0]


def bloomberg_thumbnail(image_url):
    """Use a small JPEG rendition. The original -1x-1 file is often 150KB+."""
    image_url = (image_url or "").strip()
    if image_url.startswith("//"):
        image_url = "https:" + image_url
    return re.sub(
        r"/-1x-1\.(?:jpg|jpeg|png|webp)(?:\?.*)?$",
        "/240x160.jpg",
        image_url,
        flags=re.IGNORECASE,
    )


def parse_bloomberg_published_at(value):
    value = (value or "").strip()
    if not value:
        return None
    for fmt in ("%b %d, %Y %I:%M:%S %p UTC", "%Y-%m-%dT%H:%M:%S%z"):
        try:
            parsed = datetime.strptime(value, fmt)
        except ValueError:
            continue
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed.astimezone(timezone.utc)
    return None


def collect_bloomberg_rss_items():
    def _fetch_feed(feed_url):
        try:
            soup = fetch_soup(feed_url, parser="xml")
        except Exception as exc:
            print(f"Bloomberg feed skipped ({feed_url}): {exc}")
            return []
        rows = []
        for item in soup.find_all("item"):
            url = item.link.text.strip() if item.link else ""
            if not url:
                continue
            rows.append(
                {
                    "title": item.title.text.strip() if item.title else "",
                    "url": url,
                    "summary": item.description.text.strip() if item.description else "",
                }
            )
        return rows

    items = []
    seen_urls = set()
    with ThreadPoolExecutor(max_workers=len(BLOOMBERG_SUMMARY_FEEDS)) as pool:
        for feed_items in pool.map(_fetch_feed, BLOOMBERG_SUMMARY_FEEDS):
            for entry in feed_items:
                if entry["url"] in seen_urls:
                    continue
                seen_urls.add(entry["url"])
                items.append(entry)
    return items


def bloomberg_summary_index():
    """RSS has no photos, but it does have the standfirst for many of the same URLs."""
    index = {}
    for item in collect_bloomberg_rss_items():
        url = normalize_bloomberg_url(item["url"])
        summary = strip_html(item.get("summary", ""))
        if url and summary:
            index[url] = summary
    return index


def is_noise_summary_line(text):
    lowered = text.lower()
    return any(
        marker in lowered
        for marker in (
            "bloomberg opinion columnist",
            "was previously",
            "bureau chief",
            "houses the ",
            "headquarters, in ",
            "photographer:",
            "source:",
        )
    )


def lookup_archive_snapshot(url):
    """Redirect target of /newest/ when a real snapshot already exists."""
    response = http_get(
        f"https://archive.ph/newest/{url}",
        timeout=20,
        allow_redirects=False,
    )
    if response.status_code not in (301, 302, 303, 307, 308):
        return ""
    location = response.headers.get("Location") or ""
    if location.startswith("/"):
        location = "https://archive.ph" + location
    if re.search(r"https://archive\.ph/\d{14}/", location):
        return location
    return ""


def summary_from_archive_html(page_html, title):
    soup = BeautifulSoup(page_html, "html.parser")
    article = soup.find("article")
    if not article:
        return ""
    title_key = normalize_title(title)
    for element in article.find_all("div"):
        if element.find("div"):
            continue
        text = " ".join(element.get_text(" ", strip=True).split())
        if len(text) < 80 or len(text) > 450:
            continue
        if normalize_title(text) == title_key or is_noise_summary_line(text):
            continue
        return text
    return ""


def fetch_archive_summary(url, title):
    snapshot = lookup_archive_snapshot(url)
    if not snapshot:
        return ""
    response = http_get(snapshot, timeout=30)
    if response.status_code != 200 or "Are you a robot" in response.text[:500]:
        return ""
    return summary_from_archive_html(response.text, title)


def summary_from_reader_text(markdown, title):
    started = False
    for line in markdown.splitlines():
        line = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", line)
        line = line.replace("**", "").strip()
        if "Takeaways" in line:
            started = True
            continue
        if not started or len(line) < 80:
            continue
        if normalize_title(line) == normalize_title(title) or is_noise_summary_line(line):
            continue
        return line[:500]
    return ""


def fetch_reader_summary(url, title):
    response = http_get(f"https://r.jina.ai/{url}", timeout=35)
    if response.status_code != 200:
        return ""
    return summary_from_reader_text(response.text, title)


def _clean_body_text(text):
    return re.sub(r"\s+", " ", (text or "")).strip()


def body_from_archive_html(page_html, title=""):
    """Longer body extract from an archive.ph snapshot page."""
    try:
        import trafilatura

        text = trafilatura.extract(
            page_html,
            include_comments=False,
            include_tables=False,
            favor_precision=True,
        )
        text = _clean_body_text(text)
        if len(text) >= 120:
            return text
    except Exception:
        pass
    soup = BeautifulSoup(page_html, "html.parser")
    article = soup.find("article") or soup.body
    if not article:
        return ""
    title_key = normalize_title(title)
    chunks = []
    for element in article.find_all(["p", "div"]):
        if element.find(["p", "div"]):
            continue
        text = " ".join(element.get_text(" ", strip=True).split())
        if len(text) < 60 or len(text) > 1200:
            continue
        if normalize_title(text) == title_key or is_noise_summary_line(text):
            continue
        chunks.append(text)
        if sum(len(c) for c in chunks) >= TRAFILATURA_CHARS_PER_ARTICLE:
            break
    return _clean_body_text(" ".join(chunks))


def fetch_archive_body(url, title=""):
    snapshot = lookup_archive_snapshot(url)
    if not snapshot:
        return ""
    response = http_get(snapshot, timeout=35)
    if response.status_code != 200 or "Are you a robot" in response.text[:500]:
        return ""
    return body_from_archive_html(response.text, title=title)


def fetch_reader_body(url, title=""):
    """Use r.jina.ai markdown and keep several paragraphs, not just one standfirst."""
    response = http_get(f"https://r.jina.ai/{url}", timeout=45)
    if response.status_code != 200:
        return ""
    title_key = normalize_title(title)
    chunks = []
    started = False
    for line in response.text.splitlines():
        line = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", line)
        line = line.replace("**", "").strip()
        if not line:
            continue
        if "Takeaways" in line or line.startswith("Title:") or line.startswith("URL Source:"):
            started = True
            continue
        if line.startswith("Markdown Content:"):
            started = True
            continue
        if not started:
            # Some reader responses omit the header block.
            if len(line) >= 80:
                started = True
            else:
                continue
        if len(line) < 60:
            continue
        if normalize_title(line) == title_key or is_noise_summary_line(line):
            continue
        chunks.append(line)
        if sum(len(c) for c in chunks) >= TRAFILATURA_CHARS_PER_ARTICLE:
            break
    return _clean_body_text(" ".join(chunks))


def fill_bloomberg_summary(url, title, summary, budget):
    """RSS first, then an existing archive.ph snapshot, then a reader proxy."""
    if summary:
        budget["rss"] += 1
        return summary
    if budget["archive_tries"] < ARCHIVE_SUMMARY_LIMIT and not budget["archive_off"]:
        budget["archive_tries"] += 1
        try:
            text = fetch_archive_summary(url, title)
        except Exception as exc:
            budget["archive_off"] = True
            print(f"Archive lookup stopped: {exc}")
            text = ""
        time.sleep(1)
        if text:
            budget["archive"] += 1
            return text
    if budget["reader_tries"] < READER_SUMMARY_LIMIT and not budget["reader_off"]:
        budget["reader_tries"] += 1
        try:
            text = fetch_reader_summary(url, title)
        except Exception as exc:
            budget["reader_off"] = True
            print(f"Reader lookup stopped: {exc}")
            text = ""
        if text:
            budget["reader"] += 1
            return text
    budget["missing"] += 1
    return ""


def fetch_bloomberg_popular_stories():
    request_headers = dict(headers)
    request_headers["Accept"] = "application/json,text/plain,*/*"
    request_headers["Referer"] = BLOOMBERG_LATEST_URL
    response = http_get(BLOOMBERG_POPULAR_URL, headers=request_headers, timeout=30)
    response.raise_for_status()
    payload = response.json()
    stories = payload.get("Story|All") or []
    if not isinstance(stories, list):
        return []
    return stories


def scrape_bloomberg_from_rss(limit):
    """Fallback when the Most Popular API is unavailable."""
    items = collect_bloomberg_rss_items()
    count = 0
    for item in items:
        title = item["title"]
        url = item["url"]
        if should_skip_bloomberg_item(title, url):
            continue
        summary = strip_html(item.get("summary", ""))
        if add_result("Bloomberg", title, url, summary=summary):
            count += 1
        if count >= limit:
            break
    return count


def scrape_bloomberg(limit=None):
    """Most Popular on bloomberg.com/latest, every story published in the last 24 hours."""
    limit = limit or SOURCE_LIMITS["Bloomberg"]
    try:
        stories = fetch_bloomberg_popular_stories()
    except Exception as exc:
        print(f"Bloomberg popular API skipped: {exc}")
        scrape_bloomberg_from_rss(min(limit, 10))
        return

    summaries = bloomberg_summary_index()
    cutoff = datetime.now(timezone.utc) - timedelta(hours=24)
    candidates = []
    for story in stories:
        title = (story.get("headline") or "").strip()
        url = normalize_bloomberg_url(story.get("url") or "")
        if not title or not url or should_skip_bloomberg_item(title, url):
            continue
        published_at = parse_bloomberg_published_at(story.get("publishedAt") or "")
        if published_at is not None and published_at < cutoff:
            continue
        candidates.append(
            {
                "title": title,
                "url": url,
                "summary": summaries.get(url, ""),
                "image_url": bloomberg_thumbnail(story.get("thumbnailUrl") or ""),
            }
        )
        if len(candidates) >= limit:
            break

    rss_hits = sum(1 for c in candidates if c["summary"])
    archive_hits = 0
    archive_tries = 0
    for item in candidates:
        if item["summary"] or archive_tries >= ARCHIVE_SUMMARY_LIMIT:
            continue
        archive_tries += 1
        try:
            text = fetch_archive_summary(item["url"], item["title"])
        except Exception as exc:
            print(f"Archive lookup stopped: {exc}")
            break
        time.sleep(1)
        if text:
            item["summary"] = text
            archive_hits += 1

    reader_targets = [item for item in candidates if not item["summary"]][:READER_SUMMARY_LIMIT]
    reader_hits = 0
    if reader_targets:
        def _fetch_reader(entry):
            try:
                return entry, fetch_reader_summary(entry["url"], entry["title"])
            except Exception:
                return entry, ""

        with ThreadPoolExecutor(max_workers=6) as pool:
            for entry, text in pool.map(_fetch_reader, reader_targets):
                if text:
                    entry["summary"] = text
                    reader_hits += 1

    count = 0
    missing = 0
    for item in candidates:
        if not item["summary"]:
            missing += 1
        if add_result(
            "Bloomberg",
            item["title"],
            item["url"],
            summary=item["summary"],
            image_url=item["image_url"],
        ):
            count += 1

    print(
        "Bloomberg summaries: "
        f"rss={rss_hits} archive={archive_hits} "
        f"reader={reader_hits} missing={missing}"
    )
    if count == 0:
        scrape_bloomberg_from_rss(min(limit, 10))


def enrich_article_metadata(article):
    if article.get("summary") and article.get("image_url"):
        return article
    try:
        response = http_get(article["url"], timeout=20)
        if response.status_code != 200:
            return article
        soup = BeautifulSoup(response.content, "html.parser")
        if not article.get("summary"):
            summary = extract_page_summary(soup)
            if summary:
                article["summary"] = summary
        if not article.get("image_url"):
            meta = soup.find("meta", property="og:image")
            if meta and meta.get("content"):
                article["image_url"] = meta["content"].strip()
    except Exception:
        pass
    return article


def _xml_local_name(tag):
    return (tag or "").split(":")[-1].lower()


def _xml_text(node, *tag_names):
    if node is None:
        return ""
    wanted = {_xml_local_name(name) for name in tag_names}
    for name in tag_names:
        element = node.find(name)
        if element and element.get_text(strip=True):
            return element.get_text(strip=True)
    for element in node.find_all(True):
        if _xml_local_name(element.name) in wanted and element.get_text(strip=True):
            return element.get_text(strip=True)
    return ""


def _xml_image_url(node):
    """Sitemap image tags are namespaced, so a plain find('image:loc') misses them."""
    if node is None:
        return ""
    for element in node.find_all(True):
        local = _xml_local_name(element.name)
        parent = _xml_local_name(getattr(element.parent, "name", ""))
        if local in {"loc", "url", "thumbnail"} and "image" in (
            (element.name or "").lower(),
            parent,
        ):
            text = element.get("url") or element.get_text(strip=True)
            if text.startswith("http"):
                return text
        if local in {"content", "thumbnail"} and element.get("url", "").startswith("http"):
            return element["url"]
    return ""


REUTERS_SECTIONS = (
    ("US", "/markets/us/"),
    ("Asia Pacific", "/markets/asia/"),
    ("Europe", "/markets/europe/"),
)


def parse_news_datetime(value):
    value = (value or "").strip()
    if not value:
        return None
    if value.endswith("Z"):
        value = value[:-1] + "+00:00"
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError:
        try:
            parsed = parsedate_to_datetime(value)
        except (TypeError, ValueError, IndexError):
            return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def reuters_within_24h(published_at):
    if published_at is None:
        return False
    return published_at >= datetime.now(timezone.utc) - timedelta(hours=24)


def fetch_reuters_section_articles(section_id):
    """The JSON feed behind reuters.com/markets/us, /asia, and /europe."""
    query = json.dumps(
        {
            "website": "reuters",
            "section_id": section_id,
            "fetch_type": "collection_or_section",
            "size": 40,
            "offset": 0,
            "arc-site": "reuters",
        },
        separators=(",", ":"),
    )
    url = (
        "https://www.reuters.com/pf/api/v3/content/fetch/"
        "articles-by-section-alias-or-id-v1?query="
        + requests.utils.quote(query)
        + "&_website=reuters"
    )
    request_headers = dict(headers)
    request_headers["Accept"] = "application/json"
    request_headers["Referer"] = "https://www.reuters.com" + section_id
    response = http_get(url, headers=request_headers, timeout=25)
    response.raise_for_status()
    payload = response.json()
    return ((payload.get("result") or {}).get("articles")) or []


def scrape_reuters_sections(limit):
    count = 0
    for label, section_id in REUTERS_SECTIONS:
        articles = fetch_reuters_section_articles(section_id)
        section_count = 0
        for article in articles:
            title = (article.get("title") or article.get("basic_headline") or "").strip()
            url = (article.get("canonical_url") or "").strip()
            if url.startswith("/"):
                url = "https://www.reuters.com" + url
            url = url.split("?")[0]
            published_at = parse_news_datetime(
                article.get("published_time") or article.get("display_time") or ""
            )
            if not title or not url or not reuters_within_24h(published_at):
                continue
            description = article.get("description") or ""
            if isinstance(description, dict):
                description = description.get("basic") or ""
            thumbnail = article.get("thumbnail") or {}
            image_url = thumbnail.get("url", "") if isinstance(thumbnail, dict) else ""
            summary = f"{label}. {description.strip()}".strip()
            if add_result("Reuters", title, url, summary=summary, image_url=image_url):
                count += 1
                section_count += 1
            if count >= limit:
                break
        print(f"Reuters {label}: {section_count} from the last 24h")
        if count >= limit:
            break
    return count


def scrape_reuters_sitemap(limit):
    soup = fetch_soup(
        "https://www.reuters.com/arc/outboundfeeds/news-sitemap/?outputType=xml",
        parser="xml",
    )
    preferred = ("/business/", "/markets/", "/world/", "/legal/", "/technology/")
    skipped = ("/sports/", "/lifestyle/", "/podcasts/", "/es/", "/pt/", "/fr/", "/ar/", "/jp/")

    ranked = []
    for node in soup.find_all("url"):
        url = ""
        for element in node.find_all(True):
            if _xml_local_name(element.name) == "loc" and element.parent == node:
                url = element.get_text(strip=True)
                break
        if not url.startswith("https://www.reuters.com/"):
            continue
        path = url.replace("https://www.reuters.com", "", 1)
        if path.startswith(skipped):
            continue
        rank = 0 if path.startswith(preferred[:2]) else 1 if path.startswith(preferred) else 2
        if rank == 2:
            continue
        ranked.append((rank, url, node))

    count = 0
    for _rank, url, node in sorted(ranked, key=lambda row: row[0]):
        title = _xml_text(node, "news:title", "title")
        image_url = _xml_image_url(node)
        if add_result("Reuters", title, url, image_url=image_url):
            count += 1
        if count >= limit:
            break
    return count


def is_reuters_quote_title(title):
    """Filter out stock quote / ticker lookup pages from Google News Reuters results."""
    cleaned = (title or "").strip()
    if not cleaned:
        return True
    if "stock price & latest news" in cleaned.lower():
        return True
    if re.match(r"^[A-Za-z0-9._-]{1,12}\.[A-Za-z]{1,4}(?:\s*-\s*)?$", cleaned):
        return True
    return False


def scrape_reuters_bing(limit):
    """Section pages are DataDome-walled. Combine Bing and Google News RSS for 24h markets."""
    feed_specs = [
        (label, section_id.rstrip("/"), f"https://www.bing.com/news/search?format=rss&count=40&q={requests.utils.quote(f'site:reuters.com{section_id.rstrip(chr(47))}')}", "bing")
        for label, section_id in REUTERS_SECTIONS
    ]
    feed_specs.append(
        ("Markets", "/markets", f"https://www.bing.com/news/search?format=rss&count=40&q={requests.utils.quote('site:reuters.com/markets')}", "bing")
    )
    for label, section_id in REUTERS_SECTIONS:
        section_path = section_id.rstrip("/")
        feed_specs.append(
            (label, section_path, f"https://news.google.com/rss/search?q=site:reuters.com{section_path}+when:1d&hl=en-US&gl=US&ceid=US:en", "google")
        )
    feed_specs.append(
        ("Markets", "/markets", "https://news.google.com/rss/search?q=site:reuters.com/markets+when:1d&hl=en-US&gl=US&ceid=US:en", "google")
    )

    def _fetch_feed(spec):
        label, section_path, feed_url, kind = spec
        try:
            soup = fetch_soup(feed_url, parser="xml")
        except Exception:
            return label, section_path, kind, []
        return label, section_path, kind, soup.find_all("item")

    with ThreadPoolExecutor(max_workers=6) as pool:
        fetched = list(pool.map(_fetch_feed, feed_specs))

    count = 0
    region_counts = {}
    for label, section_path, kind, items in fetched:
        if count >= limit:
            break
        added_here = 0
        for item in items:
            if count >= limit:
                break
            title = item.title.text.strip() if item.title else ""
            title = re.sub(r"\s+-\s+Reuters$", "", title).strip()
            if is_reuters_quote_title(title):
                continue
            raw_link = item.link.text.strip() if item.link else ""
            if kind == "bing":
                article_url = extract_bing_news_url(raw_link)
                path = urlparse(article_url).path
                if not title or not path.startswith(section_path):
                    continue
                summary = strip_html(item.description.text if item.description else "")
                if is_weak_summary(summary, title):
                    summary = ""
                image_url = _xml_text(item, "Image")
            else:
                article_url = raw_link
                if not title or not article_url:
                    continue
                summary = ""
                image_url = ""
            published_at = parse_news_datetime(item.pubDate.text if item.pubDate else "")
            if not reuters_within_24h(published_at):
                continue
            full_summary = f"{label}. {summary}".strip() if summary else f"{label}."
            if add_result("Reuters", title, article_url, summary=full_summary, image_url=image_url):
                count += 1
                added_here += 1
        region_counts[label] = region_counts.get(label, 0) + added_here

    for label in ("US", "Asia Pacific", "Europe", "Markets"):
        if region_counts.get(label):
            print(f"Reuters {label}: {region_counts[label]} from the last 24h")
    return count


def scrape_reuters(limit=None):
    """US, Asia, and Europe market sections, stories published in the last 24 hours."""
    limit = limit or SOURCE_LIMITS["Reuters"]
    try:
        count = scrape_reuters_sections(limit)
        if count:
            return
    except Exception as exc:
        print(f"Reuters section API skipped: {exc}")
    try:
        scrape_reuters_bing(limit)
    except Exception as exc:
        print(f"Reuters section news skipped: {exc}")
        scrape_reuters_sitemap(limit)


def scrape_financial_times(limit=None):
    """Homepage returns 403 from most networks. The RSS feed includes a thumbnail."""
    limit = limit or SOURCE_LIMITS["Financial Times"]
    soup = fetch_soup("https://www.ft.com/rss/home", parser="xml")
    count = 0
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        url = (item.link.text.strip() if item.link else "").split("?")[0]
        if not title or "/content/" not in url:
            continue
        summary = strip_html(item.description.text if item.description else "")
        image_url = _xml_image_url(item)
        if add_result(
            "Financial Times",
            title,
            url,
            summary=summary,
            image_url=image_url,
        ):
            count += 1
        if count >= limit:
            break


def enrich_articles_batch(entries):
    """Fetch missing summary/og:image in parallel while preserving input order."""
    if not entries:
        return []
    with ThreadPoolExecutor(max_workers=6) as pool:
        return list(pool.map(enrich_article_metadata, entries))


def scrape_seeking_alpha(limit=None):
    limit = limit or SOURCE_LIMITS["Seeking Alpha"]
    soup = fetch_soup("https://seekingalpha.com/market-news/trending")
    pending = []
    local_seen = set()
    for link in soup.select('a[href*="/article/"], a[href*="/news/"]'):
        title = link.get_text(strip=True)
        url = link.get("href", "")
        if not title or not url or title in local_seen or is_duplicate_title(title):
            continue
        local_seen.add(title)
        if url.startswith("/"):
            url = "https://seekingalpha.com" + url
        pending.append({"title": title, "url": url, "summary": "", "image_url": ""})
        if len(pending) >= limit:
            break

    count = 0
    for article in enrich_articles_batch(pending):
        if add_result(
            "Seeking Alpha",
            article["title"],
            article["url"],
            summary=article.get("summary", ""),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break


def scrape_cnbc(limit=None):
    limit = limit or SOURCE_LIMITS["CNBC"]
    soup = fetch_soup(
        "https://search.cnbc.com/rs/search/combinedcms/view.xml?"
        "partnerId=wrss01&id=100003114",
        parser="xml",
    )
    pending = []
    local_seen = set()
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        url = item.link.text.strip() if item.link else ""
        if not title or not url or title in local_seen or is_duplicate_title(title):
            continue
        local_seen.add(title)
        summary = strip_html(item.description.text if item.description else "")
        pending.append({"title": title, "url": url, "summary": summary, "image_url": ""})
        if len(pending) >= limit:
            break

    count = 0
    for article in enrich_articles_batch(pending):
        if add_result(
            "CNBC",
            article["title"],
            article["url"],
            summary=article.get("summary", ""),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break


def fetch_wallstreetcn_article_detail(article_id):
    api_url = (
        f"https://api-one-wscn.awtmt.com/apiv1/content/articles/"
        f"{article_id}?extract=0"
    )
    try:
        response = http_get(api_url, timeout=20)
        response.raise_for_status()
        data = response.json().get("data", {})
        summary = data.get("content_short", "").strip()
        if not summary:
            summary = strip_html(data.get("content", ""))[:300]
        image = (data.get("image") or {}).get("uri", "").strip()
        return summary, image
    except Exception:
        return "", ""


def scrape_wallstreetcn(limit=None):
    """Scrape 华尔街见闻 homepage 最热文章 ranked list."""
    limit = limit or SOURCE_LIMITS["華爾街見聞"]
    api_url = "https://api-one-wscn.awtmt.com/apiv1/content/articles/hot?period=all"
    response = http_get(api_url, timeout=30)
    response.raise_for_status()
    data = response.json().get("data", {})
    items = data.get("day_items") or []
    pending = []
    local_seen = set()
    for item in items:
        title = item.get("title", "").strip()
        url = item.get("uri", "").strip()
        article_id = item.get("id")
        if not title or not url or title in local_seen or is_duplicate_title(title):
            continue
        local_seen.add(title)
        pending.append((title, url, article_id))
        if len(pending) >= limit:
            break

    def _fetch(entry):
        title, url, article_id = entry
        summary, image = fetch_wallstreetcn_article_detail(article_id)
        return title, url, summary, image

    with ThreadPoolExecutor(max_workers=6) as pool:
        enriched = list(pool.map(_fetch, pending))

    count = 0
    for title, url, summary, image in enriched:
        if add_result("華爾街見聞", title, url, summary=summary, image_url=image):
            count += 1
        if count >= limit:
            break


def scrape_hket(limit=None):
    limit = limit or SOURCE_LIMITS["香港經濟日報"]
    # Homepage often returns 405 from cloud IPs; use Bing News RSS as a stable source.
    soup = fetch_soup(
        "https://www.bing.com/news/search?q=site:hket.com&format=rss",
        parser="xml",
    )
    pending = []
    local_seen = set()
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        bing_link = item.link.text.strip() if item.link else ""
        article_url = extract_bing_news_url(bing_link)
        if not title or not article_url or "hket.com" not in article_url:
            continue
        if title in local_seen or is_duplicate_title(title):
            continue
        local_seen.add(title)
        summary = strip_html(item.description.text if item.description else "")
        if is_weak_summary(summary, title):
            summary = ""
        pending.append({"title": title, "url": article_url, "summary": summary, "image_url": ""})
        if len(pending) >= limit:
            break

    count = 0
    for article in enrich_articles_batch(pending):
        if add_result(
            "香港經濟日報",
            article["title"],
            article["url"],
            summary=article.get("summary", ""),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break


def scrape_hkej(limit=None):
    limit = limit or SOURCE_LIMITS["信報財經"]
    soup = fetch_soup("https://www1.hkej.com/dailynews/finnews")
    pending = []
    local_seen = set()
    for paragraph in soup.select("p.top_news_right_detail"):
        link = paragraph.find("a")
        if not link:
            continue
        title = link.get_text(strip=True)
        url = link.get("href", "").strip()
        if url.startswith("/"):
            url = "https://www1.hkej.com" + url
        if not title or not url or title in local_seen or is_duplicate_title(title):
            continue
        local_seen.add(title)
        pending.append({"title": title, "url": url, "summary": "", "image_url": ""})
        if len(pending) >= limit:
            break

    count = 0
    for article in enrich_articles_batch(pending):
        if add_result(
            "信報財經",
            article["title"],
            article["url"],
            summary=article.get("summary", ""),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break


def looks_like_image(raw):
    if not raw or len(raw) < 16:
        return False
    return (
        raw.startswith(b"\xff\xd8")
        or raw.startswith(b"\x89PNG\r\n\x1a\n")
        or raw.startswith(b"GIF87a")
        or raw.startswith(b"GIF89a")
        or (raw.startswith(b"RIFF") and raw[8:12] == b"WEBP")
        or raw[4:8] == b"ftyp"
    )


def request_referer(page_url):
    """Origin only. A full article URL can contain characters HTTP headers cannot send."""
    parsed = urlparse(page_url or "")
    if parsed.scheme in {"http", "https"} and parsed.netloc:
        return f"{parsed.scheme}://{parsed.netloc}/"
    return ""


def load_image_bytes(image_ref, referer=""):
    if not image_ref:
        return b""
    if is_remote_image_url(image_ref):
        request_headers = dict(headers)
        request_headers["Accept"] = "image/jpeg,image/png,image/webp,image/apng,image/*;q=0.8"
        safe_referer = request_referer(referer)
        if safe_referer:
            request_headers["Referer"] = safe_referer
        try:
            response = http_get(image_ref, headers=request_headers, timeout=15)
        except Exception:
            return b""
        content_type = (response.headers.get("content-type") or "").split(";")[0].strip().lower()
        if response.status_code != 200 or not response.content:
            return b""
        if content_type.startswith("text/") or content_type in {"application/json", "application/xml"}:
            return b""
        if content_type.startswith("image/") or looks_like_image(response.content):
            return response.content
        return b""
    if os.path.isfile(image_ref):
        with open(image_ref, "rb") as handle:
            return handle.read()
    return b""


def make_thumbnail(raw_bytes):
    """Small square JPEG so phone mail apps actually render it."""
    try:
        from PIL import Image
    except ImportError:
        return raw_bytes, "png"

    try:
        image = Image.open(BytesIO(raw_bytes))
        image.load()
    except Exception:
        return b"", "jpeg"
    image = image.convert("RGB")
    width, height = image.size
    side = min(width, height)
    left = (width - side) // 2
    top = (height - side) // 2
    image = image.crop((left, top, left + side, top + side))
    image = image.resize((THUMB_FILE_PX, THUMB_FILE_PX))
    buffer = BytesIO()
    image.save(buffer, format="JPEG", quality=72, optimize=True)
    return buffer.getvalue(), "jpeg"


def collect_inline_images(articles):
    """Attach thumbs as cid: parts. Data-URI and remote src are blocked on mobile mail."""
    cache = {}
    cache_lock = threading.Lock()

    def _build_thumb(index_and_article):
        index, article = index_and_article
        image_url = (article.get("image_url") or "").strip()
        logo = DEFAULT_IMAGES.get(article.get("source", ""), "")
        candidates = []
        if image_url:
            candidates.append(image_url)
        if logo and logo not in candidates:
            candidates.append(logo)

        thumb = b""
        subtype = "jpeg"
        used_photo = False
        for candidate in candidates:
            referer = article.get("url", "") if is_remote_image_url(candidate) else ""
            cache_key = (candidate, request_referer(referer) if referer else "")
            with cache_lock:
                raw = cache.get(cache_key)
            if raw is None:
                raw = load_image_bytes(candidate, referer=referer)
                with cache_lock:
                    cache[cache_key] = raw
            if not raw:
                continue
            thumb, subtype = make_thumbnail(raw)
            if thumb:
                used_photo = candidate == image_url and is_remote_image_url(candidate)
                break
        if not thumb:
            return None, False
        return (f"thumb{index}", thumb, subtype), used_photo

    with ThreadPoolExecutor(max_workers=8) as pool:
        outcomes = list(pool.map(_build_thumb, enumerate(articles)))

    inline = [item for item, _used in outcomes]
    photo_count = sum(1 for item, used in outcomes if item and used)
    logo_count = sum(1 for item, used in outcomes if item and not used)
    print(
        f"Inline thumbnails: {photo_count} article images, "
        f"{logo_count} logos, {len(articles) - photo_count - logo_count} missing"
    )
    return inline


def extract_article_body(url):
    """Extract main article text with Trafilatura; return empty string on failure."""
    if not url:
        return ""
    try:
        import trafilatura
    except ImportError:
        return ""
    try:
        response = http_get(url, timeout=20)
        if response.status_code != 200 or not response.content:
            return ""
        text = trafilatura.extract(
            response.content,
            url=url,
            include_comments=False,
            include_tables=False,
            favor_precision=True,
        )
        return _clean_body_text(text)
    except Exception:
        return ""


_CLUSTER_STOPWORDS = {
    "the", "a", "an", "and", "or", "for", "of", "to", "in", "on", "at", "by",
    "with", "from", "as", "is", "are", "was", "were", "be", "been", "being",
    "after", "over", "into", "amid", "says", "say", "said", "will", "new",
    "may", "could", "would", "that", "this", "its", "their", "his", "her",
    "us", "u.s", "uk", "eu", "china", "asia", "global", "market", "markets",
    "stocks", "stock", "shares", "news", "report", "reports", "update",
}


def _canonical_article_url(url):
    parsed = urlparse((url or "").strip())
    if not parsed.netloc:
        return ""
    return f"{parsed.netloc.lower()}{parsed.path.rstrip('/').lower()}"


def _cluster_features(article):
    title = (article.get("title") or "").strip()
    summary = (article.get("summary") or "").strip()[:160]
    raw = f"{title} {summary}"
    tokens = [
        t for t in re.findall(r"[a-z0-9]{2,}|[\u4e00-\u9fff]{2,}", raw.lower())
        if t not in _CLUSTER_STOPWORDS
    ]
    unigrams = set(tokens)
    bigrams = {f"{tokens[i]}_{tokens[i+1]}" for i in range(len(tokens) - 1)}
    # Proper nouns / tickers / numbers carry high cross-outlet clustering signal.
    entities = {
        e.lower()
        for e in re.findall(r"\b[A-Z][A-Za-z0-9\.-]{2,}\b|\b\d+(?:[\.,]\d+)?\b", title)
        if e.lower() not in _CLUSTER_STOPWORDS
    }
    return {
        "canon_url": _canonical_article_url(article.get("url", "")),
        "tokens": unigrams | bigrams,
        "entities": entities,
    }


def cluster_articles(articles):
    """
    Courier / Techmeme-style story clustering via Union-Find:
    1) Canonical URL match
    2) Normalized word+bigram Jaccard >= 0.34
    3) Shared rare entity/number >= 2 with Jaccard >= 0.16
    Returns clusters ordered by multi-source validation + source authority.
    """
    n = len(articles)
    if n == 0:
        return []
    feats = [_cluster_features(a) for a in articles]
    parent = list(range(n))

    def _find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def _union(a, b):
        ra, rb = _find(a), _find(b)
        if ra != rb:
            parent[rb] = ra

    url_owner = {}
    for idx, feat in enumerate(feats):
        cu = feat["canon_url"]
        if cu:
            if cu in url_owner:
                _union(url_owner[cu], idx)
            else:
                url_owner[cu] = idx

    for i in range(n):
        ti = feats[i]["tokens"]
        ei = feats[i]["entities"]
        if not ti:
            continue
        for j in range(i + 1, n):
            tj = feats[j]["tokens"]
            if not tj:
                continue
            inter = len(ti & tj)
            if inter == 0:
                continue
            union_sz = len(ti | tj)
            jacc = inter / union_sz if union_sz else 0.0
            if jacc >= 0.34:
                _union(i, j)
                continue
            if jacc >= 0.16 and len(ei & feats[j]["entities"]) >= 2:
                _union(i, j)

    groups = {}
    for idx in range(n):
        groups.setdefault(_find(idx), []).append(articles[idx])

    def _article_rank(a):
        return (
            1 if (a.get("body") or "").strip() else 0,
            1 if (a.get("summary") or "").strip() else 0,
            SOURCE_AUTHORITY.get(a.get("source", ""), 3),
        )

    clusters = []
    for members in groups.values():
        ordered = sorted(members, key=_article_rank, reverse=True)
        unique_sources = len({m.get("source", "") for m in ordered if m.get("source")})
        top_auth = max(SOURCE_AUTHORITY.get(m.get("source", ""), 3) for m in ordered)
        clusters.append(
            {
                "members": ordered,
                "size": len(ordered),
                "unique_sources": unique_sources,
                "score": unique_sources * 10 + len(ordered) * 2 + top_auth,
            }
        )

    clusters.sort(key=lambda c: (-c["score"], -c["size"]))
    return clusters


def select_briefing_articles(articles):
    """
    Build a source-balanced digest list across all scraped outlets.
    """
    max_n = max(1, LLM_BRIEFING_MAX_HEADLINES)
    selected = []
    selected_ids = set()
    by_source = {}
    for article in articles:
        by_source.setdefault(article.get("source", ""), []).append(article)

    for source, quota in BRIEFING_SOURCE_QUOTAS.items():
        for article in by_source.get(source, [])[:quota]:
            key = (article.get("source", ""), article.get("url", ""), article.get("title", ""))
            if key in selected_ids:
                continue
            selected.append(article)
            selected_ids.add(key)
            if len(selected) >= max_n:
                break
        if len(selected) >= max_n:
            break

    if len(selected) < max_n:
        for article in articles:
            key = (article.get("source", ""), article.get("url", ""), article.get("title", ""))
            if key in selected_ids:
                continue
            selected.append(article)
            selected_ids.add(key)
            if len(selected) >= max_n:
                break

    source_counts = {}
    for article in selected:
        src = article.get("source", "") or "?"
        source_counts[src] = source_counts.get(src, 0) + 1
    print(
        "Briefing digest mix: "
        + ", ".join(f"{k}={v}" for k, v in sorted(source_counts.items(), key=lambda kv: (-kv[1], kv[0])))
    )
    return selected


def build_market_performance_table():
    """Free Yahoo/yfinance 1D, MTD, YTD performance for major assets (parallel)."""
    tickers = [
        ("^GSPC", "S&P 500"),
        ("^DJI", "Dow Jones"),
        ("^IXIC", "Nasdaq"),
        ("^STOXX50E", "Euro Stoxx 50"),
        ("^N225", "Nikkei 225"),
        ("^HSI", "Hang Seng"),
        ("000001.SS", "Shanghai Comp"),
        ("^FTSE", "FTSE 100"),
        ("DX-Y.NYB", "US Dollar Index"),
        ("^TNX", "US 10Y yield"),
        ("^VIX", "VIX"),
        ("GC=F", "Gold"),
        ("CL=F", "WTI crude"),
        ("BTC-USD", "Bitcoin"),
    ]
    try:
        import yfinance as yf
    except ImportError:
        print("yfinance not installed; MARKET PERFORMANCE table skipped.")
        return ""

    def _fetch_one(pair):
        symbol, label = pair
        try:
            hist = yf.Ticker(symbol).history(period="1y", auto_adjust=True)
            if hist is None or hist.empty or "Close" not in hist:
                return None
            close = hist["Close"].dropna()
            if len(close) < 2:
                return None
            last = float(close.iloc[-1])
            prev = float(close.iloc[-2])
            d1 = ((last / prev) - 1.0) * 100.0 if prev else None
            last_ts = close.index[-1]
            month_mask = (close.index.year == last_ts.year) & (
                close.index.month == last_ts.month
            )
            month_start = close.loc[month_mask].iloc[0] if month_mask.any() else None
            year_mask = close.index.year == last_ts.year
            year_start = close.loc[year_mask].iloc[0] if year_mask.any() else None
            mtd = ((last / float(month_start)) - 1.0) * 100.0 if month_start else None
            ytd = ((last / float(year_start)) - 1.0) * 100.0 if year_start else None

            def _fmt(val):
                return f"{val:+.2f}%" if val is not None else "n/a"

            suffix = "%" if symbol == "^TNX" else ""
            return f"{label} | {last:.2f}{suffix} | {_fmt(d1)} | {_fmt(mtd)} | {_fmt(ytd)}"
        except Exception:
            return None

    with ThreadPoolExecutor(max_workers=6) as pool:
        rows = [row for row in pool.map(_fetch_one, tickers) if row]

    if not rows:
        print("MARKET PERFORMANCE table empty.")
        return ""
    print(f"MARKET PERFORMANCE table ready ({len(rows)} assets).")
    return "\n".join(
        [
            "MARKET PERFORMANCE (Yahoo Finance / yfinance; % change):",
            "Asset | Last | 1D | MTD | YTD",
            *rows,
        ]
    )


def enrich_articles_with_bodies(articles):
    """Attach article excerpts to cluster centroids under a char budget."""
    if TRAFILATURA_MAX_ARTICLES <= 0 or TRAFILATURA_CHARS_PER_ARTICLE <= 0:
        return articles

    cached_bodies = {} if FORCE_BODIES else (_load_json(BODIES_CACHE_PATH, {}) if RESUME else {})
    balanced = select_briefing_articles(articles)
    clusters = cluster_articles(balanced)
    # Pick 1 best representative per cluster (preferring Chinese/HK & Bloomberg) so we
    # never burn reader/archive budget on 5 copies of the same story.
    centroids = []
    for cluster in clusters:
        members = cluster["members"]
        best = sorted(
            members,
            key=lambda a: (
                0 if a.get("source") in CHINESE_SOURCES else 1,
                0 if a.get("source") == "Bloomberg" else 1,
                -SOURCE_AUTHORITY.get(a.get("source", ""), 3),
            ),
        )[0]
        centroids.append(best)

    print(
        f"Story clustering: {len(balanced)} digest articles -> {len(clusters)} unique clusters."
    )
    targets = centroids[:TRAFILATURA_MAX_ARTICLES]
    pending = []
    for article in targets:
        url = (article.get("url") or "").strip()
        if not url:
            continue
        cached = (cached_bodies.get(url) or "").strip()
        # Treat short/weak cache entries as misses so archive/reader can upgrade them.
        if not FORCE_BODIES and len(cached) >= 200:
            article["body"] = cached[:TRAFILATURA_CHARS_PER_ARTICLE]
            continue
        if article.get("body") and len(article.get("body") or "") >= 200 and not FORCE_BODIES:
            continue
        pending.append(article)

    archive_tries = 0
    reader_tries = 0
    archive_hits = 0
    reader_hits = 0
    direct_hits = 0

    def _fetch_body(article):
        nonlocal archive_tries, reader_tries, archive_hits, reader_hits, direct_hits
        url = article.get("url", "")
        title = article.get("title", "")
        source = article.get("source", "")
        is_bloomberg = source == "Bloomberg" or "bloomberg.com" in url.lower()

        body = extract_article_body(url)
        method = "direct"
        if len(body) >= 120:
            direct_hits += 1
        else:
            body = ""

        if not body and is_bloomberg and archive_tries < BLOOMBERG_BODY_ARCHIVE_LIMIT:
            archive_tries += 1
            try:
                body = fetch_archive_body(url, title=title)
            except Exception as exc:
                print(f"Archive body skipped: {exc}")
                body = ""
            time.sleep(0.8)
            if len(body) >= 120:
                archive_hits += 1
                method = "archive"
            else:
                body = ""

        if not body and is_bloomberg and reader_tries < BLOOMBERG_BODY_READER_LIMIT:
            reader_tries += 1
            try:
                body = fetch_reader_body(url, title=title)
            except Exception as exc:
                print(f"Reader body skipped: {exc}")
                body = ""
            if len(body) >= 120:
                reader_hits += 1
                method = "reader"
            else:
                body = ""

        if not body:
            body = (article.get("summary") or "").strip()
            method = "summary" if body else "none"

        if body:
            body = body[:TRAFILATURA_CHARS_PER_ARTICLE]
        return url, body, method

    if pending:
        print(
            f"Extracting bodies for {len(pending)} articles "
            f"(Bloomberg archive/reader enabled)..."
        )
        # Keep Bloomberg archive lookups mostly serial to reduce archive.ph rate limits.
        bloomberg_pending = [a for a in pending if a.get("source") == "Bloomberg"]
        other_pending = [a for a in pending if a.get("source") != "Bloomberg"]

        outcomes = []
        for article in bloomberg_pending:
            outcomes.append(_fetch_body(article))
        if other_pending:
            with ThreadPoolExecutor(max_workers=6) as pool:
                outcomes.extend(pool.map(_fetch_body, other_pending))

        for url, body, _method in outcomes:
            if not url:
                continue
            cached_bodies[url] = body
            for article in articles:
                if article.get("url") == url:
                    article["body"] = body
                    break

    # Enforce total char budget across the balanced briefing set.
    used = 0
    for article in select_briefing_articles(articles):
        body = (article.get("body") or "").strip()
        if not body:
            continue
        if used >= TRAFILATURA_TOTAL_CHARS:
            article["body"] = ""
            continue
        remain = TRAFILATURA_TOTAL_CHARS - used
        if len(body) > remain:
            article["body"] = body[:remain]
            used = TRAFILATURA_TOTAL_CHARS
        else:
            used += len(body)

    _save_json(BODIES_CACHE_PATH, cached_bodies)
    body_count = sum(
        1 for a in select_briefing_articles(articles) if (a.get("body") or "").strip()
    )
    print(
        f"Article bodies ready: {body_count} articles, ~{used} chars "
        f"(cap {TRAFILATURA_TOTAL_CHARS}; direct={direct_hits}, "
        f"archive={archive_hits}, reader={reader_hits})."
    )
    return articles


def _parse_sse_chat_stream(response):
    """Consume OpenAI-compatible SSE chat.completion.chunk stream as UTF-8."""
    content_parts = []
    reasoning_parts = []
    finish = None
    usage = {}
    # Force raw-byte UTF-8 decoding so SSE without charset=utf-8 never turns into Latin-1 mojibake.
    for raw_bytes in response.iter_lines(decode_unicode=False):
        if not raw_bytes:
            continue
        line = raw_bytes.decode("utf-8", errors="replace").strip()
        if not line.startswith("data:"):
            continue
        data = line[5:].strip()
        if not data or data == "[DONE]":
            if data == "[DONE]":
                break
            continue
        try:
            chunk = json.loads(data)
        except json.JSONDecodeError:
            continue
        if chunk.get("usage"):
            usage = chunk["usage"] or usage
        for choice in chunk.get("choices") or []:
            finish = choice.get("finish_reason") or finish
            delta = choice.get("delta") or {}
            # Some gateways stream full message objects instead of deltas.
            message = choice.get("message") or {}
            piece = delta.get("content")
            if piece is None:
                piece = message.get("content")
            if piece:
                content_parts.append(piece)
            reason_piece = (
                delta.get("reasoning_content")
                or delta.get("reasoning")
                or message.get("reasoning_content")
                or message.get("reasoning")
            )
            if reason_piece:
                reasoning_parts.append(reason_piece)
    return "".join(content_parts).strip(), "".join(reasoning_parts), finish, usage


def _parse_nonstream_chat(response):
    data = response.json()
    choice = (data.get("choices") or [{}])[0]
    message = choice.get("message") or {}
    content = (message.get("content") or "").strip()
    reasoning = message.get("reasoning_content") or message.get("reasoning") or ""
    finish = choice.get("finish_reason")
    usage = data.get("usage") or {}
    return content, reasoning, finish, usage


def build_briefing_digest(articles):
    """Format clustered stories so Stage 1 sees all 100+ sources grouped by topic."""
    briefing_articles = select_briefing_articles(articles)
    clusters = cluster_articles(briefing_articles)
    digest_lines = []
    for c_idx, cluster in enumerate(clusters, 1):
        members = cluster["members"]
        outlets = ", ".join(dict.fromkeys(m.get("source", "") for m in members if m.get("source")))
        header = f"[Cluster {c_idx} | {cluster['size']} items | {outlets}]"
        item_blocks = [header]
        for m in members:
            source = m.get("source", "")
            lang = " [ZH/HK]" if source in CHINESE_SOURCES else ""
            lines = [f"- [{source}]{lang} {m.get('title', '')}"]
            summary = (m.get("summary") or "").strip()
            if summary:
                lines.append(f"  Summary: {summary[:280]}")
            body = (m.get("body") or "").strip()
            if body:
                lines.append(f"  Body: {body}")
            item_blocks.append("\n".join(lines))
        digest_lines.append("\n".join(item_blocks))
    return briefing_articles, clusters, digest_lines


def _call_llm_chat(model, effort_plan, messages, max_tokens=16384, label="LLM"):
    """Reusable streaming/non-streaming OpenAI-compatible chat helper."""
    headers = {
        "Authorization": f"Bearer {LLM_API_KEY}",
        "Content-Type": "application/json",
        "Accept": "text/event-stream" if LLM_STREAM else "application/json",
        "User-Agent": (
            "Mozilla/5.0 (compatible; daily-news-headlines/1.0; "
            "+https://github.com/hchan-exe/daily-news-headlines)"
        ),
    }
    endpoints = _llm_endpoint_candidates(LLM_BASE_URL)
    errors = []
    efforts = []
    for effort in effort_plan:
        effort = (effort or "").strip()
        if effort and effort not in efforts:
            efforts.append(effort)
    if not efforts:
        efforts = [""]

    print(
        f"{label} request: model={model} stream={LLM_STREAM} "
        f"effort_plan={'>'.join(efforts) or 'default'} host={_safe_llm_host(LLM_BASE_URL)}"
    )

    for effort in efforts:
        payload = {
            "model": model,
            "max_tokens": max_tokens,
            "stream": bool(LLM_STREAM),
            "messages": messages,
        }
        if effort:
            payload["reasoning_effort"] = effort
        for endpoint in endpoints:
            for attempt in range(1, max(1, LLM_BRIEFING_RETRIES) + 1):
                try:
                    with requests.post(
                        endpoint,
                        headers=headers,
                        json=payload,
                        stream=bool(LLM_STREAM),
                        timeout=(30, 600),
                    ) as response:
                        ctype = (response.headers.get("content-type") or "").lower()
                        if response.status_code >= 400:
                            body_preview = (response.text or "")[:180].replace("\n", " ")
                            if response.status_code in {
                                408, 425, 429, 500, 502, 503, 504, 524
                            }:
                                errors.append(
                                    f"{endpoint} effort={effort} attempt {attempt} -> "
                                    f"{response.status_code} {body_preview[:120]}"
                                )
                                if attempt < LLM_BRIEFING_RETRIES:
                                    time.sleep(2 * attempt)
                                    continue
                                break
                            errors.append(
                                f"{endpoint} effort={effort} -> "
                                f"{response.status_code} {body_preview[:200]}"
                            )
                            break

                        if LLM_STREAM and (
                            "text/event-stream" in ctype or "event-stream" in ctype
                        ):
                            content, reasoning, finish, usage = _parse_sse_chat_stream(
                                response
                            )
                        else:
                            response.encoding = "utf-8"
                            content, reasoning, finish, usage = _parse_nonstream_chat(
                                response
                            )

                    if content:
                        print(
                            f"{label} generated ({len(content)} chars via {model}; "
                            f"effort={effort or 'default'}; finish={finish}; "
                            f"prompt_tokens={usage.get('prompt_tokens')}; "
                            f"completion_tokens={usage.get('completion_tokens')})."
                        )
                        return content
                    print(
                        f"{label} returned empty content "
                        f"(effort={effort}; finish={finish}; "
                        f"reasoning_chars={len(str(reasoning))}; usage={usage})."
                    )
                    break
                except Exception as exc:
                    errors.append(
                        f"{endpoint} effort={effort} attempt {attempt} -> {exc}"
                    )
                    if attempt < LLM_BRIEFING_RETRIES:
                        time.sleep(2 * attempt)
                        continue

    print(f"{label} skipped: " + " | ".join(errors[:4]))
    return ""


PREP_SYSTEM_PROMPT = (
    "You are a financial news research assistant. Read the pre-clustered news digest "
    "across English and Chinese/HK outlets. Merge any remaining cross-language duplicates "
    "and extract a compact, strictly factual, source-grounded fact sheet in English. "
    "Do not invent facts or include source names/URLs."
)

PREP_USER_PROMPT = """\
Digest all clusters below into a compact English Fact Sheet for a senior market strategist.

RULES:
- Merge cross-language duplicates (e.g. English + Chinese coverage of the same event).
- Keep exact numbers, dates, percentages, company/person names, and observed market reactions.
- Translate Chinese/HK ([ZH/HK]) stories accurately into English.
- Drop trivial, stale, or lifestyle items.
- Do NOT include outlet names, URLs, or article numbers.

OUTPUT FORMAT (grouped concisely by bucket, plain text bullets):
US:
- [High/Med] Fact + key numbers + [Bullish/Bearish/Mixed]
Asia:
- [High/Med] Fact + key numbers + [Bullish/Bearish/Mixed]
EU:
- [High/Med] Fact + key numbers + [Bullish/Bearish/Mixed]
Others:
- [High/Med] Fact + key numbers + [Bullish/Bearish/Mixed]
Geopolitics:
- [High/Med] Fact + key numbers + [Bullish/Bearish/Mixed]
Industry:
- [High/Med] Deals / AI / tech / corporate moves + key numbers + [Bullish/Bearish/Mixed]
"""


def generate_market_briefing(articles, date_str):
    """Two-stage LLM pipeline: deepseek-flash prep -> deepseek-v4-pro synthesis."""
    if not LLM_API_KEY:
        return ""

    if RESUME and not FORCE_BRIEFING and os.path.isfile(BRIEFING_CACHE_PATH):
        with open(BRIEFING_CACHE_PATH, "r", encoding="utf-8") as handle:
            cached = handle.read().strip()
        if cached:
            print(f"Resuming cached briefing ({len(cached)} chars).")
            return cached

    performance_block = build_market_performance_table()
    articles = enrich_articles_with_bodies(articles)
    briefing_articles, clusters, digest_lines = build_briefing_digest(articles)

    # Stage 1: deepseek-flash (high reasoning) digests all 100+ clustered articles.
    prep_notes = ""
    if LLM_PREP_MODEL:
        if RESUME and not FORCE_PREP and not FORCE_BRIEFING and os.path.isfile(PREP_CACHE_PATH):
            with open(PREP_CACHE_PATH, "r", encoding="utf-8") as handle:
                prep_notes = handle.read().strip()
            if prep_notes:
                print(f"Resumed cached Stage-1 prep ({len(prep_notes)} chars).")
        if not prep_notes:
            prep_messages = [
                {"role": "system", "content": PREP_SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": (
                        PREP_USER_PROMPT
                        + f"\nCLUSTERED DIGEST ({len(briefing_articles)} articles in {len(clusters)} clusters):\n\n"
                        + "\n\n".join(digest_lines)
                    ),
                },
            ]
            prep_notes = _call_llm_chat(
                model=LLM_PREP_MODEL,
                effort_plan=[LLM_PREP_EFFORT, "low", "none"],
                messages=prep_messages,
                max_tokens=16384,
                label="Stage-1 Prep",
            )
            if prep_notes:
                _ensure_cache_dir()
                with open(PREP_CACHE_PATH, "w", encoding="utf-8") as handle:
                    handle.write(prep_notes)

    # Stage 2: deepseek-v4-pro (high reasoning) evaluates & writes the final briefing.
    prompt = BRIEFING_USER_INSTRUCTIONS.format(date_str=date_str)
    user_content = prompt + "\n\n"
    if performance_block:
        user_content += performance_block + "\n\n"
    if prep_notes:
        user_content += (
            "PRE-DIGESTED FACT SHEET (prepared from all scraped clusters & full bodies):\n\n"
            + prep_notes
        )
    else:
        user_content += (
            "CLUSTERED SOURCE DIGEST (fallback — only allowed source material):\n\n"
            + "\n\n".join(digest_lines)
        )

    content = _call_llm_chat(
        model=LLM_MODEL,
        effort_plan=[LLM_REASONING_EFFORT, "low", "none"],
        messages=[
            {"role": "system", "content": BRIEFING_SYSTEM_PROMPT},
            {"role": "user", "content": user_content},
        ],
        max_tokens=16384,
        label="Stage-2 Briefing",
    )
    if content:
        _ensure_cache_dir()
        with open(BRIEFING_CACHE_PATH, "w", encoding="utf-8") as handle:
            handle.write(content)
    return content


def _render_briefing_inline_html(text):
    escaped = html.escape(text)
    return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)


def format_briefing_html(briefing_text):
    if not briefing_text:
        return ""
    blocks = []
    bullets = []

    def _flush_bullets():
        if not bullets:
            return
        items = "".join(
            f'<li style="margin:0 0 6px;">{_render_briefing_inline_html(b)}</li>'
            for b in bullets
        )
        blocks.append(
            f'<ul style="margin:6px 0 10px;padding-left:18px;font-size:13px;line-height:1.45;color:#222222;">{items}</ul>'
        )
        bullets.clear()

    for raw_line in briefing_text.splitlines():
        line = raw_line.strip()
        if not line:
            _flush_bullets()
            continue
        if line.startswith(("- ", "• ", "* ")):
            bullets.append(line[2:].strip())
        elif line.rstrip("*").endswith(":") and len(line) <= 45:
            _flush_bullets()
            heading = line.replace("**", "")
            blocks.append(
                f'<p style="margin:10px 0 4px;font-size:13px;font-weight:bold;color:#111111;">{html.escape(heading)}</p>'
            )
        else:
            _flush_bullets()
            blocks.append(
                f'<p style="margin:0 0 8px;font-size:13px;line-height:1.45;color:#222222;">{_render_briefing_inline_html(line)}</p>'
            )
    _flush_bullets()

    return (
        '<div style="background:#f7f8fa;border:1px solid #e5e7eb;border-radius:6px;'
        'padding:14px 16px;margin:0 0 22px;">'
        '<p style="margin:0 0 6px;font-size:11px;font-weight:bold;letter-spacing:0.6px;'
        'text-transform:uppercase;color:#4b5563;">24h Summary &amp; Market Commentary</p>'
        + "".join(blocks)
        + "</div>"
    )


def build_digest_email(articles, date_str, inline_images, briefing_text=""):
    items_html = []
    thumb_px = THUMB_DISPLAY_PX

    for article, image in zip(articles, inline_images):
        safe_url = html.escape(article["url"], quote=True)
        safe_title = html.escape(article["title"])
        safe_source = html.escape(article["source"])
        safe_summary = html.escape(article.get("summary") or "")

        if image:
            cid, _data, _subtype = image
            image_cell = (
                f'<td width="{thumb_px + 12}" valign="top" '
                f'style="width:{thumb_px + 12}px;padding:0 10px 0 0;">'
                f'<a href="{safe_url}">'
                f'<img src="cid:{cid}" width="{thumb_px}" height="{thumb_px}" '
                f'alt="{safe_source}" '
                f'style="display:block;width:{thumb_px}px;height:{thumb_px}px;'
                f'border:0;border-radius:4px;">'
                f"</a></td>"
            )
        else:
            image_cell = (
                f'<td width="{thumb_px + 12}" valign="top" '
                f'style="width:{thumb_px + 12}px;padding:0 10px 0 0;">'
                f'<div style="width:{thumb_px}px;height:{thumb_px}px;background:#f2f2f2;'
                f'color:#666666;font-size:10px;text-align:center;line-height:{thumb_px}px;'
                f'border-radius:4px;">{safe_source[:3]}</div></td>'
            )

        items_html.append(
            f"""
            <table width="100%" cellpadding="0" cellspacing="0" role="presentation"
                   style="margin-bottom:18px;border-bottom:1px solid #eeeeee;">
              <tr>
                {image_cell}
                <td valign="top">
                  <p style="margin:0 0 2px;font-size:11px;color:#888888;">
                    {safe_source}
                  </p>
                  <p style="margin:0 0 6px;font-size:16px;font-weight:bold;line-height:1.3;">
                    <a href="{safe_url}" style="color:#111111;text-decoration:none;">{safe_title}</a>
                  </p>
                  <p style="margin:0 0 12px;font-size:13px;color:#555555;line-height:1.4;">{safe_summary}</p>
                </td>
              </tr>
            </table>
            """
        )

    briefing_html = format_briefing_html(briefing_text)
    html_body = f"""
    <html>
      <body style="font-family:Arial,Helvetica,sans-serif;margin:0;padding:0;color:#111111;">
        <div style="max-width:680px;margin:0 auto;padding:16px;">
          <h1 style="text-align:center;font-size:22px;font-weight:bold;margin:0 0 4px;">
            {html.escape(EMAIL_SUBJECT_PREFIX)} - {html.escape(date_str)}
          </h1>
          <p style="text-align:center;color:#888888;font-size:12px;margin:0 0 20px;">
            {len(articles)} headlines
          </p>
          {briefing_html}
          {''.join(items_html)}
        </div>
      </body>
    </html>
    """
    return html_body


def fetch_yahoo_market_snapshot():
    """Pull a compact major-index snapshot from Yahoo's public quote/chart APIs."""
    symbols = [
        ("^GSPC", "S&P 500"),
        ("^DJI", "Dow"),
        ("^IXIC", "Nasdaq"),
        ("^HSI", "Hang Seng"),
        ("000001.SS", "Shanghai Comp"),
        ("GC=F", "Gold"),
        ("CL=F", "WTI"),
    ]
    parts = []
    # Prefer chart endpoint; quote API often needs cookies from cloud IPs.
    for symbol, label in symbols:
        try:
            response = http_get(
                f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"
                f"?range=5d&interval=1d",
                timeout=15,
                headers={**headers, "Accept": "application/json"},
            )
            if response.status_code != 200:
                continue
            result = (((response.json() or {}).get("chart") or {}).get("result") or [None])[0]
            if not result:
                continue
            meta = result.get("meta") or {}
            price = meta.get("regularMarketPrice")
            prev = meta.get("chartPreviousClose") or meta.get("previousClose")
            if price is None:
                continue
            if prev:
                change_pct = ((price - prev) / prev) * 100.0
                parts.append(f"{label} {price:.2f} ({change_pct:+.2f}%)")
            else:
                parts.append(f"{label} {price:.2f}")
        except Exception:
            continue
    if not parts:
        print("Yahoo market snapshot skipped: no quote rows returned.")
    return "; ".join(parts)


def scrape_yahoo_finance(limit=None):
    """Yahoo Finance market news via headline RSS + optional index quote snapshot."""
    limit = limit or SOURCE_LIMITS["Yahoo Finance"]
    feed_url = (
        "https://feeds.finance.yahoo.com/rss/2.0/headline"
        "?s=%5EGSPC,%5EDJI,%5EIXIC,NVDA,AAPL,MSFT,AMZN,META,GOOGL,TSLA"
        "&region=US&lang=en-US"
    )
    soup = fetch_soup(feed_url, parser="xml")
    pending = []
    local_seen = set()
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        link = item.link.text.strip() if item.link else ""
        if link:
            link = link.split("?.tsrc=")[0].split("&")[0]
        if not title or not link:
            continue
        if title in local_seen or is_duplicate_title(title):
            continue
        # Prefer Yahoo-hosted stories; still allow strong market wires mirrored on the feed.
        host = urlparse(link).netloc.lower()
        if not any(
            h in host
            for h in ("yahoo.com", "reuters.com", "bloomberg.com", "apnews.com", "wsj.com")
        ):
            # Keep a few non-Yahoo market items when the feed is thin, else skip promo blogs.
            if "fool.com" in host or "benzinga.com" in host or "stocktwits.com" in host:
                continue
        local_seen.add(title)
        summary = strip_html(item.description.text if item.description else "")
        if is_weak_summary(summary, title):
            summary = ""
        pending.append(
            {
                "title": title,
                "url": link,
                "summary": summary,
                "image_url": "",
            }
        )
        if len(pending) >= limit:
            break

    count = 0
    for article in enrich_articles_batch(pending):
        if add_result(
            "Yahoo Finance",
            article["title"],
            article["url"],
            summary=article.get("summary", ""),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break

    snapshot = fetch_yahoo_market_snapshot()
    if snapshot:
        add_result(
            "Yahoo Finance",
            f"Market snapshot (Yahoo quotes): {snapshot}",
            "https://finance.yahoo.com/",
            summary=snapshot,
            image_url="",
        )


scrapers = [
    ("Bloomberg", scrape_bloomberg),
    ("Reuters", scrape_reuters),
    ("Financial Times", scrape_financial_times),
    ("CNBC", scrape_cnbc),
    ("Yahoo Finance", scrape_yahoo_finance),
    ("WallstreetCN", scrape_wallstreetcn),
    ("HKET", scrape_hket),
    ("HKEJ", scrape_hkej),
    ("Seeking Alpha", scrape_seeking_alpha),
]

sources_done = []
if RESUME and not FORCE_RESCRAPE:
    cached_articles = _load_json(ARTICLES_CACHE_PATH, [])
    sources_done = _load_json(SOURCES_DONE_PATH, [])
    if cached_articles:
        restore_results_from_articles(cached_articles)
        print(
            f"Resumed {len(results)} cached headlines "
            f"({len(sources_done)} sources already done for {_CACHE_DAY})."
        )

pending_scrapers = []
for source_name, scraper in scrapers:
    if source_name in sources_done and not FORCE_RESCRAPE:
        print(f"Skipped: {source_name} (already completed in cache)")
        continue
    if len(results) >= MAX_TOTAL:
        print(f"Skipped: {source_name} (reached max {MAX_TOTAL} headlines)")
        if source_name not in sources_done:
            sources_done.append(source_name)
        continue
    pending_scrapers.append((source_name, scraper))


def _run_one_scraper(item):
    source_name, scraper = item
    t0 = time.time()
    try:
        scraper()
        return source_name, None, time.time() - t0
    except Exception as exc:
        return source_name, exc, time.time() - t0


if pending_scrapers:
    with ThreadPoolExecutor(max_workers=min(5, len(pending_scrapers))) as pool:
        for source_name, err, elapsed in pool.map(_run_one_scraper, pending_scrapers):
            if err is None:
                count_src = sum(1 for r in results if r.get("source") == source_name)
                print(f"OK: {source_name} ({count_src} headlines, {elapsed:.1f}s)")
                if source_name not in sources_done:
                    sources_done.append(source_name)
            else:
                print(f"FAILED: {source_name} - {err}")
    _save_json(SOURCES_DONE_PATH, sources_done)
    _save_json(ARTICLES_CACHE_PATH, results[:MAX_TOTAL])

if not results:
    raise SystemExit("No headlines were scraped. Please check your network connection.")

articles = results[:MAX_TOTAL]
_save_json(ARTICLES_CACHE_PATH, articles)
_save_json(SOURCES_DONE_PATH, sources_done)
export_name = f"Daily News Headlines_{today}"

df = pd.DataFrame(
    [
        {
            "source": a.get("source", ""),
            "title": a.get("title", ""),
            "url": a.get("url", ""),
            "summary": a.get("summary", ""),
            "image_url": a.get("image_url", ""),
        }
        for a in articles
    ]
)
df = df.rename(
    columns={
        "source": "Sources",
        "title": "News Headlines",
        "url": "Links",
        "summary": "Summary",
        "image_url": "Image URL",
    }
)
df.index += 1

csv_path = os.path.join(filePath, export_name + ".csv")
df.to_csv(csv_path, encoding="utf_8_sig")
print(f"Saved CSV: {csv_path} ({len(df)} headlines)")


def send_email_smtp(subject, html_body, inline_images, attachment_path=None, briefing_text=""):
    if not EMAIL_USER or not EMAIL_PASS:
        raise RuntimeError("EMAIL_USER / EMAIL_PASS not set")
    if not EMAIL_TO:
        raise RuntimeError("EMAIL_TO not set")

    recipients = [addr.strip() for addr in EMAIL_TO.split(",") if addr.strip()]
    cc_list = [addr.strip() for addr in EMAIL_CC.split(",") if addr.strip()]
    # Always BCC the Gmail sender so you can confirm delivery in Gmail Sent / inbox.
    bcc_list = []
    if EMAIL_USER and EMAIL_USER.lower() not in {a.lower() for a in recipients + cc_list}:
        bcc_list.append(EMAIL_USER)

    message = MIMEMultipart("mixed")
    message["Subject"] = subject
    message["From"] = EMAIL_FROM or EMAIL_USER
    message["To"] = ", ".join(recipients)
    if cc_list:
        message["Cc"] = ", ".join(cc_list)

    alt = MIMEMultipart("alternative")
    plain_lines = [subject, "", f"{len(articles)} headlines", ""]
    if briefing_text:
        plain_lines.extend(["=== 24h Summary & Market Commentary ===", briefing_text, ""])
    for article in articles:
        plain_lines.append(f"- [{article['source']}] {article['title']}")
        plain_lines.append(f"  {article['url']}")
        plain_lines.append("")
    alt.attach(MIMEText("\n".join(plain_lines), "plain", "utf-8"))
    alt.attach(MIMEText(html_body, "html", "utf-8"))

    related = MIMEMultipart("related")
    related.attach(alt)
    for image in inline_images:
        if not image:
            continue
        cid, data, subtype = image
        part = MIMEImage(data, _subtype=subtype)
        part.add_header("Content-ID", f"<{cid}>")
        part.add_header("Content-Disposition", "inline", filename=f"{cid}.{subtype}")
        related.attach(part)
    message.attach(related)

    if attachment_path and os.path.isfile(attachment_path):
        with open(attachment_path, "rb") as handle:
            part = MIMEApplication(handle.read(), Name=os.path.basename(attachment_path))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(attachment_path)}"'
        message.attach(part)

    all_recipients = recipients + cc_list + bcc_list
    payload = message.as_string()
    print(
        f"SMTP preparing send: to={message['To']}"
        + (f", cc={message['Cc']}" if cc_list else "")
        + (f", bcc={', '.join(bcc_list)}" if bcc_list else "")
        + f", bytes={len(payload)}"
    )

    context = ssl.create_default_context()
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60) as server:
        server.ehlo()
        server.starttls(context=context)
        server.ehlo()
        server.login(EMAIL_USER, EMAIL_PASS)
        refused = server.sendmail(message["From"], all_recipients, payload)
        if refused:
            raise RuntimeError(f"SMTP refused some recipients: {refused}")


def send_email_outlook(subject, html_body):
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("Outlook / pywin32 is not available on this system")
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = EMAIL_TO
    mail.Subject = subject
    mail.HTMLBody = html_body
    mail.Send()


briefing_text = generate_market_briefing(articles, today)
if briefing_text:
    print("\n=== 24h Summary & Market Commentary ===\n")
    print(briefing_text)
    print("\n=== End briefing ===\n")
else:
    print("No LLM briefing generated.")

if not SEND_EMAIL or os.environ.get("SKIP_EMAIL", "").strip().lower() in {"1", "true", "yes"}:
    print("Email sending is paused. CSV saved; nothing was sent.")
    raise SystemExit(0)

use_smtp = bool(EMAIL_USER and EMAIL_PASS)
subject = f"{EMAIL_SUBJECT_PREFIX} - {today}"
inline_images = collect_inline_images(articles)
html_body = build_digest_email(articles, today, inline_images, briefing_text=briefing_text)
running_on_actions = os.environ.get("GITHUB_ACTIONS", "").lower() == "true"

try:
    if use_smtp:
        send_email_smtp(
            subject,
            html_body,
            inline_images,
            attachment_path=csv_path,
            briefing_text=briefing_text,
        )
        print(f"Email sent via SMTP to {EMAIL_TO}.")
        print("Also check your Gmail Sent folder (and Spam). Corporate mail may quarantine external mail.")
    elif running_on_actions:
        raise RuntimeError(
            "EMAIL_USER / EMAIL_PASS secrets are missing. "
            "Add them under Settings → Secrets and variables → Actions "
            "(use a Gmail App Password for EMAIL_PASS)."
        )
    else:
        send_email_outlook(subject, html_body)
        print(f"Email sent via Outlook to {EMAIL_TO}.")
except Exception as exc:
    channel = "SMTP" if use_smtp else "email config"
    print(f"Email not sent ({channel} error): {exc}")
    print("The CSV was saved successfully. Fix email settings and run again, or send the CSV manually.")
    raise SystemExit(1) from exc
