import base64
import html
import json
import mimetypes
import os
import re
import smtplib
import time
import ssl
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
# Pause delivery while the digest is being reviewed. The CSV is still written.
SEND_EMAIL = False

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
    "Financial Times": 5,
    "Seeking Alpha": 3,
    "CNBC": 5,
    "華爾街見聞": 10,
    "香港經濟日報": 5,
    "信報財經": 5,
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
filePath = os.path.dirname(os.path.abspath(__file__))
_LOCAL_IMAGE_CACHE = {}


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
    if not DEDUP_SIMILAR_TITLES:
        return normalize_title(title) in {normalize_title(t) for t in seen_titles}
    normalized = normalize_title(title)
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
    if is_duplicate_title(title):
        return False
    seen_titles.append(title)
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
    response = requests.get(url, headers=headers, timeout=30)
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
    items = []
    seen_urls = set()
    for feed_url in BLOOMBERG_SUMMARY_FEEDS:
        try:
            soup = fetch_soup(feed_url, parser="xml")
        except Exception as exc:
            print(f"Bloomberg feed skipped ({feed_url}): {exc}")
            continue
        for item in soup.find_all("item"):
            url = item.link.text.strip() if item.link else ""
            if not url or url in seen_urls:
                continue
            seen_urls.add(url)
            items.append(
                {
                    "title": item.title.text.strip() if item.title else "",
                    "url": url,
                    "summary": item.description.text.strip() if item.description else "",
                }
            )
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


def lookup_archive_snapshot(url):
    """Redirect target of /newest/ when a real snapshot already exists."""
    response = requests.get(
        f"https://archive.ph/newest/{url}",
        headers=headers,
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
        if normalize_title(text) == title_key:
            continue
        return text
    return ""


def fetch_archive_summary(url, title):
    snapshot = lookup_archive_snapshot(url)
    if not snapshot:
        return ""
    response = requests.get(snapshot, headers=headers, timeout=30)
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
        if normalize_title(line) == normalize_title(title):
            continue
        return line[:500]
    return ""


def fetch_reader_summary(url, title):
    response = requests.get(f"https://r.jina.ai/{url}", headers=headers, timeout=35)
    if response.status_code != 200:
        return ""
    return summary_from_reader_text(response.text, title)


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
    response = requests.get(BLOOMBERG_POPULAR_URL, headers=request_headers, timeout=30)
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
    budget = {
        "rss": 0,
        "archive": 0,
        "reader": 0,
        "missing": 0,
        "archive_tries": 0,
        "reader_tries": 0,
        "archive_off": False,
        "reader_off": False,
    }
    count = 0
    for story in stories:
        title = (story.get("headline") or "").strip()
        url = normalize_bloomberg_url(story.get("url") or "")
        if not title or not url or should_skip_bloomberg_item(title, url):
            continue
        published_at = parse_bloomberg_published_at(story.get("publishedAt") or "")
        if published_at is not None and published_at < cutoff:
            continue
        summary = fill_bloomberg_summary(url, title, summaries.get(url, ""), budget)
        if add_result(
            "Bloomberg",
            title,
            url,
            summary=summary,
            image_url=bloomberg_thumbnail(story.get("thumbnailUrl") or ""),
        ):
            count += 1
        if count >= limit:
            break
    print(
        "Bloomberg summaries: "
        f"rss={budget['rss']} archive={budget['archive']} "
        f"reader={budget['reader']} missing={budget['missing']}"
    )
    if count == 0:
        scrape_bloomberg_from_rss(min(limit, 10))


def enrich_article_metadata(article):
    if article.get("summary") and article.get("image_url"):
        return article
    try:
        response = requests.get(article["url"], headers=headers, timeout=20)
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
    response = requests.get(url, headers=request_headers, timeout=25)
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


def scrape_reuters_bing(limit):
    """Section pages are captcha-walled. Bing still lists each markets section."""
    count = 0
    for label, section_id in REUTERS_SECTIONS:
        section_path = section_id.rstrip("/")
        query = requests.utils.quote(f"site:reuters.com{section_path}")
        soup = fetch_soup(
            f"https://www.bing.com/news/search?format=rss&count=40&q={query}",
            parser="xml",
        )
        section_count = 0
        for item in soup.find_all("item"):
            if count >= limit:
                break
            title = item.title.text.strip() if item.title else ""
            title = re.sub(r"\s+-\s+Reuters$", "", title).strip()
            article_url = extract_bing_news_url(item.link.text.strip() if item.link else "")
            path = urlparse(article_url).path
            if not title or not path.startswith(section_path):
                continue
            published_at = parse_news_datetime(item.pubDate.text if item.pubDate else "")
            if not reuters_within_24h(published_at):
                continue
            summary = strip_html(item.description.text if item.description else "")
            if is_weak_summary(summary, title):
                summary = ""
            summary = f"{label}. {summary}".strip()
            image_url = _xml_text(item, "Image")
            if add_result("Reuters", title, article_url, summary=summary, image_url=image_url):
                count += 1
                section_count += 1
        print(f"Reuters {label}: {section_count} from the last 24h")
        if count >= limit:
            break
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


def scrape_seeking_alpha(limit=None):
    limit = limit or SOURCE_LIMITS["Seeking Alpha"]
    soup = fetch_soup("https://seekingalpha.com/market-news/trending")
    count = 0
    local_seen = set()
    for link in soup.select('a[href*="/article/"], a[href*="/news/"]'):
        title = link.get_text(strip=True)
        url = link.get("href", "")
        if not title or not url or title in local_seen:
            continue
        local_seen.add(title)
        if url.startswith("/"):
            url = "https://seekingalpha.com" + url
        article = enrich_article_metadata({"url": url, "summary": "", "image_url": ""})
        if add_result(
            "Seeking Alpha",
            title,
            url,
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
    count = 0
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        url = item.link.text.strip() if item.link else ""
        summary = strip_html(item.description.text if item.description else "")
        article = enrich_article_metadata({"url": url, "summary": summary, "image_url": ""})
        if add_result(
            "CNBC",
            title,
            url,
            summary=article.get("summary", summary),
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
        response = requests.get(api_url, headers=headers, timeout=20)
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
    response = requests.get(api_url, headers=headers, timeout=30)
    response.raise_for_status()
    data = response.json().get("data", {})
    items = data.get("day_items") or []
    count = 0
    for item in items:
        title = item.get("title", "").strip()
        url = item.get("uri", "").strip()
        article_id = item.get("id")
        if not title or not url:
            continue
        summary, image = fetch_wallstreetcn_article_detail(article_id)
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
    count = 0
    for item in soup.find_all("item"):
        title = item.title.text.strip() if item.title else ""
        bing_link = item.link.text.strip() if item.link else ""
        article_url = extract_bing_news_url(bing_link)
        if not title or not article_url or "hket.com" not in article_url:
            continue
        summary = strip_html(item.description.text if item.description else "")
        if is_weak_summary(summary, title):
            summary = ""
        article = enrich_article_metadata(
            {"url": article_url, "summary": summary, "image_url": ""}
        )
        if add_result(
            "香港經濟日報",
            title,
            article_url,
            summary=article.get("summary", summary),
            image_url=article.get("image_url", ""),
        ):
            count += 1
        if count >= limit:
            break


def scrape_hkej(limit=None):
    limit = limit or SOURCE_LIMITS["信報財經"]
    soup = fetch_soup("https://www1.hkej.com/dailynews/finnews")
    count = 0
    for paragraph in soup.select("p.top_news_right_detail"):
        link = paragraph.find("a")
        if not link:
            continue
        title = link.get_text(strip=True)
        url = link.get("href", "").strip()
        if url.startswith("/"):
            url = "https://www1.hkej.com" + url
        article = enrich_article_metadata({"url": url, "summary": "", "image_url": ""})
        if add_result(
            "信報財經",
            title,
            url,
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
            response = requests.get(image_ref, headers=request_headers, timeout=15)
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
    inline = []
    photo_count = 0
    logo_count = 0
    for index, article in enumerate(articles):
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
            cache_key = (candidate, article.get("url", "") if is_remote_image_url(candidate) else "")
            if cache_key not in cache:
                referer = article.get("url", "") if is_remote_image_url(candidate) else ""
                cache[cache_key] = load_image_bytes(candidate, referer=referer)
            raw = cache[cache_key]
            if not raw:
                continue
            thumb, subtype = make_thumbnail(raw)
            if thumb:
                used_photo = candidate == image_url and is_remote_image_url(candidate)
                break
        if not thumb:
            inline.append(None)
            continue
        if used_photo:
            photo_count += 1
        else:
            logo_count += 1
        cid = f"thumb{index}"
        inline.append((cid, thumb, subtype))
    print(
        f"Inline thumbnails: {photo_count} article images, "
        f"{logo_count} logos, {len(articles) - photo_count - logo_count} missing"
    )
    return inline


def build_digest_email(articles, date_str, inline_images):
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
          {''.join(items_html)}
        </div>
      </body>
    </html>
    """
    return html_body


scrapers = [
    ("Bloomberg", scrape_bloomberg),
    ("Reuters", scrape_reuters),
    ("Financial Times", scrape_financial_times),
    ("CNBC", scrape_cnbc),
    ("WallstreetCN", scrape_wallstreetcn),
    ("HKET", scrape_hket),
    ("HKEJ", scrape_hkej),
    ("Seeking Alpha", scrape_seeking_alpha),
]

for source_name, scraper in scrapers:
    if len(results) >= MAX_TOTAL:
        print(f"Skipped: {source_name} (reached max {MAX_TOTAL} headlines)")
        continue
    before = len(results)
    try:
        scraper()
        added = len(results) - before
        print(f"OK: {source_name} ({added} headlines)")
    except Exception as exc:
        print(f"FAILED: {source_name} - {exc}")

if not results:
    raise SystemExit("No headlines were scraped. Please check your network connection.")

articles = results[:MAX_TOTAL]
export_name = f"Daily News Headlines_{today}"

df = pd.DataFrame(articles)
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


def send_email_smtp(subject, html_body, inline_images, attachment_path=None):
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


use_smtp = bool(EMAIL_USER and EMAIL_PASS)
subject = f"{EMAIL_SUBJECT_PREFIX} - {today}"
inline_images = collect_inline_images(articles)
html_body = build_digest_email(articles, today, inline_images)
running_on_actions = os.environ.get("GITHUB_ACTIONS", "").lower() == "true"
if not SEND_EMAIL or os.environ.get("SKIP_EMAIL", "").strip().lower() in {"1", "true", "yes"}:
    print("Email sending is paused. CSV saved; nothing was sent.")
    raise SystemExit(0)

try:
    if use_smtp:
        send_email_smtp(subject, html_body, inline_images, attachment_path=csv_path)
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
