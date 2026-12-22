"""Web retrieval shared by all chat providers. Model credentials are never used here."""
from dataclasses import dataclass
from html import unescape
from html.parser import HTMLParser
import json
import os
import re
from urllib.parse import parse_qs, quote, urlsplit, urlunsplit

import requests


@dataclass(frozen=True)
class SearchHit:
    title: str
    url: str
    snippet: str = ""


@dataclass(frozen=True)
class SearchResult:
    status: str
    provider: str = ""
    hits: tuple[SearchHit, ...] = ()
    attempts: tuple[tuple[str, str], ...] = ()


def _plain(value, limit):
    value = re.sub(r"<[^>]*>|`", " ", unescape(str(value or "")))
    value = re.sub(r"[\x00-\x1f\x7f\u202a-\u202e\u2066-\u2069]", " ", value)
    return " ".join(value.split())[:limit]


def resolve_query(history):
    """Treat a short follow-up as a request to search the preceding user topic."""
    followups = {"ابحث الان", "ابحث", "ابحث في الانترنت", "ابحث عبر الانترنت", "نفذ البحث", "search now", "search", "search the web", "go ahead", "try again", "حاول مرة اخرى", "ابحث مجددا"}
    for message in reversed(history):
        if message.get("role") != "user":
            continue
        query = re.split(r"\n\s*\[(?:محتوى الملف|ملف PDF مرفق|file content|attached pdf)\s*:", str(message.get("content") or ""), maxsplit=1, flags=re.I)[0]
        query = _plain(query, 300)
        normalized = re.sub(r"[أإآ]", "ا", query.casefold())
        normalized = re.sub(r"[\u064b-\u065fـ]", "", normalized)
        normalized = " ".join(re.sub(r"[^\w\s]", " ", normalized).split())
        if query and normalized and normalized not in followups and normalized not in {"حلل هذا المرفق", "analyze this attachment"}:
            return query
    return ""


def _web_url(value):
    url = str(value or "").strip()
    if not url or len(url) > 2200 or any(ord(c) <= 32 or ord(c) == 127 for c in url):
        return ""
    try:
        parts = urlsplit(url)
        if parts.scheme.lower() in {"https", "http"} and parts.hostname and parts.username is None and parts.password is None:
            return url
    except ValueError:
        pass
    return ""


def _hits(rows, limit):
    found = []
    seen = set()
    for item in rows:
        if not isinstance(item, dict):
            continue
        url = _web_url(item.get("url"))
        if not url or url in seen:
            continue
        seen.add(url)
        found.append(SearchHit(_plain(item.get("title"), 180) or urlsplit(url).hostname,
                               url, _plain(item.get("description") or item.get("content"), 450)))
        if len(found) >= limit:
            break
    return tuple(found)


class _DuckLinks(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self.link = ""
        self.text = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "a" and set(attrs.get("class", "").split()) & {"result__a", "result-link"}:
            self.link = attrs.get("href", "")
            self.text = []

    def handle_data(self, data):
        if self.link:
            self.text.append(data)

    def handle_endtag(self, tag):
        if tag != "a" or not self.link:
            return
        href = self.link
        self.link = ""
        if href.startswith("//"):
            href = "https:" + href
        try:
            parts = urlsplit(href)
            if href.startswith("/l/") or (parts.hostname or "").lower() in {"duckduckgo.com", "html.duckduckgo.com", "lite.duckduckgo.com"}:
                href = parse_qs(parts.query).get("uddg", [""])[0]
        except ValueError:
            return
        self.rows.append({"title": "".join(self.text), "url": href})


def _request(session, url, params, extra_headers=None):
    try:
        with session.get(url, params=params, headers=extra_headers, timeout=(3, 5), allow_redirects=False, stream=True) as response:
            code = response.status_code
            if code in (401, 403):
                return ("denied", "")
            if code == 429:
                return ("rate_limited", "")
            if not 200 <= code < 300:
                return ("service", "")
            data = bytearray()
            for chunk in response.iter_content(chunk_size=16384):
                data.extend(chunk)
                if len(data) > 512_000:
                    return ("service", "")
            return ("ok", data.decode("utf-8", errors="replace"))
    except requests.exceptions.Timeout:
        return ("timeout", "")
    except requests.exceptions.ConnectionError as error:
        text = str(error).lower()
        return ("dns" if any(s in text for s in ("name resolution", "failed to resolve", "getaddrinfo", "name or service not known")) else "network", "")
    except requests.exceptions.RequestException:
        return ("network", "")


def _json_rows(body, provider):
    obj = json.loads(body)
    if provider == "Brave Search":
        if not isinstance(obj, dict) or obj.get("type") != "search":
            raise ValueError("Unexpected Brave response")
        rows = obj.get("web", {}).get("results", [])
    elif provider == "SearXNG":
        rows = obj["results"]
    else:
        rows = obj["query"]["search"]
    if not isinstance(rows, list):
        raise ValueError("Expected a list of search results")
    return rows


def search_web(query, limit=5, cancelled=lambda: False, *, session_factory=requests.Session):
    if not query:
        return SearchResult("no_query")
    limit = max(1, min(8, int(limit)))
    brave_key = os.environ.get("BRAVE_SEARCH_API_KEY", "").strip()
    searx_base = os.environ.get("SMARTEXCEL_SEARXNG_URL", "").strip()
    wiki_lang = "ar" if re.search(r"[\u0600-\u06ff]", query) else "en"
    backends = []
    attempts = []
    if brave_key:
        backends.append(("Brave Search", "https://api.search.brave.com/res/v1/web/search", {"q": query, "count": limit}, {"X-Subscription-Token": brave_key}))
    if searx_base:
        if _web_url(searx_base):
            base = urlsplit(searx_base)
            search_path = base.path.rstrip('/')
            if not search_path.endswith('/search'):
                search_path += '/search'
            backends.append(("SearXNG", urlunsplit((base.scheme, base.netloc, search_path, "", "")), {"q": query, "format": "json"}, None))
        else:
            attempts.append(("SearXNG", "config"))
    backends.extend([
        ("DuckDuckGo", "https://html.duckduckgo.com/html/", {"q": query}, None),
        ("Wikipedia", f"https://{wiki_lang}.wikipedia.org/w/api.php", {"action": "query", "list": "search", "srsearch": query, "format": "json", "srlimit": min(3, limit)}, None),
    ])
    with session_factory() as session:
        session.headers.update({"User-Agent": "SmartExcelPro/1.0 (desktop web search)", "Accept": "application/json, text/html;q=0.8"})
        for provider, url, params, headers in backends:
            if cancelled():
                return SearchResult("cancelled", attempts=tuple(attempts))
            status, body = _request(session, url, params, headers)
            if cancelled():
                return SearchResult("cancelled", attempts=tuple(attempts))
            if status == "ok":
                try:
                    if provider == "DuckDuckGo":
                        parser = _DuckLinks()
                        parser.feed(body)
                        rows = parser.rows
                        if not rows:
                            if re.search(r'anomaly-modal|id=[\"\']challenge-form|duckduckgo\.com/anomaly\.js', body, re.I):
                                status = "challenge"
                            elif not re.search(r"no-results|no results found", body, re.I):
                                status = "service"
                    else:
                        rows = _json_rows(body, provider)
                        if provider == "Wikipedia":
                            rows = [{"title": row["title"], "url": f"https://{wiki_lang}.wikipedia.org/wiki/{quote(row['title'].replace(' ', '_'), safe='')}", "description": row.get("snippet")} for row in rows]
                    hits = _hits(rows, limit)
                except (ValueError, AttributeError, KeyError, TypeError):
                    status, hits = "service", ()
                if hits:
                    return SearchResult("ok", provider, hits, tuple(attempts))
                if status == "ok":
                    status = "no_results"
            attempts.append((provider, status))
    if attempts and all(status == "no_results" for _, status in attempts):
        return SearchResult("no_results", attempts=tuple(attempts))
    return SearchResult("unavailable", attempts=tuple(attempts))


def google_sources(response):
    candidates = response.get("candidates") or []
    if not candidates or not isinstance(candidates[0], dict):
        return ()
    meta = candidates[0].get("groundingMetadata") or {}
    if not isinstance(meta, dict):
        return ()
    rows = []
    for chunk in meta.get("groundingChunks") or []:
        web = chunk.get("web") if isinstance(chunk, dict) else None
        if isinstance(web, dict):
            rows.append({"title": web.get("title"), "url": web.get("uri")})
    return _hits(rows, 5)


def format_sources(result):
    return "\n\n".join(f"[{i}] {hit.title}\n{hit.url}" + (f"\n{hit.snippet}" if hit.snippet else "")
                       for i, hit in enumerate(result.hits, start=1))


def result_message(result, lang):
    ar = lang == "ar"
    if result.hits:
        label = f"مصادر البحث — {result.provider}" if ar else f"Web sources — {result.provider}"
        if result.provider == "Wikipedia":
            label += " (بحث موسوعي فقط)" if ar else " (encyclopedia only)"
        return label + "\n\n" + format_sources(result)
    if result.status == "no_query":
        return "اكتب موضوعًا واضحًا للبحث عنه." if ar else "Enter a topic to search for."
    if result.status == "no_results":
        return "اكتمل البحث ولم يعثر على نتائج." if ar else "Search completed without results."
    reasons = {"dns": ("تعذّر الوصول إلى عنوان الخدمة", "DNS lookup failed"), "timeout": ("انتهت مهلة الاتصال", "timed out"), "network": ("تعذّر الاتصال", "connection failed"), "challenge": ("طلبت الخدمة تحققًا من المتصفح", "browser verification required"), "denied": ("رفضت الخدمة الطلب", "access denied"), "rate_limited": ("بلغت الخدمة حد الطلبات", "rate limited"), "service": ("استجابة غير متوقعة", "unexpected response"), "unverified": ("لم تعد الخدمة بمصادر", "no sources returned"), "config": ("عنوان غير صالح", "invalid URL"), "no_results": ("لم تجد نتائج", "no results")}
    title = "تعذّر التحقق عبر الإنترنت." if ar else "Could not verify on the web."
    detail = "; ".join(f"{name}: {reasons.get(reason, reasons['service'])[0 if ar else 1]}" for name, reason in result.attempts)
    return f"{title}\n{detail}" if detail else title
