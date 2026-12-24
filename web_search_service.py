"""
web_search_service.py
استرجاع الويب المشترك بين كل مزودي الدردشة. لا تُستخدم مفاتيح النماذج هنا إطلاقاً.

- المحرك الافتراضي: ddgs (DuckDuckGo) دون مفتاح.
- Brave Search اختياري بمفتاح يُحفظ في Keyring (أو متغير البيئة BRAVE_SEARCH_API_KEY).
- SearXNG اختياري عبر متغير البيئة SMARTEXCEL_SEARXNG_URL.
- Wikipedia كخيار موسوعي أخير.
- نتائج ناجحة تُخزن مؤقتاً في SQLite (web_search_cache.sqlite3) لتقليل الطلبات المتكررة.
- قراءة صفحات الويب: trafilatura + httpx لاستخراج النص الرئيسي بأمان.
- لا يعتمد على Qt عند الاستيراد، ويمكن اختباره بدون واجهة.
"""
from dataclasses import dataclass
from html import unescape
import hashlib
import ipaddress
import json
import os
import re
import socket
import sqlite3
import tempfile
import time
from urllib.parse import parse_qs, quote, urlsplit, urlunsplit

import requests


KEYRING_SERVICE = "MyExcelApp_AI_Assistant"
BRAVE_KEY_ACCOUNT = "search_brave_api_key"
CACHE_TTL_SECONDS = 6 * 60 * 60
NO_RESULTS_TTL_SECONDS = 10 * 60
MAX_PAGE_BYTES = 1_500_000
DEFAULT_PAGE_CHARS = 4000
MAX_PAGE_CHARS = 20000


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


_QUERY_PREFIXES = (
    r"^(?:من\s+فضلك\s+|لو\s+سمحت\s+|رجاءً?\s+|please\s+)?",
    r"^(?:(?:ابحث|فتش|بحث)\s+(?:لي\s+)?(?:عبر\s+|في\s+|على\s+)?(?:الإنترنت|الانترنت|النت|الويب|جوجل)?\s*(?:عن|حول|بخصوص)?\s*)",
    r"^(?:(?:search|look\s+up|find|google)\s+(?:the\s+web\s+|online\s+|for\s+)?)",
)


def rewrite_query(query) -> str:
    """تنظيف استعلام البحث: إزالة أوامر الحوار والاقتباسات والمسافات الزائدة."""
    text = _plain(query, 400).strip()
    for _ in range(3):
        before = text
        for pattern in _QUERY_PREFIXES:
            stripped = re.sub(pattern, "", text, count=1, flags=re.I).strip()
            if stripped and stripped != text:
                text = stripped
        text = text.strip(" \t\"'`«»“”؟?").strip()
        text = re.sub(r"^(?:عن|حول|about)\s+", "", text, count=1, flags=re.I).strip() if len(text.split()) > 2 else text
        if text == before:
            break
    return " ".join(text.split())[:300]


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


# ==============================================================================
# مفتاح Brave الاختياري (Keyring) وإعدادات البحث
# ==============================================================================

def _keyring_module():
    try:
        import keyring
        return keyring
    except ImportError:
        return None


def get_brave_key(use_env: bool = True) -> str:
    """مفتاح Brave من متغير البيئة أولاً ثم من Keyring."""
    env_key = os.environ.get("BRAVE_SEARCH_API_KEY", "").strip() if use_env else ""
    if env_key:
        return env_key
    kr = _keyring_module()
    if kr is None:
        return ""
    try:
        val = kr.get_password(KEYRING_SERVICE, BRAVE_KEY_ACCOUNT)
        return val.strip() if val else ""
    except Exception:
        return ""


def set_brave_key(api_key: str) -> tuple[bool, str]:
    """حفظ أو حذف مفتاح Brave في Keyring."""
    kr = _keyring_module()
    if kr is None:
        return False, "مكتبة keyring غير مثبتة (شغّل: pip install keyring)."
    try:
        cleaned = (api_key or "").strip()
        if cleaned:
            if len(cleaned) > 512 or any(ord(c) <= 32 or ord(c) == 127 for c in cleaned):
                return False, "مفتاح Brave يحتوي رموزاً غير صالحة."
            kr.set_password(KEYRING_SERVICE, BRAVE_KEY_ACCOUNT, cleaned)
        else:
            try:
                kr.delete_password(KEYRING_SERVICE, BRAVE_KEY_ACCOUNT)
            except Exception:
                pass
        return True, ""
    except Exception as exc:
        return False, str(exc)


# ==============================================================================
# ذاكرة مؤقتة في SQLite لنتائج البحث
# ==============================================================================

def _cache_path() -> str:
    override = os.environ.get("SMARTEXCEL_SEARCH_CACHE", "").strip()
    if override:
        return override
    if os.name == "nt":
        root = os.environ.get("APPDATA") or os.path.expanduser("~")
        folder = os.path.join(root, "SmartExcelPro")
    else:
        root = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
        folder = os.path.join(root, "SmartExcelPro")
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError:
        folder = tempfile.gettempdir()
    return os.path.join(folder, "web_search_cache.sqlite3")


def _cache_key(query: str, limit: int) -> str:
    return hashlib.sha256(f"{query.casefold()}|{int(limit)}".encode("utf-8")).hexdigest()


def _cache_get(key: str):
    path = _cache_path()
    if not os.path.exists(path):
        return None
    try:
        with sqlite3.connect(path, timeout=2) as conn:
            row = conn.execute(
                "SELECT provider, hits, status, ts FROM search_cache WHERE key = ?", (key,)
            ).fetchone()
            if not row:
                return None
            provider, hits_json, status, ts = row
            ttl = CACHE_TTL_SECONDS if status == "ok" else NO_RESULTS_TTL_SECONDS
            if time.time() - float(ts or 0) > ttl:
                conn.execute("DELETE FROM search_cache WHERE key = ?", (key,))
                return None
            if status != "ok":
                return SearchResult("no_results")
            try:
                rows = json.loads(hits_json or "[]")
            except ValueError:
                return None
            hits = tuple(
                SearchHit(_plain(r.get("title"), 180), _web_url(r.get("url")), _plain(r.get("snippet"), 450))
                for r in rows if isinstance(r, dict) and _web_url(r.get("url"))
            )
            if not hits:
                return None
            return SearchResult("ok", str(provider or ""), hits)
    except (sqlite3.Error, OSError):
        return None


def _cache_put(key: str, result: SearchResult) -> None:
    if result.status not in ("ok", "no_results"):
        return
    try:
        rows = json.dumps(
            [{"title": h.title, "url": h.url, "snippet": h.snippet} for h in result.hits],
            ensure_ascii=False,
        )
        with sqlite3.connect(_cache_path(), timeout=2) as conn:
            conn.execute(
                "CREATE TABLE IF NOT EXISTS search_cache ("
                "key TEXT PRIMARY KEY, provider TEXT, hits TEXT, status TEXT, ts REAL)"
            )
            conn.execute(
                "INSERT OR REPLACE INTO search_cache (key, provider, hits, status, ts) VALUES (?, ?, ?, ?, ?)",
                (key, result.provider, rows, result.status, time.time()),
            )
            # حذف القديم حتى لا تكبر القاعدة.
            conn.execute("DELETE FROM search_cache WHERE ts < ?", (time.time() - CACHE_TTL_SECONDS * 2,))
    except (sqlite3.Error, OSError):
        pass


def clear_cache() -> None:
    try:
        path = _cache_path()
        if os.path.exists(path):
            with sqlite3.connect(path, timeout=2) as conn:
                conn.execute("DELETE FROM search_cache")
    except (sqlite3.Error, OSError):
        pass


# ==============================================================================
# محركات البحث
# ==============================================================================

def _request(session, url, params, extra_headers=None):
    try:
        with session.get(url, params=params, headers=extra_headers, timeout=(3, 6), allow_redirects=False, stream=True) as response:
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


def _classify_ddgs_error(exc: BaseException) -> str:
    text = f"{type(exc).__name__} {exc}".lower()
    if "ratelimit" in text or "rate limit" in text or "429" in text or "too many" in text:
        return "rate_limited"
    if "timeout" in text or "timed out" in text:
        return "timeout"
    if any(token in text for token in ("name resolution", "getaddrinfo", "dns", "failed to resolve")):
        return "dns"
    if any(token in text for token in ("connection", "connect", "proxy", "network", "unreachable")):
        return "network"
    return "service"


def _ddgs_search(query: str, limit: int):
    """محرك DuckDuckGo عبر مكتبة ddgs. ترجع (status, rows)."""
    try:
        from ddgs import DDGS
    except ImportError:
        try:
            from duckduckgo_search import DDGS  # اسم الحزمة القديم
        except ImportError:
            return "missing", []
    try:
        try:
            client = DDGS(timeout=8)
        except TypeError:
            client = DDGS()
        try:
            rows = client.text(query, max_results=limit)
        finally:
            closer = getattr(client, "close", None)
            if callable(closer):
                try:
                    closer()
                except Exception:
                    pass
    except Exception as exc:
        return _classify_ddgs_error(exc), []
    if not isinstance(rows, list):
        return "service", []
    mapped = []
    for row in rows:
        if not isinstance(row, dict):
            continue
        mapped.append({
            "title": row.get("title"),
            "url": row.get("href") or row.get("url") or row.get("link"),
            "description": row.get("body") or row.get("description") or row.get("snippet"),
        })
    return "ok", mapped


def search_web(query, limit=5, cancelled=lambda: False, *, session_factory=requests.Session, use_cache=True):
    query = rewrite_query(query)
    if not query:
        return SearchResult("no_query")
    limit = max(1, min(8, int(limit)))
    cache_key = _cache_key(query, limit)
    if use_cache and not os.environ.get("SMARTEXCEL_DISABLE_SEARCH_CACHE"):
        cached = _cache_get(cache_key)
        if cached is not None:
            return cached

    brave_key = get_brave_key()
    searx_base = os.environ.get("SMARTEXCEL_SEARXNG_URL", "").strip()
    wiki_lang = "ar" if re.search(r"[\u0600-\u06ff]", query) else "en"
    attempts = []

    def _done(result: SearchResult) -> SearchResult:
        if use_cache:
            _cache_put(cache_key, result)
        return result

    if cancelled():
        return SearchResult("cancelled")

    # 1) Brave Search (اختياري بمفتاح)
    if brave_key:
        with session_factory() as session:
            session.headers.update({"User-Agent": "SmartExcelPro/1.0 (desktop web search)", "Accept": "application/json"})
            status, body = _request(session, "https://api.search.brave.com/res/v1/web/search",
                                    {"q": query, "count": limit}, {"X-Subscription-Token": brave_key})
        if cancelled():
            return SearchResult("cancelled", attempts=tuple(attempts))
        if status == "ok":
            try:
                hits = _hits(_json_rows(body, "Brave Search"), limit)
            except (ValueError, AttributeError, KeyError, TypeError):
                hits = ()
            if hits:
                return _done(SearchResult("ok", "Brave Search", hits, tuple(attempts)))
            status = "no_results"
        attempts.append(("Brave Search", status))

    # 2) SearXNG (اختياري بعنوان خادم)
    if searx_base:
        if _web_url(searx_base):
            base = urlsplit(searx_base)
            search_path = base.path.rstrip("/")
            if not search_path.endswith("/search"):
                search_path += "/search"
            url = urlunsplit((base.scheme, base.netloc, search_path, "", ""))
            with session_factory() as session:
                session.headers.update({"User-Agent": "SmartExcelPro/1.0 (desktop web search)", "Accept": "application/json"})
                status, body = _request(session, url, {"q": query, "format": "json"})
            if cancelled():
                return SearchResult("cancelled", attempts=tuple(attempts))
            if status == "ok":
                try:
                    hits = _hits(_json_rows(body, "SearXNG"), limit)
                except (ValueError, AttributeError, KeyError, TypeError):
                    hits = ()
                if hits:
                    return _done(SearchResult("ok", "SearXNG", hits, tuple(attempts)))
                status = "no_results"
            attempts.append(("SearXNG", status))
        else:
            attempts.append(("SearXNG", "config"))

    # 3) DuckDuckGo عبر ddgs (المحرك الافتراضي بدون مفتاح)
    if cancelled():
        return SearchResult("cancelled", attempts=tuple(attempts))
    status, rows = _ddgs_search(query, max(limit * 2, limit))
    if cancelled():
        return SearchResult("cancelled", attempts=tuple(attempts))
    if status == "ok":
        hits = _hits(rows, limit)
        if hits:
            return _done(SearchResult("ok", "DuckDuckGo", hits, tuple(attempts)))
        status = "no_results"
    attempts.append(("DuckDuckGo", status))

    # 4) Wikipedia (موسوعي فقط)
    if cancelled():
        return SearchResult("cancelled", attempts=tuple(attempts))
    with session_factory() as session:
        session.headers.update({"User-Agent": "SmartExcelPro/1.0 (desktop web search)", "Accept": "application/json"})
        status, body = _request(
            session,
            f"https://{wiki_lang}.wikipedia.org/w/api.php",
            {"action": "query", "list": "search", "srsearch": query, "format": "json", "srlimit": min(3, limit)},
        )
    if cancelled():
        return SearchResult("cancelled", attempts=tuple(attempts))
    if status == "ok":
        try:
            rows = _json_rows(body, "Wikipedia")
            rows = [{
                "title": row["title"],
                "url": f"https://{wiki_lang}.wikipedia.org/wiki/{quote(str(row['title']).replace(' ', '_'), safe='')}",
                "description": row.get("snippet"),
            } for row in rows if isinstance(row, dict) and row.get("title")]
            hits = _hits(rows, limit)
        except (ValueError, AttributeError, KeyError, TypeError):
            hits = ()
        if hits:
            return _done(SearchResult("ok", "Wikipedia", hits, tuple(attempts)))
        status = "no_results"
    attempts.append(("Wikipedia", status))

    if attempts and all(status == "no_results" for _, status in attempts):
        return _done(SearchResult("no_results", attempts=tuple(attempts)))
    return SearchResult("unavailable", attempts=tuple(attempts))


# ==============================================================================
# قراءة صفحة ويب كاملة (trafilatura + httpx) مع حماية العناوين المحلية
# ==============================================================================

def _host_is_local(hostname: str) -> bool:
    """منع قراءة عناوين محلية/خاصة (حماية من إساءة استخدام عنوان URL)."""
    host = (hostname or "").strip().strip("[]").lower()
    if not host or host == "localhost" or host.endswith(".local") or host.endswith(".internal"):
        return True
    try:
        return ipaddress.ip_address(host).is_private or ipaddress.ip_address(host).is_loopback \
            or ipaddress.ip_address(host).is_link_local or ipaddress.ip_address(host).is_reserved \
            or ipaddress.ip_address(host).is_multicast or ipaddress.ip_address(host).is_unspecified
    except ValueError:
        pass
    try:
        infos = socket.getaddrinfo(host, None)
    except OSError:
        return False
    for info in infos:
        try:
            addr = ipaddress.ip_address(info[4][0])
        except (ValueError, IndexError, TypeError):
            continue
        if addr.is_private or addr.is_loopback or addr.is_link_local or addr.is_reserved or addr.is_multicast or addr.is_unspecified:
            return True
    return False


def _extract_main_text(html: str, max_chars: int = DEFAULT_PAGE_CHARS) -> str:
    """استخراج النص الرئيسي بـ trafilatura مع رجوع لمزيل وسوم بسيط."""
    text = ""
    try:
        import trafilatura
        extracted = trafilatura.extract(
            html,
            include_links=False,
            include_comments=False,
            include_tables=True,
            favor_recall=True,
            output_format="txt",
        )
        if extracted:
            text = extracted
    except Exception:
        text = ""
    if not text:
        cleaned = re.sub(r"(?is)<(script|style|noscript|svg|template|header|footer|nav)[^>]*>.*?</\1>", " ", html)
        cleaned = re.sub(r"(?s)<!--.*?-->", " ", cleaned)
        cleaned = re.sub(r"(?s)<[^>]+>", " ", cleaned)
        text = unescape(cleaned)
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\u202a-\u202e\u2066-\u2069]", " ", text)
    lines = [" ".join(line.split()) for line in text.splitlines()]
    text = "\n".join(line for line in lines if line)
    return text[:max_chars].strip()


def fetch_page_text(url: str, max_chars: int = DEFAULT_PAGE_CHARS) -> tuple[bool, str]:
    """
    قراءة صفحة ويب وإرجاع نصها الرئيسي. ترجع (True, النص) أو (False, رمز_السبب).
    رموز السبب: invalid_url, blocked_host, dns, timeout, network, denied, not_found,
                service, too_large, unsupported, empty.
    """
    clean_url = _web_url(url)
    if not clean_url:
        return False, "invalid_url"
    try:
        parts = urlsplit(clean_url)
    except ValueError:
        return False, "invalid_url"
    allow_local = os.environ.get("SMARTEXCEL_ALLOW_LOCAL_FETCH") == "1"
    if not allow_local and _host_is_local(parts.hostname or ""):
        return False, "blocked_host"
    try:
        max_chars = max(500, min(MAX_PAGE_CHARS, int(max_chars)))
    except (TypeError, ValueError):
        max_chars = DEFAULT_PAGE_CHARS

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,text/plain;q=0.9,*/*;q=0.5",
        "Accept-Language": "ar,en-US;q=0.8,en;q=0.7",
    }
    html = ""
    content_type = ""
    try:
        import httpx
        with httpx.Client(follow_redirects=True, timeout=httpx.Timeout(12.0, connect=5.0), headers=headers) as client:
            with client.stream("GET", clean_url) as resp:
                code = resp.status_code
                final_url = str(resp.url)
                if code in (401, 403):
                    return False, "denied"
                if code == 404:
                    return False, "not_found"
                if code >= 400:
                    return False, "service"
                if not allow_local and _host_is_local(urlsplit(final_url).hostname or ""):
                    return False, "blocked_host"
                content_type = (resp.headers.get("content-type") or "").lower()
                if content_type and not any(t in content_type for t in ("text/html", "application/xhtml", "text/plain", "application/xml", "text/xml")):
                    return False, "unsupported"
                data = bytearray()
                for chunk in resp.iter_bytes(chunk_size=32768):
                    data.extend(chunk)
                    if len(data) > MAX_PAGE_BYTES:
                        return False, "too_large"
                encoding = resp.encoding or "utf-8"
                html = bytes(data).decode(encoding, errors="replace")
    except ImportError:
        try:
            with requests.get(clean_url, headers=headers, timeout=(5, 12), stream=True, allow_redirects=True) as resp:
                code = resp.status_code
                if code in (401, 403):
                    return False, "denied"
                if code == 404:
                    return False, "not_found"
                if code >= 400:
                    return False, "service"
                if not allow_local and _host_is_local(urlsplit(resp.url).hostname or ""):
                    return False, "blocked_host"
                content_type = (resp.headers.get("content-type") or "").lower()
                if content_type and not any(t in content_type for t in ("text/html", "application/xhtml", "text/plain", "application/xml", "text/xml")):
                    return False, "unsupported"
                data = bytearray()
                for chunk in resp.iter_content(chunk_size=32768):
                    data.extend(chunk)
                    if len(data) > MAX_PAGE_BYTES:
                        return False, "too_large"
                html = bytes(data).decode(resp.encoding or "utf-8", errors="replace")
        except requests.exceptions.Timeout:
            return False, "timeout"
        except requests.exceptions.ConnectionError as error:
            text = str(error).lower()
            is_dns = any(s in text for s in ("name resolution", "failed to resolve", "getaddrinfo", "name or service not known"))
            return False, "dns" if is_dns else "network"
        except requests.exceptions.RequestException:
            return False, "network"
    except Exception as exc:
        text = f"{type(exc).__name__} {exc}".lower()
        if "timeout" in text:
            return False, "timeout"
        if any(s in text for s in ("name resolution", "failed to resolve", "getaddrinfo", "no address", "nodename")):
            return False, "dns"
        if "connect" in text or "network" in text or "proxy" in text:
            return False, "network"
        return False, "service"

    if not html.strip():
        return False, "empty"
    if "text/plain" in content_type:
        text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", " ", html)
        text = "\n".join(" ".join(line.split()) for line in text.splitlines() if line.strip())
        text = text[:max_chars].strip()
    else:
        text = _extract_main_text(html, max_chars)
    return (True, text) if text else (False, "empty")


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


REASON_TEXT = {
    "dns": ("تعذّر الوصول إلى عنوان الخدمة", "DNS lookup failed"),
    "timeout": ("انتهت مهلة الاتصال", "timed out"),
    "network": ("تعذّر الاتصال", "connection failed"),
    "challenge": ("طلبت الخدمة تحققًا من المتصفح", "browser verification required"),
    "denied": ("رفضت الخدمة الطلب", "access denied"),
    "rate_limited": ("بلغت الخدمة حد الطلبات", "rate limited"),
    "service": ("استجابة غير متوقعة", "unexpected response"),
    "unverified": ("لم تعد الخدمة بمصادر", "no sources returned"),
    "config": ("عنوان غير صالح", "invalid URL"),
    "no_results": ("لم تجد نتائج", "no results"),
    "missing": ("مكتبة البحث ddgs غير مثبتة", "ddgs library is not installed"),
    "invalid_url": ("الرابط غير صالح", "invalid URL"),
    "blocked_host": ("عنوان محلي غير مسموح", "local address blocked"),
    "not_found": ("الصفحة غير موجودة", "page not found"),
    "too_large": ("الصفحة أكبر من الحد", "page too large"),
    "unsupported": ("نوع المحتوى غير مدعوم", "unsupported content type"),
    "empty": ("الصفحة لا تحتوي نصاً", "page has no text"),
}


def reason_text(reason: str, lang: str = "ar") -> str:
    pair = REASON_TEXT.get(reason, REASON_TEXT["service"])
    return pair[0] if lang == "ar" else pair[1]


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
    title = "تعذّر التحقق عبر الإنترنت." if ar else "Could not verify on the web."
    detail = "; ".join(f"{name}: {reason_text(reason, lang)}" for name, reason in result.attempts)
    return f"{title}\n{detail}" if detail else title
