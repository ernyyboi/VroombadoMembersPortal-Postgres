"""Best-effort public social profile photo discovery.

Social sites can require authentication or block automated requests, so callers
must always handle a missing photo. Never fetch arbitrary user-supplied hosts.
"""

from html.parser import HTMLParser
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin, urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener


PROFILE_HOSTS = {
    "Facebook": {"facebook.com", "www.facebook.com", "m.facebook.com"},
    "TikTok": {"tiktok.com", "www.tiktok.com", "m.tiktok.com"},
    "Instagram": {"instagram.com", "www.instagram.com"},
}
IMAGE_DOMAINS = (
    "facebook.com", "fbcdn.net", "instagram.com", "cdninstagram.com",
    "tiktok.com", "tiktokcdn.com", "tiktokcdn-us.com", "muscdn.com",
    "byteoversea.com", "ibytedtos.com",
)


def _safe_parts(url):
    if not isinstance(url, str) or not url or len(url) > 2048:
        return None
    if any(ord(char) <= 32 or ord(char) == 127 for char in url) or "\\" in url:
        return None
    try:
        parts = urlsplit(url)
        if (parts.scheme.lower() != "https" or not parts.hostname or parts.username
                or parts.password or parts.port not in (None, 443)):
            return None
        return parts
    except ValueError:
        return None


def validate_creator_url(platform, url):
    parts = _safe_parts(url)
    if not parts or parts.hostname.lower() not in PROFILE_HOSTS.get(platform, set()):
        return ""
    if not parts.path or parts.path == "/":
        return ""
    return url


def valid_photo_url(url):
    parts = _safe_parts(url)
    if not parts:
        return False
    hostname = parts.hostname.lower()
    return any(hostname == domain or hostname.endswith("." + domain) for domain in IMAGE_DOMAINS)


class _PhotoParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.images = []

    def handle_starttag(self, tag, attrs):
        if tag.lower() != "meta":
            return
        values = {key.lower(): value for key, value in attrs if key and value}
        if (values.get("property", "").lower() in ("og:image", "og:image:url")
                or values.get("name", "").lower() in ("twitter:image", "twitter:image:src")):
            self.images.append(values.get("content", ""))


class _NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def fetch_creator_photo(platform, url):
    """Fetch only an allowlisted profile page, then return a trusted HTTPS image URL."""
    if not validate_creator_url(platform, url):
        return ""
    opener = build_opener(_NoRedirect())
    for _ in range(3):
        try:
            request = Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; VroombadoPortal/1.0)", "Accept": "text/html"})
            with opener.open(request, timeout=4) as response:
                if response.headers.get_content_type() != "text/html":
                    return ""
                html = response.read(256 * 1024).decode("utf-8", errors="replace")
            parser = _PhotoParser()
            parser.feed(html)
            for image in parser.images:
                if not image:
                    continue
                image = urljoin(url, image)
                if valid_photo_url(image):
                    return image
            return ""
        except HTTPError as exc:
            if exc.code not in (301, 302, 303, 307, 308):
                return ""
            redirected = urljoin(url, exc.headers.get("Location", ""))
            if not validate_creator_url(platform, redirected) or redirected == url:
                return ""
            url = redirected
        except (URLError, OSError, ValueError):
            return ""
    return ""