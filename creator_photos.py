"""Best-effort public social profile photo discovery.

Social sites can require authentication or block automated requests, so callers
must always handle a missing photo. Never fetch arbitrary user-supplied hosts.
"""

from html.parser import HTMLParser
import re
from urllib.error import HTTPError, URLError
from urllib.parse import unquote, urljoin, urlsplit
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


_RESERVED_PATHS = {
    "Facebook": {"share", "sharer", "profile.php", "pages", "people", "groups", "watch", "reel", "reels", "photo", "photos", "posts", "story.php", "login.php", "login", "help"},
    "Instagram": {"p", "reel", "reels", "stories", "explore", "accounts", "direct", "about"},
    "TikTok": {"share", "video", "tag", "music", "discover", "login"},
}


def username_from_url(platform, url):
    """Return a username only for an unambiguous platform profile URL."""
    if not validate_creator_url(platform, url):
        return ""
    segments = [unquote(segment) for segment in urlsplit(url).path.split("/") if segment]
    if len(segments) != 1:
        return ""
    segment = segments[0]
    if platform == "TikTok":
        if not segment.startswith("@"):
            return ""
        segment = segment[1:]
    if segment.lower() in _RESERVED_PATHS.get(platform, set()):
        return ""
    if not re.fullmatch(r"[A-Za-z0-9._]{1,100}", segment) or segment.isdigit():
        return ""
    return "@" + segment


class _CanonicalParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.urls = []

    def handle_starttag(self, tag, attrs):
        values = {key.lower(): value for key, value in attrs if key and value}
        if tag.lower() == "link" and "canonical" in values.get("rel", "").lower().split():
            self.urls.append(values.get("href", ""))
        if tag.lower() == "meta" and values.get("property", "").lower() == "og:url":
            self.urls.append(values.get("content", ""))


def fetch_creator_username(platform, url):
    """Resolve public Facebook share URLs when possible; never guess share IDs."""
    username = username_from_url(platform, url)
    if username or platform != "Facebook" or not validate_creator_url(platform, url):
        return username
    if not urlsplit(url).path.lower().startswith("/share/"):
        return ""
    opener = build_opener(_NoRedirect())
    for _ in range(3):
        try:
            request = Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; VroombadoPortal/1.0)", "Accept": "text/html"})
            with opener.open(request, timeout=4) as response:
                if response.headers.get_content_type() != "text/html":
                    return ""
                html = response.read(256 * 1024).decode("utf-8", errors="replace")
            parser = _CanonicalParser()
            parser.feed(html)
            for candidate in parser.urls:
                username = username_from_url(platform, urljoin(url, candidate))
                if username:
                    return username
            return ""
        except HTTPError as exc:
            if exc.code not in (301, 302, 303, 307, 308):
                return ""
            redirected = urljoin(url, exc.headers.get("Location", ""))
            if not validate_creator_url(platform, redirected) or redirected == url:
                return ""
            username = username_from_url(platform, redirected)
            if username:
                return username
            url = redirected
        except (URLError, OSError, ValueError):
            return ""
    return ""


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


class _ProfileTitleParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.title = ""

    def handle_starttag(self, tag, attrs):
        if tag.lower() != "meta":
            return
        values = {key.lower(): value for key, value in attrs if key and value}
        if values.get("property", "").lower() == "og:title":
            self.title = values.get("content", "")


def profile_name_from_title(platform, title):
    """Normalize public profile metadata without treating login prompts as names."""
    if not isinstance(title, str) or any(ord(char) < 32 or ord(char) == 127 for char in title):
        return ""
    title = " ".join(title.split())
    if platform == "Instagram":
        match = re.fullmatch(r"(.+?)\s*\(@[A-Za-z0-9._]+\)\s*(?:[•|].*)?", title)
        if not match:
            return ""
        title = match.group(1).strip()
    elif platform == "TikTok":
        match = re.fullmatch(r"(.+?)\s*\(@[A-Za-z0-9._]+\)\s*(?:[|•].*)?", title)
        if not match:
            return ""
        title = match.group(1).strip()
    elif platform == "Facebook":
        title = re.sub(r"\s*\|\s*Facebook\s*$", "", title, flags=re.IGNORECASE).strip()
    else:
        return ""
    if not title or len(title) > 100 or any(ord(char) < 32 or ord(char) == 127 for char in title):
        return ""
    if title.casefold() in {"facebook", "instagram", "tiktok", "log in", "login", "sign up", "log into facebook", "facebook - log in or sign up", "log in or sign up to view", "log in to facebook", "facebook login"}:
        return ""
    return title


def fetch_creator_profile_name(platform, url):
    """Read an available profile name; never follow redirects outside the platform."""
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
            # Only trust titles for recognizable profiles, not posts or share pages.
            if not username_from_url(platform, url):
                if platform != "Facebook" or not urlsplit(url).path.lower().startswith("/share/"):
                    return ""
                canonical = _CanonicalParser()
                canonical.feed(html)
                if not any(username_from_url(platform, urljoin(url, candidate)) for candidate in canonical.urls):
                    return ""
            parser = _ProfileTitleParser()
            parser.feed(html)
            return profile_name_from_title(platform, parser.title)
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