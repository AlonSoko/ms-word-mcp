"""Mendeley's web API, as the signed-in user: the library, groups, the catalog.

The user registers an app at dev.mendeley.com (its id and secret go in
~/.config/ms-word-mcp/mendeley-app.json, or WORD_MENDELEY_CLIENT_ID and
WORD_MENDELEY_CLIENT_SECRET) with the redirect URL
http://localhost:8642/mendeley/callback. Signing in is OAuth 2's
authorization code flow: the browser opens Mendeley's page, the user
approves, Mendeley sends the code to that address, where this listens once.
The access token lasts an hour; the refresh token renews it. Both are kept
in ~/.config/ms-word-mcp/mendeley-token.json, readable by the user only.
"""

from __future__ import annotations

import base64
import http.server
import json
import os
import secrets
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

API = "https://api.mendeley.com"
AUTHORIZE, TOKEN = f"{API}/oauth/authorize", f"{API}/oauth/token"
PORT = 8642
REDIRECT = f"http://localhost:{PORT}/mendeley/callback"
CONFIG = os.path.join(os.path.expanduser("~"), ".config", "ms-word-mcp")
APP_FILE = os.path.join(CONFIG, "mendeley-app.json")
TOKEN_FILE = os.path.join(CONFIG, "mendeley-token.json")
SIGN_IN_WAIT = 300
#: Mendeley's API is behind Cloudflare, which refuses Python's default client name
#: ("Error 1010: access denied ... based on your browser's signature", measured).
AGENT = "ms-word-mcp-mendeley/0.1"


class NotSignedIn(RuntimeError):
    """No app, or no token: what to do, said."""


class ApiError(RuntimeError):
    """Mendeley's API answered an error, or could not be reached."""


def no_app() -> NotSignedIn:
    """Reading the library online is opt-in: it needs a Mendeley app of the user's own."""
    return NotSignedIn(
        "Reading the Mendeley library online needs a Mendeley app of your own (ms-word-mcp has none "
        "built in): register one at https://dev.mendeley.com/myapps.html with the redirect URL "
        f"{REDIRECT}, and put its id in WORD_MENDELEY_CLIENT_ID or in {APP_FILE} "
        '({"client_id": "..."}). The id alone signs in for an hour at a time; with the app\'s secret '
        "too (WORD_MENDELEY_CLIENT_SECRET, or client_secret in that file) it stays signed in. "
        "Without an app, the library on this computer (Mendeley Reference Manager's), BibTeX files, "
        "and DOI and PubMed lookups still work.")


def credentials() -> tuple[str, str]:
    cid, secret = os.environ.get("WORD_MENDELEY_CLIENT_ID"), os.environ.get("WORD_MENDELEY_CLIENT_SECRET")
    if not (cid and secret) and os.path.isfile(APP_FILE):
        with open(APP_FILE, encoding="utf-8") as fh:
            data = json.load(fh)
        cid, secret = cid or str(data.get("client_id") or ""), secret or str(data.get("client_secret") or "")
    if not (cid and secret):
        raise no_app()
    return cid, secret


def _private_write(path: str, data: dict) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as fh:
        json.dump(data, fh)
    os.chmod(path, 0o600)


def _token_request(fields: dict) -> dict:
    from .online import tls_context

    cid, secret = credentials()
    req = urllib.request.Request(TOKEN, data=urllib.parse.urlencode(fields).encode(), headers={
        "Authorization": "Basic " + base64.b64encode(f"{cid}:{secret}".encode()).decode(),
        "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json",
        "User-Agent": AGENT})
    try:
        with urllib.request.urlopen(req, timeout=30, context=tls_context()) as r:  # noqa: S310
            tok = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", "replace")[:300]
        raise ApiError(f"Mendeley refused the sign-in ({exc.code}: {body})") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise ApiError(f"Mendeley could not be reached ({exc})") from exc
    tok["expires_at"] = time.time() + int(tok.get("expires_in", 3600)) - 60
    _private_write(TOKEN_FILE, tok)
    return tok


#: The implicit flow's token comes after "#" in the callback's address, which a
#: browser never sends to a server: this page sends it on to the listener.
_FRAGMENT_PAGE = """<!doctype html><meta charset="utf-8"><title>ms-word-mcp</title>
<p id="m">Finishing the Mendeley sign-in...</p>
<script>
var h = window.location.hash.replace(/^#/, "");
if (h) { window.location.replace("/mendeley/fragment?" + h); }
else { document.getElementById("m").textContent = "Mendeley gave no token. Try again from the tool."; }
</script>"""


def client_id() -> str:
    """The app's id, which is all the implicit flow needs (no secret): the one set
    (WORD_MENDELEY_CLIENT_ID, or the app file). None is built in: without one,
    NotSignedIn says how to register an app."""
    cid = os.environ.get("WORD_MENDELEY_CLIENT_ID")
    if not cid and os.path.isfile(APP_FILE):
        with open(APP_FILE, encoding="utf-8") as fh:
            cid = str(json.load(fh).get("client_id") or "")
    if not cid:
        raise no_app()
    return cid


#: The sign-in waiting for the browser, if any: a new one stops it.
_SIGN_IN: dict = {"stop": None}
_SIGN_IN_LOCK = threading.Lock()


def sign_in(open_browser=None, implicit: bool | None = None) -> dict:
    """Sign in, start to end: (the token). With the app's secret, OAuth's
    authorization code flow (a refresh token keeps it signed in); without it
    (or `implicit`), the implicit flow: the app's id only, a token for an hour."""
    import webbrowser

    if implicit is None:
        try:
            credentials()
            implicit = False
        except NotSignedIn:
            implicit = True
    cid = client_id() if implicit else credentials()[0]
    state = secrets.token_urlsafe(24)
    got: dict = {}

    class Callback(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            url = urllib.parse.urlsplit(self.path)
            if url.path == "/mendeley/callback" and implicit and not url.query:
                self._page(_FRAGMENT_PAGE)  # the token is in the fragment: the page sends it on
                return
            if url.path not in ("/mendeley/callback", "/mendeley/fragment"):
                self.send_response(404); self.end_headers()
                return
            q = urllib.parse.parse_qs(url.query)
            got.update({k: v[0] for k, v in q.items()})
            ok = got.get("state") == state and ("access_token" in got if implicit else "code" in got)
            self._page("<p>Signed in to Mendeley for ms-word-mcp. You can close this tab.</p>" if ok else
                       "<p>The sign-in did not complete. Try again from the tool.</p>")

        def _page(self, html):
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(html.encode())

        def log_message(self, *a):
            pass

    stop = threading.Event()
    with _SIGN_IN_LOCK:  # a sign-in still waiting (one given up on) is stopped: this one takes its place
        if _SIGN_IN["stop"] is not None:
            _SIGN_IN["stop"].set()
        _SIGN_IN["stop"] = stop
    for attempt in range(5):  # the one stopped lets the port go within a second
        try:
            server = http.server.HTTPServer(("127.0.0.1", PORT), Callback)
            break
        except OSError as exc:
            if attempt == 4:
                raise ApiError(f"Port {PORT} is taken ({exc}): the sign-in listens there for Mendeley's "
                               "answer") from exc
            time.sleep(0.5)
    server.timeout = 1
    url = AUTHORIZE + "?" + urllib.parse.urlencode(
        {"client_id": cid, "redirect_uri": REDIRECT, "response_type": "token" if implicit else "code",
         "scope": "all", "state": state})
    (open_browser or webbrowser.open)(url)
    deadline = time.time() + SIGN_IN_WAIT
    try:
        while not got and time.time() < deadline and not stop.is_set():
            server.handle_request()
    finally:
        server.server_close()
        with _SIGN_IN_LOCK:
            if _SIGN_IN["stop"] is stop:
                _SIGN_IN["stop"] = None
    if not got and stop.is_set():
        raise ApiError("A newer sign-in took this one's place")
    if not got:
        raise ApiError(f"No answer from Mendeley within {SIGN_IN_WAIT // 60} minutes: the sign-in was not approved")
    if got.get("state") != state:
        raise ApiError("Mendeley's answer did not carry this sign-in's state: refused")
    if implicit:
        if "access_token" not in got:
            raise ApiError(f"Mendeley did not approve the sign-in ({got.get('error', 'no token')})")
        tok = {"access_token": got["access_token"], "token_type": got.get("token_type", "bearer"),
               "flow": "implicit", "expires_at": time.time() + int(got.get("expires_in", 3600)) - 60}
        _private_write(TOKEN_FILE, tok)
        _LIBRARY.clear()  # perhaps another account: what was kept of the last one is not its
        return tok
    if "code" not in got:
        raise ApiError(f"Mendeley did not approve the sign-in ({got.get('error', 'no code')})")
    tok = _token_request({"grant_type": "authorization_code", "code": got["code"], "redirect_uri": REDIRECT})
    _LIBRARY.clear()
    return tok


def access_token() -> str:
    if not os.path.isfile(TOKEN_FILE):
        raise NotSignedIn("Not signed in to Mendeley: word_mendeley_sign_in opens the browser for it.")
    with open(TOKEN_FILE, encoding="utf-8") as fh:
        tok = json.load(fh)
    if time.time() >= tok.get("expires_at", 0):
        if not tok.get("refresh_token"):
            raise NotSignedIn("The Mendeley sign-in has expired (it lasts an hour without the app's secret): "
                              "word_mendeley_sign_in again.")
        tok = _token_request({"grant_type": "refresh_token", "refresh_token": tok["refresh_token"],
                              "redirect_uri": REDIRECT})
    return tok["access_token"]


def get(path: str, params: dict | None = None, accept: str = "application/json", raw: bool = False):
    """A GET as the signed-in user: (the JSON, the next page's URL or None)."""
    from .online import tls_context

    url = path if path.startswith("http") else API + path + ("?" + urllib.parse.urlencode(params) if params else "")
    for attempt in (1, 2):
        req = urllib.request.Request(url, headers={"Authorization": f"Bearer {access_token()}", "Accept": accept,
                                                   "User-Agent": AGENT})
        try:
            with urllib.request.urlopen(req, timeout=30, context=tls_context()) as r:  # noqa: S310
                body = r.read().decode("utf-8")
                nxt = None
                for part in (r.headers.get("Link") or "").split(","):
                    if 'rel="next"' in part:
                        nxt = part.split(";")[0].strip(" <>")
                return (body if raw else json.loads(body)), nxt
        except urllib.error.HTTPError as exc:
            if exc.code == 401 and attempt == 1 and os.path.isfile(TOKEN_FILE):
                with open(TOKEN_FILE, encoding="utf-8") as fh:
                    tok = json.load(fh)
                tok["expires_at"] = 0  # renew, then once more
                _private_write(TOKEN_FILE, tok)
                continue
            raise ApiError(f"Mendeley answered {exc.code} for {path}: "
                           f"{exc.read().decode('utf-8', 'replace')[:200]}") from exc
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            raise ApiError(f"Mendeley could not be reached ({exc})") from exc
    raise ApiError("unreachable")


def get_all(path: str, params: dict, accept: str) -> list:
    out, nxt = [], None
    page, nxt = get(path, params, accept)
    out += page
    while nxt:
        page, nxt = get(nxt, None, accept)
        out += page
    return out


# -- the library's documents as Mendeley Cite cites them --------------------------------------

#: Mendeley's document types, as CSL's (Mendeley Cite's `bg`).
TYPES = {"bill": "bill", "book": "book", "book_section": "chapter", "case": "legal_case",
         "computer_program": "article", "conference_proceedings": "paper-conference",
         "encyclopedia_article": "entry-encyclopedia", "film": "motion_picture", "generic": "article",
         "hearing": "speech", "journal": "article-journal", "magazine_article": "article-magazine",
         "newspaper_article": "article-newspaper", "patent": "patent", "report": "report",
         "statute": "legislation", "television_broadcast": "broadcast", "thesis": "thesis",
         "web_page": "webpage", "working_paper": "report"}
#: Name particles (Mendeley Cite's `Cg`): "van der" of a family name, "de" after a given one.
PARTICLES = ["al", "auf den", "ben", "bin", "d'", "da", "das", "de", "del", "dela", "della", "dello", "den",
             "der", "des", "di", "do", "dos", "du", "el", "il", "in de", "in het", "in 't", "l'", "la", "las",
             "le", "les", "lo", "lou", "mac", "op de", "pietro", "saint", "sainte", "sen", "st.", "ste.", "te",
             "ten", "ter", "uit de", "uit den", "v", "v.", "van", "vande", "van de", "vanden", "van den",
             "vander", "van der", "van het", "vd", "v.d.", "ver", "vom", "von", "von dem", "von der",
             "von zu", "zum", "zur"]
_WHOLE = ("book", "report", "thesis", "working_paper")


def _person(p: dict) -> dict:
    """A Mendeley author as Mendeley Cite makes it (its `xg`): particles split off."""
    family, given = p.get("last_name") or "", p.get("first_name") or ""
    low_g, low_f = given.lower(), family.lower()
    drop = next((given[len(given) - len(x):] for x in sorted(PARTICLES, key=len, reverse=True)
                 if given and low_g.endswith(" " + x)), "")
    nondrop = next((family[:len(x)] for x in sorted(PARTICLES, key=len, reverse=True)
                    if family and low_f.startswith(x + " ")), "")
    if drop:
        given = given[:len(given) - len(drop)].strip() if len(given) > len(drop) else ""
    if nondrop:
        family = family[len(nondrop):].strip()
    return {"family": family, "given": given, "parse-names": False, "dropping-particle": drop,
            "non-dropping-particle": nondrop}


def _short(journal: str | None) -> str | None:
    """The journal's abbreviation from Mendeley Cite's list, as its mapping sets it."""
    if not journal:
        return None
    from . import render

    try:
        return render.abbreviated({"container-title": journal}, render.abbreviations())["container-title-short"]
    except render.Unavailable:
        return None


def to_item(d: dict) -> dict:
    """A document of the API as Mendeley Cite's itemData (its `Lg`), the empty left out."""
    import datetime

    ids = d.get("identifiers") or {}
    date = [x for x in (d.get("year"), d.get("month"), d.get("day")) if x] if d.get("year") else []
    accessed = None
    if d.get("accessed"):
        try:
            t = datetime.date.fromisoformat(str(d["accessed"])[:10])
            accessed = {"date-parts": [[t.year, t.month, t.day]]}
        except ValueError:
            pass
    place = ", ".join(x for x in (d.get("city"), d.get("country")) if x) or None
    whole = d.get("type") in _WHOLE
    fields = [
        ("type", TYPES.get(d.get("type"))), ("id", d.get("id")), ("title", d.get("title")),
        ("groupId", d.get("group_id")), ("author", [_person(p) for p in d.get("authors") or []] or None),
        ("number", d.get("revision")), ("collection-title", d.get("series")), ("title-short", d.get("short_title")),
        ("container-title", d.get("source")), ("container-title-short", _short(d.get("source"))),
        ("chapter-number", d.get("chapter")), ("accessed", accessed),
        ("editor", [_person(p) for p in d.get("editors") or []] or None),
        ("translator", [_person(p) for p in d.get("translators") or []] or None),
        ("DOI", ids.get("doi")), ("ISBN", ids.get("isbn")), ("ISSN", ids.get("issn")), ("PMID", ids.get("pmid")),
        ("URL", (d.get("websites") or [None])[0]), ("issued", {"date-parts": [date]} if date else None),
        ("publisher-place", place), ("page", None if whole else d.get("pages")),
        ("number-of-pages", d.get("pages") if whole else None), ("language", d.get("language")),
        ("abstract", d.get("abstract")), ("edition", d.get("edition")),
        ("genre", d.get("user_context") if d.get("type") == "thesis" else d.get("genre")),
        ("publisher", d.get("institution") if d.get("type") == "thesis" else d.get("publisher")),
        ("issue", d.get("issue")), ("volume", d.get("volume")),
    ]
    return {k: v for k, v in fields if v not in (None, "", [])}


DOCUMENT = "application/vnd.mendeley-document.1+json"
_LIBRARY: dict = {}
KEEP_FOR = 600


def documents(group: str | None = None) -> list[dict]:
    """The library's documents (a group's, given its id), kept ten minutes."""
    key = group or "me"
    kept = _LIBRARY.get(key)
    if kept and time.time() - kept[0] < KEEP_FOR:
        return kept[1]
    params = {"view": "all", "limit": 500}
    if group:
        params["group_id"] = group
    docs = get_all("/documents", params, DOCUMENT)
    _LIBRARY[key] = (time.time(), docs)
    return docs


def groups() -> list[dict]:
    return get_all("/groups/v2", {"limit": 500}, "application/vnd.mendeley-group-list+json")


def find_group(name_or_id: str) -> dict:
    found = groups()
    for g in found:
        if name_or_id in (g.get("id"), g.get("name")) or (g.get("name") or "").lower() == name_or_id.lower():
            return g
    names = ", ".join(g.get("name", "") for g in found) or "none"
    raise ApiError(f"No Mendeley group '{name_or_id}' (the groups are: {names})")
