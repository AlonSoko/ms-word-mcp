"""A reference's data from the web, by its PMID or DOI, when the document, a
BibTeX file and the library on this computer do not have it.

PubMed's data comes from NCBI's Literature Citation Exporter, which answers
CSL-JSON; a DOI's from doi.org, which answers Crossref's CSL-JSON (its own
types and many fields of its own). Either is reduced to what Mendeley Cite
keeps in a citation's itemData. Only the PMID or DOI is sent.

Only on request (the tools' `online`), so nothing goes out unless asked.
"""

from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.parse
import urllib.request

PUBMED = "https://api.ncbi.nlm.nih.gov/lit/ctxp/v1/pubmed/?format=csl&id={}"
DOI = "https://doi.org/{}"
AGENT = "ms-word-mcp (Mendeley extension)"
TIMEOUT = 20

#: Crossref's types, as CSL names them.
TYPES = {"journal-article": "article-journal", "book-chapter": "chapter", "proceedings-article": "paper-conference",
         "posted-content": "article", "monograph": "book", "edited-book": "book", "reference-book": "book",
         "dissertation": "thesis", "report": "report", "dataset": "dataset", "book": "book"}
#: What itemData keeps.
KEEP = ("type", "title", "container-title", "container-title-short", "issued", "volume", "issue",
        "page", "DOI", "PMID", "PMCID", "ISSN", "ISBN", "URL", "publisher", "publisher-place",
        "edition", "author", "editor")


class Unavailable(LookupError):
    """The service could not be reached or does not know the reference."""


def tls_context() -> ssl.SSLContext:
    """Certificates checked by the operating system (truststore), as a browser
    checks them. On Windows that matters: Windows fetches a root certificate
    the first time its own TLS needs it, so Python's own check fails for a
    site whose root no Windows program has used yet ("self-signed
    certificate in certificate chain", seen for api.ncbi.nlm.nih.gov)."""
    try:
        import truststore
    except ImportError:
        return ssl.create_default_context()
    return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)


def _get(url: str, accept: str | None = None) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": AGENT, **({"Accept": accept} if accept else {})})
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT, context=tls_context()) as r:  # noqa: S310 - fixed https hosts
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        raise Unavailable(f"{urllib.parse.urlsplit(url).netloc} answered {exc.code}") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise Unavailable(f"{urllib.parse.urlsplit(url).netloc} could not be reached ({exc})") from exc
    except ValueError as exc:
        raise Unavailable(f"{urllib.parse.urlsplit(url).netloc} answered something that is not JSON") from exc


def _person(p: dict) -> dict:
    if p.get("literal") and not p.get("family"):
        return {"literal": p["literal"]}
    return {"family": p.get("family", ""), "given": p.get("given", ""), "parse-names": False,
            "dropping-particle": "", "non-dropping-particle": ""}


def to_item(data: dict, source: str) -> dict:
    """CSL-JSON from NCBI or Crossref as Mendeley Cite keeps a reference."""
    item: dict = {}
    for key in KEEP:
        value = data.get(key)
        if value in (None, "", [], {}):
            continue
        if isinstance(value, list) and key in ("container-title", "title", "ISSN", "ISBN", "URL", "publisher"):
            value = value[0] if value else ""
        if key in ("author", "editor"):
            value = [_person(p) for p in value]
        item[key] = value
    if source == "doi.org":
        item["type"] = TYPES.get(data.get("type", ""), data.get("type") or "article-journal")
        if "issued" not in item:
            for alt in ("published-print", "published-online", "published"):
                if data.get(alt):
                    item["issued"] = data[alt]
                    break
        if not item.get("container-title-short") and data.get("short-container-title"):
            item["container-title-short"] = data["short-container-title"][0]
    if "PMID" in item:
        item["PMID"] = str(item["PMID"])
    if not item.get("title"):
        raise Unavailable(f"{source} gave no title for it")
    return item


def fetch(kind: str, value: str) -> tuple[dict, str]:
    """(itemData, where it came from) for a PMID or DOI, or Unavailable."""
    if kind == "pmid":
        data = _get(PUBMED.format(urllib.parse.quote(value)))
        if not isinstance(data, dict) or not data.get("title"):
            raise Unavailable(f"PubMed has no record {value}")
        return to_item(data, "PubMed"), "PubMed"
    if kind == "doi":
        data = _get(DOI.format(urllib.parse.quote(value, safe="/")), "application/vnd.citationstyles.csl+json")
        return to_item(data, "doi.org"), "doi.org"
    raise Unavailable("only a PMID or a DOI can be looked up online")
