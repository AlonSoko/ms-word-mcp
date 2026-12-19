"""The README and its translations say the same things.

They are kept by hand, and a change made in one language is easily left out
of the others. What can be compared without reading the prose is pinned
here: the language bar, the headings, the settings and tools they name, the
links, and that the Hebrew and Arabic ones read right to left. The tool count in each is
checked in test_server.py.
"""

import re
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
BLOB = "https://github.com/ykuwai/ms-word-mcp/blob/main/"

# Every README, English first. The others are translations of it. The
# English one links with whole URLs, since PyPI shows it too.
READMES = {
    "en": "README.md",
    "ja": "i18n/README.ja.md",
    "zh-CN": "i18n/README.zh-CN.md",
    "yue": "i18n/README.yue.md",
    "es": "i18n/README.es.md",
    "pt-BR": "i18n/README.pt-BR.md",
    "fr": "i18n/README.fr.md",
    "it": "i18n/README.it.md",
    "de": "i18n/README.de.md",
    "ru": "i18n/README.ru.md",
    "he": "i18n/README.he.md",
    "ar": "i18n/README.ar.md",
}
# The ones that read right to left.
RTL = ["he", "ar"]
TRANSLATIONS = [lang for lang in READMES if lang != "en"]


def text(lang):
    return (ROOT / READMES[lang]).read_text(encoding="utf-8")


def outside_code(body):
    return re.sub(r"^```.*?^```", "", body, flags=re.MULTILINE | re.DOTALL)


def test_every_readme_in_the_folder_is_listed():
    found = {f"i18n/{p.name}" for p in (ROOT / "i18n").glob("README.*.md")}
    assert found == set(READMES.values()) - {"README.md"}


@pytest.mark.parametrize("lang", sorted(READMES))
def test_each_has_the_same_language_bar(lang):
    """Each opens with every language, written in its own script with its
    code, linking the others and naming itself in bold."""
    body = text(lang)
    for other, path in READMES.items():
        if other == lang:
            assert f"({other})</strong>" in body, f"{READMES[lang]} does not name itself"
        else:
            assert f'href="{BLOB}{path}"' in body, f"{READMES[lang]} does not link {path}"
            assert f"({other})</a>" in body, f"{READMES[lang]} does not give {other}'s code"


def _levels(body):
    return [len(m) for m in re.findall(r"^(#+) ", outside_code(body), re.MULTILINE)]


@pytest.mark.parametrize("lang", TRANSLATIONS)
def test_each_has_the_same_headings_in_the_same_order(lang):
    """The same sections at the same levels, one after another as in English."""
    assert _levels(text(lang)) == _levels(text("en"))


@pytest.mark.parametrize("lang", TRANSLATIONS)
def test_every_setting_and_tool_in_the_english_readme_is_in_the_others(lang):
    english, other = text("en"), text(lang)
    for pattern in (r"\bWORD_[A-Z_]+\b", r"\bword_[a-z_]+\b"):
        missing = set(re.findall(pattern, english)) - set(re.findall(pattern, other))
        assert not missing, f"{READMES[lang]} does not name {sorted(missing)}"


def _anchors(body):
    """The ids a link inside the page can reach: explicit ones, and the ones
    GitHub gives headings (lower case, punctuation and emoji dropped, spaces
    as hyphens)."""
    ids = set(re.findall(r'id="([^"]+)"', body))
    for heading in re.findall(r"^#{1,6} (.+)$", outside_code(body), re.MULTILINE):
        slug = re.sub(r"[^\w\- ]", "", heading.strip().lower()).replace(" ", "-")
        ids.add(slug)
    return ids


@pytest.mark.parametrize("lang", sorted(READMES))
def test_links_inside_the_page_reach_a_place_in_it(lang):
    body = text(lang)
    ids = _anchors(body)
    for anchor in re.findall(r"\]\(#([^)]+)\)", body):
        assert anchor in ids, f"{READMES[lang]} links to #{anchor}, which it does not have"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_links_into_the_repository_reach_a_file(lang):
    for path in re.findall(re.escape(BLOB) + r"([^\s\"')#]+)", text(lang)):
        assert (ROOT / path).exists(), f"{READMES[lang]} links to {path}"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_relative_links_reach_a_file(lang):
    folder = (ROOT / READMES[lang]).parent
    for target in re.findall(r"\]\(([^)#\s]+)(?:#[^)]*)?\)", outside_code(text(lang))):
        if "://" in target or target.startswith("mailto:"):
            continue
        assert (folder / target).resolve().exists(), f"{READMES[lang]} links to {target}"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_code_blocks_are_closed(lang):
    assert len(re.findall(r"^```", text(lang), re.MULTILINE)) % 2 == 0


@pytest.mark.parametrize("lang", RTL)
def test_right_to_left_readmes_read_right_to_left(lang):
    body = text(lang)
    assert body.count('<div dir="rtl">') == 1
    assert body.rstrip().endswith("</div>")
    # Markdown inside an HTML block needs a blank line on each side.
    assert '<div dir="rtl">\n\n' in body and "\n\n</div>" in body


@pytest.mark.parametrize("lang", RTL)
def test_inline_code_that_starts_or_ends_with_punctuation_reads_left_to_right(lang):
    """In a right-to-left paragraph, punctuation at the edge of a code span
    takes the paragraph's direction: `{"tool": ...}` shows as `{ "tool"...`,
    and `"$prev.key"` as `prev.key$`. A left-to-right mark (U+200E) on each
    side keeps it in order: GitHub's file view drops markup such as
    <span dir="ltr"> and <bdi>. Code blocks need nothing: GitHub gives them
    dir="auto"."""
    body = outside_code(text(lang))
    for span in re.finditer(r"(?<![`\w])`([^`\n]+)`(?!`)", body):
        code = span.group(1)
        if code[0].isalnum() and code[-1].isalnum():
            continue
        assert body[span.start() - 1:span.start()] == "\u200e" == body[span.end():span.end() + 1], code


def test_each_shows_the_same_demo_video():
    """The demo plays from a GitHub upload link on a line of its own; the
    file itself is assets/demo/."""
    pattern = r"^https://github\.com/user-attachments/assets/[0-9a-f-]+$"
    links = {lang: re.findall(pattern, text(lang), re.MULTILINE) for lang in READMES}
    assert len(links["en"]) == 1
    assert all(found == links["en"] for found in links.values()), links
    assert list((ROOT / "assets" / "demo").glob("*.mp4"))
