"""
Prepare Blogger / Word-exported HTML for reliable MS Word HTML→DOCX conversion.
Fixes: ÂÂÂ nbsp artifacts, mso-list markers, theme color → wrong heading color.
"""
from __future__ import annotations

import os
import re
import tempfile
from pathlib import Path

from bs4 import BeautifulSoup, Comment, Tag

# Word theme accent6 (orange title) — explicit hex so Word does not remap theme
THEME_ACCENT6_HEX = "#E36C0A"

MSO_LIST_IF_RE = re.compile(
    r"<!--\[if !supportLists\]-->.*?<!--\[endif\]-->",
    re.I | re.DOTALL,
)
MSO_LIST_SUPPORT_RE = re.compile(
    r"<!--\[if supportLists\]-->.*?<!--\[endif\]-->",
    re.I | re.DOTALL,
)
O_P_TAG_RE = re.compile(r"<o:p>.*?</o:p>", re.I | re.DOTALL)
MSO_IGNORE_SPAN_RE = re.compile(
    r'<span[^>]*style="[^"]*mso-list:\s*Ignore[^"]*"[^>]*>.*?</span>',
    re.I | re.DOTALL,
)
LIST_MARKER_IN_BLOCK_RE = re.compile(
    r"mso-list:\s*Ignore[^>]*>(.*?)</span>",
    re.I | re.DOTALL,
)
THEME_STYLE_RE = re.compile(
    r"mso-themecolor:\s*[^;]+;?"
    r"|mso-themeshade:\s*[^;]+;?"
    r"|mso-themetint:\s*[^;]+;?"
    r"|mso-themefont:\s*[^;]+;?",
    re.I,
)
MULTI_NBSP_RE = re.compile(r"(?:\u00a0|&nbsp;){2,}", re.I)


def _read_html(path: str) -> str:
    raw = Path(path).read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _plain_marker_text(html_fragment: str) -> str:
    plain = re.sub(r"<[^>]+>", "", html_fragment)
    plain = plain.replace("\u00a0", " ").replace("&nbsp;", " ")
    return re.sub(r"\s+", " ", plain).strip()


def _color_from_html_fragment(html_fragment: str) -> str | None:
    match = re.search(r"color:\s*([^;\"'>]+)", html_fragment, re.I)
    if not match:
        return None
    color = match.group(1).strip()
    if color.lower() in ("windowtext", "auto", "inherit"):
        return None
    return color


def _list_marker_replacement(block_html: str) -> str:
    """
    Convert Word list fallback block to visible marker text.
    Numbered/letter lists keep their prefix with the same color as the list item.
    """
    match = LIST_MARKER_IN_BLOCK_RE.search(block_html)
    if not match:
        return ""
    marker = _plain_marker_text(match.group(1))
    if re.fullmatch(r"\d+\.", marker):
        text = f"{marker} "
    elif re.fullmatch(r"[a-z]\.", marker, re.I):
        text = f"{marker} "
    else:
        return ""

    color = _color_from_html_fragment(block_html)
    if color:
        return f'<span style="color: {color}; font-weight: bold;">{text}</span>'
    return text


def _strip_word_list_markers(html: str) -> str:
    html = MSO_LIST_IF_RE.sub(lambda m: _list_marker_replacement(m.group(0)), html)
    html = MSO_LIST_SUPPORT_RE.sub("", html)
    html = MSO_IGNORE_SPAN_RE.sub("", html)
    return html


def _clean_style(style: str) -> str:
    if not style:
        return style
    cleaned = THEME_STYLE_RE.sub("", style)
    cleaned = re.sub(r"\s+", " ", cleaned)
    cleaned = re.sub(r";\s*;", ";", cleaned)
    return cleaned.strip(" ;")


def _ensure_title_orange(style: str) -> str:
    """Keep explicit orange when theme accent6 was used."""
    lower = style.lower()
    if "mso-themecolor" in lower or "accent6" in lower or "#e36c0a" in lower.replace(" ", ""):
        if "color:" not in lower:
            style = f"color: {THEME_ACCENT6_HEX}; " + style
    return style


def _normalize_nbsp_text(text: str) -> str:
    if not text:
        return text
    text = text.replace("\u00a0", " ")
    text = MULTI_NBSP_RE.sub(" ", text)
    return text


def _replace_images_with_url(soup: BeautifulSoup) -> None:
    for img in soup.find_all("img"):
        src = (img.get("src") or "").strip()
        if not src:
            img.decompose()
            continue
        p = soup.new_tag("p")
        p["style"] = "color:#0000ff;font-weight:bold;font-size:11pt;"
        p.string = f"Image URL: {src}"
        parent = img.parent
        if parent and parent.name == "a":
            parent.replace_with(p)
        else:
            img.replace_with(p)


def _fix_element_styles(tag: Tag) -> None:
    style = tag.get("style")
    if style:
        style = _ensure_title_orange(style)
        style = _clean_style(style)
        if style:
            tag["style"] = style
        else:
            del tag["style"]

    for attr in ("face", "mso-themecolor", "mso-themeshade"):
        if attr in tag.attrs:
            del tag[attr]


def _remove_empty_paragraphs(soup: BeautifulSoup) -> None:
    for tag in soup.find_all("p"):
        text = tag.get_text().replace("\u00a0", " ").strip()
        if not text and not tag.find("img"):
            tag.decompose()


def _normalize_text_nodes(soup: BeautifulSoup) -> None:
    for node in soup.find_all(string=True):
        if isinstance(node, Comment):
            continue
        parent = node.parent
        if parent and parent.name in ("script", "style"):
            continue
        fixed = _normalize_nbsp_text(str(node))
        if fixed != str(node):
            node.replace_with(fixed)


def prepare_html_document(html: str) -> str:
    html = _strip_word_list_markers(html)
    html = O_P_TAG_RE.sub("", html)

    soup = BeautifulSoup(html, "lxml")
    for comment in soup.find_all(string=lambda t: isinstance(t, Comment)):
        comment.extract()

    _replace_images_with_url(soup)
    for tag in soup.find_all(True):
        _fix_element_styles(tag)
    _normalize_text_nodes(soup)
    _remove_empty_paragraphs(soup)

    body = soup.body
    if body:
        inner = body.decode_contents()
    else:
        inner = str(soup)

    return (
        "<!DOCTYPE html>\n"
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:w="urn:schemas-microsoft-com:office:word">\n'
        "<head>\n"
        '<meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>\n'
        "<title>Document</title>\n"
        "</head>\n"
        f"<body>{inner}</body>\n"
        "</html>"
    )


def create_temp_html(original_html: str | os.PathLike[str]) -> str:
    html = _read_html(str(original_html))
    prepared = prepare_html_document(html)

    fd, temp_path = tempfile.mkstemp(suffix=".html")
    os.close(fd)
    Path(temp_path).write_text(prepared, encoding="utf-8-sig")
    return temp_path
