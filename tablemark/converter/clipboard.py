"""Choose complementary clipboard formats while preserving the original table HTML."""
import re

from .html_to_md import (
    bare_tables_to_markdown, convert_document_tables, html_has_content_outside_table,
    office_document_markdown,
)
from .md_to_tsv import is_markdown_table, markdown_table_to_html


_EXCEL_META = re.compile(
    r"""<meta\s[^>]*?\bcontent\s*=\s*["']?\s*(?:Excel\.Sheet(?:\.\d+)?|Microsoft\s+Excel)\b""",
    re.IGNORECASE,
)


def is_excel_html(data: str | bytes) -> bool:
    """Office signatures in the header survive even if the app loses focus.

    Check Windows CF_HTML before extracting the fragment. A namespace alone
    isn't sufficient: Word can declare Excel namespaces too.
    """
    head = data[:16384]
    if isinstance(head, bytes):
        head = head.decode("latin-1").replace("\x00", "")
    return bool(_EXCEL_META.search(head))


def markdown_paste_block(markdown: str) -> str:
    return "\n" + markdown.strip() + "\n"


def convert_clipboard(content, fill_blanks, *, drop_key, rendered_formats, log=None):
    if content.get("generated") or content.get("native_excel"):
        return None
    html, text = content.get("html", ""), content.get("text", "")
    if html and is_excel_html(html):
        return None
    has_table = bool(html) and "<table" in html.lower()
    if text and is_markdown_table(text, strict=not has_table):
        if has_table:
            return None
        if log:
            log("detected markdown table")
        return {"text": text, "html": markdown_table_to_html(text), "markdown": text}
    if not has_table:
        return None

    if html_has_content_outside_table(html):
        # For ordinary rich documents the pasted HTML carries headings, lists, and links.
        markdown = office_document_markdown(html, fill_blanks)
        result = markdown or convert_document_tables(html, fill_blanks)
        kind = "table in document"
        if not result.strip():
            return None
    else:
        markdown = bare_tables_to_markdown(html, fill_blanks)
        if markdown is None:
            return None
        result = markdown = markdown_paste_block(markdown)
        kind = "html table"

    if text.strip() == result.strip():
        return None
    if log:
        log(f"detected {kind}")
    update = {"text": result, drop_key: rendered_formats}
    if markdown:
        update["markdown"] = markdown
    return update
