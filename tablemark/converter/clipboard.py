"""Choose complementary clipboard formats while preserving the original table HTML."""
from .html_to_md import (
    bare_tables_to_markdown, convert_document_tables, html_has_content_outside_table,
    office_document_markdown,
)
from .md_to_tsv import is_markdown_table, markdown_table_to_html


def markdown_paste_block(markdown: str) -> str:
    return "\n" + markdown.strip() + "\n"


def convert_clipboard(content, fill_blanks, *, drop_key, rendered_formats, log=None):
    if content.get("generated"):
        return None
    html, text = content.get("html", ""), content.get("text", "")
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
