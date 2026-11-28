"""Convert HTML <table> (e.g. from Excel) to Markdown table."""
from bs4 import BeautifulSoup, Comment, Declaration, Doctype, NavigableString, ProcessingInstruction
from html import escape
import re


_BLOCK_TAGS = {
    "p", "div", "section", "article", "header", "footer", "main", "aside",
    "h1", "h2", "h3", "h4", "h5", "h6",
    "ul", "ol", "li", "blockquote", "pre", "table", "tr", "hr",
}


class MultipleTablesError(ValueError):
    """The clipboard HTML contains more than one table and is ambiguous."""


def html_table_to_markdown(
    html: str, fill_merged_headers: bool = False, *, preserve_layout: bool = False
) -> str:
    """Parse HTML and return a markdown table string.

    Merged cells become blanks (Markdown cannot draw a span). When
    ``fill_merged_headers`` is set, the *header frame* is forward-filled so the
    blanks left by a merge carry their value — a group-header band (a colspan
    label) spreads right, and the left key columns (a rowspan/grouping value)
    spread down. The data/value region is never filled, so a genuinely empty
    value stays empty (the user-controlled "빈칸을 자동 채우기" option). See
    _fill_header_frame.

    ``preserve_layout`` is reserved for explicit Excel selection copies. It
    retains selected empty rows/columns and literal cell whitespace, escaping
    Markdown/HTML syntax so displayed values stay literal. The automatic
    conversion path keeps its established normalization by default.

    Raises:
        ValueError: if no table is found or it's empty.
    """
    soup = BeautifulSoup(html, "html.parser")
    table = soup.find("table")
    if not table:
        raise ValueError("HTML에 <table>이 없습니다")

    return _table_to_markdown(table, fill_merged_headers, preserve_layout=preserve_layout)


def _table_to_markdown(table, fill_merged_headers: bool, *, preserve_layout: bool = False) -> str:
    rows = _table_to_grid(table, preserve_layout=preserve_layout)

    if not rows:
        raise ValueError("표가 비어있습니다")

    # Pad rows to equal column count
    max_cols = max(len(r) for r in rows)
    rows = [r + [" "] * (max_cols - len(r)) for r in rows]
    if not preserve_layout:
        rows = _trim_trailing_empty_columns(rows)
    max_cols = max(len(r) for r in rows)

    if fill_merged_headers:
        rows = _fill_header_frame(table, rows)

    # First row = header. If only one row, treat it as header with empty body.
    header = rows[0]
    body = rows[1:]

    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    for row in body:
        lines.append("| " + " | ".join(row) + " |")

    return "\n".join(lines)


def html_table_to_model(html: str) -> tuple[list[list[str]], list[list[str]]]:
    """Parse an HTML <table> into a ``(header_levels, data_rows)`` model, merge-aware.

    This feeds the XML path, so it handles merged cells the way a record-style
    export wants and *keeps the header hierarchy* instead of flattening it:

    - Vertically merged cells (``rowspan``) are *forward-filled* — the value is
      repeated down its span instead of leaving blanks, so every row is a
      complete record.
    - A full-width merged *title* row at the top (a single cell spanning every
      column) is dropped, so the real header row below becomes the header
      (otherwise the title would become the column names).
    - Multiple header rows (``<thead>``, all-``<th>`` rows, or colspan group
      headers) are returned as separate aligned levels — the XML builder nests
      them as ``<group>`` ("매출" over "1분기"), preserving sub-headers a single
      flat header would collapse.

    When there is no explicit header markup (the common all-``<td>`` Excel
    paste), the first row is treated as the single header level.

    Raises:
        ValueError: if no table is found or it's empty.
    """
    soup = BeautifulSoup(html, "html.parser")
    tables = soup.find_all("table")
    if not tables:
        raise ValueError("HTML에 <table>이 없습니다")
    if len(tables) != 1:
        # The v2 output has one <표> root. Silently choosing the first table
        # would discard the rest; nested tables are equally ambiguous because
        # their rows would otherwise be counted twice by find_all("tr").
        raise MultipleTablesError("HTML에 표가 여러 개 있습니다")
    table = tables[0]

    grid, row_meta = _table_to_filled_grid(table)
    if not grid:
        raise ValueError("표가 비어있습니다")

    ncols = max(len(row) for row in grid)
    grid = [row + [""] * (ncols - len(row)) for row in grid]

    # Only a leading run of all-<td>, multi-column full-width rows is a title.
    # The old all-row test erased legitimate full-width body/subtotal rows and
    # classified every row of a one-column table as a title. Explicit <th> rows
    # remain headers, and if every row is full-width we preserve them all rather
    # than guessing that the complete table is a title block.
    leading_titles: list[int] = []
    if ncols > 1:
        index = 0
        while index < len(row_meta):
            origins = row_meta[index]
            is_title = (
                len(origins) == 1
                and origins[0][0] >= ncols
                and origins[0][0] > 1
                and not origins[0][2]
            )
            if not is_title:
                break
            rowspan = max(origins[0][1], 1)
            leading_titles.extend(
                range(index, min(index + rowspan, len(grid)))
            )
            index += rowspan
    title_rows = set(leading_titles) if len(leading_titles) < len(grid) else set()
    kept = [index for index in range(len(grid)) if index not in title_rows]
    if not kept:
        raise ValueError("표가 비어있습니다")

    header_indices = _detect_header_rows(kept, row_meta)
    data_indices = [index for index in kept if index not in header_indices]

    header_levels = [grid[index] for index in header_indices]
    data_rows = [grid[index] for index in data_indices]
    # Preserve explicit right-edge blank cells. The XML action is an export,
    # and an empty selected column is still part of the user's table. Rows were
    # already padded to the real maximum source width above.
    return header_levels, data_rows


def html_table_to_rows(html: str) -> list[list[str]]:
    """Flat rows (first row = combined header) derived from ``html_table_to_model``.

    Multi-level headers are joined into composite names ("매출" over "1분기" ->
    "매출 1분기") — the single-header shape the Markdown path and forward-fill
    operate on. The XML path uses ``html_table_to_model`` directly to keep the
    levels nestable.
    """
    header_levels, data_rows = html_table_to_model(html)
    return [_combine_header_levels(header_levels)] + data_rows


def forward_fill_key_columns(rows: list[list[str]]) -> list[list[str]]:
    """Forward-fill blanks in the left *key* columns, vertically then horizontally.

    Many real tables express grouping without merging cells: a grouping column
    (직급, 부서, …) is filled only on the first row of each group, the rest left
    blank meaning "same as above"; a multi-level group may also leave a left
    cell blank where the column above is blank too, meaning "same as the left".
    ``_table_to_filled_grid`` already repeats genuine ``rowspan``/``colspan``
    merges, but a plain blank ``<td>`` stays empty — this fills those from the
    cell directly above, then (for cells still blank) from the cell to the left,
    like a merged cell inheriting its rowspan/colspan origin.

    Scope guard (the convention every data tool follows — fill grouping columns,
    not value columns): only the leading key columns are touched. Walk columns
    left→right and treat everything before the first column with no blanks (the
    data region) as key columns; data/value blanks are left untouched, since an
    empty value there is usually "genuinely none", not a repeat. ``rows[0]`` is
    the header and is never filled. Mutates and returns ``rows``.
    """
    body = rows[1:]
    if not body:
        return rows
    ncols = max((len(row) for row in rows), default=0)
    # Key-column range: left columns up to the first fully-populated (data) one.
    key_cols = 0
    for col in range(ncols):
        cells = [row[col] if col < len(row) else "" for row in body]
        if all(cell.strip() for cell in cells):
            break
        key_cols = col + 1
    # 1) Vertical fill (value above) — the common case, a group down a column.
    for col in range(key_cols):
        last = ""
        for row in body:
            if col >= len(row):
                continue
            if row[col].strip():
                last = row[col]
            elif last:
                row[col] = last
    # 2) Horizontal fill (value to the left) for any key cell still blank — a
    #    left group cell whose column above was also empty inherits leftward.
    for row in body:
        last = ""
        for col in range(key_cols):
            if col >= len(row):
                continue
            if row[col].strip():
                last = row[col]
            elif last:
                row[col] = last
    return rows


def _fill_header_frame(table, rows: list[list[str]]) -> list[list[str]]:
    """Forward-fill the *header frame* of a Markdown grid, leaving values blank.

    Markdown cannot draw a merge, but it can carry the merged value: this fills
    the blanks a merge left behind, restricted to the header frame so no value is
    invented in the data region (the same guard forward_fill_key_columns uses):

    - Horizontal — a group-header *band* (a row carrying a ``colspan`` > 1 label,
      e.g. "1분기" over 1/2/3월) spreads its label right across the band. A
      single full-width cell (a *title* row, not a group header) is left alone.
    - Vertical — the left *key* columns (a ``rowspan`` or blank grouping such as
      "부장" over two rows) spread their value down. The key range is the leading
      columns that still hold a blank in the non-header rows, up to the first
      fully-populated column (the data region) — value blanks past it are left as
      "genuinely empty".

    ``rows`` is the padded/trimmed grid (row count matches the raw table, so the
    span ``meta`` indices align); mutated in place and returned.
    """
    if not rows:
        return rows
    _, meta = _table_to_filled_grid(table)
    nrows = len(rows)
    ncols = max(len(row) for row in rows)
    header_rows = set(_detect_header_rows(list(range(nrows)), meta))

    # 1) Horizontal fill of group-header bands.
    for index in header_rows:
        if index >= len(meta):
            continue
        origins = meta[index]
        is_title = (
            len(origins) == 1
            and origins[0][0] >= ncols
        )
        if is_title or not any(colspan > 1 for colspan, _, _ in origins):
            continue
        last = ""
        for col in range(len(rows[index])):
            if rows[index][col].strip():
                last = rows[index][col]
            elif last:
                rows[index][col] = last

    # 2) Vertical fill of the left key columns.
    body = [index for index in range(nrows) if index not in header_rows]
    key_cols = 0
    for col in range(ncols):
        cells = [rows[index][col] for index in body if col < len(rows[index])]
        if cells and all(cell.strip() for cell in cells):
            break
        key_cols = col + 1
    for col in range(key_cols):
        last = ""
        for index in range(nrows):
            if col >= len(rows[index]):
                continue
            if rows[index][col].strip():
                last = rows[index][col]
            elif last:
                rows[index][col] = last
    return rows


def _detect_header_rows(
    kept: list[int],
    row_meta: list[list[tuple[int, int, bool]]],
) -> list[int]:
    """Pick which (kept) rows make up the header.

    Priority:
    1. Explicit markup — rows whose every cell is a ``<th>`` / inside ``<thead>``.
    2. Inferred group headers — the common all-``<td>`` Excel export has no ``th``,
       but a group header is given away by a cell spanning multiple columns
       (``colspan``). Count the leading rows that carry such a span, then add the
       one leaf sub-header row beneath them.
    3. Otherwise the single first row, exactly like a Markdown header.

    Never consumes every row — at least one data row is always left.
    """
    explicit = [
        index
        for index in kept
        if row_meta[index]
        and all(is_header for _, _, is_header in row_meta[index])
    ]
    if explicit:
        return explicit

    group_rows = 0
    for index in kept:
        if row_meta[index] and any(
            colspan > 1 for colspan, _, _ in row_meta[index]
        ):
            group_rows += 1
        else:
            break
    header_count = group_rows + 1 if group_rows >= 1 else 1
    if header_count >= len(kept):
        header_count = 1
    return kept[:header_count]


def _table_to_filled_grid(
    table,
) -> tuple[list[list[str]], list[list[tuple[int, int, bool]]]]:
    """Expand spans into a grid, filling merged positions with the origin value.

    Returns the grid plus, per source row, the
    ``(colspan, rowspan, is_header)`` of each origin cell (used to spot title
    rows and header rows). ``rowspan`` repeats the value downward and
    ``colspan`` to the right, so merged cells carry their value into every
    position they cover.
    """
    grid: list[list[str]] = []
    meta: list[list[tuple[int, int, bool]]] = []
    occupied: dict[tuple[int, int], tuple[str, bool]] = {}

    for row_index, tr in enumerate(table.find_all("tr")):
        cells = tr.find_all(["td", "th"], recursive=False)
        if not cells and not any(key[0] == row_index for key in occupied):
            continue

        is_thead = tr.find_parent("thead") is not None
        row: list[str] = []
        origins: list[tuple[int, int, bool]] = []
        col = 0

        for cell in cells:
            while (row_index, col) in occupied:
                value, _ = occupied.pop((row_index, col))
                row.append(value)
                col += 1

            rowspan = _span_value(cell.get("rowspan"))
            colspan = _span_value(cell.get("colspan"))
            value = _cell_text_plain(cell)
            is_header = is_thead or cell.name == "th"
            origins.append((colspan, rowspan, is_header))

            for _ in range(colspan):
                row.append(value)
                for row_offset in range(1, rowspan):
                    occupied[(row_index + row_offset, col)] = (value, is_header)
                col += 1

        while (row_index, col) in occupied:
            value, _ = occupied.pop((row_index, col))
            row.append(value)
            col += 1

        grid.append(row)
        meta.append(origins)

    return grid, meta


def _cell_text_plain(cell) -> str:
    """Cell text for the XML path: collapse whitespace, keep newlines, no pipes.

    Like ``_clean_cell`` but without Markdown's pipe-escaping or <br> joining —
    XML escapes its own special characters and keeps real newlines.
    """
    text = _cell_text(cell).replace("\r\n", "\n").replace("\r", "\n")
    lines = [" ".join(line.split()) for line in text.split("\n")]
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return "\n".join(lines)


def _table_to_grid(table, *, preserve_layout: bool = False) -> list[list[str]]:
    """Expand rowspan/colspan into a rectangular grid.

    Markdown tables cannot represent merged cells, so merged positions become
    empty cells to preserve row/column alignment.
    """
    rows = []
    occupied = {}

    for row_index, tr in enumerate(table.find_all("tr")):
        row = []
        col_index = 0
        cells = tr.find_all(["td", "th"])
        if not cells and not preserve_layout and row_index not in occupied:
            continue

        for cell in cells:
            while occupied.pop((row_index, col_index), None) is not None:
                row.append(" ")
                col_index += 1

            rowspan = _span_value(cell.get("rowspan"))
            colspan = _span_value(cell.get("colspan"))
            clean = _clean_selected_cell if preserve_layout else _clean_cell
            row.append(_markdown_cell(cell, clean))

            for offset in range(1, colspan):
                row.append(" ")

            for row_offset in range(1, rowspan):
                for col_offset in range(colspan):
                    occupied[(row_index + row_offset, col_index + col_offset)] = True

            col_index += colspan

        while occupied.pop((row_index, col_index), None) is not None:
            row.append(" ")
            col_index += 1

        rows.append(row)

    if occupied:
        last_row_index = max(row for row, _ in occupied)
        for row_index in range(len(rows), last_row_index + 1):
            row = []
            col_index = 0
            while occupied.pop((row_index, col_index), None) is not None:
                row.append(" ")
                col_index += 1
            rows.append(row)

    return rows


def _trim_trailing_empty_columns(rows: list[list[str]]) -> list[list[str]]:
    """Drop columns at the right edge only when every row is empty there."""
    if not rows:
        return rows

    max_cols = max(len(row) for row in rows)
    keep_cols = max_cols
    while keep_cols > 1:
        col_index = keep_cols - 1
        if any(_has_content(row[col_index]) for row in rows if col_index < len(row)):
            break
        keep_cols -= 1

    return [row[:keep_cols] for row in rows]


def _has_content(cell: str) -> bool:
    return bool(cell.strip())


def _combine_header_levels(header_levels: list[list[str]]) -> list[str]:
    """Join multi-level header labels per column ("매출" / "1분기" -> "매출 1분기")."""
    if not header_levels:
        return []
    ncols = max(len(level) for level in header_levels)
    combined = []
    for col in range(ncols):
        labels: list[str] = []
        for level in header_levels:
            value = (level[col] if col < len(level) else "").strip()
            if value and (not labels or labels[-1] != value):
                labels.append(value)
        combined.append(" ".join(labels))
    return combined


def _span_value(value) -> int:
    try:
        span = int(value) if value else 1
    except (TypeError, ValueError):
        return 1
    return max(span, 1)


def _cell_text(cell) -> str:
    """Extract cell text, rendering <br> as a literal newline.

    BeautifulSoup's get_text() drops <br> entirely, which would collapse
    Excel/Sheets multi-line cells into a single line. Mutating the cell in
    place is safe because each cell is visited once during grid expansion.
    """
    for span in cell.find_all("span"):
        if not re.search(r"(?:^|;)\s*mso-spacerun\s*:\s*yes\s*(?:;|$)",
                         str(span.get("style", "")), re.IGNORECASE):
            continue
        # Excel wraps whitespace-only Office space runs across source lines.
        # Those formatter newlines represent spaces, not cell line breaks.
        for node in list(span.children):
            if isinstance(node, NavigableString) and not str(node).strip():
                text = str(node)
                normalized = re.sub(r"\r\n?|\n", " ", text)
                if normalized != text:
                    node.replace_with(normalized)
    for br in cell.find_all("br"):
        # Office formats source as <br />\r\n    next line. The source newline
        # is HTML whitespace; the <br> already represents the cell's break.
        # Remove one formatter line only, retaining consecutive <br> elements
        # and raw newlines elsewhere in the cell.
        following = br.next_sibling
        if isinstance(following, NavigableString):
            text = str(following)
            unformatted = re.sub(r"^[ \t]*(?:\r\n|\r|\n)[ \t]*", "", text, count=1)
            if unformatted != text:
                following.replace_with(unformatted)
        br.replace_with("\n")
    return cell.get_text()


def _markdown_cell(cell, clean) -> str:
    """Clean one cell for Markdown, keeping web links as ``[text](url)``.

    Spreadsheet and web tables carry the URL only in their HTML; the plain text
    has just the label. Links are swapped for placeholders that survive
    ``clean`` (whitespace and escaping) and are written back as Markdown links.
    """
    links = []
    for anchor in cell.find_all("a", href=lambda href: bool(href and _WEB_LINK.match(href))):
        label = " ".join(anchor.get_text().split())
        if label:
            links.append(_markdown_link(label, anchor["href"].strip()))
            anchor.replace_with(f"\x00{len(links) - 1}\x00")
    text = clean(_cell_text(cell))
    for index, link in enumerate(links):
        text = text.replace(f"\x00{index}\x00", link)
    return text


def _markdown_link(label: str, href: str) -> str:
    # Percent-encode what would end the link or split the table row.
    url = re.sub(r"[\s|<>()]", lambda m: "%{:02X}".format(ord(m.group())), href)
    if label == href:
        return f"<{url}>"
    return f"[{_escape_markdown_cell(label)}]({url})"


def _escape_markdown_cell(text: str) -> str:
    """Encode literal text before adding the only meaningful HTML: line breaks.

    Both Markdown export paths use the same one-pass inverse decoder. Escape
    backslashes before pipes so a literal backslash cannot turn a cell's pipe
    into a column delimiter; encode HTML/entities so they remain cell values.
    """
    text = escape(text, quote=False)
    for character in "\\`*_[]|~":
        text = text.replace(character, "\\" + character)
    return text.replace("\n", "<br>")


def _clean_selected_cell(text: str) -> str:
    """Keep selected-cell spacing and distinguish literal HTML from newlines.

    Used only by explicit Excel selection copying. Automatic clipboard
    conversion retains its existing normalization and trimming behavior.
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return _escape_markdown_cell(text) or " "


def _clean_cell(text: str) -> str:
    """Normalize whitespace, escape literal text, preserve breaks as <br>.

    Excel Alt+Enter and Sheets Ctrl+Enter put a literal newline inside a cell.
    Markdown table cells cannot contain a raw newline, but GFM (Obsidian,
    GitHub) renders <br> inside a cell as a line break.
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # Collapse runs of spaces/tabs within a line, then join lines with <br>.
    lines = [" ".join(line.split()) for line in text.split("\n")]
    # Drop empty leading/trailing lines so wrap-only whitespace doesn't add
    # phantom breaks, but keep blank lines between content as a single <br>.
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return _escape_markdown_cell("\n".join(lines)) or " "


# Automatic conversion leaves smaller selections alone: one Excel cell, row or
# column is usually a value to paste (an order number, a list of e-mail
# addresses), not a table — a one-cell Markdown table breaks search boxes,
# terminals and chat inputs.
MIN_AUTO_TABLE_ROWS = 2
MIN_AUTO_TABLE_COLUMNS = 2

def is_auto_table_markdown(markdown: str) -> bool:
    """True if ``html_table_to_markdown`` output spans at least 2×2 cells.

    Reads the shape from this module's own output (one header line, the
    generated ``| --- |`` separator, one line per body row; cell line breaks
    are already ``<br>``), so the HTML is not parsed a second time.
    """
    lines = markdown.split("\n")
    if len(lines) < 2:
        return False
    rows = len(lines) - 1
    columns = lines[1].count("| ---")
    return rows >= MIN_AUTO_TABLE_ROWS and columns >= MIN_AUTO_TABLE_COLUMNS


def html_has_content_outside_table(html: str) -> bool:
    """True if the HTML carries meaningful content beyond its table(s).

    Excel/Sheets put a bare <table> on the clipboard (plus style/meta noise),
    which is safe to convert to Markdown. A copied *document* (web page, chat
    answer, Word) embeds a table among headings, paragraphs, and lists —
    converting it would discard everything but the table. Detect that so the
    caller can leave the clipboard untouched.
    """
    soup = BeautifulSoup(html, "html.parser")
    for noise in soup(["style", "script", "meta", "title", "head", "link"]):
        noise.decompose()
    for table in soup.find_all("table"):
        table.decompose()
    return bool(soup.get_text(strip=True))


def bare_tables_to_markdown(html: str, fill_merged_headers: bool = False) -> str | None:
    """Render independent tables in order. A lone spreadsheet selection must be at least 2×2."""
    soup = BeautifulSoup(html, "html.parser")
    tables = [table for table in soup.find_all("table") if table.find_parent("table") is None]
    try:
        blocks = [_table_to_markdown(table, fill_merged_headers) for table in tables]
    except ValueError:
        # Keep the original clipboard if any table cannot be represented.
        return None
    if len(blocks) == 1 and not is_auto_table_markdown(blocks[0]):
        return None
    return "\n\n".join(blocks) or None


# Word/Outlook HTML declares this namespace. Office tables have no header
# cells, so Obsidian's own HTML conversion puts an empty row above each one.
# A Windows CF_HTML fragment leaves the declaration out but keeps <o:p> tags.
_OFFICE_HTML = re.compile(r"urn:schemas-microsoft-com:office|<o:p>", re.IGNORECASE)
_LIST_NUMBER = re.compile(r"\(?[0-9A-Za-z]{1,4}[.)]")
_WEB_LINK = re.compile(r"(?:https?|mailto):", re.IGNORECASE)


def office_document_markdown(html: str, fill_merged_headers: bool = False) -> str | None:
    """Minimal Markdown for a Word/Outlook document, or None to leave it alone.

    For Office documents the result keeps headings (``#``), list items
    (``-``/``1.``) and links (``[text](url)``) next to proper Markdown tables,
    so it can also be offered as text/markdown. Non-Office documents return
    None: the destination's own converter handles more markup.
    """
    if not _OFFICE_HTML.search(html):
        return None
    return convert_document_tables(html, fill_merged_headers, structured=True)


def convert_document_tables(
    html: str, fill_merged_headers: bool = False, *, structured: bool = False
) -> str:
    """Render each <table> in a document as Markdown, keep other text as-is.

    Every <table> becomes a GFM Markdown table; the surrounding content
    (headings, paragraphs, lists) is flattened to plain text — their Markdown
    syntax (`#`, `-`) is NOT added, only tables are converted. Block elements
    are separated by newlines so the result keeps the document's line layout.
    ``structured`` (used only by office_document_markdown) also writes
    headings, list items and paragraph links as Markdown.

    Intended for the text/plain clipboard slot while the original HTML slot is
    left intact: a Markdown editor that reads text sees Markdown tables, while
    rich editors (Word, Excel) still read the original <table> from the HTML
    slot and paste a real table.
    """
    soup = BeautifulSoup(html, "html.parser")
    for noise in soup(["style", "script", "meta", "title", "head", "link"]):
        noise.decompose()

    for marker in soup.find_all("span", style=_WORD_LIST_MARKER_STYLE):
        label = " ".join(marker.get_text().split())
        # Word bullets are symbol-font glyphs (·, U+F0B7, o); keep numbers as-is.
        if structured and not _LIST_NUMBER.fullmatch(label):
            label = "-"
        marker.replace_with(label + " ")

    placeholders = {}
    for index, table in enumerate(soup.find_all("table")):
        key = f"\x00TABLE{index}\x00"
        try:
            placeholders[key] = html_table_to_markdown(str(table), fill_merged_headers)
        except ValueError:
            placeholders[key] = ""
        table.replace_with(key)

    text = _block_text(soup, structured)
    for key, markdown in placeholders.items():
        text = text.replace(key, "\n" + markdown + "\n")
    return _collapse_blank_lines(text)


# Markup that bs4 keeps as NavigableString subclasses but that is never page
# text: Word's <!--StartFragment--> and <![if !supportLists]> conditionals,
# framework placeholders such as Vue's <!--v-if-->, doctypes and PIs.
_NON_TEXT_STRINGS = (Comment, Declaration, Doctype, ProcessingInstruction)

# Word renders list numbers as "1." plus &nbsp; padding in this span.
_WORD_LIST_MARKER_STYLE = re.compile(r"mso-list\s*:\s*ignore", re.IGNORECASE)
_HTML_SPACE = re.compile(r"[ \t\n\r\f]+")


def _block_text(node, structured: bool = False) -> str:
    """Extract text, inserting newlines around block-level elements.

    ``structured`` prefixes headings and list items with their Markdown marker
    and writes web links as ``[text](url)``.
    """
    parts = []
    for child in node.children:
        if isinstance(child, _NON_TEXT_STRINGS):
            continue
        if isinstance(child, NavigableString):
            if structured and child.find_parent("pre") is None:
                # HTML whitespace: Office folds long source lines mid-sentence.
                parts.append(_HTML_SPACE.sub(" ", str(child)))
            else:
                parts.append(str(child))
        elif child.name == "br":
            parts.append("\n")
        elif child.name in _BLOCK_TAGS:
            inner = _block_text(child, structured)
            prefix = _markdown_block_prefix(child) if structured else ""
            if prefix.startswith("#"):
                # A heading must stay on one line; Office folds long source lines.
                inner = " ".join(inner.split())
            parts.append("\n" + (prefix + inner.strip() if prefix else inner) + "\n")
        elif structured and child.name == "a" and _WEB_LINK.match(child.get("href", "")):
            label = _block_text(child, structured).strip()
            parts.append(f"[{label}]({child['href']})" if label else "")
        else:
            parts.append(_block_text(child, structured))
    return "".join(parts)


def _markdown_block_prefix(node) -> str:
    if node.name in {"h1", "h2", "h3", "h4", "h5", "h6"}:
        return "#" * int(node.name[1]) + " "
    if node.name == "li":
        return "1. " if node.parent is not None and node.parent.name == "ol" else "- "
    return ""


def _collapse_blank_lines(text: str) -> str:
    """Strip each line and collapse runs of blank lines to a single one."""
    lines = [line.strip() for line in text.split("\n")]
    out = []
    for line in lines:
        if not line and (not out or not out[-1]):
            continue
        out.append(line)
    while out and not out[-1]:
        out.pop()
    while out and not out[0]:
        out.pop(0)
    return "\n".join(out)
