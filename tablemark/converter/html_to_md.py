"""Read spreadsheet HTML as Markdown or as a merge-aware table for XML export."""
from collections import defaultdict
from html import escape
from itertools import groupby
import re

from bs4 import BeautifulSoup, Comment, Declaration, Doctype, NavigableString, ProcessingInstruction, Tag

_WEB_LINK = re.compile(r"^(?:https?|mailto):", re.I)
_SPACE_RUN = re.compile(r"(?:^|;)\s*mso-spacerun\s*:\s*yes\s*(?:;|$)", re.I)
_OFFICE_HTML = re.compile(r"urn:schemas-microsoft-com:office|<o:p>", re.I)
_LIST_MARKER = re.compile(r"mso-list\s*:\s*ignore", re.I)
_HEADINGS = {"h1", "h2", "h3", "h4", "h5", "h6"}
_BLOCKS = _HEADINGS | set("p div section article header footer main aside ul ol li blockquote pre table tr hr".split())
MIN_AUTO_TABLE_ROWS = MIN_AUTO_TABLE_COLUMNS = 2


class MultipleTablesError(ValueError):
    """The XML model can describe a single table only."""


def _escape_cell(text):
    return re.sub(r"([\\`*_\[\]|~])", r"\\\1", escape(text, quote=False)).replace("\n", "<br>")


def _cell_value(cell, model, preserve_layout):
    # A plain cell has no links, Office spacing tags or breaks to traverse.
    if not cell.contents or (len(cell.contents) == 1 and type(cell.contents[0]) is NavigableString):
        return _cell_text(str(cell.contents[0]) if cell.contents else "", model, preserve_layout)
    links = []
    if not model:
        for anchor in cell.find_all("a", href=_WEB_LINK):
            label = " ".join(anchor.get_text().split())
            if label:
                href = anchor["href"].strip()
                url = re.sub(r"[\s|<>()]", lambda m: f"%{ord(m.group()):02X}", href)
                links.append(f"<{url}>" if label == href else f"[{_escape_cell(label)}]({url})")
                anchor.replace_with(f"\0{len(links) - 1}\0")
    for span in cell.find_all("span", style=_SPACE_RUN):
        for child in list(span.children):
            if isinstance(child, NavigableString) and not child.strip() and re.search(r"[\r\n]", child):
                child.replace_with(re.sub(r"\r\n?|\n", " ", child))
    for br in cell.find_all("br"):
        # Office may indent the source after <br>. Only the element is a cell break.
        following = br.next_sibling
        if isinstance(following, NavigableString):
            stripped = re.sub(r"^[ \t]*(?:\r\n?|\n)[ \t]*", "", following)
            if stripped != following:
                following.replace_with(stripped)
        br.replace_with("\n")
    text = _cell_text(cell.get_text(), model, preserve_layout)
    for index, link in enumerate(links):
        text = text.replace(f"\0{index}\0", link)
    return text


def _cell_text(text, model, preserve_layout):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if not preserve_layout:
        text = "\n".join(" ".join(line.split()) for line in text.split("\n")).strip("\n")
    if model:
        return text
    return _escape_cell(text) or " "


def _span(cell, name):
    try:
        return max(1, int(cell.get(name, 1)))
    except (TypeError, ValueError):
        return 1


def _grid(table, *, model=False, fill=False, preserve_layout=False):
    """Expand spans once. XML repeats origins, Markdown leaves covered cells blank."""
    if not isinstance(table, Tag):
        tables = BeautifulSoup(table, "html.parser").find_all("table", limit=2 if model else 1)
        if not tables:
            raise ValueError("HTML에 <table>이 없습니다")
        if len(tables) > 1:
            raise MultipleTablesError("HTML에 표가 여러 개 있습니다")
        table = tables[0]
    rows, origins = [], []
    pending = defaultdict(dict)
    covered_until = 0
    for index, tr in enumerate(table.find_all("tr")):
        cells = tr.find_all(("td", "th"), recursive=not model)
        carried = pending.get(index, {})
        if model or fill:
            band = _Band(tr, cells)
            covered_until = max(covered_until, index + band.height)
            if index < covered_until:
                origins.append(band)
        if not cells and not (preserve_layout or (model and carried)):
            continue
        row = []
        for cell in cells:
            while len(row) in carried:
                row.append(carried.pop(len(row)))
            value = _cell_value(cell, model, preserve_layout)
            covered = value if model else " "
            width = _span(cell, "colspan")
            start = len(row)
            row.extend([value] + [covered] * (width - 1))
            for future in range(index + 1, index + _span(cell, "rowspan")):
                pending[future].update(dict.fromkeys(range(start, len(row)), covered))
        while len(row) in carried:
            row.append(carried.pop(len(row)))
        if not carried:
            pending.pop(index, None)
        rows.append(row)
    if not model and pending:
        # Any remaining rowspan positions in Markdown are blank; padding supplies their width.
        rows.extend([] for _ in range(len(rows), max(pending) + 1))
    if not rows:
        raise ValueError("표가 비어있습니다")
    width = max(map(len, rows))
    if not (model or preserve_layout):
        used = (i for row in rows for i, cell in enumerate(row, 1) if cell.strip())
        width = min(width, max(used, default=1))
    for row in rows:
        del row[width:]
        row.extend(["" if model else " "] * (width - len(row)))
    return rows, origins


class _Band:
    """Header and title hints from the cells that originate on one source row."""
    def __init__(self, tr, cells):
        cells = [cell for cell in cells if cell.parent is tr]
        widths = [_span(cell, "colspan") for cell in cells]
        self.header = bool(cells) and (tr.find_parent("thead") is not None or all(c.name == "th" for c in cells))
        self.group = any(width > 1 for width in widths)
        self.solo_width = widths[0] if len(cells) == 1 else 0
        self.height = max((_span(cell, "rowspan") for cell in cells), default=0)


def _headers(origins, count):
    # A row with no matching source band must abort the fill before a clipboard write.
    explicit = {i for i in range(count) if origins[i].header}
    if explicit:
        return explicit
    # A run of colspan bands plus its leaf header, with at least one data row.
    leaf = next((i for i in range(count) if not origins[i].group), count)
    return set(range(leaf + 1)) if leaf + 1 < count else {0}


def _carry(positions):
    last = ""
    for row, col in positions:
        if row[col].strip():
            last = row[col]
        elif last:
            row[col] = last


def _fill_keys(rows, body, width):
    """Fill vertically up to the first complete body column. Return the key width."""
    for col in range(width):
        if body and all(col < len(row) and row[col].strip() for row in body):
            return col
        _carry((row, col) for row in rows if col < len(row))
    return width


def forward_fill_key_columns(rows: list[list[str]]) -> list[list[str]]:
    body = rows[1:]
    width = _fill_keys(body, body, max(map(len, body), default=0))
    for row in body:
        _carry((row, col) for col in range(min(width, len(row))))
    return rows


def _table_to_markdown(table, fill, preserve_layout=False):
    rows, origins = _grid(table, fill=fill, preserve_layout=preserve_layout)
    width = len(rows[0])
    if fill:
        headers = _headers(origins, len(rows))
        for index in headers:
            band = origins[index]
            if band.group and band.solo_width < width:
                _carry((rows[index], col) for col in range(width))
        _fill_keys(rows, [row for i, row in enumerate(rows) if i not in headers], width)
    return _render_markdown(rows, width)


def _render_markdown(rows, width):
    rows.insert(1, ["---"] * width)
    return "\n".join("| " + " | ".join(row) + " |" for row in rows)


def displayed_values_to_markdown(values, width, fill):
    """Excel already gave us a rectangular, unmerged grid. Avoid parsing it as HTML."""
    def cell(value):
        if not value:
            return " "
        text = value.replace("\r\n", "\n").replace("\r", "\n")
        # Match the HTML parser's treatment of whitespace-only runs between
        # <td> and <br> boundaries. Keep spaces around nonempty text intact.
        text = re.sub(r"(?m)^[ \t\f]+$", " ", text)
        return _escape_cell(text)

    rows = [[cell(v) for v in values[i:i + width]] for i in range(0, len(values), width)]
    if fill:
        _fill_keys(rows, rows[1:], width)
    return _render_markdown(rows, width)


def html_table_to_markdown(html: str, fill_merged_headers: bool = False, *, preserve_layout: bool = False) -> str:
    return _table_to_markdown(html, fill_merged_headers, preserve_layout)


def html_table_to_model(html: str) -> tuple[list[list[str]], list[list[str]]]:
    rows, origins = _grid(html, model=True)
    width = len(rows[0])
    first = 0
    while width > 1 and first < len(rows):
        band = origins[first]
        if band.solo_width < width or band.header:
            break
        first += band.height
    # Only drop leading titles when some table content follows them.
    if first < len(rows):
        rows, origins = rows[first:], origins[first:]
    headers = _headers(origins, len(rows))
    return ([row for i, row in enumerate(rows) if i in headers],
            [row for i, row in enumerate(rows) if i not in headers])


def html_table_to_rows(html: str) -> list[list[str]]:
    headers, body = html_table_to_model(html)
    labels = []
    for column in zip(*headers):
        levels = filter(None, map(str.strip, column))
        labels.append(" ".join(label for label, _ in groupby(levels)))
    return [labels, *body]


def is_auto_table_markdown(markdown: str) -> bool:
    lines = markdown.split("\n")
    return len(lines) > MIN_AUTO_TABLE_ROWS and lines[1].count("| ---") >= MIN_AUTO_TABLE_COLUMNS


def _bare_tables(tables, fill_merged_headers):
    try:
        blocks = [_table_to_markdown(t, fill_merged_headers) for t in tables]
    except ValueError:
        return None
    if len(blocks) == 1 and not is_auto_table_markdown(blocks[0]):
        return None
    return "\n\n".join(blocks) or None


def _document(html):
    soup = html if isinstance(html, Tag) else BeautifulSoup(html, "html.parser")
    for noise in soup(["style", "script", "meta", "title", "head", "link"]):
        noise.decompose()
    return soup


def _split_tables(html):
    # Detach, don't destroy: a bare table can now be converted from the very
    # same tree used to decide whether there is surrounding document text.
    soup = BeautifulSoup(html, "html.parser")
    tables = [t.extract() for t in soup.find_all("table") if not t.find_parent("table")]
    return bool(_document(soup).get_text(strip=True)), tables


def bare_tables_to_markdown(html: str, fill_merged_headers: bool = False) -> str | None:
    return _bare_tables(_split_tables(html)[1], fill_merged_headers)


def clipboard_tables(html: str, fill_merged_headers: bool) -> tuple[bool, str | None]:
    outside, tables = _split_tables(html)
    return outside, None if outside else _bare_tables(tables, fill_merged_headers)


def html_has_content_outside_table(html: str) -> bool:
    return _split_tables(html)[0]


def office_document_markdown(html: str, fill_merged_headers: bool = False) -> str | None:
    if _OFFICE_HTML.search(html):
        return convert_document_tables(html, fill_merged_headers, structured=True)
    return None


def convert_document_tables(html: str, fill_merged_headers: bool = False, *, structured: bool = False) -> str:
    soup = _document(html)
    for marker in soup.find_all("span", style=_LIST_MARKER):
        label = " ".join(marker.get_text().split())
        if structured and not re.fullmatch(r"\(?[0-9A-Za-z]{1,4}[.)]", label):
            label = "-"
        marker.replace_with(label + " ")
    tables = {}
    for index, table in enumerate(soup.find_all("table")):
        key = f"\0TABLE{index}\0"
        try:
            tables[key] = _table_to_markdown(str(table), fill_merged_headers)
        except ValueError:
            tables[key] = ""
        table.replace_with(key)

    def render(node):
        if isinstance(node, (Comment, Declaration, Doctype, ProcessingInstruction)):
            return ""
        if isinstance(node, NavigableString):
            if structured and not node.find_parent("pre"):
                return re.sub(r"[ \t\n\r\f]+", " ", node)
            return str(node)
        if node.name == "br":
            return "\n"
        inner = "".join(render(child) for child in node.children)
        if structured and node.name in _HEADINGS:
            inner = "#" * int(node.name[1]) + " " + " ".join(inner.split())
        elif structured and node.name == "li":
            inner = ("1. " if node.parent.name == "ol" else "- ") + inner.strip()
        elif structured and node.name == "a" and _WEB_LINK.match(node.get("href", "")):
            return f"[{inner.strip()}]({node['href']})" if inner.strip() else ""
        return "\n" + inner + "\n" if node.name in _BLOCKS else inner

    text = render(soup)
    for key, markdown in tables.items():
        text = text.replace(key, "\n" + markdown + "\n")
    lines = "\n".join(line.strip() for line in text.split("\n"))
    return re.sub(r"\n{3,}", "\n\n", lines).strip("\n")
