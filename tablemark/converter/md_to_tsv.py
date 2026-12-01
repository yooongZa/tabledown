"""Read Markdown table cells for Excel and other HTML or TSV consumers."""
from html import escape, unescape
import re
from string import punctuation

_SEPARATOR = re.compile(r"[\s|]*[-:][\s|:-]*")
_CELL_ESCAPE = re.compile(
    r"\\[" + re.escape(punctuation) + r"]|<br\s*/?>|&(?:#x[0-9a-f]+|#[0-9]+|[a-z][a-z0-9]+);",
    re.IGNORECASE,
)


def _lines(text):
    return filter(None, map(str.strip, text.split("\n")))


def _cells(line):
    # Each match consumes escaped characters as pairs, then a delimiter or EOF.
    # Discard the regex's final empty match, keeping the single empty cell in "||".
    return re.findall(r"((?:[^|\\]+|\\.|\\$)*)(?:\||$)", line.removeprefix("|"))[:-1] or [""]


def is_markdown_table(text: str, *, strict: bool = True) -> bool:
    """Require matching header/separator widths unless HTML already proves it is a table."""
    lines = _lines(text)
    header, separator = next(lines, ""), next(lines, "")
    return ("|" in header and _SEPARATOR.fullmatch(separator) is not None
            and (not strict or len(_cells(header)) == len(_cells(separator))))


def _decode(match):
    token = match.group()
    if token.startswith("\\"):
        return token[1:]
    return "\n" if token.startswith("<") else unescape(token)


def markdown_table_to_rows(md: str) -> list[list[str]]:
    rows = []
    for index, line in enumerate(_lines(md)):
        if index != 1 or not _SEPARATOR.fullmatch(line):
            rows.append([_CELL_ESCAPE.sub(_decode, cell.strip()) for cell in _cells(line)])
    if not rows:
        raise ValueError("빈 마크다운입니다")
    return rows


def markdown_table_to_tsv(md: str) -> str:
    return "\n".join("\t".join(row) for row in markdown_table_to_rows(md))


def markdown_table_to_html(md: str) -> str:
    # Excel needs same-cell breaks; Apple Notes needs the explicit UTF-8 declaration.
    rows = []
    for index, row in enumerate(markdown_table_to_rows(md)):
        tag = "th" if index == 0 else "td"
        values = (escape(cell).replace("\n", '<br style="mso-data-placement:same-cell">') for cell in row)
        cells = "".join(f"<{tag}>{value}</{tag}>" for value in values)
        rows.append(f"<tr>{cells}</tr>")
    return '<meta charset="utf-8"><table>' + "".join(rows) + "</table>"
