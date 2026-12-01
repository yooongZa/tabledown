"""Clipboard regressions. Each oracle starts from cells or document content before copying."""

from html import escape
import struct
import unittest

from bs4 import BeautifulSoup
from hypothesis import given, strategies as st

from tablemark.converter.html_to_md import html_table_to_markdown
from tablemark.converter.md_to_tsv import markdown_table_to_rows
from tablemark.web_clipboard import with_markdown
from windows.tabledown_windows.conversion import converted_clipboard
from windows.tabledown_windows.html_clipboard import build_cf_html, extract_cf_html


# Compose text from the sequences Excel, Markdown and HTML interpret differently.
token = st.sampled_from(
    [
        "한",
        "🙂",
        "A",
        "|",
        "\\",
        "\\|",
        "&amp;",
        "&#124;",
        "<br>",
        "<BR />",
        "[a]",
        "*",
        "_",
        '"',
        "--",
        "0",
        "€",
        " ",
    ]
)
line = st.lists(token, max_size=8).map(lambda parts: "x" + "".join(parts) + "y")
cell = st.lists(line, min_size=1, max_size=3).map("\n".join)


@st.composite
def grids(draw):
    width = draw(st.integers(2, 4))
    row = st.lists(cell, min_size=width, max_size=width)
    return draw(st.lists(row, min_size=2, max_size=4))


def html_table(rows):
    def row(values):
        return "<tr>" + "".join("<td>" + escape(v).replace("\n", "<br>") + "</td>" for v in values) + "</tr>"

    return "<table>" + "".join(map(row, rows)) + "</table>"


def pickle_entry(key, value):
    entry = bytearray()
    for field in (key, value):
        encoded = field.encode("utf-16-le")
        entry += struct.pack("<I", len(encoded) // 2) + encoded
        while len(entry) % 4:
            entry.append(0)
    return bytes(entry)


class ConversionProperties(unittest.TestCase):
    @given(grids())
    def test_spreadsheet_to_markdown_and_back(self, grid):
        """936e569, bb7c2bd, 85b76a0, fe6b32e, 723cb7d. Keep cells in both paste formats."""
        source = html_table(grid)
        update = converted_clipboard({"html": source})
        self.assertNotIn("html", update)
        self.assertNotIn("HTML Format", update["drop_formats"])
        markdown = update["text"]
        self.assertEqual(markdown, update["markdown"])
        self.assertTrue(markdown.startswith("\n|") and markdown.endswith("|\n"))
        expected = [["\n".join(" ".join(s.split()) for s in v.split("\n")) for v in row] for row in grid]
        self.assertEqual(markdown_table_to_rows(markdown), expected)
        recopy = converted_clipboard({"text": markdown})
        self.assertEqual(recopy["text"], markdown)
        soup = BeautifulSoup(recopy["html"], "html.parser")
        self.assertEqual(soup.meta["charset"], "utf-8")
        for br in soup.find_all("br"):
            self.assertIn("mso-data-placement:same-cell", br["style"])
            br.replace_with("\n")
        self.assertEqual(
            [[c.get_text() for c in r.find_all(["th", "td"])] for r in soup.find_all("tr")], expected
        )
        self.assertIsNone(converted_clipboard({"html": source, "generated": True}))

    @given(st.integers(1, 7), st.integers(1, 7), st.integers(0, 8))
    def test_markdown_width_only_matters_without_existing_html(self, width, separators, n):
        """1610fb6, 4fc8764. Escaped pipes are data; with HTML the original wins."""
        header = "|" + "|".join(["x" + "\\" * (2 * n + 1) + "|y"] * width) + "|"
        md = header + "\n|" + "---|" * separators + "\n|" + "--|" * width
        self.assertIsNone(converted_clipboard({"text": md, "html": html_table([["A", "B"], ["x", "y"]])}))
        update = converted_clipboard({"text": md})
        if width == separators:
            self.assertEqual(markdown_table_to_rows(update["text"])[-1], ["--"] * width)
        else:
            self.assertIsNone(update)

    @given(st.integers(1, 5), st.integers(1, 5), st.integers(0, 4))
    def test_effective_shape_decides_automatic_conversion(self, height, width, blank_cols):
        """5bfc62e. Empty trailing columns do not turn a copied list into a table."""
        grid = [["v"] * width + [""] * blank_cols for _ in range(height)]
        result = converted_clipboard({"html": html_table(grid)})
        if min(height, width) < 2:
            self.assertIsNone(result)
        else:
            self.assertEqual(markdown_table_to_rows(result["text"]), [["v"] * width] * height)

    @given(st.integers(2, 6), st.lists(st.booleans(), min_size=1, max_size=6))
    def test_fill_repeats_only_group_headings_and_left_category_blanks(self, span, gaps):
        """68abd14, 258f413. Merge width and the position of the first complete data column matter."""
        group = '<tr><td colspan="2">Keys</td><td colspan="' + str(span) + '">Group</td></tr>'
        leaf = ["Category", "Item", *[f"V{i}" for i in range(span)]]
        originals = [["G0", "row0", "value", *([""] * (span - 1))]]
        for i, gap in enumerate([True, *gaps], 1):
            originals.append(["" if gap else f"G{i}", f"row{i}", *([""] * span)])
        rows = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>" for row in [leaf, *originals])
        for fill in (True, False):
            actual = markdown_table_to_rows(
                converted_clipboard({"html": "<table>" + group + rows + "</table>"}, fill)["text"]
            )
            expected = [list(row) for row in originals]
            if fill:
                last = ""
                for row in expected:
                    last = row[0] or last
                    row[0] = last
            self.assertEqual(
                actual[0],
                ["Keys", "Keys" if fill else "", "Group", *(["Group" if fill else ""] * (span - 1))],
            )
            self.assertEqual(actual[1:], [leaf, *expected])

    @given(
        st.lists(st.integers(0, 1000), min_size=2, max_size=6),
        st.sampled_from(["", "\r\n", "<!--gap-->", "<p> </p>"]),
    )
    def test_adjacent_tables_keep_count_order_and_repeated_tables(self, numbers, gap):
        """26ccfb5. A block for each top-level table, even when two blocks are identical."""
        rows = [[["Key", "Value"], ["entry", str(n)]] for n in numbers]
        html = gap.join(map(html_table, rows))
        update = converted_clipboard({"html": extract_cf_html(build_cf_html(html))})
        blocks = update["markdown"].strip().split("\n\n")
        self.assertEqual(list(map(markdown_table_to_rows, blocks)), rows)
        self.assertEqual(update["markdown"], update["text"])

    @given(
        st.sampled_from(["", "<o:p></o:p>", '<html xmlns:o="urn:schemas-microsoft-com:office:office">']),
        st.integers(1, 6),
        st.integers(1, 5),
        st.integers(2, 5),
    )
    def test_documents_keep_prose_and_only_word_gets_structured_markdown(self, office, level, indent, count):
        """a391630, 040a0f1, 99c1265, 5bfc62e, f297717, f4a40d8."""
        title = f"제목{level}"
        link = '<a href="https://example.test/">문서</a>'
        tables = [html_table([["H", "V"], ["셀", str(i)]]) for i in range(count)]
        doc = (
            office
            + f"<h{level}>{title}</h{level}><!--PRIVATE--><ul><li>첫\r\n"
            + " " * indent
            + "항목</li></ul><p>"
            + link
            + "</p>"
            + "".join(tables)
            + "<p>끝</p>"
        )
        update = converted_clipboard({"html": doc})
        value = update["text"]
        self.assertNotIn("HTML Format", update["drop_formats"])
        self.assertNotIn("html", update)
        self.assertNotIn("PRIVATE", value)
        expected = [title, "첫", "항목", "문서", *[f"| 셀 | {i} |" for i in range(count)], "끝"]
        offsets = [value.index(part) for part in expected]
        self.assertEqual(offsets, sorted(offsets))
        if office:
            self.assertEqual(value, update["markdown"])
            self.assertIn("#" * level + " " + title, value)
            self.assertIn("- 첫 항목", value)
            self.assertIn("[문서](https://example.test/)", value)
        else:
            self.assertNotIn("markdown", update)

    @given(
        st.sampled_from(["https://host/", "http://host/", "mailto:"]),
        st.text(alphabet="ab12 |<>()", min_size=1, max_size=15),
        st.booleans(),
    )
    def test_cell_links_retain_url_and_table_width(self, scheme, path, autolink):
        """6b637f3. Hrefs containing Markdown delimiters stay inside the original cell."""
        url = scheme + "x" + path + "x"
        label = url if autolink else "링크"
        html = html_table([["H", "V"], ["LABEL", "tail"]]).replace(
            "LABEL", f'<a href="{escape(url)}">{escape(label)}</a>'
        )
        safe_url = "".join(f"%{ord(c):02X}" if c in " |<>()" else c for c in url)
        # Office collapses repeated spaces in visible link labels.
        label = " ".join(label.split())
        expected = f"<{safe_url}>" if label == url else f"]({safe_url})"
        update = converted_clipboard({"html": html})
        self.assertIn(expected, update["markdown"])
        self.assertEqual(len(markdown_table_to_rows(update["text"])[1]), 2)

    @given(st.integers(1, 5), st.integers(1, 6), st.sampled_from(["\n", "\r\n"]))
    def test_office_formatting_whitespace_is_not_an_extra_cell_break(self, breaks, spaces, eol):
        """e9afd21, 85b76a0. Count real BR elements independently of source indentation."""
        padding = eol + " " * spaces
        fragment = (
            'a<span style="mso-spacerun:yes">&nbsp;'
            + padding
            + "</span>b"
            + ("<br />" + padding) * breaks
            + "c"
        )
        html = html_table([["H", "V"], ["BODY", "tail"]]).replace("BODY", fragment)
        self.assertEqual(
            markdown_table_to_rows(html_table_to_markdown(html))[1][0], "a b" + "\n" * breaks + "c"
        )

    @given(
        line,
        st.sampled_from(["tr", "TR", "tr class='data'", "track", "tr-thing", "trail"]),
        st.sampled_from(["utf-8", "utf-16", "cp1252"]),
    )
    def test_cf_html_row_boundaries_offsets_and_legacy_encoding(self, text, tag, encoding):
        """0a758e6, d18bd06. Byte offsets may select only the interior of Excel's table."""
        if encoding == "cp1252":
            text = "café €" + text.encode(encoding, "replace").decode(encoding)
        fragment = f"<{tag}><td>{escape(text)}</td></{tag.split()[0]}>"
        body = fragment.encode(encoding)
        header = b"Version:1.0\r\nStartFragment:%010d\r\nEndFragment:%010d\r\n"
        prefix = "<table data-origin='한🙂'>".encode()
        offset = len(header % (0, 0)) + len(prefix)
        raw = header % (offset, offset + len(body)) + prefix + body + b"</table>\0"
        expected = f"<table>{fragment}</table>" if tag.split()[0].lower() == "tr" else fragment
        self.assertEqual(extract_cf_html(raw), expected)

    @given(
        st.dictionaries(st.text(alphabet="ab한🙂", min_size=1, max_size=6), line, max_size=5),
        line,
        line,
        st.booleans(),
    )
    def test_browser_payload_changes_only_the_markdown_entry(self, other, before, after, replace):
        """fe6b32e. Independently encode UTF-16 lengths/padding, including surrounding MIME entries."""

        def packed(entries):
            payload = b"".join(pickle_entry(k, v) for k, v in entries.items())
            return struct.pack("<II", len(payload) + 4, len(entries)) + payload

        entries = {"text/markdown": before} if replace else {}
        entries.update(other)
        blob = packed(entries)
        expected = packed({**entries, "text/markdown": after})
        self.assertEqual(with_markdown(after, blob), expected)
        self.assertEqual(with_markdown(after, expected), expected)
        self.assertIsNone(with_markdown(after, blob[:-1]))
