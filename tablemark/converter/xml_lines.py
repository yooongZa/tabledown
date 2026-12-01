"""Stream indented XML into a UTF-8 byte budget."""
from io import StringIO
from xml.sax.saxutils import escape

_ATTR = {"\n": "&#10;", "\r": "&#13;", "\t": "&#9;"}
_DOUBLE_QUOTED = {**_ATTR, '"': "&quot;"}
_FORMULA_ATTR = {**_DOUBLE_QUOTED, "\t": "&#09;"}


class BoundedXmlLines:
    def __init__(self, max_bytes: int, error_type: type[ValueError], indent="  ", *, fixed_quotes=False) -> None:
        self.remaining = max_bytes
        self.error_type = error_type
        self.indent = indent
        self.fixed_quotes = fixed_quotes
        self.buffer = StringIO()
        self.separator = ""

    def ensure_minimum_line_characters(self, minimum_characters: int) -> None:
        self._check(minimum_characters + len(self.separator))

    def _check(self, size):
        if size > self.remaining:
            raise self.error_type("표 XML이 너무 큽니다")

    def _write(self, text):
        size = len(text.encode("utf-8"))
        self._check(size)
        self.buffer.write(text)
        self.remaining -= size

    def append(self, line: str) -> None:
        self.ensure_minimum_line_characters(len(line))
        self._write(self.separator + line)
        self.separator = "\n"

    def _escaped(self, value, entities):
        self._check(len(value))
        for offset in range(0, len(value), 8192):
            self._write(escape(value[offset:offset + 8192], entities))

    def element(self, depth, tag, attrs=None, *, opening=False, text=None):
        fields = [(name, value) for name, value in (attrs or {}).items() if value is not None]
        minimum = depth * len(self.indent) + len(tag) + 2 + len(text or "")
        self.ensure_minimum_line_characters(minimum + sum(len(k) + len(v) + 4 for k, v in fields))
        self.append(f"{self.indent * depth}<{tag}")
        for name, value in fields:
            single = not self.fixed_quotes and '"' in value and "'" not in value
            quote = "'" if single else '"'
            entities = _ATTR if single else _DOUBLE_QUOTED
            self._write(f" {name}={quote}")
            self._escaped(value, _FORMULA_ATTR if self.fixed_quotes else entities)
            self._write(quote)
        self._write(">" if opening or text is not None else " />")
        if text is not None:
            self._escaped(text, {})
            self._write(f"</{tag}>")

    def close(self, depth, tag):
        self.append(f"{self.indent * depth}</{tag}>")

    def render(self) -> str:
        return self.buffer.getvalue()
