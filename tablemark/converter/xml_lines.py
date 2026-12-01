"""UTF-8 byte limits for line-oriented XML exports."""


class BoundedXmlLines:
    """Accumulate XML lines without ever materializing an oversized document."""

    def __init__(self, max_bytes: int, error_type: type[ValueError]) -> None:
        self._max_bytes = max_bytes
        self._error_type = error_type
        self._byte_count = 0
        self._lines: list[str] = []

    def append(self, line: str) -> None:
        separator_bytes = 1 if self._lines else 0
        next_byte_count = (
            self._byte_count + separator_bytes + len(line.encode("utf-8"))
        )
        if next_byte_count > self._max_bytes:
            raise self._error_type("표 XML이 너무 큽니다")
        self._lines.append(line)
        self._byte_count = next_byte_count

    def ensure_minimum_line_characters(self, minimum_characters: int) -> None:
        """Reject a line before escaping a value that cannot possibly fit.

        Every Unicode code point takes at least one UTF-8 byte and XML escaping
        only grows text, so the character count is a safe lower bound.
        """

        separator_bytes = 1 if self._lines else 0
        if (
            self._byte_count + separator_bytes + minimum_characters
            > self._max_bytes
        ):
            raise self._error_type("표 XML이 너무 큽니다")

    def render(self) -> str:
        return "\n".join(self._lines)
