"""Chromium DataTransfer custom data: a little-endian base::Pickle of UTF-16 pairs."""
import struct

MAC_WEB_CUSTOM_TYPE = "org.chromium.web-custom-data"
WINDOWS_WEB_CUSTOM_TYPE = "Chromium Web Custom MIME Data Format"
_MAX_BYTES = 16 * 1024 * 1024


def _read_string(raw, offset):
    units, = struct.unpack_from("<I", raw, offset)
    start = offset + 4
    end = start + units * 2
    aligned = (end + 3) & ~3
    if aligned > len(raw):
        raise ValueError("truncated Chromium string")
    return raw[start:end].decode("utf-16-le"), aligned


def _pack_string(data):
    return struct.pack("<I", len(data) // 2) + data + b"\0" * (-len(data) % 4)


_MARKDOWN_KEY = _pack_string("text/markdown".encode("utf-16-le"))


def with_markdown(markdown: str, existing: bytes | None = None) -> bytes | None:
    """Replace just text/markdown, preserving the bytes of other valid MIME entries."""
    raw = struct.pack("<II", 4, 0) if existing is None else existing
    if not 8 <= len(raw) <= _MAX_BYTES or len(markdown) > _MAX_BYTES // 2:
        return None
    size, count = struct.unpack_from("<II", raw)
    if size < 4 or size + 4 > len(raw) or count > (size - 4) // 8:
        return None
    raw = raw[:size + 4]
    start = end = len(raw)  # Append if Markdown isn't already present.
    offset = 8
    seen = set()
    try:
        for _ in range(count):
            entry = offset
            key, offset = _read_string(raw, offset)
            _, offset = _read_string(raw, offset)
            if key in seen:
                return None
            seen.add(key)
            if key == "text/markdown":
                start, end = entry, offset
    except (ValueError, struct.error):
        return None
    if offset != len(raw):
        return None

    value = markdown.encode("utf-16-le")
    size += len(_MARKDOWN_KEY) + 4 + len(value) + (-len(value) % 4) - (end - start)
    if 4 + size > _MAX_BYTES:
        return None
    header = struct.pack("<II", size, count + (start == end))
    return b"".join((header, raw[8:start], _MARKDOWN_KEY, _pack_string(value), raw[end:]))
