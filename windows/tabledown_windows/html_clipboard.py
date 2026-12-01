"""Read and write the byte offsets in a Windows CF_HTML header."""
import re

CF_HTML_FORMAT_NAME = "HTML Format"
_HEADER = (
    b"Version:0.9\r\nStartHTML:%010d\r\nEndHTML:%010d\r\n"
    b"StartFragment:%010d\r\nEndFragment:%010d\r\n"
)


def build_cf_html(fragment: str) -> bytes:
    prefix = b"<html><body><!--StartFragment-->"
    suffix = b"<!--EndFragment--></body></html>"
    body = fragment.encode("utf-8")
    start_html = len(_HEADER % (0, 0, 0, 0))
    start = start_html + len(prefix)
    end = start + len(body)
    return _HEADER % (start_html, end + len(suffix), start, end) + prefix + body + suffix


def extract_cf_html(data: bytes | str) -> str:
    raw = (data if isinstance(data, bytes) else data.encode("utf-8")).rstrip(b"\0")
    header = raw[:4096].decode("ascii", errors="ignore")

    def offset(boundary):
        # Excel normally supplies fragment offsets. Fall back independently to HTML offsets.
        fragment = _header_int(header, boundary + "Fragment")
        if fragment is not None and fragment <= len(raw):
            return fragment
        return _header_int(header, boundary + "HTML")

    start, end = offset("Start"), offset("End")
    if start is not None and end is not None and start < end:
        raw = raw[start:end]
    return _ensure_table_wrapper(_decode_html(raw))


def _header_int(header, name):
    match = re.search(rf"^{name}:(\d+)", header, re.MULTILINE)
    try:
        return int(match[1]) if match else None
    except ValueError:  # An oversized decimal field can exceed Python's int limit.
        return None


def _ensure_table_wrapper(html: str) -> str:
    # Excel and Sheets can put the fragment markers inside the actual <table>.
    lowered = html.lower()
    if re.search(r"<tr[\s/>]", lowered) and "<table" not in lowered:
        return f"<table>{html}</table>"
    return html


def _decode_html(data: bytes) -> str:
    encodings = ("utf-8", "cp1252")
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        encodings = ("utf-16", *encodings)  # Only a BOM declares UTF-16.
    for encoding in encodings:
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")
