"""Windows format names used by the shared clipboard converter."""
from tablemark.converter.clipboard import convert_clipboard, markdown_paste_block
from .html_clipboard import CF_HTML_FORMAT_NAME

WINDOWS_HTML_FORMATS = {CF_HTML_FORMAT_NAME}
WINDOWS_RENDERED_FORMATS = {
    "Bitmap", "DeviceIndependentBitmap", "DeviceIndependentBitmapV5",
    "EnhancedMetafile", "MetafilePict", "PNG", "Rich Text Format",
}
WINDOWS_DROP_FORMATS = WINDOWS_RENDERED_FORMATS


def converted_clipboard(content: dict, fill_blanks: bool = False) -> dict | None:
    return convert_clipboard(
        content, fill_blanks, drop_key="drop_formats", rendered_formats=WINDOWS_DROP_FORMATS
    )
