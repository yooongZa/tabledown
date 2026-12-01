"""Persist macOS preferences in NSUserDefaults."""
from Foundation import NSUserDefaults

from .logger import log

FILL_BLANKS_KEY = "com.tabledown.app.fill_blanks"
FILL_BLANKS_DEFAULT = False
WELCOME_SHOWN_KEY = "com.tabledown.app.welcome_shown"


def _load(key, on_error):
    try:
        # boolForKey: returns NO for an unset preference.
        return bool(NSUserDefaults.standardUserDefaults().boolForKey_(key))
    except Exception as exc:
        log(f"failed to read {key}: {exc}")
        return on_error


def _save(key, value):
    try:
        NSUserDefaults.standardUserDefaults().setBool_forKey_(bool(value), key)
    except Exception as exc:
        log(f"failed to save {key}: {exc}")


def load_fill_blanks() -> bool:
    return _load(FILL_BLANKS_KEY, FILL_BLANKS_DEFAULT)


def save_fill_blanks(enabled: bool) -> None:
    _save(FILL_BLANKS_KEY, enabled)


def load_welcome_shown() -> bool:
    return _load(WELCOME_SHOWN_KEY, True)  # Skip the welcome if a read fails.


def save_welcome_shown(shown: bool = True) -> None:
    _save(WELCOME_SHOWN_KEY, shown)
