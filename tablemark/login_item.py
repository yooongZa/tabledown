"""Use SMAppService as the source of truth for launch-at-login state."""
import platform

from .logger import log

try:
    import ServiceManagement as _SM
except ImportError:
    _SM = None

_SMAppService = getattr(_SM, "SMAppService", None)
_STATUS_ENABLED = getattr(_SM, "SMAppServiceStatusEnabled", 1)


def is_supported() -> bool:
    try:
        return _SMAppService is not None and int(platform.mac_ver()[0].partition(".")[0]) >= 13
    except ValueError:
        return False


def _service():
    try:
        return _SMAppService.mainAppService() if is_supported() else None
    except Exception as exc:
        log(f"SMAppService.mainAppService failed: {exc}")


def is_enabled() -> bool:
    service = _service()
    try:
        return service is not None and int(service.status()) == int(_STATUS_ENABLED)
    except Exception as exc:
        log(f"SMAppService status check failed: {exc}")
        return False


def set_enabled(enabled: bool) -> bool:
    service = _service()
    if service is None:
        return False
    try:
        toggle = service.registerAndReturnError_ if enabled else service.unregisterAndReturnError_
        ok, error = toggle(None)
        if not ok:
            log(f"SMAppService toggle failed: {error}")
    except Exception as exc:
        log(f"SMAppService toggle raised: {exc}")
    return is_enabled()
