"""Carbon hotkeys share one main-loop handler, which dispatches by EventHotKeyID."""
import ctypes
from ctypes import CFUNCTYPE, POINTER, Structure, byref, c_int32, c_uint32, c_ulong, c_void_p

from .logger import log

CMD, CONTROL, SHIFT, OPTION = 0x0100, 0x1000, 0x0200, 0x0800
KEY_X, KEY_T, KEY_COMMA = 7, 17, 43  # macOS virtual keycodes
_EVENT_CLASS_KEYBOARD = int.from_bytes(b"keyb", "big")
_EVENT_HOTKEY_PRESSED = 6
_HOTKEY_SIGNATURE = int.from_bytes(b"TDWN", "big")
_PARAM_DIRECT_OBJECT = int.from_bytes(b"----", "big")
_TYPE_EVENT_HOTKEY_ID = int.from_bytes(b"hkid", "big")


class _EventTypeSpec(Structure):
    _fields_ = [("eventClass", c_uint32), ("eventKind", c_uint32)]


class _EventHotKeyID(Structure):
    _fields_ = [("signature", c_uint32), ("id", c_uint32)]


_HANDLER_PROTO = CFUNCTYPE(c_int32, c_void_p, c_void_p, c_void_p)


def _load_carbon():
    try:
        carbon = ctypes.CDLL("/System/Library/Frameworks/Carbon.framework/Carbon")
        carbon.GetApplicationEventTarget.restype = c_void_p
        # OSStatus is ctypes' default signed int return. ByteCount is unsigned long.
        carbon.InstallEventHandler.argtypes = (
            c_void_p, _HANDLER_PROTO, c_uint32, POINTER(_EventTypeSpec), c_void_p, POINTER(c_void_p),
        )
        carbon.RegisterEventHotKey.argtypes = (
            c_uint32, c_uint32, _EventHotKeyID, c_void_p, c_uint32, POINTER(c_void_p),
        )
        carbon.UnregisterEventHotKey.argtypes = (c_void_p,)
        carbon.GetEventParameter.argtypes = (
            c_void_p, c_uint32, c_uint32, POINTER(c_uint32), c_ulong, POINTER(c_ulong), c_void_p,
        )
        return carbon
    except (AttributeError, OSError) as exc:
        log(f"Carbon hotkeys unavailable: {exc}")
        return None


class GlobalHotkeys:
    def __init__(self):
        self._carbon = None
        self._handler_ref = c_void_p()
        self._handler_func = None  # Carbon does not retain Python callbacks.
        self._specs = []
        self._bindings = {}
        self._hotkey_refs = []
        self._next_id = 1
        self.registered = False

    def add(self, key_code: int, modifiers: int, callback) -> "GlobalHotkeys":
        self._specs.append((key_code, modifiers, callback))
        return self

    def register(self) -> bool:
        if self.registered:
            return True
        carbon = self._carbon or _load_carbon()
        if carbon is None:
            return False
        self._carbon = carbon
        try:
            target = carbon.GetApplicationEventTarget()
            if not target:
                log("GetApplicationEventTarget returned null")
                return False
            if not self._handler_ref:
                self._handler_func = _HANDLER_PROTO(self._on_hotkey)
                spec = _EventTypeSpec(_EVENT_CLASS_KEYBOARD, _EVENT_HOTKEY_PRESSED)
                status = carbon.InstallEventHandler(
                    target, self._handler_func, 1, byref(spec), None, byref(self._handler_ref),
                )
                if status:
                    log(f"InstallEventHandler failed: status={status}")
                    return False
            for key_code, modifiers, callback in self._specs:
                key_id = self._next_id
                self._next_id += 1
                ref = c_void_p()
                status = carbon.RegisterEventHotKey(
                    key_code, modifiers, _EventHotKeyID(_HOTKEY_SIGNATURE, key_id), target, 0, byref(ref),
                )
                if status:
                    log(f"RegisterEventHotKey failed (code={key_code}): status={status}")
                    continue
                self._bindings[key_id] = callback
                self._hotkey_refs.append(ref)
        except Exception as exc:
            log(f"hotkey registration raised: {exc}")
            return False
        self.registered = bool(self._bindings)
        if self.registered:
            log(f"global hotkeys registered: {len(self._bindings)}")
        return self.registered

    def _fired_hotkey_id(self, event) -> int:
        if not event or self._carbon is None:
            return 0
        key = _EventHotKeyID()
        status = self._carbon.GetEventParameter(
            event, _PARAM_DIRECT_OBJECT, _TYPE_EVENT_HOTKEY_ID, None, ctypes.sizeof(key), None, byref(key),
        )
        return 0 if status else key.id

    def _on_hotkey(self, _call_ref, event, _user_data) -> int:
        try:
            callback = self._bindings.get(self._fired_hotkey_id(event))
            if callback is None and len(self._bindings) == 1:
                callback = next(iter(self._bindings.values()))
            if callback is not None:
                callback(None)
        except Exception as exc:
            log(f"hotkey callback raised: {exc}")
        return 0

    def unregister(self) -> None:
        for ref in self._hotkey_refs:
            if ref:
                try:
                    self._carbon.UnregisterEventHotKey(ref)
                except Exception as exc:
                    log(f"UnregisterEventHotKey raised: {exc}")
        self._hotkey_refs.clear()
        self._bindings.clear()
        self.registered = False
