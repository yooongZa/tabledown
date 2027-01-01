"""Late-bound, read-only Excel calls on the current COM apartment.

Excel exposes the same Range interface on each cell. Discovering its entire
type information per object takes much longer than fetching the display text.
Resolve just the properties we use, without caching Excel objects or values.
"""
import pythoncom

_DISPATCH = pythoncom.TypeIIDs[pythoncom.IID_IDispatch]
_GET = pythoncom.DISPATCH_PROPERTYGET
_METHOD = pythoncom.DISPATCH_METHOD
# Same LCID as win32com.client.dynamic for discovery and invocation.
_LCID = 0
_UNKNOWN_NAME = -2147352570  # DISP_E_UNKNOWNNAME
_MISSING_MEMBER = -2147352573  # DISP_E_MEMBERNOTFOUND


def GetActiveObject(name):
    """Attach to an existing application, never create another Excel instance."""
    active = pythoncom.GetActiveObject(name).QueryInterface(pythoncom.IID_IDispatch)
    return _Reader(active)


class _Reader:
    __slots__ = ("_obj", "_ids")

    def __init__(self, obj, ids=None):
        self._obj = obj
        self._ids = {} if ids is None else ids

    def _read(self, name, flags, *args):
        try:
            if name not in self._ids:
                self._ids[name] = self._obj.GetIDsOfNames(_LCID, name)
            value = self._obj.Invoke(self._ids[name], _LCID, flags, True, *args)
        except pythoncom.com_error as exc:
            # Let getattr(default) and older-Excel fallbacks see missing
            # properties. Busy, permission and other COM errors must propagate.
            if exc.hresult in (_UNKNOWN_NAME, _MISSING_MEMBER):
                raise AttributeError(name) from None
            raise
        return _Reader(value) if isinstance(value, _DISPATCH) else value

    def __getattr__(self, name):
        if name.startswith("_"):
            raise AttributeError(name)
        return self._read(name, _GET)

    def Item(self, index):
        return self._read("Item", _GET, index)

    def Range(self, address):
        return self._read("Range", _GET, address)

    def SpecialCells(self, kind):
        return self._read("SpecialCells", _METHOD, kind)

    def Intersect(self, first, second):
        return self._read("Intersect", _METHOD, first._obj, second._obj)

    def __iter__(self):
        # Only Range.Cells is enumerated. Share member IDs solely among cells
        # of that one range. Stop between batches for the caller's cancel check.
        enum = self._obj.InvokeTypes(pythoncom.DISPID_NEWENUM, _LCID, _METHOD | _GET, (13, 10), ())
        cells = enum.QueryInterface(pythoncom.IID_IEnumVARIANT)
        ids = {}
        while batch := cells.Next(32):
            for cell in batch:
                if not isinstance(cell, _DISPATCH):
                    raise TypeError("invalid Excel cell")
                yield _Reader(cell, ids)
