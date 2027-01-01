"""Exercise Excel's late-bound interface without launching an application."""
import importlib.util
from pathlib import Path
import sys
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, call, patch

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT), str(ROOT / "windows")]
from tabledown_windows import excel_formula


class ComError(Exception):
    def __init__(self, code):
        self.hresult = code


class Dispatch:
    def __init__(self, **values):
        self.GetIDsOfNames = Mock(side_effect=self._lookup)
        self.Invoke = Mock(side_effect=lambda name, *args: values[name])
        self.values = values

    def _lookup(self, locale, name):
        if name not in self.values:
            raise ComError(-2147352570)
        return name


class ExcelDispatchTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.com = SimpleNamespace(
            TypeIIDs={"dispatch": Dispatch}, IID_IDispatch="dispatch",
            DISPATCH_PROPERTYGET=2, DISPATCH_METHOD=1, DISPID_NEWENUM=-4,
            IID_IEnumVARIANT="enum", com_error=ComError, GetActiveObject=Mock(),
        )
        source = ROOT / "windows" / "tabledown_windows" / "excel_dispatch.py"
        spec = importlib.util.spec_from_file_location("dispatch_test", source)
        cls.adapter = importlib.util.module_from_spec(spec)
        with patch.dict(sys.modules, {"pythoncom": cls.com}):
            spec.loader.exec_module(cls.adapter)

    def test_unknown_member_fallback_without_masking_other_failures(self):
        raw = Dispatch(Count=27)
        region = self.adapter._Reader(raw)
        self.assertEqual(excel_formula._range_count(region), 27)
        for name in ("Visible", "HasFormula", "Value"):
            self.assertEqual(getattr(region, name, "missing"), "missing")
        raw.Invoke.side_effect = ComError(-2147352573)
        self.assertIsNone(getattr(region, "Count", None))
        raw.Invoke.side_effect = ComError(-2147418111)
        with self.assertRaises(ComError):
            getattr(region, "Count", None)

    def test_read_only_properties_methods_and_range_arguments(self):
        cell = Dispatch(Text="원")
        area = Dispatch(Item=cell, SpecialCells=cell)
        active = Dispatch(Range=area, Intersect=area)
        self.com.GetActiveObject.return_value.QueryInterface.return_value = active
        excel = self.adapter.GetActiveObject("Excel.Application")
        region = excel.Range("$A$1:$C$8")
        selected = region.SpecialCells(-4123)
        self.assertEqual(excel.Intersect(region, selected).Item(1).Text, "원")
        self.com.GetActiveObject.assert_called_once_with("Excel.Application")
        self.assertEqual(active.Invoke.call_args_list, [
            call("Range", 0, 2, True, "$A$1:$C$8"), call("Intersect", 0, 1, True, area, cell),
        ])
        self.assertEqual(area.Invoke.call_args_list, [
            call("SpecialCells", 0, 1, True, -4123), call("Item", 0, 2, True, 1),
        ])

    def test_short_batches_share_ids_only_within_one_enumeration(self):
        raw = Dispatch()
        raw.InvokeTypes = Mock()
        enum = raw.InvokeTypes.return_value.QueryInterface.return_value
        cells = [Dispatch(Text=str(i)) for i in range(4)]
        enum.Next.side_effect = [cells[:1], cells[1:], (), cells[2:], (), (None,)]
        region = self.adapter._Reader(raw)
        self.assertEqual([c.Text for c in region], ["0", "1", "2", "3"])
        self.assertEqual([c.GetIDsOfNames.call_count for c in cells], [1, 0, 0, 0])
        self.assertEqual([c.Text for c in region], ["2", "3"])
        self.assertEqual([c.GetIDsOfNames.call_count for c in cells], [1, 0, 1, 0])
        with self.assertRaises(TypeError):
            list(region)
