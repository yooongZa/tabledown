"""Offline index regressions. No Excel session, Node executable, or network."""
from __future__ import annotations

import base64
from io import BytesIO
import sys
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from tablemark import excel_index as index


def _archive(*parts):
    out = BytesIO()
    with ZipFile(out, "w") as z:
        for name in parts:
            z.writestr(name, b"invalid test workbook")
    return out.getvalue()


@unittest.skipUnless(sys.platform == "darwin", "JavaScriptCore is a macOS dependency")
class ExcelIndexTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import objc
        from Foundation import NSAutoreleasePool

        pool = NSAutoreleasePool.alloc().init()
        try:
            objc.loadBundle("JavaScriptCore", {}, bundle_path="/System/Library/Frameworks/JavaScriptCore.framework")
            ctx = objc.lookUpClass("JSContext").alloc().init()
            index._run(ctx, index._library())
            index._run(ctx, """
                const wb = XLSX.utils.book_new();
                const ws = XLSX.utils.aoa_to_sheet([
                    ['매출', 938291, 0.25], ['=B1', 's'.repeat(65), 2]
                ]);
                ws.C1.z = '0.00%';
                ws.C2.f = '1+1';
                XLSX.utils.book_append_sheet(wb, ws, 'A');
                XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['단위']]), "B's");
                XLSX.utils.book_set_sheet_visibility(wb, 1, 1);
            """)
            cls.xlsx = base64.b64decode(index._run(
                ctx, 'XLSX.write(wb,{bookType:"xlsx",type:"base64"})'
            ).toString())
            cls.xlsb = base64.b64decode(index._run(
                ctx, 'XLSX.write(wb,{bookType:"xlsb",type:"base64"})'
            ).toString())
        finally:
            del pool

    def test_index_excludes_amounts_and_preserves_sheet_order_formats_and_titles(self):
        for data, suffix in [(self.xlsx, ".XLSX"), (self.xlsb, ".xlsb")]:
            with self.subTest(suffix=suffix):
                result = index.build(data, suffix)
                self.assertEqual(result["sheets"], ("A", "B's"))
                self.assertEqual(result["hidden"], {"B's"})
                cells = result["cells"]
                self.assertEqual(cells["A", "A1"][2], "매출")
                self.assertEqual(cells["A", "B1"], ("number", None, None, "General"))
                self.assertEqual(cells["A", "C1"], ("number", None, None, "0.00%"))
                self.assertEqual(cells["A", "A2"][:3], ("text", None, "=B1"))
                self.assertIsNone(cells["A", "B2"][2])
                self.assertNotIn("938291", repr(result))
                if suffix == ".XLSX":
                    self.assertEqual(cells["A", "C2"][1], "=1+1")

    def test_legacy_base64_matches_current_decoder(self):
        expected = index.build(self.xlsx, ".xlsx")
        legacy = index._DECODE.replace("typeof Uint8Array.fromBase64 === 'function'", "false")
        with patch.object(index, "_DECODE", legacy):
            self.assertEqual(index.build(self.xlsx, ".xlsx"), expected)

    def test_checksum_fails_without_using_the_changed_script(self):
        with patch.object(index, "_DIGEST", "0" * 64):
            with self.assertRaisesRegex(ValueError, "^excel_index_unavailable$"):
                index.build(self.xlsx, ".xlsx")

    def test_untrusted_files_are_rejected_before_javascript(self):
        with patch.object(index, "_decode") as decode:
            for data, suffix in [
                (b"not a workbook", ".xlsx"), (self.xlsx, ".xlsb"), (self.xlsx, ".xls"),
                (_archive("xl/workbook.xml", "xl/WORKBOOK.XML"), ".xlsx"),
                (_archive("xl/workbook.xml", "../other"), ".xlsx"),
                (_archive("xl/workbook.xml", "xl/workbook.bin"), ".xlsx"),
            ]:
                with self.assertRaisesRegex(ValueError, "^excel_index_unavailable$"):
                    index.build(data, suffix)
            for limit in ("MAX_FILE", "MAX_EXPANDED"):
                with patch.object(index, limit, 1), self.assertRaises(ValueError):
                    index.build(self.xlsx, ".xlsx")
            decode.assert_not_called()

    def test_qualify_only_local_references_not_literals_or_external_names(self):
        tokens = {s: index._sheet_token(s) for s in ("C1", "Costs", "Cost data", "B's")}
        self.assertEqual(index._xlsb_formula('=C1!A1+"C1!A1"+[Other.xlsx]C1!A1', tokens),
                         '=\'C1\'!A1+"C1!A1"+[Other.xlsx]C1!A1')
        self.assertEqual(index._xlsb_formula("='Costs'!A2+'B''s'!B3+'Cost data'!C3", tokens),
                         "=Costs!A2+'B''s'!B3+'Cost data'!C3")
