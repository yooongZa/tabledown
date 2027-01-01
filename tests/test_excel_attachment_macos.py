"""No real preferences, user scripts, Excel processes or clipboard are touched."""
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import hashlib
import os
import plistlib
import re
import sys
import threading
import unittest
from unittest.mock import Mock, patch

if sys.platform == "darwin":
    from Foundation import NSAppleEventDescriptor, NSAppleScript

    from tablemark import excel_attachment as adapter, excel_connection, excel_flow, excel_reader
    from tablemark import excel_formula as native, excel_table
    from tablemark.converter.live_flow import Area
    from tests.test_excel_formula_macos import (
        FakeExecutor, area_payload, mask_payload, reference_area, reference_payload,
        single_area, value_area,
    )


@unittest.skipUnless(sys.platform == "darwin", "macOS script attachments")
class AttachmentTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.file = self.dir / "My Reader.scpt"
        self.file.write_bytes(b"fixture")
        self.file.chmod(0o600)
        self.hash = adapter._fingerprint(self.file)
        self.defaults = self._patch(adapter, "NSUserDefaults").standardUserDefaults.return_value
        self.defaults.objectForKey_.return_value = None
        self.directory = self._patch(adapter, "scripts_directory", return_value=self.dir)
        self.run_script = self._patch(adapter, "_execute", return_value=[["tabledown_excel_v1", "ready"]])
        self.direct = FakeExecutor()

    def _patch(self, obj, name, **kw):
        p = patch.object(obj, name, **kw)
        self.addCleanup(p.stop)
        return p.start()

    def _reader(self):
        self.defaults.objectForKey_.return_value = self.hash + "/" + self.file.name
        return adapter.configured_reader(self.direct)

    def test_installation_alone_never_enables_or_runs_an_attachment(self):
        self.assertIs(adapter.configured_reader(self.direct), self.direct)
        self.directory.assert_not_called()
        self.run_script.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_approval_checks_liveness_and_protocol_before_saving(self):
        for invalid in (["ok"], ["tabledown_excel_v2", "ready"], None):
            self.run_script.return_value = [invalid]
            with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
                adapter.connect(self.file.name, self.hash, self.direct)
        self.defaults.setObject_forKey_.assert_not_called()
        self.run_script.return_value = [["tabledown_excel_v1", "ready"]]
        adapter.connect(self.file.name, self.hash, self.direct)
        url, requests, _ = self.run_script.call_args.args
        self.assertTrue(url.isFileReferenceURL())
        self.assertTrue(self.file.samefile(url.path()))
        self.assertEqual(requests, (("check",),))
        self.defaults.setObject_forKey_.assert_called_once_with(self.hash + "/" + self.file.name, adapter._PREFERENCE)
        adapter.disconnect()
        self.defaults.removeObjectForKey_.assert_called_once_with(adapter._PREFERENCE)
        self.assertEqual(self.file.read_bytes(), b"fixture")

    def test_no_excel_means_no_execution_or_settings_change(self):
        with self.assertRaisesRegex(native.ExcelFormulaError, native.EXCEL_NOT_RUNNING):
            adapter.connect(self.file.name, self.hash, FakeExecutor(running=False))
        self.run_script.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_picker_lists_only_owned_regular_scripts_and_ignores_symlinks(self):
        for name in ("source.applescript", ".hidden.scpt", "run.sh", "note\n.scpt", "unsafe.scpt", "empty.scpt"):
            (self.dir / name).write_bytes(b"text" if name != "empty.scpt" else b"")
            (self.dir / name).chmod(0o666 if name == "unsafe.scpt" else 0o600)
        (self.dir / "other.scpt").symlink_to(self.file)
        os.mkfifo(self.dir / "pipe.scpt")
        self.assertEqual(list(adapter.choices(self.dir)), ["My Reader.scpt", "source.applescript"])
        self.run_script.assert_not_called()
        for name in ("../bad.scpt", "/tmp/a.scpt", "src/b.scpt", "new.scpt\u202e", ":", ".applescript"):
            self.assertFalse(adapter._eligible(name))

    def test_replacement_after_approval_fails_without_retry_or_fallback(self):
        reader = self._reader()
        self.file.write_bytes(b"changed")
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            native.read_stable_selected_excel_formulas(reader)
        self.run_script.assert_not_called()
        self.assertEqual(self.direct.sources, [])
        self.file.unlink()
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            excel_table.read_selected_excel_table(reader)
        self.run_script.assert_not_called()

    def test_change_during_handshake_or_copy_disallows_using_the_result(self):
        def change(*args):
            self.file.write_bytes(b"changed")
            return [["tabledown_excel_v1", "ready"]]
        self.run_script.side_effect = change
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            adapter.connect(self.file.name, self.hash, self.direct)
        self.defaults.setObject_forKey_.assert_not_called()

    def test_no_approval_on_cancel_or_corrupt_preference(self):
        self._patch(excel_connection, "NSApplication")
        self._patch(excel_connection, "NSAppleScriptExecutor", return_value=self.direct)
        self._patch(excel_connection, "NSPopUpButton")
        dialog = self._patch(excel_connection, "NSAlert").alloc.return_value.init.return_value
        dialog.runModal.side_effect = lambda: (
            excel_connection.NSAlertFirstButtonReturn + dialog.addButtonWithTitle_.call_count - 1
        )
        self.assertIsNone(excel_connection.choose_reader("ko"))
        self.defaults.objectForKey_.return_value = "corrupt"
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            adapter.configured_reader(self.direct)
        self.run_script.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_no_automatic_access_to_script_if_changed_after_listing(self):
        self._patch(excel_connection, "NSApplication")
        self._patch(excel_connection, "NSAppleScriptExecutor", return_value=self.direct)
        picker = self._patch(excel_connection, "NSPopUpButton").alloc.return_value.initWithFrame_pullsDown_.return_value
        picker.titleOfSelectedItem.return_value = self.file.name
        picker.indexOfSelectedItem.return_value = 1
        dialog = self._patch(excel_connection, "NSAlert").alloc.return_value.init.return_value
        def replace():
            self.file.write_bytes(b"changed")
            return excel_connection.NSAlertFirstButtonReturn + 1
        dialog.runModal.side_effect = replace
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            excel_connection.choose_reader("en")
        self.run_script.assert_not_called()

    def test_user_script_errors_do_not_leak_workbook_or_exception_strings(self):
        reader = self._reader()
        self.run_script.side_effect = PermissionError("confidential workbook")
        with self.assertRaisesRegex(native.ExcelFormulaError, "^connection_failed$"):
            reader.run(("mask",))
        self.run_script.side_effect = None
        for error in (native.AUTOMATION_DENIED, native.AUTOMATION_TIMEOUT, native.EXCEL_UNREACHABLE):
            self.run_script.return_value = [["error", error]]
            with self.assertRaisesRegex(native.ExcelFormulaError, error):
                reader.run(("table",))

    def test_compatible_script_receives_only_typed_data_and_no_workbook_formulas(self):
        reader = self._reader()
        cell = ["flow_root_v1", mask_payload(), [["number", "2"]], "=Sheet2!B1", "present", "=Sheet2!RC[1]"]
        reference = reference_payload([reference_area("$A$1", "Sheet2", "$B$1", ["2"])])
        self.run_script.side_effect = [[cell], [reference]] * 2
        with patch.object(native, "_build_reference_read_script", side_effect=AssertionError), \
                patch.object(native, "_root_script", side_effect=AssertionError):
            s = native.read_stable_selected_excel_formulas(reader)
        self.assertEqual(s.cells[0].formula_a1, "=Sheet2!B1")
        self.assertIsNone(s.flow)
        requests = [args.args[1][0] for args in self.run_script.call_args_list]
        self.assertEqual([r[0] for r in requests], ["root", "references"] * 2)
        self.assertEqual(requests[1], ("references", "Book.xlsx", "Sheet1", "$A$1",
                                      (("$A$1", "Sheet2", "$B$1", 1, 1),), 0, 0))
        self.assertNotIn("=Sheet2", repr(requests))
        self.assertEqual(self.direct.sources, [])

    def test_connection_failure_during_reference_fetch_is_not_a_partial_success(self):
        cell = ["flow_root_v1", mask_payload(), [["number", "5"]], "=B1", "present", "=RC[1]"]
        self.run_script.side_effect = [[cell], FileNotFoundError()]
        with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
            native.read_stable_selected_excel_formulas(self._reader())
        self.assertEqual(self.run_script.call_count, 2)

    def test_group_must_have_compatible_operations_and_one_selection(self):
        reader = self._reader()
        r = ("labels", "B", "S", "$A$1", (("S", "$D$1", 1),))
        for commands in [(), (r,) * 5, (r, ("inputs", *r[1:])), (r, ("labels", "D", *r[2:])),
                         (("mask",), ("mask",)), (r, ("references", *r[1:])),
                         (("inputs", *r[1:]), ("references", "B", "S", "$B$1", ())),
                         (r, ("formats", "B", "Other", *r[3:]))]:
            with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
                reader.run_group(commands)
        self.run_script.assert_not_called()

    def test_mixed_requests_stay_in_order_and_use_one_verified_file(self):
        reader = self._reader()
        coords = ("Book", "Sheet", "$A$1", (("Sheet", "$B$1", 1),))
        for commands in [
            (("inputs", *coords), ("references", *coords[:3], (("$A$1", "Sheet", "$B$1", 1, 1),), 0, 0)),
            (("formats", *coords), ("labels", *coords)),
        ]:
            self.run_script.return_value = [[req[0]] for req in commands]
            self.assertEqual(reader.run_group(commands), self.run_script.return_value)
            self.assertEqual(self.run_script.call_args.args[1], commands)
        self.assertEqual(self.run_script.call_count, 2)


@unittest.skipUnless(sys.platform == "darwin", "macOS script attachments")
class DataTransportTests(unittest.TestCase):
    def test_replacement_while_preparing_a_task_cannot_run(self):
        for edit in ("rename", "rewrite", "identical"):
            with self.subTest(edit=edit), TemporaryDirectory() as directory:
                path = Path(directory) / "reader.applescript"
                path.write_bytes(b"original")
                reader = adapter.AttachedReader(lambda: True, path.name, adapter._fingerprint(path))
                task = Mock()

                def replace(url, _):
                    self.assertTrue(url.isFileReferenceURL())
                    if edit != "rewrite":
                        old = path.rename(path.with_name("previous.applescript"))
                        self.assertTrue(old.samefile(url.path()))
                    path.write_bytes(b"original" if edit == "identical" else b"modified")
                    return task, None

                with patch.object(adapter, "scripts_directory", return_value=path.parent), \
                        patch.object(adapter, "NSUserAppleScriptTask") as cls:
                    cls.alloc.return_value.initWithURL_error_.side_effect = replace
                    with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
                        reader.run(("check",))
                    cls.alloc.return_value.initWithURL_error_.assert_called_once()
                task.executeWithAppleEvent_completionHandler_.assert_not_called()

    def test_missing_file_reference_fails_closed(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "reader.scpt"
            path.write_bytes(b"original")
            reader = adapter.AttachedReader(lambda: True, path.name, adapter._fingerprint(path))
            with patch.object(adapter, "scripts_directory", return_value=path.parent), \
                    patch.object(adapter, "NSURL") as urls, patch.object(adapter, "NSUserAppleScriptTask") as cls:
                urls.fileURLWithPath_.return_value.fileReferenceURL.return_value = None
                with self.assertRaisesRegex(native.ExcelFormulaError, native.CONNECTION_FAILED):
                    reader.run(("check",))
                cls.alloc.assert_not_called()

    def test_apple_event_round_trip_preserves_names_without_script_interpolation(self):
        name = '예산 "계획" & abc'
        event = adapter._event(("inputs", "한글.xlsx", name, "$C$17", ((name, "$A$1", 1),)))
        self.assertEqual(event.paramDescriptorForKeyword_(adapter._four("snam")).stringValue(), "tabledownreadv1")
        data = native._descriptor_to_python(event.paramDescriptorForKeyword_(adapter._four("----")))
        self.assertEqual(data, [["inputs", "한글.xlsx", name, "$C$17", [[name, "$A$1", "1"]]]])
        for bad in ("run script", ("shell", "test"), ("mask", b"opaque"), ("mask", object())):
            with self.assertRaises(native.ExcelFormulaError):
                adapter._event(bad)

    def test_out_of_order_completions_still_match_request_order(self):
        requests = tuple(("labels", "B", "S", "$A$1", (("S", f"$D${i}", 1),)) for i in range(1, 4))
        callbacks = []
        def launch(event, done):
            callbacks.append(done)
            if len(callbacks) == 3:
                for n in (2, 0, 1):
                    callbacks[n](NSAppleEventDescriptor.descriptorWithString_(str(n)), None)
        fake = Mock()
        fake.executeWithAppleEvent_completionHandler_.side_effect = launch
        with patch.object(adapter, "NSUserAppleScriptTask") as cls:
            cls.alloc.return_value.initWithURL_error_.return_value = (fake, None)
            check = Mock()
            self.assertEqual(adapter._execute(Mock(), requests, check), ["0", "1", "2"])
            self.assertEqual(check.call_count, 3)

    def test_timeout_does_not_execute_another_read(self):
        task = Mock()
        with patch.object(adapter, "NSUserAppleScriptTask") as cls, patch.object(adapter, "_FLOW_TIMEOUT", 0):
            cls.alloc.return_value.initWithURL_error_.return_value = (task, None)
            with self.assertRaisesRegex(native.ExcelFormulaError, native.AUTOMATION_TIMEOUT):
                adapter._execute(Mock(), (("labels", "B", "S", "$A$1", ()),), Mock())
        self.assertEqual(task.executeWithAppleEvent_completionHandler_.call_count, 1)

    def test_group_checks_cancellation_before_and_after_issuing_reads(self):
        reader = Mock(uses_data_requests=True, parallel_reads=True)
        reader.run_group.return_value = [[], []]
        cancel = native.ExcelFormulaError(native.CLIPBOARD_CHANGED)
        for sequence, count in [([cancel], 0), ([None, cancel], 1)]:
            reader.reset_mock()
            session = native._SnapshotReader(reader, Mock(side_effect=sequence))
            with self.assertRaisesRegex(native.ExcelFormulaError, native.CLIPBOARD_CHANGED):
                session.read_group((("labels",), ("labels",)))
            self.assertEqual(reader.run_group.call_count, count)


@unittest.skipUnless(sys.platform == "darwin", "macOS script attachments")
class ReaderCoverageTests(unittest.TestCase):
    def test_changed_reader_requires_an_explicit_new_pick(self):
        with (
            patch.object(excel_connection, "NSApplication"),
            patch.object(excel_connection, "NSAlert") as alert,
            patch.object(excel_connection, "NSPopUpButton") as buttons,
            patch.object(adapter, "preference", return_value=("old.scpt", "old")),
            patch.object(adapter, "scripts_directory", return_value=Path("/fixtures")),
            patch.object(adapter, "choices", return_value={"new.scpt": "digest"}),
            patch.object(adapter, "connect") as connect,
        ):
            dialog = alert.alloc.return_value.init.return_value
            dialog.runModal.return_value = excel_connection.NSAlertFirstButtonReturn
            popup = buttons.alloc.return_value.initWithFrame_pullsDown_.return_value
            popup.indexOfSelectedItem.return_value = 0
            self.assertIsNone(excel_connection.choose_reader("ko"))
            popup.selectItemAtIndex_.assert_called_once_with(0)
            connect.assert_not_called()
            dialog.addButtonWithTitle_.return_value.setEnabled_.assert_called_with(False)
            target = popup.setTarget_.call_args.args[0]
            popup.indexOfSelectedItem.return_value = 1
            target.selectReader_(popup)
            dialog.addButtonWithTitle_.return_value.setEnabled_.assert_called_with(True)

    def test_ordinary_table_copy_uses_only_table_command(self):
        from tests.test_excel_table_macos import table_payload
        data = table_payload(["Item", "Amount", "A", "3"])
        reader = FakeExecutor([data])
        reader.uses_data_requests = True
        result = excel_table.read_selected_excel_table(reader)
        self.assertEqual(result.values, ("Item", "Amount", "A", "3"))
        self.assertEqual(reader.sources, [("table",)])

    def test_multi_cell_root_uses_only_planned_value_and_formula_tiles(self):
        first = mask_payload(address="$A$1:$B$1", columns=2, mask="01")
        second = area_payload([single_area("=1+1", address="$B$1")], address="$A$1:$B$1",
                              value_areas=[value_area(["item", "2"], address="$A$1:$B$1", columns=2)])
        reader = FakeExecutor([first, second])
        reader.uses_data_requests = True
        selection = native.read_selected_excel_formulas(reader)
        self.assertEqual([c.formula_a1 for c in selection.cells], [None, "=1+1"])
        self.assertEqual(reader.sources, [
            ("root",),
            ("areas", "Book.xlsx", "Sheet1", "$A$1:$B$1", 1, 2, "01",
             (("$A$1:$B$1", 1, 2),), (("$B$1", 1, 1),), 0, 0, 0),
        ])

    def test_compact_root_is_not_accepted_for_a_larger_range(self):
        raw = ["flow_root_v1", mask_payload(address="$A$1:$B$1", columns=2, mask="11"),
               [["number", "2"]], "=1+1", "present", "=1+1"]
        with self.assertRaisesRegex(native.ExcelFormulaError, native.INVALID_RESPONSE):
            native.read_selected_excel_formulas(FakeExecutor([raw]), include_flow=True)

    def test_root_uses_the_same_typed_parser_as_plain_xml(self):
        ordinary = FakeExecutor([mask_payload(), area_payload(
            [single_area()], value_areas=[["$A$1", "1", "1", [["number", "2"]]]],
        )])
        root = ["flow_root_v1", mask_payload(), [["number", "2"]], "=1+1", "present", "=1+1"]
        compact = FakeExecutor([root])
        compact.uses_data_requests = True
        self.assertEqual(native.read_selected_excel_formulas(ordinary),
                         native.read_selected_excel_formulas(compact))

    def test_single_merge_address_is_a_string_on_excel_for_mac(self):
        start = excel_table.EXCEL_TABLE_SCRIPT.index("if selectedCellCount is 1 and (class of rawMergeAddresses)")
        end = excel_table.EXCEL_TABLE_SCRIPT.index("if count of rawMergeAddresses", start)
        clause = excel_table.EXCEL_TABLE_SCRIPT[start:end]
        result = native.NSAppleScriptExecutor().run(
            'set rawMergeAddresses to "$O$21"\nset selectedCellCount to 1\n' + clause + 'return rawMergeAddresses'
        )
        self.assertEqual(result, ["$O$21"])

    def test_typed_formula_reader_does_not_discard_mixed_range_formulas(self):
        item = Area("Inactive", 146, 49, 147, 49)
        s = SimpleNamespace(workbook="book.xlsb", sheet="summary", address="$A$1")
        code = excel_flow._build(s, [item], False)
        self.assertNotIn("get has formula of formulaArea", code)
        self.assertIn("get has formula of cell i of formulaArea", code)
        payload = ["calculation_flow_v1", s.workbook, s.sheet, s.address, [
            ["ok", "Inactive", item.address, [
                [["number", "4"], ["text", "=literal"]], ["=2+2", ""], "hidden",
            ]],
        ]]
        values = excel_flow._parse(payload, s, [item], False)
        self.assertEqual(values["Inactive", "AW146"].formula, "=2+2")
        self.assertTrue(values["Inactive", "AW146"].hidden)
        self.assertIsNone(values["Inactive", "AW147"].formula)
        self.assertEqual(values["Inactive", "AW147"].value, "=literal")

    def test_ambiguous_formats_reread_original_rectangles_without_gaps(self):
        s = SimpleNamespace(workbook="Book.xlsx", sheet="S", address="$A$1",
                            cells=(SimpleNamespace(formula_a1="=D1"),))
        pairs = (Area("S", 1, 1, 1, 1), Area("S", 1, 4, 1, 4))
        reader = FakeExecutor()
        reader.uses_data_requests = True
        reader.payloads = [
            ["calculation_flow_v1", "Book.xlsx", "S", "$A$1", [["missing", "S", "$A$1,$D$1"]]],
            ["calculation_flow_v1", "Book.xlsx", "S", "$A$1",
             [["ok", "S", "$A$1", ["General"]], ["ok", "S", "$D$1", ["0.0%"]]]],
        ]

        def inspect(selection, fetch, *, read_formats, **options):
            return read_formats(pairs)

        with patch.object(native, "_read_formulas", return_value=s), patch.object(excel_flow, "enrich", inspect):
            result = excel_flow.read_with_flow(native._SnapshotReader(reader, None))
        self.assertEqual(result, {("S", "A1"): "General", ("S", "D1"): "0.0%"})
        self.assertEqual(reader.sources[0][-1], (("S", "$A$1,$D$1", 2),))
        self.assertEqual(reader.sources[1][-1], (("S", "$A$1", 1), ("S", "$D$1", 1)))

    def test_title_operations_are_still_chunked_and_never_use_current_date(self):
        s = SimpleNamespace(workbook="Book.xlsx", sheet="Summary", address="$A$1")
        areas = [Area("S", i, 1, i, 1024) for i in range(1, 9)]
        self.assertEqual([len(b) for b in excel_flow._batches(areas)], [2] * 4)
        code = excel_flow._build(s, areas[:2], True)
        self.assertIn("set calendarType to date", code)
        self.assertNotIn("current date", code)
        self.assertIn("external true", code)
        if Path("/Applications/Microsoft Excel.app").exists():
            for src in [code, native._root_script()]:
                ok, error = NSAppleScript.alloc().initWithSource_(src).compileAndReturnError_(None)
                self.assertTrue(ok, error)

    def test_heading_packing_keeps_exact_rectangles_and_request_limits(self):
        areas = [Area("S", i * 10, 1, i * 10 + 3, width)
                 for i, width in enumerate([150, 150, 250, 250, 100, 100], 1)]
        self.assertEqual(len(tuple(excel_flow._batches(areas))), 3)
        packed = excel_flow._label_batches(areas)
        self.assertEqual(len(packed), 2)
        self.assertCountEqual([area for batch in packed for area in batch], areas)
        tiny = [Area("S", r, 1, r, 1) for r in range(1, 96)]
        for batch in excel_flow._label_batches(areas + tiny):
            self.assertLessEqual(len(batch), 16)
            self.assertLessEqual(sum(a.size for a in batch), 2048)

    def test_qualified_addresses_double_quotes_and_reject_external_sheet_syntax(self):
        names = excel_flow._qualified("Jane's.xlsx", "O'Brien", "$A$1")
        self.assertEqual(names[0], "'[Jane''s.xlsx]O''Brien'!$A$1")
        s = SimpleNamespace(workbook="Book.xlsx", sheet="Summary", address="$A$1")
        for sh in ("[Outside]S", "S:U", "S\n1"):
            self.assertEqual(excel_flow._scalar_spec(s, Area(sh, 1, 1, 1, 1)), "")

    def test_flow_reader_calls_enrich_once_for_one_copy(self):
        active = []
        masks = [["flow_root_v1", mask_payload(), [["number", "1"]], "=1", "present", "=1"]]
        reader = FakeExecutor(masks)
        reader.uses_data_requests = reader.parallel_reads = True
        reader.run_group = Mock(side_effect=AssertionError("no other requests planned"))

        def read(selection, fetch, **kw):
            active.append(selection.address)
            return selection

        with patch.object(excel_flow, "enrich", read):
            native.read_stable_selected_excel_formulas(reader, include_flow=True)
        self.assertEqual(active, ["$A$1"])
        reader.run_group.assert_not_called()


@unittest.skipUnless(sys.platform == "darwin", "macOS Excel connection")
class SaveConnectionTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name).resolve()
        self.proposed = adapter.proposed_document(self.folder)
        self.url = Mock()
        self.url.isFileURL.return_value = True
        self.url.path.return_value = str(self.proposed)
        self.replace(adapter, "scripts_directory", return_value=self.folder)
        self.defaults = self.replace(adapter, "NSUserDefaults").standardUserDefaults.return_value
        self.defaults.objectForKey_.return_value = None
        self.execute = self.replace(adapter, "_execute", return_value=[["tabledown_excel_v1", "ready"]])
        self.replace(excel_connection, "NSApplication")
        self.replace(excel_connection, "NSButton")
        self.direct = self.replace(excel_connection, "NSAppleScriptExecutor", return_value=FakeExecutor())
        self.save = self.replace(excel_connection, "NSSavePanel").savePanel
        self.dialog = self.save.return_value
        self.dialog.runModal.return_value = excel_connection.NSModalResponseOK
        self.dialog.URL.return_value = self.url
        self.preview = self.replace(excel_connection, "_DocumentPreview").alloc.return_value.init.return_value
        self.compile = self.replace(excel_reader, "compile_document", return_value=b"editable compiled document")

    def replace(self, obj, name, **kw):
        p = patch.object(obj, name, **kw)
        self.addCleanup(p.stop)
        return p.start()

    def test_first_use_only_needs_system_save_and_writes_what_was_reviewed(self):
        def check_once(url, requests, check):
            self.url.stopAccessingSecurityScopedResource.assert_called_once_with()
            self.defaults.setObject_forKey_.assert_not_called()
            self.assertEqual(requests, (("check",),))
            self.assertTrue(self.proposed.samefile(url.path()))
            check()
            return [["tabledown_excel_v1", "ready"]]
        self.execute.side_effect = check_once
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.connected")
        self.dialog.runModal.assert_called_once_with()
        self.dialog.setPrompt_.assert_called_once_with("승인 및 저장")
        self.dialog.setTreatsFilePackagesAsDirectories_.assert_called_once_with(True)
        self.dialog.setShowsTagField_.assert_called_once_with(False)
        self.dialog.setNameFieldStringValue_.assert_called_once_with(self.proposed.name)
        url = self.dialog.setDirectoryURL_.call_args.args[0]
        self.assertEqual(Path(url.path()), self.folder)
        self.assertEqual(list(self.folder.iterdir()), [self.proposed])
        self.assertEqual(self.proposed.stat().st_mode & 0o777, 0o600)
        data = self.proposed.read_bytes()
        self.assertEqual(self.proposed.name, "Tabledown Excel Reader.scpt")
        self.compile.assert_called_once_with(self.preview.source)
        self.assertEqual(data, self.compile.return_value)
        self.defaults.setObject_forKey_.assert_called_once_with(
            hashlib.sha256(data).hexdigest() + "/" + self.proposed.name, adapter._PREFERENCE,
        )
        self.execute.assert_called_once()

    def test_before_approval_no_write_on_cancel_or_preview(self):
        def cancel():
            self.assertIn("on tabledownreadv1", self.preview.source)
            self.assertFalse(list(self.folder.iterdir()))
            return 0
        self.dialog.runModal.side_effect = cancel
        self.assertIsNone(excel_connection.choose_reader("en"))
        self.dialog.URL.assert_not_called()
        self.compile.assert_not_called()
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()
        self.assertFalse(list(self.folder.iterdir()))

    def test_no_save_dialog_when_excel_is_closed(self):
        self.direct.return_value = FakeExecutor(running=False)
        with self.assertRaisesRegex(native.ExcelFormulaError, native.EXCEL_NOT_RUNNING):
            excel_connection.choose_reader("ko")
        self.save.assert_not_called()
        self.execute.assert_not_called()
        self.assertFalse(list(self.folder.iterdir()))

    def test_reject_another_file_directory_or_nonfile_url(self):
        for name, local in ((self.folder / "edited.applescript", True),
                            (self.folder / "other" / self.proposed.name, True),
                            (self.proposed, False)):
            self.url.path.return_value = str(name)
            self.url.isFileURL.return_value = local
            self.assertEqual(excel_connection.choose_reader("en"), "connection.not_saved")
            self.assertFalse(list(self.folder.iterdir()))
        self.assertEqual(self.url.stopAccessingSecurityScopedResource.call_count, 3)
        self.compile.assert_not_called()
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_different_file_appears_under_suggested_name_while_panel_is_visible(self):
        for link in (False, True):
            def swap():
                if link:
                    self.proposed.symlink_to(self.folder / "different")
                else:
                    self.proposed.write_bytes(b"user data")
                return excel_connection.NSModalResponseOK
            self.dialog.runModal.side_effect = swap
            self.assertEqual(excel_connection.choose_reader("ko"), "connection.not_saved")
            self.assertNotEqual(adapter.proposed_document(self.folder), self.proposed)
            if link:
                self.assertTrue(self.proposed.is_symlink())
                self.assertFalse(self.proposed.exists())
            else:
                self.assertEqual(self.proposed.read_bytes(), b"user data")
            self.proposed.unlink()
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_no_approval_on_write_error_or_denied_automation(self):
        with patch.object(adapter.os, "open", side_effect=PermissionError):
            self.assertEqual(excel_connection.choose_reader("ko"), "connection.not_saved")
        self.url.stopAccessingSecurityScopedResource.assert_called_once_with()
        self.execute.assert_not_called()
        self.execute.return_value = [["error", "automation_denied"]]
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.saved_denied")
        self.assertTrue(self.proposed.is_file())
        self.execute.assert_called_once()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_replaced_after_saving_but_before_trial_is_not_executed(self):
        self.url.stopAccessingSecurityScopedResource.side_effect = lambda: self.proposed.write_bytes(b"changed")
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.saved_failed")
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()

    def test_compilation_failure_never_creates_a_file_or_starts_the_reader(self):
        self.compile.side_effect = native.ExcelFormulaError(native.CONNECTION_FAILED)
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.not_saved")
        self.url.stopAccessingSecurityScopedResource.assert_called_once_with()
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()
        self.assertFalse(list(self.folder.iterdir()))

    def test_identical_document_after_failed_check_can_be_reapproved_without_another_save(self):
        self.execute.return_value = [["error", "automation_denied"]]
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.saved_denied")
        original_stat = self.proposed.stat()
        self.execute.return_value = [["tabledown_excel_v1", "ready"]]
        dialog = self.replace(excel_connection, "NSAlert").alloc.return_value.init.return_value
        popup = self.replace(excel_connection, "NSPopUpButton").alloc.return_value.initWithFrame_pullsDown_.return_value
        popup.titleOfSelectedItem.return_value = self.proposed.name
        dialog.runModal.return_value = 0
        self.assertIsNone(excel_connection.choose_reader("ko"))
        popup.selectItemWithTitle_.assert_called_once_with(self.proposed.name)
        self.execute.assert_called_once()
        self.defaults.setObject_forKey_.assert_not_called()
        dialog.runModal.return_value = excel_connection.NSAlertFirstButtonReturn
        self.assertEqual(excel_connection.choose_reader("ko"), "connection.connected")
        self.defaults.setObject_forKey_.assert_called_once()
        self.assertEqual(self.execute.call_count, 2)
        self.save.assert_called_once()
        self.assertEqual(self.proposed.stat(), original_stat)
        self.assertEqual(list(self.folder.iterdir()), [self.proposed])

    def test_never_presuggest_a_lone_untrusted_document_even_under_the_default_name(self):
        self.proposed.write_bytes(b"unrelated user script")
        dialog = self.replace(excel_connection, "NSAlert").alloc.return_value.init.return_value
        popup = self.replace(excel_connection, "NSPopUpButton").alloc.return_value.initWithFrame_pullsDown_.return_value
        popup.indexOfSelectedItem.return_value = 0
        dialog.runModal.return_value = excel_connection.NSAlertFirstButtonReturn + 1
        self.assertIsNone(excel_connection.choose_reader("ko"))
        popup.selectItemAtIndex_.assert_called_once_with(0)
        popup.selectItemWithTitle_.assert_not_called()
        dialog.addButtonWithTitle_.return_value.setEnabled_.assert_called_with(False)
        self.execute.assert_not_called()
        self.defaults.setObject_forKey_.assert_not_called()
        self.assertEqual(self.proposed.read_bytes(), b"unrelated user script")

    def test_connection_dialog_does_not_start_during_a_copy_or_touch_the_clipboard(self):
        from tablemark.app import TabledownApp
        app = SimpleNamespace(_explicit_export_lock=threading.Lock(), lang="ko", _safe_alert=Mock(),
                              _show_shortcut=Mock(), _flash_icon_success=Mock(), _copy_progress=Mock())
        with (patch("tablemark.app._active_app_before_alert", return_value=None),
              patch("tablemark.app.clipboard_change_count") as generation):
            with app._explicit_export_lock:
                TabledownApp.configure_excel(app, None)
                self.save.assert_not_called()
                app._safe_alert.assert_called_once()
                self.assertTrue(app._explicit_export_lock.locked())
            app._safe_alert.reset_mock()
            TabledownApp.configure_excel(app, None)
            self.save.assert_called_once()
            app._safe_alert.assert_not_called()
            app._show_shortcut.assert_called_once_with("Excel 연결됨", duration=2.5)
            app._flash_icon_success.assert_called_once_with(2.5)
            self.assertFalse(app._explicit_export_lock.locked())
            generation.assert_not_called()


@unittest.skipUnless(sys.platform == "darwin", "macOS Excel reader document")
class ReaderDocumentTests(unittest.TestCase):
    def test_signed_reader_loads_verified_bytes_and_keeps_automation_errors(self):
        from scripts import macos_bundle

        program = 'on tabledownreadv1(argList)\nerror number -600\nend tabledownreadv1'
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            data = excel_reader.compile_document(program)
            path = folder / macos_bundle.READER_NAME
            path.write_bytes(data)
            info = {macos_bundle.READER_KEY: hashlib.sha256(data).hexdigest()}
            bundle = SimpleNamespace(infoDictionary=lambda: info, resourcePath=lambda: tmp)
            with (
                patch("Foundation.NSBundle") as bundles,
                patch.object(sys, "frozen", "macosx_app", create=True),
                patch.object(native.NSAppleScriptExecutor, "_built_in_reader", None),
            ):
                bundles.mainBundle.return_value = bundle
                native.NSAppleScriptExecutor.prepare_builtin()
                self.assertIsNotNone(native.NSAppleScriptExecutor._built_in_reader)
                for request in (("table",), ("root", "indexed")):
                    with self.subTest(request=request), self.assertRaisesRegex(
                        native.ExcelFormulaError, native.EXCEL_UNREACHABLE,
                    ):
                        native.NSAppleScriptExecutor().run_indexed(request)
                path.write_bytes(data + b"altered")
                with self.assertRaisesRegex(native.ExcelFormulaError, native.EXECUTION_FAILED):
                    excel_reader.bundled_reader()
                info.clear()
                self.assertIsNone(excel_reader.bundled_reader())

    def test_document_has_only_one_of_each_handler_and_no_external_commands(self):
        text = excel_reader.reader_source()
        handlers = re.findall(r"^on (\w+)\(", text, re.M)
        self.assertEqual(len(handlers), len(set(handlers)))
        self.assertTrue({"tabledownreadv1", "readDisplay", "readSelection", "readSelectedAreas",
                         "readDirectInputs", "readFlowData"} <= set(handlers))
        self.assertEqual(set(re.findall(r'opCode is "([a-z]+)"', text)), adapter._OPERATIONS)
        self.assertEqual(set(re.findall(r'tell application (.+?)"', text)), {"id "})
        self.assertEqual(set(re.findall(r'tell application id "([^"]+)"', text)), {"com.microsoft.Excel"})
        self.assertNotRegex(text, r"(?i)do shell script|run script|open for access|https?://|set the clipboard|"
                                  r"set (?:value|formula) of |open workbook|save workbook|activate application")
        self.assertIn("my validateBoxes", text)
        self.assertIn('if sh contains', text)
        self.assertIn("if n > 2048", text)

    def test_app_store_asks_for_a_user_selected_file_only(self):
        path = Path(__file__).resolve().parents[1] / "entitlements" / "mac-app-store.plist"
        entitlements = plistlib.loads(path.read_bytes())
        self.assertTrue(entitlements["com.apple.security.app-sandbox"])
        self.assertTrue(entitlements["com.apple.security.files.user-selected.read-write"])
        self.assertEqual(entitlements["com.apple.security.temporary-exception.apple-events"],
                         ["com.microsoft.Excel"])
        self.assertEqual({k for k in entitlements if ".files." in k or ".network." in k},
                         {"com.apple.security.files.user-selected.read-write"})

    @unittest.skipUnless(Path("/Applications/Microsoft Excel.app").exists(), "Excel dictionary required")
    def test_local_script_compiles_and_script_editor_can_show_its_source(self):
        from OSAKit import OSAScript
        from Foundation import NSURL
        source = excel_reader.reader_source()
        data = excel_reader.compile_document(source)
        with TemporaryDirectory() as tmp:
            doc = Path(tmp) / "Reader.scpt"
            doc.write_bytes(data)
            script, error = OSAScript.alloc().initWithContentsOfURL_error_(
                NSURL.fileURLWithPath_(str(doc)), None,
            )
            self.assertIsNone(error)
            self.assertIn("on tabledownreadv1", script.source())
            self.assertIn("Tabledown • Excel reader", script.source())
