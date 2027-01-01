"""Exercise macOS pasteboard, AppleScript and export boundaries without copying user data."""

from pathlib import Path
import sys
import threading
import unittest
from unittest.mock import Mock, patch

from hypothesis import given, settings, strategies as st

if sys.platform == "darwin":
    from AppKit import (
        NSAttributedString,
        NSDocumentTypeDocumentAttribute,
        NSHTMLTextDocumentType,
        NSPasteboard,
    )
    from tablemark import clipboard, excel_formula as excel, excel_table
    from tablemark.app import TabledownApp
    from tests import test_excel_formula_cancellation_macos as batches
    from tests import test_excel_formula_macos as fixtures


def _simulate_constant_error_flags(handler, reference, flags):
    """Simulate Excel's qualified ISERROR read, leaving the actual dispatch intact."""
    address = "get address targetRange " + excel._A1 + (" external true" if reference else "")
    return (handler.replace(address, '"Mock!$A$1"')
            .replace('evaluate name ("ISERROR(" & testAddress & ")")', flags))


@unittest.skipUnless(sys.platform == "darwin", "macOS pasteboard and Apple Events")
class MacProperties(unittest.TestCase):
    @unittest.skipUnless(Path("/Applications/Microsoft Excel.app").exists(), "Excel terminology required")
    def test_cross_sheet_empty_string_and_error_keep_other_values(self):
        # Reproduce a result sheet with 2, 1, 3, blank at the same addresses as
        # the other sheet's 2400, 9600, #NAME?, 1200. Simulate only native reads.
        handler = _simulate_constant_error_flags(
            excel._tagged_value_handlers(reference=True), True, "{false, false, true, false, false, false}"
        )
        handler = (handler.replace(
            excel._TELL + " to set rawValue to get value2 of targetRange",
            'set rawValue to {{2400}, {9600}, {""}, {1200}, {""}, {""}}',
        ).replace("get value2 of every cell of targetRange", '{2, 1, 3, "", "", ""}')
          .replace("get has formula of cell i of targetRange", "(i is not 5)")
          .replace("get value2 of cell i of targetRange", 'item i of {2400, 9600, missing value, 1200, "", ""}')
          .replace(excel._TELL, "tell me"))
        start = handler.index("    try")
        end = handler.index("end excelReferenceErrorText")
        handler = handler[:start] + '    if cellIndex is 3 then return "#NAME?"\n' + handler[end:]
        script = (
            'using terms from application "Microsoft Excel"\n'
            + excel._FLATTEN_ITEMS_HANDLER + "\n" + handler
            + "\nreturn my taggedReferenceValues(missing value, 6)\nend using terms from"
        )
        self.assertEqual(excel.NSAppleScriptExecutor().run(script), [
            ["number", "2400"], ["number", "9600"], ["error", "#NAME?"],
            ["number", "1200"], ["blank", ""], ["text", ""],
        ])

    @unittest.skipUnless(Path("/Applications/Microsoft Excel.app").exists(), "Excel terminology required")
    def test_constant_errors_are_separate_from_blank_and_formula_empty_strings(self):
        for reference in (True, False):
            handler = _simulate_constant_error_flags(
                excel._tagged_value_handlers(reference=reference), reference, "{true, false, false}"
            )
            handler = (handler.replace(excel._TELL, "tell me")
                       .replace("get value2 of every cell of targetRange", '{"", "", ""}')
                       .replace("get value2 of targetRange", '{"", "", ""}')
                       .replace("get value2 of cell i of targetRange", '""')
                       .replace("get has formula of every cell of targetRange", "{false, false, true}")
                       .replace("get has formula of cell i of targetRange", "(i is 3)"))
            error_fn = "excelReferenceErrorText" if reference else "excelErrorText"
            call = "taggedReferenceValues" if reference else "taggedRangeValues"
            handler = handler[:handler.index("    try")] + '    return "#N/A"\n' + handler[handler.index("end " + error_fn):]
            script = ('using terms from application "Microsoft Excel"\n' + excel._FLATTEN_ITEMS_HANDLER
                      + "\n" + handler + "\nreturn my " + call + "(missing value, 3)\nend using terms from")
            self.assertEqual(excel.NSAppleScriptExecutor().run(script), [
                ["error", "#N/A"], ["blank", ""], ["text", ""],
            ])

    @given(
        st.text(alphabet="abc 한글🙂日本語", min_size=1, max_size=32),
        st.booleans(),
        st.dictionaries(st.text(alphabet="abc", min_size=1, max_size=6), st.binary(max_size=20), max_size=5),
    )
    @settings(max_examples=24, deadline=None)
    def test_explicit_writes_replace_old_formats_and_remain_visible_to_history(self, text, as_table, prior):
        """ad9742f, dd98fce, 5e66108. XML is text-only; Markdown's UTF-8 HTML imports in AppKit."""
        pb = NSPasteboard.pasteboardWithUniqueName()
        text = "A" + text + "Z"
        md = "| H |\n| --- |\n| " + text + " |"
        try:
            for kind, data in prior.items():
                pb.setData_forType_(data, "test.excel." + kind)
            with patch.object(clipboard, "NSPasteboard") as boards:
                boards.generalPasteboard.return_value = pb
                generation = int(pb.changeCount())
                if as_table:
                    html = TabledownApp._converted_clipboard(None, {"text": md})["html"]
                    written = clipboard.write_table_clipboard(md, html, expected_change_count=generation)
                    imported, _, error = (
                        NSAttributedString.alloc().initWithData_options_documentAttributes_error_(
                            pb.dataForType_("public.html"),
                            {NSDocumentTypeDocumentAttribute: NSHTMLTextDocumentType},
                            None,
                            None,
                        )
                    )
                    self.assertIsNone(error)
                    self.assertIn(" ".join(text.split()), " ".join(str(imported.string()).split()))
                else:
                    written = clipboard.write_text_only_clipboard(text, expected_change_count=generation)
                self.assertEqual(written, int(pb.changeCount()))
                self.assertTrue(clipboard.has_generated_marker(pb))
                self.assertNotIn(clipboard.AUTO_GENERATED_TYPE, pb.types())
                self.assertFalse(any(t.startswith("test.excel.") for t in pb.types()))
                self.assertEqual(bool(set(pb.types()) & clipboard.HTML_TYPES), as_table)
                self.assertEqual(pb.stringForType_("public.utf8-plain-text"), md if as_table else text)
        finally:
            pb.releaseGlobally()

    def test_manual_write_yields_to_another_owner_even_if_setter_fails(self):
        for setter_fails in (False, True):
            pb = fixtures.FakePasteboard()

            def interrupted(items):
                pb.values = {"latest": "user"}
                pb.change_count += 1
                return not setter_fails

            with (
                self.subTest(setter_fails=setter_fails),
                patch.object(clipboard, "NSPasteboard") as boards,
                patch.object(pb, "writeObjects_", side_effect=interrupted) as write,
            ):
                boards.generalPasteboard.return_value = pb
                with self.assertRaises(clipboard.ClipboardChangedError):
                    clipboard.write_table_clipboard("first", "<table/>", expected_change_count=0)
                write.assert_called_once()
                self.assertEqual(pb.values, {"latest": "user"})
                self.assertEqual(pb.clear_count, 1)

    def test_pause_during_delayed_read_does_not_clear_pasteboard(self):
        pb = fixtures.FakePasteboard()
        pb.values = {"format": b"original"}
        with (
            patch.object(clipboard, "NSPasteboard") as boards,
            patch.object(pb, "dataForType_", wraps=pb.dataForType_) as read,
        ):
            boards.generalPasteboard.return_value = pb
            with self.assertRaises(clipboard.ClipboardChangedError):
                clipboard.write_clipboard("stale", is_cancelled=lambda: read.called)
        self.assertEqual(pb.clear_count, 0)
        self.assertEqual(pb.values, {"format": b"original"})

    @given(st.integers(1, 12), st.integers(0, 11), st.integers(1, 100000))
    def test_copy_arriving_during_native_format_read_is_never_cleared(self, count, slot, generation):
        """5e66108. The owner can change on any delayed native format, even the last one."""
        pb = fixtures.FakePasteboard()
        pb.change_count = generation
        pb.values = {f"x-format-{i}": bytes([i]) for i in range(count)}
        original = pb.dataForType_

        def read(kind):
            data = original(kind)
            if kind == f"x-format-{slot % count}":
                pb.change_count += 1
                pb.values = {"new-owner": "latest"}
            return data

        with (
            patch.object(clipboard, "NSPasteboard") as boards,
            patch.object(pb, "dataForType_", side_effect=read),
        ):
            boards.generalPasteboard.return_value = pb
            with self.assertRaises(clipboard.ClipboardChangedError):
                clipboard.write_clipboard("stale", expected_change_count=generation)
        self.assertEqual(pb.clear_count, 0)
        self.assertEqual(pb.values, {"new-owner": "latest"})

    @given(st.integers(1, 55), st.integers(0, 50), st.sampled_from(["cancelled", "clipboard_changed"]))
    @settings(max_examples=40, deadline=None)
    def test_cancellation_at_any_batch_stops_before_the_next_native_call(self, refs, position, code):
        """e07dcfa, 85b76a0. Cancellation applies to both stable reads, including reference batches."""
        data = batches.fixture(refs)
        reads = [data[0], data[1], *batches.batch_payloads(data)]
        executor = batches.ScriptedExecutor(reads * 2)
        stop = position % (len(reads) * 2 + 1)

        def check():
            if len(executor.sources) >= stop:
                raise excel.ExcelFormulaError(code)

        with self.assertRaises(excel.ExcelFormulaError) as caught:
            excel.read_stable_selected_excel_formulas(executor, check_cancelled=check)
        self.assertEqual(caught.exception.code, code)
        self.assertEqual(len(executor.sources), stop)

    @unittest.skipUnless(Path("/Applications/Microsoft Excel.app").exists(), "Excel terminology required")
    @given(st.lists(st.text(alphabet="Aa한🙂\ue000\ue001", max_size=12), min_size=1, max_size=8))
    @settings(max_examples=24, deadline=None)
    def test_excel_dictionary_does_not_capture_value_encoding_locals(self, cells):
        """789245b. Execute Excel's terminology with real escape and delimiter characters."""
        items = ", ".join('"' + v + '"' for v in cells)
        source = (
            'using terms from application "Microsoft Excel"\n'
            + excel_table._TABLE_HANDLERS
            + "\nreturn my joinValueTexts({"
            + items
            + "})\nend using terms from"
        )
        encoded = excel.NSAppleScriptExecutor().run(source)
        self.assertEqual(list(excel_table._decode_value_blob(encoded, len(cells))), cells)

    @given(
        st.lists(
            st.tuples(
                st.sampled_from(["com.microsoft.Excel", "com.microsoft.Excel.helper", "other"]), st.booleans()
            ),
            max_size=7,
        ),
        st.booleans(),
    )
    def test_fallback_finds_a_live_exact_excel_process(self, apps, primary_found):
        """5e66108. A missing primary lookup can still mean Excel is running."""
        running = [
            fixtures.NativeExcelRunningTests._application(name, terminated=dead) for name, dead in apps
        ]
        with (
            patch.object(excel, "NSRunningApplication") as primary,
            patch.object(excel, "NSWorkspace") as workspace,
            patch.object(excel, "NSAppleScript") as script,
        ):
            primary.runningApplicationsWithBundleIdentifier_.return_value = (
                [object()] if primary_found else []
            )
            workspace.sharedWorkspace.return_value.runningApplications.return_value = running
            self.assertEqual(
                excel.NSAppleScriptExecutor().is_excel_running(),
                primary_found or ("com.microsoft.Excel", False) in apps,
            )
            script.alloc.assert_not_called()

    @given(st.dictionaries(st.text(alphabet="a보12", min_size=1, max_size=6), st.booleans(), max_size=10))
    def test_upgrade_removes_only_stale_visibility_defaults(self, fields):
        """7c9f24f, b1f99f6. An upgraded menu-bar-only app must remain reachable."""
        stale = ["NSStatusItem Visible " + k for k, v in fields.items() if v]
        defaults = Mock()
        defaults.dictionaryRepresentation.return_value = dict.fromkeys([*fields, *stale])
        with patch("Foundation.NSUserDefaults") as ns, patch("tablemark.app.log"):
            ns.standardUserDefaults.return_value = defaults
            TabledownApp._clear_stale_status_item_visibility()
        self.assertCountEqual([c.args[0] for c in defaults.removeObjectForKey_.call_args_list], stale)

    @given(
        st.integers(-2900, -2700),
        st.sampled_from(["workbook", "sheet", "address", "areas", "rows", "columns", None]),
    )
    @settings(max_examples=18, deadline=None)
    def test_table_read_errors_retry_only_after_confirmed_selection_change(self, number, changed):
        """5e66108. Read the real AppleScript error branch with the Excel queries stubbed out."""
        from tests.test_excel_table_macos import ExcelTableReadFailureClassificationTests as fixtures

        self.assertEqual(
            fixtures._script_result(read_error=number, changed=changed),
            ["error", excel.SELECTION_CHANGED if changed else excel.EXECUTION_FAILED],
        )

    @given(st.integers(1, 6), st.lists(st.integers(0, 23), min_size=1, max_size=30), st.booleans())
    def test_bulk_formula_plan_covers_each_selected_value_and_formula_once(self, width, positions, compact):
        """85b76a0. Scalar, sparse and dense reads cover only the formula positions requested."""
        height = max(positions) // width + 1
        bits = [i in positions for i in range(height * width)]
        mask = "".join("1" if b else "0" for b in bits) if compact else [str(b).lower() for b in bits]
        end = chr(64 + width)
        plan = excel._parse_mask_result(
            fixtures.mask_payload(rows=height, columns=width, address=f"$A$1:${end}${height}", mask=mask)
        )
        coordinates = [(1 + i // width, 1 + i % width) for i in range(len(bits))]
        self.assertCountEqual(
            [point for chunk in plan.value_chunks for point in chunk.coordinates()], coordinates
        )
        self.assertCountEqual(
            [point for chunk in plan.chunks for point in chunk.coordinates()],
            [p for p, b in zip(coordinates, bits) if b],
        )

    @given(
        st.lists(
            st.tuples(st.booleans(), st.sampled_from(["copy", "toggle", "hotkey"])), min_size=2, max_size=22
        ),
        st.booleans(),
    )
    def test_shortcuts_and_watcher_respect_pause_and_foreground(self, events, foreground):
        """2c378e3, c5bf899. Resume takes the current generation and both shortcuts consult Excel focus."""
        from types import SimpleNamespace

        app = SimpleNamespace(
            enabled=True,
            _watch_condition=threading.Condition(),
            _watch_epoch=0,
            _last_change_count=1,
            toggle_item=Mock(),
            _current_icon_path=Mock(),
            _start_explicit_export=Mock(),
            _alert_explicit_export_error=Mock(),
        )
        generation = expected = 1
        for copied, action in events:
            generation += copied
            if action == "toggle":
                if not app.enabled:
                    expected = generation
                with (
                    patch("tablemark.app.clipboard_change_count", return_value=generation),
                    patch("tablemark.app.log"),
                ):
                    TabledownApp.toggle(app, None)
                self.assertEqual(app._last_change_count, expected)
            elif action == "hotkey":
                kind = "flow" if copied else "table"
                app._start_explicit_export.reset_mock()
                with (
                    patch("tablemark.app.excel_is_frontmost", return_value=foreground),
                    patch("tablemark.app.log"),
                ):
                    TabledownApp._start_hotkey_export(app, kind)
                self.assertEqual(app._start_explicit_export.call_count, int(foreground))

    @unittest.skipUnless(Path("/Applications/Microsoft Excel.app").exists(), "Excel terminology required")
    @given(st.integers(-10000, 10000), st.booleans(), st.booleans())
    @settings(max_examples=24, deadline=None)
    def test_single_cell_uses_its_own_raw_value_in_selection_and_reference_handlers(
        self, number, reference, blank
    ):
        """2b19bf5 / 85b76a0. Emulate Excel's different scalar and 'every cell' answers."""
        raw = "missing value" if blank else str(number)
        handler = _simulate_constant_error_flags(
            excel._tagged_value_handlers(reference=reference), reference, "{false}"
        )
        # Replace only Excel reads. A text that looks like a number from the wrong
        # cell must never replace the selected native number. No workbook is opened.
        handler = (
            handler.replace(
                excel._TELL + " to set rawValue to get value2 of targetRange", "set rawValue to " + raw
            )
            .replace(
                excel._TELL + " to set rawValues to get value2 of every cell of targetRange",
                'set rawValues to {"neighbor"}',
            )
            .replace("set rawFormulaFlag to get has formula of targetRange", "set rawFormulaFlag to false")
            .replace(
                "set rawFormulaFlag to get has formula of every cell of targetRange",
                "set rawFormulaFlag to {true}",
            )
        )
        # Remove the Excel tell target also around the two synthetic formula flags.
        # Even an empty tell block should not contact a running Excel.
        handler = handler.replace(excel._TELL, "tell me")
        call = "taggedReferenceValues" if reference else "taggedRangeValues"
        script = (
            'using terms from application "Microsoft Excel"\n'
            + excel._FLATTEN_ITEMS_HANDLER
            + "\n"
            + handler
            + "\nreturn my "
            + call
            + "(missing value, 1)\nend using terms from"
        )
        actual = excel.NSAppleScriptExecutor().run(script)
        self.assertEqual(actual, [["blank", ""]] if blank else [["number", str(number)]])

    @given(st.sampled_from(["xml", "markdown"]), st.integers(0, 4), st.booleans())
    def test_explicit_writes_verify_each_format_and_do_not_retry_after_clear(
        self, kind, offset, fail_readback
    ):
        """ad9742f, 2b19bf5. Failure at any string or marker never reports a verified export."""
        pb = fixtures.FakePasteboard()
        formats = [*sorted(clipboard.STRING_TYPES), clipboard.TABLEDOWN_GENERATED_TYPE]
        if kind == "markdown":
            formats += sorted(clipboard.HTML_TYPES)
        target = formats[offset % len(formats)]
        get, put = pb.stringForType_, pb.setString_forType_

        def read(key):
            return "stale" if fail_readback and key == target else get(key)

        def write(v, key):
            return False if not fail_readback and key == target else put(v, key)

        with (
            patch.object(clipboard, "NSPasteboard") as boards,
            patch.object(pb, "stringForType_", side_effect=read),
            patch.object(pb, "setString_forType_", side_effect=write),
        ):
            boards.generalPasteboard.return_value = pb
            with self.assertRaises(clipboard.ClipboardWriteError):
                if kind == "xml":
                    clipboard.write_text_only_clipboard("<표/>", expected_change_count=0)
                else:
                    clipboard.write_table_clipboard("table", "<table/>", expected_change_count=0)
        self.assertEqual(pb.clear_count, 1)

    @given(st.integers(1, 22), st.booleans(), st.integers(1, 9))
    @settings(max_examples=22, deadline=None)
    def test_display_hashes_must_match_raw_text_before_export(self, n, literal, count):
        """2b19bf5. Excel can show the same string for a literal and for a value that overflows."""
        hashes = "#" * n
        displayed = "{" + ", ".join(['"' + hashes + '"'] * count) + "}"
        raw = displayed if literal else "{" + ", ".join(["123"] * count) + "}"
        handlers = (
            excel_table._TABLE_HANDLERS.replace(
                excel._TELL + " to set displayed to get string value of targetRange",
                "set displayed to " + displayed,
            )
            .replace(excel._TELL + " to set rawValues to get value of targetRange", "set rawValues to " + raw)
            .replace(
                excel._TELL + " to set rawHash to get value of cell i of targetRange", "error number -2700"
            )
        )
        self.assertNotIn(excel._TELL, handlers)
        result = excel.NSAppleScriptExecutor().run(
            handlers + f"\nreturn my taggedRangeValues(missing value, {count})"
        )
        if literal:
            self.assertEqual(result, ["true", "v" * count, [hashes] * count])
        else:
            self.assertEqual(result, ["false", "", []])

    @given(
        st.binary(min_size=1, max_size=32),
        st.text(alphabet="a한🙂", min_size=1, max_size=14),
        st.sets(st.sampled_from(["public.png", "public.tiff", "public.rtf", "com.adobe.pdf"]), min_size=1),
    )
    @settings(max_examples=24, deadline=None)
    def test_automatic_writer_keeps_native_and_html_bytes_and_removes_renderings(
        self, native, value, rendered
    ):
        """88dada5, 723cb7d, fe6b32e. The destination can still choose Excel HTML, native data, or Markdown."""
        from tablemark.web_clipboard import MAC_WEB_CUSTOM_TYPE, with_markdown

        html = f"<table><tr><td>H</td><td>V</td></tr><tr><td>A</td><td>{value}</td></tr></table>"
        update = TabledownApp._converted_clipboard(None, {"html": html})
        pb = NSPasteboard.pasteboardWithUniqueName()
        try:
            pb.setString_forType_(html, "public.html")
            html_bytes = bytes(pb.dataForType_("public.html"))
            pb.setData_forType_(native, "test.excel.native")
            for fmt in rendered:
                pb.setData_forType_(b"rendered", fmt)
            with patch.object(clipboard, "NSPasteboard") as boards:
                boards.generalPasteboard.return_value = pb
                clipboard.write_clipboard(
                    **update, mark_generated=True, expected_change_count=int(pb.changeCount())
                )
                self.assertTrue(clipboard.read_clipboard()["generated"])
            self.assertTrue(rendered.isdisjoint(pb.types()))
            self.assertEqual(bytes(pb.dataForType_("public.html")), html_bytes)
            self.assertEqual(bytes(pb.dataForType_("test.excel.native")), native)
            self.assertEqual(bytes(pb.dataForType_(MAC_WEB_CUSTOM_TYPE)), with_markdown(update["text"]))
        finally:
            pb.releaseGlobally()
