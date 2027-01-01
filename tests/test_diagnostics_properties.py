"""a95aa55 / 9c2cced: synthetic secrets must never be present in a shareable report."""

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier
import string
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from hypothesis import given, strategies as st

from tablemark.local_diagnostics import LocalDiagnostics
from tablemark.logger import append_log
from windows.tabledown_windows import i18n, settings


class DiagnosticProperties(unittest.TestCase):
    def test_concurrent_log_rotation_preserves_all_new_messages(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "log"
            backup = Path(folder) / "log.1"
            path.write_bytes(b"x" * 4096)
            backup.write_text("older")
            start = Barrier(8)

            def write(index):
                start.wait(timeout=5)
                append_log(path, backup, 4096, f"message-{index}")

            with ThreadPoolExecutor(max_workers=8) as pool:
                list(pool.map(write, range(8)))
            self.assertEqual(backup.read_bytes(), b"x" * 4096)
            self.assertCountEqual(
                [line.split()[-1] for line in path.read_text().splitlines()],
                [f"message-{i}" for i in range(8)],
            )

    @given(
        st.text(alphabet=string.ascii_uppercase + string.digits, min_size=21, max_size=40),
        st.sampled_from(["backup", "current", "crash"]),
    )
    def test_export_masks_payloads_in_every_log_source(self, token, source):
        marker = "private" + token
        log = "\n".join(
            [
                f"/Users/{marker}/a",
                f"C:\\Users\\{marker}\\b",
                f"/Volumes/{marker}/data",
                f"Authorization: Bearer {token}",
                f"aws_secret_access_key={token}",
                f"https://tester:{token}@example.test",
                f"AKIA{token}",
                f"AIza{token}",
                f"ghp_{token}",
                f"eyJ{token}.{token}.{token}",
            ]
        )
        with TemporaryDirectory() as folder:
            root = Path(folder)
            records = []
            diag = LocalDiagnostics(root / "log", root / "backup", records.append)
            paths = {"backup": diag.backup_path, "current": diag.log_path, "crash": diag.crash_path}
            paths[source].write_text("test-event\n" + log, encoding="utf-8")
            bundle = diag.export("test report", lambda: "test OS").read_text(encoding="utf-8")
            self.assertIn("test-event", bundle)
            self.assertNotIn(token, bundle)
            self.assertIn(token, paths[source].read_text(encoding="utf-8"))

            with patch.object(sys, "excepthook", Mock()), patch("threading.excepthook"):
                diag._install_python_hooks()
                try:
                    raise ValueError(marker)
                except ValueError as exc:
                    sys.excepthook(type(exc), exc, exc.__traceback__)
            self.assertIn("ValueError", records[-1])
            self.assertNotIn(marker, records[-1])

    @given(
        st.lists(
            st.tuples(st.sampled_from(["language", "welcome_shown", "fill_blanks", "custom"]), st.booleans()),
            min_size=2,
            max_size=12,
        )
    )
    def test_changing_language_keeps_the_other_preferences(self, actions):
        """6b9ee7a. Independent preference changes may arrive in any order."""
        with (
            TemporaryDirectory() as folder,
            patch.object(settings, "settings_path", return_value=Path(folder) / "settings"),
        ):
            expected = {}
            for key, flag in actions:
                if key == "language":
                    value = "en" if flag else "ko"
                    i18n.save_preferred_language(value)
                else:
                    value = flag
                    settings.save_setting(key, value)
                expected[key] = value
                self.assertEqual(settings.load_settings(), expected)

    @given(st.text(alphabet="abc한", min_size=1, max_size=20))
    def test_failed_report_export_never_offers_the_raw_log(self, private):
        """a95aa55. A failed report cannot fall back to revealing the unredacted log."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            diag = LocalDiagnostics(root / "log", root / "backup", Mock())
            diag.log_path.write_text(private, encoding="utf-8")
            diag.export_path.mkdir()  # Force write_text to fail on every OS.
            self.assertIsNone(diag.export("title", lambda: "test"))
            self.assertEqual(diag.log_path.read_text(encoding="utf-8"), private)
        if sys.platform == "darwin":
            from tablemark.app import TabledownApp

            with patch("tablemark.app.diagnostics") as diagnostics:
                diagnostics.export_diagnostics.return_value = None
                TabledownApp.share_diagnostics(Mock(lang="en"), None)
                diagnostics.reveal.assert_not_called()

    def test_help_names_the_current_fill_setting_in_every_supported_language(self):
        """5cf0d6e. A renamed menu item must still be findable from the instructions."""
        platforms = [i18n]
        if sys.platform == "darwin":
            from tablemark import i18n as mac_i18n

            platforms.append(mac_i18n)
        for platform in platforms:
            for lang in platform.SUPPORTED_LANGUAGES:
                with self.subTest(platform=platform.__name__, lang=lang):
                    self.assertIn(platform.t("menu.fill_blanks", lang), platform.t("help.message", lang))
