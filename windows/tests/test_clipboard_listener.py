"""Win32 watcher lifecycle, including the fallback and a native queue smoke test."""

from pathlib import Path
import sys
import unittest
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from tabledown_windows import clipboard_listener as listener


class ClipboardListenerTests(unittest.TestCase):
    def setUp(self):
        self.events = Mock(INFINITE=-1, WAIT_OBJECT_0=0)
        self.gui = Mock(error=OSError)
        self.user = Mock()
        self.gui.CreateWindow.return_value = 123
        self.events.MsgWaitForMultipleObjects.return_value = 1
        modules = patch.dict(sys.modules, win32event=self.events, win32gui=self.gui, win32con=Mock(QS_ALLINPUT=1))
        dll = patch.object(listener.ctypes, "WinDLL", create=True, return_value=self.user)
        modules.start()
        dll.start()
        self.addCleanup(modules.stop)
        self.addCleanup(dll.stop)
        self.watcher = listener.ClipboardListener()

    def test_register_pump_pause_resume_and_close(self):
        self.watcher.wait(True)
        self.user.AddClipboardFormatListener.assert_called_once_with(123)
        self.watcher.wait(True)
        self.events.MsgWaitForMultipleObjects.assert_called_once_with((self.watcher._event,), False, -1, 1)
        self.gui.PumpWaitingMessages.assert_called_once()
        self.watcher.wait(True, .2)
        self.assertEqual(self.events.MsgWaitForMultipleObjects.call_args.args[2], 200)
        self.watcher.wait(False)
        self.user.RemoveClipboardFormatListener.assert_called_once_with(123)
        self.gui.DestroyWindow.assert_called_once_with(123)
        self.events.WaitForSingleObject.assert_called_once_with(self.watcher._event, -1)
        self.watcher.wake()
        self.events.SetEvent.assert_called_once_with(self.watcher._event)
        self.watcher.wait(True)
        self.assertEqual(self.user.AddClipboardFormatListener.call_count, 2)
        self.watcher.close()
        self.assertEqual(self.gui.DestroyWindow.call_count, 2)

    def test_registration_failure_polls_only_when_enabled_and_recovers_on_resume(self):
        self.gui.CreateWindow.side_effect = [OSError(), 123]
        with patch.object(listener, "log"):
            self.watcher.wait(True)
        self.watcher.wait(True)
        self.events.WaitForSingleObject.assert_called_once_with(self.watcher._event, 100)
        self.watcher.wait(False)
        self.events.WaitForSingleObject.assert_called_with(self.watcher._event, -1)
        self.watcher.wait(True)
        self.user.AddClipboardFormatListener.assert_called_once_with(123)
        self.watcher.close()


@unittest.skipUnless(sys.platform == "win32", "requires a Win32 message queue")
class NativeListenerTests(unittest.TestCase):
    def test_real_registration_and_message_queue_without_mutating_clipboard(self):
        import win32gui

        watcher = listener.ClipboardListener()
        self.addCleanup(watcher.close)
        watcher.wait(True)
        self.assertIsNotNone(watcher._hwnd)
        win32gui.PostMessage(watcher._hwnd, 0x031D, 0, 0)  # WM_CLIPBOARDUPDATE
        with patch.object(win32gui, "PumpWaitingMessages", wraps=win32gui.PumpWaitingMessages) as pump:
            watcher.wait(True, 2)
            pump.assert_called_once()
        watcher.wake()
        watcher.wait(False)
        self.assertIsNone(watcher._hwnd)
        watcher.wait(True)
        self.assertIsNotNone(watcher._hwnd)
