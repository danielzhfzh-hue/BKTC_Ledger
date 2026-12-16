"""Exercise the real Cocoa close delegate in a separate process with a disposable DB."""
from pathlib import Path
import os
import subprocess
import sys
import tempfile
import unittest


class CloseGuardTests(unittest.TestCase):
    def test_decisions_and_reentry(self):
        from unittest.mock import Mock
        from native_client import CloseGuard
        for value, confirm, closes in [
            ("clean", False, True), ("saving", True, False), ("dirty", False, False),
            ("dirty", True, True), (None, False, False), ("unknown", True, True)
        ]:
            with self.subTest(value=value, confirm=confirm):
                window = Mock()
                window.run_js.return_value = value
                window.create_confirmation_dialog.return_value = confirm
                guard = CloseGuard(window)
                reentry = []
                window.destroy.side_effect = lambda: reentry.append(guard.closing())
                self.assertFalse(guard.closing())
                self.assertTrue(guard.pending.acquire(timeout=2))
                self.assertEqual(reentry, [True] if closes else [])
                self.assertEqual(window.create_confirmation_dialog.called, value not in ("clean", "saving"))

    def test_repeated_clicks_and_cancel(self):
        import threading
        from unittest.mock import Mock
        from native_client import CloseGuard
        window = Mock()
        resume = threading.Event()
        window.run_js.side_effect = lambda script: 'dirty' if resume.wait(2) else 'unknown'
        window.create_confirmation_dialog.return_value = False
        guard = CloseGuard(window)
        for _ in range(5):
            self.assertFalse(guard.closing())
        resume.set()
        self.assertTrue(guard.pending.acquire(timeout=2))
        guard.pending.release()
        window.create_confirmation_dialog.assert_called_once()
        window.destroy.assert_not_called()
        window.create_confirmation_dialog.return_value = True
        self.assertFalse(guard.closing())
        self.assertTrue(guard.pending.acquire(timeout=2))
        window.destroy.assert_called_once()


@unittest.skipUnless(sys.platform == "darwin" and os.getenv("KANKEN_TEST_COCOA"),
                     "requires an interactive Mac desktop")
class CocoaExitTests(unittest.TestCase):
    def test_window_and_application_exit(self):
        for action in ("close", "quit", "edited"):
            with self.subTest(action=action), tempfile.TemporaryDirectory() as root:
                run = subprocess.run([sys.executable, "-m", "tests.test_native_exit", action],
                                     cwd=Path(__file__).resolve().parents[1],
                                     env=dict(os.environ, HOME=root), capture_output=True,
                                     text=True, timeout=12)
                self.assertEqual(run.returncode, 0, run.stderr)
                self.assertIn("closed", run.stdout)


def exercise(action):
    import threading
    import faulthandler
    import webview
    from PyObjCTools import AppHelper
    from AppKit import NSApplication
    import app
    import local_web
    import native_client

    def request_close():
        application = NSApplication.sharedApplication()
        if action == "quit":
            application.terminate_(None)
        else:
            (application.mainWindow() or application.windows()[0]).performClose_(None)

    def wait_until_loaded():
        import time
        while not webview.windows:
            time.sleep(.05)
        window = webview.windows[0]
        window.events.loaded.wait()
        while not window.run_js("!!window.ledgerWebVersion"):
            time.sleep(.05)
        if action == "edited":
            # Use real WebKit state and simulate Cancel, then Discard.
            from threading import Event
            cancelled = Event()
            def confirm(title, text):
                if "未保存" not in text:
                    return False
                if cancelled.is_set():
                    return True
                cancelled.set()
                return False
            window.create_confirmation_dialog = confirm
            window.run_js("state.quoteDirty = true")
            AppHelper.callAfter(request_close)
            assert cancelled.wait(2)
            time.sleep(.15)
            assert window.run_js("state.quoteDirty")
        AppHelper.callAfter(request_close)

    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        api = app.Api(str(root/"test.db"))
        with local_web.LedgerService(api, Path("ui"), root/"cache", app.__version__) as srv:
            srv.platform = "mac"
            faulthandler.dump_traceback_later(8, exit=True)
            threading.Thread(target=wait_until_loaded, daemon=True).start()
            native_client.show(srv.url(), srv)
        faulthandler.cancel_dump_traceback_later()
        print("closed", flush=True)


if __name__ == "__main__":
    exercise(sys.argv[1])
