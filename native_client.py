"""Native WebKit / WebView2 window; business data stays in the local service."""
import argparse
import os
import queue
from pathlib import Path
import sys
import threading

import app
import local_web
import updater


class CloseGuard:
    """Return immediately to Cocoa/WinForms before querying their UI thread."""

    def __init__(self, window):
        self.window = window
        self.pending = threading.Lock()
        self.approved = threading.Event()

    def closing(self):
        # WinForms calls FormClosing again for destroy(). Cocoa closes directly.
        if self.approved.is_set():
            return True
        if self.pending.acquire(blocking=False):
            threading.Thread(target=self._decide, daemon=True).start()
        return False

    def _read_state(self, result):
        try:
            # run_js executes a fixed expression directly, without CSP-blocked eval().
            value = self.window.run_js("""
                (() => {
                    if (typeof state === 'undefined') return 'unknown';
                    if (state._saving || state._quoteSaving) {
                        toast('正在保存，请稍后再退出', 'error');
                        return 'saving';
                    }
                    return state.dirty || state.quoteDirty ? 'dirty' : 'clean';
                })()
            """)
        except Exception:
            value = 'unknown'
        result.put(value)

    def _decide(self):
        try:
            result = queue.Queue(maxsize=1)
            threading.Thread(target=self._read_state, args=(result,), daemon=True).start()
            try:
                status = result.get(timeout=3)
            except queue.Empty:
                status = 'unknown'
            if status == 'saving':
                return
            if status != 'clean':
                message = ('还有未保存的修改，仍要关闭吗？' if status == 'dirty' else
                           '无法确认保存状态，退出可能丢失修改。仍要关闭吗？')
                if not self.window.create_confirmation_dialog(app.APP_DISPLAY_NAME, message):
                    return
            self.approved.set()
            try:
                self.window.destroy()
            except Exception:
                self.approved.clear()
                raise
        finally:
            self.pending.release()


def show(url, service=None, parent=None):
    import webview
    webview.settings["ALLOW_DOWNLOADS"] = True
    window = webview.create_window(app.APP_DISPLAY_NAME, url, width=1380, height=890,
                                   min_size=(980, 640), text_select=True)

    window.events.closing += CloseGuard(window).closing
    if service or parent:
        def wait():
            if service:
                service.stop.wait()
            else:
                updater._wait_for_exit(parent, 86400 * 365)
            if not closed.is_set():
                window.destroy()
        closed = threading.Event()
        window.events.closed += closed.set
        threading.Thread(target=wait, daemon=True).start()
    webview.start(private_mode=False, storage_path=str(Path(app._default_config_path()).parent / "client-view"),
                  gui="edgechromium" if os.name == "nt" else "cocoa")


def main():
    parser = argparse.ArgumentParser()
    for name in ("apply-update", "update-health-marker", "update-result-file", "database"):
        parser.add_argument("--" + name)
    args = parser.parse_args()
    if args.apply_update:
        return updater.run_helper(args.apply_update)
    config = Path(app._default_config_path())
    saved = app._load_config(str(config))
    db = args.database or saved.get("database_path")
    if not db:
        db = app.DEFAULT_DATABASE if Path(app.DEFAULT_DATABASE).is_file() else str(config.parent / "data/BKTC_Ledger.db")
    elif not Path(db).is_file():
        raise FileNotFoundError("原数据库不可用，未创建替代库：" + db)
    if app.IS_FROZEN:
        target = next(p for p in Path(sys.executable).parents if p.suffix == ".app")
        updater.finish_cleanup(str(config.parent), str(target))
    api = app.Api(db, config_path=str(config), operator_name=saved.get("operator_name"))
    api.update_health_marker = args.update_health_marker
    api.update_result_file = args.update_result_file
    with local_web.LedgerService(api, Path(app.APP_DIR)/"ui", config.parent/"desktop-web.json",
                                 app.__version__) as server:
        server.platform = "mac"
        show(server.url(), server)


if __name__ == "__main__":
    sys.exit(main())
