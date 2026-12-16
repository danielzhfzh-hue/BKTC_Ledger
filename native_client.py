"""Native WebKit / WebView2 window; business data stays in the local service."""
import argparse
import os
from pathlib import Path
import sys
import threading

import app
import local_web
import updater


def show(url, service=None, parent=None):
    import webview
    webview.settings["ALLOW_DOWNLOADS"] = True
    window = webview.create_window(app.APP_DISPLAY_NAME, url, width=1380, height=890,
                                   min_size=(980, 640), text_select=True)

    def closing():
        try:
            dirty = window.evaluate_js("Boolean(typeof state !== 'undefined' && (state.dirty || state.quoteDirty || state._saving))")
            if dirty:
                return window.create_confirmation_dialog(app.APP_DISPLAY_NAME, "还有未保存的修改，仍要关闭吗？")
        except Exception:
            pass

    window.events.closing += closing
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
