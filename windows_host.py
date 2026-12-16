"""Per-user Windows host for the browser-only Ledger."""
import argparse
import ctypes
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import subprocess
import sys
import threading
import time

import app
import local_web
import updater
import native_client


def select_database(root, legacy):
    config = root / "config.json"
    saved = app._load_config(str(config)) or app._load_config(str(legacy))
    path = saved.get("database_path")
    if path and not Path(path).is_file():
        raise FileNotFoundError("原数据库暂时不可用，请恢复路径后重试，未创建替代库。\n" + path)
    if not path:
        path = str(root / "data" / "BKTC_Ledger.db")
        Path(path).parent.mkdir(exist_ok=True)
    return app.Api(path, config_path=str(config), operator_name=saved.get("operator_name"))


def autorun(value=None):
    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                          r"Software\Microsoft\Windows\CurrentVersion\Run") as key:
        if value:
            winreg.SetValueEx(key, "LedgerWeb", 0, winreg.REG_SZ,
                              f'"{sys.executable}" --background')
        elif value is False:
            try:
                winreg.DeleteValue(key, "LedgerWeb")
            except FileNotFoundError:
                pass
        try:
            return bool(winreg.QueryValueEx(key, "LedgerWeb")[0])
        except FileNotFoundError:
            return False


def message(text, flags=0):
    return ctypes.windll.user32.MessageBoxW(None, str(text), "上海康肯营业管理系统", flags)


def run_host(root, args):
    import msvcrt
    import pystray
    from PIL import Image
    lock = (root / "instance.lock").open("a+b")
    lock.seek(0)
    command = root / "open.request"
    try:
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        if not args.background:
            command.touch()
        return
    command.unlink(missing_ok=True)
    api = select_database(root, app._default_config_path())
    updater.finish_cleanup(str(root), str(Path(sys.executable).parent))
    cleanup = threading.Timer(20, updater.cleanup_windows_helper, [root])
    cleanup.daemon = True
    cleanup.start()
    port = int((root / "port.txt").read_text().strip()) if (root / "port.txt").exists() else 18765
    if not 1024 <= port <= 65535:
        raise ValueError("端口范围为 1024 至 65535")
    try:
        server = local_web.LedgerService(api, Path(app.APP_DIR) / "ui", root / "web.json",
                                         app.__version__, resident=root, port=port)
    except OSError as exc:
        raise RuntimeError(f"无法监听本机端口 {port}。请关闭占用程序，或修改 {root / 'port.txt'} 后重启。") from exc
    server.platform = "windows"
    image = Image.open(Path(app.APP_DIR) / "branding/nav.png").convert("RGBA")
    def open_page():
        if server.installing:
            return
        client = subprocess.Popen([sys.executable, "--client", server.pair_url(native=True),
                                   "--parent", str(os.getpid())], cwd=root,
                                  env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1"))
        def fallback():
            if client.wait() and not server.stop.is_set():
                os.startfile(server.pair_url())
        threading.Thread(target=fallback, daemon=True).start()
    def backup():
        try:
            dest = root / "backups" / time.strftime("Ledger_%Y%m%d_%H%M%S.db")
            if not Path(api.database_path).is_file():
                raise ValueError("请先打开台账")
            updater.snapshot_sqlite(api.database_path, dest)
            message(f"备份已保存\n{dest}")
        except Exception as exc:
            message(exc, 16)
    def updates():
        while not server.stop.wait(20):
            try:
                logging.info("Web version %s", server.assets.check())
            except Exception as exc:
                logging.warning("Update offline: %s", exc)
            if server.stop.wait(43200):
                break
    def revoke():
        if message("撤销所有浏览器授权？请先保存已打开页面的修改。", 4) == 6:
            server.revoke()
    restart = threading.Event()
    def quit_host(relaunch=False):
        if server.pages and message("仍有网页打开，未保存的修改可能丢失。确认继续？", 4) != 6:
            return
        if relaunch:
            restart.set()
        server.stop.set()
    item = pystray.MenuItem
    icon = pystray.Icon("LedgerWeb", image, f"上海康肯营业管理系统 · {port}", pystray.Menu(
        item("打开客户端", open_page, default=True),
        item("本地服务 v" + app.__version__, None, enabled=False),
        item("打开数据库目录", lambda: os.startfile(str(Path(api.database_path).parent))),
        item("立即备份", backup),
        item("在浏览器打开", lambda: os.startfile(server.pair_url())),
        item("检查更新", lambda: os.startfile(server.pair_url() + ":update")),
        item("登录时启动", lambda: autorun(not autorun()), checked=lambda _: autorun()),
        item("撤销浏览器授权", revoke),
        item("查看运行日志", lambda: os.startfile(str(root / "service.log"))),
        item("重启服务", lambda: quit_host(True)), item("退出服务", lambda: quit_host(False))))
    def supervise():
        try:
            while not server.stop.wait(1):
                server.prune()
                if command.exists():
                    command.unlink(missing_ok=True)
                    open_page()
        except Exception:
            logging.exception("Service monitor")
            restart.set()
        finally:
            icon.stop()
    def ready(icon):
        icon.visible = True
        if args.update_health_marker:
            api.load_state()
            updater.mark_healthy(args.update_health_marker, args.update_result_file,
                                 app.__version__, api.database_path)
        logging.info("Ready on %s", server.origin)
        threading.Thread(target=supervise, daemon=True).start()
        threading.Thread(target=updates, daemon=True).start()
        if not args.background:
            open_page()
    with server:
        icon.run(ready)
    lock.close()
    if restart.is_set() and not server.installing:
        subprocess.Popen([sys.executable, "--background"], env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--background", action="store_true")
    for name in ("apply-update", "update-health-marker", "update-result-file", "database", "client"):
        parser.add_argument("--" + name)
    parser.add_argument("--parent", type=int)
    args = parser.parse_args()
    if args.apply_update:
        sys.exit(updater.run_helper(args.apply_update))
    if args.client:
        import re
        if not re.fullmatch(r"http://127[.]0[.]0[.]1:[0-9]+/#[A-Za-z0-9_-]+", args.client):
            sys.exit(1)
        native_client.show(args.client, parent=args.parent)
        sys.exit(0)
    directory = Path(os.environ["LOCALAPPDATA"]) / "BKTC_LedgerWeb"
    directory.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=[RotatingFileHandler(directory / "service.log", maxBytes=512000,
                                                      backupCount=2, encoding="utf-8")])
    try:
        run_host(directory, args)
    except Exception as exc:
        logging.exception("Startup")
        if not args.background:
            message(exc, 16)
        sys.exit(1)
