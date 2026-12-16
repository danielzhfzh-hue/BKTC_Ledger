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
import windows_updates
import update_feed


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
    return ctypes.windll.user32.MessageBoxW(None, str(text), "Ledger Web", flags)


def run_host(root, args):
    import msvcrt
    import pystray
    from PIL import Image, ImageDraw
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
    port = int((root / "port.txt").read_text().strip()) if (root / "port.txt").exists() else 18765
    if not 1024 <= port <= 65535:
        raise ValueError("端口范围为 1024 至 65535")
    try:
        server = local_web.LedgerService(api, Path(app.APP_DIR) / "ui", root / "web.json",
                                         app.__version__, resident=root, port=port)
    except OSError as exc:
        raise RuntimeError(f"无法监听本机端口 {port}。请关闭占用程序，或修改 {root / 'port.txt'} 后重启。") from exc
    image = Image.new("RGB", (64, 64), "#106451")
    ImageDraw.Draw(image).line([(20, 12), (20, 48), (48, 48)], fill="white", width=9)
    def open_page():
        os.startfile(server.pair_url())
    def backup():
        try:
            dest = root / "backups" / time.strftime("Ledger_%Y%m%d_%H%M%S.db")
            if not Path(api.database_path).is_file():
                raise ValueError("请先打开台账")
            updater.snapshot_sqlite(api.database_path, dest)
            message(f"备份已保存\n{dest}")
        except Exception as exc:
            message(exc, 16)
    def check(manual=False):
        try:
            version = server.assets.check()
            logging.info("Web version %s", version)
            if manual:
                message(f"本地界面 v{version}。已打开的页面请保存后刷新。")
        except Exception as exc:
            logging.warning("Update offline: %s", exc)
            if manual:
                message("检查失败，继续使用本地界面。\n" + str(exc), 48)
    installer_lock = threading.Lock()
    def check_installer():
        if not installer_lock.acquire(False):
            return
        try:
            asset = windows_updates.latest()
            version = asset["version"]
            if update_feed.version_tuple(version) <= update_feed.version_tuple(app.__version__):
                message("本地服务已是最新版本。")
                return
            if message(f"发现服务 v{version}，是否下载并校验安装包？", 4) != 6:
                return
            target = windows_updates.download(asset, root)
            if server.pages:
                message(f"请先保存并关闭所有网页，再退出服务运行安装包。\n{target}")
            elif message("安装包已校验。现在退出服务并启动安装吗？", 4) == 6:
                pending.append(target)
                server.stop.set()
        except Exception as exc:
            message("服务更新失败，未更换当前程序。\n" + str(exc), 48)
        finally:
            installer_lock.release()
    pending = []

    def updates():
        while not server.stop.wait(20):
            check()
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
    icon = pystray.Icon("LedgerWeb", image, f"Ledger Web · {port}", pystray.Menu(
        item("打开订单管理", open_page, default=True),
        item("本地服务 v" + app.__version__, None, enabled=False),
        item("打开数据库目录", lambda: os.startfile(str(Path(api.database_path).parent))),
        item("立即备份", backup),
        item("检查界面更新", lambda: threading.Thread(target=check, args=(True,), daemon=True).start()),
        item("检查服务更新", lambda: threading.Thread(target=check_installer, daemon=True).start()),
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
        logging.info("Ready on %s", server.origin)
        threading.Thread(target=supervise, daemon=True).start()
        threading.Thread(target=updates, daemon=True).start()
        if not args.background:
            open_page()
    with server:
        icon.run(ready)
    lock.close()
    if pending:
        subprocess.Popen([str(pending[0])], cwd=root)
    elif restart.is_set():
        subprocess.Popen([sys.executable, "--background"], env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--background", action="store_true")
    args = parser.parse_args()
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
