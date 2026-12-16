"""Windows CI only. Uses an empty runner profile and synthetic records."""
import hashlib
import json
import os
from pathlib import Path
import secrets
import sqlite3
import subprocess
import sys
import time
import urllib.request
import winreg

import psutil

sys.stdout.reconfigure(encoding="utf-8")

assert os.environ.get("GITHUB_ACTIONS") == "true"
local = Path(os.environ["LOCALAPPDATA"])
root = local / "BKTC_LedgerWeb"
exe = local / "Programs/LedgerWeb/runtime/LedgerWeb.exe"
setup = next(Path("installer").glob("*.exe"))
origin = "http://127.0.0.1:18765"
device = secrets.token_urlsafe(32)
root.mkdir()
(root / "browsers.json").write_text(json.dumps([hashlib.sha256(device.encode()).hexdigest()]))
flags = ["/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART"]


def rpc(token, method, args=None):
    req = urllib.request.Request(origin + "/api", json.dumps([method, args or []]).encode(),
                                 {"Content-Type": "application/json", "Origin": origin,
                                  "Authorization": "Bearer " + token})
    with urllib.request.urlopen(req, timeout=12) as response:
        return json.load(response)["value"]


def wait_ready(version="1.16.8"):
    for i in range(35):
        try:
            with urllib.request.urlopen(origin, timeout=.4) as response:
                assert b"erpSidebar" in response.read()
            break
        except OSError:
            if i > 4 and not any(p.info["name"] == "LedgerWeb.exe" for p in psutil.process_iter(["name"])):
                raise RuntimeError("service exited before ready")
            time.sleep(.45)
    else:
        raise RuntimeError("Startup timeout")
    token = rpc(device, "connect")["token"]
    state = rpc(token, "load_state")
    assert state["version"] == version
    assert Path(state["database_path"]) == root / "data/BKTC_Ledger.db"
    return token, state


def stop(token):
    assert rpc(token, "stop")
    for _ in range(30):
        if not any(p.info["name"] == "LedgerWeb.exe" for p in psutil.process_iter(["name"])):
            return
        time.sleep(.5)
    raise RuntimeError("Failed to stop")


def auto():
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run") as key:
        try:
            return winreg.QueryValueEx(key, "LedgerWeb")[0]
        except FileNotFoundError:
            return None


try:
    previous = Path("previous/installer/LedgerWeb-1.16.6-Windows-x64-Setup.exe")
    if previous.exists():
        assert hashlib.sha256(previous.read_bytes()).hexdigest() == "c8a2087ace475ef212708618b60184f323f7cdcfe669890e66e1761b0a2d198a"
        subprocess.run([str(previous), *flags], check=True, timeout=100)
        token, old = wait_ready("1.16.6")
        rpc(token, "set_operator_name", ["Upgrade-check"])
        stop(token)
    start = time.monotonic()
    subprocess.run([str(setup), *flags, "/LOG=install.log"], check=True, timeout=100)
    print("Setup installed")
    assert exe.exists()
    assert auto() == f'"{exe}" --background', auto()
    assert (Path(os.environ["APPDATA"]) / "Microsoft/Windows/Start Menu/Programs/上海康肯营业管理系统.lnk").exists()
    token, state = wait_ready()
    if previous.exists():
        assert state["operator_name"] == "Upgrade-check" and old["database_path"] == state["database_path"]
        print("In-place upgrade from 1.16.6 OK, profile, database path and browser credential retained")
    print("Install and first load seconds", time.monotonic() - start)
    db = Path(state["database_path"])
    rpc(token, "set_operator_name", ["CI-user"])
    stop(token)
    start = time.monotonic()
    process = subprocess.Popen(auto())
    p = psutil.Process(process.pid)
    token, state = wait_ready()
    assert state["operator_name"] == "CI-user"
    print("Restart and first load seconds", time.monotonic() - start)
    rpc(token, "disconnect")
    print("Idle CPU %", p.cpu_percent(interval=17), "RSS MiB", round(p.memory_info().rss / 1048576, 1))
    token, state = wait_ready()
    stop(token)
    subprocess.run([str(exe.parent.parent / "unins000.exe"), *flags], check=True, timeout=90)
    time.sleep(3)
    assert not exe.exists() and not auto() and db.exists()
    with sqlite3.connect(db) as con:
        assert con.execute("pragma integrity_check").fetchone()[0] == "ok"
    print("Install, login command, reconnect after closing, stop, uninstall, data retention OK")
finally:
    if (root / "service.log").exists():
        print((root / "service.log").read_text(encoding="utf8")[-1800:])
