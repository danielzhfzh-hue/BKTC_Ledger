"""Publish signed Ledger Web UI and optional x64 installer without touching desktop stable."""
import argparse
import base64
import hashlib
import json
from pathlib import Path
import secrets
import shlex
import subprocess
import sys
import tempfile
import urllib.error

from cryptography.hazmat.primitives.serialization import load_pem_private_key

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import update_feed as feed
import web_assets
from scripts.package_web import package

SSH = ["-i", str(Path.home()/".ssh/ledger_updates_vps"), "-o", "BatchMode=yes",
       "-o", "ConnectTimeout=15"]
HOST = "root@107.172.82.216"
BASE = "/srv/ledger-updates/ledger/web-only"
CHANNEL = "/web-only/windows-x64/latest.json"


def get(path, limit):
    with feed.open_url(feed.UPDATE_BASE_URL + path, timeout=160) as response:
        raw = response.read(limit+1)
    if len(raw) > limit:
        raise ValueError("下载长度超限")
    return raw


def ensure_new(path, version, expected):
    try:
        current = get(path, web_assets.LIMIT)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return
        raise
    item = feed.verify_manifest(json.loads(current))
    if current != expected and feed.version_tuple(item["version"]) >= feed.version_tuple(version):
        raise ValueError("禁止降级或覆盖已发布的版本")


def ssh(command):
    subprocess.run(["ssh", *SSH, HOST, command], check=True)


def publish(version, exe, clients=None, notes=""):
    feed.version_tuple(version)
    private = Path.home()/".config/BKTC_Ledger/publishing/release-signing.pem"
    key = load_pem_private_key(private.read_bytes(), None)
    ui = package(ROOT/"ui", version, key)
    ensure_new(web_assets.CHANNEL, version, ui)
    files = {"ui.json": ui}
    pointers = {"v1/latest.json": "ui.json"}
    if exe:
        name = f"LedgerWeb-{version}-Windows-x64-Setup.exe"
        if exe.name != name or not exe.read_bytes().startswith(b"MZ"):
            raise ValueError("安装包名称或格式错误")
        files[name] = exe.read_bytes()
        item = dict(product="BKTC_Ledger", format=1, kind="web-windows-x64", version=version,
                    name=name, size=len(files[name]), sha256=hashlib.sha256(files[name]).hexdigest())
        signature = base64.b64encode(key.sign(feed.canonical(item))).decode()
        envelope = {"payload": item, "signature": signature}
        feed.verify_manifest(envelope)
        files["installer.json"] = json.dumps(envelope).encode()
        ensure_new(CHANNEL, version, files["installer.json"])
        pointers["windows-x64/latest.json"] = "installer.json"
    if clients:
        assets = {}
        for arch, filename in [("Windows-x86_64", "Kanken-x64.zip"), ("macOS-arm64", "Kanken-arm64.tar.gz")]:
            path = clients / filename
            files[filename] = path.read_bytes()
            assets[arch] = dict(name=filename, version=version, size=len(files[filename]),
                                sha256=hashlib.sha256(files[filename]).hexdigest(), notes=notes)
        item = dict(product="BKTC_Ledger", format=1, kind="kanken-client", version=version, assets=assets)
        envelope = dict(payload=item, signature=base64.b64encode(key.sign(feed.canonical(item))).decode())
        feed.verify_manifest(envelope)
        files["clients.json"] = json.dumps(envelope).encode()
        ensure_new("/web-only/client/latest.json", version, files["clients.json"])
        pointers["client/latest.json"] = "clients.json"
    staging = BASE + "/stage-" + secrets.token_hex(8) + ".upload"
    target = BASE + "/versions/" + version
    with tempfile.TemporaryDirectory() as tmp:
        paths = []
        checks = []
        for filename, data in files.items():
            file = Path(tmp)/filename
            file.write_bytes(data)
            paths.append(str(file))
            checks.append(hashlib.sha256(data).hexdigest()+"  "+filename)
        ssh(f"mkdir -p {BASE}/client {BASE}/v1 {BASE}/windows-x64 {BASE}/versions && mkdir -m 700 {staging}")
        subprocess.run(["scp", *SSH, *paths, HOST+":"+staging+"/"], check=True)
        commands = ["set -eu", "cd "+staging,
                    "printf '%s\\n' "+' '.join(map(shlex.quote,checks))+" | sha256sum -c -",
                    "chmod 644 "+" ".join(files),
                    f"if test -d {target}; then (cd {target}; printf '%s\\n' "+
                    ' '.join(map(shlex.quote, checks))+" | sha256sum -c -); else "+
                    f"mv {staging} {target}; chmod 755 {target}; fi"]
        for pointer, source in pointers.items():
            commands.extend([f"cp {target}/{source} {BASE}/{pointer}.upload",
                             f"mv {BASE}/{pointer}.upload {BASE}/{pointer}"])
        ssh("flock /srv/ledger-updates/publish.lock sh -c "+shlex.quote("\n".join(commands)))
        names = " ".join(map(shlex.quote, files))
        ssh(f"if test -d {staging}; then cd {staging} && rm -f -- {names} && cd / && rmdir {staging}; fi")
    for pointer, source in pointers.items():
        if get("/web-only/"+pointer, web_assets.LIMIT) != files[source]:
            raise RuntimeError("线上签名清单回验失败")
    if exe and get("/web-only/versions/"+version+"/"+name, len(files[name])) != files[name]:
        raise RuntimeError("线上安装包回验失败")
    if clients:
        for asset in assets.values():
            filename = asset["name"]
            if get("/web-only/versions/"+version+"/"+filename, asset["size"]) != files[filename]:
                raise RuntimeError("在线更新包回验失败 " + filename)
    print("Verified", version, checks)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--installer", type=Path)
    parser.add_argument("--clients", type=Path)
    parser.add_argument("--notes", default="")
    args = parser.parse_args()
    publish(args.version, args.installer, args.clients, args.notes)
