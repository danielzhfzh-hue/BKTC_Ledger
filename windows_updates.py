"""Installer channel independent of the legacy desktop update manifest."""
import hashlib
import json
import os

import update_feed as feed


def latest():
    with feed.open_url(feed.UPDATE_BASE_URL + "/web-only/windows-x64/latest.json", timeout=12) as response:
        return verify(response.read(65536))


def verify(raw):
    asset = feed.verify_manifest(json.loads(raw))
    feed.version_tuple(asset["version"])
    expected = "LedgerWeb-" + asset["version"] + "-Windows-x64-Setup.exe"
    if (asset.get("kind") != "web-windows-x64" or asset["name"] != expected
            or not 0 < asset["size"] <= 256 * 1024 * 1024):
        raise ValueError("安装包清单不匹配")
    return asset


def download(asset, root):
    url = feed.UPDATE_BASE_URL + "/web-only/versions/" + asset["version"] + "/" + asset["name"]
    target = root / asset["name"]
    partial = target.with_suffix(".part")
    digest = hashlib.sha256()
    total = 0
    try:
        with feed.open_url(url, timeout=120) as response, partial.open("wb") as f:
            while block := response.read(131072):
                total += len(block)
                if total > asset["size"]:
                    raise ValueError("安装包过大")
                digest.update(block)
                f.write(block)
        if total != asset["size"] or digest.hexdigest() != asset["sha256"]:
            raise ValueError("安装包校验失败")
        os.replace(partial, target)
        return target
    finally:
        partial.unlink(missing_ok=True)
