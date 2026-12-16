"""Signed, offline-first UI bundles. Serve only the fixed application files."""
import json
import os
import tempfile
import threading
import urllib.error
from pathlib import Path

import update_feed

FILES = ("index.html", "app.js", "erp_v2.js", "residuals.js", "i18n.js", "style.css", "bridge.js")
TYPES = {".html": "text/html", ".css": "text/css", ".js": "text/javascript"}
CHANNEL = "/web-only/v1/latest.json"
LIMIT = 8 * 1024 * 1024


def payload(ui, version):
    update_feed.version_tuple(version)
    return dict(product="BKTC_Ledger", format=1, kind="web-only", api=1, version=version,
                files={name: (Path(ui) / name).read_text(encoding="utf-8") for name in FILES})


def verify(raw):
    if len(raw) > LIMIT:
        raise ValueError("界面包过大")
    item = update_feed.verify_manifest(json.loads(raw))
    if item.get("kind") != "web-only" or item.get("api") != 1:
        raise ValueError("本地服务版本不兼容")
    update_feed.version_tuple(item["version"])
    files = item["files"]
    if set(files) != set(FILES) or not all(isinstance(v, str) and v.strip() for v in files.values()):
        raise ValueError("界面文件不完整")
    return item


class Assets:
    def __init__(self, ui, cache, version):
        self.cache = Path(cache)
        self.lock = threading.Lock()
        self.builtin = payload(ui, version)
        self.active = self.builtin
        try:
            item = verify(self.cache.read_bytes())
            if update_feed.version_tuple(item["version"]) > update_feed.version_tuple(version):
                self.active = item
        except Exception:
            # Offline, absent or invalid cache: packaged interface remains available.
            pass

    @property
    def version(self):
        return self.active["version"]

    def get(self, path):
        item = self.active
        name = "index.html" if path == "/" else path.removeprefix("/")
        if name not in FILES:
            return None
        return item["files"][name].encode(), TYPES[Path(name).suffix]

    def check(self):
        with self.lock:
            try:
                with update_feed.open_url(update_feed.UPDATE_BASE_URL + CHANNEL, timeout=12) as response:
                    raw = response.read(LIMIT + 1)
            except urllib.error.HTTPError as exc:
                if exc.code == 404:
                    raise ValueError("此更新频道尚未发布") from exc
                raise
            item = verify(raw)
            if update_feed.version_tuple(item["version"]) > update_feed.version_tuple(self.version):
                self.cache.parent.mkdir(parents=True, exist_ok=True)
                with tempfile.NamedTemporaryFile(dir=self.cache.parent, delete=False) as tmp:
                    tmp.write(raw)
                try:
                    os.replace(tmp.name, self.cache)
                finally:
                    Path(tmp.name).unlink(missing_ok=True)
                self.active = item
            return self.version
