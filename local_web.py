"""Process-local Ledger service, with separate revision state for every browser page."""
import json
import logging
import hashlib
import os
import socket
import secrets
import select
import threading
import base64
import time
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import web_assets
import database

BUSINESS = frozenset("""
load_state save_data process_residuals get_financial_coverage generate get_unpaid_rows
get_erp_workspace list_master_data save_master_record list_work_items save_work_item
complete_work_item list_quotations get_quotation suggest_quotation_number quotation_defaults
quotation_history quotation_options save_quotation delete_quotation export_quotation seal_profile preview_quotation_seal
export_xlsx export_order_csv get_move_in_request_defaults export_move_in_request
get_audit_events export_audit set_operator_name
""".split())


class Page:
    def __init__(self, api):
        self.api = api
        self.lock = threading.Lock()
        self.exports = set()
        self.loaded = False
        self.expires = time.monotonic() + 1800
        self.upload = None

    def close(self):
        with self.lock:
            if self.upload:
                self.upload.cleanup()
                self.upload = None

    def call(self, name, args, service):
        if name == "load_state" and (self.loaded or args not in ([], [None])):
            raise ValueError("网页版仅使用本次启动的数据库，请刷新页面")
        if not self.loaded and name != "load_state":
            raise ValueError("请先加载台账")
        if service.platform and name == "client_check":
            return self.api.check_update()
        if service.platform and name == "client_download":
            if len(args) != 1:
                raise ValueError("缺少版本号")
            if getattr(self, "downloading", False):
                raise RuntimeError("正在下载")
            self.downloading = True
            self.download_error = ""
            self.api._update_progress = {}
            def download():
                try:
                    self.api.download_update(args[0])
                except Exception as exc:
                    self.download_error = str(exc) or "下载校验失败"
                finally:
                    self.downloading = False
            threading.Thread(target=download, daemon=True).start()
            return True
        if service.platform and name == "client_progress":
            return dict(self.api.update_progress(), running=getattr(self, "downloading", False),
                        error=getattr(self, "download_error", ""))
        if service.platform and name == "client_result":
            return self.api.get_update_result()
        if service.platform and name == "client_install":
            with service.guard:
                if len(service.pages) != 1 or service.installing:
                    raise RuntimeError("请先保存并关闭其他客户端或浏览器标签页，再重试")
                if not self.api._ready_package or getattr(self, "downloading", False):
                    raise ValueError("更新包尚未就绪")
                asset = self.api._ready_package[0]
                if args != [asset["version"]]:
                    raise ValueError("更新版本不一致")
                service.installing = True
            try:
                self.api._close_for_update = service.stop.set
                self.api.background_update = service.platform == "windows" and not self.native
                return self.api.install_update(asset["url"], "", asset["name"], asset["version"], prepared=True)
            except Exception:
                service.installing = False
                raise
        if name == "check_web_update":
            return service.assets.check()
        if name == "stop":
            if len(service.pages) > 1:
                raise ValueError("请先关闭其他 Ledger 网页")
            service.stop.set()
            return True
        if name == "file":
            if len(args) != 1 or args[0] not in self.exports:
                raise ValueError("只允许下载当前页面导出的文件")
            return self.attachment(Path(args[0]))
        if name == "editable_download":
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "Ledger_可编辑.xlsx"
                self.api.export_editable_workbook(str(path))
                return self.attachment(path)
        if name == "editable_preview":
            if self.upload:
                self.upload.cleanup()
            self.upload = tempfile.TemporaryDirectory()
            path = Path(self.upload.name) / "import.xlsx"
            path.write_bytes(base64.b64decode(args[0], validate=True))
            return self.api.preview_editable_import(str(path))
        if name not in BUSINESS:
            raise ValueError("网页版不支持该操作")
        before = database.get_revision(self.api.database_path) if name == "load_state" and not any(args) else None
        result = getattr(self.api, name)(*args)
        if name == "set_operator_name":
            service.api.operator_name = self.api.operator_name
        if name == "load_state":
            if before and before != self.api.database_revision:
                self.loaded = False
                raise ValueError("加载时其他窗口保存了修改，请刷新页面")
            self.loaded = True
            result["web_version"] = service.assets.version
            result["quotation_seal"] = True
        if name == "confirm_editable_import" and self.upload:
            self.upload.cleanup()
            self.upload = None
        if isinstance(result, dict):
            for field in ("path", "xlsx_path"):
                path = result.get(field)
                if isinstance(path, str) and Path(path).suffix.lower() in (".xlsx", ".csv"):
                    self.exports.add(path)
        return result


    @staticmethod
    def attachment(path):
        return {"name": path.name, "data": base64.b64encode(path.read_bytes()).decode("ascii")}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # Do not log business data or credentials.

    def setup(self):
        super().setup()
        self.connection.settimeout(15)

    def reply(self, status, data, kind="application/json"):
        if kind == "application/json":
            data = json.dumps(data, ensure_ascii=False, allow_nan=False).encode()
        self.send_response(status)
        self.send_header("Content-Type", kind + "; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; object-src 'none'; form-action 'none'")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.headers.get("Host") != self.server.host:
            return self.reply(403, {})
        asset = self.server.assets.get(self.path)
        if asset is None:
            return self.reply(404, {})
        return self.reply(200, *asset)

    def do_POST(self):
        srv = self.server
        if (self.headers.get("Host") != srv.host or self.headers.get("Origin") != srv.origin
                or self.headers.get_content_type() != "application/json" or self.path != "/api"):
            return self.reply(403, {})
        try:
            size = int(self.headers.get("Content-Length", "-1"))
            if not 0 < size <= 32 * 1024 * 1024:
                return self.reply(413, {})
            name, args = json.loads(self.rfile.read(size))
            if not isinstance(args, list) or not isinstance(name, str):
                return self.reply(400, {})
            token = self.headers.get("Authorization", "").removeprefix("Bearer ")
            if name == "connect":
                result = srv.connect(token)
            else:
                page = srv.pages.get(token)
                if not page:
                    return self.reply(403, {"error": "连接已失效，请重新启动本地网页版"})
                page.expires = time.monotonic() + 1800
                if name == "heartbeat":
                    # Detect an abrupt browser exit even if pagehide never fired.
                    for _ in range(8):
                        if srv.stop.is_set() or token not in srv.pages:
                            return
                        if select.select([self.connection], [], [], 1)[0]:
                            page.expires = time.monotonic() + 3
                            return
                    result = {"web": srv.assets.version, "revision": database.get_revision(page.api.database_path)}
                elif name == "disconnect":
                    srv.pages.pop(token, None)
                    page.close()
                    srv.last_close = time.monotonic()
                    result = True
                else:
                    if srv.installing:
                        raise RuntimeError("正在更新，请等待重启")
                    queued = time.perf_counter()
                    with page.lock:
                        if srv.installing:
                            raise RuntimeError("正在更新，请等待重启")
                        started = time.perf_counter()
                        result = page.call(name, args, srv)
                    if name in ("load_state", "get_erp_workspace", "list_master_data"):
                        logging.info("%s queue=%.1fms compute=%.1fms", name,
                                     (started - queued) * 1000, (time.perf_counter() - started) * 1000)
            self.reply(200, {"value": result})
        except ConnectionError:
            return  # Navigation can close the socket before the response.
        except Exception as exc:
            self.reply(400, {"error": str(exc)})


class LedgerService(ThreadingHTTPServer):
    daemon_threads = False
    allow_reuse_address = os.name != "nt"  # Windows uses exclusive bind instead.

    def __init__(self, api, ui, cache, version, preview=False, *, resident=None, port=0):
        self.platform = None
        self.installing = False
        self.native_invites = set()
        self.resident = resident
        self.invites = {}
        self.preview = preview
        self.api = api
        self.stop = threading.Event()
        self.last_close = None
        self.version = version
        self.assets = web_assets.Assets(ui, cache, version)
        self.key = secrets.token_urlsafe(32)
        self.pages = {}
        self.guard = threading.Lock()
        super().__init__(("127.0.0.1", port), Handler, bind_and_activate=False)
        try:
            if os.name == "nt":
                self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            self.server_bind()
            self.server_activate()
        except Exception:
            self.server_close()
            raise
        self.host = "127.0.0.1:" + str(self.server_port)
        self.origin = "http://" + self.host
        self.thread = threading.Thread(target=self.serve_forever, daemon=True)

    def url(self):
        return self.origin + "/#" + self.key

    def pair_url(self, native=False):
        with self.guard:
            self.invites = {k: t for k, t in self.invites.items() if t > time.monotonic()}
            code = secrets.token_urlsafe(32)
            self.native_invites.intersection_update(self.invites)
            self.invites[code] = time.monotonic() + 90
            if native:
                self.native_invites.add(code)
            return self.origin + "/#" + code

    def revoke(self):
        with self.guard:
            (self.resident / "browsers.json").unlink(missing_ok=True)
            self.invites.clear()
            pages = list(self.pages.values())
            self.pages.clear()
        for page in pages:
            page.close()

    def authorize(self, key):
        if self.resident is None:
            if not secrets.compare_digest(self.key, key):
                raise ValueError("请通过 Ledger Web 启动本地网页")
            return None
        path = self.resident / "browsers.json"
        known = json.loads(path.read_text()) if path.exists() else []
        if self.invites.pop(key, 0) > time.monotonic():
            device = secrets.token_urlsafe(32)
            known.append(hashlib.sha256(device.encode()).hexdigest())
            tmp = path.with_suffix(".tmp")
            tmp.write_text(json.dumps(known[-64:]))
            os.replace(tmp, path)
            return device
        if hashlib.sha256(key.encode()).hexdigest() not in known:
            raise ValueError("请从 Windows 开始菜单或托盘打开 Ledger Web，授权当前浏览器")
        return None

    def connect(self, key):
        with self.guard:
            if self.installing:
                raise RuntimeError("正在更新，请稍后重试")
            native = self.platform == "mac" or key in self.native_invites
            self.native_invites.discard(key)
            credential = self.authorize(key)
            if len(self.pages) >= 128:
                raise ValueError("打开的页面过多，请重新启动 Ledger")
            api = type(self.api)(self.api.database_path, config_path=self.api.config_path,
                                 operator_name=self.api.operator_name)
            token = secrets.token_urlsafe(32)
            api.client_updates = bool(self.platform)
            api.update_health_marker = self.api.update_health_marker
            api.update_result_file = self.api.update_result_file
            self.api.update_health_marker = None
            self.pages[token] = Page(api)
            self.pages[token].native = native
            return {"token": token, "version": self.version, "platform": self.platform, "native": native, "preview": self.preview, "device": credential,
                    "resident": self.resident is not None}

    def prune(self):
        for token, page in list(self.pages.items()):
            if time.monotonic() > page.expires and not page.lock.locked():
                self.pages.pop(token, None)
                page.close()
                self.last_close = time.monotonic()

    def wait(self):
        started = time.monotonic()
        while not self.stop.wait(1):
            self.prune()
            now = time.monotonic()
            if not self.pages and (now - (self.last_close or started) > (15 if self.last_close else 120)):
                return

    def __enter__(self):
        self.thread.start()
        return self

    def __exit__(self, *args):
        self.stop.set()
        self.shutdown()
        self.server_close()
        self.thread.join()
        for page in self.pages.values():
            page.close()
