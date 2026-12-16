"""Process-local Ledger service, with separate revision state for every browser page."""
import json
import secrets
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import web_assets
import database

BUSINESS = frozenset("""
load_state save_data process_residuals get_financial_coverage generate get_unpaid_rows
get_erp_workspace list_master_data save_master_record list_work_items save_work_item
complete_work_item list_quotations get_quotation suggest_quotation_number quotation_defaults
quotation_history quotation_options save_quotation delete_quotation export_quotation
export_xlsx export_order_csv get_move_in_request_defaults export_move_in_request
get_audit_events export_audit open_path pick_editable_workbook preview_editable_import
confirm_editable_import export_editable_workbook
""".split())
DESKTOP = frozenset("""
pick_store set_operator_name check_update update_progress download_update install_update
get_update_result open_browser check_web_update
""".split())


class Page:
    def __init__(self, api, desktop):
        self.api = api
        self.desktop = desktop
        self.lock = threading.Lock()
        self.exports = set()
        self.picked = {}
        self.loaded = False

    def call(self, name, args, service):
        if service.preview and (name in ("pick_store", "install_update", "download_update")
                                or (name == "load_state" and args not in ([], [None]))):
            raise ValueError("预览版只使用测试副本，已禁用切库和整包安装")
        if self.desktop and name == "open_browser":
            if not webbrowser.open(service.url()):
                raise RuntimeError("无法打开默认浏览器")
            return True
        if self.desktop and name == "check_web_update":
            return service.assets.check()
        if name not in BUSINESS and not (self.desktop and name in DESKTOP):
            raise ValueError("该功能仅限桌面端")
        if not self.desktop:
            if self.api.database_path != service.desktop.database_path:
                raise ValueError("桌面端已切换数据库，请从桌面重新打开浏览器")
            if name == "load_state" and (self.loaded or args not in ([], [None])):
                raise ValueError("请刷新页面读取当前数据库")
            if name == "open_path" and (not args or args[0] not in self.exports):
                raise ValueError("仅可打开当前页面生成的文件")
            if name in ("preview_editable_import", "export_editable_workbook"):
                picked = self.picked.pop(name == "export_editable_workbook", None)
                if not picked or args != [picked]:
                    raise ValueError("请先选择 Excel 文件")
        if not self.loaded and name != "load_state":
            raise ValueError("请先加载台账")
        before = database.get_revision(self.api.database_path) if name == "load_state" and not any(args) else None
        result = getattr(self.api, name)(*args)
        if name == "load_state":
            if before and before != self.api.database_revision:
                self.loaded = False
                raise ValueError("加载时其他窗口保存了修改，请刷新页面")
            self.loaded = True
            result["web_version"] = service.assets.version
        if name == "pick_editable_workbook":
            self.picked[bool(args and args[0])] = result
        if isinstance(result, dict):
            for field in ("path", "xlsx_path"):
                path = result.get(field)
                if isinstance(path, str) and Path(path).suffix.lower() in (".xlsx", ".csv"):
                    self.exports.add(path)
        return result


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
                    return self.reply(403, {"error": "连接已失效，请从桌面端重新打开"})
                if name == "disconnect":
                    srv.pages.pop(token, None)
                    result = True
                elif name == "update_progress" and page.desktop:
                    result = page.api.update_progress()
                else:
                    with page.lock:
                        result = page.call(name, args, srv)
            self.reply(200, {"value": result})
        except Exception as exc:
            self.reply(400, {"error": str(exc)})


class LedgerService(ThreadingHTTPServer):
    def __init__(self, api, ui, cache, version, preview=False):
        self.preview = preview
        self.desktop = api
        self.assets = web_assets.Assets(ui, cache, version)
        self.keys = {secrets.token_urlsafe(32): True, secrets.token_urlsafe(32): False}
        self.pages = {}
        self.guard = threading.Lock()
        super().__init__(("127.0.0.1", 0), Handler)
        self.host = "127.0.0.1:" + str(self.server_port)
        self.origin = "http://" + self.host
        self.thread = threading.Thread(target=self.serve_forever, daemon=True)

    def url(self, desktop=False):
        key = next(k for k, v in self.keys.items() if v == desktop)
        return self.origin + "/#" + key

    def connect(self, key):
        if key not in self.keys:
            raise ValueError("请从 Ledger 桌面端打开本地网页")
        desktop = self.keys[key]
        with self.guard:
            if len(self.pages) >= 128:
                raise ValueError("打开的页面过多，请重新启动 Ledger")
            api = self.desktop if desktop else type(self.desktop)(
                self.desktop.database_path, operator_name=self.desktop.operator_name)
            token = secrets.token_urlsafe(32)
            self.pages[token] = Page(api, desktop)
            return {"token": token, "desktop": desktop, "preview": self.preview}

    def __enter__(self):
        self.thread.start()
        return self

    def __exit__(self, *args):
        self.shutdown()
        self.server_close()
        self.thread.join()
