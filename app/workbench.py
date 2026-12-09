"""Serve product templates and reporting events from one local AFS workbench."""

import argparse
from pathlib import Path
import re
from urllib.parse import urlsplit
import webbrowser

from app import LOCK, TOKEN, XLSX_MIME, ThreadingHTTPServer
from event_workbench import Events, note_export
import product_workbench as products
from product_store import BAD_WORKBOOK, ProductWorkbench
import template_web as reporting


REPORT = re.compile(r"(/report/([a-f0-9]{32})/([A-Z0-9][A-Z0-9_-]{0,39}))(/.*)?")
EVENT_PAGE = re.compile(r"/events(?:/[a-f0-9]{32})?")
EVENT_ASSETS = {"/events.js": "text/javascript; charset=utf-8",
                "/events.css": "text/css; charset=utf-8"}
REPORT_GET = {"/", "/api/state", "/api/drafts"}
REPORT_FILE = re.compile(r"/(?:api/report-preview/[a-f0-9]{32}|draft-file/[a-f0-9]{32}/[a-f0-9]{32}\.pdf|candidate/[a-f0-9]{32}\.pdf)")
REPORT_POST = {
    "/api/drafts/open", "/api/shared-drive", "/api/preview", "/api/layout",
    *("/api/draft/" + action for action in (
        "begin", "save", "check", "acknowledge", "apply-section", "start-new",
        "share", "read-share", "import-word", "layout", "export-word", "export-pdf", "word-for-editing",
    )),
}


class Handler(reporting.Handler, products.Handler):
    @property
    def events(self):
        return self.server.events

    def scoped_report(self, match, method):
        if not self.request_allowed(mutate=method == "POST"):
            return
        prefix, event_id, product, tail = match.groups()
        route = tail or "/"
        allowed = (route in REPORT_GET or REPORT_FILE.fullmatch(route)) if method == "GET" else route in REPORT_POST
        if not allowed:
            return self.send_json({"error": "页面不存在。"}, 404)
        try:
            event, member = self.events.member(event_id, product)
            path = urlsplit(self.path)
            self.report_event = {"id": event_id, "archived": bool(event["archived_at"]),
                                 "name": event["name"], "product_name": member["product_name"],
                                 "product_id": product,
                                 "period_start": event["period_start"], "period_end": event["period_end"],
                                 "prefix": prefix}
            self.path = route + ("?" + path.query if path.query else "")
            with reporting.report_directory(self.events.directory(event, member)):
                if not reporting.state().get("run"):
                    raise ValueError("请在事件详情先导入此产品的 Excel。")
                if method == "POST":
                    return reporting.Handler.do_POST(self)
                return reporting.Handler.do_GET(self)
        except ValueError as error:
            return self.send_json({"error": str(error)}, 422)
        except FileNotFoundError:
            return self.send_json({"error": "报告文件未找到。"}, 404)

    def mutate_template(self, route):
        context = self.report_event
        # Reporting mutations run under the same lock as event archival and Excel import.
        if route not in {"/api/preview", "/api/layout"}:
            self.events._active(self.events.member(context["id"], context["product_id"])[0])
        return super().mutate_template(route)

    def note_export(self, kind, version):
        note_export(kind, version)

    def do_GET(self):
        path = urlsplit(self.path).path
        report = REPORT.fullmatch(path)
        if report:
            return self.scoped_report(report, "GET")
        if path in reporting.ASSETS:
            if self.request_allowed():
                return self.send_file(products.ROOT / path[1:], reporting.ASSETS[path])
            return
        if EVENT_PAGE.fullmatch(path) or path in EVENT_ASSETS:
            if not self.request_allowed():
                return
            if path in EVENT_ASSETS:
                return self.send_file(products.ROOT / path[1:], EVENT_ASSETS[path])
            return self.send_file(products.ROOT / "events.html", "text/html; charset=utf-8")
        if path.startswith("/api/events"):
            return self.event_api("GET")
        return products.Handler.do_GET(self)

    def do_POST(self):
        path = urlsplit(self.path).path
        report = REPORT.fullmatch(path)
        if report:
            return self.scoped_report(report, "POST")
        if path.startswith("/api/events") or path == "/api/report-types":
            return self.event_api("POST")
        return products.Handler.do_POST(self)

    def event_api(self, method):
        if not self.request_allowed(mutate=method == "POST"):
            return
        parts, _ = self.path_parts()
        try:
            if method == "GET":
                return self.get_events(parts)
            with LOCK:
                return self.post_events(parts)
        except BAD_WORKBOOK as error:
            return self.send_json({"error": str(error)}, 422)
        except OSError:
            return self.send_json({"error": "读取或保存事件文件失败，请确认工作目录可用。"}, 503)

    def get_events(self, parts):
        match parts:
            case ["api", "events"]:
                return self.send_json({"token": TOKEN, "events": self.events.list(),
                                       "products": self.workbench.products(), "types": self.workbench.report_types()})
            case ["api", "events", key]:
                return self.send_json(self.events.detail(key))
            case ["api", "events", key, "products", product, "input"]:
                event, row = self.events.member(key, product)
                data = self.events.input_workbook(event, row)
                demo = " - TEST" if event["mode"] == "TEST" else ""
                return self.download(data, XLSX_MIME, f"{product} - {event['period_end']}{demo} - input_data.xlsx")
        return self.send_json({"error": "页面不存在。"}, 404)

    def post_events(self, parts):
        match parts:
            case ["api", "report-types"]:
                return self.send_json(self.workbench.add_report_type(self.payload().get("name")), 201)
            case ["api", "events"]:
                return self.send_json({"id": self.events.create(self.payload())}, 201)
            case ["api", "events", key, ("archive" | "reopen") as action]:
                self.payload()
                self.events.set_archived(key, action == "archive")
                return self.send_json(self.events.detail(key))
            case ["api", "events", key, "products", product, "bind"]:
                self.events.bind(key, product, self.payload().get("version"))
                return self.send_json(self.events.detail(key))
            case ["api", "events", key, ("inspect" | "import") as action]:
                name = self.upload_name(".xlsx")
                content = self.read_data()
                event, row = self.events.identify(key, content)
                result = {"product": row["product_id"]}
                if action == "import":
                    result["message"] = self.events.import_workbook(event, row, name, content)
                return self.send_json(result)
            case ["api", "events", key, "export-word"]:
                content = self.events.export_word(key, self.payload().get("products"))
                demo = " - TEST" if self.events.detail(key)["mode"] == "TEST" else ""
                return self.download(content, "application/zip", f"AFS - {key[:8]}{demo} - Word.zip")
        return self.send_json({"error": "页面不存在。"}, 404)


def serve():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8770)
    parser.add_argument("--data", type=Path, default=products.DATA)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1", args.port), Handler) as server:
        server.workbench = ProductWorkbench(args.data)
        server.events = Events(server.workbench)
        server.shared_settings_file = args.data.parent / "Template Workbench Data" / "shared-drive.json"
        url = f"http://127.0.0.1:{server.server_port}/"
        print(url, flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    serve()
