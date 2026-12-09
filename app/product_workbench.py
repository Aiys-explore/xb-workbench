"""Browser entry point for the local multi-product AFS workbench."""

import json
from pathlib import Path
import re
from urllib.parse import parse_qs, quote, unquote, urlsplit
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError

from app import DOCX_MIME, XLSX_MIME, TOKEN, Handler as LocalHandler
from product_excel import audit_workbook


ROOT = Path(__file__).resolve().parent
DATA = ROOT / "Product Workbench Data"
ASSETS = {
    "/": ("products.html", "text/html; charset=utf-8"),
    "/products": ("products.html", "text/html; charset=utf-8"),
    "/style.css": ("style.css", "text/css; charset=utf-8"),
    "/template-style.css": ("template-style.css", "text/css; charset=utf-8"),
    "/products.css": ("products.css", "text/css; charset=utf-8"),
    "/products.js": ("products.js", "text/javascript; charset=utf-8"),
}


class Handler(LocalHandler):
    @property
    def workbench(self):
        return self.server.workbench

    def download(self, data, mime, name):
        return self.send_bytes(data, mime, headers={"Content-Disposition":
            "attachment; filename*=UTF-8''" + quote(name, safe="")})

    def path_parts(self):
        url = urlsplit(self.path)
        return [unquote(item) for item in url.path.split("/") if item], url

    def payload(self):
        data = json.loads(self.read_data())
        if not isinstance(data, dict):
            raise ValueError("请求格式有误。")
        return data

    def upload_name(self, extension):
        name = unquote(self.headers.get("X-Filename", ""))
        name = re.split(r"[/\\]", name)[-1].strip()
        if len(name) > 220 or not name.lower().endswith(extension) or any(ord(char) < 32 for char in name):
            raise ValueError(f"请选择 {extension} 格式的文件。")
        return name

    def do_GET(self):
        if not self.request_allowed():
            return
        parts, url = self.path_parts()
        try:
            if url.path in ASSETS:
                name, mime = ASSETS[url.path]
                return self.send_file(ROOT / name, mime)
            return self.get_api(parts)
        except FileNotFoundError:
            return self.send_json({"error": "档案文件未找到。"}, 404)
        except ValueError as error:
            return self.send_json({"error": str(error)}, 422)

    def get_api(self, parts):
        store = self.workbench
        match parts:
            case ["api", "products"]:
                return self.send_json({"token": TOKEN, "products": store.products(),
                                       "report_types": store.report_types()})
            case ["api", "products", product]:
                return self.send_json({"templates": store.templates(product), "history": store.history(product)})
            case ["api", "products", product, "templates", version]:
                return self.send_json(store.template(product, version))
            case ["api", "products", product, "templates", version, "word"]:
                template = store.template(product, version)
                return self.download(store.file_path(template["object_hash"]).read_bytes(), DOCX_MIME, template["filename"])
            case ["api", "products", product, "templates", version, "audit"]:
                return self.download(audit_workbook(store.template(product, version)), XLSX_MIME,
                                     f"{product} - {version[:8]} - Fields and Check Rules.xlsx")
            case ["api", "imports", import_id]:
                archive = store.archived_import(import_id)
                return self.send_json({**archive, "template": {"revision": archive["template"]["revision"]}})
            case ["api", "imports", import_id, kind] if kind in ("audit", "excel", "word", "pdf"):
                archive = store.archived_import(import_id)
                prefix = f"{archive['product_id']} - {archive['period_end']} - {archive['mode']}"
                if kind == "audit":
                    return self.download(audit_workbook(archive["template"], archive["result"]), XLSX_MIME,
                                         f"{prefix} - Check and Values.xlsx")
                key, mime, name = {
                    "excel": ("object_hash", XLSX_MIME, archive["filename"]),
                    "word": ("word_hash", DOCX_MIME, prefix + " - Archived Report.docx"),
                    "pdf": ("pdf_hash", "application/pdf", prefix + " - Archived Report.pdf"),
                }[kind]
                return self.download(store.file_path(archive[key]).read_bytes(), mime, name)
            case _:
                return self.send_json({"error": "页面不存在。"}, 404)

    def do_POST(self):
        if not self.request_allowed(mutate=True):
            return
        parts, _ = self.path_parts()
        try:
            return self.post_api(parts)
        except (ValueError, KeyError, TypeError, BadZipFile, XMLSyntaxError) as error:
            return self.send_json({"error": str(error)}, 422)
        except OSError:
            return self.send_json({"error": "写入工作台失败，请确认本地目录可用。"}, 503)

    def post_api(self, parts):
        store = self.workbench
        match parts:
            case ["api", "products"]:
                values = self.payload()
                product = store.add_product(values.get("id"), values.get("name"), values.get("group_name", ""))
                return self.send_json({"id": product}, 201)
            case ["api", "products", product, "templates"]:
                name = self.upload_name(".docx")
                kind = parse_qs(urlsplit(self.path).query).get("report_type", [None])[0]
                return self.send_json(store.add_template(product, name, self.read_data(), report_type=kind), 201)
            case ["api", "products", product, "templates", version, "clone"]:
                previous = store.template(product, version)
                content = store.file_path(previous["object_hash"]).read_bytes()
                return self.send_json(store.add_template(product, previous["filename"], content,
                                                        previous["profile"], version), 201)
            case ["api", "products", product, "templates", version, "profile"]:
                values = self.payload()
                store.configure_template(product, version, values.get("fields", {}), values["rules"])
                return self.send_json(store.template(product, version))
            case ["api", "products", product, "templates", version, "confirm"]:
                store.confirm_template(product, version)
                return self.send_json(store.template(product, version))
            case _:
                return self.send_json({"error": "页面不存在。"}, 404)
