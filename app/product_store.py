"""Product, template and import history for the local AFS workbench."""

from contextlib import closing, contextmanager
from datetime import datetime, timezone
from hashlib import sha256
from pathlib import Path
import json
import re
import sqlite3
from tempfile import NamedTemporaryFile
from uuid import uuid4
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from openpyxl.utils.exceptions import InvalidFileException

from product_excel import report_period
from template_data import validate_profile
from template_word import scan_template


SCHEMA = """
CREATE TABLE IF NOT EXISTS products (
    id TEXT PRIMARY KEY, name TEXT NOT NULL, group_name TEXT NOT NULL,
    active_template TEXT REFERENCES templates(id)
);
CREATE TABLE IF NOT EXISTS templates (
    id TEXT PRIMARY KEY, product_id TEXT NOT NULL REFERENCES products(id),
    revision INTEGER NOT NULL, filename TEXT NOT NULL, object_hash TEXT NOT NULL,
    profile TEXT NOT NULL, changes TEXT NOT NULL, created_at TEXT NOT NULL,
    confirmed_at TEXT, UNIQUE(product_id, revision)
);
CREATE TABLE IF NOT EXISTS batches (
    id TEXT PRIMARY KEY, report_type TEXT NOT NULL, period_start TEXT NOT NULL,
    period_end TEXT NOT NULL, mode TEXT NOT NULL, targets TEXT NOT NULL,
    created_at TEXT NOT NULL, completed_at TEXT
);
CREATE TABLE IF NOT EXISTS archived_imports (
    id TEXT PRIMARY KEY, product_id TEXT NOT NULL REFERENCES products(id),
    template_id TEXT NOT NULL REFERENCES templates(id),
    batch_id TEXT NOT NULL REFERENCES batches(id), filename TEXT NOT NULL,
    object_hash TEXT NOT NULL, report_type TEXT NOT NULL, period_start TEXT NOT NULL,
    period_end TEXT NOT NULL, mode TEXT NOT NULL, result TEXT NOT NULL, created_at TEXT NOT NULL,
    word_hash TEXT, pdf_hash TEXT,
    UNIQUE(product_id, template_id, report_type, period_start, period_end, mode, object_hash)
);
CREATE INDEX IF NOT EXISTS import_history ON archived_imports(product_id, period_end, created_at);
CREATE TABLE IF NOT EXISTS report_types (
    id TEXT PRIMARY KEY, name TEXT NOT NULL UNIQUE
);
CREATE TABLE IF NOT EXISTS active_templates (
    product_id TEXT NOT NULL REFERENCES products(id),
    report_type TEXT NOT NULL REFERENCES report_types(id),
    template_id TEXT NOT NULL REFERENCES templates(id),
    PRIMARY KEY(product_id, report_type)
);
"""


def encode(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"))


def now():
    return datetime.now(timezone.utc).isoformat(timespec="microseconds")


def found(cursor, message):
    row = cursor.fetchone()
    if row is None:
        raise ValueError(message)
    return dict(row)


BAD_WORKBOOK = (BadZipFile, InvalidFileException, XMLSyntaxError, ValueError, KeyError, TypeError)


class ProductWorkbench:
    def __init__(self, root):
        self.root = Path(root)
        self.objects = self.root / "files"
        self.objects.mkdir(parents=True, exist_ok=True)
        with self.connect() as db:
            db.executescript(SCHEMA)
        with self.connect(write=True) as db:
            if "report_type" not in {row["name"] for row in db.execute("PRAGMA table_info(templates)")}:
                db.execute("ALTER TABLE templates ADD COLUMN report_type TEXT NOT NULL DEFAULT 'ANNUAL'")
            db.executemany("INSERT OR IGNORE INTO report_types VALUES (?,?)",
                           (("ANNUAL", "年报"), ("QUARTERLY", "季报"), ("INTERIM", "中报")))
            db.execute("""INSERT OR IGNORE INTO active_templates(product_id, report_type, template_id)
                          SELECT id, 'ANNUAL', active_template FROM products WHERE active_template IS NOT NULL""")

    def report_types(self):
        with self.connect() as db:
            return [dict(row) for row in db.execute("SELECT id,name FROM report_types ORDER BY rowid")]

    def add_report_type(self, name):
        if not isinstance(name, str) or not 1 <= len(name.strip()) <= 40:
            raise ValueError("请输入 1 至 40 个字符的报告类型名称。")
        with self.connect(write=True) as db:
            if db.execute("SELECT 1 FROM report_types WHERE name=?", (name.strip(),)).fetchone():
                raise ValueError("这个报告类型已经存在。")
            key = "CUSTOM_" + uuid4().hex[:12].upper()
            db.execute("INSERT INTO report_types VALUES (?,?)", (key, name.strip()))
            return {"id": key, "name": name.strip()}

    @contextmanager
    def connect(self, write=False):
        with closing(sqlite3.connect(self.root / "workbench.sqlite3", timeout=20)) as db, db:
            db.row_factory = sqlite3.Row
            db.execute("PRAGMA foreign_keys = ON")
            if write:
                db.execute("BEGIN IMMEDIATE")
            yield db

    def put_file(self, data):
        digest = sha256(data).hexdigest()
        target = self.objects / digest
        if target.is_file():
            return digest
        with NamedTemporaryFile(dir=self.objects, delete=False) as temporary:
            pending = self.objects / temporary.name
            temporary.write(data)
        try:
            if not target.is_file():
                pending.replace(target)
        finally:
            pending.unlink(missing_ok=True)
        return digest

    def file_path(self, digest):
        if not isinstance(digest, str) or not re.fullmatch(r"[a-f0-9]{64}", digest):
            raise FileNotFoundError
        path = self.objects / digest
        if not path.is_file():
            raise FileNotFoundError
        return path

    def add_product(self, product_id, name, group=""):
        if not all(isinstance(value, str) for value in (product_id, name, group)):
            raise ValueError("请填写产品编号和产品名称。")
        product_id, name, group = product_id.strip().upper(), name.strip(), group.strip()
        if not re.fullmatch(r"[A-Z0-9][A-Z0-9_-]{0,39}", product_id):
            raise ValueError("产品编号使用 1 至 40 位英文字母、数字、下划线或短横线。")
        if not name or len(name) > 120 or len(group) > 80:
            raise ValueError("产品名称不能为空，分组和名称请使用简短文字。")
        with self.connect(write=True) as db:
            if db.execute("SELECT 1 FROM products WHERE id = ?", (product_id,)).fetchone():
                raise ValueError("产品编号已存在。")
            db.execute("INSERT INTO products(id,name,group_name) VALUES (?,?,?)", (product_id, name, group))
        return product_id

    def products(self):
        with self.connect() as db:
            products = [dict(row) for row in db.execute("""
                SELECT p.*, t.revision AS active_revision, t.filename AS active_filename
                FROM products p LEFT JOIN templates t ON t.id = p.active_template
                ORDER BY p.group_name, p.name, p.id
            """)]
            versions = {product["id"]: [] for product in products}
            for row in db.execute("""SELECT id,product_id,revision FROM templates
                                   WHERE confirmed_at IS NOT NULL AND report_type='ANNUAL'
                                   ORDER BY revision DESC"""):
                versions[row["product_id"]].append({"id": row["id"], "revision": row["revision"]})
            for product in products:
                product["versions"] = versions[product["id"]]
            return products

    @staticmethod
    def _product(db, product_id):
        return found(db.execute("SELECT * FROM products WHERE id = ?", (product_id,)), "产品不存在。")

    @staticmethod
    def _template(db, product_id, version):
        row = found(db.execute("SELECT * FROM templates WHERE id = ? AND product_id = ?",
                               (version, product_id)), "模板版本不属于该产品。")
        row["profile"] = json.loads(row["profile"])
        row["changes"] = json.loads(row["changes"])
        return row

    def template(self, product_id, version):
        with self.connect() as db:
            return self._template(db, product_id, version)

    def templates(self, product_id):
        with self.connect() as db:
            self._product(db, product_id)
            return [dict(row) for row in db.execute("""
                SELECT t.id, t.revision, t.filename, t.created_at, t.confirmed_at, t.report_type,
                       coalesce(a.template_id = t.id, 0) AS active
                FROM templates t LEFT JOIN active_templates a
                  ON a.product_id=t.product_id AND a.report_type=t.report_type
                WHERE t.product_id = ? ORDER BY t.revision DESC
            """, (product_id,))]

    @staticmethod
    def active_for_type(db, product_id, report_type):
        row = db.execute("SELECT template_id FROM active_templates WHERE product_id=? AND report_type=?",
                         (product_id, report_type)).fetchone()
        return row["template_id"] if row else None

    def template_document(self, product_id, version):
        return self.file_path(self.template(product_id, version)["object_hash"])

    def add_template(self, product_id, filename, data, profile=None, copy_version=None, *, report_type=None):
        # The scan takes a path; shelve the validated bytes in the immutable file archive.
        with NamedTemporaryFile(suffix=".docx", delete=False) as temporary:
            path = Path(temporary.name)
            temporary.write(data)
        try:
            discovered = scan_template(path)
        finally:
            path.unlink(missing_ok=True)
        digest = self.put_file(data)
        with self.connect(write=True) as db:
            self._product(db, product_id)
            parent = self._template(db, product_id, copy_version) if copy_version else None
            report_type = report_type or (parent["report_type"] if parent else "ANNUAL")
            found(db.execute("SELECT id FROM report_types WHERE id=?", (report_type,)), "报告类型不存在。")
            if parent and parent["report_type"] != report_type:
                raise ValueError("复制模板时需保持报告类型。")
            source_version = self.active_for_type(db, product_id, report_type)
            if parent is None and source_version:
                parent = self._template(db, product_id, source_version)
            previous = parent["profile"] if parent else {"fields": {}, "rules": []}
            changes = {
                "added": sorted(set(discovered) - set(previous["fields"])),
                "removed": sorted(set(previous["fields"]) - set(discovered)),
                "retained": sorted(set(previous["fields"]) & set(discovered)),
                "rules_to_review": [],
            }
            if profile is None:
                fields = {
                    key: {**previous["fields"].get(key, {
                        "name": key.replace("_", " ").replace(".", " ").title(),
                        "kind": "number", "required": True, "places": 0, "grouping": True,
                        "parentheses": True,
                    }), **location}
                    for key, location in discovered.items()
                }
                rules = []
                for rule in previous["rules"]:
                    try:
                        validate_profile(fields, [rule])
                    except ValueError:
                        changes["rules_to_review"].append(rule["id"])
                    else:
                        rules.append(rule)
                profile = {"fields": fields, "rules": rules}
            if set(profile["fields"]) != set(discovered):
                raise ValueError("模板占位符与字段配置不一致。")
            validate_profile(profile["fields"], profile["rules"])
            revision = db.execute("SELECT coalesce(max(revision), 0) + 1 FROM templates WHERE product_id = ?",
                                  (product_id,)).fetchone()[0]
            version = uuid4().hex
            db.execute("""INSERT INTO templates
                (id,product_id,revision,filename,object_hash,profile,changes,created_at,report_type)
                VALUES (?,?,?,?,?,?,?,?,?)""",
                (version, product_id, revision, filename, digest, encode(profile), encode(changes), now(), report_type))
            return self._template(db, product_id, version)

    def configure_template(self, product_id, version, changes, rules):
        with self.connect(write=True) as db:
            template = self._template(db, product_id, version)
            if template["confirmed_at"]:
                raise ValueError("已确认的模板版本只读，请另存一版再修改。")
            profile = template["profile"]
            fields = profile["fields"]
            allowed = {"name", "kind", "required", "places", "grouping", "parentheses", "zero_dash", "period"}
            if not isinstance(changes, dict) or not isinstance(rules, list) or any(not isinstance(rule, dict) for rule in rules):
                raise ValueError("请提供字段设置和规则列表。")
            for key, change in changes.items():
                if key not in fields or not isinstance(change, dict) or not set(change) <= allowed:
                    raise ValueError("字段设置与模板不匹配。")
                fields[key].update(change)
            validate_profile(fields, rules)
            profile["rules"] = rules
            db.execute("UPDATE templates SET profile = ? WHERE id = ?", (encode(profile), version))

    def confirm_template(self, product_id, version):
        with self.connect(write=True) as db:
            template = self._template(db, product_id, version)
            validate_profile(template["profile"]["fields"], template["profile"]["rules"])
            db.execute("UPDATE templates SET confirmed_at = coalesce(confirmed_at, ?) WHERE id = ?", (now(), version))
            db.execute("""INSERT INTO active_templates VALUES (?,?,?) ON CONFLICT(product_id,report_type)
                          DO UPDATE SET template_id=excluded.template_id""",
                       (product_id, template["report_type"], version))
            if template["report_type"] == "ANNUAL":
                db.execute("UPDATE products SET active_template = ? WHERE id = ?", (version, product_id))

    def history(self, product_id=None, period=None):
        clause, values = [], []
        with self.connect() as db:
            if product_id is not None:
                self._product(db, product_id)
                clause.append("a.product_id=?")
                values.append(product_id)
            if period is not None:
                period = report_period(period)
                for key, value in period.items():
                    clause.append(f"a.{key}=?")
                    values.append(value)
            sql = """
                SELECT a.id,a.product_id,a.template_id,a.batch_id,a.filename,a.report_type,a.period_start,
                       a.period_end,a.mode,a.created_at,t.revision,
                       a.word_hash IS NOT NULL AS has_word,a.pdf_hash IS NOT NULL AS has_pdf,
                       json_extract(a.result,'$.provided') AS provided,json_extract(a.result,'$.expected') AS expected,
                       json_extract(a.result,'$.blocking') AS blocking,json_extract(a.result,'$.warnings') AS warnings
                FROM archived_imports a JOIN templates t ON t.id=a.template_id
            """
            where = " WHERE " + " AND ".join(clause) if clause else ""
            return [dict(row) for row in db.execute(sql + where + " ORDER BY a.period_end DESC,a.created_at DESC", values)]

    def archived_import(self, import_id):
        with self.connect() as db:
            row = found(db.execute("SELECT * FROM archived_imports WHERE id=?", (import_id,)), "导入档案不存在。")
            row["result"] = json.loads(row["result"])
            row["template"] = self._template(db, row["product_id"], row["template_id"])
            return row
