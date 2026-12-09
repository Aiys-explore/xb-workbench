"""Persist reporting events and connect each event product to the report editor."""

from hashlib import sha256
from io import BytesIO
from tempfile import NamedTemporaryFile
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZipFile
from pathlib import Path

from product_excel import blank_workbook, report_period, workbook_identity
from product_store import found, now
import template_web as reporting


SCHEMA = """
CREATE TABLE IF NOT EXISTS report_events (
    id TEXT PRIMARY KEY, name TEXT NOT NULL,
    report_type TEXT NOT NULL REFERENCES report_types(id),
    period_start TEXT NOT NULL, period_end TEXT NOT NULL,
    created_at TEXT NOT NULL, archived_at TEXT,
    mode TEXT NOT NULL DEFAULT 'LIVE' CHECK(mode IN ('LIVE','TEST'))
);
CREATE TABLE IF NOT EXISTS event_products (
    event_id TEXT NOT NULL REFERENCES report_events(id),
    product_id TEXT NOT NULL REFERENCES products(id),
    template_id TEXT REFERENCES templates(id),
    PRIMARY KEY(event_id, product_id)
);
"""


class Events:
    def __init__(self, store):
        self.store = store
        with store.connect() as db:
            db.executescript(SCHEMA)
        with store.connect(write=True) as db:
            if "mode" not in {column["name"] for column in db.execute("PRAGMA table_info(report_events)")}:
                db.execute("ALTER TABLE report_events ADD COLUMN mode TEXT NOT NULL DEFAULT 'LIVE' "
                           "CHECK(mode IN ('LIVE','TEST'))")

    @staticmethod
    def _event(db, event_id):
        return found(db.execute("""SELECT e.*, t.name AS type_name FROM report_events e
                                    JOIN report_types t ON t.id=e.report_type WHERE e.id=?""", (event_id,)),
                     "事件不存在。")

    @staticmethod
    def _active(event):
        if event["archived_at"]:
            raise ValueError("事件已归档。请重新打开后再处理。")

    def create(self, values, *, mode="LIVE"):
        name = values.get("name")
        members = values.get("products")
        if not isinstance(name, str) or not 1 <= len(name.strip()) <= 120:
            raise ValueError("请输入 1 至 120 个字符的事件名称。")
        if not isinstance(members, list) or not members or not all(isinstance(p, str) for p in members):
            raise ValueError("至少选择一只产品。")
        period = report_period({**values, "mode": mode}, custom=True)
        key = uuid4().hex
        kind = period["report_type"]
        with self.store.connect(write=True) as db:
            found(db.execute("SELECT id FROM report_types WHERE id=?", (kind,)), "报告类型不存在。")
            db.execute("""INSERT INTO report_events(id,name,report_type,period_start,period_end,created_at,mode)
                          VALUES (?,?,?,?,?,?,?)""",
                       (key, name.strip(), kind, period["period_start"], period["period_end"], now(), mode))
            for product in dict.fromkeys(members):
                self.store._product(db, product)
                template = self.store.active_for_type(db, product, kind)
                db.execute("INSERT INTO event_products VALUES (?,?,?)", (key, product, template))
        return key

    def list(self):
        with self.store.connect() as db:
            return [dict(row) for row in db.execute("""
                SELECT e.*, t.name AS type_name,
                  (SELECT count(*) FROM event_products p WHERE p.event_id=e.id) AS product_count
                FROM report_events e JOIN report_types t ON t.id=e.report_type
                ORDER BY e.period_end DESC,e.created_at DESC""")]

    def set_archived(self, key, archive):
        with self.store.connect(write=True) as db:
            self._event(db, key)
            db.execute("UPDATE report_events SET archived_at=? WHERE id=?", (now() if archive else None, key))

    def bind(self, event_id, product, version):
        with self.store.connect(write=True) as db:
            event = self._event(db, event_id)
            self._active(event)
            row = self._member(db, event_id, product)
            if row["template_id"]:
                raise ValueError("此产品已锁定模板版本。")
            active = self.store.active_for_type(db, product, event["report_type"])
            if not active or active != version:
                raise ValueError("产品的启用模板已变化或尚未配置，请刷新后确认。")
            db.execute("UPDATE event_products SET template_id=? WHERE event_id=? AND product_id=?",
                       (active, event_id, product))

    @staticmethod
    def _member(db, event_id, product):
        return found(db.execute("""
            SELECT p.product_id,p.template_id,f.name AS product_name,t.revision,t.filename
            FROM event_products p JOIN products f ON f.id=p.product_id
            LEFT JOIN templates t ON t.id=p.template_id
            WHERE p.event_id=? AND p.product_id=?""", (event_id, product)), "产品不在此事件中。")

    def member(self, event_id, product):
        with self.store.connect() as db:
            return self._event(db, event_id), self._member(db, event_id, product)

    def directory(self, event, row):
        key = sha256((event["id"] + ":" + row["product_id"]).encode()).hexdigest()[:24]
        return self.store.root / "events" / key

    def detail(self, event_id):
        with self.store.connect() as db:
            event = self._event(db, event_id)
            members = [self._member(db, event_id, r["product_id"]) for r in db.execute("""
                SELECT product_id FROM event_products WHERE event_id=? ORDER BY rowid""", (event_id,))]
            for row in members:
                active = self.store.active_for_type(db, row["product_id"], event["report_type"])
                if not row["template_id"] and active:
                    template = self.store._template(db, row["product_id"], active)
                    row["available_template"] = {"id": active, "revision": template["revision"],
                                                 "filename": template["filename"]}
        return {**event, "members": [{**row, **self.progress(event, row)} for row in members]}

    def progress(self, event, row):
        if not row["template_id"]:
            return {"status": "TEMPLATE", "message": "待配置模板", "ready": False}
        with reporting.report_directory(self.directory(event, row)):
            current = reporting.state()
            run_id = current.get("run")
            if not run_id:
                return {"status": "INPUT", "message": "待导入 Excel", "ready": False}
            root = reporting.run_dir(run_id)
            run = reporting.read_json(root / "run.json")
            active = reporting.read_json(root / "draft" / "active.json", {})
            version = active.get("id") or run_id
            result = {"filename": run["name"], "pending": bool(active.get("pending")), "ready": False}
            if active:
                check = reporting.read_json(root / "draft" / (version + ".json"))["check"]
                if not check:
                    return {**result, "status": "CHECK", "message": "修改已保存，待重跑 Check"}
                total = check["blocking"]
                if check["unchecked"] and not check["acceptance"] and not total:
                    return {**result, "status": "CHECK", "message": "有未校验项待确认"}
            else:
                total = run["blocking"]
            if total:
                return {**result, "status": "BLOCK", "message": f"{total} 项 Check 拦截"}
            exports = reporting.read_json(reporting.report_data() / "exports.json", {})
            formats = [kind.upper() for kind in ("word", "pdf") if exports.get(kind, {}).get("version") == version]
            return {**result, "status": "EXPORTED" if formats else "READY", "ready": True,
                    "message": "已导出 " + " / ".join(formats) if formats else "可导出"}

    def manifest(self, event, row):
        if not row["template_id"]:
            raise ValueError("请先为此产品锁定模板版本。")
        version = self.store.template(row["product_id"], row["template_id"])
        key = sha256(("event-template:" + event["id"] + ":" + version["id"]).encode()).hexdigest()
        return {"id": key, "name": version["filename"], "profile": version["profile"],
                "product_id": row["product_id"], "product_revision": version["revision"],
                "workbook_version": version["id"]}, version

    def identity(self, event, row):
        if not row["template_id"]:
            raise ValueError("请先为此产品锁定模板版本。")
        return {**{name: event[name] for name in ("report_type", "period_start", "period_end")},
                "mode": event["mode"], "product_id": row["product_id"], "template_id": row["template_id"],
                "event_id": event["id"]}

    def input_workbook(self, event, row):
        _, version = self.manifest(event, row)
        return blank_workbook(version, self.identity(event, row))

    def identify(self, event_id, content):
        with NamedTemporaryFile(suffix=".xlsx", delete=False) as temp:
            temp.write(content)
            path = Path(temp.name)
        try:
            identity = workbook_identity(path, event=True)
        finally:
            path.unlink(missing_ok=True)
        if identity["event_id"] != event_id:
            raise ValueError("这份 Excel 来自其他事件，请使用本事件下载的空表。")
        event, row = self.member(event_id, identity["product_id"])
        self._active(event)
        if identity["mode"] != event["mode"]:
            raise ValueError("Excel 的正式或 TEST 模式与事件不一致。")
        if identity != self.identity(event, row):
            raise ValueError("Excel 的产品、报告类型、报告期或模板版本不匹配。")
        return event, row

    def import_workbook(self, event, row, name, content):
        manifest, source = self.manifest(event, row)
        with reporting.report_directory(self.directory(event, row)):
            folder = reporting.version_dir(manifest["id"])
            if not (folder / "template.json").is_file():
                folder.mkdir(parents=True, exist_ok=True)
                (folder / "template.docx").write_bytes(self.store.file_path(source["object_hash"]).read_bytes())
                reporting.write_json(folder / "template.json", manifest)
            current = reporting.state()
            previous = current.get("run")
            current_run = reporting.run_dir(previous) if previous else None
            if current_run and (current_run / "input.xlsx").read_bytes() == content:
                return "同一 Excel 已导入。"
            active = reporting.read_json(current_run / "draft" / "active.json", {}) if current_run else {}
            if active.get("pending"):
                pending = reporting.run_dir(active["pending"]["id"]) / "input.xlsx"
                if pending.read_bytes() == content:
                    return "同一 Excel 已暂存。"
            record = reporting.make_run(content, name, manifest)
            if active:
                _, saved_manifest, saved_run = reporting.checked_run(previous)
                reporting.draft_store(saved_manifest, saved_run).stage(record)
                return "新 Excel 已暂存，请在报告中按章更新或开始新稿。"
            reporting.save_state({"template": manifest["id"], "run": record["id"]})
            return f"已导入 {record['provided']} / {record['expected']} 个字段。"

    def export_word(self, event_id, selected):
        if not isinstance(selected, list) or not selected or not all(isinstance(p, str) for p in selected):
            raise ValueError("请勾选要导出的产品。")
        event = self.detail(event_id)
        self._active(event)
        members = {row["product_id"]: row for row in event["members"]}
        if set(selected) - members.keys():
            raise ValueError("选择中包含不属于此事件的产品。")
        output, completed, skipped = BytesIO(), [], []
        with ZipFile(output, "w", ZIP_DEFLATED) as archive:
            for key in dict.fromkeys(selected):
                row = members[key]
                if not row["ready"]:
                    skipped.append(key + "  " + row["message"])
                    continue
                with reporting.report_directory(self.directory(event, row)):
                    run_id = reporting.state()["run"]
                    folder, manifest, record = reporting.checked_run(run_id)
                    store = reporting.draft_store(manifest, record)
                    revision = store.state["id"] if store.state else run_id
                    path = (store.checked_file(store.export(revision)) if store.state else
                            reporting.candidate_file(reporting.prepare_candidate(folder, record)))
                    demo = " - TEST" if event["mode"] == "TEST" else ""
                    archive.writestr(f"{key} - {event['period_end']}{demo}.docx", path.read_bytes())
                    completed.append((row, revision))
            if skipped:
                archive.writestr("未导出.txt", "\n".join(skipped))
        if not completed:
            raise ValueError("所选产品均暂不可导出，请查看事件进度。")
        for row, revision in completed:
            with reporting.report_directory(self.directory(event, row)):
                note_export("word", revision)
        return output.getvalue()


def note_export(kind, version):
    path = reporting.report_data() / "exports.json"
    exports = reporting.read_json(path, {})
    exports[kind] = {"version": version, "time": now()}
    reporting.write_json(path, exports)
