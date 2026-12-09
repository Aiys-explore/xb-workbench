"""Resolve selected past-period fields against confirmed sources for a report snapshot."""

from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from hashlib import sha256
import json
import re
from uuid import uuid4

from product_store import encode, now
from template_data import _format, _rule_result


HISTORY_SCHEMA = """
CREATE TABLE IF NOT EXISTS history_bindings (
    template_id TEXT NOT NULL REFERENCES templates(id), field_id TEXT NOT NULL,
    source_field TEXT NOT NULL, date_role TEXT NOT NULL, currency TEXT NOT NULL, unit TEXT NOT NULL,
    comparison_places INTEGER NOT NULL, tolerance TEXT NOT NULL,
    PRIMARY KEY(template_id, field_id)
);
CREATE TABLE IF NOT EXISTS history_candidates (
    id TEXT PRIMARY KEY, product_id TEXT NOT NULL REFERENCES products(id), mode TEXT NOT NULL,
    source_field TEXT NOT NULL, fact_date TEXT NOT NULL, currency TEXT NOT NULL, unit TEXT NOT NULL,
    amount TEXT NOT NULL, source TEXT NOT NULL, confirmed_at TEXT
);
CREATE TABLE IF NOT EXISTS history_choices (
    id INTEGER PRIMARY KEY, import_id TEXT NOT NULL REFERENCES archived_imports(id), field_id TEXT NOT NULL,
    fingerprint TEXT NOT NULL, source TEXT NOT NULL, reason TEXT NOT NULL, created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS unchecked_acceptances (
    id INTEGER PRIMARY KEY, import_id TEXT NOT NULL REFERENCES archived_imports(id), rule TEXT NOT NULL,
    fingerprint TEXT NOT NULL, reason TEXT NOT NULL, created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS history_cases (
    id INTEGER PRIMARY KEY, import_id TEXT UNIQUE NOT NULL REFERENCES archived_imports(id),
    title TEXT NOT NULL, omit_history INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS history_source_reviews (
    template_id TEXT PRIMARY KEY REFERENCES templates(id),
    period_start TEXT NOT NULL, period_end TEXT NOT NULL, entries TEXT NOT NULL
);
"""


def decimal(value):
    try:
        result = Decimal(str(value))
    except InvalidOperation as error:
        raise ValueError("请输入有效数值。") from error
    if not result.is_finite():
        raise ValueError("请输入有限数值。")
    return result


def historical_date(period, role):
    start = date.fromisoformat(period["period_start"])
    end = date.fromisoformat(period["period_end"])
    if role == "OPENING":
        return (start - timedelta(days=1)).isoformat()
    original = start - timedelta(days=1) if role == "PRIOR_OPENING" else end
    try:
        return original.replace(year=original.year - 1).isoformat()
    except ValueError:
        return original.replace(year=original.year - 1, day=28).isoformat()


def digest(value):
    return sha256(encode(value).encode("utf-8")).hexdigest()


def referenced(rule, fields):
    expression = " ".join(str(rule.get(key) or "") for key in ("when", "left", "right", "target"))
    return set(re.findall(r"[A-Z][A-Z0-9_]*(?:\.[A-Z0-9_]+)*", expression)) & set(fields)


class HistoryReview:
    def __init__(self, store):
        self.store = store
        with store.connect() as db:
            db.executescript(HISTORY_SCHEMA)

    def bind(self, template_id, field_id, source_field, role, currency, unit, comparison_places, tolerance):
        if role not in {"OPENING", "PRIOR_END", "PRIOR_OPENING"} or not 0 <= comparison_places <= 10:
            raise ValueError("历史字段的期间角色或比对精度无效。")
        if decimal(tolerance) < 0:
            raise ValueError("容差不能为负数。")
        with self.store.connect(write=True) as db:
            db.execute("INSERT INTO history_bindings VALUES (?,?,?,?,?,?,?,?)",
                       (template_id, field_id, source_field, role, currency, unit, comparison_places, str(tolerance)))

    def add_candidate(self, product, field, fact_date, currency, unit, value, source, mode="TEST"):
        candidate = uuid4().hex
        with self.store.connect(write=True) as db:
            db.execute("""INSERT INTO history_candidates
                          (id,product_id,mode,source_field,fact_date,currency,unit,amount,source)
                          VALUES (?,?,?,?,?,?,?,?,?)""",
                       (candidate, product, mode, field, date.fromisoformat(fact_date).isoformat(),
                        currency, unit, str(decimal(value)), source))
        return candidate

    def confirm_candidate(self, candidate):
        with self.store.connect(write=True) as db:
            if db.execute("UPDATE history_candidates SET confirmed_at=? WHERE id=? AND mode='TEST'",
                          (now(), candidate)).rowcount != 1:
                raise ValueError("未找到 TEST 来源。")

    def candidates(self, product):
        with self.store.connect() as db:
            return [dict(row) for row in db.execute(
                """SELECT c.*, EXISTS(SELECT 1 FROM history_bindings b JOIN templates t
                       ON t.id=b.template_id WHERE t.product_id=c.product_id
                       AND b.source_field=c.source_field AND b.date_role='REVIEWED') AS reviewed
                   FROM history_candidates c WHERE c.product_id=? AND c.mode='TEST'
                   ORDER BY c.fact_date DESC,c.source_field,c.source""", (product,))]

    def available(self, archive):
        if archive["mode"] != "TEST" or archive["report_type"] != "ANNUAL":
            return False
        with self.store.connect() as db:
            scope = self._source_review(db, archive["template_id"])
            if scope and not self._matches_scope(scope, archive):
                return False
            return bool(db.execute("SELECT 1 FROM history_bindings WHERE template_id=? LIMIT 1",
                                   (archive["template_id"],)).fetchone())

    @staticmethod
    def _source_review(db, template_id):
        return db.execute("SELECT * FROM history_source_reviews WHERE template_id=?", (template_id,)).fetchone()

    @staticmethod
    def _matches_scope(scope, archive):
        return all(scope[key] == archive[key] for key in ("period_start", "period_end"))

    def add_case(self, import_id, title, omit_history=False):
        with self.store.connect(write=True) as db:
            db.execute("INSERT INTO history_cases(import_id,title,omit_history) VALUES (?,?,?)",
                       (import_id, title, int(omit_history)))

    def cases(self):
        with self.store.connect() as db:
            return [dict(row) for row in db.execute("""
                SELECT history_cases.import_id, history_cases.title
                FROM history_cases JOIN archived_imports ON archived_imports.id=history_cases.import_id
                LEFT JOIN history_source_reviews ON history_source_reviews.template_id=archived_imports.template_id
                ORDER BY history_source_reviews.template_id IS NULL, history_cases.id
            """)]

    @staticmethod
    def _resolve(binding, archive, history, choice, fact_date, source_review=None):
        key = binding["field_id"]
        report = archive["result"]
        original = report["typed_values"].get(key)
        past = history["amount"] if history else None
        metadata = report["details"].get(key, {})
        row = {
            "field": key, "fact_date": fact_date, "history": past, "history_source": history["source"] if history else None,
            "excel": original, "excel_source": report["evidence"].get(key) or archive["filename"],
            "used": None, "source": None, "difference": None, "state": "MISSING",
            "currency": binding["currency"], "unit": binding["unit"], "tolerance": binding["tolerance"],
            "comparison_places": binding["comparison_places"],
            "required": archive["template"]["profile"]["fields"][key]["required"],
        }
        row["fingerprint"] = digest([original, history["id"] if history else None, past, binding])
        expected_metadata = {
            "period_end": fact_date, "currency": binding["currency"], "unit": binding["unit"],
        }
        if source_review:
            row.update(fact_period=source_review["period"], field_name=source_review["name"],
                       review_status=source_review["status"], trace=source_review.get("trace"),
                       unit_label=source_review["unit"])
            expected_metadata["period_start"] = source_review["period"][:10]
        if report["field_states"].get(key) == "invalid" or any(
            metadata.get(column) and metadata[column] != expected
            for column, expected in expected_metadata.items()
        ):
            row["state"] = "INVALID"
            return row
        if past is not None and original is not None:
            precision = Decimal(1).scaleb(-binding["comparison_places"])
            past_value = decimal(past).quantize(precision, rounding=ROUND_HALF_UP)
            new_value = decimal(original).quantize(precision, rounding=ROUND_HALF_UP)
            row["difference"] = str(new_value - past_value)
            if abs(new_value - past_value) > decimal(binding["tolerance"]):
                if choice and choice["fingerprint"] == row["fingerprint"]:
                    source = choice["source"]
                    row.update(state="SELECTED", source=source, used=past if source == "history" else original,
                               reason=choice["reason"])
                else:
                    row["state"] = "CONFLICT"
                return row
            row.update(state="AGREE", source="history", used=past)
        elif past is not None:
            row.update(state="HISTORY", source="history", used=past)
        elif original is not None:
            row.update(state="EXCEL", source="excel", used=original)
        return row

    def evaluate(self, import_id):
        archive = self.store.archived_import(import_id)
        if archive["mode"] != "TEST":
            raise ValueError("往期取数验收只处理 TEST 草稿。")
        profile = archive["template"]["profile"]
        report = archive["result"]
        with self.store.connect() as db:
            scope = self._source_review(db, archive["template_id"])
            if scope and not self._matches_scope(scope, archive):
                raise ValueError("这套往期来源仅适用于已核对的报告期。")
            source_entries = json.loads(scope["entries"]) if scope else {}
            bindings = [dict(row) for row in db.execute(
                "SELECT * FROM history_bindings WHERE template_id=? ORDER BY rowid", (archive["template_id"],))]
            if not bindings or archive["report_type"] != "ANNUAL":
                raise ValueError("此 TEST 模板和报告类型还没有配置往期取数。")
            case = db.execute("SELECT * FROM history_cases WHERE import_id=?", (import_id,)).fetchone()
            fields = []
            for binding in bindings:
                source_review = source_entries.get(binding["field_id"])
                target = (source_review["period"][-10:] if binding["date_role"] == "REVIEWED"
                          else historical_date(archive, binding["date_role"]))
                current = None if case and case["omit_history"] else db.execute(
                    """SELECT * FROM history_candidates WHERE product_id=? AND mode=? AND source_field=?
                       AND fact_date=? AND currency=? AND unit=? AND confirmed_at IS NOT NULL
                       ORDER BY confirmed_at DESC,id DESC LIMIT 1""",
                    (archive["product_id"], archive["mode"], binding["source_field"], target,
                     binding["currency"], binding["unit"])).fetchone()
                choice = db.execute("""SELECT * FROM history_choices WHERE import_id=? AND field_id=?
                                     ORDER BY id DESC LIMIT 1""", (import_id, binding["field_id"])).fetchone()
                if binding["field_id"] not in profile["fields"]:
                    raise ValueError("历史绑定引用了未知字段。")
                fields.append(self._resolve(binding, archive, current, choice, target, source_review))
            acknowledgements = [dict(row) for row in db.execute(
                "SELECT * FROM unchecked_acceptances WHERE import_id=? ORDER BY id", (import_id,))]

        field_index = {item["field"]: item for item in fields}
        effective = {}
        for key, value in report["typed_values"].items():
            kind = profile["fields"][key]["kind"]
            effective[key] = decimal(value) if kind in ("number", "percentage") else date.fromisoformat(value) if kind == "date" else value
        for field in fields:
            if field["used"] is None:
                effective.pop(field["field"], None)
            else:
                effective[field["field"]] = decimal(field["used"])
        conflicts = {item["field"] for item in fields if item["state"] in ("CONFLICT", "INVALID")}
        missing_optional = {item["field"] for item in fields if item["state"] == "MISSING" and not item["required"]}
        missing_required = {item["field"] for item in fields if item["state"] == "MISSING" and item["required"]}
        problems = []
        for item in report["integrity"]:
            mapped = field_index.get(item["field"])
            if mapped and item["detail"].startswith("必填字段为空"):
                continue
            problems.append(item)
        for key in sorted(conflicts | missing_required):
            item = field_index[key]
            detail = {"CONFLICT":"新旧数据超出容差，等待选值。","INVALID":"数据类型、期间、币种或单位有误。",
                      "MISSING":"历史及本次 Excel 都缺少必填值。"}[item["state"]]
            problems.append({"field": key, "state": "BLOCK", "detail": detail})
        outcomes = []
        fingerprint = digest([import_id, [(item["field"], item["fingerprint"], item["state"], item["used"]) for item in fields]])
        accepted = {item["rule"]: item["reason"] for item in acknowledgements if item["fingerprint"] == fingerprint}
        for rule in profile["rules"]:
            result = _rule_result(rule, profile["fields"], effective)
            if result["state"] not in ("PASS", "SKIP"):
                refs = referenced(rule, profile["fields"])
                unavailable = refs - set(effective)
                if refs & conflicts:
                    result.update(state="PENDING", detail="等待相关字段选值或修正。")
                elif unavailable and unavailable <= missing_optional and not (
                    rule["kind"] == "required" and rule.get("target") in unavailable
                ):
                    result.update(state="UNCHECKED", detail="缺少非必填数据，暂不能完成 Check。",
                                  reason=accepted.get(rule["id"]))
            outcomes.append(result)
        blocking = sum(item["state"] == "BLOCK" for item in problems + outcomes)
        unreviewed = sum(item["state"] == "UNCHECKED" and not item.get("reason") for item in outcomes)
        return {
            "id": archive["id"], "product": archive["product_id"], "filename": archive["filename"],
            "period_end": archive["period_end"], "fields": fields, "problems": problems, "checks": outcomes,
            "excluded": [entry for key, entry in source_entries.items() if key not in field_index],
            "blocking": blocking, "unreviewed": unreviewed, "ready": not blocking and not unreviewed,
            "fingerprint": fingerprint,
            "values": {key: _format(effective[key], field) if key in effective else ""
                       for key, field in profile["fields"].items()},
        }

    def choose(self, import_id, field, source, reason="手动选择本次草稿来源"):
        review = self.evaluate(import_id)
        item = next((row for row in review["fields"] if row["field"] == field), None)
        if not item or item["state"] not in ("CONFLICT", "SELECTED") or source not in ("history", "excel"):
            raise ValueError("当前字段没有可选择的冲突来源。")
        reason = self._reason(reason)
        with self.store.connect(write=True) as db:
            db.execute("""INSERT INTO history_choices(import_id,field_id,fingerprint,source,reason,created_at)
                          VALUES (?,?,?,?,?,?)""", (import_id, field, item["fingerprint"], source, reason, now()))

    def acknowledge(self, import_id, rule, reason):
        review = self.evaluate(import_id)
        if not any(item["rule"] == rule and item["state"] == "UNCHECKED" for item in review["checks"]):
            raise ValueError("当前规则无需人工确认。")
        reason = self._reason(reason)
        with self.store.connect(write=True) as db:
            db.execute("""INSERT INTO unchecked_acceptances(import_id,rule,fingerprint,reason,created_at)
                          VALUES (?,?,?,?,?)""", (import_id, rule, review["fingerprint"], reason, now()))

    def stage_excel_candidate(self, import_id, target):
        review = self.evaluate(import_id)
        item = next((row for row in review["fields"] if row["field"] == target and row["state"] == "EXCEL"), None)
        if item is None:
            raise ValueError("当前字段没有可登记的 Excel 候选值。")
        archive = self.store.archived_import(import_id)
        source = "本次 Excel · " + archive["filename"] + " · " + target + " · " + item["excel_source"] + " · " + import_id[:8]
        with self.store.connect(write=True) as db:
            binding = db.execute("SELECT * FROM history_bindings WHERE template_id=? AND field_id=?",
                                 (archive["template_id"], target)).fetchone()
            if not db.execute("SELECT 1 FROM history_candidates WHERE product_id=? AND mode='TEST' AND source=?",
                              (archive["product_id"], source)).fetchone():
                db.execute("""INSERT INTO history_candidates
                              (id,product_id,mode,source_field,fact_date,currency,unit,amount,source)
                              VALUES (?,?,'TEST',?,?,?,?,?,?)""",
                           (uuid4().hex, archive["product_id"], binding["source_field"], item["fact_date"],
                            item["currency"], item["unit"], item["excel"], source))
        return self.candidates(archive["product_id"])

    @staticmethod
    def _reason(reason):
        if not isinstance(reason, str) or not reason.strip() or len(reason.strip()) > 1000:
            raise ValueError("请填写 1 至 1000 字的处理原因。")
        return reason.strip()
