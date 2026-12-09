"""Local Word-first AFS workbench, with report snapshots isolated from legacy runs."""
from contextlib import contextmanager
from contextvars import ContextVar
from datetime import datetime
from hashlib import sha256
from http import HTTPStatus
import json
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from urllib.parse import parse_qs, unquote, urlsplit
from uuid import uuid4

from app import Handler as LocalHandler, TOKEN, LOCK, DOCX_MIME, MAX_INPUT, word_pdf
from report_draft import ReportDraft, reason_text, shared_root
from report_preview import report_view
from template_data import validate_input
from template_word import fill_template

ROOT=Path(__file__).resolve().parent
_report_directory=ContextVar("report_directory",default=None)
ASSETS={"/template-ui.js":"text/javascript; charset=utf-8",
        "/input-data-copilot.txt":"text/plain; charset=utf-8",
        "/report-preview.js":"text/javascript; charset=utf-8",
        "/draft-ui.js":"text/javascript; charset=utf-8",
        "/template-style.css":"text/css; charset=utf-8"}


def read_json(path,default=None):
    if default is not None and not path.is_file():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    pending=path.with_suffix(".tmp")
    pending.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf-8")
    pending.replace(path)


def hash_file(path):
    return sha256(path.read_bytes()).hexdigest()


def profile_hash(profile):
    return sha256(json.dumps(profile,ensure_ascii=False,sort_keys=True).encode("utf-8")).hexdigest()


@contextmanager
def report_directory(path):
    token=_report_directory.set(path)
    try:
        yield
    finally:
        _report_directory.reset(token)


def report_data():
    return _report_directory.get()


def state():
    return read_json(report_data()/"active.json",{})


def save_state(current):
    write_json(report_data()/"active.json",current)


def version_dir(key):
    if not isinstance(key,str) or not re.fullmatch(r"[a-f0-9]{64}",key):
        raise ValueError("请先导入 Word 模板。")
    return report_data()/"templates"/key[:24]


def run_dir(key):
    if not isinstance(key,str) or not re.fullmatch(r"[a-f0-9]{32}",key):
        raise ValueError("请先导入并校验 Excel。")
    return report_data()/"runs"/key


def active_template(current):
    path=version_dir(current.get("template"))
    manifest=read_json(path/"template.json")
    return path,manifest


def workbook_version(manifest):
    return manifest.get("workbook_version",manifest["id"])


def make_run(data,name,manifest,*,key=None):
    with NamedTemporaryFile(suffix=".xlsx",delete=False) as temporary:
        pending=Path(temporary.name)
        temporary.write(data)
    try:
        checked=validate_input(pending,workbook_version(manifest),manifest["profile"])
        key=key or uuid4().hex
        folder=run_dir(key)
        folder.mkdir(parents=True,exist_ok=True)
        (folder/"input.xlsx").write_bytes(data)
        record={**checked,"id":key,"template":manifest["id"],"name":name,
                "profile_hash":profile_hash(manifest["profile"]),"candidate":None,"pdf":None,
                "time":datetime.now().isoformat(timespec="seconds")}
        write_json(folder/"run.json",record)
        return record
    finally:
        pending.unlink(missing_ok=True)


def checked_run(key):
    current=state()
    if current.get("run")!=key:
        raise ValueError("该快照已更新，请打开当前预览。")
    folder,manifest=active_template(current)
    record=read_json(run_dir(key)/"run.json")
    manifest=draft_manifest(folder,manifest,record)
    if record["template"]!=manifest["id"] or record["profile_hash"]!=profile_hash(manifest["profile"]):
        raise ValueError("模板或规则已变更，请重新导入 Excel。")
    return folder,manifest,record


def draft_manifest(folder, manifest, record):
    path=run_dir(record["id"])/"draft/profile.json"
    if (run_dir(record["id"])/"draft/active.json").is_file() and path.is_file():
        snapshot=read_json(path)
        if snapshot["id"]!=manifest["id"] or profile_hash(snapshot["profile"])!=record["profile_hash"]:
            raise ValueError("已保存草稿的模板配置无法验证。")
        return snapshot
    return manifest


def draft_list():
    runs=report_data()/"runs"
    if not runs.is_dir():
        return []
    result=[]
    for folder in runs.iterdir():
        if not re.fullmatch(r"[a-f0-9]{32}",folder.name):
            continue
        index=read_json(folder/"draft/active.json",{})
        if not index.get("id"):
            continue
        record=read_json(folder/"run.json")
        version=read_json(folder/"draft"/(index["id"]+".json"))
        result.append({"id":record["id"],"name":record["name"],"test":record["test"],"time":version["time"]})
    return sorted(result,key=lambda item:item["time"],reverse=True)


def candidate_file(record):
    path=run_dir(record["id"])/"candidate.docx"
    if not path.is_file() or not record["candidate"] or hash_file(path)!=record["candidate"]:
        raise ValueError("候选 Word 已变化，请重新预览。")
    return path


def prepare_candidate(folder,record):
    path=run_dir(record["id"])/"candidate.docx"
    if record["candidate"] and path.is_file() and hash_file(path)==record["candidate"]:
        return record
    pending=path.with_name("candidate-pending.docx")
    try:
        fill_template(folder/"template.docx",pending,record["values"],blocked=bool(record["blocking"]))
        pending.replace(path)
    finally:
        pending.unlink(missing_ok=True)
    updated={**record,"candidate":hash_file(path),"pdf":None}
    write_json(path.parent/"run.json",updated)
    return updated


def prepare_pdf(record):
    doc=candidate_file(record)
    path=doc.with_name("preview.pdf")
    if record["pdf"] and path.is_file() and hash_file(path)==record["pdf"]:
        return record
    pending=path.with_name("preview-pending.pdf")
    try:
        word_pdf(doc,pending)
        pending.replace(path)
    finally:
        pending.unlink(missing_ok=True)
    updated={**record,"pdf":hash_file(path)}
    write_json(doc.parent/"run.json",updated)
    return updated


def draft_store(manifest, record):
    root=run_dir(record["id"])
    if record.get("typed_values") is None:
        record={**record, **validate_input(root/"input.xlsx",workbook_version(manifest),manifest["profile"])}
    return ReportDraft(root,record,manifest["profile"])


def download_label(manifest, record):
    label=re.sub(r"[^A-Za-z0-9 ._-]","",Path(manifest["name"]).stem)[:90].strip() or "AFS"
    return label+(" - TEST" if record["test"] else "")


class Handler(LocalHandler):
    def note_export(self, kind, version):
        pass

    def shared_settings(self):
        return read_json(self.server.shared_settings_file,{"path":"","web":""})

    def do_GET(self):
        request=urlsplit(self.path)
        route=request.path
        if not self.request_allowed():
            return
        try:
            if route=="/":
                return self.send_file(ROOT/"template-index.html","text/html; charset=utf-8")
            if route=="/api/state":
                current=state()
                folder,manifest=active_template(current) if current.get("template") else (None,None)
                record=read_json(run_dir(current["run"])/"run.json") if current.get("run") else None
                draft=None
                if record and (run_dir(record["id"])/"draft/active.json").is_file():
                    manifest=draft_manifest(folder,manifest,record)
                    draft=draft_store(manifest,record).view()
                return self.send_json({"token":TOKEN,"template":manifest,"run":record,
                                       "draft":draft,"shared_drive":self.shared_settings(),
                                       "event":getattr(self,"report_event",None)})
            if route=="/api/drafts":
                return self.send_json(draft_list())
            match=re.fullmatch(r"/api/report-preview/([a-f0-9]{32})",route)
            if match:
                _,manifest,record=checked_run(match[1])
                version=parse_qs(request.query).get("draft",[None])[0]
                if version is not None:
                    store=draft_store(manifest,record)
                    revision=store.revision(version)
                    return self.send_json(report_view(store.checked_file(revision),store.state["catalog"]))
                return self.send_json(report_view(candidate_file(record)))
            match=re.fullmatch(r"/draft-file/([a-f0-9]{32})/([a-f0-9]{32})\.pdf",route)
            if match:
                _,manifest,record=checked_run(match[1])
                store=draft_store(manifest,record)
                revision=store.revision(match[2])
                return self.send_file(store.pdf(revision),"application/pdf")
            match=re.fullmatch(r"/candidate/([a-f0-9]{32})\.pdf",route)
            if match:
                _,_,record=checked_run(match[1])
                doc=candidate_file(record)
                path=doc.with_name("preview.pdf")
                if not record["pdf"] or not path.is_file() or hash_file(path)!=record["pdf"]:
                    raise FileNotFoundError
                return self.send_file(path,"application/pdf")
            return self.send_json({"error":"找不到对应页面。"},404)
        except ConnectionError:
            # Closing or switching the preview can cancel a pending browser read.
            return
        except FileNotFoundError:
            self.send_json({"error":"文件尚未生成或不存在。"},404)
        except ValueError as error:
            self.send_json({"error":str(error)},HTTPStatus.CONFLICT)

    def do_POST(self):
        if not self.request_allowed(mutate=True):
            return
        route=urlsplit(self.path).path
        try:
            with LOCK:
                self.mutate_template(route)
        except (ValueError,KeyError,OSError,TypeError) as error:
            self.send_json({"error":str(error)},HTTPStatus.UNPROCESSABLE_ENTITY)

    def mutate_template(self,route):
        if route=="/api/drafts/open":
            payload=json.loads(self.read_data())
            if not isinstance(payload,dict):
                raise ValueError("请求数据格式有误。")
            key=payload.get("run")
            root=run_dir(key)
            if not (root/"draft/active.json").is_file():
                raise ValueError("找不到这份已保存草稿。")
            record=read_json(root/"run.json")
            folder,manifest=active_template({"template":record["template"]})
            manifest=draft_manifest(folder,manifest,record)
            draft=draft_store(manifest,record).view()
            save_state({"template":manifest["id"],"run":key})
            return self.send_json({"template":manifest,"run":record,"draft":draft})
        if route=="/api/shared-drive":
            payload=json.loads(self.read_data())
            if not isinstance(payload,dict):
                raise ValueError("请求数据格式有误。")
            path=str(shared_root(payload.get("path"))) if payload.get("path") else ""
            web=str(payload.get("web") or "").strip() if path else ""
            if web and (len(web)>2048 or urlsplit(web).scheme!="https" or not urlsplit(web).hostname):
                raise ValueError("共享目录网页版地址需使用 https。")
            settings={"path":path,"web":web}
            write_json(self.server.shared_settings_file,settings)
            return self.send_json(settings)
        if route=="/api/draft/import-word":
            _,manifest,record=checked_run(self.headers.get("X-Draft-Run"))
            store=draft_store(manifest,record)
            return self.send_json(self.read_word_draft(
                store,self.headers.get("X-Draft-Version"),self.read_data(),
                unquote(self.headers.get("X-Edit-Reason",""))))
        payload=json.loads(self.read_data())
        if not isinstance(payload,dict):
            raise ValueError("请求数据格式有误。")
        folder,manifest,record=checked_run(payload.get("run"))
        if route.startswith("/api/draft/"):
            return self.handle_draft(route.removeprefix("/api/draft/"),folder,manifest,record,payload)
        if route=="/api/preview":
            return self.send_json(prepare_candidate(folder,record))
        if route=="/api/layout":
            return self.send_json(prepare_pdf(record))
        return self.send_json({"error":"找不到对应操作。"},404)

    @staticmethod
    def read_word_draft(store,version,content,note,link=None):
        with NamedTemporaryFile(suffix=".docx",delete=False) as temporary:
            incoming=Path(temporary.name)
            temporary.write(content)
        try:
            return store.import_word(version,incoming,note,link)
        finally:
            incoming.unlink(missing_ok=True)

    def handle_draft(self,action,folder,manifest,record,payload):
        store=draft_store(manifest,record)
        version=payload.get("version")
        if action=="begin":
            store.root.mkdir(exist_ok=True)
            if not (store.root/"profile.json").is_file():
                write_json(store.root/"profile.json",manifest)
            return self.send_json(store.begin(folder/"template.docx"))
        if not isinstance(version,str):
            raise ValueError("请重新打开当前草稿。")
        note=payload.get("reason")
        if action=="save":
            result=store.edit(version,payload.get("changes"),note)
        elif action=="check":
            result=store.rerun(version)
        elif action=="acknowledge":
            result=store.acknowledge(version,note)
        elif action in ("apply-section","start-new"):
            store.revision(version)
            pending=store.state["pending"]
            if not pending:
                raise ValueError("请先导入新 Excel。")
            imported=read_json(run_dir(pending["id"])/"run.json")
            if action=="start-new":
                _,current_manifest=active_template(state())
                if profile_hash(current_manifest["profile"])!=imported["profile_hash"]:
                    data=(run_dir(imported["id"])/"input.xlsx").read_bytes()
                    imported=make_run(data,imported["name"],current_manifest)
                save_state({"template":manifest["id"],"run":imported["id"]})
                return self.send_json({"run":imported})
            if record["test"]!=imported["test"]:
                raise ValueError("TEST 与正式数据不能合并，请用这份 Excel 开始另一份报告。")
            result=store.apply_sections(version,payload.get("section"),imported)
        elif action=="share":
            result=store.publish(version,self.shared_settings()["path"],download_label(manifest,record))
        elif action=="read-share":
            reason_text(note)
            source,link=store.shared_file(version,self.shared_settings()["path"])
            with source.open("rb") as handle:
                content=handle.read(MAX_INPUT+1)
            if len(content)>MAX_INPUT:
                raise ValueError("共享盘草稿超过上传大小限制。")
            result=self.read_word_draft(store,version,content,note,link)
        elif action=="layout":
            revision=store.revision(version)
            store.pdf(revision,render=True)
            return self.send_json({"id":version})
        elif action in ("export-word","export-pdf","word-for-editing"):
            label=f"{download_label(manifest,record)} - {version[:8]}"
            if action=="word-for-editing":
                revision=store.revision(version)
                return self.send_file(store.checked_file(revision),DOCX_MIME,label+" - Edit.docx")
            revision=store.export(version)
            if action=="export-word":
                word=store.checked_file(revision)
                self.note_export("word",version)
                return self.send_file(word,DOCX_MIME,label+" - Report.docx")
            pdf=store.pdf(revision,render=True)
            self.note_export("pdf",version)
            return self.send_file(pdf,"application/pdf",label+" - Report.pdf")
        else:
            return self.send_json({"error":"找不到对应操作。"},404)
        return self.send_json(result)
