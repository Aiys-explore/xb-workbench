"""Versioned report drafts, checks, and Shared Drive hand-off for a Word template run."""

from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from hashlib import sha256
import json
import re
from pathlib import Path
import shutil
from tempfile import NamedTemporaryFile
from uuid import uuid4

from app import MAX_INPUT, word_pdf
from draft_word import build_draft, inspect_draft, replace_mark, write_marks
from history_review import referenced
from template_data import _format, _rule_result


def read_record(path, default=None):
    if not path.is_file():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def save_record(path, value):
    pending = path.with_suffix(".tmp")
    pending.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    pending.replace(path)


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def clock():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def reason_text(value, *, required=True):
    if value is None and not required:
        return ""
    note=value.strip() if isinstance(value,str) else None
    if note is None or len(note)>1000 or (required and not note):
        raise ValueError("请填写 1 至 1,000 字的调整原因。" if required else "调整原因最多可填写 1,000 字。")
    return note


def typed(value, field, displayed=False):
    if not isinstance(value,str):
        raise ValueError("字段值格式无效。")
    kind=field["kind"]
    if not value.strip():
        return None
    if kind=="text":
        return value
    value=value.strip()
    if kind=="date":
        return date.fromisoformat(value)
    value=value.replace("−","-").replace("\u00a0"," ")
    if displayed and field.get("zero_dash") and value in {field.get("dash","-"),"-","–","—"}:
        return Decimal(0)
    percent=value.endswith("%")
    if value.startswith("(") and value.endswith(")"):
        value="-"+value[1:-1]
        percent=value.endswith("%")
    if percent:
        if kind!="percentage":
            raise ValueError("该字段应填数字。")
        value=value[:-1]
    if not re.fullmatch(r"[+-]?(?:[0-9]{1,28}|[0-9]{1,3}(?:,[0-9]{3})+)?(?:\.[0-9]{1,28})?(?:[eE][+-]?[0-9]{1,2})?",value):
        raise ValueError("请输入数字，例如 1234.56。百分比可写成 12.5%。")
    try:
        result=Decimal(value.replace(",",""))
        if abs(result)>=Decimal("1e22"):
            raise ValueError("数字超出支持范围。")
        return result.scaleb(-2) if percent else result
    except InvalidOperation as error:
        raise ValueError("请输入有效数字。") from error


def valid_line(value):
    if not isinstance(value,str) or len(value)>20000 or re.search(r"[\x00-\x1f\x7f\ud800-\udfff\ufffe\uffff]",value):
        raise ValueError("请输入单段文字。表格结构、换行和格式请在 Word 中调整。")
    return value


def shared_root(value):
    if not isinstance(value,str) or not value.strip():
        raise ValueError("请输入已存在的 Windows 共享目录。")
    path=Path(value.strip()).expanduser()
    if not path.is_absolute() or not path.is_dir():
        raise ValueError("此电脑无法访问该目录。请核对本机同步、盘符或共享权限。")
    resolved=path.resolve(strict=True)
    if not resolved.is_dir():
        raise ValueError("Shared Drive 必须是目录。")
    return resolved


class ReportDraft:
    def __init__(self, folder, base, profile):
        self.root=folder/"draft"
        self.base=base
        self.fields=profile["fields"]
        self.rules=profile["rules"]
        self.state_path=self.root/"active.json"
        self.state=read_record(self.state_path)

    def begin(self, template_path):
        if self.state is not None:
            return self.view()
        self.root.mkdir(exist_ok=True)
        version=uuid4().hex
        path=self.file(version)
        catalog=build_draft(template_path,path,self.base["values"],"AFS"+self.base["id"][:12])
        _,marks,_=inspect_draft(path,catalog)
        if set(marks)!=set(catalog):
            raise ValueError("无法建立完整的 Word 草稿定位。")
        self.state={"catalog":catalog,"id":version,"pending":None,"shared":None}
        revision={"id":version,"parent":None,"action":"从导入 Excel 建立草稿","time":clock(),
                  "hash":digest(path),"raw":{},"updated":[],"check":None,"note":""}
        revision["check"]=self.compute_check(revision,marks)
        save_record(self.meta_path(version),revision)
        save_record(self.state_path,self.state)
        return self.view()

    def file(self, version, ext="docx"):
        if not isinstance(version,str) or not re.fullmatch(r"[a-f0-9]{32}",version):
            raise ValueError("草稿版本无效。")
        return self.root/(version+"."+ext)

    def meta_path(self, version):
        return self.file(version,"json")

    def revision(self, expect=None):
        if not self.state:
            raise ValueError("请先打开报告草稿。")
        version=self.state["id"]
        if expect is not None and expect!=version:
            raise ValueError("草稿已在其他页面更新。请刷新后处理当前版本。")
        return read_record(self.meta_path(version))

    def checked_file(self, revision):
        path=self.file(revision["id"])
        if not path.is_file() or digest(path)!=revision["hash"]:
            raise ValueError("保存的 Word 草稿已变化，请从工作台重新打开版本。")
        return path

    def inspect(self, revision, *, additional_text=False):
        return inspect_draft(self.checked_file(revision),self.state["catalog"],additional_text=additional_text)

    def effective_mark(self, tag, item, revision):
        key=self.state["catalog"][tag]["field"]
        field=self.fields[key]
        display=item["text"]
        saved=revision["raw"].get(tag)
        if saved and saved["shown"]==display:
            return typed(saved["value"],field)
        if display==self.base["values"][key]:
            return typed(self.base["typed_values"].get(key,""),field)
        return typed(display,field,displayed=True)

    def compute_check(self, revision, marks):
        by_field=defaultdict(list)
        for tag, info in self.state["catalog"].items():
            if info["field"]:
                by_field[info["field"]].append(tag)
        effective={}
        unchecked=[]
        problems=[dict(item) for item in self.base["integrity"] if item["field"] not in self.fields]
        for key, field in self.fields.items():
            tags=by_field[key]
            if any(tag not in marks for tag in tags):
                unchecked.append({"field":key,"detail":"Word 中的一个或多个字段位置已移除或无法读取。"})
                continue
            try:
                values={self.effective_mark(tag,marks[tag],revision) for tag in tags}
            except (ValueError,ArithmeticError):
                unchecked.append({"field":key,"detail":"Word 中的值无法按字段类型读取。"})
                continue
            if len(values)!=1:
                unchecked.append({"field":key,"detail":"同一 Field ID 的多个 Word 位置有不同值。"})
                continue
            if self.base["field_states"].get(key)=="invalid" and not any(
                tag in revision["raw"] or marks[tag]["text"]!=self.base["values"][key] for tag in tags
            ):
                problems.extend(dict(item) for item in self.base["integrity"] if item["field"]==key)
                continue
            value=next(iter(values))
            if value is not None:
                effective[key]=value
            elif field.get("required",True):
                problems.append({"field":key,"state":"BLOCK","detail":"草稿缺少必填值。"})
        unavailable={item["field"] for item in unchecked}
        results=[]
        for rule in self.rules:
            result=_rule_result(rule,self.fields,effective)
            if result["state"]!="SKIP" and referenced(rule,self.fields)&unavailable:
                result.update(state="UNCHECKED",detail="引用了 Word 中未能校验的字段。")
            results.append(result)
        return {"hash":revision["hash"],"time":clock(),"unchecked":unchecked,"acceptance":None,
                "results":results,"problems":problems,
                "blocking":sum(item["state"]=="BLOCK" for item in problems+results)}

    def view(self):
        revision=self.revision()
        _,marks,sections=self.inspect(revision,additional_text=True)
        field_groups=defaultdict(list)
        paragraphs=[]
        for tag,item in marks.items():
            field=item["field"]
            if field:
                saved=revision["raw"].get(tag,{})
                try:
                    current=self.effective_mark(tag,item,revision)
                except (ValueError,ArithmeticError):
                    current=None
                field_groups[field].append({"tag":tag,"section":item["section"],"display":item["text"],
                    "raw":str(current) if current is not None else "",
                    "excel":saved.get("excel",self.base["typed_values"].get(field,"")),
                    "source":saved.get("source",self.base["evidence"].get(field) or self.base["name"])})
            else:
                paragraphs.append({"tag":tag,"section":item["section"],"text":item["text"]})
        history=[]
        current=revision
        while current:
            history.append({key:current[key] for key in ("id","action","time","note","updated")})
            current=read_record(self.meta_path(current["parent"])) if current["parent"] else None
        return {"id":revision["id"],"fields":field_groups,"paragraphs":paragraphs,"sections":sections,
                "history":history,"check":revision["check"],"pending":self.state["pending"],
                "shared":self.state["shared"]}

    def commit(self, parent, action, note, updated, raw, write, *, catalog=None):
        version=uuid4().hex
        path=self.file(version)
        write(path)
        saved={"id":version,"parent":parent["id"],"action":action,"time":clock(),"note":note,
               "hash":digest(path),"raw":raw,"updated":updated,"check":None}
        save_record(self.meta_path(version),saved)
        if catalog is not None:
            self.state["catalog"]=catalog
        self.state["id"]=version
        save_record(self.state_path,self.state)
        return saved

    def edit(self, version, items, note=None):
        revision=self.revision(version)
        note=reason_text(note,required=False)
        if not isinstance(items,dict) or not items:
            raise ValueError("请先修改至少一个字段或段落。")
        parts,marks,_=self.inspect(revision,additional_text=True)
        updates=[]
        raw=dict(revision["raw"])
        submitted={}
        for tag,value in items.items():
            valid_line(value)
            if tag not in marks:
                raise ValueError("该 Word 位置已变化，请重选。")
            field=marks[tag]["field"]
            if field in submitted:
                if submitted[field]!=value:
                    raise ValueError("一次修改中同一 Field ID 提供了不同值。")
                continue
            if field:
                submitted[field]=value
            targets=[tag] if not field else [key for key,item in marks.items() if item["field"]==field]
            for target in targets:
                self.change_mark(marks,target,value,raw,updates)
        if not updates:
            raise ValueError("草稿值没有变化。")
        catalog={**self.state["catalog"],**{tag:{"field":item["field"]} for tag,item in marks.items()
                                            if tag not in self.state["catalog"]}}
        self.commit(revision,"网页草稿调整",note,updates,raw,
                    lambda path:write_marks(self.checked_file(revision),path,parts),catalog=catalog)
        return self.view()

    def change_mark(self, marks, tag, value, raw, updates, incoming=None):
        item=marks[tag]
        key=item["field"]
        field=self.fields.get(key)
        display=value
        prior=item["text"]
        if field:
            parsed=typed(value,field)
            display=_format(parsed,field) if parsed is not None else ""
            previous=raw.get(tag,{})
            initial=self.base["typed_values"].get(key,"")
            before=previous.get("value",initial) if previous.get("shown",self.base["values"][key])==prior else prior
            if not incoming and prior==display and self.base["field_states"].get(key)!="invalid":
                try:
                    unchanged=self.effective_mark(tag,item,{"raw":raw})==parsed
                except (ValueError,ArithmeticError):
                    unchanged=False
                if unchanged:
                    return
            updates.append({"field":key,"tag":tag,"before":prior,"after":display,
                            "raw_before":before,"raw_after":value,"section":item["section"]})
            excel,source=incoming or (previous.get("excel",initial),
                previous.get("source",self.base["evidence"].get(key) or self.base["name"]))
            raw[tag]={"value":str(parsed) if parsed is not None else "",
                      "shown":display,"excel":excel,"source":source}
        elif prior!=display:
            updates.append({"field":None,"tag":tag,"before":prior,"after":display,"section":item["section"]})
        if prior!=display:
            replace_mark(item["first"],item["last"],display)

    def stage(self, imported):
        self.state["pending"]={key:imported[key] for key in ("id","name","provided","expected","blocking","test")}
        save_record(self.state_path,self.state)
        return self.view()

    def apply_sections(self, version, chapter, imported):
        revision=self.revision(version)
        parts,marks,sections=self.inspect(revision)
        if not self.state["pending"] or self.state["pending"]["id"]!=imported["id"]:
            raise ValueError("请先导入本次要使用的 Excel。")
        branches={section["id"]:section["parent"] for section in sections}
        if not isinstance(chapter,str) or chapter not in branches:
            raise ValueError("请选择当前 Word 草稿的章节。")
        selected={chapter}
        for item in sections:
            if item["parent"] in selected:
                selected.add(item["id"])
        targets=[(tag,self.state["catalog"][tag]["field"]) for tag,ref in marks.items()
                 if ref["section"] in selected and self.state["catalog"][tag]["field"]]
        if not targets:
            raise ValueError("该章节没有可重新取数的已定位字段。")
        invalid={key for _,key in targets if imported["field_states"].get(key)=="invalid"}
        if invalid:
            raise ValueError("该章节的新 Excel 有异常字段。请修正后重新导入。" + "、".join(sorted(invalid)[:4]))
        updates,raw=[],dict(revision["raw"])
        for tag,key in targets:
            value=imported["typed_values"].get(key,"")
            source=imported["name"]+" / "+(imported["evidence"].get(key) or key)
            self.change_mark(marks,tag,value,raw,updates,(value,source))
        title=next(item["title"] for item in sections if item["id"]==chapter)
        self.commit(revision,"按章节取数",title+" · "+imported["name"],updates,raw,
                    lambda path:write_marks(self.checked_file(revision),path,parts))
        return self.view()

    def import_word(self, version, source, note, link=None):
        revision=self.revision(version)
        note=reason_text(note)
        if source.stat().st_size>MAX_INPUT:
            raise ValueError("草稿文件超过上传大小限制。")
        _,new_marks,_=inspect_draft(source,self.state["catalog"])
        if not new_marks:
            raise ValueError("找不到此草稿的 Word 定位。请用工作台发送的同一份 Word 编辑。")
        if digest(source)==revision["hash"]:
            return self.view()
        _,old_marks,_=self.inspect(revision)
        updates=[]
        for tag in set(old_marks)|set(new_marks):
            prior=old_marks.get(tag,{})
            new=new_marks.get(tag,{})
            if prior.get("text")!=new.get("text"):
                updates.append({"field":self.state["catalog"][tag]["field"],"tag":tag,
                                "before":prior.get("text"),"after":new.get("text"),"section":new.get("section")})
        saved=self.commit(revision,"接回 Word 草稿",note,updates,revision["raw"],
                          lambda path:shutil.copyfile(source,path))
        if link:
            self.state["shared"]={**link,"revision":saved["id"],"hash":saved["hash"]}
            save_record(self.state_path,self.state)
        return self.view()

    def rerun(self, version):
        revision=self.revision(version)
        if revision["check"] and revision["check"]["hash"]==revision["hash"]:
            previous=revision["check"]["acceptance"]
        else:
            previous=None
        _,marks,_=self.inspect(revision)
        revision["check"]=self.compute_check(revision,marks)
        revision["check"]["acceptance"]=previous
        save_record(self.meta_path(version),revision)
        return self.view()

    def acknowledge(self, version, note):
        revision=self.revision(version)
        check=revision["check"]
        if not check or check["hash"]!=revision["hash"] or not check["unchecked"]:
            raise ValueError("请先重跑 Check，再确认本版本未校验项。")
        check["acceptance"]={"reason":reason_text(note),"time":clock()}
        save_record(self.meta_path(version),revision)
        return self.view()

    def publish(self, version, root, label):
        revision=self.revision(version)
        root=shared_root(root)
        name=f"{label} - {self.base['id'][:7]} - {version[:8]}.docx"
        target=root/name
        source=self.checked_file(revision)
        if target.exists():
            if target.resolve()!=target or digest(target)!=revision["hash"]:
                raise ValueError("共享盘已有不同内容。请选择读回，或保存新草稿版本。")
        else:
            with NamedTemporaryFile(dir=root, prefix=".afs-", suffix=".tmp", delete=False) as handle:
                pending=Path(handle.name)
                try:
                    with source.open("rb") as word:
                        shutil.copyfileobj(word,handle)
                except OSError:
                    handle.close()
                    pending.unlink(missing_ok=True)
                    raise
            try:
                pending.rename(target)
            finally:
                pending.unlink(missing_ok=True)
        self.state["shared"]={"path":str(target),"root":str(root),"revision":version,"hash":revision["hash"]}
        save_record(self.state_path,self.state)
        return self.view()

    def shared_file(self, version, root):
        info=self.state["shared"]
        root=shared_root(root)
        if not info or info["revision"]!=version or info["root"]!=str(root):
            raise ValueError("当前版本还未发送到这个 Shared Drive。")
        path=Path(info["path"])
        if not path.is_file() or path.resolve().parent!=root or path.resolve()!=path:
            raise ValueError("共享盘中的草稿尚不可用。请确认 Word 已保存、文件已同步。")
        return path,info

    def pdf(self, revision, *, render=False):
        document=self.checked_file(revision)
        pdf=self.file(revision["id"],"pdf")
        if not pdf.is_file() and render:
            pending=pdf.with_suffix(".pending.pdf")
            try:
                word_pdf(document,pending)
                pending.replace(pdf)
            finally:
                pending.unlink(missing_ok=True)
        if not pdf.is_file():
            raise FileNotFoundError
        return pdf

    def export(self, version):
        revision=self.revision(version)
        check=revision["check"]
        if not check or check["hash"]!=revision["hash"]:
            raise ValueError("本版草稿保存后尚未重跑 Check。")
        if check["blocking"]:
            raise ValueError("本版 Check 有拦截项，请先处理。")
        if check["unchecked"] and not check["acceptance"]:
            raise ValueError("请先确认未校验项，再导出本版。")
        return revision
