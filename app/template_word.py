"""Read named report fields from Word and replace them without rebuilding runs."""
from collections import defaultdict
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from lxml import etree

from afs_engine import document, paragraphs, text, w, XML, xml_bytes, zip_update

FIELD_ID = r"[A-Z][A-Z0-9_]*(?:\.[A-Z0-9_]+)*"
PLACEHOLDER = re.compile(r"\{\{\s*("+FIELD_ID+r")\s*\}\}")
WORD_PART = re.compile(r"word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml")


def report_parts(path):
    try:
        with ZipFile(path) as package:
            names = package.namelist()
            if "word/document.xml" not in names or len(names) != len(set(names)):
                raise ValueError("请选择有效的 Word .docx 模板。")
            if sum(member.file_size for member in package.infolist()) > 200*1024*1024:
                raise ValueError("Word 模板解压后超过 200 MB。")
            if any("vbaproject" in name.lower() or name.startswith("word/embeddings/") for name in names):
                raise ValueError("请选择不含宏或嵌入文件的 .docx 模板。")
            parser=etree.XMLParser(resolve_entities=False,no_network=True)
            return {name:etree.fromstring(package.read(name),parser)
                    for name in names if WORD_PART.fullmatch(name)}
    except (BadZipFile, etree.XMLSyntaxError) as error:
        raise ValueError("无法读取 Word 模板。请在 Word 中另存为 .docx 后重试。") from error


def spans(node):
    content=text(node)
    matches=list(PLACEHOLDER.finditer(content))
    unrecognized=PLACEHOLDER.sub("",content)
    if "{{" in unrecognized or "}}" in unrecognized:
        raise ValueError("存在格式不完整的占位符。请使用 {{FIELD_ID}} 或 {{FIELD_ID.CURRENT}}。")
    return matches


def scan_template(path):
    fields={}
    for part in report_parts(path).values():
        for n in part.iter(w("p")):
            for match in spans(n):
                field=match[1]
                if len(field)>120:
                    raise ValueError("Field ID 不能超过 120 个字符。")
                if field not in fields:
                    fields[field]={"id":field,"occurrences":0}
                fields[field]["occurrences"]+=1
    if not fields:
        raise ValueError("未找到英文占位符。请在 Word 模板加入 {{FIELD_ID}} 后再导入。")
    return fields


def splice(para,start,end,replacement):
    """Keep original run nodes. The last intersecting node absorbs length changes."""
    nodes=[]
    cursor=0
    for node in para.iter(w("t")):
        value=node.text or ""
        edge=cursor+len(value)
        if max(start,cursor)<min(end,edge):
            nodes.append((node,value,max(0,start-cursor),min(edge,end)-cursor))
        cursor=edge
    if not nodes:
        raise ValueError("无法定位 Word 文本片段。")
    remainder=str(replacement)
    for index,(node,value,left,right) in enumerate(nodes):
        size=right-left
        insert=remainder if index==len(nodes)-1 else remainder[:size]
        remainder=remainder[len(insert):]
        new=value[:left]+insert+value[right:]
        node.text=new
        if new.startswith(" ") or new.endswith(" "):
            node.set(f"{{{XML}}}space","preserve")


def fill_template(source,destination,values,blocked=False):
    altered={}
    seen=set()
    for name,part in report_parts(source).items():
        changed=False
        for para in part.iter(w("p")):
            for match in reversed(spans(para)):
                field=match[1]
                if field not in values:
                    raise ValueError(f"缺少模板字段 {field}。")
                splice(para,match.start(),match.end(),values[field])
                changed=True
                seen.add(field)
        if blocked and name=="word/document.xml":
            body=part.find(w("body"))
            warning=etree.Element(w("p"))
            run=etree.SubElement(warning,w("r"))
            props=etree.SubElement(run,w("rPr"))
            etree.SubElement(props,w("b"))
            etree.SubElement(props,w("color"),{w("val"):"A02410"})
            etree.SubElement(run,w("t")).text="REVIEW DRAFT — VALIDATION CHECKS FAILED"
            body.insert(0,warning)
            changed=True
        if changed:
            altered[name]=xml_bytes(part)
    if not seen:
        raise ValueError("Word 模板未找到可填写字段。")
    zip_update(source,destination,altered)


def tag_reference(source,destination,registry,ids):
    """Make a stamped copy from the verified Harbor Demo Word anchors."""
    part=document(source)
    targets=paragraphs(part)
    groups=defaultdict(list)
    for spec in registry:
        groups[tuple(spec["path"])].append(spec)
    for location,fields in groups.items():
        para=targets[location]
        original=text(para)
        for spec in sorted(fields,key=lambda entry:entry["start"],reverse=True):
            start,end=spec["start"],spec["end"]
            if original[start:end]!=spec["original"]:
                raise ValueError(f"Harbor Demo 模板定位已变化：{spec['id']}。")
            splice(para,start,end,"{{"+ids[spec["id"]]+"}}")
    zip_update(Path(source),Path(destination),{"word/document.xml":xml_bytes(part)})
