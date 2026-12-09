"""Keep stable field and text anchors inside a native Word draft."""

from collections import defaultdict
from copy import deepcopy
from hashlib import sha256
import re
from zipfile import ZipFile

from lxml import etree

from afs_engine import XML, text, w, xml_bytes, zip_update
from template_word import report_parts, spans

PREP_STATEMENTS = {
    "STATEMENT OF ASSETS, LIABILITIES AND PARTNERS’ CAPITAL",
    "CONDENSED SCHEDULE OF INVESTMENTS", "STATEMENT OF OPERATIONS",
    "STATEMENT OF CHANGES IN PARTNERS’ CAPITAL", "STATEMENT OF CASH FLOWS",
}
PREP_NOTES = [
    "Organization", "Summary of significant accounting policies", "Concentration of risks", "Investments",
    "Derivatives", "Borrowings", "Organizational expenses", "Taxation", "Administration expenses",
    "Management fee", "Partners’ capital", "Related-party transactions", "Contribution receivable",
    "Accrued expenses and other payables", "Financial highlights", "Commitment and contingency", "Subsequent events",
]

COMPLEX_TEXT = {w(k) for k in ("tab","br","cr","drawing","pict","instrText","fldChar","fldSimple",
                              "hyperlink","del","ins","sdt","footnoteReference","endnoteReference")}


def _bookmark_number(parts):
    return 1 + max((int(node.get(w("id"))) for root in parts.values()
                    for node in root.iter(w("bookmarkStart")) if (node.get(w("id")) or "").isdigit()), default=0)


def _literal_text(para):
    return text(para).strip() and not any(
        part.tag in COMPLEX_TEXT for child in para if child.tag!=w("pPr") for part in child.iter()
    )


def _wrap_literal(para, name, number):
    first=etree.Element(w("bookmarkStart"), {w("id"):str(number), w("name"):name})
    last=etree.Element(w("bookmarkEnd"), {w("id"):str(number)})
    para.insert(1 if para.find(w("pPr")) is not None else 0, first)
    para.append(last)


def _mixed_text_groups(para):
    """Find literal runs outside existing bookmarks in a mixed paragraph."""
    open_marks=set()
    runs=[]
    for child in para:
        if not open_marks and child.tag==w("r"):
            runs.append(child)
            continue
        if not open_marks and child.tag==w("proofErr"):
            continue
        if runs:
            yield runs
            runs=[]
        if child.tag==w("bookmarkStart"):
            open_marks.add(child.get(w("id")))
        elif child.tag==w("bookmarkEnd"):
            open_marks.discard(child.get(w("id")))
    if runs:
        yield runs


def additional_text_marks(parts, catalog):
    """Expose layout-only text and prose around mapped fields, including in saved drafts."""
    added={}
    number=_bookmark_number(parts)
    for part,root in parts.items():
        for index,para in enumerate(root.iter(w("p"))):
            if not _literal_text(para) or next(para.iterancestors(w("p")),None) is not None:
                continue
            known=[catalog[mark.get(w("name"))] for mark in para.findall(w("bookmarkStart"))
                   if mark.get(w("name")) in catalog]
            if any(item["field"] for item in known):
                for segment,runs in enumerate(_mixed_text_groups(para)):
                    if not any(char.isalnum() for run in runs for char in text(run)):
                        continue
                    name="AFSM"+sha256(f"{part}:{index}:{segment}".encode()).hexdigest()[:24]
                    if name in catalog:
                        continue
                    runs[0].addprevious(etree.Element(w("bookmarkStart"),{w("id"):str(number),w("name"):name}))
                    runs[-1].addnext(etree.Element(w("bookmarkEnd"),{w("id"):str(number)}))
                    added[name]={"field":None}
                    number+=1
                continue
            props=para.find(w("pPr"))
            if props is None or not any(node.tag in COMPLEX_TEXT for node in props.iter()):
                continue
            if any(node.get(w("name")) in catalog for node in para.iter(w("bookmarkStart"))):
                continue
            name="AFSL"+sha256(f"{part}:{index}".encode()).hexdigest()[:24]
            if name in catalog:
                continue
            _wrap_literal(para,name,number)
            added[name]={"field":None}
            number+=1
    return added


def _run_edge(node, offset):
    run = node.getparent()
    if run.tag != w("r"):
        raise ValueError("无法在该 Word 文字位置建立可编辑字段。")
    properties = run.find(w("rPr"))
    children = [item for item in run if item is not properties]
    position = children.index(node)
    left, right = children[:position], children[position+1:]
    value = node.text or ""
    if offset == 0:
        right.insert(0, node)
    elif offset == len(value):
        left.append(node)
    else:
        tail = deepcopy(node)
        node.text, tail.text = value[:offset], value[offset:]
        for item in (node, tail):
            item.set(f"{{{XML}}}space", "preserve")
        left.append(node)
        right.insert(0, tail)
    if not left:
        return run.getparent(), run.getparent().index(run)
    if not right:
        return run.getparent(), run.getparent().index(run) + 1
    suffix = etree.Element(w("r"), attrib=dict(run.attrib))
    if properties is not None:
        suffix.append(deepcopy(properties))
    suffix.extend(right)
    run.addnext(suffix)
    return run.getparent(), run.getparent().index(suffix)


def _mark(para, start, end, name, number):
    cursor = 0
    left, right = None, None
    for node in para.iter(w("t")):
        length = len(node.text or "")
        edge = cursor + length
        if cursor <= start < edge:
            left = (node, start - cursor)
        if cursor < end <= edge:
            right = (node, end - cursor)
        cursor = edge
    if not left or not right:
        raise ValueError("无法定位需要编辑的 Word 字段。")
    parent, offset = _run_edge(*right)
    last = etree.Element(w("bookmarkEnd"), {w("id"):str(number)})
    parent.insert(offset, last)
    parent, offset = _run_edge(*left)
    first = etree.Element(w("bookmarkStart"), {w("id"):str(number), w("name"):name})
    if last.getparent() is not parent:
        raise ValueError("该 Word 字段跨越多个内嵌结构，请在模板中将占位符放在同一处。")
    parent.insert(offset, first)
    return first, last


def _inside(first, last):
    for sibling in first.itersiblings():
        if sibling is last:
            break
        yield sibling


def _nodes(first, last):
    return [node for content in _inside(first, last) for node in content.iter(w("t"))]


def replace_mark(first, last, value):
    nodes = _nodes(first, last)
    if not nodes:
        run = etree.Element(w("r"))
        last.addprevious(run)
        nodes = [etree.SubElement(run, w("t"))]
    remaining = value
    for index, node in enumerate(nodes):
        count = len(node.text or "")
        written = remaining if index == len(nodes)-1 else remaining[:count]
        node.text = written
        node.set(f"{{{XML}}}space", "preserve")
        remaining = remaining[len(written):]


def write_marks(source, destination, parts):
    zip_update(source, destination, {name: xml_bytes(root) for name, root in parts.items()})


def build_draft(source, destination, values, prefix):
    parts = report_parts(source)
    number = _bookmark_number(parts)
    catalog = {}
    for root in parts.values():
        for para in root.iter(w("p")):
            if any(ancestor.tag == w("p") for ancestor in para.iterancestors()):
                continue
            matches = spans(para)
            if matches:
                for match in reversed(matches):
                    key = match[1]
                    name = f"{prefix}F{number}"
                    first, last = _mark(para, match.start(), match.end(), name, number)
                    replace_mark(first, last, values[key])
                    catalog[name] = {"field":key}
                    number += 1
                continue
            if _literal_text(para):
                name = f"{prefix}P{number}"
                _wrap_literal(para,name,number)
                catalog[name] = {"field":None}
                number += 1
    found={item["field"] for item in catalog.values() if item["field"]}
    if set(values) != found:
        raise ValueError("有部分占位符无法建立草稿编辑定位。")
    catalog.update(additional_text_marks(parts,catalog))
    write_marks(source, destination, parts)
    return catalog


def _outline_styles(path):
    with ZipFile(path) as archive:
        if "word/styles.xml" not in archive.namelist():
            return {}
        root = etree.fromstring(archive.read("word/styles.xml"), etree.XMLParser(resolve_entities=False,no_network=True))
    styles, bases = {}, {}
    for style in root.findall(w("style")):
        style_id=style.get(w("styleId"))
        name = style.find(w("name"))
        hint = style.find(f"{w('pPr')}/{w('outlineLvl')}")
        parent=style.find(w("basedOn"))
        if parent is not None:
            bases[style_id]=parent.get(w("val"))
        title = name.get(w("val"),"") if name is not None else ""
        heading = re.fullmatch(r"heading\s*([1-9])", title, re.I)
        if hint is not None and hint.get(w("val"),"").isdigit():
            level = int(hint.get(w("val")))
            styles[style_id]=level if level < 9 else None
        elif heading:
            styles[style_id]=int(heading[1])-1
    for style_id in bases:
        parent=style_id
        visited=set()
        while parent in bases and parent not in styles and parent not in visited:
            visited.add(parent)
            parent=bases[parent]
        if parent in styles:
            styles[style_id]=styles[parent]
    return styles


def _level(para, styles):
    prop = para.find(w("pPr"))
    if prop is None or any(node.tag == w("tc") for node in para.iterancestors()):
        return None
    outline = prop.find(w("outlineLvl"))
    if outline is not None and outline.get(w("val"),"").isdigit():
        level = int(outline.get(w("val")))
        return level if level < 9 else None
    style = prop.find(w("pStyle"))
    return styles.get(style.get(w("val"))) if style is not None else None


def _prep_heading(para, body):
    if para.getparent() is not body:
        return None
    value=re.sub(r"\s*\(continued\)$","",text(para).strip(),flags=re.I)
    if value.upper() in PREP_STATEMENTS:
        return 0,value.upper()
    note=re.fullmatch(r"([1-9]\d*)\s*(.+)",value)
    if note:
        for title in PREP_NOTES:
            if note[2].casefold()==title.casefold():
                return 0,f"{note[1]} {title}"
    if len(value)<95 and re.match(r"^\([a-z]\)[A-Z]",value) and not any(c in value for c in "%.;"):
        bold=any(node.get(w("val"),"1") not in ("0","false","off") for node in para.iter(w("b")))
        if bold:
            return 1,re.sub(r"^(\([a-z]\))",r"\1 ",value)
    return None


def section_layout(path, parts):
    styles = _outline_styles(path)
    sections, positions = [], {}
    heading_starts = set()
    for part_index, (name, root) in enumerate(parts.items()):
        is_body = name == "word/document.xml"
        body=root.find(w("body")) if is_body else None
        prep=body is not None and any(
            re.fullmatch(r"HARBOR EXAMPLE PARTNERS [IVXLCDM]+ L\.P\.",text(para).strip(),re.I)
            for para in body.findall(w("p"))[:15]
        )
        paras=list(root.iter(w("p")))
        levels={para:_level(para,styles) for para in paras} if is_body else {}
        boundaries={para for para in body.findall(w("p"))
                    if para.find(f"{w('pPr')}/{w('sectPr')}") is not None} if body is not None else set()
        section_breaks=bool(boundaries and not prep and not any(
            level is not None and text(para).strip() for para,level in levels.items()
        ))
        base = str(part_index)
        label = "正文（无标题段落）" if is_body else name.rsplit("/",1)[-1]
        labels = {"header":"页眉","footer":"页脚","footnotes":"脚注","endnotes":"尾注"}
        if not is_body:
            kind=re.match(r"[a-z]+",label)
            label=labels.get(kind[0],label) if kind else label
            label+=" · "+name.rsplit("/",1)[-1]
        initial={"id":base,"title":label,"parent":None,"depth":0}
        if section_breaks:
            initial.update(title="第 1 节",source="section-break")
        sections.append(initial)
        stack=[]
        seen_headings={}
        section_number=1
        unnamed=base
        for index, para in enumerate(paras):
            if section_breaks:
                positions[para]=unnamed
                if para in boundaries:
                    section_number+=1
                    unnamed=f"{base}.s{section_number}"
                    sections.append({"id":unnamed,"title":f"第 {section_number} 节","parent":None,"depth":0,
                                     "source":"section-break"})
                continue
            level=levels.get(para)
            title=text(para).strip()
            fallback=None
            if level is None and prep:
                fallback=_prep_heading(para,body)
                if fallback:
                    level,title=fallback
            if level is not None and title:
                while stack and stack[-1][0]>=level:
                    stack.pop()
                parent=stack[-1][1] if stack else None
                grouping=(parent,title)
                section=seen_headings.get(grouping) if fallback else None
                if not section:
                    section=f"{base}.{index}"
                    if fallback:
                        seen_headings[grouping]=section
                    sections.append({"id":section,"title":title[:200],"parent":parent,"depth":len(stack)})
                    heading_starts.add(para)
                stack.append((level,section))
            positions[para]=stack[-1][1] if stack else base
    return sections, positions, heading_starts


def locate_marks(parts, catalog, positions):
    found = defaultdict(list)
    for root in parts.values():
        ends = defaultdict(list)
        for end in root.iter(w("bookmarkEnd")):
            ends[end.get(w("id"))].append(end)
        for para in root.iter(w("p")):
            for first in para.iter(w("bookmarkStart")):
                if next(first.iterancestors(w("p")),None) is not para:
                    continue
                key=first.get(w("name"))
                if key not in catalog:
                    continue
                matching=ends.get(first.get(w("id")),[])
                if len(matching)!=1:
                    found[key].append(None)
                    continue
                last=matching[0]
                if first.getparent() is not last.getparent() or first.getparent().index(first)>=last.getparent().index(last):
                    found[key].append(None)
                    continue
                content=list(_inside(first,last))
                complicated=any(node.tag in (w("del"), w("ins"), w("br"), w("tab"), w("drawing"), w("fldChar"))
                                for child in content for node in child.iter())
                if complicated:
                    found[key].append(None)
                    continue
                value="".join(text(child) if child.tag!=w("t") else (child.text or "") for child in content)
                found[key].append({"first":first,"last":last,"text":value,"section":positions[para],
                                   "field":catalog[key]["field"]})
    return {key: matches[0] for key,matches in found.items() if len(matches)==1 and matches[0]}


def inspect_draft(path, catalog, *, additional_text=False):
    parts = report_parts(path)
    sections, positions, _ = section_layout(path, parts)
    if additional_text:
        catalog={**catalog,**additional_text_marks(parts,catalog)}
    return parts, locate_marks(parts, catalog, positions), sections
