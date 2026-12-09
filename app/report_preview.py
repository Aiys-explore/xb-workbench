"""Project saved Word content into chapters and semantic tables for the web reader."""

import re

from afs_engine import w
from draft_word import additional_text_marks, locate_marks, section_layout
from template_word import report_parts


OMIT = {w(name) for name in ("pPr", "rPr", "del", "moveFrom", "delText", "instrText", "drawing", "pict")}
WRAPPERS = {w(name) for name in ("sdt", "sdtContent", "customXml", "ins", "moveTo", "footnote", "endnote")}
AMOUNT = re.compile(r"(?:[−–—-]|(?:US\$|\$)?\s*[-−]?\(?\d[\d,]*(?:\.\d+)?%?\)?)\Z")
YEAR = re.compile(r"(?:19|20)\d{2}\Z")
AMOUNT_LABEL = re.compile(r"(?:[A-Z]{2,3}\$|USD|EUR|HKD|GBP|JPY|SGD|CNY|AUD|[−–—-]{2,})\Z")


def children_of(root, tag_names):
    tags = {w(tag) for tag in tag_names}
    for child in root:
        if child.tag in tags:
            yield child
        elif child.tag in WRAPPERS:
            yield from children_of(child, tag_names)


def content(block):
    return "".join(item["text"] for item in block.get("items", ()))


def paragraph(para, anchors):
    items = []
    active = None
    def emit(value, *, start=False, bold=False, script=None):
        item = {"text":value}
        if active:
            item.update(tag=active[0], field=active[1])
        if bold:
            item["bold"] = True
        if script:
            item["script"] = script
        if not start and items:
            prior = items[-1]
            if all(prior.get(key)==item.get(key) for key in ("tag","field","bold","script")):
                prior["text"] += value
                return
        items.append(item)

    def visit(parent, bold=False, script=None):
        nonlocal active
        for child in parent:
            tag=child.tag
            if tag in OMIT:
                continue
            if tag==w("bookmarkStart") and child in anchors:
                active=anchors[child]
                if active[1]:
                    emit("",start=True)
            elif tag==w("bookmarkEnd") and active and active[2] is child:
                active=None
            elif tag==w("r"):
                props=child.find(w("rPr"))
                strong=props.find(w("b")) if props is not None else None
                vertical=props.find(w("vertAlign")) if props is not None else None
                visit(child,strong is not None and strong.get(w("val"),"1") not in ("false","0","off"),
                      vertical.get(w("val")) if vertical is not None else None)
            elif tag==w("t"):
                emit(child.text or "",bold=bold,script=script)
            elif tag==w("tab"):
                emit(" ",bold=bold,script=script)
            elif tag==w("cr") or tag==w("br") and child.get(w("type")) not in ("page","column"):
                emit("\n")
            elif tag!=w("br"):
                visit(child,bold,script)

    visit(para)
    # A styled field can start with an empty item before its formatted text.
    for index in range(len(items)-1,-1,-1):
        item=items[index]
        if not item["text"] and (not item.get("tag") or
           index+1<len(items) and items[index+1].get("tag")==item["tag"]):
            items.pop(index)
    alignment=para.find(f"{w('pPr')}/{w('jc')}")
    align=alignment.get(w("val")) if alignment is not None else None
    return {"type":"paragraph","items":items,"align":align if align in ("center","right") else None}


def visible(block):
    return block["type"]=="table" or content(block).strip() or any(item.get("field") for item in block["items"])


def property_value(node, prop, key, default=None):
    value=node.find(f"{w(prop)}/{w(key)}")
    return value.get(w("val"),default) if value is not None else default


def count_value(node, prop, key, default=0):
    value=property_value(node,prop,key)
    return int(value) if value and value.isdigit() else default


def cell_entry(blocks, span=1):
    words=[content(item).strip() for item in blocks if content(item).strip()]
    numeric=bool(words) and all(AMOUNT.fullmatch(value) or AMOUNT_LABEL.fullmatch(value) for value in words)
    return {"blocks":blocks,"cols":span,"rows":1,"numeric":numeric}


def table_rows(node, anchors):
    grid=node.find(w("tblGrid"))
    columns=len(grid.findall(w("gridCol"))) if grid is not None else 0
    rows, above = [], {}
    for index, tr in enumerate(children_of(node, ("tr",))):
        row, ongoing = [], {}
        left=count_value(tr,"trPr","gridBefore")
        if left:
            row.append(cell_entry([],left))
        for tc in children_of(tr, ("tc",)):
            width=max(1,count_value(tc,"tcPr","gridSpan",1))
            prop=tc.find(f"{w('tcPr')}/{w('vMerge')}")
            merge=prop.get(w("val"),"continue") if prop is not None else None
            previous=above.get(left)
            if merge=="continue" and previous is not None and previous["cols"]==width:
                previous["rows"]+=1
                ongoing[left]=previous
            else:
                blocks=[convert(item, anchors) for item in children_of(tc, ("p","tbl"))]
                entry=cell_entry(blocks,width)
                row.append(entry)
                if merge in ("restart","continue"):
                    ongoing[left]=entry
            left+=width
        tail=count_value(tr,"trPr","gridAfter")
        if tail:
            row.append(cell_entry([],tail))
        columns=max(columns,left+tail)
        prop=tr.find(f"{w('trPr')}/{w('tblHeader')}")
        header=prop is not None and prop.get(w("val"),"1") not in ("0","false","off")
        if index==0 and not header:
            text_cells=[content(block).strip() for cell in row for block in cell["blocks"]]
            header=any(YEAR.fullmatch(item) for item in text_cells)
        rows.append({"cells":row,"header":header,"merged":bool(above or ongoing)})
        above=ongoing
    return rows,columns


def aligned_lines(cells):
    """Use Word's per-column paragraph positions when every amount column is a stack."""
    if not cells or any(cell["cols"]!=1 for cell in cells):
        return []
    groups=[cell["blocks"] for cell in cells]
    if any(item["type"]!="paragraph" for group in groups for item in group):
        return []
    label, *rest=groups
    populated=[group for group in rest if any(visible(item) for item in group)]
    if len(label)<2 or not populated:
        return []
    if not all(2<=len(group)<=len(label) and all(
        not content(item).strip() or AMOUNT.fullmatch(content(item).strip()) for item in group
    ) for group in populated):
        return []
    return [[cell_entry([group[index]] if index<len(group) else []) for group in groups]
            for index in range(len(label))]


def convert(node, anchors):
    if node.tag==w("p"):
        return paragraph(node,anchors)
    raw,columns=table_rows(node,anchors)
    rows=[]
    for row in raw:
        cells=row["cells"]
        if not row["header"] and not row["merged"]:
            lines=aligned_lines(cells)
            if lines:
                rows.extend({"cells":line,"header":False} for line in lines
                            if any(visible(item) for cell in line for item in cell["blocks"]))
                continue
            if not any(visible(item) for cell in cells for item in cell["blocks"]):
                continue
        rows.append({"cells":cells,"header":row["header"]})
    return {"type":"table","rows":rows,"columns":columns}


def report_view(path, catalog=None):
    parts=report_parts(path)
    sections,positions,headings=section_layout(path,parts)
    catalog={**catalog,**additional_text_marks(parts,catalog)} if catalog else {}
    marks=locate_marks(parts,catalog,positions)
    anchors={item["first"]:(key,catalog[key]["field"],item["last"]) for key,item in marks.items()}
    by_id={item["id"]:{**item,"blocks":[]} for item in sections}
    main=parts["word/document.xml"].find(w("body"))
    roots=[main]+[part for name,part in parts.items() if name!="word/document.xml"]
    part_ids={part:str(index) for index,part in enumerate(parts.values())}
    ordered={}
    for root in roots:
        base=part_ids[root.getparent()] if root is main else part_ids[root]
        include_headings=any(item["id"].startswith(base+".") for item in sections)
        if root is main and not by_id[base].get("source"):
            by_id[base]["title"]="报告前置内容" if include_headings else "报告正文"
        for node in children_of(root, ("p","tbl")):
            para=node if node.tag==w("p") else next(node.iter(w("p")),None)
            section=by_id[positions.get(para,base)]
            block=convert(node,anchors)
            if node in headings:
                section["heading"]=block
                ordered[section["id"]]=section
            elif visible(block) and (block["type"]!="table" or block["rows"]):
                section["blocks"].append(block)
                ordered[section["id"]]=section
    return {"sections":list(ordered.values())}
