"""Local Excel-to-Word report assembly and validation."""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from hashlib import sha256
from pathlib import Path
import re
from zipfile import ZipFile
from lxml import etree as ET
from openpyxl import load_workbook

WP = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SP = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"
OUTPUT = "AFS_Output"
START = 5
HEADERS = ("字段 ID", "报告位置", "项目", "当前值", "Word 定稿参照", "来源公式或位置", "配对状态", "复核凭据")
MARK = "yellow"
DASHES = {"-", "–", "—", "−"}
NS = {"w": WP}


def w(name):
    return f"{{{WP}}}{name}"


def x(name):
    return f"{{{SP}}}{name}"


def element(parent, namespace, tag_name, **values):
    node = ET.SubElement(parent, f"{{{namespace}}}{tag_name}")
    for key, value in values.items():
        node.set(key, str(value))
    return node


def document(path):
    with ZipFile(path) as z:
        return ET.fromstring(z.read("word/document.xml"))


def digest(path):
    return sha256(Path(path).read_bytes()).hexdigest()


def xml_bytes(node):
    return ET.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def zip_update(source, destination, replacements):
    if Path(source).resolve() == Path(destination).resolve():
        raise ValueError("输入和输出需要使用不同的文件。")
    with ZipFile(source) as before, ZipFile(destination, "w") as after:
        for info in before.infolist():
            after.writestr(info, replacements.pop(info.filename) if info.filename in replacements else before.read(info))
        for name, data in replacements.items():
            from zipfile import ZIP_DEFLATED
            after.writestr(name, data, compress_type=ZIP_DEFLATED)


def paragraphs(doc):
    main = doc.find(w("body"))
    locations = {(0, i, 0, 0): node for i, node in enumerate(main.findall(w("p")), 1)}
    for t, table in enumerate(main.findall(w("tbl")), 1):
        for r, row in enumerate(table.findall(w("tr")), 1):
            for c, cell in enumerate(row.findall(w("tc")), 1):
                for p, para in enumerate(cell.iter(w("p")), 1):
                    locations[(t, r, c, p)] = para
    return locations


def text(para):
    return "".join(n.text or "" for n in para.iter(w("t")))


def clean_numeric(s):
    return s.strip().replace("\u00a0", " ").replace("−", "-")


def pattern(s):
    original = clean_numeric(s)
    val = original.replace(",", "").replace("%", "").replace(" ", "")
    if original in DASHES:
        return Decimal(0), 0, False
    if val.startswith("(") and val.endswith(")"):
        val = "-" + val[1:-1]
    if not re.fullmatch(r"-?\d+(?:\.\d+)?", val):
        return None
    return Decimal(val), len(val.split(".")[1]) if "." in val else 0, "%" in original


def round_value(value, spec):
    return (Decimal(str(value)) * (100 if spec.get("percent") else 1)).quantize(
        Decimal(10) ** (-spec.get("places", 0)), rounding=ROUND_HALF_UP
    )


def display(value, spec):
    if spec["kind"] == "text":
        return str(value)
    amount = round_value(value, spec)
    if amount == 0 and spec.get("zero_dash"):
        return spec.get("dash", "-")
    fmt = f',.{spec["places"]}f' if spec.get("grouping") else f'.{spec["places"]}f'
    formatted = format(abs(amount), fmt)
    if spec.get("percent"):
        formatted += "%"
    if amount >= 0:
        return formatted
    return "(" + formatted + ")" if spec.get("parentheses") else "-" + formatted


def same_as_reference(value, spec):
    if value is None:
        return False
    if spec["kind"] == "text":
        return str(value).strip() == spec["reference"].strip()
    target = pattern(spec["reference"])
    try:
        return bool(target) and round_value(value, spec) == target[0]
    except (InvalidOperation, ValueError):
        return False


def write_cell(row, coordinate, value, formula=None):
    if value is None and formula is None:
        return
    cell = element(row, SP, "c", r=coordinate)
    if formula is not None:
        element(cell, SP, "f").text = formula
        if isinstance(value, str):
            cell.set("t", "e" if value in {"#REF!", "#DIV/0!", "#VALUE!", "#N/A", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"} else "str")
        if value is not None:
            element(cell, SP, "v").text = str(value)
    elif isinstance(value, (int, float, Decimal)):
        element(cell, SP, "v").text = str(value)
    else:
        cell.set("t", "inlineStr")
        t = element(element(cell, SP, "is"), SP, "t")
        t.set(f"{{{XML}}}space", "preserve")
        t.text = str(value)


def add_output(source, destination, config):
    """Append one OOXML worksheet, retaining every original worksheet part and its caches."""
    with ZipFile(source) as z:
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        relations = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        types = ET.fromstring(z.read("[Content_Types].xml"))
        members = set(z.namelist())
    sheets = workbook.find(x("sheets"))
    if any(s.get("name", "").casefold() == OUTPUT.casefold() for s in sheets):
        raise ValueError(f"工作簿已存在 {OUTPUT}。请在现有输出页维护数据。")
    seq = max(int(s.get("sheetId")) for s in sheets) + 1
    while f"xl/worksheets/sheet{seq}.xml" in members:
        seq += 1
    sid = max((int(s.get("Id")[3:]) for s in relations if re.fullmatch(r"rId\d+", s.get("Id", ""))), default=0) + 1
    sheetfile = f"xl/worksheets/sheet{seq}.xml"
    element(sheets, SP, "sheet", name=OUTPUT, sheetId=seq, **{f"{{{RELS}}}id": f"rId{sid}"})
    element(relations, PKG, "Relationship", Id=f"rId{sid}", Type=RELS+"/worksheet", Target=sheetfile.removeprefix("xl/"))
    element(types, CT, "Override", PartName="/"+sheetfile, ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")

    worksheet = ET.Element(x("worksheet"), nsmap={None: SP})
    end = START + len(config["fields"])
    element(worksheet, SP, "dimension", ref=f"A1:P{max(end, 10)}")
    views = element(worksheet, SP, "sheetViews")
    view = element(views, SP, "sheetView", workbookViewId=0)
    element(view, SP, "pane", ySplit=START, topLeftCell=f"A{START+1}", activePane="bottomLeft", state="frozen")
    element(view, SP, "selection", pane="bottomLeft", activeCell=f"D{START+1}", sqref=f"D{START+1}")
    columns = element(worksheet, SP, "cols")
    for i, width in enumerate((20, 22, 50, 22, 22, 54, 25, 58, 4, 44, 23, 23, 23, 23, 23, 23), 1):
        element(columns, SP, "col", min=i, max=i, width=width, customWidth=1)
    data = element(worksheet, SP, "sheetData")

    for i, items in enumerate((
        (("A", "AFS_Output"), ("B", config["id"]), ("C", config["period"])),
        (("A", "D 列是出稿值。先在 Excel 计算并保存，再导入网页。")),
        (("A", "待核项需填入经复核的数据，并在 H 列写明凭据或修正位置。")),
        (("A", "J:P 可补充投资明细行；各字段留空会保持原模板内容。"),),
        tuple(zip("ABCDEFGH", HEADERS)) + tuple(zip("JKLMNOP", ("投资明细新增行", "本期比例", "本期成本", "本期公允价值", "比较期比例", "比较期成本", "比较期公允价值"))),
    ), 1):
        if i in (2, 3):
            items = (items,)
        row = element(data, SP, "row", r=i)
        for col, value in items:
            write_cell(row, f"{col}{i}", value)

    for i, f in enumerate(config["fields"], START+1):
        row = element(data, SP, "row", r=i)
        items = (f["id"], f["location"], f["label"], f.get("cached"), f["reference"], f.get("source",""), f["initial"], None)
        for c, value in zip("ABCDEFGH", items):
            write_cell(row, f"{c}{i}", value, f.get("formula") if c=="D" else None)
    element(worksheet, SP, "autoFilter", ref=f"A{START}:H{end}")
    zip_update(source, destination, {
        "xl/workbook.xml": xml_bytes(workbook),
        "xl/_rels/workbook.xml.rels": xml_bytes(relations),
        "[Content_Types].xml": xml_bytes(types),
        sheetfile: xml_bytes(worksheet),
    })


def load_input(path, config):
    wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    records, issues, detail = {}, [], []
    try:
        if OUTPUT not in wb:
            raise ValueError("未找到 AFS_Output。请选择配对后的 Excel，或先下载样本底稿。")
        rows = wb[OUTPUT].iter_rows(min_row=1, max_col=16)
        header = next(rows)
        if header[1].value != config["id"] or str(header[2].value) != str(config["period"]):
            raise ValueError("Excel 标注的基金或报告期与当前模板配置不一致。")
        for row in rows:
            if not hasattr(row[0], "row") or row[0].row <= START:
                if not hasattr(row[9], "row") or row[9].row <= START:
                    continue
            key = row[0].value
            if key:
                if key in records:
                    raise ValueError(f"Excel 中重复的字段 ID {key}。")
                records[key] = (row[3], row[7].value)
            if row[9].value not in (None, ""):
                vals = [c.value for c in row[9:16]]
                if any(c.data_type == "e" for c in row[9:16]) or any(v is not None and not isinstance(v, (int,float)) for v in vals[1:]):
                    issues.append({"field":"SOI新增","location":f"{OUTPUT}!J{row[9].row}:P{row[9].row}","reason":"投资新增行的金额/比例需要是有效数字。"})
                else:
                    detail.append(vals)
        values = {}
        for spec in config["fields"]:
            key = spec["id"]
            cell, evidence = records.get(key,(None,None))
            value = cell.value if cell is not None else None
            loc = f"{OUTPUT}!{cell.coordinate}" if cell is not None and hasattr(cell,"coordinate") else OUTPUT
            reason = ""
            if value is None or (isinstance(value, str) and not value.strip()):
                reason = "缺少出稿值或公式缓存。"
            elif cell.data_type == "e":
                reason = f"Excel 公式错误 {value}。"
            elif spec["kind"] == "number" and (not isinstance(value,(int,float)) or isinstance(value,bool)):
                reason = "需要有效的 Excel 数值。"
            elif spec["initial"] in ("需复核","缺来源") and not (isinstance(evidence,str) and evidence.strip()):
                reason = "与 Word 参照存在差异或来源未齐，需在 Excel H 列填写可复核的依据。"
            if not reason:
                values[key] = display(value, spec)
            else:
                values[key] = spec["reference"] if value is None or cell.data_type=="e" or spec["kind"]=="number" and (not isinstance(value,(int,float)) or isinstance(value,bool)) else display(value,spec)
                issues.append({"field":key,"location":loc,"reason":reason})
        for rule in config.get("checks", []):
            keys=rule["fields"]
            if any(k not in records or not isinstance(records[k][0].value,(int,float)) for k in keys):
                continue
            actual=sum(Decimal(str(records[k][0].value))*Decimal(str(weight)) for k,weight in zip(keys,rule["weights"]))
            if rule.get("workbook_cell"):
                sheet,coord=rule["workbook_cell"]
                expected=wb[sheet][coord].value if sheet in wb else None
                if not isinstance(expected,(int,float)) or isinstance(expected,bool):
                    issues.append({"field":rule["name"],"location":rule["location"],"reason":"勾稽对照值缺失。"})
                    continue
                actual-=Decimal(str(expected))
            if abs(actual)>Decimal(str(rule["tolerance"])):
                issues.append({"field":rule["name"],"location":rule["location"],"reason":f"勾稽差额 {actual:,.2f}。"})
        return values, issues, detail
    finally:
        wb.close()


def clone_text_run(run, value, highlighted=False):
    result = ET.Element(w("r"), attrib=dict(run.attrib))
    p = run.find(w("rPr"))
    result.append(deepcopy(p) if p is not None else ET.Element(w("rPr")))
    if highlighted:
        prop = result.find(w("rPr"))
        old = prop.find(w("highlight"))
        if old is not None:
            prop.remove(old)
        element(prop, WP, "highlight", **{w("val"): MARK})
    for index, line in enumerate(str(value).split("\n")):
        if index:
            element(result, WP, "br")
        el = element(result, WP, "t", **{f"{{{XML}}}space": "preserve"})
        el.text = line
    return result


def replace_span(para, start, end, replacement, highlighted=False):
    if start == end:
        raise ValueError("空字段无法作为 Word 锚点。")
    spans, count = [], 0
    for node in para.iter(w("t")):
        original = node.text or ""
        edge = count + len(original)
        if max(start,count)<min(end,edge):
            spans.append((node,original,max(0,start-count),min(edge,end)-count))
        count = edge
    if not spans:
        raise ValueError("无法定位 Word 内字段。")
    first, original, left, first_end = spans[0]
    if len(spans)==1 and not highlighted and "\n" not in replacement:
        first.text = original[:left] + replacement + original[first_end:]
        first.set(f"{{{XML}}}space","preserve")
        return
    first.text = original[:left]
    run = first.getparent()
    parent = run.getparent()
    same_run = all(n.getparent()==run for n,*_ in spans)
    suffix = original[first_end:] if len(spans)==1 else ""
    for node,value,a,b in spans[1:]:
        if same_run:
            suffix += value[b:]
            node.text = value[:a]
        else:
            node.text = value[:a]+value[b:]
    index = parent.index(run)+1
    parent.insert(index, clone_text_run(run, replacement, highlighted))
    if suffix:
        parent.insert(index+1, clone_text_run(run,suffix))


def materialize_prose(draft, values):
    def replacement(match):
        key=match[1]
        if key not in values:
            raise ValueError(f"附注使用了未知字段 {key}。")
        return values[key]
    return re.sub(r"\{\{([A-Z0-9._-]+)\}\}", replacement, draft)


def render_docx(template, result, config, values, issues, prose, detail=()):
    doc = document(template)
    locations = paragraphs(doc)
    by_location=defaultdict(list)
    blocked={i["field"] for i in issues}
    for s in config["fields"]:
        by_location[tuple(s["path"])].append(s)
    overrides={k:v for k,v in prose.items() if k in config["prose"]}
    for loc in sorted(set(by_location) | {(0,int(key),0,0) for key in overrides}):
        p=locations.get(loc)
        if p is None:
            raise ValueError(f"Word 模板缺少已绑定位置 {loc}。")
        baseline=text(p)
        addr=str(loc[1])
        if loc[0]==0 and addr in overrides and overrides[addr]!=config["prose"][addr]["draft"]:
            frozen_tokens={s["id"] for s in by_location[loc]}
            actual_tokens=set(re.findall(r"\{\{([A-Z0-9._-]+)\}\}",overrides[addr]))
            if not frozen_tokens.issubset(actual_tokens):
                raise ValueError(f"附注段落 {addr} 缺少已绑定的 Excel 字段。")
            replace_span(p,0,len(baseline),materialize_prose(overrides[addr],values),bool(blocked & actual_tokens))
            continue
        for s in sorted(by_location[loc], key=lambda s:s["start"],reverse=True):
            a,b=s["start"],s["end"]
            if baseline[a:b]!=s["original"]:
                raise ValueError(f"模板字段 {s['id']} 的原位置已变化，请先重新绑定。")
            new=values[s["id"]]
            if new!=s["original"] or s["id"] in blocked:
                replace_span(p,a,b,new,s["id"] in blocked)
    if detail:
        append_details(doc, config.get("detail"), detail)
    if issues:
        main=doc.find(w("body"))
        first=next((p for p in main.findall(w("p")) if text(p).strip()),None)
        if first is not None:
            old=text(first)
            replace_span(first,0,len(old),"REVIEW DRAFT - UNRESOLVED SOURCE CHECKS\n"+old,True)
    zip_update(template,result,{"word/document.xml":xml_bytes(doc)})


def append_details(doc, route, detail):
    if not route:
        raise ValueError("此模板尚未绑定新增投资明细的位置。")
    all_tables=doc.find(w("body")).findall(w("tbl"))
    table=all_tables[route["table"]-1]
    rows=table.findall(w("tr"))
    anchor=rows[route["before"]-1]
    prototype=rows[route["prototype"]-1]
    for record in detail:
        row=deepcopy(prototype)
        for index, (cell,value) in enumerate(zip(row.findall(w("tc")),record)):
            paragraph=next(cell.iter(w("p")))
            old=text(paragraph)
            if index==0:
                new=str(value)
            elif value is None:
                new=""
            else:
                new=display(value,{"kind":"number","places":2 if index in (1,4) else 0,
                    "percent":index in (1,4),"grouping":True,"zero_dash":True,"parentheses":True})
            if old:
                replace_span(paragraph,0,len(old),new)
            else:
                element(element(paragraph,WP,"r"),WP,"t",**{f"{{{XML}}}space":"preserve"}).text=new
        table.insert(table.index(anchor),row)
