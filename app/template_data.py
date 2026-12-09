"""Excel interchange and template-scoped financial rules."""
import ast
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from numbers import Real
import operator
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.worksheet.table import Table, TableStyleInfo

from afs_engine import display
from template_word import FIELD_ID

HEADERS=("Field ID","Field Name","Data Type","Value","Source","Period")
INPUT_SHEET="input_data"
KINDS={"number":"Number","percentage":"Percentage","text":"Text","date":"Date"}
OPS={ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv}
COMPARATORS={ast.Eq:"==",ast.NotEq:"!=",ast.Gt:">",ast.GtE:">=",ast.Lt:"<",ast.LtE:"<="}


def input_sheet(book):
    if INPUT_SHEET not in book.sheetnames:
        raise ValueError("Excel 缺少 input_data。请使用从工作台下载的输入表。")
    return book[INPUT_SHEET]


def input_number_format(field):
    kind=field["kind"]
    if kind=="date":
        return "yyyy-mm-dd"
    if kind=="text":
        return "General"
    precision=field.get("places",0)
    digits="."+"0"*precision if precision else ""
    if kind=="percentage":
        positive="0"+digits+"%"
    else:
        positive=("#,##0" if field.get("grouping",True) else "0")+digits
    negative=f"({positive})" if field.get("parentheses",True) else "-"+positive
    zero=f';"{field.get("dash","-")}"' if field.get("zero_dash",False) else ""
    return f"{positive};{negative}{zero}"


def apply_rounded_zero_formats(sheet, fields):
    groups = defaultdict(list)
    for row in range(6, sheet.max_row + 1):
        field = fields[sheet[f"A{row}"].value]
        if field["kind"] in {"number", "percentage"}:
            digits = field.get("places", 0) + (2 if field["kind"] == "percentage" else 0)
            threshold = Decimal("0.5").scaleb(-digits)
            groups[threshold, _format(Decimal(0), field)].append(row)
    for number, ((threshold, caption), rows) in enumerate(groups.items(), 164):
        literal = '"' + caption.replace('"', '""') + '"'
        zero_format = NumberFormat(numFmtId=number, formatCode=";".join([literal] * 3))
        for start in range(0, len(rows), 200):
            batch = rows[start:start + 200]
            # Apply the display-only style to each value using a relative row reference.
            first = f"D{batch[0]}"
            rule = Rule(type="expression", dxf=DifferentialStyle(numFmt=zero_format),
                        formula=[f"AND(ISNUMBER({first}),ABS({first})<{threshold:f})"])
            sheet.conditional_formatting.add(" ".join(f"D{row}" for row in batch), rule)


def create_input(path,version,fields,values=None,test=False,sources=None):
    book=Workbook()
    sheet=book.active
    sheet.title=INPUT_SHEET
    sheet.append(["Report Input","Template Version",version,"Mode","TEST" if test else ""])
    sheet.append(["Fill Value using Excel formulas or validated inputs. Save with Excel before import."])
    sheet.append(["TEST values are copied from the reference Word and are for workflow testing." if test
                  else "Use the scanned Field IDs. Excel numbers must be stored as numbers."])
    sheet.append([])
    sheet.append(HEADERS)
    for key,field in fields.items():
        value=(values or {}).get(key)
        if isinstance(value,Decimal):
            value=float(value)
        sheet.append([key,field["name"],KINDS[field["kind"]],value,(sources or {}).get(key),field.get("period","")])
        value_cell=sheet[f"D{sheet.max_row}"]
        if isinstance(value,str) and value.startswith("="):
            value_cell.data_type="s"
        value_cell.number_format=input_number_format(field)
    apply_rounded_zero_formats(sheet,fields)
    if fields:
        table=Table(displayName="AFS_Report_Data",ref=f"A5:F{sheet.max_row}")
        table.tableStyleInfo=TableStyleInfo(name="TableStyleLight9",showRowStripes=True)
        sheet.add_table(table)
    for row in sheet:
        for cell in row:
            cell.font=Font(name="Arial",size=10)
    for column,width in zip("ABCDEF",(25,45,16,20,49,18)):
        sheet.column_dimensions[column].width=width
    sheet.column_dimensions.group("A","A",outline_level=1,hidden=False)
    sheet.freeze_panes="C6"
    sheet.sheet_view.showGridLines=False
    sheet["A1"].font=Font(name="Arial",size=14,bold=True,color="233B50")
    if test:
        sheet["E1"].fill=PatternFill("solid",fgColor="FBE4B9")
        sheet["E1"].font=Font(name="Arial",size=10,bold=True,color="613510")
    for cell in sheet["5:5"]:
        cell.font=Font(name="Arial",size=10,bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="233B50")
        cell.alignment=Alignment(vertical="center")
    sheet.row_dimensions[5].height=23
    if isinstance(path,(str,Path)):
        Path(path).parent.mkdir(parents=True,exist_ok=True)
    book.save(path)


def _identifier(node):
    if isinstance(node,ast.Name):
        return node.id
    if isinstance(node,ast.Attribute):
        return _identifier(node.value)+"."+node.attr
    raise ValueError("表达式中包含无效的 Field ID。")


def _expression(node,fields,values=None):
    if isinstance(node,(ast.Name,ast.Attribute)):
        field=_identifier(node)
        if field not in fields:
            raise ValueError(f"规则引用了未知字段 {field}。")
        if values is None:
            return None
        if field not in values:
            raise ValueError(f"{field} 未提供有效值。")
        return values[field]
    if isinstance(node,ast.Constant) and type(node.value) in (str,int,float):
        return node.value if isinstance(node.value,str) else Decimal(str(node.value))
    if isinstance(node,ast.UnaryOp) and isinstance(node.op,(ast.UAdd,ast.USub)):
        val=_expression(node.operand,fields,values)
        if values is None:
            return None
        return -val if isinstance(node.op,ast.USub) else +val
    if isinstance(node,ast.BinOp) and type(node.op) in OPS:
        left=_expression(node.left,fields,values)
        right=_expression(node.right,fields,values)
        return None if values is None else OPS[type(node.op)](left,right)
    raise ValueError("规则使用了不支持的表达式。可用 Field ID、常量、括号和加减乘除。")


def _parsed(value):
    if not isinstance(value,str) or not value.strip() or len(value)>1500:
        raise ValueError("请填写规则表达式，单个表达式最长 1,500 个字符。")
    try:
        return ast.parse(value.strip(),mode="eval").body
    except (SyntaxError, RecursionError) as error:
        raise ValueError("规则表达式有语法问题。") from error


def _compare(left,right,symbol,tolerance=Decimal(0)):
    if isinstance(left,Decimal) and isinstance(right,Decimal):
        diff=left-right
        if symbol=="==":return abs(diff)<=tolerance
        if symbol=="!=":return abs(diff)>tolerance
        if symbol==">":return diff>tolerance
        if symbol==">=":return diff>=-tolerance
        if symbol=="<":return diff<-tolerance
        if symbol=="<=":return diff<=tolerance
    if tolerance or type(left)!=type(right):
        raise ValueError("比较的字段类型或容差不匹配。")
    return {"==":operator.eq,"!=":operator.ne,">":operator.gt,">=":operator.ge,
            "<":operator.lt,"<=":operator.le}[symbol](left,right)


def _condition(expression,fields,values=None):
    node=_parsed(expression)
    if not isinstance(node,ast.Compare) or len(node.ops)!=1 or type(node.ops[0]) not in COMPARATORS:
        raise ValueError("条件应为一次比较，例如 BORROWINGS.CURRENT > 0。")
    left=_expression(node.left,fields,values)
    right=_expression(node.comparators[0],fields,values)
    return None if values is None else _compare(left,right,COMPARATORS[type(node.ops[0])])


def validate_profile(fields,rules):
    if len(rules)>200:
        raise ValueError("每个模板最多配置 200 条规则。")
    ids=set()
    for key,field in fields.items():
        if not re.fullmatch(FIELD_ID,key) or field.get("kind") not in KINDS:
            raise ValueError(f"无效的字段或类型：{key}。")
        if type(field.get("places",0)) is not int or not 0<=field.get("places",0)<=10:
            raise ValueError(f"{key} 的小数位应在 0 到 10 之间。")
        if type(field.get("required",True)) is not bool:
            raise ValueError(f"{key} 的必填设置有误。")
    for rule in rules:
        key=rule.get("id","")
        if not isinstance(key,str) or not key.strip() or len(key)>150 or key in ids:
            raise ValueError("规则名称为空、过长或重复。")
        ids.add(key)
        if rule.get("severity") not in ("block","warn"):
            raise ValueError(f"{key} 的严重程度有误。")
        if rule.get("when"):
            _condition(rule["when"],fields)
        if rule.get("kind")=="required":
            if rule.get("target") not in fields:
                raise ValueError(f"{key} 引用了未知的必填字段。")
            continue
        if rule.get("kind")!="reconcile" or rule.get("operator") not in COMPARATORS.values():
            raise ValueError(f"{key} 的勾稽比较有误。")
        try:
            tol=Decimal(str(rule.get("tolerance") or 0))
        except InvalidOperation as error:
            raise ValueError(f"{key} 的容差应为数字。") from error
        if not tol.is_finite() or tol<0:
            raise ValueError(f"{key} 的容差应为非负有限数字。")
        _expression(_parsed(rule.get("left")),fields)
        _expression(_parsed(rule.get("right")),fields)


def _describe(value):
    if isinstance(value,Decimal):
        return format(value,"f")
    return str(value)


def _rule_result(rule,fields,values):
    key=rule["id"]
    failure="BLOCK" if rule["severity"]=="block" else "WARN"
    try:
        if rule.get("when") and not _condition(rule["when"],fields,values):
            return {"rule":key,"state":"SKIP","detail":"条件不适用。"}
        if rule["kind"]=="required":
            target=rule["target"]
            is_present=target in values
            return {"rule":key,"state":"PASS" if is_present else failure,
                    "detail":"已提供 "+target if is_present else "条件满足，需填写 "+target}
        left=_expression(_parsed(rule["left"]),fields,values)
        right=_expression(_parsed(rule["right"]),fields,values)
        tol=Decimal(str(rule.get("tolerance") or 0))
        passed=_compare(left,right,rule["operator"],tol)
        detail=f"{_describe(left)} {rule['operator']} {_describe(right)}"
        if isinstance(left,Decimal) and isinstance(right,Decimal):
            detail+=f" · 差额 {_describe(left-right)} · 容差 {_describe(tol)}"
        return {"rule":key,"state":"PASS" if passed else failure,"detail":detail}
    except (ValueError,TypeError,ArithmeticError):
        try:
            # Required/condition errors already name the unavailable Field ID.
            raise
        except ValueError as error:
            detail=str(error)
        except ArithmeticError:
            detail="公式无法计算，请核对分母和输入值。"
        except TypeError:
            detail="公式参与字段的类型不一致。"
        return {"rule":key,"state":failure,"detail":detail}


def _convert(value,kind):
    if kind in ("number","percentage"):
        if isinstance(value,bool) or not isinstance(value,Real):
            raise ValueError("需要 Excel 数字，百分比也应保存为数值。")
        number=Decimal(str(value))
        if not number.is_finite():
            raise ValueError("数值无效。")
        return number
    if kind=="date":
        if isinstance(value,datetime):
            return value.date()
        if isinstance(value,date):
            return value
        raise ValueError("需要 Excel 日期单元格。")
    if not isinstance(value,str):
        raise ValueError("需要 Excel 文本单元格。")
    return value


def _format(value,field):
    kind=field["kind"]
    if kind=="text":
        return value
    if kind=="date":
        return value.isoformat()
    spec={"kind":"number","percent":kind=="percentage","places":field.get("places",0),
          "grouping":field.get("grouping",True),"parentheses":field.get("parentheses",True),
          "zero_dash":field.get("zero_dash",False),"dash":field.get("dash","-")}
    return display(value,spec)


def validate_input(path,version,profile):
    fields,rules=profile["fields"],profile["rules"]
    validate_profile(fields,rules)
    try:
        with ZipFile(path) as archive:
            if sum(item.file_size for item in archive.infolist())>200*1024*1024:
                raise ValueError("Excel 解压后超过 200 MB。")
        book=load_workbook(path,read_only=True,data_only=True,keep_links=False)
    except BadZipFile as error:
        raise ValueError("请选择有效的 .xlsx 工作簿。") from error
    typed,visible,evidence,integrity,details={}, {}, {}, [], {}
    records,field_states={},{}
    try:
        sheet=input_sheet(book)
        if sheet["C1"].value!=version:
            raise ValueError("Excel 的模板版本与当前 Word 不符。")
        if sheet["A5"].value!="Field ID" or sheet["D5"].value!="Value":
            raise ValueError(f"{sheet.title} 的 Field ID 或 Value 列已改变。")
        test=sheet["E1"].value=="TEST"
        has_details=tuple(sheet[f"{col}5"].value for col in "GHIJ")==(
            "Data Period Start","Data Period End","Currency","Unit")
        for number,row in enumerate(sheet.iter_rows(min_row=6,max_col=10 if has_details else 5),6):
            key=row[0].value
            if not key:
                if row[3].value is not None:
                    integrity.append({"field":f"A{number}","state":"BLOCK","unmatched_row":number,
                                      "detail":"值缺少 Field ID。"})
                continue
            if not isinstance(key,str) or key not in fields:
                integrity.append({"field":str(key),"state":"WARN","unmatched_row":number,
                                  "detail":"当前 Word 模板没有这条 Field ID。"})
            elif key in records:
                field_states[key]="invalid"
                integrity.append({"field":key,"state":"BLOCK","detail":f"Excel 第 {number} 行的 Field ID 重复。"})
            else:
                records[key]=row
        for key,field in fields.items():
            row=records.get(key)
            cell,source=(row[3],row[4].value) if row else (None,None)
            value=cell.value if cell is not None else None
            if value is None or (isinstance(value,str) and not value.strip()):
                visible[key]=""
                field_states.setdefault(key,"missing")
                if field.get("required",True):
                    integrity.append({"field":key,"state":"BLOCK","detail":"必填字段为空或 Excel 尚未保存计算结果。"})
                continue
            if cell.data_type=="e":
                integrity.append({"field":key,"state":"BLOCK","detail":f"Excel 公式错误 {value}。"})
                visible[key]=""
                field_states[key]="invalid"
                continue
            try:
                typed[key]=_convert(value,field["kind"])
                visible[key]=_format(typed[key],field)
                evidence[key]=str(source) if source is not None else ""
                if has_details:
                    facts=dict(zip(("period_start","period_end","currency","unit"),
                                   (item.value for item in row[6:10])))
                    details[key]={name:(item.date().isoformat() if isinstance(item,datetime)
                                        else str(item)) for name,item in facts.items() if item is not None}
                field_states.setdefault(key,"matched")
            except (ValueError,InvalidOperation) as error:
                typed.pop(key,None)
                visible[key]=""
                field_states[key]="invalid"
                integrity.append({"field":key,"state":"BLOCK","detail":str(error)})
    finally:
        book.close()
    results=[_rule_result(rule,fields,typed) for rule in rules]
    blocking=sum(x["state"]=="BLOCK" for x in (*integrity,*results))
    warnings=sum(x["state"]=="WARN" for x in (*integrity,*results))
    return {"test":test,"values":visible,"typed_values":{key:str(value) for key,value in typed.items()},
            "details":details,"evidence":evidence,"integrity":integrity,"results":results,
            "field_states":field_states,
            "blocking":blocking,"warnings":warnings,"provided":len(typed),"expected":len(fields)}
