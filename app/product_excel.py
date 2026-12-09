"""Workbook identity and downloads for the product workbench."""

from copy import copy
from datetime import date, datetime
from io import BytesIO
import re
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from template_data import create_input, input_sheet


KEYS = {
    "product_id": "Product ID", "report_type": "Report Type", "period_start": "Period Start",
    "period_end": "Period End", "template_id": "Template Version", "mode": "Mode",
}
PERIOD_KEYS = ("report_type", "period_start", "period_end", "mode")


def report_period(values, *, custom=False):
    if not isinstance(values, dict):
        raise ValueError("请填写报告期。")
    result = {key: values.get(key) for key in PERIOD_KEYS}
    kind = result["report_type"]
    if kind not in ("ANNUAL", "QUARTERLY", "INTERIM") and not (
        custom and isinstance(kind, str) and re.fullmatch(r"CUSTOM_[A-F0-9]{12}", kind)
    ):
        raise ValueError("报告类型须为 ANNUAL、QUARTERLY 或 INTERIM。")
    if result["mode"] not in ("TEST", "LIVE"):
        raise ValueError("请选择 TEST 或正式数据。")
    try:
        for key in ("period_start", "period_end"):
            value = result[key]
            if isinstance(value, datetime):
                value = value.date()
            result[key] = (value if isinstance(value, date) else date.fromisoformat(value)).isoformat()
    except (ValueError, TypeError) as error:
        raise ValueError("报告期使用 YYYY-MM-DD 格式。") from error
    if result["period_start"] > result["period_end"]:
        raise ValueError("报告期开始日期不能晚于结束日期。")
    return result


def workbook_identity(path, *, event=False):
    # The original upload is validated and archived verbatim.
    with path.open("rb") as file:
        with ZipFile(file) as archive:
            if sum(item.file_size for item in archive.infolist()) > 200 * 1024 * 1024:
                raise ValueError("Excel 解压后超过 200 MB。")
        book = load_workbook(file, read_only=True, data_only=True, keep_links=False)
        try:
            if "AFS_Meta" not in book.sheetnames:
                raise ValueError("缺少 AFS_Meta。请从产品台下载空表。")
            output = input_sheet(book)
            sheet = book["AFS_Meta"]
            keys = {**KEYS, "event_id": "Event ID"} if event else KEYS
            rows = list(sheet.iter_rows(min_row=2, max_row=len(keys)+1, max_col=2, values_only=True))
            if {row[0] for row in rows} != set(keys.values()):
                raise ValueError("AFS_Meta 表头已修改或有项目缺失。")
            entries = dict(rows)
            identity = {key: entries[label] for key, label in keys.items()}
            identity.update(report_period(identity, custom=event))
            if not isinstance(identity["product_id"], str) or not identity["product_id"].strip():
                raise ValueError("AFS_Meta 缺少 Product ID。")
            identity["product_id"] = identity["product_id"].strip().upper()
            if not isinstance(identity["template_id"], str) or not identity["template_id"]:
                raise ValueError("AFS_Meta 缺少 Template Version。")
            if (output["C1"].value != identity["template_id"] or
                    (output["E1"].value == "TEST") != (identity["mode"] == "TEST")):
                raise ValueError(f"AFS_Meta 与 {output.title} 的版本或 TEST 标记不一致。")
            return identity
        finally:
            book.close()


def stamp_workbook(workbook_bytes, identity, *, fields=None):
    book = load_workbook(BytesIO(workbook_bytes))
    sheet = input_sheet(book)
    sheet["C1"] = identity["template_id"]
    sheet["E1"].value = "TEST" if identity["mode"] == "TEST" else None
    columns = [("G","Data Period Start",18),("H","Data Period End",18),("I","Currency",11),("J","Unit",11)]
    if fields is not None:
        columns.extend([("K","Decimal Places",17),("L","Display Format",29)])
        for row in range(6,sheet.max_row+1):
            field=fields[sheet[f"A{row}"].value]
            sheet[f"K{row}"]=field.get("places",0) if field["kind"] in {"number","percentage"} else None
            sheet[f"L{row}"]=sheet[f"D{row}"].number_format
            for column in "GHIJKL":
                sheet[f"{column}{row}"].font=Font(name="Arial",size=10)
    for column, label, width in columns:
        sheet[f"{column}5"] = label
        sheet[f"{column}5"].font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        sheet[f"{column}5"].fill = copy(sheet["F5"].fill)
        sheet.column_dimensions[column].width = width
    for table in sheet.tables.values():
        if table.name == "AFS_Report_Data":
            from openpyxl.worksheet.table import TableColumn
            table.ref = f"A5:{columns[-1][0]}{sheet.max_row}"
            for index, (_, label, _) in enumerate(columns, 7):
                if index>len(table.tableColumns):
                    table.tableColumns.append(TableColumn(id=index, name=label))
            if table.autoFilter:
                table.autoFilter.ref = table.ref
    if "AFS_Meta" in book:
        del book["AFS_Meta"]
    meta = book.create_sheet("AFS_Meta")
    meta.append(["Key", "Value"])
    for key, label in KEYS.items():
        meta.append([label, identity[key]])
    if "event_id" in identity:
        meta.append(["Event ID", identity["event_id"]])
    style_table(meta, (23, 42))
    output = BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()


def blank_workbook(template, identity):
    base = BytesIO()
    fields=template["profile"]["fields"]
    create_input(base, template["id"], fields, test=identity["mode"] == "TEST")
    return stamp_workbook(base.getvalue(), identity, fields=fields)


def style_table(sheet, widths):
    for row in sheet:
        for cell in row:
            cell.font = Font(name="Arial",size=10)
    for cell in sheet[1]:
        cell.font = Font(name="Arial",size=10,bold=True,color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="64381D")
    for column, width in zip(sheet[1], widths):
        sheet.column_dimensions[column.column_letter].width = width
    sheet.freeze_panes = "A2"
    if sheet.max_row > 1:
        sheet.auto_filter.ref = sheet.dimensions


def audit_workbook(template, report=None):
    book = Workbook()
    fields = book.active
    fields.title = "Fields"
    fields.append(["Field ID", "Field Name", "Data Type", "Required", "Decimals", "Period", "Template Version", "Zero Display"])
    for key, field in template["profile"]["fields"].items():
        fields.append([key, field["name"], field["kind"], field["required"], field["places"],
                       field.get("period"), template["id"],
                       (field.get("dash","-") if field.get("zero_dash") else "0")
                       if field["kind"] in {"number","percentage"} else None])
    style_table(fields, (58, 59, 16, 12, 12, 20, 38, 14))
    rules = book.create_sheet("Check Rules")
    rules.append(["Rule ID", "Type", "Condition", "Left Expression", "Operator", "Right Expression",
                  "Required Field", "Tolerance", "Severity", "Template Version"])
    for rule in template["profile"]["rules"]:
        rules.append([rule.get(key) for key in
                      ("id", "kind", "when", "left", "operator", "right", "target", "tolerance", "severity")]
                     + [template["id"]])
    style_table(rules, (52, 16, 44, 48, 12, 48, 36, 14, 15, 38))
    if report is not None:
        result = book.create_sheet("Check Results")
        result.append(["Rule or Field", "Result", "Detail"])
        for item in report["results"] + report["integrity"]:
            result.append([item.get("rule") or item["field"], item["state"], item["detail"]])
        style_table(result, (56, 16, 72))
        data = book.create_sheet("Imported Values")
        data.append(["Field ID", "Value", "Display Value", "Source", "Data Period Start", "Data Period End",
                     "Currency", "Unit"])
        for key, value in report["typed_values"].items():
            details = report["details"].get(key, {})
            data.append([key, value, report["values"][key], report["evidence"].get(key),
                         *[details.get(k) for k in ("period_start", "period_end", "currency", "unit")]])
        style_table(data, (58, 32, 28, 62, 20, 20, 15, 15))
    for sheet in book:
        for row in sheet:
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    output = BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()
