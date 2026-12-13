from __future__ import annotations

import copy
import hashlib
import io
import os
import posixpath
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path


WORKSPACE = Path(__file__).resolve().parent
SOURCE = WORKSPACE / "Copy Of Automation Budget (1) 1.xlsx"
OUTPUT = WORKSPACE / "Copy Of Automation Budget (1) 1 - Recommendations Below Pivot.xlsx"
STYLES_PART = "xl/styles.xml"
WORKBOOK_PART = "xl/workbook.xml"
WORKBOOK_RELS_PART = "xl/_rels/workbook.xml.rels"
DASHBOARD_SHEET_NAME = "Copy of NEW bUDGET"
PIVOT_VARIANCE_FIELD = " Variance"
PIVOT_VARIANCE_PERCENT_FIELD = "% of varince"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

MONTHS = (
    "JAN",
    "FEB",
    "MAR",
    "APR",
    "MAY",
    "JUN",
    "JUL",
    "AUG",
    "SEP",
    "OCT",
    "NOV",
    "DEC",
)

BANDS = (1, 2, 3, 4, 5)

EXPENSE_ROWS = {
    "Employee Cost": 7,
    "Other Exp": 8,
    "Consultancy Expenses": 9,
    "Conference Expenses": 10,
    "Domestic Travel Cost": 11,
    "Foreign Travel Cost": 12,
}
PANEL_TITLE_ROW = 22
PANEL_HEADER_ROW = 23
PANEL_FIRST_ROW = 24
MONTH_PROMPT = "Select exactly one month in the MONTH slicer"
PANEL_ROWS = {
    expense: PANEL_FIRST_ROW + index
    for index, expense in enumerate(EXPENSE_ROWS)
}

# The source pivot uses this spelling for Conference Expenses.
COMBINATIONS = (
    ("Fixed Cost", "Employee Cost", "Employee Cost"),
    ("Semi-Variable Cost", "Employee Cost", "Employee Cost"),
    ("Variable Cost", "Employee Cost", "Employee Cost"),
    ("Fixed Cost", "Other Exp", "Other Exp"),
    ("Semi-Variable Cost", "Other Exp", "Other Exp"),
    ("Variable Cost", "Other Exp", "Other Exp"),
    ("Semi-Variable Cost", "Consultancy Expenses", "Consultancy Expenses"),
    ("Variable Cost", "Consultancy Expenses", "Consultancy Expenses"),
    ("Variable Cost", "Conferance Expenses", "Conference Expenses"),
    ("Variable Cost", "Domestic Travel Cost", "Domestic Travel Cost"),
    ("Variable Cost", "Foreign Travel Cost", "Foreign Travel Cost"),
)

NEGATIVE_COMMENTS = {
    "JAN": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Monitor spending closely, identify the main causes of the overspend, and take steps to prevent it from increasing.",
        "Overspending is significant. Review the expense details with the cost center owner and agree on corrective actions.",
        "Overspending is severe. Investigate the main drivers and implement immediate spending controls. Variance: {amount}.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "FEB": (
        "Monitor {classification} expenses and avoid over spending.",
        "Overspending is increasing in {classification}; review the main expenses and control discretionary costs.",
        "Review {classification} expenses with the cost center owner and agree on corrective actions.",
        "Variance: {amount}. Overspending in {classification} is severe; investigate the main drivers and take immediate corrective action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "MAR": (
        "Monitor {classification} expenses and avoid over spending.",
        "Overspending is increasing in {classification}; review the main expenses and control discretionary costs.",
        "Review {classification} expenses with the cost center owner and agree on corrective actions.",
        "Variance: {amount}. Investigate the main drivers of {classification} overspending and take immediate corrective action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "APR": (
        "Keep a close watch on {classification} expenses to avoid further overspending.",
        "Overspending in {classification} is noticeable; identify key cost drivers and control discretionary spending.",
        "Review {classification} expenses with the cost center owner and agree on corrective steps.",
        "Variance: {amount}. Investigate the causes of {classification} overspending and apply prompt controls.",
        "Actual expenses have substantially exceeded budget by {amount}. Investigate the cost center's {classification} spending.",
    ),
    "MAY": (
        "Keep {classification} spending under close watch and avoid additional overspending.",
        "Review the main {classification} cost drivers and limit avoidable expenses.",
        "Discuss {classification} overspending with the cost center owner and agree on corrective actions.",
        "Variance: {amount}. Investigate the significant {classification} overspend and act promptly.",
        "Actual expenses exceed the budget by {amount}. Investigate the cost center's {classification} spending.",
    ),
    "JUN": (
        "Watch {classification} expenses closely to keep the overrun from growing.",
        "Check the main {classification} cost drivers and reduce avoidable spending.",
        "Work with the cost center owner to address {classification} overspending and agree on follow-up actions.",
        "Variance: {amount}. Review the {classification} overrun promptly, identify its causes, and apply corrective measures.",
        "Actual costs exceed budget by {amount}. Investigate the cost center's {classification} spending.",
    ),
    "JUL": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Review {classification} expenses and limit avoidable spending before the overrun grows.",
        "Discuss {classification} overspending with the cost center owner and agree on corrective actions.",
        "Variance: {amount}. Investigate the drivers of {classification} overspending and act promptly.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "AUG": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Identify the main {classification} cost drivers and reduce non-essential spending.",
        "Review {classification} overruns with the cost center owner and set clear corrective actions.",
        "Variance: {amount}. Investigate the reasons for {classification} overspending and take timely action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "SEP": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Check {classification} expenses for avoidable costs and prevent the overrun from widening.",
        "Work with the cost center owner to address {classification} overspending and track corrective steps.",
        "Variance: {amount}. Review the {classification} overspend, identify its drivers, and follow through on corrective actions.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "OCT": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Review {classification} spending and address avoidable costs before the variance grows.",
        "Discuss {classification} overspending with the cost center owner and agree on timely corrective steps.",
        "Variance: {amount}. Investigate the key causes of {classification} overspending and take corrective action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "NOV": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Review {classification} expenses and identify practical ways to reduce avoidable spending.",
        "Address {classification} overspending with the cost center owner and monitor agreed corrective actions.",
        "Variance: {amount}. Investigate the main {classification} cost drivers and take prompt corrective action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
    "DEC": (
        "Monitor expenses and avoid over spending in {classification}.",
        "Check {classification} spending for avoidable costs and prevent further budget pressure.",
        "Review {classification} overspending with the cost center owner and follow through on corrective actions.",
        "Variance: {amount}. Investigate the causes of the {classification} overrun and take timely action.",
        "Actual exp are substantially exceeded budget. Conduct a detailed investigation for the cost center. {classification} variance: {amount}.",
    ),
}

POSITIVE_COMMENTS = {
    "JAN": (
        "Good control of {classification} expenses; continue monitoring.",
        "{classification} spending is below budget; maintain cost control while meeting planned needs.",
        "Strong savings in {classification}; confirm essential operations aren't affected.",
        "Spending is substantially below budget for {classification}; review the forecast and adjust future budgets if needed.",
        "Check whether {classification} costs are delayed or missing before treating the underspend as savings.",
    ),
    "FEB": (
        "Good control of {classification} expenses; continue monitoring.",
        "{classification} spending is below budget; maintain cost control while meeting planned needs.",
        "Strong savings in {classification}; confirm planned work and essential services aren't affected.",
        "{classification} spending is substantially under budget; check that planned costs aren't delayed or missing.",
        "Spending is far below the {classification} budget; investigate delayed work or missing expenses before counting this as savings.",
    ),
    "MAR": (
        "The {classification} variance is favorable; keep monitoring expenses to sustain budget discipline.",
        "{classification} spending is below plan; maintain controls while completing planned work.",
        "A strong favorable variance in {classification}; confirm essential activities remain funded.",
        "{classification} spending is well below plan; validate the forecast and check for deferred costs.",
        "The favorable {classification} variance is substantial; verify timing and expense completeness before treating it as savings.",
    ),
    "APR": (
        "The {classification} result is favorable; continue monitoring expenses.",
        "{classification} spending is below budget; maintain controls while meeting planned needs.",
        "The positive variance in {classification} is strong; ensure essential work remains supported.",
        "{classification} expenses are well below plan; review forecasts for delayed or omitted costs.",
        "The {classification} variance is unusually favorable; verify expense timing and completeness before recognizing savings.",
    ),
    "MAY": (
        "{classification} spending is slightly below budget; continue monitoring it.",
        "{classification} costs are tracking below budget; maintain discipline while meeting planned needs.",
        "{classification} is showing strong savings; make sure essential work remains on track.",
        "{classification} spending is far below plan; check whether any costs have been delayed.",
        "Review the substantial favorable {classification} variance for delayed or unrecorded expenses before treating it as savings.",
    ),
    "JUN": (
        "A small favorable result in {classification}; keep monitoring spending.",
        "Maintain {classification} cost discipline while ensuring planned needs are met.",
        "Good savings in {classification}; confirm planned work remains on track.",
        "{classification} actuals are well below budget; review whether timing changes affected spending.",
        "The {classification} underspend is exceptionally high; verify timing and expense completeness before counting it as savings.",
    ),
    "JUL": (
        "{classification} spending is slightly under budget; keep it on track with regular monitoring.",
        "{classification} costs are below plan; continue careful spending while meeting planned needs.",
        "Favorable savings in {classification}; make sure essential work remains supported.",
        "{classification} spending is well below budget; check whether costs have been delayed.",
        "The {classification} underspend is exceptionally high; verify that expenses are complete and plans are on schedule.",
    ),
    "AUG": (
        "{classification} expenses are slightly below budget; continue checking them regularly.",
        "Keep {classification} spending controlled while ensuring planned needs are met.",
        "The favorable {classification} variance is strong; confirm essential work remains on schedule.",
        "{classification} expenses are substantially below plan; check for delayed spending or changed requirements.",
        "Review the unusually favorable {classification} variance for delayed or missing expenses before treating it as savings.",
    ),
    "SEP": (
        "A modest favorable {classification} variance; keep spending aligned with plan.",
        "{classification} costs remain below budget; maintain controls while delivering planned work.",
        "Healthy savings in {classification}; confirm planned activities remain on track.",
        "{classification} spending is well below estimate; check the forecast for deferred costs.",
        "The {classification} underspend is exceptionally favorable; verify planned work and cost postings before calling it savings.",
    ),
    "OCT": (
        "{classification} spending is slightly below plan; keep it under regular review.",
        "Maintain effective controls on {classification} costs while meeting planned requirements.",
        "The favorable {classification} variance is notable; ensure key activities remain supported.",
        "{classification} spending is considerably below budget; review whether timing or plans have changed.",
        "Verify the substantial {classification} underspend for delayed or unrecorded expenses before treating it as savings.",
    ),
    "NOV": (
        "{classification} spending is modestly below budget; continue monitoring it.",
        "Keep {classification} costs within plan while ensuring scheduled needs are covered.",
        "A strong favorable result for {classification}; confirm planned work remains on track.",
        "{classification} spending is much lower than budget; check whether costs have shifted or been delayed.",
        "Validate the unusually favorable {classification} variance against plans and expense postings before treating it as savings.",
    ),
    "DEC": (
        "{classification} expenses are slightly below plan; keep them under review.",
        "Maintain {classification} spending discipline while meeting essential requirements.",
        "A favorable {classification} variance shows good control; ensure planned activities remain supported.",
        "{classification} costs are well below budget; review whether any spending has shifted into a later period.",
        "The {classification} underspend is exceptionally large; verify all planned costs and postings before treating it as savings.",
    ),
}

VARIABLE_EMPLOYEE_SPECIAL = {
    month: (
        "The cost can be controlled by taking precaution measures for Variable Cost "
        "Employee Cost. Variance: {amount}."
    )
    for month in MONTHS
}
VARIABLE_EMPLOYEE_SPECIAL["MAY"] = (
    "Preventive steps can help bring Variable Cost Employee Cost under control. "
    "Variance: {amount}."
)
VARIABLE_EMPLOYEE_SPECIAL["JUN"] = (
    "Use precautionary measures to control Variable Cost Employee Cost. "
    "Variance: {amount}."
)


def qname(local_name: str) -> str:
    return f"{{{MAIN_NS}}}{local_name}"


def column_name(column_number: int) -> str:
    letters = ""
    while column_number:
        column_number, remainder = divmod(column_number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def register_xml_namespaces(xml_bytes: bytes) -> None:
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        ET.register_namespace(prefix, uri)


def dashboard_sheet_part(archive: zipfile.ZipFile) -> str:
    workbook = ET.fromstring(archive.read(WORKBOOK_PART))
    relationships = ET.fromstring(archive.read(WORKBOOK_RELS_PART))
    targets = {
        relationship.attrib["Id"]: relationship.attrib["Target"]
        for relationship in relationships.findall(f"{{{PKG_REL_NS}}}Relationship")
        if relationship.attrib.get("TargetMode") != "External"
    }

    sheets = workbook.find(qname("sheets"))
    if sheets is None:
        raise ValueError("Workbook does not contain any worksheets.")
    visible_sheets = [
        sheet
        for sheet in sheets.findall(qname("sheet"))
        if sheet.attrib.get("state", "visible") == "visible"
    ]
    dashboard = next(
        (
            sheet
            for sheet in visible_sheets
            if sheet.attrib.get("name") == DASHBOARD_SHEET_NAME
        ),
        visible_sheets[0] if visible_sheets else None,
    )
    if dashboard is None:
        raise ValueError("Workbook does not contain a visible dashboard worksheet.")

    relationship_id = dashboard.attrib.get(f"{{{DOC_REL_NS}}}id")
    if relationship_id not in targets:
        raise ValueError("Cannot resolve the dashboard worksheet relationship.")
    target = targets[relationship_id].replace("\\", "/")
    part = (
        posixpath.normpath(target.lstrip("/"))
        if target.startswith("/")
        else posixpath.normpath(posixpath.join("xl", target))
    )
    if part not in archive.namelist():
        raise ValueError(f"Dashboard worksheet part is missing: {part}")
    return part


def selected_month_count(archive: zipfile.ZipFile) -> int:
    for part in archive.namelist():
        if not part.startswith("xl/slicerCaches/") or not part.endswith(".xml"):
            continue
        root = ET.fromstring(archive.read(part))
        if root.attrib.get("sourceName") != "MONTH":
            continue
        items = [
            item
            for item in root.iter()
            if item.tag.rsplit("}", 1)[-1] == "i"
        ]
        if not items or any("s" not in item.attrib for item in items):
            raise ValueError("Month slicer does not contain explicit selection states.")
        if any(item.attrib["s"] not in {"0", "1"} for item in items):
            raise ValueError("Month slicer contains an invalid selection state.")
        return sum(item.attrib["s"] == "1" for item in items)
    raise ValueError("Workbook does not contain a MONTH slicer cache.")


def serialize_xml(root: ET.Element, original_xml: bytes) -> bytes:
    root_namespaces: dict[str, str] = {}
    root_started = False
    for event, value in ET.iterparse(
        io.BytesIO(original_xml), events=("start-ns", "start")
    ):
        if event == "start":
            root_started = True
            break
        if not root_started:
            prefix, uri = value
            root_namespaces[prefix] = uri

    serialized = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    declaration_end = serialized.find(b"?>")
    root_start = serialized.find(b"<", declaration_end + 2)
    start_end = serialized.find(b">", root_start)
    if declaration_end < 0 or root_start < 0 or start_end < 0:
        raise ValueError("Serialized XML has no root element.")

    root_tag = serialized[root_start:start_end]
    missing = {
        prefix: uri
        for prefix, uri in root_namespaces.items()
        if f'xmlns:{prefix}='.encode("utf-8") not in root_tag
        and not (prefix == "" and b"xmlns=" in root_tag)
    }
    if not missing:
        return serialized

    declarations = b"".join(
        (
            f' xmlns:{prefix}="{uri}"'
            if prefix
            else f' xmlns="{uri}"'
        ).encode("utf-8")
        for prefix, uri in missing.items()
    )
    return serialized[:start_end] + declarations + serialized[start_end:]


def add_or_get_row(sheet_data: ET.Element, row_number: int) -> ET.Element:
    row_tag = qname("row")
    for row in sheet_data.findall(row_tag):
        current = int(row.attrib["r"])
        if current == row_number:
            return row
        if current > row_number:
            new_row = ET.Element(row_tag, {"r": str(row_number)})
            sheet_data.insert(list(sheet_data).index(row), new_row)
            return new_row
    return ET.SubElement(sheet_data, row_tag, {"r": str(row_number)})


def set_cell(
    sheet_data: ET.Element,
    address: str,
    *,
    value: str | None = None,
    formula: str | None = None,
    style_id: int | None = None,
    result_type: str | None = None,
    cached_value: str | None = None,
) -> None:
    row_number = int("".join(character for character in address if character.isdigit()))
    row = add_or_get_row(sheet_data, row_number)
    cell_tag = qname("c")
    cell = row.find(f"{cell_tag}[@r='{address}']")
    if cell is None:
        cell = ET.Element(cell_tag, {"r": address})
        target_column = "".join(
            character for character in address if character.isalpha()
        )
        target_index = 0
        for index, existing in enumerate(row.findall(cell_tag)):
            existing_column = "".join(
                character for character in existing.attrib["r"] if character.isalpha()
            )
            if len(existing_column) < len(target_column) or (
                len(existing_column) == len(target_column)
                and existing_column < target_column
            ):
                target_index = index + 1
        row.insert(target_index, cell)

    cell.attrib.pop("t", None)
    if style_id is not None:
        cell.set("s", str(style_id))
    if formula is not None:
        for child in list(cell):
            cell.remove(child)
        formula_node = cell.find(qname("f"))
        if formula_node is None:
            formula_node = ET.SubElement(cell, qname("f"))
        formula_node.text = formula.lstrip("=")
        if result_type is not None:
            cell.set("t", result_type)
        value_node = cell.find(qname("v"))
        if value_node is None:
            value_node = ET.SubElement(cell, qname("v"))
        value_node.text = cached_value if cached_value is not None else ""
        return

    for child in list(cell):
        cell.remove(child)
    if value is not None:
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, qname("is"))
        text = ET.SubElement(inline, qname("t"))
        if value != value.strip():
            text.set(f"{{{XML_NS}}}space", "preserve")
        text.text = value


def add_wrapped_style(styles: ET.Element, base_style_id: int, alignment: dict[str, str]) -> int:
    cell_xfs = styles.find(qname("cellXfs"))
    if cell_xfs is None:
        raise ValueError("Workbook styles do not contain cellXfs.")
    base_style = cell_xfs[base_style_id]
    new_style = copy.deepcopy(base_style)
    new_style.set("applyAlignment", "1")
    alignment_node = new_style.find(qname("alignment"))
    if alignment_node is None:
        alignment_node = ET.SubElement(new_style, qname("alignment"))
    for key, value in alignment.items():
        alignment_node.set(key, value)
    cell_xfs.append(new_style)
    cell_xfs.set("count", str(len(cell_xfs)))
    return len(cell_xfs) - 1


def add_color_dxf(styles: ET.Element, color: str) -> int:
    dxfs = styles.find(qname("dxfs"))
    if dxfs is None:
        dxfs = ET.SubElement(styles, qname("dxfs"))
        for tag_name in ("tableStyles", "colors", "extLst"):
            following = styles.find(qname(tag_name))
            if following is not None:
                styles.remove(dxfs)
                styles.insert(list(styles).index(following), dxfs)
                break
    dxf = ET.SubElement(dxfs, qname("dxf"))
    font = ET.SubElement(dxf, qname("font"))
    ET.SubElement(font, qname("color"), {"rgb": color})
    dxfs.set("count", str(len(dxfs)))
    return len(dxfs) - 1


def update_columns(sheet: ET.Element, last_helper_column: int) -> None:
    cols = sheet.find(qname("cols"))
    if cols is None:
        cols = ET.Element(qname("cols"))
        sheet.insert(list(sheet).index(sheet.find(qname("sheetData"))), cols)

    definitions: dict[int, dict[str, str]] = {}
    for col in list(cols):
        start = int(col.attrib["min"])
        end = int(col.attrib["max"])
        for column in range(start, end + 1):
            definitions[column] = {
                key: value
                for key, value in col.attrib.items()
                if key not in {"min", "max"}
            }

    for column in range(15, last_helper_column + 1):
        definitions[column] = {
            **definitions.get(column, {}),
            "hidden": "1",
            "width": "2",
            "customWidth": "1",
        }

    for child in list(cols):
        cols.remove(child)
    ordered = sorted(definitions)
    index = 0
    while index < len(ordered):
        start = ordered[index]
        attrs = definitions[start]
        end = start
        index += 1
        while (
            index < len(ordered)
            and ordered[index] == end + 1
            and definitions[ordered[index]] == attrs
        ):
            end = ordered[index]
            index += 1
        ET.SubElement(
            cols,
            qname("col"),
            {"min": str(start), "max": str(end), **attrs},
        )


def add_merge(sheet: ET.Element, reference: str) -> None:
    merge_cells = sheet.find(qname("mergeCells"))
    if merge_cells is None:
        merge_cells = ET.Element(qname("mergeCells"))
        sheet_data = sheet.find(qname("sheetData"))
        insert_at = list(sheet).index(sheet_data) + 1
        sheet.insert(insert_at, merge_cells)
    if not any(item.attrib.get("ref") == reference for item in merge_cells):
        ET.SubElement(merge_cells, qname("mergeCell"), {"ref": reference})
    merge_cells.set("count", str(len(merge_cells)))


def comment_lookup_rows() -> list[tuple[str, str]]:
    rows = []
    for month in MONTHS:
        for sign, comments in (
            ("N", NEGATIVE_COMMENTS[month]),
            ("P", POSITIVE_COMMENTS[month]),
        ):
            for band, comment in zip(BANDS, comments):
                rows.append((f"{month}|{sign}|{band}", comment))
    return rows


def special_comment_rows() -> list[tuple[str, str]]:
    return [(month, VARIABLE_EMPLOYEE_SPECIAL[month]) for month in MONTHS]


def month_selector_formula() -> str:
    checks = [
        f'IFERROR(GETPIVOTDATA("{PIVOT_VARIANCE_FIELD}",$B$6,"MONTH","{month}"),"")'
        for month in MONTHS
    ]
    month_choice = f'IF(ISNUMBER({checks[-1]}),"{MONTHS[-1]}","")'
    for month, check in reversed(tuple(zip(MONTHS[:-1], checks[:-1]))):
        month_choice = f'IF(ISNUMBER({check}),"{month}",{month_choice})'
    return f'=IF(COUNT({",".join(checks)})=1,{month_choice},"")'


def lookup_comment_formula(
    month_ref: str,
    sign: str,
    band_formula: str,
    classification: str,
    amount_formula: str | None,
) -> str:
    key = f'{month_ref}&"|{sign}|"&{band_formula}'
    lookup = (
        f'IFERROR(INDEX($P$3:$P$122,'
        f'MATCH({key},$O$3:$O$122,0)),"")'
    )
    text = f'SUBSTITUTE({lookup},"{{classification}}","{classification}")'
    if amount_formula is not None:
        text = f'SUBSTITUTE({text},"{{amount}}",{amount_formula})'
    return text


def _insert_formula_cell(
    sheet_data: ET.Element,
    row: int,
    column: int,
    formula: str,
    style_id: int | None = None,
    result_type: str | None = None,
) -> None:
    set_cell(
        sheet_data,
        f"{column_name(column)}{row}",
        formula=formula,
        style_id=style_id,
        result_type=result_type,
    )


def add_box_and_helpers(
    sheet: ET.Element,
    styles: ET.Element,
    initial_month_count: int,
) -> None:
    sheet_data = sheet.find(qname("sheetData"))
    if sheet_data is None:
        raise ValueError("Worksheet is missing sheetData.")

    title_style = add_wrapped_style(
        styles, 6, {"horizontal": "center", "vertical": "center", "wrapText": "1"}
    )
    header_style = add_wrapped_style(
        styles, 6, {"horizontal": "left", "vertical": "center", "wrapText": "1"}
    )
    body_style = add_wrapped_style(
        styles, 11, {"vertical": "center", "wrapText": "1"}
    )
    comment_style = add_wrapped_style(
        styles, 11, {"vertical": "top", "wrapText": "1"}
    )
    red_dxf = add_color_dxf(styles, "FFFF0000")
    blue_dxf = add_color_dxf(styles, "FF0070C0")

    set_cell(
        sheet_data,
        f"A{PANEL_TITLE_ROW}",
        value="Expense-wise Recommendations",
        style_id=title_style,
    )
    set_cell(sheet_data, f"A{PANEL_HEADER_ROW}", value="Expense Head", style_id=header_style)
    set_cell(sheet_data, f"B{PANEL_HEADER_ROW}", value="Comment", style_id=header_style)
    add_merge(sheet, f"A{PANEL_TITLE_ROW}:H{PANEL_TITLE_ROW}")
    add_merge(sheet, f"B{PANEL_HEADER_ROW}:H{PANEL_HEADER_ROW}")
    for expense, row in PANEL_ROWS.items():
        set_cell(sheet_data, f"A{row}", value=expense, style_id=body_style)
        for column in range(2, 9):
            set_cell(
                sheet_data,
                f"{column_name(column)}{row}",
                value=None,
                style_id=comment_style,
            )
        add_merge(sheet, f"B{row}:H{row}")

    lookup_rows = comment_lookup_rows()
    for offset, (key, comment) in enumerate(lookup_rows, start=3):
        set_cell(sheet_data, f"O{offset}", value=key)
        set_cell(sheet_data, f"P{offset}", value=comment)
    for offset, (month, comment) in enumerate(special_comment_rows(), start=124):
        set_cell(sheet_data, f"O{offset}", value=month)
        set_cell(sheet_data, f"P{offset}", value=comment)
    _insert_formula_cell(
        sheet_data, 1, 15, month_selector_formula(), result_type="str"
    )

    helper_start = 19
    combination_helpers: dict[tuple[str, str], dict[str, str]] = {}
    status_by_expense: dict[str, list[str]] = {
        expense: [] for expense in EXPENSE_ROWS
    }

    for index, (classification, cost_head, expense) in enumerate(COMBINATIONS):
        base = helper_start + index * 5
        variance_col = base
        percentage_col = base + 1
        negative_col = base + 2
        positive_col = base + 3
        status_col = base + 4
        row = EXPENSE_ROWS[expense]

        variance_ref = f"${column_name(variance_col)}${row}"
        percentage_ref = f"${column_name(percentage_col)}${row}"
        status_ref = f"${column_name(status_col)}${row}"
        variance_formula = (
            f'=IF($O$1="","",IFERROR(GETPIVOTDATA("{PIVOT_VARIANCE_FIELD}",$B$6,'
            f'"Classification of Cost","{classification}",'
            f'"Cost Head","{cost_head}","MONTH",$O$1),0))'
        )
        percentage_formula = (
            f'=IF($O$1="","",IFERROR(GETPIVOTDATA("{PIVOT_VARIANCE_PERCENT_FIELD}",$B$6,'
            f'"Classification of Cost","{classification}",'
            f'"Cost Head","{cost_head}","MONTH",$O$1),0))'
        )
        status_formula = (
            f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
            f'NOT(ISNUMBER({percentage_ref}))),0,'
            f'SIGN({variance_ref})*ROUND(ABS({percentage_ref})*100,0))'
        )
        if classification == "Variable Cost" and cost_head == "Other Exp":
            status_formula = (
                f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
                f'NOT(ISNUMBER({percentage_ref}))),0,'
                f'IF({variance_ref}>0,0,'
                f'SIGN({variance_ref})*ROUND(ABS({percentage_ref})*100,0)))'
            )

        _insert_formula_cell(sheet_data, row, variance_col, variance_formula)
        _insert_formula_cell(sheet_data, row, percentage_col, percentage_formula)
        _insert_formula_cell(sheet_data, row, status_col, status_formula)
        _insert_formula_cell(
            sheet_data,
            row,
            negative_col,
            build_comment_formula(
                variance_ref,
                percentage_ref,
                status_ref,
                classification,
                cost_head,
                negative=True,
            ),
            comment_style,
            "str",
        )
        _insert_formula_cell(
            sheet_data,
            row,
            positive_col,
            build_comment_formula(
                variance_ref,
                percentage_ref,
                status_ref,
                classification,
                cost_head,
                negative=False,
            ),
            comment_style,
            "str",
        )

        combination_helpers[(classification, expense)] = {
            "negative": f"${column_name(negative_col)}${row}",
            "positive": f"${column_name(positive_col)}${row}",
            "status": status_ref,
        }
        status_by_expense[expense].append(status_ref)

    for expense, row in PANEL_ROWS.items():
        comment_refs = []
        for classification, cost_head, combination_expense in COMBINATIONS:
            if combination_expense == expense:
                helper = combination_helpers[(classification, expense)]
                comment_refs.extend((helper["negative"], helper["positive"]))
        combined = ",".join(comment_refs)
        formula = (
            f'=IF($O$1="","{MONTH_PROMPT}",'
            f'TEXTJOIN(CHAR(10),TRUE,{combined}))'
            if row == PANEL_FIRST_ROW
            else f'=IF($O$1="","",TEXTJOIN(CHAR(10),TRUE,{combined}))'
        )
        set_cell(
            sheet_data,
            f"B{row}",
            formula=formula,
            style_id=comment_style,
            result_type="str",
            cached_value=(
                MONTH_PROMPT
                if row == PANEL_FIRST_ROW and initial_month_count != 1
                else None
            ),
        )

    add_variance_formatting(sheet, status_by_expense, red_dxf, blue_dxf)
    update_columns(sheet, helper_start + len(COMBINATIONS) * 5 - 1)

    dimension = sheet.find(qname("dimension"))
    if dimension is not None:
        dimension.set("ref", "A1:BU135")

    for row_number in range(PANEL_TITLE_ROW, max(PANEL_ROWS.values()) + 1):
        row = add_or_get_row(sheet_data, row_number)
        if row_number == PANEL_TITLE_ROW:
            row.set("ht", "24")
        elif row_number == PANEL_HEADER_ROW:
            row.set("ht", "22")
        else:
            row.set("ht", "72")
            row.set("customHeight", "1")


def build_comment_formula(
    variance_ref: str,
    percentage_ref: str,
    status_ref: str,
    classification: str,
    cost_head: str,
    *,
    negative: bool,
) -> str:
    percentage = f'ROUND(ABS({percentage_ref})*100,0)'
    band = (
        f'IF({percentage}<=25,1,IF({percentage}<=50,2,'
        f'IF({percentage}<=75,3,IF({percentage}<=100,4,5))))'
    )
    amount = f'TEXT(ROUND({variance_ref},0),"#,##0;-#,##0")'
    lookup = lookup_comment_formula(
        "$O$1", "N" if negative else "P", band, classification, amount if negative else None
    )

    if negative:
        if classification == "Variable Cost" and cost_head == "Employee Cost":
            special_lookup = (
                'IFERROR(INDEX($P$124:$P$135,'
                'MATCH($O$1,$O$124:$O$135,0)),"")'
            )
            special = (
                f'SUBSTITUTE({special_lookup},"{{amount}}",{amount})'
            )
            return (
                f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
                f'NOT(ISNUMBER({percentage_ref})),{variance_ref}>=0),"",'
                f'IF({status_ref}<=-101,{special},""))'
            )
        return (
            f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
            f'NOT(ISNUMBER({percentage_ref})),{variance_ref}>=0),"",{lookup})'
        )

    if classification == "Variable Cost" and cost_head == "Other Exp":
        return (
            f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
            f'NOT(ISNUMBER({percentage_ref})),{variance_ref}<=0),"","")'
        )
    return (
        f'=IF(OR($O$1="",NOT(ISNUMBER({variance_ref})),'
        f'NOT(ISNUMBER({percentage_ref})),{variance_ref}<=0),"",{lookup})'
    )


def add_variance_formatting(
    sheet: ET.Element,
    status_by_expense: dict[str, list[str]],
    red_dxf: int,
    blue_dxf: int,
) -> None:
    priority = 1
    for expense, row in PANEL_ROWS.items():
        conditional = ET.Element(
            qname("conditionalFormatting"), {"sqref": f"B{row}:H{row}"}
        )
        statuses = status_by_expense[expense]
        red_condition = "OR(" + ",".join(f"{cell}<=-101" for cell in statuses) + ")"
        blue_condition = "OR(" + ",".join(f"{cell}>=51" for cell in statuses) + ")"
        red_rule = ET.SubElement(
            conditional,
            qname("cfRule"),
            {
                "type": "expression",
                "dxfId": str(red_dxf),
                "priority": str(priority),
                "stopIfTrue": "1",
            },
        )
        ET.SubElement(red_rule, qname("formula")).text = red_condition
        priority += 1
        blue_rule = ET.SubElement(
            conditional,
            qname("cfRule"),
            {
                "type": "expression",
                "dxfId": str(blue_dxf),
                "priority": str(priority),
            },
        )
        ET.SubElement(blue_rule, qname("formula")).text = (
            f"AND(NOT({red_condition}),{blue_condition})"
        )
        priority += 1
        existing = sheet.findall(qname("conditionalFormatting"))
        sheet_data = sheet.find(qname("sheetData"))
        insert_at = list(sheet).index(sheet_data) + 1
        merge_cells = sheet.find(qname("mergeCells"))
        if merge_cells is not None:
            insert_at = list(sheet).index(merge_cells) + 1
        if existing:
            insert_at = max(insert_at, list(sheet).index(existing[-1]) + 1)
        ext_list = sheet.find(qname("extLst"))
        if ext_list is not None:
            insert_at = min(insert_at, list(sheet).index(ext_list))
        sheet.insert(insert_at, conditional)


def patch_workbook(source: Path, destination: Path) -> None:
    temp_handle, temp_name = tempfile.mkstemp(
        prefix="budget-recommendations-", suffix=".xlsx", dir=destination.parent
    )
    os.close(temp_handle)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(source, "r") as source_zip:
            sheet_part = dashboard_sheet_part(source_zip)
            sheet_bytes = source_zip.read(sheet_part)
            styles_bytes = source_zip.read(STYLES_PART)
            workbook_bytes = source_zip.read(WORKBOOK_PART)

            for payload in (sheet_bytes, styles_bytes, workbook_bytes):
                register_xml_namespaces(payload)

            sheet = ET.fromstring(sheet_bytes)
            styles = ET.fromstring(styles_bytes)
            workbook = ET.fromstring(workbook_bytes)

            add_box_and_helpers(sheet, styles, selected_month_count(source_zip))
            calc_pr = workbook.find(qname("calcPr"))
            if calc_pr is None:
                calc_pr = ET.Element(qname("calcPr"))
                anchor = workbook.find(qname("definedNames"))
                if anchor is None:
                    anchor = workbook.find(qname("externalReferences"))
                if anchor is None:
                    anchor = workbook.find(qname("sheets"))
                workbook.insert(list(workbook).index(anchor) + 1, calc_pr)
            calc_pr.set("calcMode", "auto")
            calc_pr.set("fullCalcOnLoad", "1")
            calc_pr.set("forceFullCalc", "1")

            replacements = {
                sheet_part: serialize_xml(sheet, sheet_bytes),
                STYLES_PART: serialize_xml(styles, styles_bytes),
                WORKBOOK_PART: serialize_xml(workbook, workbook_bytes),
            }
            with zipfile.ZipFile(temp_path, "w") as result_zip:
                for item in source_zip.infolist():
                    result_zip.writestr(
                        item,
                        replacements.get(item.filename, source_zip.read(item.filename)),
                    )

        with zipfile.ZipFile(temp_path, "r") as check_zip:
            bad_member = check_zip.testzip()
            if bad_member is not None:
                raise zipfile.BadZipFile(f"Corrupt workbook part: {bad_member}")
            ET.fromstring(check_zip.read(sheet_part))
            ET.fromstring(check_zip.read(STYLES_PART))
            ET.fromstring(check_zip.read(WORKBOOK_PART))

        os.replace(temp_path, destination)
    finally:
        if temp_path.exists():
            temp_path.unlink()


def is_prior_generated_output(source: Path, output: Path) -> bool:
    if not output.is_file():
        return False
    with zipfile.ZipFile(source, "r") as source_zip, zipfile.ZipFile(
        output, "r"
    ) as output_zip:
        if set(source_zip.namelist()) != set(output_zip.namelist()):
            return False
        sheet_part = dashboard_sheet_part(source_zip)
        modified_parts = {sheet_part, STYLES_PART, WORKBOOK_PART}
        if any(
            source_zip.read(part) != output_zip.read(part)
            for part in source_zip.namelist()
            if part not in modified_parts
        ):
            return False

        sheet = ET.fromstring(output_zip.read(sheet_part))
        title_cell = sheet.find(
            f".//{qname('sheetData')}/{qname('row')}/{qname('c')}[@r='A{PANEL_TITLE_ROW}']"
        )
        title_text = (
            title_cell.findtext(f"{qname('is')}/{qname('t')}")
            if title_cell is not None
            else None
        )
        return title_text == "Expense-wise Recommendations"


def main() -> None:
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Source workbook not found: {SOURCE}")
    if OUTPUT.exists():
        source_hash = hashlib.sha256(SOURCE.read_bytes()).digest()
        output_hash = hashlib.sha256(OUTPUT.read_bytes()).digest()
        if source_hash != output_hash and not is_prior_generated_output(SOURCE, OUTPUT):
            raise FileExistsError(
                f"Refusing to overwrite a modified output workbook: {OUTPUT}"
            )
    patch_workbook(SOURCE, OUTPUT)
    print(f"Created recommendation workbook: {OUTPUT}")
    print("The original workbook was not modified.")


if __name__ == "__main__":
    main()
