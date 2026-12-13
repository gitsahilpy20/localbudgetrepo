from __future__ import annotations

import posixpath
import re
import tkinter as tk
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from dataclasses import dataclass, replace, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import main as rules
from forecast import open_forecast


WORKBOOK_PATH = Path(__file__).resolve().with_name(
    "Copy Of Automation Budget (1) 1.xlsx"
)
ALL_MONTHS = "All months"
ALL_COST_CENTERS = "All cost centers"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKBOOK_PART = "xl/workbook.xml"
WORKBOOK_RELS_PART = "xl/_rels/workbook.xml.rels"
SHARED_STRINGS_PART = "xl/sharedStrings.xml"
PIVOT_CACHE_PART = "xl/pivotCache/pivotCacheDefinition1.xml"
PIVOT_RECORDS_PART = "xl/pivotCache/pivotCacheRecords1.xml"
REQUIRED_FIELDS = (
    "CostCenter",
    "MONTH",
    "Classification of Cost",
    "Cost Head",
    "Budget Amount",
    "Actual Amount",
)
KNOWN_CLASSIFICATIONS = frozenset(
    classification for classification, _, _ in rules.COMBINATIONS
)
EXPENSE_BY_COST_HEAD = {
    cost_head: expense for _, cost_head, expense in rules.COMBINATIONS
}
UNCLASSIFIED_CLASSIFICATION = "Unclassified"

ExpenseKey = tuple[str, str, str, str]
CostCenterData = dict[ExpenseKey, tuple[Decimal, Decimal]]
ActualAmountData = dict[ExpenseKey, Decimal]
DISPLAY_INR = "INR"
DISPLAY_MILLIONS = "MILLIONS"


def _expense_for_cost_head(cost_head: str) -> str:
    return EXPENSE_BY_COST_HEAD.get(cost_head, cost_head)


def _normalize_classification(classification: str | None) -> str:
    value = (classification or "").strip()
    if value in KNOWN_CLASSIFICATIONS:
        return value
    if value:
        return f"{UNCLASSIFIED_CLASSIFICATION}: {value}"
    return UNCLASSIFIED_CLASSIFICATION


def _expense_names(pivot_data: PivotData) -> tuple[str, ...]:
    known_expenses = tuple(rules.EXPENSE_ROWS)
    extra_expenses = sorted(
        {
            expense
            for _, _, _, expense in pivot_data.totals
            if expense not in rules.EXPENSE_ROWS
        }
    )
    return (*known_expenses, *extra_expenses)


def _recommendation_group_key(
    classification: str, expense: str
) -> tuple[str, str]:
    if classification in KNOWN_CLASSIFICATIONS:
        return expense, ""
    return expense, classification


@dataclass(frozen=True)
class PivotData:
    totals: CostCenterData
    months: tuple[str, ...]
    cost_centers: tuple[str, ...]
    actual_amounts: ActualAmountData = field(default_factory=dict)


@dataclass(frozen=True)
class VarianceDriver:
    month: str
    cost_center: str
    variance: Decimal


@dataclass(frozen=True)
class Recommendation:
    expense: str
    classifications: tuple[str, ...]
    variance: Decimal
    variance_ratio: Decimal | None
    comment: str
    highlight: str | None
    comment_highlight: str | None


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _cache_value(record: ET.Element, field: ET.Element, field_index: int) -> str | None:
    values = list(record)
    if field_index >= len(values):
        raise ValueError(f"Pivot-cache record is missing field index {field_index}.")

    value_node = values[field_index]
    value_kind = _local_name(value_node.tag)
    if value_kind == "m":
        return None

    value = value_node.get("v")
    if value is None:
        raise ValueError(f"Pivot-cache value has no value attribute: {value_node.tag}.")

    if value_kind == "x":
        shared_items = field.find(f"{{{MAIN_NS}}}sharedItems")
        if shared_items is None:
            raise ValueError("A pivot-cache shared-item reference has no shared items.")
        items = list(shared_items)
        try:
            shared_item = items[int(value)]
        except (ValueError, IndexError) as exc:
            raise ValueError(f"Invalid pivot-cache shared-item index: {value}.") from exc
        value = shared_item.get("v", shared_item.text)
        if value is None:
            raise ValueError("A pivot-cache shared item contains no value.")

    return value


def _decimal_value(value: str | None, field_name: str, record_number: int) -> Decimal:
    if value is None:
        raise ValueError(
            f"Data record {record_number} has no value for {field_name}."
        )
    try:
        amount = Decimal(value.replace(",", "").strip())
    except InvalidOperation as exc:
        raise ValueError(
            f"Data record {record_number} has an invalid {field_name}: {value!r}."
        ) from exc
    if not amount.is_finite():
        raise ValueError(
            f"Data record {record_number} has a non-finite {field_name}."
        )
    return amount


def _worksheet_parts(archive: zipfile.ZipFile) -> tuple[tuple[str, str], ...]:
    workbook_root = ET.fromstring(archive.read(WORKBOOK_PART))
    relationships_root = ET.fromstring(archive.read(WORKBOOK_RELS_PART))
    relationships = {
        relationship.get("Id"): relationship.get("Target")
        for relationship in relationships_root.findall(
            f"{{{PKG_REL_NS}}}Relationship"
        )
    }

    sheets: list[tuple[str, str]] = []
    for sheet in workbook_root.findall(
        f"{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"
    ):
        relationship_id = sheet.get(f"{{{DOC_REL_NS}}}id")
        target = relationships.get(relationship_id)
        if not target:
            raise ValueError(
                f"Worksheet {sheet.get('name')!r} has no workbook relationship."
            )
        part = (
            target.lstrip("/")
            if target.startswith("/")
            else posixpath.normpath(posixpath.join("xl", target))
        )
        sheets.append((sheet.get("name", ""), part))
    if not sheets:
        raise ValueError("The workbook contains no worksheets.")
    return tuple(sheets)


def list_worksheet_names(workbook_path: Path) -> tuple[str, ...]:
    with zipfile.ZipFile(workbook_path) as archive:
        return tuple(name for name, _ in _worksheet_parts(archive))


def _column_index(reference: str) -> int:
    match = re.match(r"([A-Z]+)", reference.upper())
    if match is None:
        raise ValueError(f"Invalid worksheet cell reference: {reference!r}.")
    column = 0
    for character in match.group(1):
        column = column * 26 + ord(character) - ord("A") + 1
    return column - 1


def _worksheet_cell_value(
    cell: ET.Element, shared_strings: tuple[str, ...]
) -> str | None:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        inline_string = cell.find(f"{{{MAIN_NS}}}is")
        if inline_string is None:
            return ""
        return "".join(
            text.text or ""
            for text in inline_string.iter(f"{{{MAIN_NS}}}t")
        )

    value_node = cell.find(f"{{{MAIN_NS}}}v")
    if value_node is None:
        return None
    value = value_node.text
    if value is None:
        return None
    if cell_type == "s":
        try:
            return shared_strings[int(value)]
        except (ValueError, IndexError) as exc:
            raise ValueError(
                f"Worksheet contains an invalid shared-string index: {value!r}."
            ) from exc
    return value


def load_worksheet_data(workbook_path: Path, sheet_name: str) -> PivotData:
    with zipfile.ZipFile(workbook_path) as archive:
        worksheet_part = next(
            (
                part
                for name, part in _worksheet_parts(archive)
                if name == sheet_name
            ),
            None,
        )
        if worksheet_part is None:
            raise ValueError(f"Worksheet {sheet_name!r} was not found.")

        shared_strings: tuple[str, ...] = ()
        if SHARED_STRINGS_PART in archive.namelist():
            shared_root = ET.fromstring(archive.read(SHARED_STRINGS_PART))
            shared_strings = tuple(
                "".join(
                    text.text or ""
                    for text in item.iter(f"{{{MAIN_NS}}}t")
                )
                for item in shared_root.findall(f"{{{MAIN_NS}}}si")
            )
        worksheet_root = ET.fromstring(archive.read(worksheet_part))

    worksheet_rows = worksheet_root.findall(
        f"{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row"
    )
    required_headers = {name.casefold(): name for name in REQUIRED_FIELDS}
    header_row_index = None
    field_columns: dict[str, int] = {}
    for row_index, row in enumerate(worksheet_rows):
        header_values = {
            _column_index(cell.get("r", "")): _worksheet_cell_value(
                cell, shared_strings
            )
            for cell in row.findall(f"{{{MAIN_NS}}}c")
        }
        found_columns = {
            required_headers[value.strip().casefold()]: column
            for column, value in header_values.items()
            if value is not None and value.strip().casefold() in required_headers
        }
        if len(found_columns) == len(REQUIRED_FIELDS):
            header_row_index = row_index
            field_columns = found_columns
            break

    if header_row_index is None:
        raise ValueError(
            f"Worksheet {sheet_name!r} must contain these columns: "
            + ", ".join(REQUIRED_FIELDS)
            + "."
        )

    totals: defaultdict[ExpenseKey, list[Decimal]] = defaultdict(
        lambda: [Decimal(0), Decimal(0)]
    )
    actual_amounts: defaultdict[ExpenseKey, Decimal] = defaultdict(Decimal)
    months: set[str] = set()
    cost_centers: set[str] = set()

    for row_number, row in enumerate(
        worksheet_rows[header_row_index + 1 :],
        start=header_row_index + 2,
    ):
        values_by_column = {
            _column_index(cell.get("r", "")): _worksheet_cell_value(
                cell, shared_strings
            )
            for cell in row.findall(f"{{{MAIN_NS}}}c")
        }
        values = {
            field: values_by_column.get(column)
            for field, column in field_columns.items()
        }
        if all(value is None or not value.strip() for value in values.values()):
            continue
        missing_fields = [
            field
            for field, value in values.items()
            if field != "Classification of Cost"
            and (value is None or not value.strip())
        ]
        if missing_fields:
            raise ValueError(
                f"Worksheet {sheet_name!r}, row {row_number} is missing: "
                + ", ".join(missing_fields)
                + "."
            )

        month = values["MONTH"].strip()[:3].upper()
        cost_center = values["CostCenter"].strip()
        classification = _normalize_classification(
            values["Classification of Cost"]
        )
        cost_head = values["Cost Head"].strip()
        if month not in rules.MONTHS:
            raise ValueError(
                f"Worksheet {sheet_name!r}, row {row_number} has an unknown "
                f"month: {values['MONTH']!r}."
            )
        months.add(month)
        cost_centers.add(cost_center)

        expense = _expense_for_cost_head(cost_head)

        budget = _decimal_value(values["Budget Amount"], "Budget Amount", row_number)
        actual = _decimal_value(values["Actual Amount"], "Actual Amount", row_number)
        key = (month, cost_center, classification, expense)
        totals[key][0] += budget
        totals[key][1] += budget - actual
        actual_amounts[key] += actual

    if not totals:
        raise ValueError(
            f"Worksheet {sheet_name!r} contains no matching expense records."
        )

    return PivotData(
        {key: (amounts[0], amounts[1]) for key, amounts in totals.items()},
        tuple(month for month in rules.MONTHS if month in months),
        tuple(sorted(cost_centers)),
        dict(actual_amounts),
    )


class NoPivotCacheError(ValueError):
    pass


def _relationships_part(source_part: str) -> str:
    directory, filename = posixpath.split(source_part)
    return posixpath.join(directory, "_rels", f"{filename}.rels")


def _resolve_relationship(
    archive: zipfile.ZipFile,
    relationships_part: str,
    source_part: str,
    relationship_id: str,
) -> tuple[str, str]:
    relationships_root = ET.fromstring(archive.read(relationships_part))
    for relationship in relationships_root.findall(
        f"{{{PKG_REL_NS}}}Relationship"
    ):
        if relationship.get("Id") != relationship_id:
            continue
        target = relationship.get("Target")
        if not target:
            break
        target = target.replace("%20", " ")
        part = (
            target.lstrip("/")
            if target.startswith("/")
            else posixpath.normpath(
                posixpath.join(posixpath.dirname(source_part), target)
            )
        )
        return part, relationship.get("Type", "")
    raise ValueError(
        f"Relationship {relationship_id!r} is missing from {relationships_part}."
    )


def _pivot_cache_parts(
    archive: zipfile.ZipFile, sheet_name: str | None
) -> tuple[str, str]:
    workbook_root = ET.fromstring(archive.read(WORKBOOK_PART))
    workbook_cache_parts: dict[str, str] = {}
    for cache in workbook_root.findall(
        f"{{{MAIN_NS}}}pivotCaches/{{{MAIN_NS}}}pivotCache"
    ):
        cache_id = cache.get("cacheId")
        relationship_id = cache.get(f"{{{DOC_REL_NS}}}id")
        if not cache_id or not relationship_id:
            continue
        cache_part, _ = _resolve_relationship(
            archive,
            WORKBOOK_RELS_PART,
            WORKBOOK_PART,
            relationship_id,
        )
        workbook_cache_parts[cache_id] = cache_part

    worksheet_parts = _worksheet_parts(archive)
    if sheet_name is not None and sheet_name not in {
        name for name, _ in worksheet_parts
    }:
        raise ValueError(f"Worksheet {sheet_name!r} was not found.")

    selected_cache_ids: set[str] = set()
    for name, sheet_part in worksheet_parts:
        if sheet_name is not None and name != sheet_name:
            continue
        worksheet_relationships = _relationships_part(sheet_part)
        if worksheet_relationships not in archive.namelist():
            continue

        relationships_root = ET.fromstring(archive.read(worksheet_relationships))
        pivot_relationships = [
            relationship
            for relationship in relationships_root.findall(
                f"{{{PKG_REL_NS}}}Relationship"
            )
            if relationship.get("Type", "").endswith("/pivotTable")
        ]
        for pivot_relationship in pivot_relationships:
            relationship_id = pivot_relationship.get("Id")
            if not relationship_id:
                raise ValueError(
                    f"Worksheet {name!r} has a pivot table without a relationship ID."
                )
            pivot_table_part, _ = _resolve_relationship(
                archive,
                worksheet_relationships,
                sheet_part,
                relationship_id,
            )
            pivot_table_root = ET.fromstring(archive.read(pivot_table_part))
            cache_id = pivot_table_root.get("cacheId")
            if cache_id not in workbook_cache_parts:
                raise ValueError(
                    f"Pivot table on worksheet {name!r} references an "
                    f"unavailable cache: {cache_id!r}."
                )
            selected_cache_ids.add(cache_id)

    if not selected_cache_ids:
        scope = f"worksheet {sheet_name!r}" if sheet_name else "workbook"
        raise NoPivotCacheError(f"No pivot-table cache was found for {scope}.")
    if len(selected_cache_ids) > 1:
        raise ValueError(
            "The selected worksheet uses multiple pivot caches. Select a "
            "worksheet with a single shared cache."
        )

    cache_id = next(iter(selected_cache_ids))
    cache_part = workbook_cache_parts[cache_id]
    cache_root = ET.fromstring(archive.read(cache_part))
    cache_relationship_id = cache_root.get(f"{{{DOC_REL_NS}}}id")
    cache_relationships = _relationships_part(cache_part)
    if cache_relationship_id:
        records_part, relationship_type = _resolve_relationship(
            archive,
            cache_relationships,
            cache_part,
            cache_relationship_id,
        )
        if relationship_type.endswith("/pivotCacheRecords"):
            return cache_part, records_part

    relationships_root = ET.fromstring(archive.read(cache_relationships))
    record_relationships = [
        relationship
        for relationship in relationships_root.findall(
            f"{{{PKG_REL_NS}}}Relationship"
        )
        if relationship.get("Type", "").endswith("/pivotCacheRecords")
    ]
    if len(record_relationships) != 1:
        raise ValueError(
            f"Pivot cache {cache_part!r} does not have one records relationship."
        )
    records_part, _ = _resolve_relationship(
        archive,
        cache_relationships,
        cache_part,
        record_relationships[0].get("Id", ""),
    )
    return cache_part, records_part


def load_pivot_data(
    workbook_path: Path = WORKBOOK_PATH,
    sheet_name: str | None = None,
) -> PivotData:
    with zipfile.ZipFile(workbook_path) as archive:
        cache_part, records_part = _pivot_cache_parts(archive, sheet_name)
        cache_root = ET.fromstring(archive.read(cache_part))
        records_root = ET.fromstring(archive.read(records_part))

    cache_fields = cache_root.findall(
        f"{{{MAIN_NS}}}cacheFields/{{{MAIN_NS}}}cacheField"
    )
    field_names = [field.get("name") for field in cache_fields]
    missing_fields = [name for name in REQUIRED_FIELDS if name not in field_names]
    if missing_fields:
        raise ValueError(
            "The workbook pivot cache is missing required fields: "
            + ", ".join(missing_fields)
        )

    indices = {name: field_names.index(name) for name in REQUIRED_FIELDS}
    fields = {name: cache_fields[index] for name, index in indices.items()}
    records = records_root.findall(f"{{{MAIN_NS}}}r")
    if not records:
        raise ValueError("The workbook pivot cache contains no data records.")

    totals: defaultdict[ExpenseKey, list[Decimal]] = defaultdict(
        lambda: [Decimal(0), Decimal(0)]
    )
    actual_amounts: defaultdict[ExpenseKey, Decimal] = defaultdict(Decimal)
    months: set[str] = set()
    cost_centers: set[str] = set()

    for record_number, record in enumerate(records, start=1):
        values = {
            name: _cache_value(record, fields[name], indices[name])
            for name in REQUIRED_FIELDS
        }
        month = values["MONTH"]
        cost_center = values["CostCenter"]
        classification = _normalize_classification(
            values["Classification of Cost"]
        )
        cost_head = values["Cost Head"]
        if not month or not cost_center or not cost_head:
            raise ValueError(
                f"Pivot-cache record {record_number} is missing a required selector "
                "or category value."
            )
        if month not in rules.MONTHS:
            raise ValueError(
                f"Pivot-cache record {record_number} has an unknown month: {month!r}."
            )

        months.add(month)
        cost_centers.add(cost_center)

        expense = _expense_for_cost_head(cost_head)

        budget = _decimal_value(values["Budget Amount"], "Budget Amount", record_number)
        actual = _decimal_value(values["Actual Amount"], "Actual Amount", record_number)
        variance = budget - actual
        key = (month, cost_center, classification, expense)
        totals[key][0] += budget
        totals[key][1] += variance
        actual_amounts[key] += actual

    if not totals:
        raise ValueError("No matching expense records were found in the pivot cache.")

    frozen_totals = {key: (amounts[0], amounts[1]) for key, amounts in totals.items()}
    frozen_actual_amounts = dict(actual_amounts)
    ordered_months = tuple(month for month in rules.MONTHS if month in months)
    return PivotData(
        frozen_totals,
        ordered_months,
        tuple(sorted(cost_centers)),
        frozen_actual_amounts,
    )


def load_workbook_sheet_data(workbook_path: Path, sheet_name: str) -> PivotData:
    try:
        return load_pivot_data(workbook_path, sheet_name)
    except NoPivotCacheError:
        return load_worksheet_data(workbook_path, sheet_name)


def _rounded_percentage(variance_ratio: Decimal) -> Decimal:
    return (variance_ratio * Decimal(100)).quantize(
        Decimal("1"), rounding=ROUND_HALF_UP
    )


def percentage_band(variance_ratio: Decimal) -> int:
    rounded_percent = abs(_rounded_percentage(variance_ratio))
    if rounded_percent <= 25:
        return 0
    if rounded_percent <= 50:
        return 1
    if rounded_percent <= 75:
        return 2
    if rounded_percent <= 100:
        return 3
    return 4


def _overall_percentage_band(variance_ratio: Decimal) -> int:
    rounded_percent = abs(_rounded_percentage(variance_ratio))
    if rounded_percent <= 25:
        return 0
    if rounded_percent <= 50:
        return 1
    if rounded_percent <= 75:
        return 2
    if rounded_percent < 100:
        return 3
    return 4


def _format_indian_number(amount: Decimal) -> str:
    rounded_amount = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    sign = "-" if rounded_amount < 0 else ""
    absolute = abs(rounded_amount)
    whole_text, fractional_text = f"{absolute:.2f}".split(".")
    if len(whole_text) > 3:
        grouped = whole_text[-3:]
        remaining = whole_text[:-3]
        groups = []
        while len(remaining) > 2:
            groups.insert(0, remaining[-2:])
            remaining = remaining[:-2]
        if remaining:
            groups.insert(0, remaining)
        whole_text = ",".join((*groups, grouped))
    return f"{sign}₹{whole_text}.{fractional_text}"


def _format_money_amount(amount: Decimal, display_mode: str) -> str:
    if display_mode == DISPLAY_MILLIONS:
        return f"₹{(amount / Decimal('1000000')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}M"
    if display_mode == DISPLAY_INR:
        return _format_indian_number(amount)
    rounded_amount = amount.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return f"{rounded_amount:,.0f}"


def _format_variance_amount(
    amount: Decimal, display_mode: str = "RAW"
) -> str:
    return _format_money_amount(amount, display_mode)


def _format_percentage(variance_ratio: Decimal | None) -> str:
    if variance_ratio is None:
        return "N/A"
    rounded_percent = _rounded_percentage(variance_ratio)
    return f"{rounded_percent:+,.0f}%"


def _format_percentage_if_over_100(variance_ratio: Decimal | None) -> str | None:
    if variance_ratio is None or abs(_rounded_percentage(variance_ratio)) <= 100:
        return None
    return _format_percentage(variance_ratio)


def _format_signed_variance_amount(
    amount: Decimal, display_mode: str = "RAW"
) -> str:
    amount_text = _format_variance_amount(amount, display_mode)
    if display_mode in (DISPLAY_INR, DISPLAY_MILLIONS):
        return amount_text if amount < 0 else f"+{amount_text}"
    return amount_text if amount < 0 else f"+{amount_text}"


def _format_variance_drivers(
    drivers: tuple[VarianceDriver, ...], display_mode: str = "RAW"
) -> str:
    descriptions = tuple(
        f"{driver.month} / {driver.cost_center} "
        f"({_format_signed_variance_amount(driver.variance, display_mode)})"
        for driver in drivers
    )
    if not descriptions:
        return "the combined month-center results"
    if len(descriptions) == 1:
        return descriptions[0]
    return f"{descriptions[0]} and {descriptions[1]}"


def _format_scope_summary_comment(
    expense: str,
    period: str,
    driver_scope: str,
    variance: Decimal,
    drivers: tuple[VarianceDriver, ...],
    display_mode: str,
) -> str:
    amount = _format_signed_variance_amount(variance, display_mode)
    if driver_scope == "cost centers":
        scopes = tuple(
            f"{driver.cost_center} "
            f"({_format_signed_variance_amount(driver.variance, display_mode)})"
            for driver in drivers
        )
    else:
        scopes = tuple(
            f"{driver.month} "
            f"({_format_signed_variance_amount(driver.variance, display_mode)})"
            for driver in drivers
        )
    if not scopes:
        return f"{expense}: {period} variance {amount}; no directional contributors."
    return (
        f"{expense}: {period} variance {amount}; top {driver_scope}: "
        f"{' and '.join(scopes)}."
    )


def _format_absolute_percentage(variance_ratio: Decimal) -> str:
    rounded_percent = abs(_rounded_percentage(variance_ratio))
    return f"{rounded_percent:,.0f}%"


def _format_classification_names(classifications: tuple[str, ...]) -> str:
    if len(classifications) == 1:
        return classifications[0]
    if len(classifications) == 2:
        return f"{classifications[0]} and {classifications[1]}"
    return f"{', '.join(classifications[:-1])} and {classifications[-1]}"


def _variance_explanation(
    variance_ratio: Decimal, classification_text: str, favorable: bool
) -> str:
    band = percentage_band(variance_ratio)
    percentage = _format_absolute_percentage(variance_ratio)
    if favorable:
        explanations = (
            "The favorable variance leaves {percentage} of the approved budget "
            "unspent for the combined {classification} total; confirm planned needs "
            "are still covered.",
            "The combined {classification} total is {percentage} below budget; "
            "review timing and planned commitments so the underspend is understood.",
            "The favorable variance leaves {percentage} of the approved budget for the "
            "combined {classification} total unused; check for delayed or omitted costs.",
            "A {percentage} favorable variance means most of the approved budget for the "
            "combined {classification} total remains unused; validate forecasts and "
            "deferred costs.",
            "The favorable variance exceeds the full approved budget for the combined "
            "{classification} total ({percentage}); check for missing or reversed "
            "postings before treating it as savings.",
        )
    else:
        explanations = (
            "For the combined {classification} total, the overspend equals {percentage} "
            "of its approved budget; monitor it so the overspend does not continue to grow.",
            "For the combined {classification} total, the overspend equals {percentage} "
            "of its approved budget; review the main cost drivers and commitments.",
            "The combined {classification} total is over budget by {percentage}; agree "
            "corrective action and track it through the next review.",
            "The overrun is close to the full approved budget for the combined "
            "{classification} total ({percentage}); validate actuals, remaining "
            "commitments, and the forecast.",
            "The overrun exceeds the full approved budget for the combined "
            "{classification} total ({percentage}); confirm postings and commitments, "
            "then take immediate corrective action.",
        )
    return explanations[band].format(
        classification=classification_text,
        percentage=percentage,
    )


def evaluate_recommendation(
    month: str,
    classifications: tuple[str, ...],
    expense: str,
    budget: Decimal,
    variance: Decimal,
    display_mode: str = "RAW",
) -> Recommendation:
    if month not in rules.MONTHS:
        raise ValueError(f"Unknown month: {month!r}.")
    if not classifications:
        raise ValueError("A recommendation needs at least one classification.")

    ratio = variance / budget if budget != 0 else None
    comment = ""
    highlight = None
    classification_text = _format_classification_names(classifications)

    if ratio is not None and variance < 0:
        band = percentage_band(ratio)
        comment = rules.NEGATIVE_COMMENTS[month][band].format(
            classification=classification_text,
            amount=_format_variance_amount(variance, display_mode),
        )
        comment = (
            f"{comment} "
            f"{_variance_explanation(ratio, classification_text, favorable=False)}"
        )
        if band == 4:
            highlight = "red"

    elif ratio is not None and variance > 0:
        band = percentage_band(ratio)
        comment = rules.POSITIVE_COMMENTS[month][band].format(
            classification=classification_text,
            amount=_format_variance_amount(variance, display_mode),
        )
        comment = (
            f"{comment} "
            f"{_variance_explanation(ratio, classification_text, favorable=True)}"
        )
        if band >= 2:
            highlight = "blue"

    return Recommendation(
        expense=expense,
        classifications=classifications,
        variance=variance,
        variance_ratio=ratio,
        comment=comment,
        highlight=highlight,
        comment_highlight=None,
    )


def evaluate_overall_recommendation(
    classifications: tuple[str, ...],
    expense: str,
    budget: Decimal,
    variance: Decimal,
    drivers: tuple[VarianceDriver, ...],
    display_mode: str = "RAW",
) -> Recommendation:
    if not classifications:
        raise ValueError("A recommendation needs at least one classification.")

    ratio = variance / budget if budget != 0 else None
    comment = ""
    comment_highlight = None
    focus_by_expense = {
        "Employee Cost": (
            "staffing, overtime, and hiring",
            "staffing and overtime management",
        ),
        "Other Exp": (
            "invoices and discretionary spend",
            "invoice checks and spending controls",
        ),
        "Consultancy Expenses": (
            "consultancy scope, rates, and deliverables",
            "scope and deliverable management",
        ),
        "Conference Expenses": (
            "event costs and bookings",
            "event planning and cost management",
        ),
        "Domestic Travel Cost": (
            "travel approvals and booking",
            "early booking and travel-policy compliance",
        ),
        "Foreign Travel Cost": (
            "trip approvals and travel costs",
            "advance travel planning",
        ),
    }
    negative_focus, positive_focus = focus_by_expense.get(
        expense,
        ("the expense drivers and open commitments", "effective cost-control practices"),
    )
    amount_text = _format_signed_variance_amount(variance, display_mode)
    percentage_text = _format_percentage_if_over_100(ratio)
    if percentage_text is not None:
        amount_text += f" ({percentage_text})"
    driver_text = _format_variance_drivers(drivers, display_mode)

    if ratio is not None and variance < 0:
        band = _overall_percentage_band(ratio)
        comments = (
            (
                "{expense}: cumulative annual overspend of {amount}. "
                "Largest negative variances: {drivers}. "
                "Management action: review {focus} and open commitments for these scopes; "
                "require owner confirmation of the cause and weekly prevention of avoidable spending."
            ),
            (
                "{expense}: cumulative annual overspend of {amount}. "
                "Largest negative variances: {drivers}. "
                "Management action: compare actuals with contracts and remaining commitments; "
                "approve only essential {focus} spend and set an owner for a recovery plan."
            ),
            (
                "{expense}: cumulative annual overspend of {amount}. "
                "Largest negative variances: {drivers}. "
                "Management action: agree a recovery plan with the listed cost-center owners; "
                "set monthly spending caps, stop discretionary {focus}, and review progress each month."
            ),
            (
                "{expense}: cumulative annual overspend of {amount}. "
                "Largest negative variances: {drivers}. "
                "Management action: validate postings and outstanding commitments immediately; "
                "freeze non-essential {focus}, require approval for exceptions, and report the corrected forecast weekly."
            ),
            (
                "{expense}: cumulative annual overspend of {amount}. "
                "Largest negative variances: {drivers}. "
                "Management action: commission an independent review immediately; "
                "verify postings, approvals, contracts, and commitments, then stop discretionary "
                "{focus} until a written recovery plan is approved."
            ),
        )
        comment = comments[band].format(
            focus=negative_focus,
            amount=amount_text,
            drivers=driver_text,
            expense=expense,
        )
        if band >= 2:
            comment_highlight = "red"

    elif ratio is not None and variance > 0:
        band = _overall_percentage_band(ratio)
        comments = (
            (
                "{expense}: cumulative annual underspend of {amount}. "
                "Largest positive variances: {drivers}. "
                "Management action: confirm planned work is still covered and not merely deferred; "
                "retain controls over {focus} and carry forward only documented, approved requirements."
            ),
            (
                "{expense}: cumulative annual underspend of {amount}. "
                "Largest positive variances: {drivers}. "
                "Management action: verify deferred invoices and commitments; "
                "document effective {focus} practices and release savings only after forecast confirmation."
            ),
            (
                "{expense}: cumulative annual savings of {amount}. "
                "Largest positive variances: {drivers}. "
                "Management action: test whether savings are sustainable, standardize effective "
                "{focus} practices across teams, and retain only approved essential spend."
            ),
            (
                "{expense}: cumulative annual underspend of {amount}. "
                "Largest positive variances: {drivers}. "
                "Management action: obtain owner confirmation that costs were not missed or reversed; "
                "update the forecast and replicate {focus} only in scopes with equivalent needs."
            ),
            (
                "{expense}: cumulative annual underspend of {amount}. "
                "Largest positive variances: {drivers}. "
                "Management action: verify no costs were omitted or reversed and confirm each "
                "approved need before reallocating or scaling {focus}; document the decision in the budget plan."
            ),
        )
        comment = comments[band].format(
            focus=positive_focus,
            amount=amount_text,
            drivers=driver_text,
            expense=expense,
        )
        if band >= 2:
            comment_highlight = "blue"

    return Recommendation(
        expense=expense,
        classifications=classifications,
        variance=variance,
        variance_ratio=ratio,
        comment=comment,
        highlight=None,
        comment_highlight=comment_highlight,
    )


def recommendations_for_selection(
    pivot_data: PivotData,
    month: str,
    cost_center: str,
    display_mode: str = "RAW",
) -> tuple[Recommendation, ...]:
    if month == ALL_MONTHS:
        return overall_recommendations(
            pivot_data,
            display_mode,
            cost_center_filter=(
                None if cost_center == ALL_COST_CENTERS else cost_center
            ),
        )

    totals: defaultdict[tuple[str, str], list[Decimal]] = defaultdict(
        lambda: [Decimal(0), Decimal(0)]
    )
    classifications_by_group: defaultdict[tuple[str, str], list[str]] = defaultdict(list)
    variance_by_center: defaultdict[
        tuple[str, str], defaultdict[str, Decimal]
    ] = defaultdict(
        lambda: defaultdict(Decimal)
    )
    all_centers_selected = cost_center == ALL_COST_CENTERS
    selected_centers = (
        pivot_data.cost_centers
        if all_centers_selected
        else (cost_center,)
    )

    for (record_month, record_center, classification, expense), amounts in (
        pivot_data.totals.items()
    ):
        if record_month != month or record_center not in selected_centers:
            continue
        group = _recommendation_group_key(classification, expense)
        budget, variance = amounts
        totals[group][0] += budget
        totals[group][1] += variance
        variance_by_center[group][record_center] += variance
        if classification not in classifications_by_group[group]:
            classifications_by_group[group].append(classification)

    recommendations: list[Recommendation] = []
    expense_order = {
        expense: index for index, expense in enumerate(_expense_names(pivot_data))
    }
    for group in sorted(
        totals,
        key=lambda item: (expense_order[item[0]], item[1]),
    ):
        expense, _ = group
        recommendation = evaluate_recommendation(
            month,
            tuple(classifications_by_group[group]),
            expense,
            totals[group][0],
            totals[group][1],
            display_mode,
        )
        if all_centers_selected:
            total_variance = totals[group][1]
            if total_variance < 0:
                scopes = sorted(
                    (
                        (center, amount)
                        for center, amount in variance_by_center[group].items()
                        if amount < 0
                    ),
                    key=lambda scope: scope[1],
                )
            elif total_variance > 0:
                scopes = sorted(
                    (
                        (center, amount)
                        for center, amount in variance_by_center[group].items()
                        if amount > 0
                    ),
                    key=lambda scope: scope[1],
                    reverse=True,
                )
            else:
                scopes = []
            drivers = tuple(
                VarianceDriver(month, center, amount)
                for center, amount in scopes[:2]
            )
            recommendation = replace(
                recommendation,
                comment=_format_scope_summary_comment(
                    expense,
                    "monthly",
                    "cost centers",
                    total_variance,
                    drivers,
                    display_mode,
                ),
            )
        recommendations.append(recommendation)
    return tuple(recommendations)


def overall_recommendations(
    pivot_data: PivotData,
    display_mode: str = "RAW",
    *,
    cost_center_filter: str | None = None,
) -> tuple[Recommendation, ...]:
    totals: defaultdict[tuple[str, str], list[Decimal]] = defaultdict(
        lambda: [Decimal(0), Decimal(0)]
    )
    classifications_by_group: defaultdict[tuple[str, str], list[str]] = defaultdict(list)
    variance_by_scope: defaultdict[
        tuple[str, str], defaultdict[tuple[str, str], Decimal]
    ] = defaultdict(lambda: defaultdict(Decimal))

    for (month, selected_center, classification, expense), amounts in (
        pivot_data.totals.items()
    ):
        if (
            cost_center_filter is not None
            and selected_center != cost_center_filter
        ):
            continue
        group = _recommendation_group_key(classification, expense)
        budget, variance = amounts
        totals[group][0] += budget
        totals[group][1] += variance
        variance_by_scope[group][(month, selected_center)] += variance
        if classification not in classifications_by_group[group]:
            classifications_by_group[group].append(classification)

    recommendations: list[Recommendation] = []
    expense_order = {
        expense: index for index, expense in enumerate(_expense_names(pivot_data))
    }
    for group in sorted(
        totals,
        key=lambda item: (expense_order[item[0]], item[1]),
    ):
        expense, _ = group

        overall_variance = totals[group][1]
        if overall_variance < 0:
            scopes = sorted(
                (
                    (month, cost_center, amount)
                    for (month, cost_center), amount in variance_by_scope[group].items()
                    if amount < 0
                ),
                key=lambda scope: scope[2],
            )
        elif overall_variance > 0:
            scopes = sorted(
                (
                    (month, cost_center, amount)
                    for (month, cost_center), amount in variance_by_scope[group].items()
                    if amount > 0
                ),
                key=lambda scope: scope[2],
                reverse=True,
            )
        else:
            scopes = []

        drivers = tuple(
            VarianceDriver(month, cost_center, amount)
            for month, cost_center, amount in scopes[:2]
        )
        recommendation = evaluate_overall_recommendation(
            tuple(classifications_by_group[group]),
            expense,
            totals[group][0],
            overall_variance,
            drivers,
            display_mode,
        )
        if cost_center_filter is not None:
            recommendation = replace(
                recommendation,
                comment=_format_scope_summary_comment(
                    expense,
                    "annual",
                    "months",
                    overall_variance,
                    drivers,
                    display_mode,
                ),
            )
        recommendations.append(recommendation)
    return tuple(recommendations)


class RecommendationApp:
    def __init__(
        self, root: tk.Tk, pivot_data: PivotData, workbook_path: Path = WORKBOOK_PATH
    ) -> None:
        self.root = root
        self.pivot_data = pivot_data
        self.workbook_path = workbook_path
        self.workbooks: dict[Path, PivotData | None] = {workbook_path: pivot_data}
        self.workbook_sheets = {workbook_path: list_worksheet_names(workbook_path)}
        self.loaded_sheets: dict[Path, str] = {}
        self.selected_sheets = {
            workbook_path: self.workbook_sheets[workbook_path][0]
            if self.workbook_sheets[workbook_path]
            else ""
        }
        self.display_mode = DISPLAY_INR
        self.root.title("Budget Recommendations")
        self.root.geometry("1020x760")
        self.root.minsize(760, 560)

        controls = ttk.Frame(root, padding=(16, 14, 16, 8))
        controls.pack(fill="x")

        self.workbook_labels = self._workbook_labels()
        ttk.Label(controls, text="Workbook").grid(row=0, column=0, sticky="w")
        workbook_label = next(
            label
            for label, path in self.workbook_labels.items()
            if path == workbook_path
        )
        self.workbook_var = tk.StringVar(value=workbook_label)
        self.workbook_box = ttk.Combobox(
            controls,
            textvariable=self.workbook_var,
            values=tuple(self.workbook_labels),
            state="readonly",
            width=34,
        )
        self.workbook_box.grid(row=1, column=0, padx=(0, 12), sticky="w")
        ttk.Button(
            controls,
            text="Add workbooks",
            command=self.add_workbooks,
        ).grid(row=1, column=1, padx=(0, 12), sticky="w")

        ttk.Label(controls, text="Month").grid(row=0, column=2, sticky="w")
        self.month_var = tk.StringVar(value=pivot_data.months[0])
        self.month_box = ttk.Combobox(
            controls,
            textvariable=self.month_var,
            values=(ALL_MONTHS, *pivot_data.months),
            state="readonly",
            width=14,
        )
        self.month_box.grid(row=1, column=2, padx=(0, 12), sticky="w")

        ttk.Label(controls, text="Cost center").grid(row=0, column=3, sticky="w")
        self.center_var = tk.StringVar(value=pivot_data.cost_centers[0])
        self.center_box = ttk.Combobox(
            controls,
            textvariable=self.center_var,
            values=(ALL_COST_CENTERS, *pivot_data.cost_centers),
            state="readonly",
            width=20,
        )
        self.center_box.grid(row=1, column=3, sticky="w")

        ttk.Button(
            controls,
            text="Reload saved Excel data",
            command=self.reload_data,
        ).grid(row=1, column=4, padx=(12, 0), sticky="w")
        ttk.Button(
            controls,
            text="Open Forecast",
            command=self.open_forecast,
        ).grid(row=1, column=5, padx=(12, 0), sticky="w")
        ttk.Label(
            root,
            text=(
                "For a new workbook, choose the worksheet containing the budget "
                "data and load it using the matching column headers."
            ),
            padding=(16, 2, 16, 10),
        ).pack(fill="x")

        worksheet_controls = ttk.Frame(root, padding=(16, 0, 16, 8))
        worksheet_controls.pack(fill="x")
        ttk.Label(worksheet_controls, text="Worksheet").pack(side="left")
        self.sheet_var = tk.StringVar(
            value=self.selected_sheets[workbook_path]
        )
        self.sheet_box = ttk.Combobox(
            worksheet_controls,
            textvariable=self.sheet_var,
            values=self.workbook_sheets[workbook_path],
            state="readonly",
            width=34,
        )
        self.sheet_box.pack(side="left", padx=(8, 12))
        ttk.Button(
            worksheet_controls,
            text="Load worksheet",
            command=self.load_selected_worksheet,
        ).pack(side="left")

        format_row = ttk.Frame(root, padding=(16, 0, 16, 6))
        format_row.pack(fill="x")
        self.format_button = tk.Button(
            format_row,
            text="Show in millions",
            command=self.toggle_display_format,
            background="#FFF2CC",
            activebackground="#FFE699",
            relief="raised",
            borderwidth=1,
            padx=8,
        )
        self.format_button.pack(side="left")

        self.output = ScrolledText(
            root,
            wrap="word",
            font=("Segoe UI", 10),
            padx=14,
            pady=12,
            borderwidth=1,
            relief="solid",
            state="disabled",
        )
        self.output.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.output.tag_configure(
            "expense", font=("Segoe UI", 11, "bold"), foreground="#17324D", spacing1=8
        )
        self.output.tag_configure(
            "context", font=("Segoe UI", 9, "bold"), foreground="#475467"
        )
        self.output.tag_configure(
            "selection_heading",
            font=("Segoe UI", 13, "bold"),
            foreground="#17324D",
            background="#EAF2F8",
            spacing1=5,
            spacing3=8,
            lmargin1=6,
            rmargin=6,
        )
        self.output.tag_configure("red", foreground="#B42318")
        self.output.tag_configure("blue", foreground="#175CD3")
        self.output.tag_configure("muted", foreground="#667085")

        self.month_box.bind("<<ComboboxSelected>>", self.refresh)
        self.center_box.bind("<<ComboboxSelected>>", self.refresh)
        self.workbook_box.bind("<<ComboboxSelected>>", self.select_workbook)
        self.refresh()

    def open_forecast(self) -> None:
        if self.pivot_data is None:
            messagebox.showerror(
                "No workbook data loaded",
                "Choose a worksheet and load its budget data first.",
                parent=self.root,
            )
            return
        open_forecast(self.root, self.pivot_data)

    def toggle_display_format(self) -> None:
        self.display_mode = (
            DISPLAY_MILLIONS
            if self.display_mode == DISPLAY_INR
            else DISPLAY_INR
        )
        self.format_button.configure(
            text=(
                "Show in INR"
                if self.display_mode == DISPLAY_MILLIONS
                else "Show in millions"
            )
        )
        self.refresh()

    def reload_data(self) -> None:
        workbook_path = getattr(self, "workbook_path", WORKBOOK_PATH)
        sheet_name = getattr(self, "loaded_sheets", {}).get(workbook_path)
        workbooks = getattr(self, "workbooks", None)
        if (
            not sheet_name
            and workbooks is not None
            and workbook_path in workbooks
            and workbooks[workbook_path] is None
        ):
            messagebox.showerror(
                "Choose a worksheet",
                "Select the workbook's data worksheet and click Load worksheet first.",
                parent=self.root,
            )
            return
        try:
            if sheet_name:
                pivot_data = load_workbook_sheet_data(workbook_path, sheet_name)
            else:
                pivot_data = load_pivot_data(workbook_path)
            if not pivot_data.months or not pivot_data.cost_centers:
                raise ValueError(
                    "The selected data source contains no Month or CostCenter selections."
                )
        except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile) as exc:
            messagebox.showerror(
                "Could not refresh budget data", str(exc), parent=self.root
            )
            return

        if hasattr(self, "workbooks"):
            self.workbooks[workbook_path] = pivot_data
        if sheet_name and hasattr(self, "loaded_sheets"):
            self.loaded_sheets[workbook_path] = sheet_name
        selected_month = self.month_var.get()
        selected_center = self.center_var.get()
        self._set_pivot_data(pivot_data, selected_month, selected_center)

    def add_workbooks(self) -> None:
        selected_paths = filedialog.askopenfilenames(
            parent=self.root,
            title="Select budget workbooks",
            filetypes=(("Excel workbooks", "*.xlsx"),),
        )
        if not selected_paths:
            return

        errors: list[str] = []
        added_paths: list[Path] = []
        seen_paths: set[Path] = set()
        for selected_path in selected_paths:
            workbook_path = Path(selected_path).resolve()
            if workbook_path in seen_paths:
                continue
            seen_paths.add(workbook_path)
            try:
                sheet_names = list_worksheet_names(workbook_path)
                loaded_sheet = self.loaded_sheets.get(workbook_path)
                if loaded_sheet in sheet_names:
                    pivot_data = load_workbook_sheet_data(
                        workbook_path, loaded_sheet
                    )
                elif workbook_path in self.workbooks:
                    pivot_data = self.workbooks[workbook_path]
                else:
                    pivot_data = None
            except (
                OSError,
                KeyError,
                ValueError,
                ET.ParseError,
                zipfile.BadZipFile,
            ) as exc:
                errors.append(f"{workbook_path}: {exc}")
                continue

            self.workbooks[workbook_path] = pivot_data
            self.workbook_sheets[workbook_path] = sheet_names
            if loaded_sheet not in sheet_names:
                self.loaded_sheets.pop(workbook_path, None)
            selected_sheet = self.selected_sheets.get(workbook_path)
            self.selected_sheets[workbook_path] = (
                selected_sheet
                if selected_sheet in sheet_names
                else sheet_names[0]
            )
            added_paths.append(workbook_path)

        if added_paths:
            self.workbook_labels = self._workbook_labels()
            workbook_values = tuple(self.workbook_labels)
            self.workbook_box.configure(values=workbook_values)
            selected_label = next(
                label
                for label, path in self.workbook_labels.items()
                if path == added_paths[-1]
            )
            self.workbook_var.set(selected_label)
            self.select_workbook()

        if errors:
            messagebox.showerror(
                "Some workbooks could not be loaded",
                "\n\n".join(errors),
                parent=self.root,
            )

    def select_workbook(self, _event: tk.Event | None = None) -> None:
        workbook_path = self.workbook_labels.get(self.workbook_var.get())
        if workbook_path is None:
            return
        self.workbook_path = workbook_path
        sheet_names = self.workbook_sheets.get(workbook_path, ())
        selected_sheet = self.selected_sheets.get(workbook_path, "")
        if selected_sheet not in sheet_names:
            selected_sheet = sheet_names[0] if sheet_names else ""
            self.selected_sheets[workbook_path] = selected_sheet
        self.sheet_box.configure(values=sheet_names)
        self.sheet_var.set(selected_sheet)
        pivot_data = self.workbooks.get(workbook_path)
        if pivot_data is None:
            self._show_sheet_prompt()
            return
        self._set_pivot_data(
            pivot_data,
            self.month_var.get(),
            self.center_var.get(),
        )

    def load_selected_worksheet(self) -> None:
        workbook_path = self.workbook_path
        sheet_name = self.sheet_var.get()
        if not sheet_name:
            messagebox.showerror(
                "No worksheet selected",
                "Choose a worksheet tab first.",
                parent=self.root,
            )
            return
        try:
            pivot_data = load_workbook_sheet_data(workbook_path, sheet_name)
        except (
            OSError,
            KeyError,
            ValueError,
            ET.ParseError,
            zipfile.BadZipFile,
        ) as exc:
            messagebox.showerror(
                "Could not load worksheet data", str(exc), parent=self.root
            )
            return

        self.workbooks[workbook_path] = pivot_data
        self.loaded_sheets[workbook_path] = sheet_name
        self.selected_sheets[workbook_path] = sheet_name
        self._set_pivot_data(
            pivot_data,
            self.month_var.get(),
            self.center_var.get(),
        )

    def _show_sheet_prompt(self) -> None:
        self.pivot_data = None
        self.month_box.configure(values=())
        self.center_box.configure(values=())
        self.month_var.set("")
        self.center_var.set("")
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")
        self.output.insert(
            "end",
            "Choose the worksheet containing the budget data, then click "
            "'Load worksheet'. The sheet must include all required budget columns.",
            "muted",
        )
        self.output.configure(state="disabled")

    def _workbook_labels(self) -> dict[str, Path]:
        name_counts: defaultdict[str, int] = defaultdict(int)
        for path in self.workbooks:
            name_counts[path.name] += 1

        labels = {
            (
                f"{path.stem} ({path.parent.name}){path.suffix}"
                if name_counts[path.name] > 1
                else path.name
            ): path
            for path in self.workbooks
        }
        if len(labels) != len(self.workbooks):
            labels = {str(path): path for path in self.workbooks}
        return labels

    def _set_pivot_data(
        self,
        pivot_data: PivotData,
        selected_month: str,
        selected_center: str,
    ) -> None:
        self.pivot_data = pivot_data
        month_values = (ALL_MONTHS, *pivot_data.months)
        center_values = (ALL_COST_CENTERS, *pivot_data.cost_centers)
        self.month_box.configure(values=month_values)
        self.center_box.configure(values=center_values)
        self.month_var.set(
            selected_month
            if selected_month in month_values
            else pivot_data.months[0]
        )
        self.center_var.set(
            selected_center
            if selected_center in center_values
            else pivot_data.cost_centers[0]
        )
        self.refresh()

    def refresh(self, _event: tk.Event | None = None) -> None:
        if _event is not None and _event.widget not in (
            self.month_box,
            self.center_box,
        ):
            return

        if self.pivot_data is None:
            return

        display_mode = getattr(self, "display_mode", DISPLAY_INR)
        month = self.month_var.get()
        cost_center = self.center_var.get()
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")

        if month == ALL_MONTHS:
            recommendations = recommendations_for_selection(
                self.pivot_data, month, cost_center, display_mode
            )
            by_expense: defaultdict[str, list[Recommendation]] = defaultdict(list)
            for item in recommendations:
                by_expense[item.expense].append(item)
            center_label = (
                "All cost centers"
                if cost_center == ALL_COST_CENTERS
                else f"Cost center {cost_center}"
            )
            self.output.insert(
                "end",
                f"ANNUAL BUDGET REVIEW | All months | {center_label}\n",
                "selection_heading",
            )
            self.output.insert("end", "\n")
            for expense in _expense_names(self.pivot_data):
                entries = by_expense.get(expense, [])
                self.output.insert("end", f"{expense} = ", "expense")
                if not entries:
                    self.output.insert(
                        "end", "No pivot data for this selection.\n\n", "muted"
                    )
                    continue

                for item in entries:
                    if any(
                        classification not in KNOWN_CLASSIFICATIONS
                        for classification in item.classifications
                    ):
                        self.output.insert(
                            "end",
                            f"{_format_classification_names(item.classifications)}\n",
                            "context",
                        )
                    if item.comment:
                        self.output.insert(
                            "end",
                            f"{item.comment}\n\n",
                            item.comment_highlight or "normal",
                        )
                    else:
                        self.output.insert(
                            "end",
                            "No recommendation for this selection under the agreed rules.\n\n",
                            "muted",
                        )
        else:
            recommendations = recommendations_for_selection(
                self.pivot_data,
                month,
                cost_center,
                display_mode,
            )
            by_expense: defaultdict[str, list[Recommendation]] = defaultdict(list)
            for item in recommendations:
                by_expense[item.expense].append(item)

            self.output.insert(
                "end",
                (
                    f"{month}  |  All cost centers\n"
                    if cost_center == ALL_COST_CENTERS
                    else f"{month}  |  Cost center {cost_center}\n"
                ),
                "expense",
            )
            self.output.insert(
                "end",
                "Variance = Budget Amount - Actual Amount; percentage = variance / budget.\n\n",
                "muted",
            )

            for expense in _expense_names(self.pivot_data):
                self.output.insert("end", f"{expense}\n", "expense")
                entries = by_expense.get(expense, [])
                if not entries:
                    self.output.insert(
                        "end", "  No pivot data for this selection.\n\n", "muted"
                    )
                    continue
                for item in entries:
                    if any(
                        classification not in KNOWN_CLASSIFICATIONS
                        for classification in item.classifications
                    ):
                        self.output.insert(
                            "end",
                            f"  {_format_classification_names(item.classifications)}\n",
                            "context",
                        )
                    amount_text = _format_variance_amount(
                        item.variance, display_mode
                    )
                    percent_text = _format_percentage(item.variance_ratio)
                    self.output.insert(
                        "end",
                        f"  Variance: {amount_text}  |  "
                        f"Variance %: {percent_text}\n",
                        "context",
                    )
                    if item.comment:
                        self.output.insert(
                            "end",
                            f"    {item.comment}\n\n",
                            item.highlight or "normal",
                        )
                    else:
                        self.output.insert(
                            "end",
                            "    No recommendation for this selection under the agreed rules.\n\n",
                            "muted",
                        )

        self.output.configure(state="disabled")


def main() -> None:
    try:
        pivot_data = load_pivot_data()
    except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile) as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Could not load budget data", str(exc), parent=root)
        root.destroy()
        return

    if not pivot_data.months or not pivot_data.cost_centers:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Could not load budget data",
            "The pivot cache contains no Month or CostCenter selections.",
            parent=root,
        )
        root.destroy()
        return

    root = tk.Tk()
    RecommendationApp(root, pivot_data)
    root.mainloop()


if __name__ == "__main__":
    main()
