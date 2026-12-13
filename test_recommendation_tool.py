import xml.etree.ElementTree as ET
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from recommendation_tool import (
    ALL_COST_CENTERS,
    ALL_MONTHS,
    MAIN_NS,
    PKG_REL_NS,
    PIVOT_RECORDS_PART,
    PivotData,
    Recommendation,
    RecommendationApp,
    VarianceDriver,
    WORKBOOK_PATH,
    _format_money_amount,
    _format_percentage,
    _format_percentage_if_over_100,
    _format_variance_amount,
    evaluate_recommendation,
    evaluate_overall_recommendation,
    load_pivot_data,
    load_worksheet_data,
    list_worksheet_names,
    percentage_band,
    recommendations_for_selection,
)


def overall_recommendation(
    classifications: tuple[str, ...],
    expense: str,
    budget: Decimal,
    variance: Decimal,
) -> Recommendation:
    return evaluate_overall_recommendation(
        classifications,
        expense,
        budget,
        variance,
        (VarianceDriver("JAN", "SGF2C1", variance),),
    )


class RecommendationRuleTests(unittest.TestCase):
    def test_recommendation_money_format_supports_inr_and_millions(self) -> None:
        amount = Decimal("1234567.89")

        self.assertEqual(
            _format_money_amount(amount, "INR"),
            "₹12,34,567.89",
        )
        self.assertEqual(
            _format_money_amount(amount, "MILLIONS"),
            "₹1.23M",
        )

    def test_loader_recalculates_variance_from_updated_actual_amount(self) -> None:
        with TemporaryDirectory() as temp_dir:
            updated_path = Path(temp_dir) / "updated-budget.xlsx"
            with (
                zipfile.ZipFile(WORKBOOK_PATH) as source,
                zipfile.ZipFile(updated_path, "w") as updated,
            ):
                cache_root = ET.fromstring(
                    source.read("xl/pivotCache/pivotCacheDefinition1.xml")
                )
                cache_fields = cache_root.findall(
                    f"{{{MAIN_NS}}}cacheFields/{{{MAIN_NS}}}cacheField"
                )
                field_names = [field.get("name") for field in cache_fields]
                actual_index = field_names.index("Actual Amount")

                for item in source.infolist():
                    content = source.read(item.filename)
                    if item.filename == PIVOT_RECORDS_PART:
                        records_root = ET.fromstring(content)
                        for record in records_root.findall(f"{{{MAIN_NS}}}r"):
                            actual_node = list(record)[actual_index]
                            actual_node.set(
                                "v",
                                str(Decimal(actual_node.get("v")) + Decimal(1)),
                            )
                        content = ET.tostring(
                            records_root,
                            encoding="utf-8",
                            xml_declaration=True,
                        )
                    updated.writestr(item, content)

            data = load_pivot_data(updated_path)

        for key, (budget, variance) in data.totals.items():
            with self.subTest(key=key):
                self.assertEqual(variance, budget - data.actual_amounts[key])

    def test_pivot_cache_retains_new_cost_heads_and_classifications(self) -> None:
        with TemporaryDirectory() as temp_dir:
            updated_path = Path(temp_dir) / "new-pivot-categories.xlsx"
            with (
                zipfile.ZipFile(WORKBOOK_PATH) as source,
                zipfile.ZipFile(updated_path, "w") as updated,
            ):
                cache_root = ET.fromstring(
                    source.read("xl/pivotCache/pivotCacheDefinition1.xml")
                )
                cache_fields = cache_root.findall(
                    f"{{{MAIN_NS}}}cacheFields/{{{MAIN_NS}}}cacheField"
                )
                field_indices = {
                    field.get("name"): index
                    for index, field in enumerate(cache_fields)
                }
                for field_name, new_value in (
                    ("Classification of Cost", "Seasonal Cost"),
                    ("Cost Head", "Cloud Services"),
                ):
                    shared_items = cache_fields[
                        field_indices[field_name]
                    ].find(f"{{{MAIN_NS}}}sharedItems")
                    self.assertIsNotNone(shared_items)
                    new_index = len(list(shared_items))
                    ET.SubElement(
                        shared_items,
                        f"{{{MAIN_NS}}}s",
                        {"v": new_value},
                    )
                    shared_items.set("count", str(len(list(shared_items))))

                for item in source.infolist():
                    content = source.read(item.filename)
                    if item.filename == PIVOT_RECORDS_PART:
                        records_root = ET.fromstring(content)
                        first_record = records_root.find(f"{{{MAIN_NS}}}r")
                        self.assertIsNotNone(first_record)
                        first_record_values = list(first_record)
                        for field_name in (
                            "Classification of Cost",
                            "Cost Head",
                        ):
                            field_index = field_indices[field_name]
                            shared_items = cache_fields[field_index].find(
                                f"{{{MAIN_NS}}}sharedItems"
                            )
                            first_record_values[field_index].set(
                                "v", str(len(list(shared_items)) - 1)
                            )
                        content = ET.tostring(
                            records_root,
                            encoding="utf-8",
                            xml_declaration=True,
                        )
                    elif item.filename == (
                        "xl/pivotCache/pivotCacheDefinition1.xml"
                    ):
                        content = ET.tostring(
                            cache_root,
                            encoding="utf-8",
                            xml_declaration=True,
                        )
                    updated.writestr(item, content)

            data = load_pivot_data(updated_path)

        self.assertTrue(
            any(
                classification == "Unclassified: Seasonal Cost"
                and expense == "Cloud Services"
                for _, _, classification, expense in data.totals
            )
        )

    def test_pivot_loader_follows_workbook_links_and_renamed_sheet(self) -> None:
        renamed_parts = {
            "xl/worksheets/sheet1.xml": "xl/worksheets/sheet3.xml",
            "xl/worksheets/_rels/sheet1.xml.rels": (
                "xl/worksheets/_rels/sheet3.xml.rels"
            ),
            "xl/pivotCache/pivotCacheDefinition1.xml": (
                "xl/pivotCache/pivotCacheDefinition7.xml"
            ),
            "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": (
                "xl/pivotCache/_rels/pivotCacheDefinition7.xml.rels"
            ),
            "xl/pivotCache/pivotCacheRecords1.xml": (
                "xl/pivotCache/pivotCacheRecords9.xml"
            ),
        }
        with TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "renamed-pivot.xlsx"
            with (
                zipfile.ZipFile(WORKBOOK_PATH) as source,
                zipfile.ZipFile(workbook_path, "w") as updated,
            ):
                for item in source.infolist():
                    if item.filename in renamed_parts.values():
                        continue
                    content = source.read(item.filename)
                    if item.filename == "xl/workbook.xml":
                        content = content.replace(
                            b"Copy of NEW bUDGET", b"Pivot Output"
                        )
                    elif item.filename == "xl/_rels/workbook.xml.rels":
                        content = content.replace(
                            b'Target="worksheets/sheet1.xml"',
                            b'Target="worksheets/sheet3.xml"',
                        ).replace(
                            b'Target="pivotCache/pivotCacheDefinition1.xml"',
                            b'Target="pivotCache/pivotCacheDefinition7.xml"',
                        )
                    elif item.filename == "xl/pivotTables/_rels/pivotTable1.xml.rels":
                        content = content.replace(
                            b"pivotCacheDefinition1.xml",
                            b"pivotCacheDefinition7.xml",
                        )
                    elif item.filename == (
                        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"
                    ):
                        content = content.replace(
                            b"pivotCacheRecords1.xml",
                            b"pivotCacheRecords9.xml",
                        )
                    updated.writestr(
                        renamed_parts.get(item.filename, item.filename),
                        content,
                    )

            self.assertIn("Pivot Output", list_worksheet_names(workbook_path))
            data = load_pivot_data(workbook_path, "Pivot Output")

        self.assertEqual(data, load_pivot_data(WORKBOOK_PATH))

    def test_selected_worksheet_loads_rows_by_headers_not_tab_name(self) -> None:
        with TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "multi-sheet.xlsx"
            with zipfile.ZipFile(workbook_path, "w") as workbook:
                workbook.writestr(
                    "xl/workbook.xml",
                    (
                        f'<workbook xmlns="{MAIN_NS}" xmlns:r="'
                        'http://schemas.openxmlformats.org/officeDocument/2006/'
                        'relationships"><sheets>'
                        '<sheet name="Cover" sheetId="1" r:id="rId1"/>'
                        '<sheet name="Budget Detail" sheetId="2" r:id="rId2"/>'
                        "</sheets></workbook>"
                    ),
                )
                workbook.writestr(
                    "xl/_rels/workbook.xml.rels",
                    (
                        f'<Relationships xmlns="{PKG_REL_NS}">'
                        '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                        '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>'
                        "</Relationships>"
                    ),
                )
                workbook.writestr(
                    "xl/worksheets/sheet1.xml",
                    (
                        f'<worksheet xmlns="{MAIN_NS}"><sheetData><row r="1">'
                        '<c r="A1" t="inlineStr"><is><t>Cover page</t></is></c>'
                        "</row></sheetData></worksheet>"
                    ),
                )
                workbook.writestr(
                    "xl/worksheets/sheet2.xml",
                    (
                        f'<worksheet xmlns="{MAIN_NS}"><sheetData>'
                        '<row r="1"><c r="A1" t="inlineStr"><is>'
                        "<t>Source data</t></is></c></row>"
                        '<row r="2">'
                        '<c r="A2" t="inlineStr"><is><t>MONTH</t></is></c>'
                        '<c r="B2" t="inlineStr"><is><t>CostCenter</t></is></c>'
                        '<c r="C2" t="inlineStr"><is><t>Classification of Cost</t></is></c>'
                        '<c r="D2" t="inlineStr"><is><t>Cost Head</t></is></c>'
                        '<c r="E2" t="inlineStr"><is><t>Budget Amount</t></is></c>'
                        '<c r="F2" t="inlineStr"><is><t>Actual Amount</t></is></c>'
                        "</row>"
                        '<row r="3">'
                        '<c r="A3" t="inlineStr"><is><t>NOV</t></is></c>'
                        '<c r="B3" t="inlineStr"><is><t>SGF2C1</t></is></c>'
                        '<c r="C3" t="inlineStr"><is><t>Fixed Cost</t></is></c>'
                        '<c r="D3" t="inlineStr"><is><t>Employee Cost</t></is></c>'
                        '<c r="E3" t="n"><v>1000</v></c>'
                        '<c r="F3" t="n"><v>1200</v></c>'
                        "</row>"
                        '<row r="4">'
                        '<c r="A4" t="inlineStr"><is><t>NOV</t></is></c>'
                        '<c r="B4" t="inlineStr"><is><t>SGF2C1</t></is></c>'
                        '<c r="C4" t="inlineStr"><is><t>Seasonal Cost</t></is></c>'
                        '<c r="D4" t="inlineStr"><is><t>Cloud Services</t></is></c>'
                        '<c r="E4" t="n"><v>500</v></c>'
                        '<c r="F4" t="n"><v>600</v></c>'
                        "</row>"
                        '<row r="5">'
                        '<c r="A5" t="inlineStr"><is><t>NOV</t></is></c>'
                        '<c r="B5" t="inlineStr"><is><t>SGF2C1</t></is></c>'
                        '<c r="D5" t="inlineStr"><is><t>Facility Support</t></is></c>'
                        '<c r="E5" t="n"><v>200</v></c>'
                        '<c r="F5" t="n"><v>100</v></c>'
                        "</row></sheetData></worksheet>"
                    ),
                )

            self.assertEqual(
                list_worksheet_names(workbook_path),
                ("Cover", "Budget Detail"),
            )
            data = load_worksheet_data(workbook_path, "Budget Detail")

        key = ("NOV", "SGF2C1", "Fixed Cost", "Employee Cost")
        self.assertEqual(data.totals[key], (Decimal("1000"), Decimal("-200")))
        self.assertEqual(data.actual_amounts[key], Decimal("1200"))
        self.assertEqual(
            data.totals[
                ("NOV", "SGF2C1", "Unclassified: Seasonal Cost", "Cloud Services")
            ],
            (Decimal("500"), Decimal("-100")),
        )
        self.assertEqual(
            data.totals[
                ("NOV", "SGF2C1", "Unclassified", "Facility Support")
            ],
            (Decimal("200"), Decimal("100")),
        )

    def test_dynamic_cost_heads_and_unclassified_groups_render_in_both_views(
        self,
    ) -> None:
        pivot_data = PivotData(
            {
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-10"),
                ),
                (
                    "JAN",
                    "SGF2C1",
                    "Unclassified: Seasonal Cost",
                    "Employee Cost",
                ): (Decimal("50"), Decimal("-5")),
                (
                    "JAN",
                    "SGF2C1",
                    "Unclassified",
                    "Cloud Services",
                ): (Decimal("25"), Decimal("5")),
            },
            ("JAN",),
            ("SGF2C1",),
        )

        for month in ("JAN", ALL_MONTHS):
            with self.subTest(month=month):
                app = RecommendationApp.__new__(RecommendationApp)
                app.month_var = Mock()
                app.month_var.get.return_value = month
                app.center_var = Mock()
                app.center_var.get.return_value = ALL_COST_CENTERS
                app.output = Mock()
                app.pivot_data = pivot_data

                app.refresh()

                inserted_text = "".join(
                    call.args[1] for call in app.output.insert.call_args_list
                )
                self.assertIn("Cloud Services", inserted_text)
                self.assertIn("Unclassified: Seasonal Cost", inserted_text)
                self.assertIn("Unclassified", inserted_text)

    def test_percentage_bands_use_half_up_rounding(self) -> None:
        cases = (
            (Decimal("0.2549"), 0),
            (Decimal("0.255"), 1),
            (Decimal("0.505"), 2),
            (Decimal("0.755"), 3),
            (Decimal("0.9949"), 3),
            (Decimal("0.995"), 3),
            (Decimal("1"), 3),
            (Decimal("1.005"), 4),
        )
        for ratio, expected_band in cases:
            with self.subTest(ratio=ratio):
                self.assertEqual(percentage_band(ratio), expected_band)

    def test_month_and_center_view_restores_agreed_negative_wording(self) -> None:
        at_threshold = evaluate_recommendation(
            "JAN", ("Variable Cost",), "Employee Cost", Decimal("100"), Decimal("-100")
        )
        above_threshold = evaluate_recommendation(
            "JAN", ("Variable Cost",), "Employee Cost", Decimal("100"), Decimal("-101")
        )

        self.assertIn("Overspending is severe", at_threshold.comment)
        self.assertIsNone(at_threshold.highlight)
        self.assertIn("Actual exp are substantially exceeded budget", above_threshold.comment)
        self.assertIn("overrun exceeds the full approved budget for the combined Variable Cost total", above_threshold.comment)
        self.assertEqual(above_threshold.highlight, "red")

    def test_overall_low_negative_bands_explain_risk_and_actions(self) -> None:
        cases = (
            (Decimal("-25"), "require owner confirmation"),
            (Decimal("-50"), "set an owner for a recovery plan"),
        )
        for variance, expected_text in cases:
            with self.subTest(variance=variance):
                result = overall_recommendation(
                    ("Fixed Cost",),
                    "Employee Cost",
                    Decimal("100"),
                    variance,
                )
                self.assertIn(expected_text, result.comment)
                self.assertIsNone(result.highlight)
                self.assertIn("JAN / SGF2C1", result.comment)
                self.assertIn(_format_variance_amount(variance), result.comment)
                self.assertNotIn("Fixed Cost:", result.comment)

    def test_month_and_center_view_restores_agreed_positive_wording(self) -> None:
        result = evaluate_recommendation(
            "JAN", ("Variable Cost",), "Other Exp", Decimal("100"), Decimal("60")
        )

        self.assertNotEqual(result.comment, "")
        self.assertEqual(result.highlight, "blue")
        self.assertIn("Strong savings in Variable Cost", result.comment)
        self.assertIn("leaves 60% of the approved budget", result.comment)

    def test_overall_low_positive_bands_explain_savings_and_actions(self) -> None:
        cases = (
            (Decimal("25"), "confirm planned work is still covered"),
            (Decimal("50"), "verify deferred invoices and commitments"),
        )
        for variance, expected_text in cases:
            with self.subTest(variance=variance):
                result = overall_recommendation(
                    ("Fixed Cost",),
                    "Employee Cost",
                    Decimal("100"),
                    variance,
                )
                self.assertIn(expected_text, result.comment)
                self.assertIsNone(result.highlight)
                self.assertIn(_format_variance_amount(variance), result.comment)
                self.assertNotIn("Fixed Cost:", result.comment)

    def test_month_and_center_positive_76_to_99_keeps_existing_highlight(self) -> None:
        result = evaluate_recommendation(
            "JAN", ("Fixed Cost",), "Employee Cost", Decimal("100"), Decimal("80")
        )

        self.assertIn("Spending is substantially below budget", result.comment)
        self.assertEqual(result.highlight, "blue")
        self.assertIsNone(result.comment_highlight)

    def test_overall_negative_51_to_75_colors_comment_only(self) -> None:
        result = overall_recommendation(
            ("Fixed Cost",), "Employee Cost", Decimal("100"), Decimal("-60")
        )

        self.assertIsNone(result.highlight)
        self.assertEqual(result.comment_highlight, "red")
        self.assertIn("Employee Cost: cumulative annual overspend of -60", result.comment)
        self.assertIn("set monthly spending caps", result.comment)
        self.assertIn("JAN / SGF2C1 (-60)", result.comment)
        self.assertNotIn("Fixed Cost:", result.comment)

    def test_overall_negative_76_to_99_colors_comment(self) -> None:
        result = overall_recommendation(
            ("Fixed Cost",), "Employee Cost", Decimal("100"), Decimal("-80")
        )
        self.assertIsNone(result.highlight)
        self.assertEqual(result.comment_highlight, "red")
        self.assertIn("Employee Cost: cumulative annual overspend of -80", result.comment)
        self.assertIn("validate postings and outstanding commitments", result.comment)
        self.assertNotIn("Fixed Cost:", result.comment)

    def test_overall_positive_51_to_75_encourages_sharing_strategies(self) -> None:
        result = overall_recommendation(
            ("Variable Cost",), "Other Exp", Decimal("100"), Decimal("60")
        )

        self.assertIsNone(result.highlight)
        self.assertEqual(result.comment_highlight, "blue")
        self.assertIn("Other Exp: cumulative annual savings of +60", result.comment)
        self.assertIn("JAN / SGF2C1 (+60)", result.comment)
        self.assertIn(
            "test whether savings are sustainable",
            result.comment,
        )
        self.assertNotIn("Variable Cost:", result.comment)

    def test_overall_positive_76_to_99_highlights_comment(self) -> None:
        result = overall_recommendation(
            ("Fixed Cost",), "Employee Cost", Decimal("100"), Decimal("80")
        )

        self.assertIsNone(result.highlight)
        self.assertEqual(result.comment_highlight, "blue")
        self.assertIn("costs were not missed or reversed", result.comment)

    def test_overall_100_percent_and_above_uses_special_comments(self) -> None:
        negative = overall_recommendation(
            ("Variable Cost",), "Employee Cost", Decimal("100"), Decimal("-100")
        )
        positive = overall_recommendation(
            ("Variable Cost",), "Employee Cost", Decimal("100"), Decimal("150")
        )

        self.assertIn("independent review", negative.comment)
        self.assertIsNone(negative.highlight)
        self.assertEqual(negative.comment_highlight, "red")
        self.assertIn("verify no costs were omitted or reversed", positive.comment)
        self.assertIn(
            "confirm each",
            positive.comment,
        )
        self.assertIsNone(positive.highlight)
        self.assertEqual(positive.comment_highlight, "blue")
        self.assertIn("-100", negative.comment)
        self.assertNotIn("(-100%)", negative.comment)
        self.assertIn("+150", positive.comment)
        self.assertIn("(+150%)", positive.comment)

    def test_zero_budget_has_no_percentage_or_comment(self) -> None:
        result = evaluate_recommendation(
            "JAN", ("Fixed Cost",), "Employee Cost", Decimal("0"), Decimal("-10")
        )

        self.assertIsNone(result.variance_ratio)
        self.assertEqual(result.comment, "")

    def test_selection_combines_classifications_with_one_expense_result(self) -> None:
        totals = {
            ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-30"),
            ),
            ("JAN", "SGF2C1", "Semi-Variable Cost", "Employee Cost"): (
                Decimal("200"),
                Decimal("-50"),
            ),
            ("JAN", "SGF2C1", "Variable Cost", "Employee Cost"): (
                Decimal("300"),
                Decimal("30"),
            ),
        }
        pivot_data = PivotData(totals, ("JAN",), ("SGF2C1",))

        result = recommendations_for_selection(pivot_data, "JAN", "SGF2C1")

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].expense, "Employee Cost")
        self.assertEqual(result[0].variance, Decimal("-50"))
        self.assertEqual(
            result[0].classifications,
            ("Fixed Cost", "Semi-Variable Cost", "Variable Cost"),
        )
        self.assertIn("Fixed Cost, Semi-Variable Cost and Variable Cost", result[0].comment)

    def test_display_amount_and_percentage_round_to_whole_numbers(self) -> None:
        self.assertEqual(_format_variance_amount(Decimal("1234.5")), "1,235")
        self.assertEqual(_format_variance_amount(Decimal("-1234.5")), "-1,235")
        self.assertEqual(_format_percentage(Decimal("0.505")), "+51%")
        self.assertEqual(_format_percentage(Decimal("-1.005")), "-101%")

    def test_selection_filters_by_month_and_cost_center(self) -> None:
        totals = {
            ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-30"),
            ),
            ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-60"),
            ),
            ("JAN", "SGF2C3", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-80"),
            ),
        }
        pivot_data = PivotData(totals, ("JAN", "FEB"), ("SGF2C1", "SGF2C3"))

        result = recommendations_for_selection(pivot_data, "JAN", "SGF2C1")

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].variance, Decimal("-30"))
        self.assertEqual(result[0].variance_ratio, Decimal("-0.3"))
        self.assertEqual(result[0].classifications, ("Fixed Cost",))

    def test_all_months_and_centers_combine_by_expense(self) -> None:
        totals = {
            ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-30"),
            ),
            ("FEB", "SGF2C1", "Semi-Variable Cost", "Employee Cost"): (
                Decimal("200"),
                Decimal("-50"),
            ),
            ("FEB", "SGF2C2", "Variable Cost", "Employee Cost"): (
                Decimal("300"),
                Decimal("30"),
            ),
            ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("-20"),
            ),
            ("MAR", "SGF2C1", "Variable Cost", "Employee Cost"): (
                Decimal("100"),
                Decimal("10"),
            ),
        }
        pivot_data = PivotData(
            totals, ("JAN", "FEB", "MAR"), ("SGF2C1", "SGF2C2")
        )

        result = recommendations_for_selection(
            pivot_data, ALL_MONTHS, ALL_COST_CENTERS
        )

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].expense, "Employee Cost")
        self.assertEqual(result[0].variance, Decimal("-60"))
        self.assertEqual(
            result[0].variance_ratio,
            Decimal("-60") / Decimal("800"),
        )
        self.assertEqual(
            result[0].classifications,
            ("Fixed Cost", "Semi-Variable Cost", "Variable Cost"),
        )
        self.assertIn("FEB / SGF2C1 (-50)", result[0].comment)
        self.assertIn("JAN / SGF2C1 (-30)", result[0].comment)
        self.assertNotIn("MAR / SGF2C2 (-20)", result[0].comment)
        self.assertNotIn("MAR / SGF2C1 (+10)", result[0].comment)

    def test_one_month_and_all_centers_use_month_specific_rules(self) -> None:
        pivot_data = PivotData(
            {
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-30"),
                ),
                ("JAN", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("200"),
                    Decimal("-50"),
                ),
                ("JAN", "SGF2C3", "Variable Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("20"),
                ),
            },
            ("JAN", "FEB"),
            ("SGF2C1", "SGF2C2", "SGF2C3"),
        )

        result = recommendations_for_selection(
            pivot_data, "JAN", ALL_COST_CENTERS
        )

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].variance, Decimal("-60"))
        self.assertEqual(result[0].variance_ratio, Decimal("-60") / Decimal("400"))
        self.assertEqual(
            result[0].comment,
            "Employee Cost: monthly variance -60; top cost centers: "
            "SGF2C2 (-50) and SGF2C1 (-30).",
        )
        self.assertNotIn("Fixed Cost", result[0].comment)
        self.assertNotIn("Variable Cost", result[0].comment)

    def test_all_months_and_one_center_use_scoped_annual_rules(self) -> None:
        pivot_data = PivotData(
            {
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-80"),
                ),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-50"),
                ),
                ("FEB", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-99"),
                ),
            },
            ("JAN", "FEB"),
            ("SGF2C1", "SGF2C2"),
        )

        result = recommendations_for_selection(
            pivot_data, ALL_MONTHS, "SGF2C1"
        )

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].variance, Decimal("-130"))
        self.assertEqual(
            result[0].comment,
            "Employee Cost: annual variance -130; top months: "
            "JAN (-80) and FEB (-50).",
        )
        self.assertNotIn("SGF2C2", result[0].comment)
        self.assertNotIn("Management action", result[0].comment)

    def test_partial_all_comments_rank_positive_center_and_month_variances(self) -> None:
        pivot_data = PivotData(
            {
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("20"),
                ),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("40"),
                ),
                ("JAN", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("50"),
                ),
                ("JAN", "SGF2C3", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-10"),
                ),
            },
            ("JAN", "FEB"),
            ("SGF2C1", "SGF2C2", "SGF2C3"),
        )

        monthly = recommendations_for_selection(
            pivot_data, "JAN", ALL_COST_CENTERS
        )
        annual = recommendations_for_selection(
            pivot_data, ALL_MONTHS, "SGF2C1"
        )

        self.assertIn(
            "monthly variance +60; top cost centers: "
            "SGF2C2 (+50) and SGF2C1 (+20)",
            monthly[0].comment,
        )
        self.assertIn(
            "annual variance +60; top months: FEB (+40) and JAN (+20)",
            annual[0].comment,
        )

    def test_overall_view_bolds_expense_and_colors_only_comment(self) -> None:
        app = RecommendationApp.__new__(RecommendationApp)
        app.month_var = Mock()
        app.month_var.get.return_value = ALL_MONTHS
        app.center_var = Mock()
        app.center_var.get.return_value = ALL_COST_CENTERS
        app.output = Mock()
        app.pivot_data = PivotData(
            {
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-60"),
                )
            },
            ("JAN",),
            ("SGF2C1",),
        )

        app.refresh()

        inserts = app.output.insert.call_args_list
        heading_insert = next(
            call for call in inserts if "ANNUAL BUDGET REVIEW" in call.args[1]
        )
        expense_insert = next(
            call for call in inserts if call.args[1] == "Employee Cost = "
        )
        comment_insert = next(
            call
            for call in inserts
            if "Employee Cost: cumulative annual overspend" in call.args[1]
        )
        self.assertEqual(expense_insert.args[2], "expense")
        self.assertEqual(heading_insert.args[2], "selection_heading")
        self.assertEqual(comment_insert.args[2], "red")
        self.assertFalse(any("Variance:" in call.args[1] for call in inserts))

    def test_partial_all_scopes_render_recommendations_instead_of_prompt(self) -> None:
        for month, cost_center, expected_heading, expected_comment in (
            (
                "JAN",
                ALL_COST_CENTERS,
                "JAN  |  All cost centers",
                "top cost centers",
            ),
            (
                ALL_MONTHS,
                "SGF2C1",
                "ANNUAL BUDGET REVIEW | All months | Cost center SGF2C1",
                "top months",
            ),
        ):
            with self.subTest(month=month, cost_center=cost_center):
                app = RecommendationApp.__new__(RecommendationApp)
                app.month_var = Mock()
                app.month_var.get.return_value = month
                app.center_var = Mock()
                app.center_var.get.return_value = cost_center
                app.output = Mock()
                app.pivot_data = PivotData(
                    {
                        ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                            Decimal("100"),
                            Decimal("-60"),
                        ),
                        ("JAN", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                            Decimal("100"),
                            Decimal("-30"),
                        ),
                    },
                    ("JAN", "FEB"),
                    ("SGF2C1", "SGF2C2"),
                )

                app.refresh()

                inserts = app.output.insert.call_args_list
                self.assertTrue(
                    any(expected_heading in call.args[1] for call in inserts)
                )
                self.assertTrue(
                    any(expected_comment in call.args[1] for call in inserts)
                )
                self.assertFalse(
                    any("choose a specific month" in call.args[1] for call in inserts)
                )

    def test_actual_percentage_is_formatted_for_large_variances(self) -> None:
        self.assertEqual(_format_percentage(Decimal("1.005")), "+101%")
        self.assertEqual(_format_percentage(Decimal("-1.005")), "-101%")
        self.assertIsNone(_format_percentage_if_over_100(Decimal("1")))
        self.assertEqual(
            _format_percentage_if_over_100(Decimal("1.005")),
            "+101%",
        )

    def test_reload_uses_updated_data_and_preserves_valid_selections(self) -> None:
        original_data = PivotData(
            {
                ("FEB", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-100"),
                )
            },
            ("FEB",),
            ("SGF2C2",),
        )
        updated_data = PivotData(
            {
                ("FEB", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-300"),
                )
            },
            ("FEB", "MAR"),
            ("SGF2C2", "SGF2C3"),
        )
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.pivot_data = original_data
        app.workbook_path = Path("budget.xlsx")
        app.workbooks = {app.workbook_path: original_data}
        app.month_var = Mock()
        app.month_var.get.return_value = "FEB"
        app.center_var = Mock()
        app.center_var.get.return_value = "SGF2C2"
        app.month_box = Mock()
        app.center_box = Mock()
        app.refresh = Mock()

        with patch(
            "recommendation_tool.load_pivot_data", return_value=updated_data
        ) as load_data:
            app.reload_data()

        load_data.assert_called_once_with(app.workbook_path)
        self.assertIs(app.pivot_data, updated_data)
        self.assertIs(app.workbooks[app.workbook_path], updated_data)
        self.assertEqual(app.month_var.set.call_args.args[0], "FEB")
        self.assertEqual(app.center_var.set.call_args.args[0], "SGF2C2")
        app.month_box.configure.assert_called_once_with(
            values=(ALL_MONTHS, "FEB", "MAR")
        )
        app.center_box.configure.assert_called_once_with(
            values=(ALL_COST_CENTERS, "SGF2C2", "SGF2C3")
        )
        app.refresh.assert_called_once_with()
        result = recommendations_for_selection(app.pivot_data, "FEB", "SGF2C2")
        self.assertEqual(result[0].variance, Decimal("-300"))
        self.assertNotEqual(result[0].comment, "")

    def test_selecting_a_workbook_switches_data_and_preserves_valid_filters(self) -> None:
        workbook_a = Path("budget-a.xlsx")
        workbook_b = Path("budget-b.xlsx")
        data_a = PivotData({}, ("JAN",), ("CENTER-A",))
        data_b = PivotData({}, ("JAN", "FEB"), ("CENTER-A", "CENTER-B"))
        app = RecommendationApp.__new__(RecommendationApp)
        app.workbooks = {workbook_a: data_a, workbook_b: data_b}
        app.workbook_sheets = {
            workbook_a: ("Summary",),
            workbook_b: ("Data",),
        }
        app.selected_sheets = {
            workbook_a: "Summary",
            workbook_b: "Data",
        }
        app.workbook_labels = {
            workbook_a.name: workbook_a,
            workbook_b.name: workbook_b,
        }
        app.workbook_var = Mock()
        app.workbook_var.get.return_value = str(workbook_b)
        app.sheet_var = Mock()
        app.sheet_box = Mock()
        app.month_var = Mock()
        app.month_var.get.return_value = "JAN"
        app.center_var = Mock()
        app.center_var.get.return_value = "CENTER-A"
        app.month_box = Mock()
        app.center_box = Mock()
        app.refresh = Mock()

        app.select_workbook()

        self.assertEqual(app.workbook_path, workbook_b)
        self.assertIs(app.pivot_data, data_b)
        self.assertEqual(app.sheet_var.set.call_args.args[0], "Data")
        app.sheet_box.configure.assert_called_once_with(values=("Data",))
        self.assertEqual(app.month_var.set.call_args.args[0], "JAN")
        self.assertEqual(app.center_var.set.call_args.args[0], "CENTER-A")
        app.refresh.assert_called_once_with()

    def test_loading_selected_worksheet_uses_that_workbook_and_tab(self) -> None:
        workbook_path = Path("uploaded.xlsx")
        pivot_data = PivotData({}, ("NOV",), ("SGF2C1",))
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.workbook_path = workbook_path
        app.workbooks = {workbook_path: None}
        app.loaded_sheets = {}
        app.selected_sheets = {}
        app.sheet_var = Mock()
        app.sheet_var.get.return_value = "Budget Data"
        app.month_var = Mock()
        app.month_var.get.return_value = "JAN"
        app.center_var = Mock()
        app.center_var.get.return_value = "CENTER-A"
        app.month_box = Mock()
        app.center_box = Mock()
        app.refresh = Mock()

        with patch(
            "recommendation_tool.load_workbook_sheet_data",
            return_value=pivot_data,
        ) as load_data:
            app.load_selected_worksheet()

        load_data.assert_called_once_with(workbook_path, "Budget Data")
        self.assertIs(app.workbooks[workbook_path], pivot_data)
        self.assertEqual(app.loaded_sheets[workbook_path], "Budget Data")
        self.assertEqual(app.selected_sheets[workbook_path], "Budget Data")
        app.refresh.assert_called_once_with()

    def test_adding_multiple_workbooks_lists_their_worksheets(self) -> None:
        initial_path = Path("initial.xlsx")
        added_paths = (Path("budget-a.xlsx").resolve(), Path("budget-b.xlsx").resolve())
        initial_data = PivotData({}, ("JAN",), ("CENTER-A",))
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.workbooks = {initial_path: initial_data}
        app.workbook_sheets = {initial_path: ("Summary",)}
        app.loaded_sheets = {}
        app.selected_sheets = {initial_path: "Summary"}
        app.workbook_box = Mock()
        app.workbook_var = Mock()

        with (
            patch(
                "recommendation_tool.filedialog.askopenfilenames",
                return_value=tuple(str(path) for path in added_paths),
            ),
            patch(
                "recommendation_tool.list_worksheet_names",
                return_value=("Data",),
            ) as list_sheets,
            patch.object(app, "select_workbook") as select_workbook,
        ):
            app.add_workbooks()

        self.assertEqual(
            app.workbook_box.configure.call_args.kwargs["values"],
            (initial_path.name, *(path.name for path in added_paths)),
        )
        self.assertEqual(
            app.workbook_var.set.call_args.args[0], added_paths[-1].name
        )
        self.assertIsNone(app.workbooks[added_paths[0]])
        self.assertIsNone(app.workbooks[added_paths[1]])
        self.assertEqual(app.workbook_sheets[added_paths[0]], ("Data",))
        self.assertEqual(list_sheets.call_count, 2)
        select_workbook.assert_called_once_with()

    def test_adding_an_already_loaded_workbook_reloads_its_updated_data(self) -> None:
        workbook_path = Path("budget.xlsx").resolve()
        old_data = PivotData({}, ("JAN",), ("CENTER-A",))
        updated_data = PivotData({}, ("NOV",), ("CENTER-B",))
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.workbooks = {workbook_path: old_data}
        app.workbook_sheets = {workbook_path: ("Data",)}
        app.loaded_sheets = {workbook_path: "Data"}
        app.selected_sheets = {workbook_path: "Data"}
        app.workbook_box = Mock()
        app.workbook_var = Mock()

        with (
            patch(
                "recommendation_tool.filedialog.askopenfilenames",
                return_value=(str(workbook_path),),
            ),
            patch(
                "recommendation_tool.list_worksheet_names",
                return_value=("Data",),
            ),
            patch(
                "recommendation_tool.load_workbook_sheet_data",
                return_value=updated_data,
            ) as load_data,
            patch.object(app, "select_workbook") as select_workbook,
        ):
            app.add_workbooks()

        load_data.assert_called_once_with(workbook_path, "Data")
        self.assertIs(app.workbooks[workbook_path], updated_data)
        self.assertEqual(
            app.workbook_box.configure.call_args.kwargs["values"],
            (workbook_path.name,),
        )
        self.assertEqual(
            app.workbook_var.set.call_args.args[0],
            workbook_path.name,
        )
        select_workbook.assert_called_once_with()

    def test_reload_falls_back_when_selections_are_no_longer_available(self) -> None:
        updated_data = PivotData(
            {
                ("JAN", "SGF2C3", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-20"),
                )
            },
            ("JAN",),
            ("SGF2C3",),
        )
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.pivot_data = PivotData({}, ("FEB",), ("SGF2C2",))
        app.month_var = Mock()
        app.month_var.get.return_value = "FEB"
        app.center_var = Mock()
        app.center_var.get.return_value = "SGF2C2"
        app.month_box = Mock()
        app.center_box = Mock()
        app.refresh = Mock()

        with patch("recommendation_tool.load_pivot_data", return_value=updated_data):
            app.reload_data()

        self.assertEqual(app.month_var.set.call_args.args[0], "JAN")
        self.assertEqual(app.center_var.set.call_args.args[0], "SGF2C3")
        app.refresh.assert_called_once_with()

    def test_reload_failure_keeps_existing_data_and_reports_error(self) -> None:
        original_data = PivotData(
            {
                ("FEB", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-100"),
                )
            },
            ("FEB",),
            ("SGF2C2",),
        )
        app = RecommendationApp.__new__(RecommendationApp)
        app.root = object()
        app.pivot_data = original_data
        app.month_var = Mock()
        app.center_var = Mock()
        app.month_box = Mock()
        app.center_box = Mock()
        app.refresh = Mock()

        with (
            patch(
                "recommendation_tool.load_pivot_data",
                side_effect=OSError("Workbook is unavailable."),
            ),
            patch("recommendation_tool.messagebox.showerror") as showerror,
        ):
            app.reload_data()

        self.assertIs(app.pivot_data, original_data)
        app.month_box.configure.assert_not_called()
        app.center_box.configure.assert_not_called()
        app.refresh.assert_not_called()
        showerror.assert_called_once()


if __name__ == "__main__":
    unittest.main()
