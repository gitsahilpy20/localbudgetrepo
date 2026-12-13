import unittest
import tkinter as tk
from decimal import Decimal
from unittest.mock import patch

from forecast import (
    ALL_COST_CENTERS,
    ALL_MONTHS,
    EXPANSION_RECOMMENDATIONS,
    ForecastApp,
    ForecastLine,
    assess_cost_control,
    calculate_forecast,
    clamp_recommendation_rate,
    control_recommendations,
    _format_recommendation_rate,
    _format_variance_percent,
    _emergency_transfer_note,
    _restore_listbox_selection,
    _selection_values,
    grand_total_line,
    _format_money,
    parse_adjustment_percentage,
    parse_optional_emergency_cost,
    parse_inflation_rates,
    parse_signed_percentage,
    variance_bar_geometry,
)
from recommendation_tool import PivotData, load_pivot_data
import main as rules


class StringVariable:
    def __init__(self, value: str = "") -> None:
        self.value = value

    def get(self) -> str:
        return self.value

    def set(self, value: str) -> None:
        self.value = value


class Button:
    def __init__(self) -> None:
        self.state = ""

    def configure(self, *, state: str) -> None:
        self.state = state


class Entry:
    def __init__(self, style: str = "TEntry") -> None:
        self.style = style

    def configure(self, *, style: str) -> None:
        self.style = style


class Listbox:
    def __init__(
        self, values: tuple[str, ...], selected: tuple[int, ...] = ()
    ) -> None:
        self.values = values
        self.selected = set(selected)

    def size(self) -> int:
        return len(self.values)

    def get(self, index: int) -> str:
        return self.values[index]

    def curselection(self) -> tuple[int, ...]:
        return tuple(sorted(self.selected))

    def selection_clear(self, first: int, last: str) -> None:
        self.clear_range = (first, last)
        self.selected.clear()

    def selection_set(self, index: int) -> None:
        self.selected.add(index)


class Label:
    def configure(self, **_options: str) -> None:
        pass


def rate_map(value: str) -> dict[str, Decimal]:
    return {
        expense: Decimal(value)
        for expense in rules.EXPENSE_ROWS
    }


class ForecastCalculationTests(unittest.TestCase):
    def setUp(self) -> None:
        self.data = PivotData(
            totals={
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("12000"),
                    Decimal("2000"),
                ),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("14000"),
                    Decimal("4000"),
                ),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("16000"),
                    Decimal("1000"),
                ),
            },
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("10000"),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("10000"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("15000"),
            },
        )
        self.control = rate_map("0")
        self.expansion = rate_map("0")
        self.inflation = {
            "Fixed Cost": Decimal("10"),
            "Semi-Variable Cost": Decimal("8"),
            "Variable Cost": Decimal("8"),
        }

    def test_workbook_loader_reads_actual_amounts_alongside_estimated_budgets(self) -> None:
        data = load_pivot_data()

        self.assertEqual(set(data.totals), set(data.actual_amounts))
        maximum_difference = max(
            abs(estimated - variance - data.actual_amounts[key])
            for key, (estimated, variance) in data.totals.items()
        )
        self.assertLessEqual(maximum_difference, Decimal("0.01"))

    def test_control_recommendation_uses_selected_month_vs_previous_month(self) -> None:
        recommendations = control_recommendations(self.data, "MAR", "SGF2C1")

        self.assertEqual(
            recommendations["Employee Cost"],
            Decimal("50"),
        )

    def test_sgf2c3_march_conference_uses_excel_actual_with_signed_rate(self) -> None:
        data = load_pivot_data()
        control = rate_map("0")
        control["Conference Expenses"] = Decimal("-10")
        inflation = {
            "Fixed Cost": Decimal("8"),
            "Semi-Variable Cost": Decimal("8"),
            "Variable Cost": Decimal("8"),
        }

        report = calculate_forecast(
            data,
            "MAR",
            "SGF2C3",
            control,
            rate_map("0"),
            inflation,
        )

        conference = next(
            line for line in report.lines if line.expense == "Conference Expenses"
        )
        self.assertEqual(
            conference.actual_budget,
            Decimal("29666.96") * Decimal("0.9") * Decimal("1.08"),
        )

    def test_negative_control_rate_reduces_actual_before_inflation(self) -> None:
        self.control["Employee Cost"] = Decimal("-10")

        report = calculate_forecast(
            self.data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )

        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertEqual(employee.actual_budget, Decimal("14850"))
        self.assertEqual(employee.base_actual_budget, Decimal("15000"))
        self.assertEqual(employee.estimated_budget, Decimal("17600"))
        self.assertEqual(employee.variance, Decimal("-2750"))
        self.assertEqual(
            employee.variance_ratio, Decimal("-2750") / Decimal("17600")
        )

    def test_positive_control_rate_increases_actual_before_inflation(self) -> None:
        self.control["Employee Cost"] = Decimal("10")

        report = calculate_forecast(
            self.data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )

        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertEqual(employee.actual_budget, Decimal("18150"))

    def test_forecast_rejects_adjustment_above_one_thousand_percent(self) -> None:
        self.control["Employee Cost"] = Decimal("1000.01")

        with self.assertRaisesRegex(ValueError, "±1% to ±1000%"):
            calculate_forecast(
                self.data,
                "MAR",
                "SGF2C1",
                self.control,
                self.expansion,
                self.inflation,
            )

    def test_january_uses_direct_user_rate_and_twenty_percent_suggestion(self) -> None:
        self.control["Employee Cost"] = Decimal("0")

        self.assertEqual(
            control_recommendations(self.data, "JAN", "SGF2C1")["Employee Cost"],
            Decimal("20"),
        )
        report = calculate_forecast(
            self.data,
            "JAN",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )
        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertEqual(employee.actual_budget, Decimal("11000"))

    def test_missing_previous_month_uses_ten_percent_trend_fallback(self) -> None:
        data = PivotData(
            totals={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("16000"),
                    Decimal("1000"),
                )
            },
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("15000")
            },
        )
        self.control["Employee Cost"] = Decimal("-10")

        recommendations = control_recommendations(data, "MAR", "SGF2C1")
        report = calculate_forecast(
            data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )

        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertEqual(recommendations["Employee Cost"], Decimal("10"))
        self.assertEqual(employee.actual_budget, Decimal("14850"))

    def test_all_scope_applies_user_rate_directly_to_annual_actuals(self) -> None:
        self.control["Employee Cost"] = Decimal("10")

        report = calculate_forecast(
            self.data,
            ALL_MONTHS,
            ALL_COST_CENTERS,
            self.control,
            self.expansion,
            self.inflation,
        )

        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertEqual(employee.actual_budget, Decimal("42350"))
        self.assertEqual(
            control_recommendations(self.data, ALL_MONTHS, ALL_COST_CENTERS)[
                "Employee Cost"
            ],
            Decimal("25"),
        )

    def test_estimated_budget_zero_leaves_variance_percentage_blank(self) -> None:
        data = PivotData(
            totals={
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("0"),
                    Decimal("0"),
                )
            },
            months=("JAN",),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100")
            },
        )

        report = calculate_forecast(
            data,
            "JAN",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )
        employee = next(
            line for line in report.lines if line.expense == "Employee Cost"
        )
        self.assertIsNone(employee.variance_ratio)

    def test_emergency_cost_reallocates_largest_underspends_across_scope(self) -> None:
        data = PivotData(
            totals={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("50"),
                ),
                ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("50"),
                    Decimal("20"),
                ),
                ("MAR", "SGF2C2", "Variable Cost", "Other Exp"): (
                    Decimal("100"),
                    Decimal("10"),
                ),
            },
            months=("FEB", "MAR"),
            cost_centers=("SGF2C1", "SGF2C2"),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("50"),
                ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): Decimal("30"),
                ("MAR", "SGF2C2", "Variable Cost", "Other Exp"): Decimal("90"),
            },
        )
        one_percent_inflation = {
            classification: Decimal("1")
            for classification in (
                "Fixed Cost",
                "Semi-Variable Cost",
                "Variable Cost",
            )
        }

        report = calculate_forecast(
            data,
            ("FEB", "MAR"),
            ("SGF2C1", "SGF2C2"),
            rate_map("0"),
            rate_map("0"),
            one_percent_inflation,
            Decimal("75"),
        )

        employee = next(line for line in report.lines if line.expense == "Employee Cost")
        other = next(line for line in report.lines if line.expense == "Other Exp")
        emergency = next(
            line for line in report.lines if line.classification == "Emergency Cost"
        )
        self.assertEqual(employee.actual_budget, Decimal("80.8"))
        self.assertEqual(employee.estimated_budget, Decimal("80.8"))
        self.assertEqual(employee.variance, Decimal("0.0"))
        self.assertEqual(other.actual_budget, Decimal("90.9"))
        self.assertEqual(other.estimated_budget, Decimal("96.7"))
        self.assertEqual(other.variance, Decimal("-5.8"))
        self.assertEqual(emergency.estimated_budget, Decimal("75"))
        self.assertEqual(emergency.actual_budget, Decimal("75"))
        self.assertEqual(emergency.variance, Decimal("0"))
        self.assertEqual(
            [
                (transfer.expense, transfer.amount)
                for transfer in report.emergency_transfers
            ],
            [
                ("Employee Cost", Decimal("70.7")),
                ("Other Exp", Decimal("4.3")),
            ],
        )
        total = grand_total_line(report.lines)
        self.assertEqual(total.estimated_budget, Decimal("252.5"))
        self.assertEqual(total.actual_budget, Decimal("246.7"))
        self.assertEqual(total.variance, Decimal("-5.8"))
        note = _emergency_transfer_note(report)
        self.assertIn("Employee Cost (Fixed Cost): 70.70", note)
        self.assertIn("Other Exp (Variable Cost): 4.30", note)

        partially_funded = calculate_forecast(
            data,
            ("FEB", "MAR"),
            ("SGF2C1", "SGF2C2"),
            rate_map("0"),
            rate_map("0"),
            one_percent_inflation,
            Decimal("100"),
        )
        emergency = next(
            line
            for line in partially_funded.lines
            if line.classification == "Emergency Cost"
        )
        total = grand_total_line(partially_funded.lines)
        self.assertEqual(emergency.estimated_budget, Decimal("80.8"))
        self.assertEqual(emergency.actual_budget, Decimal("100"))
        self.assertEqual(emergency.variance, Decimal("19.2"))
        self.assertEqual(total.estimated_budget, Decimal("252.5"))
        self.assertEqual(total.actual_budget, Decimal("271.7"))
        self.assertEqual(total.variance, Decimal("19.2"))

    def test_emergency_cost_without_underspend_is_unbudgeted_overspend(self) -> None:
        no_underspend_data = PivotData(
            totals={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("-100"),
                )
            },
            months=("MAR",),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("200")
            },
        )
        report = calculate_forecast(
            no_underspend_data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
            Decimal("25"),
        )
        emergency = next(
            line for line in report.lines if line.classification == "Emergency Cost"
        )

        self.assertEqual(emergency.estimated_budget, Decimal("0"))
        self.assertEqual(emergency.actual_budget, Decimal("25"))
        self.assertEqual(emergency.variance, Decimal("25"))
        self.assertIsNone(emergency.variance_ratio)
        self.assertEqual(report.emergency_transfers, ())
        self.assertIn(
            "No forecast underspend was available",
            _emergency_transfer_note(report),
        )

    def test_blank_emergency_cost_preserves_existing_forecast(self) -> None:
        without_emergency = calculate_forecast(
            self.data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )
        blank_emergency = calculate_forecast(
            self.data,
            "MAR",
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
            None,
        )

        self.assertEqual(without_emergency, blank_emergency)
        self.assertFalse(
            any(line.classification == "Emergency Cost" for line in blank_emergency.lines)
        )

    def test_partial_all_scopes_are_supported(self) -> None:
        month_all_centers = calculate_forecast(
            self.data,
            "MAR",
            ALL_COST_CENTERS,
            self.control,
            self.expansion,
            self.inflation,
        )
        all_months_center = calculate_forecast(
            self.data,
            ALL_MONTHS,
            "SGF2C1",
            self.control,
            self.expansion,
            self.inflation,
        )

        self.assertEqual(month_all_centers.month, "MAR")
        self.assertEqual(month_all_centers.cost_center, ALL_COST_CENTERS)
        self.assertEqual(all_months_center.month, ALL_MONTHS)
        self.assertEqual(all_months_center.cost_center, "SGF2C1")
        self.assertEqual(
            next(
                line.actual_budget
                for line in month_all_centers.lines
                if line.expense == "Employee Cost"
            ),
            Decimal("16500"),
        )
        self.assertEqual(
            next(
                line.actual_budget
                for line in all_months_center.lines
                if line.expense == "Employee Cost"
            ),
            Decimal("38500"),
        )

    def test_control_recommendation_pools_center_and_month_pairs_by_spend(self) -> None:
        data = PivotData(
            totals={},
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1", "SGF2C2"),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("120"),
                ("FEB", "SGF2C2", "Fixed Cost", "Employee Cost"): Decimal("900"),
                ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): Decimal("945"),
            },
        )

        recommendation = control_recommendations(
            data, "MAR", ("SGF2C1", "SGF2C2")
        )["Employee Cost"]

        self.assertEqual(recommendation, Decimal("6.5"))

    def test_multi_month_recommendation_weights_each_month_by_previous_actual(self) -> None:
        data = PivotData(
            totals={},
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("JAN", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100"),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("120"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("180"),
            },
        )

        recommendation = control_recommendations(
            data, ("FEB", "MAR"), "SGF2C1"
        )["Employee Cost"]

        self.assertEqual(recommendation, Decimal("80") / Decimal("220") * 100)

    def test_forecast_sums_selected_months_and_centers_before_adjustment(self) -> None:
        data = PivotData(
            totals={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("100"),
                    Decimal("0"),
                ),
                ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): (
                    Decimal("200"),
                    Decimal("0"),
                ),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): (
                    Decimal("300"),
                    Decimal("0"),
                ),
            },
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1", "SGF2C2"),
            actual_amounts={
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("40"),
                ("MAR", "SGF2C2", "Fixed Cost", "Employee Cost"): Decimal("60"),
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("20"),
            },
        )
        inflation = {
            "Fixed Cost": Decimal("1"),
            "Semi-Variable Cost": Decimal("1"),
            "Variable Cost": Decimal("1"),
        }

        report = calculate_forecast(
            data,
            ("FEB", "MAR"),
            ("SGF2C1", "SGF2C2"),
            self.control,
            self.expansion,
            inflation,
        )

        employee = next(line for line in report.lines if line.expense == "Employee Cost")
        self.assertEqual(employee.estimated_budget, Decimal("600") * Decimal("1.01"))
        self.assertEqual(employee.actual_budget, Decimal("120") * Decimal("1.01"))
        self.assertEqual(employee.base_actual_budget, Decimal("120"))
        self.assertEqual(report.month, "FEB, MAR")
        self.assertEqual(report.cost_center, ALL_COST_CENTERS)

    def test_cost_control_assessment_ranks_top_two_favorable_and_unfavorable(self) -> None:
        lines = (
            ForecastLine(
                "Fixed Cost", "Employee Cost", None, Decimal("800"), None, None,
                Decimal("1000"),
            ),
            ForecastLine(
                "Semi-Variable Cost", "Consultancy Expenses", None,
                Decimal("50"), None, None, Decimal("100"),
            ),
            ForecastLine(
                "Variable Cost", "Other Exp", None, Decimal("9900"), None,
                None, Decimal("10000"),
            ),
            ForecastLine(
                "Fixed Cost", "Conference Expenses", None, Decimal("1150"),
                None, None, Decimal("1000"),
            ),
            ForecastLine(
                "Semi-Variable Cost", "Domestic Travel Cost", None,
                Decimal("180"), None, None, Decimal("100"),
            ),
            ForecastLine(
                "Variable Cost", "Foreign Travel Cost", None, Decimal("10100"),
                None, None, Decimal("10000"),
            ),
        )

        assessment = assess_cost_control(lines)

        self.assertEqual(
            [(driver.expense, driver.variance) for driver in assessment.favorable],
            [
                ("Employee Cost", Decimal("200.00")),
                ("Other Exp", Decimal("100.00")),
            ],
        )
        self.assertEqual(
            [(driver.expense, driver.variance) for driver in assessment.unfavorable],
            [
                ("Conference Expenses", Decimal("-150.00")),
                ("Foreign Travel Cost", Decimal("-100.00")),
            ],
        )
        self.assertEqual(assessment.favorable_total, Decimal("300.00"))
        self.assertEqual(assessment.unfavorable_total, Decimal("250.00"))
        self.assertEqual(assessment.base_actual_total, Decimal("22200"))
        self.assertEqual(assessment.forecast_actual_total, Decimal("22180"))
        self.assertTrue(assessment.has_comparable_data)
        self.assertTrue(assessment.achieved)

    def test_cost_control_assessment_handles_missing_and_zero_baselines(self) -> None:
        assessment = assess_cost_control(
            (
                ForecastLine(
                    "Fixed Cost", "Employee Cost", None, Decimal("100"),
                    None, None, Decimal("0"),
                ),
                ForecastLine(
                    "Variable Cost", "Other Exp", None, Decimal("100"),
                    None, None, None,
                ),
            )
        )

        self.assertTrue(assessment.has_comparable_data)
        self.assertEqual(len(assessment.unfavorable), 1)
        self.assertEqual(assessment.unfavorable[0].variance, Decimal("-100.00"))
        self.assertIsNone(assessment.unfavorable[0].variance_ratio)
        self.assertFalse(assessment.achieved)

    def test_expansion_suggestions_match_agreed_expense_rates_and_colors(self) -> None:
        self.assertEqual(
            EXPANSION_RECOMMENDATIONS["Employee Cost"],
            (Decimal("100"), "red"),
        )
        self.assertEqual(
            EXPANSION_RECOMMENDATIONS["Conference Expenses"],
            (Decimal("-20"), "blue"),
        )
        self.assertEqual(
            EXPANSION_RECOMMENDATIONS["Foreign Travel Cost"],
            (Decimal("-20"), "red"),
        )


class ForecastInputValidationTests(unittest.TestCase):
    def test_forecast_report_return_state_records_current_scope(self) -> None:
        app = object.__new__(ForecastApp)
        app.month_listbox = Listbox(("All months", "JAN", "FEB"), (2,))
        app.center_listbox = Listbox(
            ("All cost centers", "SGF2C1", "SGF2C2"), (2,)
        )

        app._remember_input_scope()

        self.assertEqual(app._return_month_selection, ("FEB",))
        self.assertEqual(app._return_center_selection, ("SGF2C2",))

    def test_return_scope_restores_multi_select_months_and_centers(self) -> None:
        months = Listbox(("All months", "JAN", "FEB", "MAR"), (1,))
        centers = Listbox(
            ("All cost centers", "SGF2C1", "SGF2C2", "SGF2C3"), (1,)
        )

        selected_months = _selection_values(("FEB", "MAR"))
        selected_centers = _selection_values(("SGF2C2", "SGF2C3"))
        _restore_listbox_selection(months, selected_months, "JAN")
        _restore_listbox_selection(centers, selected_centers, "SGF2C1")

        self.assertEqual(
            tuple(months.get(index) for index in sorted(months.selected)),
            ("FEB", "MAR"),
        )
        self.assertEqual(
            tuple(centers.get(index) for index in sorted(centers.selected)),
            ("SGF2C2", "SGF2C3"),
        )

    def test_return_scope_falls_back_when_saved_values_are_unavailable(self) -> None:
        months = Listbox(("All months", "JAN", "FEB"))

        _restore_listbox_selection(months, ("DEC",), "JAN")

        self.assertEqual(
            tuple(months.get(index) for index in sorted(months.selected)),
            ("JAN",),
        )

    def test_forecast_money_format_supports_inr_and_millions(self) -> None:
        amount = Decimal("1234567.89")

        self.assertEqual(_format_money(amount, "INR"), "₹12,34,567.89")
        self.assertEqual(_format_money(amount, "MILLIONS"), "₹1.23M")

    def test_optional_emergency_cost_accepts_blank_and_nonnegative_amounts(self) -> None:
        self.assertIsNone(parse_optional_emergency_cost(""))
        self.assertIsNone(parse_optional_emergency_cost("0"))
        self.assertEqual(
            parse_optional_emergency_cost("1,234.50"),
            Decimal("1234.50"),
        )
        self.assertEqual(
            parse_optional_emergency_cost("1000000000000"),
            Decimal("1000000000000"),
        )
        for value in ("-1", "NaN", "invalid", "12,34"):
            with self.subTest(value=value), self.assertRaisesRegex(
                ValueError, "non-negative amount"
            ):
                parse_optional_emergency_cost(value)

    def test_recommendation_rate_format_keeps_at_most_two_decimals(self) -> None:
        self.assertEqual(_format_recommendation_rate(Decimal("20")), "+20%")
        self.assertEqual(_format_recommendation_rate(Decimal("-20.5")), "-20.5%")
        self.assertEqual(_format_recommendation_rate(Decimal("36.418")), "+36.42%")

    def test_signed_percentage_requires_explicit_sign_and_accepts_zero(self) -> None:
        self.assertEqual(
            parse_signed_percentage("-10.5%", "Control rate"),
            Decimal("-10.5"),
        )
        self.assertEqual(
            parse_signed_percentage("+0%", "Control rate"),
            Decimal("0"),
        )
        with self.assertRaisesRegex(ValueError, "explicit"):
            parse_signed_percentage("10%", "Control rate")

    def test_adjustment_rates_allow_signed_one_through_one_thousand(self) -> None:
        self.assertEqual(
            parse_adjustment_percentage("+1%", "Control rate"),
            Decimal("1"),
        )
        self.assertEqual(
            parse_adjustment_percentage("-1000%", "Control rate"),
            Decimal("-1000"),
        )
        self.assertEqual(
            parse_adjustment_percentage(
                "+0%", "Control rate", allow_automatic_zero=True
            ),
            Decimal("0"),
        )
        for value in ("+0%", "-0%", "+0.5%", "-1000.01%"):
            with self.subTest(value=value), self.assertRaisesRegex(
                ValueError, "±1% to ±1000%"
            ):
                parse_adjustment_percentage(value, "Control rate")

    def test_recommendation_clamping_preserves_sign_and_allowed_limits(self) -> None:
        cases = (
            (None, Decimal("0")),
            (Decimal("0"), Decimal("0")),
            (Decimal("0.5"), Decimal("1")),
            (Decimal("-0.5"), Decimal("-1")),
            (Decimal("1000"), Decimal("1000")),
            (Decimal("-1200"), Decimal("-1000")),
            (Decimal("1200"), Decimal("1000")),
        )
        for recommendation, expected in cases:
            with self.subTest(recommendation=recommendation):
                self.assertEqual(
                    clamp_recommendation_rate(recommendation), expected
                )

    def test_invalid_manual_adjustment_shows_error_on_focus_out(self) -> None:
        self.app = object.__new__(ForecastApp)
        self.app.input_values = {
            "control": {"Employee Cost": StringVariable("+0%")},
            "expansion": {},
        }
        self.app._automatic_zero_fields = set()
        self.app.window = object()
        self.app._update_next_state = lambda: None

        with patch("forecast.messagebox.showerror") as showerror:
            self.app._validate_rate_on_focus_out("control", "Employee Cost")

        showerror.assert_called_once()
        self.assertIn("Control Overspending — Employee Cost", showerror.call_args.args[1])
        self.assertIn("±1% to ±1000%", showerror.call_args.args[1])

    def test_invalid_inflation_shows_error_on_focus_out(self) -> None:
        self.app = object.__new__(ForecastApp)
        self.app.inflation_values = {
            "Fixed Cost": StringVariable("51"),
            "Semi-Variable Cost": StringVariable(),
            "Variable Cost": StringVariable(),
        }
        self.app.window = object()
        self.app._required_inflation_fields = set()
        self.app._update_next_state = lambda: None

        with patch("forecast.messagebox.showerror") as showerror:
            self.app._validate_inflation_on_focus_out("Fixed Cost")

        showerror.assert_called_once()
        self.assertIn("1% to 50%", showerror.call_args.args[1])
        self.assertIn("Fixed Cost", showerror.call_args.args[1])
        self.assertEqual(self.app.inflation_values["Fixed Cost"].get(), "")
        self.assertIn("Fixed Cost", self.app._required_inflation_fields)

    def test_blank_inflation_uses_eight_percent_and_zero_is_rejected(self) -> None:
        rates = parse_inflation_rates(
            {
                "Fixed Cost": "",
                "Semi-Variable Cost": "3.5",
                "Variable Cost": "50",
            }
        )
        self.assertEqual(rates["Fixed Cost"], Decimal("8"))
        self.assertEqual(rates["Semi-Variable Cost"], Decimal("3.5"))
        self.assertEqual(rates["Variable Cost"], Decimal("50"))

        with self.assertRaisesRegex(ValueError, "1% to 50%"):
            parse_inflation_rates(
                {
                    "Fixed Cost": "0",
                    "Semi-Variable Cost": "8",
                    "Variable Cost": "8",
                }
            )

        with self.assertRaisesRegex(ValueError, "1% to 50%"):
            parse_inflation_rates(
                {
                    "Fixed Cost": "8",
                    "Semi-Variable Cost": "51",
                    "Variable Cost": "8",
                }
            )

    def test_grand_total_uses_total_variance_over_total_estimated_budget(self) -> None:
        total = grand_total_line(
            (
                ForecastLine(
                    "Fixed Cost",
                    "Employee Cost",
                    Decimal("100"),
                    Decimal("120"),
                    Decimal("20"),
                    Decimal("0.2"),
                ),
                ForecastLine(
                    "Variable Cost",
                    "Other Exp",
                    Decimal("50"),
                    Decimal("40"),
                    Decimal("-10"),
                    Decimal("-0.2"),
                ),
            )
        )

        self.assertIsNotNone(total)
        self.assertEqual(total.estimated_budget, Decimal("150"))
        self.assertEqual(total.actual_budget, Decimal("160"))
        self.assertEqual(total.variance, Decimal("10"))
        self.assertEqual(total.variance_ratio, Decimal("10") / Decimal("150"))

    def test_variance_bar_colors_and_directions_match_the_agreed_layout(self) -> None:
        negative = variance_bar_geometry(Decimal("-0.5"), Decimal("1"))
        positive = variance_bar_geometry(Decimal("0.5"), Decimal("1"))
        zero = variance_bar_geometry(Decimal("0"), Decimal("1"))

        self.assertEqual(negative, (6, 75, "#175CD3"))
        self.assertEqual(positive, (75, 144, "#B42318"))
        self.assertEqual(zero, (143, 144, "#175CD3"))

    def test_missing_variance_percentage_is_rendered_blank(self) -> None:
        self.assertEqual(_format_variance_percent(None), "")


class ForecastRecommendationPromptTests(unittest.TestCase):
    def setUp(self) -> None:
        self.data = PivotData(
            totals={},
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("150"),
            },
        )
        self.app = object.__new__(ForecastApp)
        self.app.data = self.data
        self.app.month_var = StringVariable("MAR")
        self.app.center_var = StringVariable("SGF2C1")
        self.app.window = object()
        self.app.input_values = {
            group: {
                expense: StringVariable()
                for expense in rules.EXPENSE_ROWS
            }
            for group in ("control", "expansion")
        }
        self.app.inflation_values = {
            classification: StringVariable()
            for classification in ("Fixed Cost", "Semi-Variable Cost", "Variable Cost")
        }
        self.app.emergency_cost_value = StringVariable()
        self.app._automatic_zero_fields = set()
        self.app._required_inflation_fields = set()
        self.app._awaiting_manual_rates = False
        self.app._update_next_state = lambda: None

    @patch("forecast.messagebox.askyesno", return_value=True)
    def test_prompt_identifies_both_sections_and_preserves_manual_rate(
        self, askyesno
    ) -> None:
        self.app.input_values["control"]["Other Exp"].set("-12%")

        self.assertTrue(self.app._complete_empty_rates())

        self.assertEqual(
            self.app.input_values["control"]["Employee Cost"].get(), "+50%"
        )
        self.assertEqual(
            self.app.input_values["control"]["Other Exp"].get(), "-12%"
        )
        self.assertEqual(
            self.app.input_values["expansion"]["Employee Cost"].get(), "+100%"
        )
        message = askyesno.call_args.args[1]
        self.assertEqual(message.count("Employee Cost"), 2)
        self.assertIn("Control Overspending — Employee Cost", message)
        self.assertIn("Expand Activity — Employee Cost", message)

    @patch("forecast.messagebox.askyesno", return_value=False)
    def test_declining_prompt_keeps_recommended_fields_empty(self, askyesno) -> None:
        self.assertFalse(self.app._complete_empty_rates())

        self.assertEqual(
            self.app.input_values["control"]["Employee Cost"].get(), ""
        )
        self.assertTrue(self.app._awaiting_manual_rates)
        askyesno.assert_called_once()

    @patch("forecast.messagebox.askyesno")
    def test_unavailable_trend_silently_fills_zero(self, askyesno) -> None:
        self.app.data = PivotData(
            totals={},
            months=("JAN", "FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={},
        )
        self.app.month_var.set(ALL_MONTHS)
        self.app.center_var.set(ALL_COST_CENTERS)
        for variable in self.app.input_values["expansion"].values():
            variable.set("+0%")

        self.assertTrue(self.app._complete_empty_rates())

        self.assertTrue(
            all(
                variable.get() == "+0%"
                for variable in self.app.input_values["control"].values()
            )
        )
        askyesno.assert_not_called()

    def test_next_allows_recommendation_prompt_then_requires_manual_rates_on_no(
        self,
    ) -> None:
        self.app.next_button = Button()
        del self.app._update_next_state

        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "normal")

    def test_optional_emergency_cost_does_not_block_next_but_invalid_amount_does(self) -> None:
        self.app.next_button = Button()
        del self.app._update_next_state

        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "normal")

        self.app.emergency_cost_value.set("-100")
        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "disabled")

        self.app.emergency_cost_value.set("")
        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "normal")

        self.app._awaiting_manual_rates = True
        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "disabled")

        for variables in self.app.input_values.values():
            for variable in variables.values():
                variable.set("+1%")
        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "normal")

    def test_invalid_manual_adjustment_keeps_next_clickable_and_blocks_report(self) -> None:
        del self.app._update_next_state
        self.app.input_values["control"]["Employee Cost"].set("+0%")
        for variables in self.app.input_values.values():
            for expense, variable in variables.items():
                if not variable.get():
                    variable.set("+1%")
        entry = Entry()
        key = ("control", "Employee Cost")
        self.app.rate_entries = {key: entry}
        self.app._rate_entry_styles = {key: "TEntry"}
        self.app.next_button = Button()

        self.app._update_next_state()

        self.assertEqual(self.app.next_button.state, "normal")
        self.assertEqual(entry.style, "ForecastInvalid.TEntry")
        with patch("forecast.messagebox.showerror") as showerror:
            self.app._show_report()
            self.app._show_report()

        self.assertEqual(showerror.call_count, 2)
        warning = showerror.call_args.args[1]
        self.assertIn("Control Overspending — Employee Cost: +0%", warning)

        self.app.input_values["control"]["Employee Cost"].set("+1%")
        self.app._update_next_state()
        self.assertEqual(entry.style, "TEntry")

    def test_invalid_inflation_is_cleared_and_requires_manual_correction(self) -> None:
        self.app.next_button = Button()
        del self.app._update_next_state
        self.app.inflation_values["Fixed Cost"].set("51")
        entry = Entry()
        self.app.inflation_entries = {"Fixed Cost": entry}
        self.app._inflation_entry_styles = {"Fixed Cost": "TEntry"}

        with patch("forecast.messagebox.showerror") as showerror:
            self.app._validate_inflation_on_focus_out("Fixed Cost")

        showerror.assert_called_once()
        self.assertIn("Fixed Cost", showerror.call_args.args[1])
        self.assertEqual(self.app.inflation_values["Fixed Cost"].get(), "")
        self.assertIn("Fixed Cost", self.app._required_inflation_fields)
        self.assertEqual(entry.style, "ForecastInvalid.TEntry")
        self.assertEqual(self.app.next_button.state, "disabled")

        self.app.inflation_values["Fixed Cost"].set("50")
        self.app._inflation_changed("Fixed Cost")
        self.assertNotIn("Fixed Cost", self.app._required_inflation_fields)
        self.assertEqual(entry.style, "TEntry")
        self.assertEqual(self.app.next_button.state, "normal")

    def test_scope_change_resets_adjustment_and_inflation_inputs(self) -> None:
        for variables in self.app.input_values.values():
            for variable in variables.values():
                variable.set("+10%")
        for variable in self.app.inflation_values.values():
            variable.set("12")
        self.app.emergency_cost_value.set("250")
        self.app._automatic_zero_fields.add(("control", "Other Exp"))
        self.app._required_inflation_fields.add("Fixed Cost")
        self.app._awaiting_manual_rates = True
        self.app.month_var.set(ALL_MONTHS)
        self.app.center_var.set(ALL_COST_CENTERS)
        self.app.scope_message = Label()
        self.app.suggestion_labels = {
            expense: Label() for expense in rules.EXPENSE_ROWS
        }

        self.app._refresh_suggestions(tk.Event())

        self.assertTrue(
            all(
                not variable.get()
                for variables in self.app.input_values.values()
                for variable in variables.values()
            )
        )
        self.assertTrue(
            all(not variable.get() for variable in self.app.inflation_values.values())
        )
        self.assertEqual(self.app.emergency_cost_value.get(), "")
        self.assertFalse(self.app._automatic_zero_fields)
        self.assertFalse(self.app._required_inflation_fields)
        self.assertFalse(self.app._awaiting_manual_rates)

    def test_over_limit_recommendation_keeps_next_available(self) -> None:
        self.app.data = PivotData(
            totals={},
            months=("FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("1"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("12"),
            },
        )
        self.app.next_button = Button()
        self.app.inflation_values = {
            classification: StringVariable()
            for classification in ("Fixed Cost", "Semi-Variable Cost", "Variable Cost")
        }
        self.app.scope_message = Label()
        self.app.suggestion_labels = {
            expense: Label() for expense in rules.EXPENSE_ROWS
        }
        del self.app._update_next_state

        with patch("forecast.messagebox.showerror") as showerror:
            self.app._refresh_suggestions(tk.Event())
        showerror.assert_not_called()
        self.assertEqual(self.app.next_button.state, "normal")

        self.app.input_values["control"]["Employee Cost"].set("-1000%")
        self.app._update_next_state()
        self.assertEqual(self.app.next_button.state, "normal")

    @patch("forecast.messagebox.askyesno", return_value=True)
    def test_out_of_range_trend_is_clamped_in_next_prompt(self, askyesno) -> None:
        self.app.data = PivotData(
            totals={},
            months=("FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("1"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("12"),
            },
        )
        self.app.input_values["control"]["Employee Cost"].set("")
        for expense, variable in self.app.input_values["control"].items():
            if expense != "Employee Cost":
                variable.set("+1%")
        for variable in self.app.input_values["expansion"].values():
            variable.set("+1%")

        self.assertTrue(self.app._complete_empty_rates())
        self.assertEqual(
            self.app.input_values["control"]["Employee Cost"].get(), "+1000%"
        )
        askyesno.assert_called_once()

    def test_autofill_fills_blanks_clamps_rates_and_preserves_manual_values(self) -> None:
        self.app.data = PivotData(
            totals={},
            months=("FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("1"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("12"),
            },
        )
        self.app.input_values["control"]["Other Exp"].set("-12%")
        self.app.input_values["expansion"]["Other Exp"].set("+55%")

        self.app._autofill_recommendations()

        self.assertEqual(
            self.app.input_values["control"]["Employee Cost"].get(), "+1000%"
        )
        self.assertEqual(
            self.app.input_values["control"]["Other Exp"].get(), "-12%"
        )
        self.assertEqual(
            self.app.input_values["expansion"]["Other Exp"].get(), "+55%"
        )
        self.assertTrue(
            all(
                variable.get()
                for variables in self.app.input_values.values()
                for variable in variables.values()
            )
        )
        self.assertTrue(
            all(
                self.app.input_values["control"][expense].get() == "+0%"
                for expense in rules.EXPENSE_ROWS
                if expense not in ("Employee Cost", "Other Exp")
            )
        )

    def test_exact_zero_control_trend_autofills_valid_plus_zero(self) -> None:
        self.app.data = PivotData(
            totals={},
            months=("FEB", "MAR"),
            cost_centers=("SGF2C1",),
            actual_amounts={
                ("FEB", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100"),
                ("MAR", "SGF2C1", "Fixed Cost", "Employee Cost"): Decimal("100"),
            },
        )

        self.app._autofill_recommendations()

        self.assertEqual(
            self.app.input_values["control"]["Employee Cost"].get(), "+0%"
        )
        self.assertIn(
            ("control", "Employee Cost"), self.app._automatic_zero_fields
        )
        self.app._collect_inputs()

    @patch("forecast.messagebox.askyesno", return_value=False)
    def test_cancel_clear_preserves_adjustments_and_inflation(self, askyesno) -> None:
        for variables in self.app.input_values.values():
            for variable in variables.values():
                variable.set("+10%")
        for variable in self.app.inflation_values.values():
            variable.set("12")
        self.app._automatic_zero_fields.add(("control", "Other Exp"))
        self.app._required_inflation_fields.add("Fixed Cost")
        self.app._awaiting_manual_rates = True

        self.app._clear_adjustment_rates()

        self.assertTrue(
            all(
                variable.get() == "+10%"
                for variables in self.app.input_values.values()
                for variable in variables.values()
            )
        )
        self.assertTrue(
            all(variable.get() == "12" for variable in self.app.inflation_values.values())
        )
        self.assertIn(("control", "Other Exp"), self.app._automatic_zero_fields)
        self.assertIn("Fixed Cost", self.app._required_inflation_fields)
        self.assertTrue(self.app._awaiting_manual_rates)
        askyesno.assert_called_once()

    @patch("forecast.messagebox.askyesno", return_value=True)
    def test_confirmed_clear_removes_both_adjustment_sections_only(self, askyesno) -> None:
        for variables in self.app.input_values.values():
            for variable in variables.values():
                variable.set("+10%")
        self.app.inflation_values["Fixed Cost"].set("")
        self.app.inflation_values["Semi-Variable Cost"].set("15")
        self.app._automatic_zero_fields.add(("control", "Employee Cost"))
        self.app._required_inflation_fields.add("Fixed Cost")
        self.app._awaiting_manual_rates = True
        self.app.emergency_cost_value.set("75")
        self.app.month_var.set(ALL_MONTHS)
        self.app.center_var.set(ALL_COST_CENTERS)

        self.app._clear_adjustment_rates()

        self.assertTrue(
            all(
                not variable.get()
                for variables in self.app.input_values.values()
                for variable in variables.values()
            )
        )
        self.assertEqual(self.app.inflation_values["Fixed Cost"].get(), "")
        self.assertEqual(self.app.inflation_values["Semi-Variable Cost"].get(), "15")
        self.assertEqual(self.app.inflation_values["Variable Cost"].get(), "")
        self.assertEqual(self.app.emergency_cost_value.get(), "75")
        self.assertIn("Fixed Cost", self.app._required_inflation_fields)
        self.assertFalse(self.app._automatic_zero_fields)
        self.assertFalse(self.app._awaiting_manual_rates)
        self.assertIn("All months | All cost centers", askyesno.call_args.args[1])


if __name__ == "__main__":
    unittest.main()
