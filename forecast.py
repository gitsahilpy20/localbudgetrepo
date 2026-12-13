from __future__ import annotations

import re
import tkinter as tk
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from functools import partial
from tkinter import messagebox, ttk
from typing import Mapping, Protocol, Sequence

import main as rules

ALL_MONTHS = "All months"
ALL_COST_CENTERS = "All cost centers"
DEFAULT_INFLATION_PERCENT = Decimal("8")
MIN_ADJUSTMENT_PERCENT = Decimal("1")
MAX_ADJUSTMENT_PERCENT = Decimal("1000")
JANUARY_CONTROL_RECOMMENDATION = Decimal("20")
BROKEN_TREND_RECOMMENDATION = Decimal("10")
EXPANSION_RECOMMENDATIONS: dict[str, tuple[Decimal, str]] = {
    "Employee Cost": (Decimal("100"), "red"),
    "Other Exp": (Decimal("20"), "red"),
    "Consultancy Expenses": (Decimal("30"), "red"),
    "Conference Expenses": (Decimal("-20"), "blue"),
    "Domestic Travel Cost": (Decimal("20"), "red"),
    "Foreign Travel Cost": (Decimal("-20"), "red"),
}
CLASSIFICATIONS = ("Fixed Cost", "Semi-Variable Cost", "Variable Cost")
RATE_GROUP_LABELS = {
    "control": "Control Overspending",
    "expansion": "Expand Activity",
}
INVALID_RATE_ENTRY_STYLE = "ForecastInvalid.TEntry"
DISPLAY_INR = "INR"
DISPLAY_MILLIONS = "MILLIONS"

ExpenseKey = tuple[str, str, str, str]
ClassificationExpenseKey = tuple[str, str]


class ForecastData(Protocol):
    totals: Mapping[ExpenseKey, tuple[Decimal, Decimal]]
    actual_amounts: Mapping[ExpenseKey, Decimal]
    months: tuple[str, ...]
    cost_centers: tuple[str, ...]


@dataclass(frozen=True)
class ForecastLine:
    classification: str
    expense: str
    estimated_budget: Decimal | None
    actual_budget: Decimal | None
    variance: Decimal | None
    variance_ratio: Decimal | None
    base_actual_budget: Decimal | None = None


@dataclass(frozen=True)
class EmergencyBudgetTransfer:
    classification: str
    expense: str
    amount: Decimal


@dataclass(frozen=True)
class ForecastReport:
    month: str
    cost_center: str
    lines: tuple[ForecastLine, ...]
    emergency_cost_amount: Decimal | None = None
    emergency_transfers: tuple[EmergencyBudgetTransfer, ...] = ()


@dataclass(frozen=True)
class CostControlDriver:
    classification: str
    expense: str
    base_actual: Decimal
    forecast_actual: Decimal
    variance: Decimal
    variance_ratio: Decimal | None


@dataclass(frozen=True)
class CostControlAssessment:
    favorable: tuple[CostControlDriver, ...]
    unfavorable: tuple[CostControlDriver, ...]
    favorable_total: Decimal
    unfavorable_total: Decimal
    has_comparable_data: bool
    achieved: bool | None
    base_actual_total: Decimal | None
    forecast_actual_total: Decimal | None


def parse_signed_percentage(value: str, field_name: str) -> Decimal:
    text = value.strip().replace(",", "")
    if not re.fullmatch(r"[+-]\s*(?:\d+(?:\.\d*)?|\.\d+)\s*%?", text):
        raise ValueError(
            f"{field_name} must include an explicit + or - sign, for example +10%."
        )
    text = text.replace("%", "").replace(" ", "")
    try:
        percentage = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"{field_name} is not a valid percentage.") from exc
    if not percentage.is_finite():
        raise ValueError(f"{field_name} must be a finite percentage.")
    return percentage


def parse_adjustment_percentage(
    value: str, field_name: str, *, allow_automatic_zero: bool = False
) -> Decimal:
    percentage = parse_signed_percentage(value, field_name)
    if percentage == 0 and allow_automatic_zero:
        return percentage
    if not MIN_ADJUSTMENT_PERCENT <= abs(percentage) <= MAX_ADJUSTMENT_PERCENT:
        raise ValueError(
            f"{field_name} must be from ±1% to ±1000%."
        )
    return percentage


def _is_fillable_adjustment_rate(rate: Decimal) -> bool:
    return (
        rate.is_finite()
        and MIN_ADJUSTMENT_PERCENT <= abs(rate) <= MAX_ADJUSTMENT_PERCENT
    )


def clamp_recommendation_rate(rate: Decimal | None) -> Decimal:
    if rate is None or rate == 0:
        return Decimal(0)
    if not rate.is_finite():
        raise ValueError("Recommendation rates must be finite.")
    magnitude = min(
        max(abs(rate), MIN_ADJUSTMENT_PERCENT),
        MAX_ADJUSTMENT_PERCENT,
    )
    return magnitude if rate > 0 else -magnitude


def parse_inflation_rates(values: Mapping[str, str]) -> dict[str, Decimal]:
    rates: dict[str, Decimal] = {}
    for classification in CLASSIFICATIONS:
        text = values.get(classification, "").strip().replace("%", "")
        if not text:
            rate = DEFAULT_INFLATION_PERCENT
        else:
            try:
                rate = Decimal(text)
            except InvalidOperation as exc:
                raise ValueError(
                    f"Inflation for {classification} must be a number from 1% to 50%."
                ) from exc
        if not rate.is_finite() or not Decimal("1") <= rate <= Decimal("50"):
            raise ValueError(
                f"Inflation for {classification} must be from 1% to 50%."
            )
        rates[classification] = rate
    return rates


def parse_optional_emergency_cost(value: str) -> Decimal | None:
    text = value.strip()
    if not text:
        return None
    if not re.fullmatch(
        r"\+?(?:(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d*)?|\.\d+)",
        text,
    ):
        raise ValueError("Emergency cost must be a non-negative amount.")
    try:
        amount = Decimal(text.replace(",", ""))
    except InvalidOperation as exc:
        raise ValueError("Emergency cost must be a non-negative amount.") from exc
    if not amount.is_finite() or amount < 0:
        raise ValueError("Emergency cost must be a non-negative amount.")
    return amount if amount != 0 else None


def control_recommendations(
    data: ForecastData,
    month: str | Sequence[str],
    cost_center: str | Sequence[str],
) -> dict[str, Decimal | None]:
    selected_months = _normalize_scope_selection(
        month, ALL_MONTHS, data.months, "month"
    )
    selected_centers = _normalize_scope_selection(
        cost_center, ALL_COST_CENTERS, data.cost_centers, "cost center"
    )
    if selected_months == ("JAN",):
        return {
            expense: JANUARY_CONTROL_RECOMMENDATION
            for expense in rules.EXPENSE_ROWS
        }

    actuals_by_month_center_expense: defaultdict[
        tuple[str, str, str], Decimal
    ] = defaultdict(Decimal)
    present: set[tuple[str, str, str]] = set()
    for (record_month, record_center, _, expense), actual in data.actual_amounts.items():
        if record_center not in selected_centers:
            continue
        key = (record_month, record_center, expense)
        actuals_by_month_center_expense[key] += actual
        present.add(key)

    recommendations: dict[str, Decimal | None] = {}
    for expense in rules.EXPENSE_ROWS:
        base_total = Decimal(0)
        change_total = Decimal(0)
        has_current_actual = False
        has_broken_comparison = False

        for selected_month in selected_months:
            if selected_month == "JAN":
                continue
            previous_month = rules.MONTHS[rules.MONTHS.index(selected_month) - 1]
            for center in selected_centers:
                current_key = (selected_month, center, expense)
                previous_key = (previous_month, center, expense)
                if current_key not in present:
                    continue
                has_current_actual = True
                previous_actual = actuals_by_month_center_expense.get(
                    previous_key, Decimal(0)
                )
                if previous_key not in present or previous_actual == 0:
                    has_broken_comparison = True
                    continue
                current_actual = actuals_by_month_center_expense[current_key]
                base_total += previous_actual
                change_total += current_actual - previous_actual

        if base_total != 0:
            recommendations[expense] = change_total / base_total * Decimal(100)
        elif has_broken_comparison:
            recommendations[expense] = BROKEN_TREND_RECOMMENDATION
        elif has_current_actual:
            recommendations[expense] = BROKEN_TREND_RECOMMENDATION
        else:
            recommendations[expense] = None
    return recommendations


def _normalize_scope_selection(
    selection: str | Sequence[str],
    all_option: str,
    available_values: Sequence[str],
    field_name: str,
) -> tuple[str, ...]:
    available = tuple(available_values)
    if not available:
        raise ValueError(f"No {field_name} values are available.")
    values = (selection,) if isinstance(selection, str) else tuple(selection)
    if not values:
        raise ValueError(f"Select at least one {field_name}.")
    if all_option in values:
        if len(values) != 1:
            raise ValueError(
                f"Select {all_option} by itself or choose specific {field_name}s."
            )
        return available
    unknown = [value for value in values if value not in available]
    if unknown:
        raise ValueError(f"Unknown {field_name}(s): {', '.join(unknown)}.")
    selected = set(values)
    return tuple(value for value in available if value in selected)


def _scope_selection_label(
    selection: str | Sequence[str],
    selected: Sequence[str],
    available: Sequence[str],
    all_option: str,
) -> str:
    requested = (selection,) if isinstance(selection, str) else tuple(selection)
    if all_option in requested or (
        len(available) > 1 and set(requested) == set(available)
    ):
        return all_option
    return ", ".join(selected)


def _selection_values(selection: str | Sequence[str]) -> tuple[str, ...]:
    return (selection,) if isinstance(selection, str) else tuple(selection)


def _restore_listbox_selection(
    listbox: tk.Listbox,
    selected_values: tuple[str, ...] | None,
    default_value: str,
) -> None:
    values = selected_values or (default_value,)
    listbox.selection_clear(0, tk.END)
    available = {
        listbox.get(index): index for index in range(listbox.size())
    }
    indexes = [available[value] for value in values if value in available]
    if not indexes and default_value in available:
        indexes = [available[default_value]]
    for index in indexes:
        listbox.selection_set(index)


def _validate_rate_inputs(
    rates: Mapping[str, Decimal], field_name: str
) -> None:
    missing = [expense for expense in rules.EXPENSE_ROWS if expense not in rates]
    if missing:
        raise ValueError(
            f"Enter a signed percentage for: {', '.join(missing)}."
        )
    invalid = [
        expense
        for expense in rules.EXPENSE_ROWS
        if not rates[expense].is_finite()
        or (
            rates[expense] != 0
            and not _is_fillable_adjustment_rate(rates[expense])
        )
    ]
    if invalid:
        raise ValueError(
            f"{field_name} percentages must be finite and within ±1% to ±1000% "
            f"(zero is allowed for automatic no-trend rates): {', '.join(invalid)}."
        )


def _select_scope(
    data: ForecastData,
    month: str | Sequence[str],
    cost_center: str | Sequence[str],
) -> tuple[tuple[str, ...], tuple[str, ...]]:
    return (
        _normalize_scope_selection(month, ALL_MONTHS, data.months, "month"),
        _normalize_scope_selection(
            cost_center, ALL_COST_CENTERS, data.cost_centers, "cost center"
        ),
    )


def calculate_forecast(
    data: ForecastData,
    month: str | Sequence[str],
    cost_center: str | Sequence[str],
    control_adjustments: Mapping[str, Decimal],
    expansion_adjustments: Mapping[str, Decimal],
    inflation_rates: Mapping[str, Decimal],
    emergency_cost: Decimal | None = None,
) -> ForecastReport:
    _validate_rate_inputs(control_adjustments, "Control Overspending")
    _validate_rate_inputs(expansion_adjustments, "Expand Activity")
    for classification in CLASSIFICATIONS:
        rate = inflation_rates.get(classification)
        if rate is None or not rate.is_finite() or not Decimal("1") <= rate <= Decimal("50"):
            raise ValueError(
                f"Inflation for {classification} must be from 1% to 50%."
            )
    if emergency_cost is not None and (
        not emergency_cost.is_finite() or emergency_cost < 0
    ):
        raise ValueError("Emergency cost must be a non-negative amount.")
    if emergency_cost == 0:
        emergency_cost = None

    selected_months, selected_centers = _select_scope(data, month, cost_center)
    estimates: defaultdict[ClassificationExpenseKey, Decimal] = defaultdict(Decimal)
    actuals: defaultdict[ClassificationExpenseKey, Decimal] = defaultdict(Decimal)
    has_estimate: set[ClassificationExpenseKey] = set()
    has_actual: set[ClassificationExpenseKey] = set()

    for key, (estimated_budget, _) in data.totals.items():
        record_month, record_center, classification, expense = key
        if record_month in selected_months and record_center in selected_centers:
            output_key = (classification, expense)
            estimates[output_key] += estimated_budget
            has_estimate.add(output_key)

    for key, actual_budget in data.actual_amounts.items():
        record_month, record_center, classification, expense = key
        if record_month in selected_months and record_center in selected_centers:
            output_key = (classification, expense)
            actuals[output_key] += actual_budget
            has_actual.add(output_key)

    ordered_keys = tuple(
        dict.fromkeys(
            (classification, expense)
            for classification, _, expense in rules.COMBINATIONS
        )
    )
    lines: list[ForecastLine] = []
    for classification, expense in ordered_keys:
        key = (classification, expense)
        estimate_forecast: Decimal | None = None
        actual_forecast: Decimal | None = None
        inflation_factor = Decimal(1) + inflation_rates[classification] / Decimal(100)

        if key in has_estimate:
            expansion_factor = Decimal(1) + expansion_adjustments[expense] / Decimal(100)
            estimate_forecast = estimates[key] * expansion_factor * inflation_factor

        if key in has_actual:
            actual_factor = (
                Decimal(1) + control_adjustments[expense] / Decimal(100)
            )
            actual_forecast = actuals[key] * actual_factor * inflation_factor

        if estimate_forecast is None and actual_forecast is None:
            continue
        variance = (
            actual_forecast - estimate_forecast
            if actual_forecast is not None and estimate_forecast is not None
            else None
        )
        variance_ratio = (
            variance / estimate_forecast
            if variance is not None and estimate_forecast != 0
            else None
        )
        lines.append(
            ForecastLine(
                classification=classification,
                expense=expense,
                estimated_budget=estimate_forecast,
                actual_budget=actual_forecast,
                variance=variance,
                variance_ratio=variance_ratio,
                base_actual_budget=actuals[key] if key in has_actual else None,
            )
        )

    emergency_transfers: tuple[EmergencyBudgetTransfer, ...] = ()
    if emergency_cost is not None:
        remaining_cost = emergency_cost
        donor_lines = sorted(
            (
                (index, line, line.estimated_budget - line.actual_budget)
                for index, line in enumerate(lines)
                if line.estimated_budget is not None
                and line.actual_budget is not None
                and line.estimated_budget > line.actual_budget
            ),
            key=lambda item: (-item[2], item[0]),
        )
        transfers: list[EmergencyBudgetTransfer] = []
        for index, line, available in donor_lines:
            if remaining_cost <= 0:
                break
            transfer = min(available, remaining_cost)
            revised_estimate = line.estimated_budget - transfer
            variance = line.actual_budget - revised_estimate
            variance_ratio = (
                variance / revised_estimate
                if revised_estimate != 0
                else None
            )
            lines[index] = ForecastLine(
                classification=line.classification,
                expense=line.expense,
                estimated_budget=revised_estimate,
                actual_budget=line.actual_budget,
                variance=variance,
                variance_ratio=variance_ratio,
                base_actual_budget=line.base_actual_budget,
            )
            transfers.append(
                EmergencyBudgetTransfer(
                    classification=line.classification,
                    expense=line.expense,
                    amount=transfer,
                )
            )
            remaining_cost -= transfer

        emergency_estimate = emergency_cost - remaining_cost
        emergency_variance = emergency_cost - emergency_estimate
        emergency_variance_ratio = (
            emergency_variance / emergency_estimate
            if emergency_estimate != 0
            else None
        )
        lines.append(
            ForecastLine(
                classification="Emergency Cost",
                expense="Emergency Cost",
                estimated_budget=emergency_estimate,
                actual_budget=emergency_cost,
                variance=emergency_variance,
                variance_ratio=emergency_variance_ratio,
                base_actual_budget=Decimal(0),
            )
        )
        emergency_transfers = tuple(transfers)

    return ForecastReport(
        _scope_selection_label(
            month, selected_months, data.months, ALL_MONTHS
        ),
        _scope_selection_label(
            cost_center,
            selected_centers,
            data.cost_centers,
            ALL_COST_CENTERS,
        ),
        tuple(lines),
        emergency_cost,
        emergency_transfers,
    )


def _format_indian_money(amount: Decimal) -> str:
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


def _format_money(
    amount: Decimal | None, display_mode: str = "RAW"
) -> str:
    if amount is None:
        return "—"
    if display_mode == DISPLAY_MILLIONS:
        return (
            f"₹{(amount / Decimal('1000000')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}M"
        )
    if display_mode == DISPLAY_INR:
        return _format_indian_money(amount)
    return f"{amount:,.2f}"


def _emergency_transfer_note(
    report: ForecastReport, display_mode: str = "RAW"
) -> str | None:
    if report.emergency_cost_amount is None:
        return None
    transferred = sum(
        (transfer.amount for transfer in report.emergency_transfers),
        Decimal(0),
    )
    if report.emergency_transfers:
        sources = "; ".join(
            f"{transfer.expense} ({transfer.classification}): "
            f"{_format_money(transfer.amount, display_mode)}"
            for transfer in report.emergency_transfers
        )
        transfer_summary = f"Transferred from {sources}."
    else:
        transfer_summary = "No forecast underspend was available to transfer."
    uncovered = report.emergency_cost_amount - transferred
    return (
        f"Emergency cost: {_format_money(report.emergency_cost_amount, display_mode)}. "
        f"{transfer_summary} "
        f"Uncovered emergency cost: {_format_money(uncovered, display_mode)}."
    )


def _format_variance_percent(ratio: Decimal | None) -> str:
    return "" if ratio is None else f"{ratio * Decimal(100):+.2f}%"


def _format_recommendation_rate(rate: Decimal) -> str:
    percentage = f"{rate:+.2f}".rstrip("0").rstrip(".")
    return f"{percentage}%"


def assess_cost_control(
    lines: Sequence[ForecastLine],
) -> CostControlAssessment:
    comparisons: list[CostControlDriver] = []
    for line in lines:
        base_actual = line.base_actual_budget
        forecast_actual = line.actual_budget
        if base_actual is None or forecast_actual is None:
            continue
        variance = (base_actual - forecast_actual).quantize(Decimal("0.01"))
        variance_ratio = variance / base_actual if base_actual != 0 else None
        comparisons.append(
            CostControlDriver(
                classification=line.classification,
                expense=line.expense,
                base_actual=base_actual,
                forecast_actual=forecast_actual,
                variance=variance,
                variance_ratio=variance_ratio,
            )
        )

    favorable = tuple(
        sorted(
            (comparison for comparison in comparisons if comparison.variance > 0),
            key=lambda comparison: comparison.variance,
            reverse=True,
        )[:2]
    )
    unfavorable = tuple(
        sorted(
            (comparison for comparison in comparisons if comparison.variance < 0),
            key=lambda comparison: comparison.variance,
        )[:2]
    )
    favorable_total = sum(
        (comparison.variance for comparison in favorable), Decimal(0)
    )
    unfavorable_total = sum(
        (-comparison.variance for comparison in unfavorable), Decimal(0)
    )
    has_variance = bool(favorable or unfavorable)
    base_actual_total = (
        sum(
            (comparison.base_actual for comparison in comparisons),
            Decimal(0),
        )
        if comparisons
        else None
    )
    forecast_actual_total = (
        sum(
            (comparison.forecast_actual for comparison in comparisons),
            Decimal(0),
        )
        if comparisons
        else None
    )
    return CostControlAssessment(
        favorable=favorable,
        unfavorable=unfavorable,
        favorable_total=favorable_total,
        unfavorable_total=unfavorable_total,
        has_comparable_data=bool(comparisons),
        achieved=favorable_total > unfavorable_total if has_variance else None,
        base_actual_total=base_actual_total,
        forecast_actual_total=forecast_actual_total,
    )


def grand_total_line(lines: tuple[ForecastLine, ...]) -> ForecastLine | None:
    if not lines:
        return None
    estimated = (
        sum((line.estimated_budget for line in lines), Decimal(0))
        if all(line.estimated_budget is not None for line in lines)
        else None
    )
    actual = (
        sum((line.actual_budget for line in lines), Decimal(0))
        if all(line.actual_budget is not None for line in lines)
        else None
    )
    variance = actual - estimated if actual is not None and estimated is not None else None
    variance_ratio = (
        variance / estimated
        if variance is not None and estimated != 0
        else None
    )
    return ForecastLine(
        classification="Grand Total",
        expense="",
        estimated_budget=estimated,
        actual_budget=actual,
        variance=variance,
        variance_ratio=variance_ratio,
    )


def variance_bar_geometry(
    ratio: Decimal | None,
    maximum_ratio: Decimal,
    width: int = 150,
) -> tuple[int, int, str] | None:
    if ratio is None or maximum_ratio <= 0:
        return None
    padding = 6
    right = width - padding
    available = right - padding
    bar_width = max(
        1,
        int(Decimal(available) * min(abs(ratio) / maximum_ratio, Decimal(1))),
    )
    color = "#B42318" if ratio > 0 else "#175CD3"
    if ratio < 0:
        return padding, padding + bar_width, color
    return right - bar_width, right, color


class ForecastApp:
    def __init__(self, parent: tk.Misc, data: ForecastData) -> None:
        self.data = data
        self.display_mode = DISPLAY_INR
        self._current_report: ForecastReport | None = None
        self.window = tk.Toplevel(parent)
        self.window.title("Budget Forecast")
        self.window.geometry("1240x820")
        self.window.minsize(1000, 680)
        self.input_values: dict[str, dict[str, tk.StringVar]] = {
            "control": {},
            "expansion": {},
        }
        self.inflation_values = {
            classification: tk.StringVar(value="")
            for classification in CLASSIFICATIONS
        }
        self.emergency_cost_value = tk.StringVar(value="")
        self.month_var = tk.StringVar(value=data.months[0] if data.months else "")
        self.center_var = tk.StringVar(
            value=data.cost_centers[0] if data.cost_centers else ""
        )
        self._return_month_selection: tuple[str, ...] | None = None
        self._return_center_selection: tuple[str, ...] | None = None
        self.input_frame: ttk.Frame | None = None
        self.report_frame: ttk.Frame | None = None
        self.next_button: ttk.Button | None = None
        self.autofill_button: tk.Button | None = None
        self.clear_rates_button: tk.Button | None = None
        self.cost_control_comment_frame: ttk.LabelFrame | None = None
        self.rate_entries: dict[tuple[str, str], ttk.Entry] = {}
        self._rate_entry_styles: dict[tuple[str, str], str] = {}
        self.inflation_entries: dict[str, ttk.Entry] = {}
        self._inflation_entry_styles: dict[str, str] = {}
        self.emergency_cost_entry: ttk.Entry | None = None
        self._emergency_cost_entry_style = "TEntry"
        self.suggestion_labels: dict[str, ttk.Label] = {}
        self._automatic_zero_fields: set[tuple[str, str]] = set()
        self._required_inflation_fields: set[str] = set()
        self._awaiting_manual_rates = False
        style = ttk.Style(self.window)
        style.configure(
            INVALID_RATE_ENTRY_STYLE, foreground="#B42318"
        )
        self._show_inputs()

    def _selected_month_values(self) -> str | tuple[str, ...]:
        month_listbox = getattr(self, "month_listbox", None)
        if month_listbox is None:
            return self.month_var.get()
        return tuple(
            month_listbox.get(index) for index in month_listbox.curselection()
        )

    def _selected_center_values(self) -> str | tuple[str, ...]:
        center_listbox = getattr(self, "center_listbox", None)
        if center_listbox is None:
            return self.center_var.get()
        return tuple(
            center_listbox.get(index) for index in center_listbox.curselection()
        )

    def _remember_input_scope(self) -> None:
        self._return_month_selection = _selection_values(
            self._selected_month_values()
        )
        self._return_center_selection = _selection_values(
            self._selected_center_values()
        )

    def _show_inputs(self) -> None:
        if self.report_frame is not None:
            self.report_frame.destroy()
            self.report_frame = None
            self.cost_control_comment_frame = None
        if self.input_frame is not None:
            self.input_frame.destroy()

        frame = ttk.Frame(self.window, padding=18)
        frame.pack(fill="both", expand=True)
        self.input_frame = frame
        ttk.Label(
            frame,
            text="Forecast assumptions",
            font=("Segoe UI", 16, "bold"),
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(
            frame,
            text="Choose the forecast scope, enter signed adjustment rates, and set inflation.",
            wraplength=1100,
        ).pack(anchor="w", pady=(0, 14))

        selectors = ttk.Frame(frame)
        selectors.pack(fill="x", pady=(0, 12))
        ttk.Label(selectors, text="Month(s)", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        month_frame = ttk.Frame(selectors)
        month_frame.grid(row=1, column=0, padx=(0, 18), sticky="w")
        self.month_listbox = tk.Listbox(
            month_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            height=min(5, len(self.data.months) + 1),
            width=16,
        )
        month_scroll = ttk.Scrollbar(
            month_frame, orient="vertical", command=self.month_listbox.yview
        )
        self.month_listbox.configure(yscrollcommand=month_scroll.set)
        self.month_listbox.grid(row=0, column=0, sticky="ns")
        month_scroll.grid(row=0, column=1, sticky="ns")
        for value in (ALL_MONTHS, *self.data.months):
            self.month_listbox.insert(tk.END, value)
        _restore_listbox_selection(
            self.month_listbox,
            self._return_month_selection,
            self.data.months[0] if self.data.months else ALL_MONTHS,
        )

        ttk.Label(
            selectors, text="Cost center(s)", font=("Segoe UI", 10, "bold")
        ).grid(row=0, column=1, sticky="w")
        center_frame = ttk.Frame(selectors)
        center_frame.grid(row=1, column=1, padx=(0, 18), sticky="w")
        self.center_listbox = tk.Listbox(
            center_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            height=min(5, len(self.data.cost_centers) + 1),
            width=22,
        )
        center_scroll = ttk.Scrollbar(
            center_frame, orient="vertical", command=self.center_listbox.yview
        )
        self.center_listbox.configure(yscrollcommand=center_scroll.set)
        self.center_listbox.grid(row=0, column=0, sticky="ns")
        center_scroll.grid(row=0, column=1, sticky="ns")
        for value in (ALL_COST_CENTERS, *self.data.cost_centers):
            self.center_listbox.insert(tk.END, value)
        _restore_listbox_selection(
            self.center_listbox,
            self._return_center_selection,
            self.data.cost_centers[0] if self.data.cost_centers else ALL_COST_CENTERS,
        )

        self.scope_message = ttk.Label(selectors, text="", foreground="#B42318")
        self.scope_message.grid(row=1, column=2, sticky="nw")
        ttk.Label(
            selectors,
            text="Use Ctrl or Shift to select multiple. Select All by itself.",
            foreground="#475467",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 0))

        inflation_box = ttk.LabelFrame(frame, text="Inflation rates", padding=10)
        inflation_box.pack(fill="x", pady=(0, 12))
        for column, classification in enumerate(CLASSIFICATIONS):
            ttk.Label(
                inflation_box,
                text=classification,
                font=("Segoe UI", 9, "bold"),
            ).grid(row=0, column=column, padx=(0, 8), sticky="w")
            entry = ttk.Entry(
                inflation_box,
                textvariable=self.inflation_values[classification],
                width=12,
            )
            entry.grid(row=1, column=column, padx=(0, 18), sticky="w")
            self.inflation_entries[classification] = entry
            self._inflation_entry_styles[classification] = (
                entry.cget("style") or "TEntry"
            )
            entry.bind(
                "<KeyRelease>",
                partial(self._inflation_changed, classification),
            )
            entry.bind(
                "<FocusOut>",
                partial(self._validate_inflation_on_focus_out, classification),
            )
        ttk.Label(
            inflation_box,
            text="Blank uses 8%. Enter rates from 1% to 50%; inflation is applied after adjustments.",
            foreground="#475467",
        ).grid(row=0, column=len(CLASSIFICATIONS), rowspan=2, padx=(6, 0), sticky="w")

        emergency_box = ttk.LabelFrame(
            frame, text="Emergency cost (optional)", padding=8
        )
        emergency_box.pack(fill="x", pady=(0, 12))
        ttk.Label(
            emergency_box,
            text="Enter a fixed amount for this forecast scope; leave blank for no emergency cost.",
        ).grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.emergency_cost_entry = ttk.Entry(
            emergency_box,
            textvariable=self.emergency_cost_value,
            width=18,
        )
        self.emergency_cost_entry.grid(row=0, column=1, sticky="w")
        self._emergency_cost_entry_style = (
            self.emergency_cost_entry.cget("style") or "TEntry"
        )
        self.emergency_cost_entry.bind(
            "<KeyRelease>", self._emergency_cost_changed
        )
        self.emergency_cost_entry.bind(
            "<FocusOut>", self._validate_emergency_cost_on_focus_out
        )
        ttk.Label(
            emergency_box,
            text=(
                "Forecast underspend is reallocated to this cost, largest "
                "underspend first; any uncovered amount is an overspend."
            ),
            foreground="#475467",
        ).grid(row=0, column=2, sticky="w", padx=(10, 0))

        rate_columns = ttk.Frame(frame)
        rate_columns.pack(fill="both", expand=True)
        rate_columns.columnconfigure(0, weight=1)
        rate_columns.columnconfigure(1, weight=1)
        control_frame = ttk.LabelFrame(
            rate_columns, text="Control Overspending", padding=10
        )
        control_frame.grid(row=0, column=0, padx=(0, 8), sticky="nsew")
        expansion_frame = ttk.LabelFrame(
            rate_columns, text="Expand Activity", padding=10
        )
        expansion_frame.grid(row=0, column=1, padx=(8, 0), sticky="nsew")

        ttk.Label(
            control_frame,
            text=(
                "Enter a signed rate from ±1% to ±1000% for each expense. It "
                "applies directly to the selected scope's Actual Amount; inflation "
                "is applied afterward. The trend is a suggestion only."
            ),
            wraplength=500,
            foreground="#475467",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        ttk.Label(
            expansion_frame,
            text=(
                "Enter a signed rate from ±1% to ±1000% for each expense; it "
                "adjusts the Estimated Budget amount before inflation."
            ),
            wraplength=500,
            foreground="#475467",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

        self.suggestion_labels.clear()
        for row, expense in enumerate(rules.EXPENSE_ROWS, start=1):
            ttk.Label(control_frame, text=expense).grid(
                row=row, column=0, sticky="w", padx=(0, 8), pady=3
            )
            suggestion = ttk.Label(control_frame, text="—", width=16)
            suggestion.grid(row=row, column=1, sticky="w", padx=(0, 8), pady=3)
            self.suggestion_labels[expense] = suggestion
            variable = self.input_values["control"].setdefault(
                expense, tk.StringVar(value="")
            )
            entry = ttk.Entry(control_frame, textvariable=variable, width=12)
            entry.grid(row=row, column=2, sticky="w", pady=3)
            self._bind_rate_entry(entry, "control", expense)

            rate, color = EXPANSION_RECOMMENDATIONS[expense]
            ttk.Label(expansion_frame, text=expense).grid(
                row=row, column=0, sticky="w", padx=(0, 8), pady=3
            )
            ttk.Label(
                expansion_frame,
                text=_format_recommendation_rate(rate),
                foreground="#B42318" if color == "red" else "#175CD3",
                width=10,
            ).grid(row=row, column=1, sticky="w", padx=(0, 8), pady=3)
            variable = self.input_values["expansion"].setdefault(
                expense, tk.StringVar(value="")
            )
            entry = ttk.Entry(expansion_frame, textvariable=variable, width=12)
            entry.grid(row=row, column=2, sticky="w", pady=3)
            self._bind_rate_entry(entry, "expansion", expense)

        self.month_listbox.bind(
            "<<ListboxSelect>>", self._scope_selection_changed
        )
        self.center_listbox.bind(
            "<<ListboxSelect>>", self._scope_selection_changed
        )
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(14, 0))
        self.autofill_button = tk.Button(
            buttons,
            text="Autofill recommendations",
            command=self._autofill_recommendations,
            background="#1F6FEB",
            foreground="#FFFFFF",
            activebackground="#1A5FCC",
            activeforeground="#FFFFFF",
            relief="flat",
            borderwidth=0,
            padx=10,
            pady=6,
            cursor="hand2",
        )
        self.autofill_button.pack(side="left")
        self.clear_rates_button = tk.Button(
            buttons,
            text="Clear adjustment percentages",
            command=self._clear_adjustment_rates,
            background="#FEE2E2",
            foreground="#B42318",
            activebackground="#FECACA",
            activeforeground="#B42318",
            relief="flat",
            borderwidth=0,
            padx=10,
            pady=6,
            cursor="hand2",
        )
        self.clear_rates_button.pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="Cancel", command=self.window.destroy).pack(
            side="right", padx=(8, 0)
        )
        self.next_button = ttk.Button(
            buttons, text="Next", command=self._show_report, state="disabled"
        )
        self.next_button.pack(side="right")
        self._refresh_suggestions()
        self._update_next_state()

    def _bind_rate_entry(
        self, entry: ttk.Entry, group: str, expense: str
    ) -> None:
        key = (group, expense)
        self.rate_entries[key] = entry
        self._rate_entry_styles[key] = entry.cget("style") or "TEntry"
        entry.bind("<KeyRelease>", partial(self._rate_changed, group, expense))
        entry.bind(
            "<FocusOut>",
            partial(self._validate_rate_on_focus_out, group, expense),
        )

    def _rate_changed(
        self, group: str, expense: str, _event: tk.Event | None = None
    ) -> None:
        self._automatic_zero_fields.discard((group, expense))
        self._update_next_state()

    def _validate_rate_on_focus_out(
        self, group: str, expense: str, _event: tk.Event | None = None
    ) -> None:
        variable = self.input_values[group][expense]
        if not variable.get().strip():
            return
        try:
            parse_adjustment_percentage(
                variable.get(),
                f"{RATE_GROUP_LABELS[group]} — {expense}",
                allow_automatic_zero=(group, expense) in self._automatic_zero_fields,
            )
        except ValueError as exc:
            messagebox.showerror("Invalid adjustment rate", str(exc), parent=self.window)
        self._update_next_state()

    def _set_rate_entry_error(
        self, group: str, expense: str, has_error: bool
    ) -> None:
        key = (group, expense)
        entry = getattr(self, "rate_entries", {}).get(key)
        if entry is None:
            return
        style = (
            INVALID_RATE_ENTRY_STYLE
            if has_error
            else getattr(self, "_rate_entry_styles", {}).get(key, "TEntry")
        )
        entry.configure(style=style)

    def _invalid_adjustment_rates(self) -> list[tuple[str, str, str]]:
        invalid: list[tuple[str, str, str]] = []
        for group, variables in self.input_values.items():
            for expense, variable in variables.items():
                value = variable.get()
                if not value.strip():
                    continue
                try:
                    parse_adjustment_percentage(
                        value,
                        f"{RATE_GROUP_LABELS[group]} — {expense}",
                        allow_automatic_zero=(
                            (group, expense) in self._automatic_zero_fields
                        ),
                    )
                except ValueError:
                    invalid.append((group, expense, value.strip()))
        return invalid

    def _validate_inflation_on_focus_out(
        self, classification: str, _event: tk.Event | None = None
    ) -> None:
        variable = self.inflation_values[classification]
        if not variable.get().strip():
            self._update_next_state()
            return
        values = {
            name: self.inflation_values[name].get() if name == classification else ""
            for name in self.inflation_values
        }
        try:
            parse_inflation_rates(values)
        except ValueError as exc:
            messagebox.showerror("Invalid inflation rate", str(exc), parent=self.window)
            variable.set("")
            self._required_inflation_fields.add(classification)
        self._update_next_state()

    def _inflation_changed(
        self, classification: str, _event: tk.Event | None = None
    ) -> None:
        if classification in self._required_inflation_fields:
            values = {
                name: self.inflation_values[name].get() if name == classification else ""
                for name in self.inflation_values
            }
            try:
                parse_inflation_rates(values)
            except ValueError:
                pass
            else:
                self._required_inflation_fields.discard(classification)
        self._update_next_state()

    def _emergency_cost_changed(
        self, _event: tk.Event | None = None
    ) -> None:
        self._update_next_state()

    def _validate_emergency_cost_on_focus_out(
        self, _event: tk.Event | None = None
    ) -> None:
        try:
            parse_optional_emergency_cost(self.emergency_cost_value.get())
        except ValueError as exc:
            messagebox.showerror(
                "Invalid emergency cost", str(exc), parent=self.window
            )
        self._update_next_state()

    def _set_emergency_cost_entry_error(self, has_error: bool) -> None:
        entry = getattr(self, "emergency_cost_entry", None)
        if entry is None:
            return
        entry.configure(
            style=(
                INVALID_RATE_ENTRY_STYLE
                if has_error
                else getattr(self, "_emergency_cost_entry_style", "TEntry")
            )
        )

    def _set_inflation_entry_error(
        self, classification: str, has_error: bool
    ) -> None:
        entry = getattr(self, "inflation_entries", {}).get(classification)
        if entry is None:
            return
        style = (
            INVALID_RATE_ENTRY_STYLE
            if has_error
            else getattr(self, "_inflation_entry_styles", {}).get(
                classification, "TEntry"
            )
        )
        entry.configure(style=style)

    def _reset_scope_inputs(self) -> None:
        for variables in self.input_values.values():
            for variable in variables.values():
                variable.set("")
        for variable in self.inflation_values.values():
            variable.set("")
        self.emergency_cost_value.set("")
        self._automatic_zero_fields.clear()
        self._required_inflation_fields.clear()
        self._awaiting_manual_rates = False

    def _scope_selection_changed(self, event: tk.Event) -> None:
        listbox = event.widget
        selected = listbox.curselection()
        if 0 in selected and len(selected) > 1:
            listbox.selection_clear(0)
        self._refresh_suggestions(event)

    def _refresh_suggestions(self, _event: tk.Event | None = None) -> None:
        if _event is not None:
            self._reset_scope_inputs()
        months = self._selected_month_values()
        centers = self._selected_center_values()
        try:
            selected_months, selected_centers = _select_scope(
                self.data, months, centers
            )
            month_label = _scope_selection_label(
                months, selected_months, self.data.months, ALL_MONTHS
            )
            center_label = _scope_selection_label(
                centers,
                selected_centers,
                self.data.cost_centers,
                ALL_COST_CENTERS,
            )
            self.month_var.set(month_label)
            self.center_var.set(center_label)
            self.scope_message.configure(text="")
            suggestions = control_recommendations(
                self.data, selected_months, selected_centers
            )
        except ValueError as exc:
            self.scope_message.configure(text=str(exc))
            suggestions = {expense: None for expense in rules.EXPENSE_ROWS}
        for expense, label in self.suggestion_labels.items():
            rate = suggestions[expense]
            if rate is None:
                if (
                    self.month_var.get() == ALL_MONTHS
                    and self.center_var.get() == ALL_COST_CENTERS
                ):
                    text = "No trend suggestion"
                else:
                    text = "No comparable data"
                label.configure(text=text, foreground="#667085")
            else:
                color = "#B42318" if rate > 0 else "#175CD3"
                label.configure(
                    text=_format_recommendation_rate(rate), foreground=color
                )
        self._update_next_state()

    def _autofill_recommendations(self) -> None:
        try:
            suggestions = control_recommendations(
                self.data,
                self._selected_month_values(),
                self._selected_center_values(),
            )
        except ValueError as exc:
            messagebox.showerror(
                "Forecast scope needs attention", str(exc), parent=self.window
            )
            return

        for expense, variable in self.input_values["control"].items():
            if variable.get().strip():
                continue
            rate = clamp_recommendation_rate(suggestions[expense])
            variable.set(_format_recommendation_rate(rate))
            if rate == 0:
                self._automatic_zero_fields.add(("control", expense))

        for expense, variable in self.input_values["expansion"].items():
            if variable.get().strip():
                continue
            rate = clamp_recommendation_rate(EXPANSION_RECOMMENDATIONS[expense][0])
            variable.set(_format_recommendation_rate(rate))
            if rate == 0:
                self._automatic_zero_fields.add(("expansion", expense))

        self._awaiting_manual_rates = False
        self._update_next_state()

    def _clear_adjustment_rates(self) -> None:
        has_values = any(
            variable.get().strip()
            for variables in self.input_values.values()
            for variable in variables.values()
        )
        if not has_values and not self._awaiting_manual_rates:
            return

        months = self._selected_month_values()
        centers = self._selected_center_values()
        try:
            selected_months, selected_centers = _select_scope(
                self.data,
                months,
                centers,
            )
            scope = (
                f"{_scope_selection_label(months, selected_months, self.data.months, ALL_MONTHS)}"
                " | "
                f"{_scope_selection_label(centers, selected_centers, self.data.cost_centers, ALL_COST_CENTERS)}"
            )
        except ValueError:
            scope = "the selected scope"
        accepted = messagebox.askyesno(
            "Clear adjustment percentages?",
            "Clear all Control Overspending and Expand Activity percentages "
            f"for {scope}? This removes manual and autofilled values. "
            "Inflation rates will not be changed.",
            parent=self.window,
        )
        if not accepted:
            return

        for variables in self.input_values.values():
            for variable in variables.values():
                variable.set("")
        self._automatic_zero_fields.clear()
        self._awaiting_manual_rates = False
        self._update_next_state()

    def _complete_empty_rates(self) -> bool:
        suggestions = control_recommendations(
            self.data,
            self._selected_month_values(),
            self._selected_center_values(),
        )
        control_fills: dict[str, Decimal] = {}
        expansion_fills: dict[str, Decimal] = {}
        fields_to_prompt: list[tuple[str, str]] = []

        for expense, variable in self.input_values["control"].items():
            if variable.get().strip():
                continue
            recommendation = clamp_recommendation_rate(suggestions[expense])
            if recommendation == 0:
                variable.set(_format_recommendation_rate(recommendation))
                self._automatic_zero_fields.add(("control", expense))
            else:
                control_fills[expense] = recommendation
                fields_to_prompt.append(("Control Overspending", expense))

        for expense, variable in self.input_values["expansion"].items():
            if variable.get().strip():
                continue
            recommendation = clamp_recommendation_rate(
                EXPANSION_RECOMMENDATIONS[expense][0]
            )
            if recommendation == 0:
                self.input_values["expansion"][expense].set(
                    _format_recommendation_rate(recommendation)
                )
                self._automatic_zero_fields.add(("expansion", expense))
            else:
                expansion_fills[expense] = recommendation
                fields_to_prompt.append(("Expand Activity", expense))

        if fields_to_prompt:
            field_names = ", ".join(
                f"{group} — {expense}"
                for group, expense in fields_to_prompt
            )
            accepted = messagebox.askyesno(
                "Use recommended percentages?",
                "These expenses have empty percentage inputs: "
                f"{field_names}.\n\n"
                "Would you like to fill the empty inputs with their recommended "
                "percentages?",
                parent=self.window,
            )
            if not accepted:
                self._awaiting_manual_rates = True
                self._update_next_state()
                return False

            for expense, rate in control_fills.items():
                self.input_values["control"][expense].set(
                    _format_recommendation_rate(rate)
                )
            for expense, rate in expansion_fills.items():
                self.input_values["expansion"][expense].set(
                    _format_recommendation_rate(rate)
                )

        return True

    def _collect_inputs(
        self,
    ) -> tuple[
        dict[str, Decimal],
        dict[str, Decimal],
        dict[str, Decimal],
        Decimal | None,
    ]:
        control = {
            expense: parse_adjustment_percentage(
                variable.get(),
                f"Control Overspending — {expense}",
                allow_automatic_zero=(
                    ("control", expense) in self._automatic_zero_fields
                ),
            )
            for expense, variable in self.input_values["control"].items()
        }
        expansion = {
            expense: parse_adjustment_percentage(
                variable.get(),
                f"Expand Activity — {expense}",
                allow_automatic_zero=(
                    ("expansion", expense) in self._automatic_zero_fields
                ),
            )
            for expense, variable in self.input_values["expansion"].items()
        }
        inflation = parse_inflation_rates(
            {
                classification: variable.get()
                for classification, variable in self.inflation_values.items()
            }
        )
        emergency_cost = parse_optional_emergency_cost(
            self.emergency_cost_value.get()
        )
        return control, expansion, inflation, emergency_cost

    def _update_next_state(self, _event: tk.Event | None = None) -> None:
        if self.next_button is None:
            return
        try:
            _select_scope(
                self.data,
                self._selected_month_values(),
                self._selected_center_values(),
            )
            scope_valid = True
        except ValueError:
            scope_valid = False
        autofill_button = getattr(self, "autofill_button", None)
        if autofill_button is not None:
            autofill_button.configure(
                state="normal" if scope_valid else "disabled"
            )

        invalid_rates = self._invalid_adjustment_rates()
        for group, variables in self.input_values.items():
            for expense, variable in variables.items():
                has_error = bool(variable.get().strip()) and any(
                    invalid_group == group and invalid_expense == expense
                    for invalid_group, invalid_expense, _value in invalid_rates
                )
                self._set_rate_entry_error(group, expense, has_error)

        inflation_valid = not self._required_inflation_fields
        for classification, variable in self.inflation_values.items():
            field_valid = True
            try:
                parse_inflation_rates({classification: variable.get()})
            except ValueError:
                field_valid = False
            self._set_inflation_entry_error(
                classification,
                not field_valid or classification in self._required_inflation_fields,
            )
            inflation_valid = inflation_valid and field_valid
        try:
            parse_inflation_rates(
                {
                    classification: variable.get()
                    for classification, variable in self.inflation_values.items()
                }
            )
        except ValueError:
            inflation_valid = False

        emergency_cost_valid = True
        emergency_value = getattr(self, "emergency_cost_value", None)
        if emergency_value is not None:
            try:
                parse_optional_emergency_cost(emergency_value.get())
            except ValueError:
                emergency_cost_valid = False
        self._set_emergency_cost_entry_error(not emergency_cost_valid)

        valid = scope_valid and inflation_valid and emergency_cost_valid
        if self._awaiting_manual_rates and valid and not invalid_rates:
            valid = all(
                variable.get().strip()
                for variables in self.input_values.values()
                for variable in variables.values()
            )
        self.next_button.configure(state="normal" if valid else "disabled")

    def _show_report(self) -> None:
        invalid_rates = self._invalid_adjustment_rates()
        if invalid_rates:
            self._update_next_state()
            fields = "\n".join(
                f"{RATE_GROUP_LABELS[group]} — {expense}: {value}"
                for group, expense, value in invalid_rates
            )
            messagebox.showerror(
                "Invalid adjustment percentages",
                "Correct these percentages before creating the forecast. "
                "Adjustment rates must include + or − and be from ±1% to "
                "±1000%:\n\n"
                f"{fields}",
                parent=self.window,
            )
            return
        required_inflation = sorted(self._required_inflation_fields)
        if required_inflation:
            self._update_next_state()
            messagebox.showerror(
                "Inflation rate correction required",
                "Enter a valid 1% to 50% inflation rate for: "
                + ", ".join(required_inflation)
                + ".",
                parent=self.window,
            )
            return
        try:
            if not self._complete_empty_rates():
                return
            control, expansion, inflation, emergency_cost = self._collect_inputs()
            report = calculate_forecast(
                self.data,
                self._selected_month_values(),
                self._selected_center_values(),
                control,
                expansion,
                inflation,
                emergency_cost,
            )
        except ValueError as exc:
            messagebox.showerror("Forecast inputs need attention", str(exc), parent=self.window)
            return
        self._remember_input_scope()
        self._render_report(report)

    def _render_cost_control_comment(
        self,
        report: ForecastReport,
        table: ttk.Frame,
        canvas: tk.Canvas,
        row: int,
    ) -> None:
        if self.cost_control_comment_frame is not None:
            self.cost_control_comment_frame.destroy()

        assessment = assess_cost_control(report.lines)
        comment = ttk.LabelFrame(
            table, text="Cost-control assessment", padding=10
        )
        comment.grid(
            row=row,
            column=0,
            columnspan=6,
            sticky="ew",
            padx=4,
            pady=(10, 4),
        )
        self.cost_control_comment_frame = comment
        scope = f"{report.month} | {report.cost_center}"
        emergency_note = _emergency_transfer_note(report, self.display_mode)
        if emergency_note is not None:
            ttk.Label(
                comment,
                text=emergency_note,
                foreground="#475467",
                wraplength=1000,
                justify="left",
            ).pack(anchor="w", pady=(0, 8))
        if not assessment.has_comparable_data:
            summary = (
                "A cost-control conclusion is unavailable because no matching "
                f"base-period actuals were found for {scope}."
            )
            summary_color = "#667085"
        elif assessment.achieved is None:
            summary = (
                "No spending variance was identified against the base-period "
                f"actuals for {scope}; forecast spending matches the baseline "
                "for the available comparison lines."
            )
            summary_color = "#667085"
        elif assessment.achieved:
            difference = assessment.favorable_total - assessment.unfavorable_total
            bottom_line = ""
            if (
                assessment.base_actual_total is not None
                and assessment.forecast_actual_total is not None
            ):
                bottom_difference = (
                    assessment.base_actual_total
                    - assessment.forecast_actual_total
                )
                bottom_direction = (
                    "below"
                    if bottom_difference > 0
                    else "above"
                    if bottom_difference < 0
                    else "equal to"
                )
                bottom_amount = abs(bottom_difference)
                bottom_line = (
                    f"The forecast bottom line is "
                    f"{_format_money(assessment.forecast_actual_total, self.display_mode)}, "
                    f"compared with {_format_money(assessment.base_actual_total, self.display_mode)} "
                    f"of base-period actual spending. "
                    f"It is {_format_money(bottom_amount, self.display_mode)} {bottom_direction} "
                    "the base actual. "
                )
            summary = (
                f"{bottom_line}Cost control was achieved for {scope} based on the largest "
                "available variances (up to two in each direction): underspends "
                f"total {_format_money(assessment.favorable_total, self.display_mode)}, exceeding "
                "overspends "
                f"({_format_money(assessment.unfavorable_total, self.display_mode)}) by "
                f"{_format_money(difference, self.display_mode)} against the base-period actuals."
            )
            summary_color = "#175CD3"
        else:
            difference = assessment.unfavorable_total - assessment.favorable_total
            bottom_line = ""
            if (
                assessment.base_actual_total is not None
                and assessment.forecast_actual_total is not None
            ):
                bottom_difference = (
                    assessment.base_actual_total
                    - assessment.forecast_actual_total
                )
                bottom_direction = (
                    "below"
                    if bottom_difference > 0
                    else "above"
                    if bottom_difference < 0
                    else "equal to"
                )
                bottom_amount = abs(bottom_difference)
                bottom_line = (
                    f"The forecast bottom line is "
                    f"{_format_money(assessment.forecast_actual_total, self.display_mode)}, "
                    f"compared with {_format_money(assessment.base_actual_total, self.display_mode)} "
                    f"of base-period actual spending. "
                    f"It is {_format_money(bottom_amount, self.display_mode)} {bottom_direction} "
                    "the base actual. "
                )
            if difference == 0:
                summary = (
                    f"{bottom_line}Cost control was not achieved for {scope} under the "
                    "top-two comparison: the largest available underspends and overspends "
                    f"are equal at {_format_money(assessment.favorable_total, self.display_mode)}."
                )
            else:
                summary = (
                    f"{bottom_line}Cost control was not achieved for {scope} based on the "
                    "largest available variances (up to two in each direction): "
                    f"overspends total {_format_money(assessment.unfavorable_total, self.display_mode)}, "
                    "exceeding underspends "
                    f"({_format_money(assessment.favorable_total, self.display_mode)}) by "
                    f"{_format_money(difference, self.display_mode)} against the base-period actuals."
                )
            summary_color = "#B42318"

        ttk.Label(
            comment,
            text=summary,
            foreground=summary_color,
            font=("Segoe UI", 10, "bold"),
            wraplength=1000,
            justify="left",
        ).pack(anchor="w", pady=(0, 8))

        details = ttk.Frame(comment)
        details.pack(fill="x")
        details.columnconfigure(0, weight=1)
        details.columnconfigure(1, weight=1)
        self._render_cost_control_group(
            details,
            "Largest underspends (favorable)",
            assessment.favorable,
            "#175CD3",
            "below",
            0,
        )
        self._render_cost_control_group(
            details,
            "Largest overspends (unfavorable)",
            assessment.unfavorable,
            "#B42318",
            "above",
            1,
        )
        table.update_idletasks()
        scroll_region = canvas.bbox("all")
        if scroll_region is not None:
            canvas.configure(scrollregion=scroll_region)
        canvas.yview_moveto(1.0)

    def _render_cost_control_group(
        self,
        parent: ttk.Frame,
        title: str,
        drivers: tuple[CostControlDriver, ...],
        color: str,
        direction: str,
        column: int,
    ) -> None:
        group = ttk.Frame(parent, padding=(0, 0, 12, 0))
        group.grid(row=0, column=column, sticky="new")
        ttk.Label(
            group,
            text=title,
            foreground=color,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 3))
        if not drivers:
            ttk.Label(
                group,
                text="No variance in this direction was identified.",
                foreground="#667085",
                wraplength=480,
                justify="left",
            ).pack(anchor="w")
            return

        for driver in drivers:
            percentage = (
                f" ({_format_variance_percent(driver.variance_ratio)} of base actual)"
                if driver.variance_ratio is not None
                else ""
            )
            text = (
                f"{driver.expense} ({driver.classification}): "
                f"forecast actual {_format_money(driver.forecast_actual, self.display_mode)} versus "
                f"base actual {_format_money(driver.base_actual, self.display_mode)}; "
                f"{_format_money(abs(driver.variance), self.display_mode)} {direction} the base actual"
                f"{percentage}"
                "."
            )
            ttk.Label(
                group,
                text=text,
                foreground=color,
                wraplength=480,
                justify="left",
            ).pack(anchor="w", pady=2)

    def toggle_report_display_format(self) -> None:
        self.display_mode = (
            DISPLAY_MILLIONS
            if self.display_mode == DISPLAY_INR
            else DISPLAY_INR
        )
        if hasattr(self, "report_format_button"):
            self.report_format_button.configure(
                text=(
                    "Show in INR"
                    if self.display_mode == DISPLAY_MILLIONS
                    else "Show in millions"
                )
            )
        if self._current_report is not None:
            self._render_report(self._current_report)

    def _render_report(self, report: ForecastReport) -> None:
        self._current_report = report
        if self.report_frame is not None:
            self.report_frame.destroy()
            self.report_frame = None
        if self.input_frame is not None:
            self.input_frame.destroy()
            self.input_frame = None
        self.cost_control_comment_frame = None
        frame = ttk.Frame(self.window, padding=16)
        frame.pack(fill="both", expand=True)
        self.report_frame = frame
        title_row = ttk.Frame(frame)
        title_row.pack(fill="x")
        self.report_format_button = tk.Button(
            title_row,
            text=(
                "Show in INR"
                if self.display_mode == DISPLAY_MILLIONS
                else "Show in millions"
            ),
            command=self.toggle_report_display_format,
            background="#FFF2CC",
            activebackground="#FFE699",
            relief="raised",
            borderwidth=1,
            padx=8,
        )
        ttk.Label(
            title_row,
            text="Forecast report",
            font=("Segoe UI", 16, "bold"),
        ).pack(side="left")
        self.report_format_button.pack(side="left", padx=(10, 0))
        if report.month == ALL_MONTHS and report.cost_center == ALL_COST_CENTERS:
            scope = "All months | All cost centers"
        elif report.cost_center == ALL_COST_CENTERS:
            scope = f"{report.month} | All cost centers"
        elif "," in report.cost_center:
            scope = f"{report.month} | Cost centers {report.cost_center}"
        else:
            scope = f"{report.month} | Cost center {report.cost_center}"
        ttk.Label(frame, text=scope, foreground="#475467").pack(
            anchor="w", pady=(2, 12)
        )

        scroll_area = ttk.Frame(frame)
        scroll_area.pack(fill="both", expand=True)
        canvas = tk.Canvas(scroll_area, highlightthickness=0)
        vertical_scroll = ttk.Scrollbar(
            scroll_area, orient="vertical", command=canvas.yview
        )
        horizontal_scroll = ttk.Scrollbar(
            scroll_area, orient="horizontal", command=canvas.xview
        )
        canvas.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set,
        )
        canvas.grid(row=0, column=0, sticky="nsew")
        vertical_scroll.grid(row=0, column=1, sticky="ns")
        horizontal_scroll.grid(row=1, column=0, sticky="ew")
        scroll_area.rowconfigure(0, weight=1)
        scroll_area.columnconfigure(0, weight=1)
        table = ttk.Frame(canvas, padding=(4, 2))
        canvas.create_window((0, 0), window=table, anchor="nw")
        table.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        headers = (
            "Expense",
            "Forecast Estimated Budget",
            "Forecast Actual Budget",
            "Variance (Actual − Estimated)",
            "Variance %",
            "Variance bar",
        )
        widths = (27, 24, 24, 24, 14, 22)
        for column, (header, width) in enumerate(zip(headers, widths)):
            ttk.Label(
                table,
                text=header,
                font=("Segoe UI", 9, "bold"),
                width=width,
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=4, pady=(0, 8))

        rows_by_classification: defaultdict[str, list[ForecastLine]] = defaultdict(list)
        for line in report.lines:
            rows_by_classification[line.classification].append(line)
        current_row = 1
        maximum_variance = max(
            (
                abs(line.variance_ratio)
                for line in report.lines
                if line.variance_ratio is not None
            ),
            default=Decimal(0),
        )
        style = ttk.Style()
        frame_background = style.lookup("TFrame", "background") or "#FFFFFF"
        for classification in (*CLASSIFICATIONS, "Emergency Cost"):
            lines = rows_by_classification.get(classification, [])
            if not lines:
                continue
            ttk.Label(
                table,
                text=classification,
                font=("Segoe UI", 10, "bold"),
                foreground="#17324D",
            ).grid(row=current_row, column=0, columnspan=6, sticky="w", pady=(8, 3))
            current_row += 1
            for line in lines:
                ttk.Label(table, text=line.expense, width=widths[0]).grid(
                    row=current_row, column=0, sticky="w", padx=4, pady=3
                )
                ttk.Label(
                    table,
                    text=_format_money(line.estimated_budget, self.display_mode),
                    width=widths[1],
                    anchor="e",
                ).grid(row=current_row, column=1, sticky="ew", padx=4, pady=3)
                ttk.Label(
                    table,
                    text=_format_money(line.actual_budget, self.display_mode),
                    width=widths[2],
                    anchor="e",
                ).grid(row=current_row, column=2, sticky="ew", padx=4, pady=3)
                ttk.Label(
                    table,
                    text=_format_money(line.variance, self.display_mode),
                    width=widths[3],
                    anchor="e",
                ).grid(row=current_row, column=3, sticky="ew", padx=4, pady=3)
                percent_color = (
                    "#667085"
                    if line.variance_ratio is None
                    else "#B42318"
                    if line.variance_ratio > 0
                    else "#175CD3"
                )
                ttk.Label(
                    table,
                    text=_format_variance_percent(line.variance_ratio),
                    width=widths[4],
                    anchor="e",
                    foreground=percent_color,
                ).grid(row=current_row, column=4, sticky="ew", padx=4, pady=3)
                bar = tk.Canvas(
                    table,
                    width=150,
                    height=20,
                    highlightthickness=0,
                    background=frame_background,
                )
                bar.grid(row=current_row, column=5, sticky="ew", padx=4, pady=3)
                geometry = variance_bar_geometry(
                    line.variance_ratio, maximum_variance
                )
                if geometry is not None:
                    left, right, color = geometry
                    bar.create_rectangle(left, 5, right, 15, fill=color, outline="")
                current_row += 1

        total_line = grand_total_line(report.lines)
        if total_line is not None:
            ttk.Separator(table, orient="horizontal").grid(
                row=current_row, column=0, columnspan=6, sticky="ew", pady=(8, 4)
            )
            current_row += 1
            ttk.Label(
                table,
                text="Grand Total",
                font=("Segoe UI", 10, "bold"),
                foreground="#17324D",
                width=widths[0],
            ).grid(row=current_row, column=0, sticky="w", padx=4, pady=3)
            for column, value, width in (
                (1, total_line.estimated_budget, widths[1]),
                (2, total_line.actual_budget, widths[2]),
                (3, total_line.variance, widths[3]),
            ):
                ttk.Label(
                    table,
                    text=_format_money(value, self.display_mode),
                    font=("Segoe UI", 9, "bold"),
                    width=width,
                    anchor="e",
                ).grid(row=current_row, column=column, sticky="ew", padx=4, pady=3)
            total_color = (
                "#667085"
                if total_line.variance_ratio is None
                else "#B42318"
                if total_line.variance_ratio > 0
                else "#175CD3"
            )
            ttk.Label(
                table,
                text=_format_variance_percent(total_line.variance_ratio),
                font=("Segoe UI", 9, "bold"),
                width=widths[4],
                anchor="e",
                foreground=total_color,
            ).grid(row=current_row, column=4, sticky="ew", padx=4, pady=3)
            total_bar = tk.Canvas(
                table,
                width=150,
                height=20,
                highlightthickness=0,
                background=frame_background,
            )
            total_bar.grid(row=current_row, column=5, sticky="ew", padx=4, pady=3)
            total_geometry = variance_bar_geometry(
                total_line.variance_ratio, maximum_variance
            )
            if total_geometry is not None:
                left, right, color = total_geometry
                total_bar.create_rectangle(
                    left, 5, right, 15, fill=color, outline=""
                )

        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(12, 0))
        ttk.Button(
            buttons,
            text="Generate cost-control comment",
            command=lambda: self._render_cost_control_comment(
                report, table, canvas, current_row + 1
            ),
        ).pack(side="left")
        ttk.Button(
            buttons,
            text="Back to inputs",
            command=self._show_inputs,
        ).pack(side="right", padx=(8, 0))
        ttk.Button(
            buttons,
            text="Close",
            command=self.window.destroy,
        ).pack(side="right")


def open_forecast(parent: tk.Misc, data: ForecastData) -> ForecastApp:
    return ForecastApp(parent, data)
