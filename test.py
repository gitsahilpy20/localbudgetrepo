import math
import tkinter as tk
from tkinter import messagebox, ttk


CENTER_SHARES = {"GTA": 0.6, "STA": 0.4}
MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
EXPENSES = ("Employee Cost", "Vehicle Expense", "Custom Expense")
DEFAULT_VARIANCE_DATA = """Employee Cost, Jan, -76%
Employee Cost, Feb, 48%
Employee Cost, Mar, -20%
Vehicle Expense, Jan, -29%
Vehicle Expense, Feb, 45%
Vehicle Expense, Mar, -895%
Custom Expense, Jan, -10%
Custom Expense, Feb, 30%
Custom Expense, Mar, 90%"""


def parse_variance_data(raw_data):
    records = {}
    for line_number, line in enumerate(raw_data.splitlines(), start=1):
        if not line.strip():
            continue

        parts = [part.strip() for part in line.split(",")]
        if len(parts) != 3 or not parts[0] or not parts[1] or not parts[2]:
            raise ValueError(
                f"Line {line_number}: use Expense, Month, Variance%."
            )

        expense = parts[0]
        month = parts[1][:3].title()
        if month not in MONTHS:
            raise ValueError(f"Line {line_number}: enter a valid month.")

        try:
            percentage = float(parts[2].removesuffix("%").strip())
        except ValueError as error:
            raise ValueError(
                f"Line {line_number}: enter a valid variance percentage."
            ) from error
        if not math.isfinite(percentage):
            raise ValueError(f"Line {line_number}: enter a finite percentage.")

        key = (expense, month)
        if key in records:
            raise ValueError(
                f"Line {line_number}: {expense} already has a value for {month}."
            )
        records[key] = percentage

    if not records:
        raise ValueError("Enter at least one expense and month.")
    return records


def comment_for_variance(percentage):
    if percentage < -100:
        return "special emergency investigation required"
    if -100 <= percentage <= -75:
        return "emergency investigation and needed to cut it by 50-65% as possible"
    if -75 < percentage <= -50:
        return "special attention required in this cost center for such exp are controable"
    if percentage > 0:
        return "great job in this month need to thank the team which are working behind it."
    return ""


def calculate_variance(actual, budget):
    variance = actual - budget
    percentage = variance / budget * 100 if budget else None
    return variance, percentage


class VarianceDashboard:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Budget Variance Analysis")
        self.root.resizable(False, False)

        self.month_var = tk.StringVar(self.root, value="Jan")
        self.center_var = tk.StringVar(self.root, value="GTA")
        self.comment_widgets = {}

        self._build_tabs()
        self._build_budget_tab()
        self._build_analysis_tab()
        self._build_data_tab()
        self.update_budget_chart()
        self.refresh_analysis()
        self.tabs.select(self.analysis_tab)

    def _build_tabs(self):
        self.tabs = ttk.Notebook(self.root)
        self.budget_tab = ttk.Frame(self.tabs, padding=10)
        self.analysis_tab = ttk.Frame(self.tabs, padding=10)
        self.data_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(self.budget_tab, text="Actual vs Budget")
        self.tabs.add(self.analysis_tab, text="Cost Center Analysis")
        self.tabs.add(self.data_tab, text="Manual Data")
        self.tabs.pack(fill="both", expand=True)

    def _build_budget_tab(self):
        ttk.Label(self.budget_tab, text="Actual expenses ($):").grid(
            row=0, column=0, padx=5, pady=(5, 3), sticky="w"
        )
        self.actual_entry = ttk.Entry(self.budget_tab)
        self.actual_entry.insert(0, "15000")
        self.actual_entry.grid(row=0, column=1, padx=5, pady=(5, 3))

        ttk.Label(self.budget_tab, text="Budget expenses ($):").grid(
            row=1, column=0, padx=5, pady=3, sticky="w"
        )
        self.budget_entry = ttk.Entry(self.budget_tab)
        self.budget_entry.insert(0, "10000")
        self.budget_entry.grid(row=1, column=1, padx=5, pady=3)

        ttk.Button(
            self.budget_tab,
            text="Calculate variance",
            command=self.update_budget_chart,
        ).grid(row=2, column=0, columnspan=2, padx=5, pady=8)

        self.budget_chart = tk.Canvas(
            self.budget_tab,
            width=540,
            height=245,
            background="white",
            highlightthickness=0,
        )
        self.budget_chart.grid(row=3, column=0, columnspan=2, padx=5, pady=5)

    def _build_analysis_tab(self):
        ttk.Label(self.analysis_tab, text="Month:").grid(
            row=0, column=0, padx=5, pady=5
        )
        self.month_selector = ttk.Combobox(
            self.analysis_tab,
            textvariable=self.month_var,
            values=MONTHS,
            state="readonly",
            width=10,
        )
        self.month_selector.grid(row=0, column=1, padx=5, pady=5)
        self.month_selector.bind("<<ComboboxSelected>>", self._filter_changed)

        ttk.Label(self.analysis_tab, text="Cost center:").grid(
            row=0, column=2, padx=5, pady=5
        )
        self.center_selector = ttk.Combobox(
            self.analysis_tab,
            textvariable=self.center_var,
            values=tuple(CENTER_SHARES),
            state="readonly",
            width=10,
        )
        self.center_selector.grid(row=0, column=3, padx=5, pady=5)
        self.center_selector.bind("<<ComboboxSelected>>", self._filter_changed)

        self.monthly_chart = tk.Canvas(
            self.analysis_tab,
            width=620,
            height=260,
            background="white",
            highlightthickness=0,
        )
        self.monthly_chart.grid(row=1, column=0, columnspan=4, padx=5, pady=5)

        comments_frame = ttk.LabelFrame(
            self.analysis_tab, text="Comments", padding=5
        )
        comments_frame.grid(
            row=2, column=0, columnspan=4, padx=5, pady=5, sticky="ew"
        )
        for row, expense in enumerate(EXPENSES):
            ttk.Label(comments_frame, text=f"{expense}:").grid(
                row=row, column=0, padx=5, pady=3, sticky="nw"
            )
            widget = tk.Text(
                comments_frame,
                width=72,
                height=2,
                wrap="word",
                state="disabled",
            )
            widget.tag_configure(
                "critical",
                foreground="#B00000",
                background="#FFE0E0",
                font=("TkDefaultFont", 10, "bold"),
            )
            widget.grid(row=row, column=1, padx=5, pady=3, sticky="ew")
            self.comment_widgets[expense] = widget

    def _build_data_tab(self):
        ttk.Label(
            self.data_tab,
            text=(
                "Enter total variance percentages before the center split. "
                "Use one row per expense and month: Expense, Month, Variance%."
            ),
            wraplength=600,
        ).grid(row=0, column=0, padx=5, pady=(5, 8), sticky="w")

        self.data_entry = tk.Text(self.data_tab, width=52, height=12)
        self.data_entry.insert("1.0", DEFAULT_VARIANCE_DATA)
        self.data_entry.grid(row=1, column=0, padx=5, pady=5, sticky="w")
        ttk.Button(
            self.data_tab,
            text="Apply data and update analysis",
            command=self.apply_data,
        ).grid(row=2, column=0, padx=5, pady=8, sticky="w")

    def _filter_changed(self, event):
        if event.widget in (self.month_selector, self.center_selector):
            self.refresh_analysis()

    def _set_comment(self, expense, text, critical=False):
        widget = self.comment_widgets[expense]
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        if text:
            if critical:
                widget.insert("1.0", text, ("critical",))
            else:
                widget.insert("1.0", text)
        widget.configure(state="disabled")

    def refresh_analysis(self):
        try:
            records = parse_variance_data(self.data_entry.get("1.0", "end-1c"))
        except ValueError as error:
            self.monthly_chart.delete("all")
            for expense in EXPENSES:
                self._set_comment(expense, "")
            messagebox.showerror(
                "Invalid monthly data", str(error), parent=self.root
            )
            return

        month = self.month_var.get()
        center = self.center_var.get()
        share = CENTER_SHARES[center]
        expenses = {
            expense: total_variance * share
            for (expense, data_month), total_variance in records.items()
            if data_month == month
        }
        self._draw_monthly_chart(month, center, expenses)

        for expense in EXPENSES:
            percentage = expenses.get(expense)
            text = comment_for_variance(percentage) if percentage is not None else ""
            self._set_comment(
                expense,
                text,
                critical=percentage is not None and percentage < -100,
            )

    def _draw_monthly_chart(self, month, center, expenses):
        chart = self.monthly_chart
        chart.delete("all")
        chart.create_text(
            310,
            20,
            text=f"{center} - {month} Variance by Expense",
            font=("Arial", 14, "bold"),
        )
        if not expenses:
            return

        baseline_x = 360
        max_bar_width = 190
        max_percentage = max(max(abs(value) for value in expenses.values()), 1)
        chart.create_line(baseline_x, 48, baseline_x, 238, fill="#666666")

        for index, expense in enumerate(EXPENSES):
            if expense not in expenses:
                continue
            percentage = expenses[expense]
            y = 67 + index * 58
            bar_width = abs(percentage) / max_percentage * max_bar_width
            chart.create_text(
                12, y + 12, text=expense, anchor="w", font=("Arial", 10)
            )
            if percentage < 0:
                left, right = baseline_x - bar_width, baseline_x
                color, anchor, value_x = "#E67E22", "e", left - 6
            else:
                left, right = baseline_x, baseline_x + bar_width
                color, anchor, value_x = "#2E9D62", "w", right + 6
            chart.create_rectangle(
                left, y, right, y + 25, fill=color, outline=""
            )
            chart.create_text(
                value_x,
                y + 12,
                text=f"{percentage:+g}%",
                anchor=anchor,
                font=("Arial", 9),
            )

    def update_budget_chart(self):
        try:
            actual = float(self.actual_entry.get())
            budget = float(self.budget_entry.get())
            if (
                not math.isfinite(actual)
                or not math.isfinite(budget)
                or actual < 0
                or budget < 0
            ):
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid input",
                "Enter non-negative numbers for actual and budget.",
                parent=self.root,
            )
            return

        variance, percentage = calculate_variance(actual, budget)
        self._draw_budget_chart(actual, budget, variance, percentage)

    def _draw_budget_chart(self, actual, budget, variance, percentage):
        chart = self.budget_chart
        chart.delete("all")
        chart.create_text(
            270, 20, text="Actual Expenses vs Budget", font=("Arial", 14, "bold")
        )
        start_x = 135
        max_width = 350
        max_value = max(actual, budget, 1) * 1.25
        chart.create_line(start_x, 55, start_x, 190, fill="#666666")

        for label, amount, y, color in (
            ("Budget", budget, 85, "#4A90D9"),
            ("Actual", actual, 145, "#E67E22" if variance > 0 else "#2E9D62"),
        ):
            bar_width = amount / max_value * max_width
            chart.create_text(
                15, y + 15, text=label, anchor="w", font=("Arial", 10)
            )
            chart.create_rectangle(
                start_x, y, start_x + bar_width, y + 30, fill=color, outline=""
            )
            chart.create_text(
                start_x + bar_width + 8,
                y + 15,
                text=f"${amount:,.2f}",
                anchor="w",
                font=("Arial", 10),
            )

        assessment = (
            "Unfavorable: over budget"
            if variance > 0
            else "Favorable: under budget"
            if variance < 0
            else "On budget"
        )
        percentage_text = (
            f"{percentage:+.2f}% of budget"
            if percentage is not None
            else "N/A (zero budget)"
        )
        chart.create_text(
            15,
            215,
            text=f"Variance: ${variance:,.2f}  |  {percentage_text}  |  {assessment}",
            anchor="w",
            font=("Arial", 10, "bold"),
        )

    def apply_data(self):
        try:
            parse_variance_data(self.data_entry.get("1.0", "end-1c"))
        except ValueError as error:
            messagebox.showerror(
                "Invalid monthly data", str(error), parent=self.root
            )
            return
        self.refresh_analysis()
        self.tabs.select(self.analysis_tab)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    VarianceDashboard().run()