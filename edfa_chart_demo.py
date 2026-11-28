"""EDFA dual-axis line chart demo. GUI by default; --output runs headlessly."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def _use_project_python() -> None:
    """Use the installed project environment when launched by another Python."""
    if __name__ != "__main__":
        return
    project_python = Path(__file__).resolve().parent / ".venv" / "Scripts" / "python.exe"
    if project_python.is_file() and Path(sys.executable).resolve() != project_python.resolve():
        command = [str(project_python), "-u", str(Path(__file__).resolve()), *sys.argv[1:]]
        raise SystemExit(subprocess.call(command))


_use_project_python()

import argparse
from dataclasses import dataclass
from datetime import date, datetime, time
import math
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from collections.abc import Sequence

from openpyxl import load_workbook


PRIMARY_COLORS = ("#2563EB", "#0F766E", "#7C3AED", "#16A34A", "#D946EF", "#0891B2", "#64748B", "#BE123C")
SECONDARY_COLOR = "#EA580C"
FIELD_UNITS = {
    "PIN": "dBm", "POUT": "dBm", "PSIG": "dBm", "GAIN": "dB",
    "PUMP TMP": "℃", "MT": "℃", "PUMP ILD": "mA", "PUMP TEC": "mA",
}


@dataclass
class TestData:
    path: Path
    sheet_name: str
    rows: list[dict[str, object]]
    x_field: str | None
    numeric_fields: list[str]


ROW_NUMBER = "数据行序号"


def is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def metric_name(field: str) -> str:
    name = re.sub(r"^OA\d+[_\s-]*", "", field, flags=re.IGNORECASE)
    return " ".join(name.replace("_", " ").upper().split())


def field_unit(field: str) -> str:
    return FIELD_UNITS.get(metric_name(field), "")


def common_primary_name(fields: Sequence[str]) -> str:
    metrics = [metric_name(field) for field in fields]
    if not metrics:
        return ""
    words = [metric.split() for metric in metrics]
    shared: list[str] = []
    for parts in zip(*words):
        if len(set(parts)) != 1:
            break
        shared.append(parts[0])
    return " ".join(shared) if shared else "Multiple metrics"


def default_primary_title(fields: Sequence[str]) -> str:
    if not fields:
        return ""
    name = common_primary_name(fields)
    units = {field_unit(field) for field in fields}
    if len(units) == 1:
        unit = next(iter(units))
        return f"{name} ({unit})" if unit else name
    return f"{name} (multiple units)"


def default_secondary_title(field: str) -> str:
    if field == "无":
        return ""
    unit = field_unit(field)
    name = metric_name(field)
    return f"{name} ({unit})" if unit else name


def title_without_unit(title: str) -> str:
    return re.sub(r"\s*[（(](?:dBm|dB|mA|℃|°C|multiple units)[）)]\s*$", "", title,
                  flags=re.IGNORECASE).strip()


def field_summary(data: TestData, fields: Sequence[str]) -> list[tuple[str, float, float, float, str]]:
    summary = []
    for field in fields:
        values = [float(row[field]) for row in data.rows if is_number(row.get(field))]
        if values:
            low, high = min(values), max(values)
            summary.append((field, low, high, high - low, field_unit(field)))
    return summary


def x_axis_values(data: TestData, field: str | None) -> tuple[list[float | datetime], bool]:
    """Return X values and whether the chosen column contains clock times."""
    if field is None:
        return [float(index) for index in range(1, len(data.rows) + 1)], False
    if field not in data.rows[0]:
        raise ValueError(f"找不到横轴字段：{field}")
    raw = [row[field] for row in data.rows]
    if any(value is None or isinstance(value, str) and not value.strip() for value in raw):
        raise ValueError(f"横轴字段 {field} 有空单元格，请补齐后再选择。")
    if all(is_number(value) for value in raw):
        values = [float(value) for value in raw]
        if len(set(values)) < 2:
            raise ValueError("横轴至少需要两个不同的值。")
        return values, False

    parsed: list[datetime] = []
    clock_only = True
    for value in raw:
        if isinstance(value, datetime):
            parsed.append(value)
            clock_only = False
        elif isinstance(value, date):
            parsed.append(datetime.combine(value, time.min))
            clock_only = False
        elif isinstance(value, time):
            parsed.append(datetime.combine(date(2000, 1, 1), value))
        elif isinstance(value, str):
            value = value.strip()
            try:
                parsed.append(datetime.fromisoformat(value.replace("/", "-")))
                clock_only = False
            except ValueError:
                try:
                    parsed.append(datetime.combine(date(2000, 1, 1), time.fromisoformat(value)))
                except ValueError as exc:
                    raise ValueError(f"横轴字段 {field} 需要全部是数值、日期或时间。") from exc
        else:
            raise ValueError(f"横轴字段 {field} 需要全部是数值、日期或时间。")
    if len(set(parsed)) < 2:
        raise ValueError("横轴至少需要两个不同的值。")
    return parsed, clock_only


def rounded_line_points(
    x_values: Sequence[float | datetime], y_values: Sequence[float], steps: int = 6,
) -> tuple[list[float], list[float]]:
    """Insert shape-preserving curve points without changing measured samples."""
    from matplotlib.dates import date2num

    if len(x_values) != len(y_values):
        raise ValueError("横轴和测量数据的行数不一致。")
    xs = [float(date2num(value)) if isinstance(value, datetime) else float(value)
          for value in x_values]
    result_x: list[float] = []
    result_y: list[float] = []
    index = 0
    while index < len(xs):
        if not math.isfinite(y_values[index]):
            result_x.append(xs[index])
            result_y.append(math.nan)
            index += 1
            continue
        end = index
        while end < len(xs) and math.isfinite(y_values[end]):
            end += 1
        segment_x = xs[index:end]
        segment_y = [float(value) for value in y_values[index:end]]
        widths = [right - left for left, right in zip(segment_x, segment_x[1:])]
        if len(segment_x) < 3 or any(width <= 0 for width in widths):
            result_x.extend(segment_x)
            result_y.extend(segment_y)
        else:
            secants = [(right - left) / width for left, right, width
                       in zip(segment_y, segment_y[1:], widths)]
            slopes = [secants[0], *([0.0] * (len(segment_x) - 2)), secants[-1]]
            for point in range(1, len(segment_x) - 1):
                before, after = secants[point - 1], secants[point]
                if before * after > 0:
                    weight_before = 2 * widths[point] + widths[point - 1]
                    weight_after = widths[point] + 2 * widths[point - 1]
                    slopes[point] = (weight_before + weight_after) / (
                        weight_before / before + weight_after / after)
            for point, width in enumerate(widths):
                for substep in range(steps):
                    t = substep / steps
                    t2, t3 = t * t, t * t * t
                    result_x.append(segment_x[point] + width * t)
                    result_y.append(
                        (2 * t3 - 3 * t2 + 1) * segment_y[point]
                        + (t3 - 2 * t2 + t) * width * slopes[point]
                        + (-2 * t3 + 3 * t2) * segment_y[point + 1]
                        + (t3 - t2) * width * slopes[point + 1]
                    )
            result_x.append(segment_x[-1])
            result_y.append(segment_y[-1])
        index = end
    return result_x, result_y


def load_test_data(path: str | Path) -> TestData:
    """Read the measurement table without changing the Excel file."""
    file_path = Path(path).expanduser().resolve()
    if not file_path.is_file():
        raise ValueError(f"找不到文件：{file_path}")
    if file_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("请选择 .xlsx 或 .xlsm 文件。")

    workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        sheet = next(
            (ws for ws in workbook.worksheets
             if any(str(cell.value).strip() in {"MT", "Elapsed_h"} for cell in ws[1] if cell.value is not None)),
            workbook.worksheets[0],
        )
        records = sheet.iter_rows(values_only=True)
        raw_headers = next(records, None)
        if not raw_headers:
            raise ValueError("工作表没有列头。")
        headers = [str(value).strip() if value is not None else "" for value in raw_headers]
        while headers and not headers[-1]:
            headers.pop()
        if not headers or any(not name for name in headers) or len(set(headers)) != len(headers):
            raise ValueError("第一行列头包含空值或重复值。")
        rows = [dict(zip(headers, row[:len(headers)])) for row in records
                if any(value is not None for value in row[:len(headers)])]
        if not rows:
            raise ValueError("工作表没有数据行。")
        sheet_name = sheet.title
    finally:
        workbook.close()

    # Row number is the default X axis; users may choose any worksheet column later.
    x_field = None
    numeric_fields = [field for field in headers if field not in {"Test_Time", "Elapsed_h"}
                      and any(is_number(row.get(field)) for row in rows)]
    if not numeric_fields:
        raise ValueError("没有可绘制的数值列。")

    return TestData(file_path, sheet_name, rows, x_field, numeric_fields)


def make_figure(
    data: TestData,
    primary_fields: Sequence[str] | str,
    secondary: str = "MT",
    *,
    x_field: str | None = None,
    primary_title: str | None = None,
    secondary_title: str | None = None,
    x_title: str | None = None,
    chart_title: str | None = None,
    primary_span: float | None = None,
    primary_tick: float | None = None,
    rounded_lines: bool = True,
):
    """Create a Matplotlib Figure with separate left and right y axes."""
    from matplotlib import rcParams
    from matplotlib.figure import Figure
    from matplotlib.ticker import MultipleLocator

    rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
    rcParams["axes.unicode_minus"] = False

    fields = [primary_fields] if isinstance(primary_fields, str) else list(primary_fields)
    fields = list(dict.fromkeys(field.strip() for field in fields if field.strip()))
    if not fields:
        raise ValueError("请至少勾选一个主轴字段。")
    unknown = [field for field in fields if field not in data.numeric_fields]
    if unknown:
        raise ValueError(f"找不到主轴字段：{', '.join(unknown)}")
    if secondary != "无" and secondary not in data.numeric_fields:
        raise ValueError(f"找不到副轴字段：{secondary}")
    if secondary in fields:
        raise ValueError("主轴和副轴不能选择同一个字段。")
    x_values, clock_only = x_axis_values(data, x_field)

    figure = Figure(figsize=(11.5, 6.5), dpi=100, layout="constrained")
    axis = figure.add_subplot(111)
    if rounded_lines and isinstance(x_values[0], datetime):
        axis.xaxis_date()
    lines = []
    for index, field in enumerate(fields):
        y_values = [float(row[field]) if is_number(row.get(field)) else math.nan for row in data.rows]
        if all(math.isnan(value) for value in y_values):
            continue
        plot_x, plot_y = rounded_line_points(x_values, y_values) if rounded_lines else (x_values, y_values)
        line, = axis.plot(plot_x, plot_y, label=field,
                          color=PRIMARY_COLORS[index % len(PRIMARY_COLORS)], linewidth=1.5)
        lines.append(line)
    if not lines:
        raise ValueError("主轴字段没有数值数据。")

    auto_primary = default_primary_title(fields)
    displayed_primary = auto_primary if primary_title is None else primary_title
    axis.set_xlabel("" if x_title is None else x_title)
    if x_field is None:
        from matplotlib.ticker import MaxNLocator
        axis.xaxis.set_major_locator(MaxNLocator(integer=True))
        axis.set_xlim(1, len(data.rows))
    elif clock_only:
        from matplotlib.dates import DateFormatter
        axis.xaxis.set_major_formatter(DateFormatter("%H:%M:%S"))
    axis.set_ylabel(displayed_primary, color=PRIMARY_COLORS[0])
    axis.tick_params(axis="y", labelcolor=PRIMARY_COLORS[0])
    axis.grid(True, alpha=0.25)
    axis.margins(x=0.01)
    if primary_span is not None or primary_tick is not None:
        if primary_span is None or primary_tick is None or not all(
            math.isfinite(value) and value > 0 for value in (primary_span, primary_tick)
        ):
            raise ValueError("自定义主轴需要正数的显示范围和刻度间隔。")
        values = [float(row[field]) for field in fields for row in data.rows if is_number(row.get(field))]
        low, high = min(values), max(values)
        span = max(primary_span, (high - low) * 1.1)
        center = (low + high) / 2
        minimum, maximum = center - span / 2, center + span / 2
        tick_count = math.floor(maximum / primary_tick) - math.ceil(minimum / primary_tick) + 1
        if tick_count > 30:
            raise ValueError("当前显示范围会产生超过 30 个刻度，请增大刻度间隔或改用自动模式。")
        axis.set_ylim(minimum, maximum)
        axis.yaxis.set_major_locator(MultipleLocator(primary_tick))
    if secondary != "无":
        y_values = [float(row[secondary]) if is_number(row.get(secondary)) else math.nan for row in data.rows]
        if all(math.isnan(value) for value in y_values):
            raise ValueError("副轴字段没有数值数据。")
        right_axis = axis.twinx()
        plot_x, plot_y = rounded_line_points(x_values, y_values) if rounded_lines else (x_values, y_values)
        line, = right_axis.plot(plot_x, plot_y, label=secondary,
                                color=SECONDARY_COLOR, linewidth=1.4)
        right_axis.set_ylabel(default_secondary_title(secondary) if secondary_title is None else secondary_title,
                              color=SECONDARY_COLOR)
        right_axis.tick_params(axis="y", labelcolor=SECONDARY_COLOR)
        lines.append(line)

    axis.legend(lines, [line.get_label() for line in lines], loc="upper center",
                bbox_to_anchor=(0.5, 1.12), ncol=min(len(lines), 4), frameon=False, fontsize=9)
    figure.suptitle(title_without_unit(displayed_primary) if chart_title is None else chart_title,
                   fontsize=13)
    return figure


class ChartApp:
    def __init__(self, root: tk.Tk, initial_file: str | None = None) -> None:
        self.root = root
        root.title("EDFA 压测图表 Demo")
        root.geometry("1260x920")
        root.minsize(1000, 760)
        self.path_var = tk.StringVar(value=initial_file or "")
        self.secondary_var = tk.StringVar(value="MT")
        self.x_field_var = tk.StringVar(value=ROW_NUMBER)
        self.status_var = tk.StringVar(value="选择 Excel 文件，然后设置主轴和副轴。")
        self.scale_mode_var = tk.StringVar(value="自动")
        self.primary_span_var = tk.StringVar(value="2.0")
        self.primary_tick_var = tk.StringVar(value="0.2")
        self.title_vars = {
            "primary": tk.StringVar(), "secondary": tk.StringVar(),
            "x": tk.StringVar(), "chart": tk.StringVar(),
        }
        self.manual_titles: set[str] = set()
        self._updating_titles = False
        for name, variable in self.title_vars.items():
            variable.trace_add("write", lambda *_args, title_name=name: self.on_title_changed(title_name))
        self.data: TestData | None = None
        self.figure = None
        self.primary_vars: dict[str, tk.BooleanVar] = {}

        controls = ttk.Frame(root, padding=12)
        controls.pack(fill="x")
        controls.columnconfigure(1, weight=1)
        ttk.Label(controls, text="Excel 文件").grid(row=0, column=0, padx=(0, 8), pady=5)
        ttk.Entry(controls, textvariable=self.path_var).grid(row=0, column=1, sticky="ew", pady=5)
        ttk.Button(controls, text="浏览…", command=self.browse).grid(row=0, column=2, padx=(8, 0), pady=5)
        ttk.Label(controls, text="主坐标轴字段\n（可多选）").grid(row=1, column=0, padx=(0, 8), pady=5, sticky="nw")
        self.primary_canvas = tk.Canvas(controls, height=150, highlightthickness=1,
                                        highlightbackground="#CBD5E1")
        self.primary_canvas.grid(row=1, column=1, sticky="ew", pady=5)
        primary_scroll = ttk.Scrollbar(controls, orient="vertical", command=self.primary_canvas.yview)
        primary_scroll.grid(row=1, column=2, sticky="ns", pady=5)
        self.primary_canvas.configure(yscrollcommand=primary_scroll.set)
        self.primary_frame = ttk.Frame(self.primary_canvas)
        self.primary_window = self.primary_canvas.create_window((0, 0), window=self.primary_frame, anchor="nw")
        self.primary_frame.bind("<Configure>", lambda _event: self.primary_canvas.configure(
            scrollregion=self.primary_canvas.bbox("all")))
        self.primary_canvas.bind("<Configure>", lambda event: self.primary_canvas.itemconfigure(
            self.primary_window, width=event.width))
        ttk.Label(controls, text="副坐标轴").grid(row=2, column=0, padx=(0, 8), pady=5)
        self.secondary_box = ttk.Combobox(controls, textvariable=self.secondary_var, state="readonly")
        self.secondary_box.grid(row=2, column=1, sticky="ew", pady=5)
        self.secondary_box.bind("<<ComboboxSelected>>", lambda _event: self.autofill_titles())
        ttk.Label(controls, text="横轴字段").grid(row=3, column=0, padx=(0, 8), pady=5)
        self.x_field_box = ttk.Combobox(controls, textvariable=self.x_field_var, state="readonly")
        self.x_field_box.grid(row=3, column=1, sticky="ew", pady=5)
        self.x_field_box.bind("<<ComboboxSelected>>", lambda _event: self.autofill_titles())
        ttk.Button(controls, text="生成图表", command=self.generate).grid(row=1, column=3, padx=(8, 0), pady=5)
        self.save_button = ttk.Button(controls, text="保存 PNG…", command=self.save, state="disabled")
        self.save_button.grid(row=2, column=3, padx=(8, 0), pady=5)

        titles = ttk.LabelFrame(root, text="标题（可编辑）", padding=(10, 5))
        titles.pack(fill="x", padx=12, pady=(0, 6))
        titles.columnconfigure(1, weight=1)
        titles.columnconfigure(3, weight=1)
        for row, left, right in [(0, "primary", "secondary"), (1, "x", "chart")]:
            for column, key, label in [(0, left, {"primary": "主轴", "x": "横轴"}[left]),
                                       (2, right, {"secondary": "副轴", "chart": "图标题"}[right])]:
                ttk.Label(titles, text=label).grid(row=row, column=column, padx=(0, 6), pady=3)
                ttk.Entry(titles, textvariable=self.title_vars[key]).grid(
                    row=row, column=column + 1, sticky="ew", padx=(0, 12), pady=3)
        ttk.Button(titles, text="恢复自动标题", command=self.reset_titles).grid(
            row=0, column=4, rowspan=2, padx=(2, 0), pady=3)

        scale = ttk.LabelFrame(root, text="主轴显示范围", padding=(10, 5))
        scale.pack(fill="x", padx=12, pady=(0, 6))
        ttk.Label(scale, text="模式").pack(side="left", padx=(0, 6))
        mode_box = ttk.Combobox(scale, textvariable=self.scale_mode_var,
                                values=["自动", "自定义"], state="readonly", width=9)
        mode_box.pack(side="left", padx=(0, 20))
        mode_box.bind("<<ComboboxSelected>>", lambda _event: self.update_scale_controls())
        ttk.Label(scale, text="显示跨度").pack(side="left", padx=(0, 6))
        self.span_entry = ttk.Entry(scale, textvariable=self.primary_span_var, width=10)
        self.span_entry.pack(side="left", padx=(0, 20))
        ttk.Label(scale, text="刻度间隔").pack(side="left", padx=(0, 6))
        self.tick_entry = ttk.Entry(scale, textvariable=self.primary_tick_var, width=10)
        self.tick_entry.pack(side="left", padx=(0, 12))
        ttk.Label(scale, text="混合单位字段请核对坐标含义").pack(side="left")
        self.update_scale_controls()

        analysis = ttk.LabelFrame(root, text="所选主轴数据分析", padding=(10, 5))
        analysis.pack(fill="x", padx=12, pady=(0, 6))
        columns = ("field", "minimum", "maximum", "spread", "unit")
        self.analysis_table = ttk.Treeview(analysis, columns=columns, show="headings", height=3)
        for key, label, width in [
            ("field", "字段", 220), ("minimum", "最小值", 110),
            ("maximum", "最大值", 110), ("spread", "实际波动", 110), ("unit", "单位", 70),
        ]:
            self.analysis_table.heading(key, text=label)
            self.analysis_table.column(key, width=width, anchor="w" if key == "field" else "center")
        self.analysis_table.pack(side="left", fill="x", expand=True)
        analysis_scroll = ttk.Scrollbar(analysis, orient="vertical", command=self.analysis_table.yview)
        analysis_scroll.pack(side="right", fill="y")
        self.analysis_table.configure(yscrollcommand=analysis_scroll.set)

        ttk.Label(root, textvariable=self.status_var, padding=(12, 2)).pack(fill="x")
        self.chart_area = ttk.Frame(root, padding=(12, 4, 12, 12))
        self.chart_area.pack(fill="both", expand=True)
        if initial_file:
            self.load_file()

    def _assign_title(self, name: str, value: str) -> None:
        previous = self._updating_titles
        self._updating_titles = True
        try:
            self.title_vars[name].set(value)
        finally:
            self._updating_titles = previous

    def on_title_changed(self, name: str) -> None:
        if self._updating_titles:
            return
        self.manual_titles.add(name)
        if name == "primary" and "chart" not in self.manual_titles:
            self._assign_title("chart", title_without_unit(self.title_vars["primary"].get()))

    def autofill_titles(self) -> None:
        if self.data is None:
            return
        fields = self.selected_primary_fields()
        defaults = {
            "primary": default_primary_title(fields),
            "secondary": default_secondary_title(self.secondary_var.get()),
            "x": "",
        }
        for name, value in defaults.items():
            if name not in self.manual_titles:
                self._assign_title(name, value)
        if "chart" not in self.manual_titles:
            self._assign_title("chart", title_without_unit(self.title_vars["primary"].get()))

    def reset_titles(self) -> None:
        self.manual_titles.clear()
        self.autofill_titles()

    def update_scale_controls(self) -> None:
        state = "normal" if self.scale_mode_var.get() == "自定义" else "disabled"
        self.span_entry.configure(state=state)
        self.tick_entry.configure(state=state)

    def update_analysis(self) -> None:
        self.analysis_table.delete(*self.analysis_table.get_children())
        if self.data is None:
            return
        for field, minimum, maximum, spread, unit in field_summary(self.data, self.selected_primary_fields()):
            precision = 3 if unit == "mA" else 2
            self.analysis_table.insert("", "end", values=(
                field, f"{minimum:.{precision}f}", f"{maximum:.{precision}f}",
                f"{spread:.{precision}f}", unit or "—",
            ))

    def on_primary_selection_change(self) -> None:
        self.autofill_titles()
        self.update_analysis()

    def browse(self) -> None:
        selected = filedialog.askopenfilename(title="选择 EDFA Excel 文件",
                                              filetypes=[("Excel 工作簿", "*.xlsx *.xlsm")])
        if selected:
            self.path_var.set(selected)
            self.load_file()

    def load_file(self) -> bool:
        try:
            self.data = load_test_data(self.path_var.get())
        except Exception as exc:
            self.data = None
            self.status_var.set("文件读取失败。")
            messagebox.showerror("读取失败", str(exc))
            return False
        for widget in self.primary_frame.winfo_children():
            widget.destroy()
        self.primary_vars = {}
        for index, field in enumerate(self.data.numeric_fields):
            selected = tk.BooleanVar(value=False)
            self.primary_vars[field] = selected
            ttk.Checkbutton(self.primary_frame, text=field, variable=selected,
                            command=self.on_primary_selection_change).grid(
                row=index // 2, column=index % 2, sticky="w", padx=(8, 16), pady=2)
        default = next((field for field in self.data.numeric_fields if field != "MT"),
                       self.data.numeric_fields[0])
        self.primary_vars[default].set(True)
        self.primary_canvas.yview_moveto(0)
        self.secondary_box["values"] = ["无", *self.data.numeric_fields]
        self.secondary_var.set("MT" if "MT" in self.data.numeric_fields and default != "MT" else "无")
        self.x_field_box["values"] = [ROW_NUMBER, *self.data.rows[0].keys()]
        self.x_field_var.set(ROW_NUMBER)
        self.manual_titles.clear()
        self.on_primary_selection_change()
        self.status_var.set(f"已读取 {self.data.sheet_name}：{len(self.data.rows)} 行，可勾选多个主轴字段。")
        return True

    def selected_primary_fields(self) -> list[str]:
        return [field for field, selected in self.primary_vars.items() if selected.get()]

    def generate(self) -> None:
        if self.data is None or self.data.path != Path(self.path_var.get()).expanduser().resolve():
            if not self.load_file():
                return
        selected = self.selected_primary_fields()
        try:
            custom = self.scale_mode_var.get() == "自定义"
            span = float(self.primary_span_var.get()) if custom else None
            tick = float(self.primary_tick_var.get()) if custom else None
            figure = make_figure(
                self.data, selected, self.secondary_var.get(),
                x_field=None if self.x_field_var.get() == ROW_NUMBER else self.x_field_var.get(),
                primary_title=self.title_vars["primary"].get(),
                secondary_title=self.title_vars["secondary"].get(),
                x_title=self.title_vars["x"].get(),
                chart_title=self.title_vars["chart"].get(),
                primary_span=span, primary_tick=tick,
            )
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
        except Exception as exc:
            messagebox.showerror("作图失败", str(exc))
            return
        for widget in self.chart_area.winfo_children():
            widget.destroy()
        self.figure = figure
        canvas = FigureCanvasTkAgg(figure, master=self.chart_area)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        toolbar = NavigationToolbar2Tk(canvas, self.chart_area, pack_toolbar=False)
        toolbar.update()
        toolbar.pack(fill="x")
        self.save_button.configure(state="normal")
        self.status_var.set(f"已生成：横轴 {self.x_field_var.get()}；主轴 {', '.join(selected)}；副轴 {self.secondary_var.get()}。")

    def save(self) -> None:
        if self.figure is None or self.data is None:
            return
        name = f"{self.data.path.stem}_chart.png"
        selected = filedialog.asksaveasfilename(title="保存图表", defaultextension=".png",
                                                initialfile=name, filetypes=[("PNG 图片", "*.png")])
        if selected:
            try:
                self.figure.savefig(selected, dpi=180)
            except OSError as exc:
                messagebox.showerror("保存失败", str(exc))
                return
            self.status_var.set(f"已保存：{selected}")


def main() -> int:
    parser = argparse.ArgumentParser(description="EDFA 双坐标轴折线图 Demo")
    parser.add_argument("--input", help="Excel 文件路径")
    parser.add_argument("--primary", action="append", help="主轴字段；可重复提供或用逗号分隔")
    parser.add_argument("--secondary", default="MT", help="副轴字段，默认 MT；可填“无”")
    parser.add_argument("--x-field", help="横轴字段；默认使用数据行序号")
    parser.add_argument("--straight-lines", action="store_true", help="使用原始直线连接采样点")
    parser.add_argument("--output", help="保存 PNG 的路径；提供时无需启动 GUI")
    args = parser.parse_args()
    if args.output:
        if not args.input:
            parser.error("使用 --output 时必须同时提供 --input")
        try:
            data = load_test_data(args.input)
            selected = [field.strip() for item in (args.primary or []) for field in item.split(",") if field.strip()]
            if not selected:
                selected = [next((field for field in data.numeric_fields if field != args.secondary),
                                 data.numeric_fields[0])]
            figure = make_figure(data, selected, args.secondary, x_field=args.x_field,
                                 rounded_lines=not args.straight_lines)
            target = Path(args.output).expanduser().resolve()
            target.parent.mkdir(parents=True, exist_ok=True)
            figure.savefig(target, dpi=180)
            print(f"已生成 {target}（{len(data.rows)} 行）")
            return 0
        except Exception as exc:
            print(f"生成失败：{exc}", file=sys.stderr)
            return 1
    from edfa_gui import launch_gui
    launch_gui(args.input)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
