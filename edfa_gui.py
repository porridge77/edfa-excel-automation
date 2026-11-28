"""Desktop web UI for the EDFA chart tool."""

from __future__ import annotations

import base64
from datetime import datetime
from pathlib import Path
from typing import Any

from edfa_chart_demo import (
    ROW_NUMBER, TestData, default_primary_title, default_secondary_title,
    field_summary, is_number, load_test_data, make_figure, title_without_unit,
    x_axis_values,
)


class ChartBridge:
    def __init__(self, initial_path: str | None = None) -> None:
        self._initial_path = initial_path
        self._data: TestData | None = None
        self._window: Any = None

    def initial_state(self) -> dict[str, Any]:
        if self._initial_path:
            return self.load_file(self._initial_path)
        return {"ready": False}

    def browse_file(self) -> dict[str, Any]:
        import webview

        paths = self._window.create_file_dialog(
            webview.FileDialog.OPEN,
            file_types=("Excel 工作簿 (*.xlsx;*.xlsm)",),
        )
        return self.load_file(paths[0]) if paths else {"cancelled": True}

    def load_file(self, path: str) -> dict[str, Any]:
        try:
            data = load_test_data(path)
        except Exception as exc:
            return {"error": str(exc)}
        self._data = data
        default = next((field for field in data.numeric_fields if field != "MT"), data.numeric_fields[0])
        secondary = "MT" if "MT" in data.numeric_fields and default != "MT" else "无"
        return {
            "ready": True,
            "path": str(data.path),
            "filename": data.path.name,
            "sheet": data.sheet_name,
            "row_count": len(data.rows),
            "column_count": len(data.rows[0]),
            "primary_fields": data.numeric_fields,
            "x_fields": [ROW_NUMBER, *data.rows[0].keys()],
            "default_primary": default,
            "default_secondary": secondary,
        }

    def _figure(self, config: dict[str, Any]):
        if self._data is None:
            raise ValueError("请先选择 Excel 文件。")
        fields = config.get("primary") or []
        secondary = config.get("secondary") or "无"
        x_choice = config.get("x_field") or ROW_NUMBER
        x_field = None if x_choice == ROW_NUMBER else x_choice
        custom = config.get("scale_mode") == "custom"
        span = float(config.get("span")) if custom else None
        tick = float(config.get("tick")) if custom else None
        figure = make_figure(
            self._data, fields, secondary, x_field=x_field,
            primary_title=config.get("primary_title"),
            secondary_title=config.get("secondary_title"),
            x_title=config.get("x_title"),
            chart_title=config.get("chart_title"),
            primary_span=span, primary_tick=tick,
            rounded_lines=config.get("line_mode", "rounded") == "rounded",
        )
        return figure, fields, secondary, x_field

    def generate_chart(self, config: dict[str, Any]) -> dict[str, Any]:
        try:
            figure, fields, secondary, x_field = self._figure(config)
            from matplotlib.backends.backend_agg import FigureCanvasAgg
            from matplotlib.dates import date2num

            FigureCanvasAgg(figure).draw()
            axis = figure.axes[0]
            x_values, _clock_only = x_axis_values(self._data, x_field)
            x_positions = [date2num(value) if isinstance(value, datetime) else float(value)
                           for value in x_values]
            series = [
                {"field": field, "values": [float(row[field]) if is_number(row.get(field)) else None
                                              for row in self._data.rows]}
                for field in fields
            ]
            if secondary != "无":
                series.append({"field": secondary, "secondary": True,
                               "values": [float(row[secondary]) if is_number(row.get(secondary)) else None
                                          for row in self._data.rows]})
            right_axis = figure.axes[1] if len(figure.axes) > 1 else None
            summary = [
                {"field": field, "minimum": low, "maximum": high,
                 "spread": spread, "unit": unit}
                for field, low, high, spread, unit in field_summary(self._data, fields)
            ]
            return {
                "x": x_positions,
                "series": series,
                "xlim": list(axis.get_xlim()),
                "ylim": list(axis.get_ylim()),
                "right_ylim": list(right_axis.get_ylim()) if right_axis else None,
                "x_ticks": [{"value": float(tick), "label": label.get_text()}
                            for tick, label in zip(axis.get_xticks(), axis.get_xticklabels())],
                "y_ticks": [{"value": float(tick), "label": label.get_text()}
                            for tick, label in zip(axis.get_yticks(), axis.get_yticklabels())],
                "right_ticks": [{"value": float(tick), "label": label.get_text()}
                                for tick, label in zip(right_axis.get_yticks(), right_axis.get_yticklabels())]
                if right_axis else [],
                "analysis": summary,
                "row_count": len(self._data.rows),
                "titles": {"chart": config.get("chart_title") or title_without_unit(default_primary_title(fields)),
                           "primary": config.get("primary_title") or default_primary_title(fields),
                           "secondary": config.get("secondary_title") or default_secondary_title(secondary),
                           "x": config.get("x_title") or ""},
            }
        except Exception as exc:
            return {"error": str(exc)}

    def save_png(self, config: dict[str, Any]) -> dict[str, Any]:
        try:
            figure, _fields, _secondary, _x_field = self._figure(config)
            import webview

            name = f"{self._data.path.stem}_chart.png"
            paths = self._window.create_file_dialog(
                webview.FileDialog.SAVE,
                save_filename=name,
                file_types=("PNG 图片 (*.png)",),
            )
            if not paths:
                return {"cancelled": True}
            target = Path(paths[0]).with_suffix(".png")
            figure.savefig(target, dpi=180)
            return {"saved": str(target)}
        except Exception as exc:
            return {"error": str(exc)}

    def save_png_data(self, data_url: str) -> dict[str, Any]:
        """Save the displayed SVG chart after the web UI rasterizes it to PNG."""
        try:
            if self._data is None or not data_url.startswith("data:image/png;base64,"):
                raise ValueError("没有可导出的图表。")
            encoded = data_url.partition(",")[2]
            if len(encoded) > 32_000_000:
                raise ValueError("图表图片过大，无法导出。")
            png = base64.b64decode(encoded, validate=True)
            if not png.startswith(b"\x89PNG\r\n\x1a\n"):
                raise ValueError("图表图片格式无效。")
            import webview

            paths = self._window.create_file_dialog(
                webview.FileDialog.SAVE,
                save_filename=f"{self._data.path.stem}_chart.png",
                file_types=("PNG 图片 (*.png)",),
            )
            if not paths:
                return {"cancelled": True}
            target = Path(paths[0]).with_suffix(".png")
            target.write_bytes(png)
            return {"saved": str(target)}
        except Exception as exc:
            return {"error": str(exc)}


def launch_gui(initial_file: str | None = None) -> None:
    import webview

    bridge = ChartBridge(initial_file)
    page = Path(__file__).with_name("ui_app.html")
    window = webview.create_window(
        "EDFA Chart Studio", str(page), js_api=bridge,
        width=1450, height=900, min_size=(650, 500),
        background_color="#f4f7fb",
    )
    bridge._window = window
    webview.start(gui="edgechromium")


if __name__ == "__main__":
    launch_gui()
