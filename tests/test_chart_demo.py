import tempfile
import unittest
from datetime import datetime, time
from pathlib import Path

from openpyxl import Workbook

from edfa_chart_demo import (
    common_primary_name, default_primary_title, field_summary, field_unit,
    load_test_data, make_figure, title_without_unit,
    x_axis_values, rounded_line_points,
)


class ChartDemoTests(unittest.TestCase):
    def test_incomplete_columns_can_share_primary_axis(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as directory:
            self.assertTrue(Path(directory).resolve().is_relative_to(Path.cwd().resolve()))
            source = Path(directory) / "small.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Elapsed_h", "OA2_Pin", "OA4_Pout", "MT"])
            sheet.append([0, -19.8, 0.5, 25])
            sheet.append([1, -19.7, 0.6, 30])
            workbook.save(source)

            data = load_test_data(source)
            self.assertIsNone(data.x_field)
            self.assertEqual(data.numeric_fields, ["OA2_Pin", "OA4_Pout", "MT"])
            figure = make_figure(data, ["OA2_Pin", "OA4_Pout"], "MT")
            self.assertEqual(list(figure.axes[0].lines[0].get_xdata()), [1.0, 2.0])
            self.assertEqual(figure.axes[0].get_xlabel(), "")
            elapsed_figure = make_figure(data, "OA2_Pin", "MT", x_field="Elapsed_h")
            self.assertEqual(list(elapsed_figure.axes[0].lines[0].get_xdata()), [0.0, 1.0])
            self.assertEqual(elapsed_figure.axes[0].get_xlabel(), "")
            named_x_figure = make_figure(data, "OA2_Pin", "MT", x_field="Elapsed_h",
                                         x_title="测试时间 (h)")
            self.assertEqual(named_x_figure.axes[0].get_xlabel(), "测试时间 (h)")
            self.assertEqual([line.get_label() for line in figure.axes[0].lines],
                             ["OA2_Pin", "OA4_Pout"])
            self.assertEqual([line.get_label() for line in figure.axes[1].lines], ["MT"])
            self.assertEqual(figure.axes[1].get_ylabel(), "MT (℃)")
            summary = field_summary(data, ["OA2_Pin", "OA4_Pout"])
            self.assertAlmostEqual(summary[0][3], 0.1)

            scaled = make_figure(data, ["OA2_Pin"], "MT", primary_span=2.0,
                                 primary_tick=0.2)
            low, high = scaled.axes[0].get_ylim()
            self.assertAlmostEqual(high - low, 2.0)
            self.assertLessEqual(low, -19.8)
            self.assertGreaterEqual(high, -19.7)
            self.assertAlmostEqual(scaled.axes[0].get_yticks()[1] - scaled.axes[0].get_yticks()[0], 0.2)

    def test_missing_mt_and_elapsed_columns_still_work(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as directory:
            self.assertTrue(Path(directory).resolve().is_relative_to(Path.cwd().resolve()))
            source = Path(directory) / "minimal.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["OA1_Pin", "OA3_Pin"])
            sheet.append([-19.8, -19.4])
            sheet.append([-19.7, -19.3])
            workbook.save(source)

            data = load_test_data(source)
            self.assertIsNone(data.x_field)
            figure = make_figure(data, ["OA1_Pin", "OA3_Pin"], "无")
            self.assertEqual(len(figure.axes), 1)
            self.assertEqual(len(figure.axes[0].lines), 2)

    def test_titles_and_units_for_shared_metrics(self):
        fields = ["OA1_pump TMP", "OA3_pump TMP"]
        self.assertEqual(common_primary_name(fields), "PUMP TMP")
        self.assertEqual(default_primary_title(fields), "PUMP TMP (℃)")
        self.assertEqual(title_without_unit(default_primary_title(fields)), "PUMP TMP")
        self.assertEqual(field_unit("OA1_Pin"), "dBm")
        self.assertEqual(field_unit("OA2_Pout"), "dBm")
        self.assertEqual(field_unit("OA4_Psig"), "dBm")
        self.assertEqual(field_unit("OA3_Gain"), "dB")
        self.assertEqual(field_unit("OA1_pump ILD"), "mA")
        self.assertEqual(field_unit("OA1_pump TEC"), "mA")
        self.assertEqual(field_unit("MT"), "℃")
        self.assertEqual(default_primary_title(["OA1_pump TMP", "OA2_pump TEC"]),
                         "PUMP (multiple units)")

    def test_rounded_connection_keeps_original_samples_and_extremes(self):
        original_x = [1, 2, 3, 4, 5]
        original_y = [0.0, 1.0, 0.0, 0.8, 0.0]
        rounded_x, rounded_y = rounded_line_points(original_x, original_y)
        self.assertEqual(len(rounded_x), 25)
        for index, (x, y) in enumerate(zip(original_x, original_y)):
            self.assertAlmostEqual(rounded_x[index * 6], x)
            self.assertAlmostEqual(rounded_y[index * 6], y)
        self.assertGreaterEqual(min(rounded_y), min(original_y))
        self.assertLessEqual(max(rounded_y), max(original_y))

    def test_other_time_columns_can_be_selected_for_x_axis(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as directory:
            source = Path(directory) / "other_time.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Time", "Test_Time", "OA1_Pin", "MT"])
            sheet.append(["12:00:00", datetime(2026, 11, 28, 12, 0), -19.8, 25])
            sheet.append(["12:05:00", datetime(2026, 11, 28, 12, 5), -19.7, 30])
            workbook.save(source)
            data = load_test_data(source)
            values, clock_only = x_axis_values(data, "Time")
            self.assertEqual([value.time() for value in values], [time(12, 0), time(12, 5)])
            self.assertTrue(clock_only)
            figure = make_figure(data, "OA1_Pin", "MT", x_field="Time")
            self.assertEqual(figure.axes[0].get_xlabel(), "")
            dates, clock_only = x_axis_values(data, "Test_Time")
            self.assertEqual(dates[1], datetime(2026, 11, 28, 12, 5))
            self.assertFalse(clock_only)
            self.assertEqual(len(make_figure(data, "OA1_Pin", "MT", x_field="Test_Time").axes), 2)


if __name__ == "__main__":
    unittest.main()
