import base64
import tempfile
import unittest
from pathlib import Path

from edfa_gui import ChartBridge


SAMPLE = Path(__file__).resolve().parents[1] / "outputs" / "edfa_1000_rows_20261128" / "EDFA_压测数据_1000行样例.xlsx"


class GuiBridgeTests(unittest.TestCase):
    def test_sample_excel_flows_to_chart_and_png(self):
        bridge = ChartBridge()
        info = bridge.load_file(str(SAMPLE))
        self.assertEqual(info["row_count"], 1000)
        self.assertIn("Elapsed_h", info["x_fields"])
        config = {
            "primary": ["OA1_Pin", "OA3_Pin"], "secondary": "MT",
            "x_field": "数据行序号", "scale_mode": "custom",
            "span": "2.0", "tick": "0.2",
            "chart_title": "PIN", "primary_title": "PIN (dBm)",
            "secondary_title": "MT (℃)", "x_title": "",
        }
        chart = bridge.generate_chart(config)
        self.assertNotIn("error", chart)
        self.assertEqual(len(chart["x"]), 1000)
        self.assertEqual(chart["x"][0], 1)
        self.assertEqual(len(chart["series"]), 3)
        self.assertEqual(chart["titles"]["x"], "")
        self.assertEqual([entry["field"] for entry in chart["analysis"]], ["OA1_Pin", "OA3_Pin"])
        self.assertAlmostEqual(chart["ylim"][1] - chart["ylim"][0], 2.0)

        with tempfile.TemporaryDirectory(dir=Path.cwd()) as directory:
            target = Path(directory) / "chart.png"

            class Dialog:
                def create_file_dialog(self, *_args, **_kwargs):
                    return (str(target),)

            bridge._window = Dialog()
            saved = bridge.save_png(config)
            self.assertEqual(saved, {"saved": str(target)})
            self.assertGreater(target.stat().st_size, 1000)
            display_target = Path(directory) / "display_chart.png"

            class DisplayDialog:
                def create_file_dialog(self, *_args, **_kwargs):
                    return (str(display_target),)

            bridge._window = DisplayDialog()
            png_url = "data:image/png;base64," + base64.b64encode(target.read_bytes()).decode("ascii")
            self.assertEqual(bridge.save_png_data(png_url), {"saved": str(display_target)})
            self.assertEqual(display_target.read_bytes(), target.read_bytes())


if __name__ == "__main__":
    unittest.main()
