"""Manual end-to-end smoke check for the WebView UI."""

import json
import sys
import time
from pathlib import Path

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(root))

import webview

from edfa_gui import ChartBridge


sample = root / "outputs" / "edfa_1000_rows_20261128" / "EDFA_压测数据_1000行样例.xlsx"
bridge = ChartBridge(str(sample))
window = webview.create_window(
    "EDFA UI smoke", str(root / "ui_app.html"), js_api=bridge,
    width=1050, height=720,
)
bridge._window = window
result = {}


def inspect() -> None:
    global result
    try:
        time.sleep(5)
        result = window.evaluate_js("""({
            rows: document.getElementById('row-count').textContent,
            status: document.getElementById('chart-status').textContent,
            x_title: document.getElementById('x-title').value,
            paths: document.querySelectorAll('#chart path').length,
            fields: document.querySelectorAll('#primary-list input').length
        })""")
        result["rounded_path"] = window.evaluate_js(
            "document.querySelector('#chart path').getAttribute('d').includes('C')"
        )
        window.evaluate_js("document.querySelector('#line-mode button[data-mode=\"straight\"]').click()")
        result["straight_path"] = window.evaluate_js(
            "document.querySelector('#chart path').getAttribute('d').includes('C')"
        )
        window.evaluate_js("document.querySelector('#line-mode button[data-mode=\"rounded\"]').click()")
        window.evaluate_js("document.querySelector('#primary-list input[value=\"OA3_Pin\"]').click()")
        time.sleep(2)
        result["analysis_rows"] = window.evaluate_js(
            "document.querySelectorAll('#analysis-body tr').length"
        )
        result["primary_title"] = window.evaluate_js(
            "document.getElementById('primary-title').value"
        )
        window.evaluate_js("""(() => {
            const title = document.getElementById('primary-title');
            title.value = '自定义主轴';
            title.dispatchEvent(new Event('input', {bubbles: true}));
            document.querySelector('#primary-list input[value="OA2_Pin"]').click();
        })()""")
        time.sleep(2)
        result["manual_title"] = window.evaluate_js(
            "document.getElementById('primary-title').value"
        )
        window.evaluate_js("""chartPngDataUrl().then(data => {
            window.__smokePngLength = data.length;
        }).catch(error => { window.__smokePngError = String(error); })""")
        time.sleep(2)
        result["png_length"] = window.evaluate_js("window.__smokePngLength || 0")
        result["png_error"] = window.evaluate_js("window.__smokePngError || ''")
        window.resize(740, 700)
        time.sleep(1)
        result["narrow_layout"] = window.evaluate_js(
            "getComputedStyle(document.querySelector('.app')).display"
        )
        print(json.dumps(result, ensure_ascii=False), flush=True)
    finally:
        window.destroy()


webview.start(inspect, gui="edgechromium")
if ("1,000" not in result.get("rows", "") or result.get("paths", 0) < 2
        or result.get("x_title") != ""
        or result.get("narrow_layout") != "block" or result.get("analysis_rows") != 2
        or result.get("primary_title") != "PIN (dBm)"
        or result.get("manual_title") != "自定义主轴"
        or result.get("png_length", 0) < 1000
        or not result.get("rounded_path") or result.get("straight_path")):
    raise SystemExit("WebView UI did not load the Excel chart")
