# EDFA 压测图表 Demo

从 Excel 压测数据生成双坐标轴折线图。桌面界面采用宽幅图表工作台：左侧设置区独立滚动，右侧图表始终占据主要空间，下方显示波动分析。主轴字段可以逐项多选，不要求 OA1～OA4 或 Pin、Pout 等字段齐全；副轴默认是 `MT`（文件中有该列时）。

## 项目结构

```mermaid
flowchart LR
    A[Excel 压测文件] --> B[edfa_chart_demo.py<br/>读取、校验、统计、绘图]
    B -->|图表数据| C[edfa_gui.py<br/>pywebview 桥接]
    C <--> D[ui_app.html + ui_app.js<br/>字段设置、SVG 图表、分析结果]
    B --> E[命令行 PNG 输出]
    D --> F[界面 PNG 导出]
    T[tests/] -.验证.-> B
    T -.验证.-> C
```

| 路径 | 作用 |
| --- | --- |
| `edfa_chart_demo.py` | 程序入口；Excel 解析、字段和坐标轴处理、波动统计、Matplotlib 绘图及命令行输出。 |
| `edfa_gui.py` | Python 与界面的桥接；选择文件、生成图表数据、保存 PNG，并启动桌面窗口。 |
| `ui_app.html`、`ui_app.js` | 桌面工作台布局、字段设置、SVG 图表和分析区交互。 |
| `ui_preview.html` | 早期界面效果预览。 |
| `outputs/` | EDFA 列头样例及 1000 行压测样例 Excel。 |
| `build_edfa_sample.mjs`、`edit_edfa_1000.mjs`、`inspect_edfa.mjs` | 样例数据生成与检查脚本。 |
| `tests/` | 图表逻辑、GUI 桥接和界面冒烟检查。 |
| `requirements.txt` | Python 依赖。 |

数据流：选择 Excel 文件后，Python 读取工作表并整理可用字段；界面提交主轴、副轴、横轴和显示设置；Python 返回曲线数据与统计值；界面绘制趋势图并显示分析结果。命令行模式直接用 Matplotlib 输出 PNG。

## 运行

在项目目录使用已有的 `.venv` 安装依赖并启动。界面使用 pywebview 和 Windows WebView2 渲染：

```powershell
.\.venv\Scripts\python.exe -m pip install -r .\requirements.txt
.\.venv\Scripts\python.exe .\edfa_chart_demo.py
```

如果 VS Code 的运行按钮调用了系统 Python，脚本会自动转用项目里的 `.venv\Scripts\python.exe`，以便加载已安装的界面依赖。也可以在 VS Code 中直接选择这个虚拟环境作为 Python 解释器。

在窗口中选择 `.xlsx` 或 `.xlsm` 文件，勾选一个或多个主轴列，再选择副轴和横轴列，点击“生成图表”。横轴默认使用数据行序号（第 1 行到第 N 行），也可以选择 Excel 中的数值、日期或时间列，例如 `Elapsed_h`、`Time`、`Test_Time`。图表右上角可放大或重置视图；“导出 PNG”保存图表。

GUI 会在“主轴数据分析”区域显示每列的最小值、最大值和实际波动。主轴与副轴标题自动识别字段和单位，图标题默认与主轴标题一致但不带单位；横轴标题默认留空。横轴、主轴、副轴和图标题均可编辑；点击“恢复自动标题”可重新生成。修改标题后点击“生成图表”更新图像。

“主轴显示范围”默认自动缩放。切换到“自定义”后，可分别填写显示跨度和刻度间隔，例如 `2.0` 与 `0.2`。若实际数据超出填写的跨度，程序会扩大范围以显示全部数据；刻度过密时会提示调整。多选不同单位的字段时，主轴标题会标为混合单位，分析区仍分别显示各列单位。

“线条连接”默认使用圆滑曲线。曲线经过每个原始采样点，只让点之间的连接更圆润；它不会平均测量值，也不会消除真实毛刺。可随时切换为“原始直线”对照，分析区的最小值、最大值和实际波动始终按原始数据计算。命令行默认也使用圆滑连接；添加 `--straight-lines` 可改为直线。

也可以无界面生成，适合快速检查：

```powershell
.\.venv\Scripts\python.exe .\edfa_chart_demo.py --input ".\outputs\edfa_1000_rows_20261128\EDFA_压测数据_1000行样例.xlsx" --primary OA1_Pin --primary OA3_Pin --secondary MT --output ".\pin_mt_multi_demo.png"
```

命令行可用 `--x-field Time` 指定横轴列；不指定时使用数据行序号。所选横轴列需要每行都有数值、日期或时间，且至少有两个不同的值。Excel 文件只读，不会被修改。
