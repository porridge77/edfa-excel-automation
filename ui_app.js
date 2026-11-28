"use strict";

const $ = selector => document.querySelector(selector);
const $$ = selector => [...document.querySelectorAll(selector)];
const ROW_NUMBER = "数据行序号";
const colors = ["#2d67d8", "#16a8a3", "#8a6add", "#4987c4", "#ab6fa6", "#2f987f", "#526782", "#bb6980"];
let metadata = null;
let chartData = null;
let zoom = 1;
let requestId = 0;
let toastTimer;
const manualTitles = new Set();

function toast(message) {
  const element = $("#toast");
  element.textContent = message;
  element.classList.add("show");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => element.classList.remove("show"), 2800);
}

function unit(field) {
  const name = metric(field);
  if (["PIN", "POUT", "PSIG"].includes(name)) return "dBm";
  if (name === "GAIN") return "dB";
  if (["PUMP TMP", "MT"].includes(name)) return "℃";
  if (["PUMP ILD", "PUMP TEC"].includes(name)) return "mA";
  return "";
}

function metric(field) {
  return field.replace(/^OA\d+[_\s-]*/i, "").replaceAll("_", " ").toUpperCase().trim().replace(/\s+/g, " ");
}

function selectedPrimary() {
  return $$("#primary-list input:checked").map(input => input.value);
}

function automaticPrimaryName(fields) {
  if (!fields.length) return "";
  const words = fields.map(field => metric(field).split(" "));
  const shared = [];
  for (let index = 0; index < Math.min(...words.map(item => item.length)); index++) {
    if (words.every(item => item[index] === words[0][index])) shared.push(words[0][index]);
    else break;
  }
  return shared.join(" ") || "Multiple metrics";
}

function autoTitles() {
  const fields = selectedPrimary();
  const name = automaticPrimaryName(fields);
  const units = [...new Set(fields.map(unit))];
  const primary = !fields.length ? "" : units.length === 1 && units[0] ? `${name} (${units[0]})` : units.length > 1 ? `${name} (multiple units)` : name;
  const secondary = $("#secondary-field").value;
  const defaults = {
    "primary-title": primary,
    "x-title": "",
    "secondary-title": secondary === "无" ? "" : metric(secondary) + (unit(secondary) ? ` (${unit(secondary)})` : ""),
  };
  for (const [id, value] of Object.entries(defaults)) {
    if (!manualTitles.has(id)) $(`#${id}`).value = value;
  }
  if (!manualTitles.has("chart-title")) {
    $("#chart-title").value = $("#primary-title").value.replace(/\s*[（(](?:dBm|dB|mA|℃|°C|multiple units)[）)]\s*$/i, "").trim();
  }
}

function setOptions(select, fields) {
  select.replaceChildren();
  for (const field of fields) {
    const option = document.createElement("option");
    option.value = field;
    option.textContent = field;
    select.appendChild(option);
  }
}

function applyMetadata(info) {
  if (!info || info.cancelled) return;
  if (info.error) { toast(info.error); return; }
  metadata = info;
  $("#file-name").textContent = info.filename;
  $("#file-meta").textContent = `工作表 · ${info.sheet}`;
  $("#row-count").textContent = `${info.row_count.toLocaleString()} 行数据`;
  $("#column-count").textContent = `${info.column_count} 个字段`;
  $("#browse-file").textContent = "更换 Excel 文件";
  $("#chart-sub").textContent = `${info.sheet} · ${info.row_count.toLocaleString()} 个采样点`;
  const list = $("#primary-list");
  list.replaceChildren();
  for (const field of info.primary_fields) {
    const label = document.createElement("label");
    label.className = "option";
    const input = document.createElement("input");
    input.type = "checkbox";
    input.value = field;
    input.checked = field === info.default_primary;
    input.addEventListener("change", () => { autoTitles(); requestChart(); });
    const name = document.createElement("span");
    name.textContent = field;
    const suffix = document.createElement("span");
    suffix.className = "unit";
    suffix.textContent = unit(field);
    label.append(input, name, suffix);
    list.appendChild(label);
  }
  setOptions($("#x-field"), info.x_fields);
  setOptions($("#secondary-field"), ["无", ...info.primary_fields]);
  $("#x-field").value = ROW_NUMBER;
  $("#secondary-field").value = info.default_secondary;
  $("#field-search").value = "";
  manualTitles.clear();
  autoTitles();
  zoom = 1;
  requestChart();
}

function currentConfig() {
  return {
    primary: selectedPrimary(),
    secondary: $("#secondary-field").value,
    x_field: $("#x-field").value,
    scale_mode: $("#scale-mode .active").dataset.mode,
    line_mode: $("#line-mode .active").dataset.mode,
    span: $("#span").value,
    tick: $("#tick").value,
    chart_title: $("#chart-title").value,
    x_title: $("#x-title").value,
    primary_title: $("#primary-title").value,
    secondary_title: $("#secondary-title").value,
  };
}

async function requestChart() {
  if (!metadata) { toast("请先选择 Excel 文件"); return; }
  if (!selectedPrimary().length) { toast("请至少勾选一个主轴字段"); return; }
  const current = ++requestId;
  $("#chart-status").textContent = "正在生成图表…";
  try {
    const response = await window.pywebview.api.generate_chart(currentConfig());
    if (current !== requestId) return;
    if (response.error) { toast(response.error); $("#chart-status").textContent = "生成失败，请检查设置"; return; }
    chartData = response;
    zoom = 1;
    $("#empty-state").hidden = true;
    $("#chart-status").textContent = `已生成 · ${response.row_count.toLocaleString()} 个采样点`;
    $("#chart-axis-hint").textContent = response.right_ylim ? "左轴：主测量值　 ·　 右轴：副轴数据" : "左轴：主测量值";
    renderChart();
  } catch (error) {
    toast(String(error));
    $("#chart-status").textContent = "生成失败";
  }
}

function escapeXml(value) {
  return String(value ?? "").replace(/[&<>"']/g, character => ({"&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&apos;"})[character]);
}

function tickSubset(ticks, bounds, maximum) {
  const visible = ticks.filter(tick => Number.isFinite(tick.value) && tick.value >= bounds[0] - 1e-8 && tick.value <= bounds[1] + 1e-8 && tick.label);
  if (visible.length <= maximum) return visible;
  const step = Math.ceil(visible.length / maximum);
  return visible.filter((_, index) => index % step === 0);
}

function seriesPath(xValues, yValues, rounded) {
  let path = "";
  let start = 0;
  while (start < xValues.length) {
    if (!Number.isFinite(yValues[start])) { start++; continue; }
    let end = start + 1;
    while (end < xValues.length && Number.isFinite(yValues[end])) end++;
    const xs = xValues.slice(start, end);
    const ys = yValues.slice(start, end);
    path += `M${xs[0].toFixed(2)} ${ys[0].toFixed(2)} `;
    const widths = xs.slice(1).map((value, index) => value - xs[index]);
    if (rounded && xs.length >= 3 && widths.every(width => width > 0)) {
      const secants = widths.map((width, index) => (ys[index + 1] - ys[index]) / width);
      const slopes = [secants[0], ...Array(xs.length - 2).fill(0), secants[secants.length - 1]];
      for (let point = 1; point < xs.length - 1; point++) {
        const before = secants[point - 1], after = secants[point];
        if (before * after > 0) {
          const weightBefore = 2 * widths[point] + widths[point - 1];
          const weightAfter = widths[point] + 2 * widths[point - 1];
          slopes[point] = (weightBefore + weightAfter) /
            (weightBefore / before + weightAfter / after);
        }
      }
      widths.forEach((width, point) => {
        const control1x = xs[point] + width / 3;
        const control1y = ys[point] + slopes[point] * width / 3;
        const control2x = xs[point + 1] - width / 3;
        const control2y = ys[point + 1] - slopes[point + 1] * width / 3;
        path += `C${control1x.toFixed(2)} ${control1y.toFixed(2)} ${control2x.toFixed(2)} ${control2y.toFixed(2)} ${xs[point+1].toFixed(2)} ${ys[point+1].toFixed(2)} `;
      });
    } else {
      for (let point = 1; point < xs.length; point++) {
        path += `L${xs[point].toFixed(2)} ${ys[point].toFixed(2)} `;
      }
    }
    start = end;
  }
  return path;
}

function renderChart() {
  if (!chartData) return;
  const svg = $("#chart");
  const width = Math.max(520, svg.clientWidth || 800);
  const height = Math.max(350, svg.clientHeight || 470);
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  const left = 68, right = chartData.right_ylim ? 66 : 28, top = 17, bottom = 51;
  const plotWidth = width - left - right, plotHeight = height - top - bottom;
  const originalX = chartData.xlim;
  const center = (originalX[0] + originalX[1]) / 2;
  const half = (originalX[1] - originalX[0]) / (2 * zoom);
  const xlim = [center - half, center + half];
  const x = value => left + (value - xlim[0]) / (xlim[1] - xlim[0]) * plotWidth;
  const y = (value, bounds) => top + (1 - (value - bounds[0]) / (bounds[1] - bounds[0])) * plotHeight;
  const parts = [`<defs><clipPath id="plot-clip"><rect x="${left}" y="${top}" width="${plotWidth}" height="${plotHeight}"/></clipPath></defs>`,
    `<rect x="${left}" y="${top}" width="${plotWidth}" height="${plotHeight}" fill="#fcfdff" rx="3"/>`];
  const yTicks = tickSubset(chartData.y_ticks, chartData.ylim, 16);
  for (const tick of yTicks) {
    const yy = y(tick.value, chartData.ylim);
    parts.push(`<line x1="${left}" y1="${yy}" x2="${left+plotWidth}" y2="${yy}" stroke="#e8eef5"/>`);
    parts.push(`<text x="${left-11}" y="${yy+4}" text-anchor="end" fill="#90a0b2" font-size="11">${escapeXml(tick.label)}</text>`);
  }
  for (const tick of tickSubset(chartData.x_ticks, xlim, width < 760 ? 5 : 8)) {
    const xx = x(tick.value);
    parts.push(`<line x1="${xx}" y1="${top}" x2="${xx}" y2="${top+plotHeight}" stroke="#f0f3f8"/>`);
    parts.push(`<text x="${xx}" y="${top+plotHeight+25}" text-anchor="middle" fill="#90a0b2" font-size="11">${escapeXml(tick.label)}</text>`);
  }
  for (const tick of tickSubset(chartData.right_ticks, chartData.right_ylim || [0, 1], 16)) {
    const yy = y(tick.value, chartData.right_ylim);
    parts.push(`<text x="${left+plotWidth+11}" y="${yy+4}" fill="#d19a6a" font-size="11">${escapeXml(tick.label)}</text>`);
  }
  chartData.series.forEach((series, index) => {
    const bounds = series.secondary ? chartData.right_ylim : chartData.ylim;
    const color = series.secondary ? "#ed9954" : colors[index % colors.length];
    const xs = chartData.x.map(x);
    const ys = series.values.map(value => value === null ? NaN : y(value, bounds));
    const path = seriesPath(xs, ys, $("#line-mode .active").dataset.mode === "rounded");
    parts.push(`<path d="${path}" clip-path="url(#plot-clip)" fill="none" stroke="${color}" stroke-width="${series.secondary ? 1.9 : 2.1}" stroke-linecap="round" stroke-linejoin="round"/>`);
  });
  parts.push(`<text x="${left+plotWidth/2}" y="${height-4}" text-anchor="middle" fill="#61738b" font-size="11" font-weight="600">${escapeXml(chartData.titles.x)}</text>`);
  parts.push(`<text x="15" y="${top+plotHeight/2}" transform="rotate(-90 15 ${top+plotHeight/2})" text-anchor="middle" fill="#5073ad" font-size="11" font-weight="600">${escapeXml(chartData.titles.primary)}</text>`);
  if (chartData.right_ylim) parts.push(`<text x="${width-12}" y="${top+plotHeight/2}" transform="rotate(90 ${width-12} ${top+plotHeight/2})" text-anchor="middle" fill="#d19a6a" font-size="11" font-weight="600">${escapeXml(chartData.titles.secondary)}</text>`);
  svg.innerHTML = parts.join("");
  $("#display-title").textContent = chartData.titles.chart;
  const legend = $("#legend");
  legend.replaceChildren();
  chartData.series.forEach((series, index) => {
    const item = document.createElement("span");
    item.className = "legend-item";
    const line = document.createElement("i");
    line.style.background = series.secondary ? "#ed9954" : colors[index % colors.length];
    item.append(line, document.createTextNode(series.field + (series.secondary ? " · 右轴" : "")));
    legend.appendChild(item);
  });
  const body = $("#analysis-body");
  body.replaceChildren();
  for (const stat of chartData.analysis) {
    const row = document.createElement("tr");
    const precision = stat.unit === "mA" ? 3 : 2;
    for (const value of [stat.field, stat.minimum.toFixed(precision), stat.maximum.toFixed(precision), stat.spread.toFixed(precision), stat.unit || "—"]) {
      const cell = document.createElement("td");
      cell.textContent = value;
      row.appendChild(cell);
    }
    const spread = row.children[3];
    const badge = document.createElement("span");
    badge.className = "spread";
    badge.textContent = spread.textContent;
    spread.replaceChildren(badge);
    body.appendChild(row);
  }
}

async function chartPngDataUrl() {
  const plot = $("#chart");
  const width = Math.round(plot.viewBox.baseVal.width);
  const plotHeight = Math.round(plot.viewBox.baseVal.height);
  const perRow = Math.max(1, Math.floor((width - 80) / 170));
  const legendRows = Math.ceil(chartData.series.length / perRow);
  const headerHeight = 76 + legendRows * 27;
  const height = plotHeight + headerHeight;
  const legend = chartData.series.map((series, index) => {
    const x = 48 + (index % perRow) * 170;
    const y = 75 + Math.floor(index / perRow) * 27;
    const color = series.secondary ? "#ed9954" : colors[index % colors.length];
    return `<line x1="${x}" y1="${y}" x2="${x+17}" y2="${y}" stroke="${color}" stroke-width="3"/><text x="${x+24}" y="${y+4}" fill="#50627a" font-size="12">${escapeXml(series.field)}</text>`;
  }).join("");
  const markup = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" font-family="Segoe UI, Microsoft YaHei UI, sans-serif"><rect width="100%" height="100%" fill="#fff"/><text x="48" y="42" fill="#14243a" font-size="22" font-weight="700">${escapeXml(chartData.titles.chart)}</text>${legend}<g transform="translate(0 ${headerHeight})">${plot.innerHTML}</g></svg>`;
  const url = URL.createObjectURL(new Blob([markup], {type: "image/svg+xml;charset=utf-8"}));
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const canvas = document.createElement("canvas");
    canvas.width = width * 2;
    canvas.height = height * 2;
    const context = canvas.getContext("2d");
    context.scale(2, 2);
    context.drawImage(image, 0, 0);
    return canvas.toDataURL("image/png");
  } finally {
    URL.revokeObjectURL(url);
  }
}

$("#field-search").addEventListener("input", event => {
  const query = event.target.value.trim().toLowerCase();
  $$("#primary-list .option").forEach(label => label.hidden = !label.textContent.toLowerCase().includes(query));
});
$$(".rail-icon[data-nav]").forEach(button => button.addEventListener("click", () => {
  $$(".rail-icon[data-nav]").forEach(item => item.classList.toggle("active", item === button));
  const target = button.dataset.nav;
  if (target === "file") $(".inspector").scrollTo({top: 0, behavior: "smooth"});
  else $(target === "analysis" ? ".analysis-card" : ".chart-card").scrollIntoView({behavior: "smooth", block: "start"});
}));
$("#browse-file").addEventListener("click", async () => {
  try { applyMetadata(await window.pywebview.api.browse_file()); }
  catch (error) { toast(String(error)); }
});
$("#x-field").addEventListener("change", () => { autoTitles(); requestChart(); });
$("#secondary-field").addEventListener("change", () => { autoTitles(); requestChart(); });
$$("#scale-mode button").forEach(button => button.addEventListener("click", () => {
  $$("#scale-mode button").forEach(item => item.classList.toggle("active", item === button));
  const custom = button.dataset.mode === "custom";
  $("#span").disabled = !custom;
  $("#tick").disabled = !custom;
  if (metadata) requestChart();
}));
$$("#line-mode button").forEach(button => button.addEventListener("click", () => {
  $$("#line-mode button").forEach(item => item.classList.toggle("active", item === button));
  renderChart();
}));
$("#span").addEventListener("change", requestChart);
$("#tick").addEventListener("change", requestChart);
$("#reset-titles").addEventListener("click", () => { manualTitles.clear(); autoTitles(); requestChart(); });
$("#generate").addEventListener("click", requestChart);
$("#export-png").addEventListener("click", async () => {
  if (!chartData) { toast("请先生成图表"); return; }
  try {
    const result = await window.pywebview.api.save_png_data(await chartPngDataUrl());
    if (result.error) toast(result.error);
    else if (result.saved) toast(`已保存：${result.saved}`);
  } catch (error) { toast(String(error)); }
});
$("#zoom-in").addEventListener("click", () => { if (chartData) { zoom = Math.min(zoom * 1.5, 12); renderChart(); } });
$("#reset-chart").addEventListener("click", () => { if (chartData) { zoom = 1; renderChart(); } });
for (const id of ["chart-title", "x-title", "primary-title", "secondary-title"]) {
  $(`#${id}`).addEventListener("input", () => {
    manualTitles.add(id);
    if (id === "primary-title" && !manualTitles.has("chart-title")) {
      $("#chart-title").value = $("#primary-title").value.replace(/\s*[（(](?:dBm|dB|mA|℃|°C|multiple units)[）)]\s*$/i, "").trim();
    }
  });
  $(`#${id}`).addEventListener("change", requestChart);
}
new ResizeObserver(renderChart).observe($(".plot-wrap"));
window.addEventListener("pywebviewready", async () => {
  try { applyMetadata(await window.pywebview.api.initial_state()); }
  catch (error) { toast(String(error)); }
});
