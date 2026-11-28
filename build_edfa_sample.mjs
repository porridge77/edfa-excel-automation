import fs from 'node:fs/promises';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const outputDir = 'D:/Excel_Automation/outputs/edfa_sample_20261128';
await fs.mkdir(outputDir, { recursive: true });

const workbook = Workbook.create();
const data = workbook.worksheets.add('EDFA压测样例');
const guide = workbook.worksheets.add('字段说明');
data.showGridLines = false;
guide.showGridLines = false;

const context = ['Sample_No', 'Device_SN', 'Test_Time', 'Elapsed_h'];
const metrics = ['Pin', 'Pout', 'Gain', 'Psig', 'pump ILD', 'pump TEC', 'pump TMP'];
const headers = [...context, ...[1, 2, 3, 4].flatMap(oe => metrics.map(metric => `OE${oe}_${metric}`))];
data.getRangeByIndexes(0, 0, 1, headers.length).values = [headers];

const rows = Array.from({ length: 5 }, (_, i) => {
  const row = [i + 1, 'DEMO-001', new Date(Date.UTC(2026, 10, 28, 9 + i, 0)), i * 1];
  for (let oe = 1; oe <= 4; oe++) {
    const pin = Number((-20 + oe * 0.2 + i * 0.03).toFixed(2));
    const gain = Number((20.1 + oe * 0.08 - i * 0.02).toFixed(2));
    const pout = Number((pin + gain).toFixed(2));
    row.push(pin, pout, gain, Number((-18.5 + oe * 0.1 + i * 0.02).toFixed(2)),
      300 + oe * 5 + i, Number((0.8 + oe * 0.02 + i * 0.005).toFixed(3)),
      Number((25 + oe * 0.2 + i * 0.15).toFixed(2)));
  }
  return row;
});
data.getRangeByIndexes(1, 0, rows.length, headers.length).values = rows;

const used = data.getRangeByIndexes(0, 0, rows.length + 1, headers.length);
used.format.font = { name: 'Arial', size: 10, color: '#1F2937' };
used.format.rowHeight = 22;
used.format.verticalAlignment = 'center';
used.format.columnWidth = 16;
data.getRange('B:B').format.columnWidth = 18;
data.getRange('C:C').format.columnWidth = 20;
data.getRange('E:AF').format.columnWidth = 17;
data.getRangeByIndexes(0, 0, 1, headers.length).format = {
  fill: '#17365D',
  font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' },
  rowHeight: 32,
  horizontalAlignment: 'center',
  verticalAlignment: 'center',
};
data.getRange('C2:C6').setNumberFormat('yyyy-mm-dd hh:mm');
data.getRange('D2:D6').setNumberFormat('0.0');
data.getRange('E2:AF6').setNumberFormat('0.00');
data.getRange('A2:B6').format.horizontalAlignment = 'center';
for (const col of ['I', 'P', 'W', 'AD']) data.getRange(`${col}2:${col}6`).setNumberFormat('0');
for (const col of ['J', 'Q', 'X', 'AE']) data.getRange(`${col}2:${col}6`).setNumberFormat('0.000');
data.freezePanes.freezeRows(1);
const table = data.tables.add('A1:AF6', true, 'EDFAStressSample');
table.style = 'TableStyleMedium2';

guide.getRange('A1:C1').values = [['字段', '说明', '单位']];
const descriptions = [
  ['Sample_No', '样例行序号', '—'],
  ['Device_SN', '被测设备序列号；此处仅为虚构编号', '—'],
  ['Test_Time', '该次采样的时间', '日期时间'],
  ['Elapsed_h', '从压测开始至采样时的时长', 'h'],
  ['OE1～OE4_Pin', '各 OE 的输入光功率', '待确认'],
  ['OE1～OE4_Pout', '各 OE 的输出光功率', '待确认'],
  ['OE1～OE4_Gain', '各 OE 的增益', '待确认'],
  ['OE1～OE4_Psig', 'Psig 的具体定义请核对', '待确认'],
  ['OE1～OE4_pump ILD', '泵浦 ILD 读数', '待确认'],
  ['OE1～OE4_pump TEC', '泵浦 TEC 读数', '待确认'],
  ['OE1～OE4_pump TMP', '泵浦温度读数', '待确认'],
];
guide.getRangeByIndexes(1, 0, descriptions.length, 3).values = descriptions;
guide.getRange('A1:C12').format.font = { name: 'Arial', size: 10, color: '#1F2937' };
guide.getRange('A1:C12').format.rowHeight = 25;
guide.getRange('A:A').format.columnWidth = 26;
guide.getRange('B:B').format.columnWidth = 48;
guide.getRange('C:C').format.columnWidth = 16;
guide.getRange('A1:C1').format = {
  fill: '#17365D',
  font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' },
  rowHeight: 28,
  horizontalAlignment: 'center',
};
guide.getRange('A14').values = [['说明：所有测量数值均为虚构样例，仅用于检查列头和表格结构。']];
guide.getRange('A14').format.font = { name: 'Arial', size: 10, italic: true, color: '#5B6573' };

workbook.recalculate();
const inspection = await workbook.inspect({ kind: 'table', range: 'EDFA压测样例!A1:AF3', include: 'values,formulas', tableMaxRows: 3, tableMaxCols: 32, maxChars: 7000 });
console.log(inspection.ndjson);
const errors = await workbook.inspect({ kind: 'match', searchTerm: '#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!', options: { useRegex: true, maxResults: 50 }, summary: 'error scan', maxChars: 1500 });
console.log(errors.ndjson);
for (const [sheetName, range, filename] of [
  ['EDFA压测样例', 'A1:K6', 'data_preview.png'],
  ['字段说明', 'A1:C14', 'guide_preview.png'],
]) {
  const preview = await workbook.render({ sheetName, range, scale: 1.5, format: 'png' });
  await fs.writeFile(`${outputDir}/${filename}`, new Uint8Array(await preview.arrayBuffer()));
}
const file = await SpreadsheetFile.exportXlsx(workbook);
await file.save(`${outputDir}/EDFA_压测数据_列头样例.xlsx`);
console.log(`Saved ${outputDir}/EDFA_压测数据_列头样例.xlsx`);
