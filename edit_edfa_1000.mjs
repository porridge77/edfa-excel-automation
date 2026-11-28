import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const sourcePath = 'D:/Excel_Automation/outputs/edfa_sample_20261128/EDFA_压测数据_列头样例.xlsx';
const outputDir = 'D:/Excel_Automation/outputs/edfa_1000_rows_20261128';
const outputPath = `${outputDir}/EDFA_压测数据_1000行样例.xlsx`;
await fs.mkdir(outputDir, { recursive: true });

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(sourcePath));
const data = workbook.worksheets.getItem('EDFA压测样例');
const guide = workbook.worksheets.getItem('字段说明');
const headers = data.getRange('A1:AF1').values[0];
const expected = ['Device_SN', 'Test_Time', 'Elapsed_h', 'MT',
  ...[1, 2, 3, 4].flatMap(oa => ['Pin', 'Pout', 'Gain', 'Psig', 'pump ILD', 'pump TEC', 'pump TMP'].map(metric => `OA${oa}_${metric}`))];
if (JSON.stringify(headers) !== JSON.stringify(expected)) throw new Error('Local headers changed; inspect them before editing.');
const first = data.getRange('A2:AF2').values[0];
if (!Number.isFinite(first[1])) throw new Error('Test_Time is not stored as an Excel date serial.');

let seed = 20261128;
function noise() {
  seed = (1664525 * seed + 1013904223) >>> 0;
  return (seed / 4294967296) * 2 - 1;
}
const round = (value, places) => Number(value.toFixed(places));
const wave = (i, period, phase, amplitude, jitter) => amplitude * Math.sin((2 * Math.PI * i) / period + phase) + jitter * noise();
const rows = [];
for (let i = 0; i < 1000; i++) {
  if (i === 0) { rows.push([...first]); continue; }
  const mt = round(30 + 10 * Math.sin((2 * Math.PI * i) / 168 - Math.PI / 6), 1);
  const row = [first[0], first[1] + i / 24, i, mt];
  for (let oa = 0; oa < 4; oa++) {
    const base = first.slice(4 + 7 * oa, 11 + 7 * oa);
    const pin = round(base[0] + wave(i, 79 + 5 * oa, oa * 0.4, 0.11, 0.025), 2);
    const gain = round(base[2] + wave(i, 101 + 3 * oa, oa * 0.7, 0.07, 0.018), 2);
    const pout = round(pin + gain, 2);
    const psig = round(base[3] + wave(i, 93 + 7 * oa, oa * 0.5, 0.18, 0.025), 2);
    const ild = round(base[4] + wave(i, 113 + 2 * oa, oa * 0.6, 0.21, 0.03), 2);
    const tec = round(base[5] + wave(i, 67 + 2 * oa, oa * 0.3, 0.035, 0.006), 3);
    const tmp = round(base[6] + wave(i, 139 + 3 * oa, oa * 0.2, 0.22, 0.025), 2);
    row.push(pin, pout, gain, psig, ild, tec, tmp);
  }
  rows.push(row);
}

const stats = [];
for (let col = 4; col < 32; col++) {
  const values = rows.map(row => row[col]);
  const spread = round(Math.max(...values) - Math.min(...values), 6);
  stats.push({name: headers[col], min: Math.min(...values), max: Math.max(...values), spread});
  if (spread > 0.6 + 1e-9) throw new Error(`${headers[col]} spread ${spread} exceeds 0.6`);
}
for (let i = 0; i < rows.length; i++) {
  if (rows[i].length !== 32 || rows[i][2] !== i) throw new Error(`Invalid row ${i + 2}`);
  for (let oa = 0; oa < 4; oa++) {
    const start = 4 + oa * 7;
    if (Math.abs(round(rows[i][start + 1] - rows[i][start], 2) - rows[i][start + 2]) > 1e-9)
      throw new Error(`Gain mismatch at row ${i + 2}, OA${oa + 1}`);
  }
}

data.getRange('A2:AF6').values = rows.slice(0, 5);
const table = data.tables.items[0];
if (!table) throw new Error('Expected existing Excel table is missing.');
table.rows.add(null, rows.slice(5));

guide.getRange('A2:C12').values = [
  ['Device_SN', '被测设备序列号；此处仅为虚构编号', '—'],
  ['Test_Time', '该次采样的时间', '日期时间'],
  ['Elapsed_h', '从压测开始至采样时的时长', 'h'],
  ['MT', '环境温度；此列随压测时间持续变化', '待确认'],
  ['OA1～OA4_Pin', '各 OA 的输入光功率', '待确认'],
  ['OA1～OA4_Pout', '各 OA 的输出光功率', '待确认'],
  ['OA1～OA4_Gain', '各 OA 的增益', '待确认'],
  ['OA1～OA4_Psig', 'Psig 的具体定义请核对', '待确认'],
  ['OA1～OA4_pump ILD', '泵浦 ILD 读数', '待确认'],
  ['OA1～OA4_pump TEC', '泵浦 TEC 读数', '待确认'],
  ['OA1～OA4_pump TMP', '泵浦温度读数', '待确认'],
];
guide.getRange('A14').values = [['说明：1000 行测量数据均为虚构样例；除 MT 外，各测量列的最大值与最小值之差不超过 0.6。']];

data.getRange('B7:B1001').setNumberFormat('yyyy-mm-dd hh:mm');
data.getRange('C7:D1001').setNumberFormat('0.0');
data.getRange('A7:A1001').format.horizontalAlignment = 'center';
for (let oa = 0; oa < 4; oa++) {
  for (let m = 0; m < 7; m++) {
    const index = 4 + oa * 7 + m;
    let n = index + 1;
    let letter = '';
    while (n > 0) { n--; letter = String.fromCharCode(65 + n % 26) + letter; n = Math.floor(n / 26); }
    data.getRange(`${letter}${m === 4 ? 2 : 7}:${letter}1001`).setNumberFormat(m === 5 ? '0.000' : '0.00');
  }
}

workbook.recalculate();
const check = await workbook.inspect({kind:'table',range:'EDFA压测样例!A997:AF1001',include:'values,formulas',tableMaxRows:5,tableMaxCols:32,maxChars:500});
console.log(check.ndjson.slice(0, 500));
const errors = await workbook.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:100},summary:'final error scan',maxChars:1000});
console.log(errors.ndjson);

for (const [sheetName, range, filename] of [
  ['EDFA压测样例', 'A1:K7', 'first_rows.png'],
  ['EDFA压测样例', 'A994:K1001', 'last_rows.png'],
  ['字段说明', 'A1:C14', 'field_guide.png'],
]) {
  const preview = await workbook.render({sheetName,range,scale:1.5,format:'png'});
  await fs.writeFile(`${outputDir}/${filename}`,new Uint8Array(await preview.arrayBuffer()));
}
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
const saved = await SpreadsheetFile.importXlsx(await FileBlob.load(outputPath));
const savedData = saved.worksheets.getItem('EDFA压测样例');
if (savedData.getUsedRange().address !== 'A1:AF1001') throw new Error('Exported data range is incomplete.');
if (JSON.stringify(savedData.getRange('A1:AF1').values[0]) !== JSON.stringify(expected)) throw new Error('Exported headers differ.');
if (savedData.getRange('D2').values[0][0] === savedData.getRange('D1001').values[0][0]) throw new Error('MT did not vary.');
console.log(JSON.stringify({outputPath,rows:rows.length,columns:headers.length,mtMin:Math.min(...rows.map(r=>r[3])),mtMax:Math.max(...rows.map(r=>r[3])),maxMeasurementSpread:Math.max(...stats.map(s=>s.spread)),measurementSpreads:stats}));
