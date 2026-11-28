import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const path = 'D:/Excel_Automation/outputs/edfa_sample_20261128/EDFA_压测数据_列头样例.xlsx';
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(path));
console.log((await workbook.inspect({kind:'workbook,sheet,table',maxChars:12000,tableMaxRows:5,tableMaxCols:40})).ndjson);
for (const sheet of workbook.worksheets.items) {
  const used = sheet.getUsedRange();
  console.log(JSON.stringify({sheet:sheet.name,address:used.address,headers:sheet.getRange('A1:AZ1').values[0].filter(x=>x!==null&&x!==''),firstRows:sheet.getRange('A2:AZ6').values.map(r=>r.filter(x=>x!==null&&x!==''))}));
  const preview = await workbook.render({sheetName:sheet.name,range:sheet.name==='字段说明'?'A1:C14':'A1:K6',scale:1.5,format:'png'});
  await fs.writeFile(`D:/Excel_Automation/inspect_${sheet.name}.png`,new Uint8Array(await preview.arrayBuffer()));
}
