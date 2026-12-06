import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';

const root='/Users/cc/Documents/GitHub/shangpin_system';
const dir=path.join(root,'outputs/20261119_christmas_lingxing');
const template=path.join(root,'outputs/20261113_lingxing_grip_01a1c646/羽毛球胶带2店领星产品管理表V1.xlsx');
const filename='二店_圣诞铺货33款_领星产品管理上传表.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(template));
const sheet=wb.worksheets.getItem('产品');
const headers=['型号','*SKU','品名','关联数量1','采购员','采购成本(CNY)','采购链接','供应商名称','含税单价'];
assert.deepEqual(sheet.getRange('A1:I1').values[0],headers);

if(process.argv.includes('--preview')){
  const image=await wb.render({sheetName:'产品',range:'A1:I5',scale:1.25,format:'png'});
  await fs.writeFile(path.join(dir,'template-preview.png'),new Uint8Array(await image.arrayBuffer()));
  console.log((await wb.inspect({kind:'table',range:'产品!A1:I3',tableMaxRows:3,tableMaxCols:9,maxChars:1500})).ndjson);
  process.exit(0);
}

const input=JSON.parse(await fs.readFile(path.join(dir,'upload_rows.json'),'utf8'));
const rows=input.rows;
assert.equal(rows.length,33);
assert.equal(new Set(rows.map(r=>r[1])).size,33);
assert(rows.every(r=>r.length===9 && typeof r[5]==='number' && r[5]>0 && r[5]===r[8]));
const sampleDefaults=sheet.getRange('D2:E2').values[0];
assert(rows.every(r=>r[3]===sampleDefaults[0] && r[4]===sampleDefaults[1]));
for(let r=3;r<=34;r++) sheet.getRange(`A${r}:I${r}`).copyFrom(sheet.getRange('A2:I2'),'all');
sheet.getRange('A1:I34').values=[headers,...rows];
const used=sheet.getRange('A1:I34');
used.format.font={name:'Arial',size:11};
used.format.horizontalAlignment='center';
used.format.verticalAlignment='center';
used.format.wrapText=false;
used.format.rowHeight=30;
sheet.getRange('A1:I1').format.rowHeight=34;
sheet.getRange('A2:B34').setNumberFormat('@');
sheet.getRange('D2:D34').setNumberFormat('0');
sheet.getRange('F2:F34').setNumberFormat('0.00');
sheet.getRange('I2:I34').setNumberFormat('0.00');
for(const [col,width] of Object.entries({A:26,B:26,C:50,D:14,E:13,F:19,G:62,H:43,I:16})) sheet.getRange(`${col}1:${col}34`).format.columnWidth=width;
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(2);
sheet.showGridLines=false;
wb.recalculate();
assert.deepEqual(sheet.getRange('A1:I34').values,[headers,...rows]);
console.log((await wb.inspect({kind:'table',range:'产品!A1:I5',include:'values,formulas',tableMaxRows:5,tableMaxCols:9,maxChars:2400})).ndjson);
console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},maxChars:1000})).ndjson);
for(const [name,range] of [['first','A1:I12'],['last','A27:I34']]){
  const image=await wb.render({sheetName:'产品',range,scale:1.25,format:'png'});
  await fs.writeFile(path.join(dir,`preview-${name}.png`),new Uint8Array(await image.arrayBuffer()));
}
const output=path.join(dir,filename);
await (await SpreadsheetFile.exportXlsx(wb)).save(output);
console.log(JSON.stringify({output,products:rows.length,excluded_parent_rows:3}));
