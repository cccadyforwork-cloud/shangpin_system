import fs from 'node:fs/promises';
import path from 'node:path';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
process.on('uncaughtException',e=>{console.error(String(e).slice(-2000));process.exit(1);});
const dir=path.dirname(new URL(import.meta.url).pathname);
const input=JSON.parse(await fs.readFile(path.join(dir,'alignment-input.json'),'utf8'));
const pictures=JSON.parse(await fs.readFile(path.join(dir,'data.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(input.source));
const widths=[20,44,32,18,14,32,24,64,48,12,16];
const changes=[];
for(let i=0;i<input.sheets.length;i++){
  const meta=input.sheets[i],sheet=workbook.worksheets.getItem(meta.name);
  const last=meta.max_row,bodyEnd=last-1;
  for(let r=1;r<bodyEnd;r++){
    if(meta.values[r][2] && !meta.values[r][1]){
      meta.values[r][1]='待建立新sku';
      changes.push({sheet:meta.name,cell:`B${r+1}`,value:'待建立新sku'});
    }
  }
  const used=sheet.getRange(`A1:K${last}`);
  used.values=meta.values;
  for(const [address,formula] of meta.formulas)sheet.getRange(address).formulas=[[formula]];
  used.format.horizontalAlignment='center';
  used.format.verticalAlignment='center';
  used.format.wrapText=true;
  used.format.font.name='Arial';
  used.format.font.size=11;
  for(let col=0;col<widths.length;col++)sheet.getRangeByIndexes(0,col,last,1).format.columnWidth=widths[col];
  sheet.getRange('A1:K1').format.rowHeight=36;
  sheet.getRange('A1:K1').format.font.bold=true;
  sheet.getRange(`A2:K${bodyEnd}`).format.rowHeight=96;
  sheet.getRange(`A${last}:K${last}`).format.rowHeight=42;
  sheet.getRange(`A${last}:K${last}`).format.font.bold=true;
  sheet.freezePanes.freezeRows(1);
  sheet.freezePanes.freezeColumns(3);

  const rows=pictures[i===0?'cady':'nov5'].rows;
  sheet.deleteAllDrawings();
  const columnPx=sheet.getRange('A1').format.columnWidthPx;
  const slotWidth=typeof columnPx==='number'?columnPx:180;
  for(let r=0;r<rows.length;r++){
    const rec=rows[r];
    if(rec.values[1]!==meta.values[r+1][2])throw new Error('Picture and SKU row mismatch.');
    if(!rec.thumbnail)continue;
    const bytes=await fs.readFile(rec.thumbnail);
    const [iw,ih]=rec.image_size,scale=108/Math.max(iw,ih);
    const w=Math.round(iw*scale),h=Math.round(ih*scale);
    sheet.images.add({dataUrl:'data:image/jpeg;base64,'+bytes.toString('base64'),anchor:{from:{row:r+1,col:0,colOffsetPx:Math.round((slotWidth-w)/2),rowOffsetPx:Math.round((128-h)/2)},extent:{widthPx:w,heightPx:h}}});
  }
}
workbook.recalculate();
console.log((await workbook.inspect({kind:'table',range:'第二批!A5:D5',tableMaxRows:1,tableMaxCols:4,maxChars:1000})).ndjson);
console.log((await workbook.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},maxChars:500})).ndjson);
for(const [name,range,label] of [
  ['第一批','A1:H7','第一批-居中V2'],
  ['第二批','A1:H7','第二批-居中V2'],
  ['第二批','A24:K31','第二批-尾部V2']
]){
  const image=await workbook.render({sheetName:name,range,scale:1.25,format:'png'});
  await fs.writeFile(path.join(dir,label+'.png'),new Uint8Array(await image.arrayBuffer()));
}
const output=path.join(dir,'退货翻新新旧SKU对照_第一批第二批_含白底图V2.xlsx');
await(await SpreadsheetFile.exportXlsx(workbook)).save(output);
await fs.writeFile(path.join(dir,'alignment-changes.json'),JSON.stringify(changes,null,2));
console.log(JSON.stringify({output,changes}));
