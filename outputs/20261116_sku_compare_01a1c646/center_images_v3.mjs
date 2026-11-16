import fs from 'node:fs/promises';
import path from 'node:path';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
process.on('uncaughtException',e=>{console.error(String(e).slice(-2500));process.exit(1);});
const dir=path.dirname(new URL(import.meta.url).pathname);
const source=path.join(dir,'退货翻新新旧SKU对照_第一批第二批_含白底图V2.xlsx');
const target=path.join(dir,'退货翻新新旧SKU对照_第一批第二批_含白底图V3.xlsx');
const data=JSON.parse(await fs.readFile(path.join(dir,'data.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(source));
const report=[];
for(const [name,key] of [['第一批','cady'],['第二批','nov5']]){
  const sheet=wb.worksheets.getItem(name),rows=data[key].rows;
  const width=sheet.getRange('A1').format.columnWidth;
  // OOXML column width uses the Normal font's maximum digit width. In this
  // workbook WPS uses 7 px, while the previewer reports 9 px per width unit.
  // WPS verification confirms A's stored width 20 corresponds to 140 px.
  const maxDigitWidth=7;
  const cellWidth=Math.floor(((256*width+Math.floor(128/maxDigitWidth))/256)*maxDigitWidth);
  const cellHeight=sheet.getRange('A2').format.rowHeight*96/72;
  if(width!==20 || Math.abs(cellHeight-128)>0.01)throw new Error('Unexpected source cell dimensions.');
  const oldSkus=sheet.getRange(`C2:C${rows.length+1}`).values;
  sheet.deleteAllDrawings();
  for(let index=0;index<rows.length;index++){
    const r=rows[index];
    if(r.values[1]!==oldSkus[index][0])throw new Error('Image/SKU row mismatch.');
    if(!r.thumbnail)continue;
    const [iw,ih]=r.image_size,scale=108/Math.max(iw,ih);
    const w=Math.round(iw*scale),h=Math.round(ih*scale);
    const x=(cellWidth-w)/2,y=(cellHeight-h)/2;
    const bytes=await fs.readFile(r.thumbnail);
    sheet.images.add({dataUrl:'data:image/jpeg;base64,'+bytes.toString('base64'),anchor:{from:{row:index+1,col:0,colOffsetPx:x,rowOffsetPx:y},extent:{widthPx:w,heightPx:h}}});
    report.push({sheet:name,row:index+2,width:w,height:h,x,y,cellWidth,cellHeight});
  }
}
wb.recalculate();
await(await SpreadsheetFile.exportXlsx(wb)).save(target);
await fs.writeFile(path.join(dir,'image-centering-v3.json'),JSON.stringify(report,null,2));
console.log(JSON.stringify({output:target,pictures:report.length,firstPicture:report[0]}));
