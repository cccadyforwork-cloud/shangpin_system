import fs from 'node:fs/promises';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { Workbook, SpreadsheetFile, FileBlob } from '@oai/artifact-tool';

const dir=path.dirname(new URL(import.meta.url).pathname);
if(process.argv.includes('--native-preview')){
  const native=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(dir,'圣诞商品_1688店铺图片SKU对照表.xlsx')));
  const geometry=JSON.parse(await fs.readFile(path.join(dir,'native_geometry.json'),'utf8'));
  for(const item of geometry.sheets){
    const tab=native.worksheets.getItem(item.name);
    for(const col of item.columns)tab.getRange(`${col.letter}1:${col.letter}${item.max_row}`).format.columnWidthPx=col.pixels;
  }
  native.recalculate();
  for(const item of geometry.sheets){
    const lastCol=String.fromCharCode(64+item.max_col);
    const preview=await native.render({sheetName:item.name,range:`A1:${lastCol}${item.max_row}`,scale:1,format:'png'});
    await fs.writeFile(path.join(dir,`preview-native-${item.name}.png`),new Uint8Array(await preview.arrayBuffer()));
  }
  console.log('Native-width simulation previews saved; workbook unchanged.');
  process.exit(0);
}
const data=JSON.parse(await fs.readFile(path.join(dir,'sheet_data.json'),'utf8'));
const wb=Workbook.create();
const sheet=wb.worksheets.add('cady圣诞');
sheet.showGridLines=false;
sheet.tabColor='#204937';
sheet.getRange('A1:D31').format.font={name:'Arial',size:11,color:'#1F2937'};
sheet.getRange('A1:D31').format.verticalAlignment='center';
sheet.getRange('A1:D31').format.horizontalAlignment='center';
sheet.getRange('A1:D31').format.wrapText=true;
sheet.getRange('A1:D1').values=[['1688商家店铺名','商品图片','SKU','备注']];
sheet.getRange('A1:D1').format={fill:'#204937',font:{name:'Arial',bold:true,color:'#FFFFFF',size:12},horizontalAlignment:'center',verticalAlignment:'center',rowHeightPx:38};
sheet.getRange('A2:D31').format.rowHeightPx=132;
sheet.getRange('A1:A31').format.columnWidthPx=230;
sheet.getRange('B1:B31').format.columnWidthPx=220;
sheet.getRange('C1:C31').format.columnWidthPx=205;
sheet.getRange('D1:D31').format.columnWidthPx=285;
sheet.getRange('C2:C31').format.font={name:'Arial',size:12,bold:true,color:'#204937'};
sheet.getRange('C2:C31').format.horizontalAlignment='center';
sheet.getRange('D2:D31').format.horizontalAlignment='center';
sheet.getRange('A2:A31').format.horizontalAlignment='center';
sheet.freezePanes.freezeRows(1);

const values=data.map(row=>[row.shop,row.image?'':'待补款式图',row.sku,row.note]);
sheet.getRange('A2:D31').values=values;
const groups=[];
for(let i=0;i<data.length;){
  let j=i+1;while(j<data.length&&data[j].shop===data[i].shop)j++;
  const start=i+2,end=j+1;
  groups.push({shop:data[i].shop,start,end,skus:data.slice(i,j).map(r=>r.sku)});
  if(end>start){
    sheet.getRange(`A${start+1}:A${end}`).clear({applyTo:'contents'});
    sheet.mergeCells(`A${start}:A${end}`);
  }
  const block=sheet.getRange(`A${start}:A${end}`);
  block.format.fill=groups.length%2?'#EAF1E8':'#F4F6F1';
  block.format.font={name:'Arial',size:12,bold:true,color:'#204937'};
  block.format.verticalAlignment='center';
  sheet.getRange(`A${start}:D${start}`).format.borders={top:{style:'thin',color:'#9EAE9F'}};
  i=j;
}
for(let i=0;i<data.length;i++){
  const row=data[i],excelRow=i+2;
  sheet.getRange(`B${excelRow}:D${excelRow}`).format.borders={bottom:{style:'thin',color:'#E3E8E4'}};
  if(row.image){
    const ratio=Math.min(200/row.image_width,116/row.image_height);
    const width=Math.round(row.image_width*ratio),height=Math.round(row.image_height*ratio);
    const bytes=await fs.readFile(row.image);
    sheet.images.add({dataUrl:'data:image/jpeg;base64,'+bytes.toString('base64'),anchor:{from:{row:excelRow-1,col:1,rowOffsetPx:Math.round((132-height)/2),colOffsetPx:Math.round((220-width)/2)},extent:{widthPx:width,heightPx:height}}});
  }else{
    sheet.getRange(`B${excelRow}`).format={fill:'#FFF4D6',font:{name:'Arial',size:11,color:'#9A6700'},horizontalAlignment:'center',verticalAlignment:'center'};
  }
}
const importData=JSON.parse(await fs.readFile(path.join(dir,'imports/source_data.json'),'utf8'));
const importedChecks=[];
function rgb(c){return c?.type==='rgb'?'#'+c.value.slice(-6):undefined;}
function applySourceStyle(range,style){
  const font={name:style.font.name||'Arial',size:style.font.size||11,bold:style.font.bold,italic:style.font.italic};
  const fontColor=rgb(style.font.color);if(fontColor)font.color=fontColor;
  range.format.font=font;
  range.format.horizontalAlignment='center';
  range.format.verticalAlignment='center';
  range.format.wrapText=true;
  if(style.fill.pattern==='solid')range.format.fill=rgb(style.fill.foreground)||'#FFFFFF';
  const borders={};
  for(const [edge,border] of Object.entries(style.border)){
    if(border.style)borders[edge]={style:border.style,color:rgb(border.color)||'#DCE3EB'};
  }
  if(Object.keys(borders).length)range.format.borders=borders;
  if(style.number_format&&style.number_format!=='General')range.setNumberFormat(style.number_format);
}
for(const [index,table] of importData.tables.entries()){
  const name=index===0?'图图圣诞':'凯旋圣诞';
  const imported=wb.worksheets.add(name);
  imported.showGridLines=false;
  imported.tabColor=index===0?'#203D50':'#283548';
  const lastCol=String.fromCharCode(64+table.headers.length);
  const lastRow=table.rows.length+1;
  for(const column of table.columns)imported.getRange(`${column.letter}1:${column.letter}${lastRow}`).format.columnWidth=column.width;
  for(const [col,header] of table.headers.entries()){
    const cell=imported.getCell(0,col);cell.values=[[header.value]];applySourceStyle(cell,header.style);
  }
  imported.getRange(`A1:${lastCol}1`).format.rowHeight=table.header_height_points;
  const byShop=new Map();
  for(const row of table.rows){
    const shop=row.values[0];
    const key=!shop||shop==='没同款'?`unknown-row-${row.source_row}`:shop;
    if(!byShop.has(key))byShop.set(key,[]);
    byShop.get(key).push(row);
  }
  const ordered=[...byShop.values()].flat();
  for(const [i,row] of ordered.entries()){
    const excelRow=i+2;
    const values=[...row.values];
    // The image column's DISPIMG formula or leftover "4" is replaced by the embedded image itself.
    values[1]=null;
    imported.getRange(`A${excelRow}:${lastCol}${excelRow}`).values=[values];
    imported.getRange(`A${excelRow}:${lastCol}${excelRow}`).format.rowHeight=row.height_points;
    for(const [j,cell] of row.cells.entries())applySourceStyle(imported.getCell(excelRow-1,j),cell.style);
    const cellWidth=table.columns.find(c=>c.letter==='B').width*9;
    const cellHeight=row.height_points*4/3;
    const ratio=Math.min((cellWidth-20)/row.image.width_px,(cellHeight-16)/row.image.height_px);
    const width=Math.round(row.image.width_px*ratio),height=Math.round(row.image.height_px*ratio);
    const bytes=await fs.readFile(row.image.file);
    const mime=row.image.format==='PNG'?'image/png':'image/jpeg';
    imported.images.add({dataUrl:`data:${mime};base64,`+bytes.toString('base64'),anchor:{from:{row:excelRow-1,col:1,rowOffsetPx:Math.round((cellHeight-height)/2),colOffsetPx:Math.round((cellWidth-width)/2)},extent:{widthPx:width,heightPx:height}}});
  }
  let start=2;
  for(const rows of byShop.values()){
    const end=start+rows.length-1;
    if(rows.length>1&&rows[0].values[0]&&rows[0].values[0]!=='没同款'){
      imported.getRange(`A${start+1}:A${end}`).clear({applyTo:'contents'});
      imported.mergeCells(`A${start}:A${end}`);
    }
    start=end+1;
  }
  imported.getRange(`A1:${lastCol}${lastRow}`).format.horizontalAlignment='center';
  imported.getRange(`A1:${lastCol}${lastRow}`).format.verticalAlignment='center';
  imported.freezePanes.freezeRows(1);
  importedChecks.push({name,lastCol,lastRow,sourceRows:ordered.map(r=>r.source_row),skus:ordered.map(r=>r.values[2]),images:ordered.length});
}
wb.recalculate();
const check=await wb.inspect({kind:'table',range:'cady圣诞!A1:D10',include:'values',tableMaxRows:10,tableMaxCols:4,maxChars:2200});
console.log(check.ndjson);
const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},summary:'final formula errors'});
console.log(errors.ndjson);
const output=path.join(dir,'圣诞商品_1688店铺图片SKU对照表.xlsx');
await (await SpreadsheetFile.exportXlsx(wb)).save(output);
execFileSync('/Users/cc/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',[path.join(dir,'fix_native_anchors.py'),output],{stdio:'inherit'});
const fullPreview=await wb.render({sheetName:'cady圣诞',range:'A1:D31',scale:1,format:'png'});
await fs.writeFile(path.join(dir,'preview-full.png'),new Uint8Array(await fullPreview.arrayBuffer()));
for(const item of importedChecks){
  const preview=await wb.render({sheetName:item.name,range:`A1:${item.lastCol}${item.lastRow}`,scale:1,format:'png'});
  await fs.writeFile(path.join(dir,`preview-${item.name}.png`),new Uint8Array(await preview.arrayBuffer()));
  console.log((await wb.inspect({kind:'table',range:`${item.name}!A1:${item.lastCol}4`,include:'values',tableMaxRows:4,tableMaxCols:4,maxChars:800})).ndjson);
}
await fs.writeFile(path.join(dir,'groups.json'),JSON.stringify(groups,null,2));
await fs.writeFile(path.join(dir,'import-checks.json'),JSON.stringify(importedChecks,null,2));
await fs.copyFile(output,'/Users/cc/Desktop/圣诞商品_1688店铺图片SKU对照表.xlsx');
console.log(JSON.stringify({output,desktop:'/Users/cc/Desktop/圣诞商品_1688店铺图片SKU对照表.xlsx',rows:data.length,shops:groups.length,images:data.filter(r=>r.image).length}));
