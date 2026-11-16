import fs from 'node:fs/promises';
import path from 'node:path';
import {FileBlob, SpreadsheetFile, Workbook} from '@oai/artifact-tool';
process.on('uncaughtException',error=>{console.error(error.name+': '+(error.issues?JSON.stringify(error.issues.slice(0,2)):error.message));console.error(error.stack?.split('\n').slice(-5).join('\n'));process.exit(1);});

const out=path.dirname(new URL(import.meta.url).pathname);
const data=JSON.parse(await fs.readFile(path.join(out,'data.json'),'utf8'));
const cady=await SpreadsheetFile.importXlsx(await FileBlob.load(data.attachment));
const mainName='仓库贴标清单';
async function render(wb,sheetName,range,name){
  const blob=await wb.render({sheetName,range,scale:1.35,format:'png'});
  await fs.writeFile(path.join(out,name+'.png'),new Uint8Array(await blob.arrayBuffer()));
}
if(process.argv.includes('--preview')){
  await render(cady,mainName,'A1:G7','source-main');
  await render(cady,'整理说明','A1:B9','source-notes');
  console.log('Existing template rendered for review.');
  process.exit(0);
}

async function addPictures(sheet,rows){
  sheet.getRange('A1').values=[['商品白底图']];
  sheet.getRange('A1').format={fill:'#7D8FA3',font:{name:'Arial',size:11,bold:true,color:'#FFFFFF'},horizontalAlignment:'center',verticalAlignment:'center'};
  sheet.getRange(`A1:A${rows.length+1}`).format.columnWidthPx=138;
  sheet.getRange(`A2:A${rows.length+1}`).format.fill='#FFFFFF';
  sheet.getRange(`A2:K${rows.length+1}`).format.rowHeightPx=124;
  for(let i=0;i<rows.length;i++){
    const r=rows[i];
    if(!r.thumbnail){
      sheet.getRange(`A${i+2}`).values=[['待补实物图']];
      sheet.getRange(`A${i+2}`).format={fill:'#FFF1CB',font:{name:'Arial',size:11,color:'#8A5A16'},horizontalAlignment:'center',verticalAlignment:'center'};
      continue;
    }
    const bytes=await fs.readFile(r.thumbnail);
    const [w,h]=r.image_size,ratio=110/Math.max(w,h);
    const widthPx=Math.round(w*ratio),heightPx=Math.round(h*ratio);
    sheet.images.add({dataUrl:'data:image/jpeg;base64,'+bytes.toString('base64'),anchor:{from:{row:i+1,col:0,colOffsetPx:Math.round((138-widthPx)/2),rowOffsetPx:Math.round((124-heightPx)/2)},extent:{widthPx,heightPx}}});
  }
}

const sheet=cady.worksheets.getItem(mainName);
// Preserve the native link column separately: imported link metadata cannot
// pass through the runtime's copyFrom serializer.
sheet.getRange('L1:R82').copyFrom(sheet.getRange('A1:G82'),'all');
sheet.getRange('S1:T82').copyFrom(sheet.getRange('I1:J82'),'all');
sheet.getRange('B1:H82').copyFrom(sheet.getRange('L1:R82'),'all');
sheet.getRange('J1:K82').copyFrom(sheet.getRange('S1:T82'),'all');
sheet.getRange('L1:T82').clear({applyTo:'all'});
sheet.getRange('A1:A82').clear({applyTo:'all'});
sheet.getRange('I1').values=[['旧链接']];
sheet.getRange('I1').format={fill:'#918A83',font:{name:'宋体',size:11,bold:true,color:'#FFFFFF'},horizontalAlignment:'center',verticalAlignment:'center'};
sheet.getRange('B2:K81').values=data.cady.rows.map(r=>r.values);
for(let i=0;i<10;i++)sheet.getRangeByIndexes(0,i+1,82,1).format.columnWidth=data.cady.styles.widths[i];
sheet.getRange('I2:I81').format={fill:'#D8D3CE',font:{name:'宋体',size:12,color:'#0563C1'},wrapText:true,verticalAlignment:'center'};
await addPictures(sheet,data.cady.rows);
sheet.getRange('A82').values=[['库存合计']];
sheet.getRange('A82').format={fill:'#E8EBE7',font:{bold:true,size:11},verticalAlignment:'center'};
const cadyNotes=cady.worksheets.getItem('整理说明');
const additions=[
 ['商品图片','白底缩略图位于新SKU左侧。多数沿用原参考图，部分图片含细节或多角度展示，不代表新增套内数量。'],
 ['白底整理','抓夹原套装图经内置生图工具去除手和背景，保留原参考颜色。'],
 ['颜色核对','食物铲原图为绿色，而原表SKU及品名为黑色；抓夹原图未能确认粉色。对应行已提示实物复核。'],
 ['套装识别','抓夹图片为原4件套；镊子图片为部分组件参考。实际拆分和组合按原处理说明执行。'],
 ['数据来源','新旧SKU、库存数量、库位及原整理说明沿用用户提供的柔和配色贴标清单。']
];
cadyNotes.getRange(`A10:B${9+additions.length}`).values=additions;
for(let i=0;i<additions.length;i++)cadyNotes.getRange(`A${10+i}:B${10+i}`).copyFrom(cadyNotes.getRange('A2:B2'),'all');
cadyNotes.getRange(`A10:B${9+additions.length}`).values=additions;
cadyNotes.getRange(`A10:B${9+additions.length}`).format.wrapText=true;
cadyNotes.getRange(`A10:B${9+additions.length}`).format.rowHeight=36;

const nov=Workbook.create();
const ns=nov.worksheets.add(mainName);
const count=data.nov5.rows.length;
ns.showGridLines=false;
ns.getRange(`A1:K${count+2}`).format={font:{name:'Arial',size:11,color:'#26323A'},verticalAlignment:'center',wrapText:true};
ns.getRange('B1:K1').values=[data.nov5.header];
ns.getRange(`B2:K${count+1}`).values=data.nov5.rows.map(r=>r.values);
for(let i=0;i<10;i++){
  const col=ns.getRangeByIndexes(0,i+1,count+2,1);
  col.format.columnWidth=data.cady.styles.widths[i];
  const header=ns.getRangeByIndexes(0,i+1,1,1);
  header.format={fill:'#'+data.cady.styles.header[i].slice(-6),font:{name:'Arial',size:11,bold:true,color:'#FFFFFF'},horizontalAlignment:'center',verticalAlignment:'center'};
  ns.getRangeByIndexes(1,i+1,count,1).format.fill='#'+data.cady.styles.body[i].slice(-6);
}
ns.getRange('A1:K1').format.rowHeight=30;
ns.getRange(`B2:C${count+1}`).setNumberFormat('@');
ns.getRange(`D2:D${count+1}`).setNumberFormat('0');
ns.getRange(`K2:K${count+1}`).setNumberFormat('0');
ns.getRange(`D2:D${count+1}`).format.horizontalAlignment='right';
await addPictures(ns,data.nov5.rows);
for(let i=0;i<count;i++){
  const r=data.nov5.rows[i];
  if(!r.values[0]||String(r.values[6]).includes('草稿')){
    ns.getRange(`B${i+2}`).format.fill='#FFF1CB';
    ns.getRange(`H${i+2}`).format.fill='#FFF1CB';
    ns.getRange(`H${i+2}`).format.font.color='#83591F';
  }
}
const total=count+2;
ns.getRange(`A${total}:K${total}`).format={fill:'#E8EBE7',font:{name:'Arial',size:11,bold:true,color:'#26323A'},rowHeight:32,verticalAlignment:'center'};
ns.getRange(`B${total}`).values=[['原清单库存总量']];
ns.getRange(`D${total}`).formulas=[[`=SUM(D2:D${count+1})`]];
ns.getRange(`E${total}`).values=[['共29条原SKU记录']];
ns.getRange(`H${total}`).values=[['按原清单数量汇总，不等于新套装可售数量']];
ns.freezePanes.freezeRows(1);
ns.freezePanes.freezeColumns(3);

const noteSheet=nov.worksheets.add('整理说明');noteSheet.showGridLines=false;
const novNotes=[
 ['项目','内容'],
 ['批次','2026-11-05 2店退货翻新（SP+KCC）'],
 ['用途','按商品图片逐行核对新SKU与对应旧SKU，供退货翻新和贴标核对使用。'],
 ['原SKU记录数',29],
 ['正式模板子体SKU数',24],
 ['草稿SKU数',2],
 ['尚无2店SKU',3],
 ['待处理项','手机挂件、冰袖、蚊香支架尚无正式2店SKU。手链和无纺布收纳袋仅有草稿，暂勿贴标。'],
 ['图片缺口','SP-zhijiache-1 手机挂件原链接进入验证页，无法核实图片，左侧标明“待补实物图”。'],
 ['跨批次重复','冰袖和蚊香支架在Cady表已有1店SKU；本表不把1店SKU自动当作2店SKU。'],
 ['库存口径','原数量、原品名、旧链接及行号按11.05原清单保留；未提供库位和仓库，保持空白。数量未擅自换算为新套装可售数。'],
 ['图片口径','图片优先选对应原款式白底图。手链、收纳袋白底图由内置生图工具按原链接照片整理；图片不能确认的数量或款式不作推定。'],
 ['木柄餐具核对','SP-10-01参考图只展示叉和勺，而新SKU为3P，需核对库存实际包含物后贴标。'],
 ['状态口径','“正式模板已生成”只表示工作台存在当前输出表，不表示已经上传成功。贴标前由运营确认。'],
 ['数据来源','11.05退货翻新SP/KCC原清单、工作台当前输出模板和保存的商品参考图；不含父体SKU。']
];
noteSheet.getRange(`A1:B${novNotes.length}`).values=novNotes;
noteSheet.getRange(`A1:B${novNotes.length}`).format={font:{name:'Arial',size:11,color:'#26323A'},wrapText:true,verticalAlignment:'center',rowHeight:42};
noteSheet.getRange(`A1:A${novNotes.length}`).format.columnWidth=24;
noteSheet.getRange(`B1:B${novNotes.length}`).format.columnWidth=100;
noteSheet.getRange('A1:B1').format={fill:'#7D8FA3',font:{name:'Arial',size:11,bold:true,color:'#FFFFFF'},rowHeight:30};

for(const wb of [cady,nov]){
  wb.recalculate();
  console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},maxChars:800})).ndjson);
}
console.log((await nov.inspect({kind:'table',range:`仓库贴标清单!B${total}:H${total}`,tableMaxRows:1,tableMaxCols:7,maxChars:1500})).ndjson);
await render(cady,mainName,'A1:H8','cady-top');
await render(cady,mainName,'A39:H46','cady-middle');
await render(cady,mainName,'A75:H82','cady-bottom');
await render(cady,'整理说明','A1:B14','cady-notes');
await render(nov,mainName,'A1:H8','nov5-top');
await render(nov,mainName,'A23:H31','nov5-bottom');
await render(nov,'整理说明','A1:B15','nov5-notes');
const files=[['Cady60退货翻新_新旧SKU贴标清单_含白底图V1.xlsx',cady],['2026-11-05退货翻新_新旧SKU对照_含白底图V1.xlsx',nov]];
for(const [name,wb] of files){await(await SpreadsheetFile.exportXlsx(wb)).save(path.join(out,name));console.log('Saved '+name);}
