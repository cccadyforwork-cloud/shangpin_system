import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const base='/Users/cc/Library/Containers/com.tencent.xinWeChat/Data/Documents/xwechat_files/wxid_w8kup0qd3ph512_efbd/temp/drag/';
const out='/Users/cc/Documents/GitHub/shangpin_system/outputs/20261116_christmas_purchase_sheet/imports/';
await fs.mkdir(out,{recursive:true});
for(const item of [
  {name:'11.13商品图片名称SKU对照表_追加11.9商品.xlsx',sheet:'图片名称SKU',range:'A1:D8',label:'图图'},
  {name:'11.13二店铺货对货单.xlsx',sheet:'对货单',range:'A1:C8',label:'凯旋'},
]){
  const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(base+item.name));
  const inspection=await wb.inspect({kind:'table',range:`${item.sheet}!${item.range}`,include:'values,formulas',tableMaxRows:2,tableMaxCols:4,maxChars:1200});
  console.log(item.label,inspection.ndjson);
  const preview=await wb.render({sheetName:item.sheet,range:item.range,scale:1,format:'png'});
  const target=out+`before-${item.label}.png`;
  await fs.writeFile(target,new Uint8Array(await preview.arrayBuffer()));
  console.log('Rendered',target);
}
