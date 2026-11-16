import fs from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {FileBlob, SpreadsheetFile, Workbook} from '@oai/artifact-tool';

const dir=path.dirname(new URL(import.meta.url).pathname);
const config=JSON.parse(await fs.readFile(path.join(dir,'master_append_config.json'),'utf8'));
if(!config.shop || /\.\.\.|…/.test(config.shop))throw Error('完整商家名未确认，禁止写表。');
const sourceBytes=await fs.readFile(config.source);
const hash=crypto.createHash('sha256').update(sourceBytes).digest('hex');
if(hash!==config.expected_sha256)throw Error('桌面总表已变化，需要重新核对基准后更新 expected_sha256。');
if(config.products.length!==2)throw Error('Expected exactly two new products.');
const scratch=Workbook.create();
const sheet=scratch.worksheets.add('cady圣诞');
sheet.showGridLines=false;
sheet.getRange('A1:A33').format.columnWidthPx=184;
sheet.getRange('B1:B33').format.columnWidthPx=176;
sheet.getRange('C1:C33').format.columnWidthPx=164;
sheet.getRange('D1:D33').format.columnWidthPx=227;
sheet.getRange('A32:D33').format={font:{name:'Arial',size:11},horizontalAlignment:'center',verticalAlignment:'center',wrapText:true,rowHeight:99};
sheet.getRange('A32:D33').values=config.products.map((p,i)=>[i===0?config.shop:null,null,p.sku,p.note]);
sheet.mergeCells('A32:A33');
for(const [i,product] of config.products.entries()){
  const bytes=await fs.readFile(path.resolve(dir,product.image));
  const ext=path.extname(product.image).toLowerCase();
  const mime=ext==='.jpg'||ext==='.jpeg'?'image/jpeg':ext==='.webp'?'image/webp':'image/png';
  sheet.images.add({dataUrl:`data:${mime};base64,`+bytes.toString('base64'),anchor:{from:{row:31+i,col:1,rowOffsetPx:8,colOffsetPx:30},extent:{widthPx:116,heightPx:116}}});
}
scratch.recalculate();
const check=await scratch.inspect({kind:'table',range:'cady圣诞!A32:D33',include:'values',tableMaxRows:2,tableMaxCols:4,maxChars:800});
console.log(check.ndjson);
await(await SpreadsheetFile.exportXlsx(scratch)).save(path.join(dir,'master_append_artifact.xlsx'));
execFileSync('/Users/cc/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',[path.join(dir,'graft_master_append.py')],{stdio:'inherit'});

// Read-only rendering of the final native package; no XLSX export after import.
const final=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(dir,'圣诞总表.xlsx')));
const tab=final.worksheets.getItem('cady圣诞');
for(const [letter,px] of [['A',184],['B',176],['C',164],['D',227]])tab.getRange(`${letter}1:${letter}33`).format.columnWidthPx=px;
const preview=await final.render({sheetName:'cady圣诞',range:'A28:D33',scale:1,format:'png'});
await fs.writeFile(path.join(dir,'preview-master-new-rows.png'),new Uint8Array(await preview.arrayBuffer()));
console.log('Workspace master and read-only native-width preview ready. Desktop source unchanged.');
