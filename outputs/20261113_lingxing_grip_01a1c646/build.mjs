import fs from 'node:fs/promises';
import path from 'node:path';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const root = '/Users/cc/Documents/GitHub/shangpin_system';
const outputDir = path.join(root, 'outputs/20261113_lingxing_grip_01a1c646');
const source = path.join(root, 'outputs/20261110_lingxing_grip/球拍握把胶带2店领星产品管理上传表V1.xlsx');
const output = path.join(outputDir, '羽毛球胶带2店领星产品管理表V1.xlsx');
const wb = await SpreadsheetFile.importXlsx(await FileBlob.load(source));
const sheet = wb.worksheets.getItem('产品');
const expectedSkus = ['CA-Grip-Black-1', 'CA-Grip-White-1', 'CA-Grip-B4', 'CA-Grip-W4'];
const sourceValues = sheet.getRange('A1:I5').values;
if (JSON.stringify(sourceValues.slice(1).map(row => row[1])) !== JSON.stringify(expectedSkus)) {
  throw new Error('Source child SKUs do not match the current Store 2 listing.');
}

if (process.argv.includes('--preview')) {
  const preview = await wb.render({ sheetName: '产品', range: 'A1:I5', scale: 1.5, format: 'png' });
  await fs.writeFile(path.join(outputDir, 'source-preview.png'), new Uint8Array(await preview.arrayBuffer()));
  console.log((await wb.inspect({ kind: 'table', range: '产品!A1:I5', tableMaxRows: 5, tableMaxCols: 9, maxChars: 4500 })).ndjson);
  process.exit(0);
}

// Preserve the established Lingxing import schema and procurement fields.
sheet.getRange('A1:I5').values = sourceValues;
wb.recalculate();
console.log((await wb.inspect({ kind: 'table', range: '产品!A1:I5', include: 'values,formulas', tableMaxRows: 5, tableMaxCols: 9, maxChars: 4500 })).ndjson);
console.log((await wb.inspect({ kind: 'match', searchTerm: '#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!', options: { useRegex: true, maxResults: 20 }, maxChars: 1000 })).ndjson);
const preview = await wb.render({ sheetName: '产品', range: 'A1:I5', scale: 1.5, format: 'png' });
await fs.writeFile(path.join(outputDir, 'final-preview.png'), new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save(output);
console.log(JSON.stringify({ output, childCount: expectedSkus.length, skus: expectedSkus }));
