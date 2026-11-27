import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
const src = await SpreadsheetFile.importXlsx(await FileBlob.load('C:/Users/oxtek/Downloads/spacenet_cameras.xlsx'));
const wb = await SpreadsheetFile.importXlsx(await FileBlob.load('C:/Users/oxtek/Downloads/mytek cameras.xlsx'));
const space = src.worksheets.getItem('Caméras de surveillance').getRange('A2:D150').values;
const ws = wb.worksheets.getItem('Feuille 1');
const mytek = ws.getRange('A2:AE22').values;
const nameModels = ['JT-8169PW', 'JT-8183HJD', 'JT-8183HJS', 'JT-8173QP'];
let matches = 0;
for (let i=0; i<mytek.length; i++) {
  const myName = String(mytek[i][2] || '').toUpperCase();
  const model = nameModels.find(m => myName.includes(m));
  if (!model) continue;
  const found = space.filter(r => String(r[1] || '').toUpperCase().includes(model));
  if (found.length > 1) throw new Error('Ambiguous name: '+model);
  if (!found.length) continue;
  const [, name, cover, images] = found[0];
  if (!cover || !images) throw new Error('Missing source images for '+model);
  ws.getRange(`U${i+2}:V${i+2}`).values = [[cover, images]];
  console.log(model, '<-', name);
  matches++;
}
if (matches !== 4) throw new Error('Unexpected match count: '+matches);
wb.recalculate();
const preview = await wb.render({sheetName:'Feuille 1',range:'T1:W5',scale:1});
await fs.writeFile('.xlsx-repair-work/camera-match-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save('outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/mytek_cameras_matched_by_name.xlsx');
