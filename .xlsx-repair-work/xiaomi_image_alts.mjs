import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const dir='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(dir+'xiaomi_SEO_spacenet_images.xlsx'));
const sheet=wb.worksheets.getItem('smartphones xioami');
const rows=sheet.getRange('A2:W32').values;
for(let i=0;i<rows.length;i++){
  const name=String(rows[i][2]||'').trim();
  const urls=String(rows[i][21]||'').split(/\s*\|\s*/).filter(Boolean);
  if(!name||!urls.length)throw Error(`Missing name or images on row ${i+2}`);
  const legends=urls.map((_,j)=>j===0?`${name} - vue principale`:`${name} - vue du produit ${j+1}`).join(' | ');
  sheet.getRange(`W${i+2}`).values=[[legends]];
}
wb.recalculate();
const preview=await wb.render({sheetName:'smartphones xioami',range:'U1:W5',scale:1});
await fs.writeFile('.xlsx-repair-work/xiaomi-alts-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save(dir+'xiaomi_SEO_spacenet_images_alts.xlsx');
console.log(`Updated ${rows.length} products`);
