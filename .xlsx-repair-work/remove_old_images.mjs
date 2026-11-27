import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';

const source='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/xiaomi_product_longdesc_corrected.xlsx';
const output='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/xiaomi_product_longdesc_images_only.xlsx';
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(source));
const sheet=workbook.worksheets.getItem('Feuille 1');
const rows=sheet.getRange('P2:P32').values;
const oldImageBlock=/\n?<div style="text-align: center;">\s*<img\s+src="https:\/\/(?:www|mk-media)\.mytek\.tn\/[^"]+"[\s\S]*?<\/div>\n?/gi;

for(let i=0;i<rows.length;i++){
  const html=rows[i][0];
  const oldCount=(html.match(/<img\s+src="https:\/\/(?:www|mk-media)\.mytek\.tn\//gi)||[]).length;
  const newCount=(html.match(/<img\s+src="https:\/\/www\.technopro-online\.com\//gi)||[]).length;
  if(oldCount!==3 || newCount!==3)throw new Error('Unexpected image count on row '+(i+2));
  const cleaned=html.replace(oldImageBlock,'\n');
  if((cleaned.match(/<img\b/gi)||[]).length!==3 || /<img\s+src="https:\/\/(?:www|mk-media)\.mytek\.tn\//i.test(cleaned))
    throw new Error('Old image remains on row '+(i+2));
  sheet.getRange('P'+(i+2)).values=[[cleaned]];
}
workbook.recalculate();
const preview=await workbook.render({sheetName:'Feuille 1',range:'M1:P4',scale:1});
await fs.writeFile('.xlsx-repair-work/xiaomi-images-only-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(workbook)).save(output);
console.log('Removed original image blocks from 31 descriptions.');
