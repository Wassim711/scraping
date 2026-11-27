import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
const input = await SpreadsheetFile.importXlsx(await FileBlob.load('C:/Users/oxtek/Downloads/xiaomi_smartphones_SEO_titles_courts.xlsx'));
const source = await SpreadsheetFile.importXlsx(await FileBlob.load('spacenet_xiaomi_smartphones.xlsx'));
const sheet = input.worksheets.getItem('smartphones xioami');
const target = sheet.getRange('A2:AE32').values;
const products = source.worksheets.getItem('Smartphones Xiaomi').getRange('A2:D73').values;
function key(name) {
  const s=String(name||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
  const model=s.match(/redmi\s+(note\s+)?(a7|17)(\s+pro)?\b/);
  const capacity=[...s.matchAll(/\b(\d+)\s*go\b/g)].map(m=>Number(m[1])).sort((a,b)=>a-b);
  const color = /noir|black/.test(s)?'black':/violet|purple/.test(s)?'purple':/bleu|blue|sky teal|sky steal/.test(s)?'blue':/vert|green/.test(s)?'green':/orange/.test(s)?'orange':'';
  if(!model || capacity.length!==2 || !color)return '';
  return [model[1]?'note':'',model[2],model[3]?'pro':'',s.includes('5g')?'5g':'4g',...capacity,color].join('|');
}
let matched=0; const missing=[];
for(let i=0;i<target.length;i++) {
  const name=target[i][2], k=key(name);
  const matches=products.filter(r=>k && key(r[1])===k);
  if(matches.length>1)throw Error('Ambiguous product: '+name);
  if(!matches.length){missing.push(name);continue;}
  const [,sourceName,cover,images]=matches[0];
  if(!cover||!images)throw Error('Missing source images: '+sourceName);
  sheet.getRange(`U${i+2}:V${i+2}`).values=[[cover,images]];
  console.log(`${name} <-- ${sourceName}`); matched++;
}
console.log('Matched:',matched,'Unmatched:',JSON.stringify(missing));
input.recalculate();
const preview=await input.render({sheetName:'smartphones xioami',range:'T1:W5',scale:1});
await fs.writeFile('.xlsx-repair-work/xiaomi-spacenet-match-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(input)).save('outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/xiaomi_SEO_spacenet_images.xlsx');
