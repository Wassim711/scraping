import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';

const source='C:/Users/oxtek/Downloads/smartphone_xiaomi (1).xlsx';
const output='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/smartphone_xiaomi_price_free.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(source));
const sheet=wb.worksheets.getItem('Feuille 1');
const rows=sheet.getRange('A2:W32').values;
const views=['vue principale technique','écran et performances','connectique et appareil photo','design et finition','détails du produit','vue supplémentaire'];
const removeOnce=(value,pattern,replace,label,ref)=>{
  const matches=[...value.matchAll(pattern)];
  if(matches.length!==1)throw new Error(label+' expected once for '+ref+', found '+matches.length);
  return value.replace(pattern,replace);
};

for(let i=0;i<rows.length;i++){
  const row=rows[i], ref=row[1], name=row[2], n=i+2;
  if(!ref||!name)throw new Error('Missing product identity at row '+n);
  const model=(name.match(/Redmi\s+(?:Note\s+)?(?:A7\s+Pro|A7|17)(?:\s+5G|\s+4G)?/i)||[])[0];
  if(!model)throw new Error('Unknown model '+ref);
  const imageUrls=row[21].split(/\s*\|\s*/).filter(Boolean);
  if(imageUrls.length<1||imageUrls.length>views.length)throw new Error('Unexpected image count '+ref);

  const keywords=row[0].split(', ').filter(x=>!/(?:\bprix\b|\btarif\b|\b\d[\d ,.]*\s*(?:DT|TND)\b)/i.test(x)).join(', ');
  let short=removeOnce(row[4],/<br>\s*Consultez le <strong[^>]*>prix[^<]*<\/strong>[^<]*<\/p>/gi,'</p>','short price',ref);
  let long=row[5];
  long=removeOnce(long,/<h2[^>]*>\s*[^<]*prix en Tunisie\s*<\/h2>\s*<p>[\s\S]*?<\/p>\s*/gi,'','price section opening',ref);
  long=removeOnce(long,/<p>\s*<strong>Prix\s*:<\/strong>\s*[^<]*<\/p>\s*/gi,'','price summary',ref);
  long=removeOnce(long,/<h3[^>]*>\s*Quel est le prix[^<]*<\/h3>\s*<p>[\s\S]*?<\/p>\s*/gi,'','price FAQ',ref);
  long=removeOnce(long,/le prix actuel,\s*/gi,'','price check',ref);
  let title=removeOnce(row[6],/\s*\|\s*Prix Tunisie$/gi,'','SEO title price',ref);
  let meta=removeOnce(row[7],/\s*Prix\s+[\d ,.]+\s*DT en Tunisie\./gi,'','SEO description price',ref);
  for(const [label,value] of [['keywords',keywords],['short',short],['long',long],['title',title],['meta',meta]])
    if(/\b(?:prix|tarif)\b|\b\d[\d ,.]*\s*(?:DT|TND)\b/i.test(value))throw new Error('Price mention remains in '+label+' for '+ref);

  const legends=imageUrls.map((url,j)=>model+' '+views[j]).join(' | ');
  sheet.getRange('A'+n).values=[[keywords]];
  sheet.getRange('E'+n+':H'+n).values=[[short,long,title,meta]];
  sheet.getRange('W'+n).values=[[legends]];
}
wb.recalculate();
const preview=await wb.render({sheetName:'Feuille 1',range:'U1:W5',scale:1});
await fs.writeFile('.xlsx-repair-work/xiaomi-legend-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save(output);
console.log('Updated',rows.length,'products.');
