import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';

const source='C:/Users/oxtek/Downloads/xiaomi_product_longdesc.xlsx';
const destination='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/xiaomi_product_longdesc_corrected.xlsx';
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(source));
const sheet=workbook.worksheets.getItem('Feuille 1');
const familyImages={
  a7:[
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7/Redmi-A7-2-ezgif-com-resize.jpg?1794305620273','Redmi A7 de face et de dos, avec son écran et deux finitions pastel'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7/Redmi-A7-3-ezgif-com-resize.jpg?1794305819625','Puce UNISOC T7250 du Redmi A7'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7/RedmiA7-ezgif-com-resize.jpg?1794305827416','Écran et module photo arrière du Redmi A7 avec les chiffres des tests de qualité']
  ],
  a7pro:[
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7%20pro/A7pro-1-ezgif-com-resize.jpg?1794306444216','Dos des Redmi A7 Pro noir et orange avec leur module photo vertical'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7%20pro/A7pro-2-ezgif-com-resize.jpg?1794306461992','Écran du Redmi A7 Pro en mode paysage affichant une fleur'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20A7%20pro/A7pro-3-ezgif-com-resize.jpg?1794306470351','Gros plan sur le double appareil photo arrière du Redmi A7 Pro noir']
  ],
  note17:[
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20note%2017/Redminote17-2-ezgif-com-resize.jpg?1794307513607','Vue de dos du Redmi Note 17 violet et de son bloc photo'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20note%2017/Redminote17-3-ezgif-com-resize.jpg?1794307525487','Face avant du Redmi Note 17 illustrant la protection de son écran'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%20note%2017/Redminote17-ezgif-com-resize.jpg?1794307536615','Redmi Note 17 bleu clair au contact d’une vague, vu de dos']
  ],
  redmi17:[
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%2017/Redmi17-1-ezgif-com-resize.jpg?1794307596919','Quatre finitions du Redmi 17 présentées côte à côte'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%2017/RedmiA17-2-ezgif-com-resize.jpg?1794307610527','Illustration de la protection en verre de l’écran du Redmi 17'],
    ['https://www.technopro-online.com/img/cms/img-contenu/smartphone/xiaomi/Redmi%2017/RedmiA17-3-ezgif-com-resize.jpg?1794307618534','Module photo arrière du Redmi 17 avec son capteur principal']
  ]
};
const rows=sheet.getRange('A2:P32').values;
for(let i=0;i<rows.length;i++){
  const row=rows[i], ref=row[0], html=row[15];
  let family;
  if(/^A7PRO-/i.test(ref))family='a7pro';
  else if(/^A7-/i.test(ref))family='a7';
  else if(/^REDMI-N17-/i.test(ref))family='note17';
  else if(/^REDMI17-/i.test(ref))family='redmi17';
  else throw new Error('Unknown product '+ref);
  if(!row[12] || !row[13] || !row[14] || typeof html!=='string')throw new Error('Missing source description for '+ref);
  const headings=Array.from(html.matchAll(/<h2\b/gi),m=>m.index);
  if(headings.length<4)throw new Error('Insufficient sections for '+ref);
  let updated=html;
  for(let j=2;j>=0;j--){
    const [url,alt]=familyImages[family][j];
    if(html.includes(url))throw new Error('Image already present in '+ref);
    const addition='<div style="text-align: center;">\n<img src="'+url+'" alt="'+alt+'" style="max-width:100%;height:auto;">\n</div>\n\n';
    const at=headings[j+1];
    updated=updated.slice(0,at)+addition+updated.slice(at);
  }
  const n=i+2;
  sheet.getRange('N'+n+':O'+n).values=[[null,null]];
  sheet.getRange('P'+n).values=[[updated]];
}
workbook.recalculate();
const preview=await workbook.render({sheetName:'Feuille 1',range:'M1:P4',scale:1});
await fs.writeFile('.xlsx-repair-work/xiaomi-attached-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(workbook)).save(destination);
console.log('Updated',rows.length,'product descriptions.');
