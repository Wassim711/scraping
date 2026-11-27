import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const book=await SpreadsheetFile.importXlsx(await FileBlob.load('mytek_xiaomi_smartphones.partial.xlsx'));
const sheet=book.worksheets.getItem('Xiaomi smartphones');
const extras=JSON.parse(await fs.readFile(new URL('./sku-details.json',import.meta.url),'utf8'));
// Xiaomi Global specifications, one hardware profile per model and radio variant.
const models={
 'REDMI-A7':['Redmi A7','UNISOC T7250','Android 15 (Go Edition)','6,88','LCD','1640 × 720','13','8',5200],
 'REDMI-A7PRO':['Redmi A7 Pro','UNISOC T7250','Xiaomi HyperOS 3','6,9','LCD','1600 × 720','13','8',6000],
 'REDMI-15C':['Redmi 15C','MediaTek Helio G81-Ultra','Xiaomi HyperOS 2','6,9','LCD','1600 × 720','50','8',6000],
 'REDMI-15C-5G':['Redmi 15C 5G','MediaTek Dimensity 6300','Xiaomi HyperOS 2','6,9','LCD','1600 × 720','50','8',6000],
 'REDMI17':['Redmi 17','MediaTek Helio G91-Ultra','Xiaomi HyperOS 3','6,9','LCD','1600 × 720','50','8',7500],
 'REDMI17-5G':['Redmi 17 5G','Qualcomm Snapdragon 4 Gen 5','Xiaomi HyperOS 3','6,9','LCD','1600 × 720','50','8',7500],
 'REDMI-N15':['Redmi Note 15','MediaTek Helio G100-Ultra','Xiaomi HyperOS 2','6,77','AMOLED','2392 × 1080','108 + 2','20',6000],
 'REDMI-N14-5G':['Redmi Note 14 5G','MediaTek Dimensity 7025-Ultra','Xiaomi HyperOS','6,67','AMOLED','2400 × 1080','108 + 8 + 2','20',5110],
 'REDMI-N17':['Redmi Note 17','Qualcomm Snapdragon 6s 4G Gen 2','Xiaomi HyperOS 3','6,99','AMOLED','2396 × 1080','50','16',7700],
 'REDMI-N17-5G':['Redmi Note 17 5G','Qualcomm Snapdragon 4 Gen 4','Xiaomi HyperOS 3','6,99','AMOLED','2396 × 1080','50','16',7700]
};
const rows=sheet.getRange('A2:L49').values;
sheet.getRange('M1').values=[['Fix Status']];
sheet.getRange('M:M').format.columnWidth=15;
let count=0;
for(const [index,row] of rows.entries()){
 const [sku,name]=row;
 const [,family,ram,storage]=sku.match(/^(.+)-(\d+)\/(\d+)-[^/]+$/);
 const [model,cpu,os,size,panel,res,back,front,battery]=models[family];
 const color=name.split(/\s+-\s*/).at(-1).trim();
 if(color===name.trim())throw Error('Missing SKU color '+sku);
 const fields={'Modèle Smartphone':model,"Système d'exploitation":os,'Processeur':cpu,'Mémoire':ram+' Go','Stockage':storage+' Go',"Taille de l'écran":size+' pouces','Ecran':panel,"Résolution d'écrans":res+' pixels','Résolution appareil photo':back+' MP','Appareil Photo Frontale':front+' MP','Réseaux Mobiles':family.endsWith('-5G')?'5G':'4G','Capacité de la Batterie':battery+' mAh','Couleur':color};
 const orig=row[10];
 const available=Object.fromEntries(orig.split(' | ').map(x=>[x.split(':')[0],x.slice(x.indexOf(':')+1).trim()]));
 // Preserve the existing warranty entry under Écran and supply the missing panel type.
 if(available['Écran'] && !/remplacement/i.test(available['Écran']))available.Ecran=available['Écran'];
 if(orig==='Marque:XIAOMI')Object.assign(fields,extras[sku],{'Référence':sku});
 const additions=Object.entries(fields).filter(([k])=>!available[k]);
 if(!additions.length)continue;
 const n=index+2;
 sheet.getRange('K'+n).values=[[orig+' | '+additions.map(([k,v])=>k+':'+v).join(' | ')]];
 sheet.getRange('M'+n).values=[['Fixed']];
 sheet.getRange('A'+n+':M'+n).format.fill='#FFF2B3';
 count++;
}
book.recalculate();
console.log('Rows fixed:',count);
const preview=await book.render({sheetName:'Xiaomi smartphones',range:'L1:M7',scale:1.5});
await fs.writeFile('.xlsx-repair-work/preview.png',new Uint8Array(await preview.arrayBuffer()));
const exported=await SpreadsheetFile.exportXlsx(book);
await exported.save('outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/mytek_xiaomi_smartphones_corrected.xlsx');
