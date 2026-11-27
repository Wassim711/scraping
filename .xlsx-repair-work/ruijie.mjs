import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const input='Switch_Ruijie.partial.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(input));
const ws=wb.worksheets.getItem('Switchs Ruijie');
const specs=JSON.parse(await fs.readFile(new URL('./ruijie-data.json',import.meta.url),'utf8'));
const records=ws.getRange('A2:L33').values;
ws.getRange('M1').values=[['Fix Status']];
ws.getRange('M:M').format.columnWidth=15;
let count=0;
for(const [idx,row] of records.entries()){
  const sku=row[0], orig=row[10], data=specs[sku];
  if(!data)continue;
  if(orig!=='Marque:RUIJIE')throw new Error('Unexpected original specs for '+sku);
  const n=idx+2;
  const additions=Object.entries(data).map(([key,value])=>key+':'+value);
  ws.getRange('K'+n).values=[[[orig,...additions].join(' | ')]];
  ws.getRange('M'+n).values=[['Fixed']];
  ws.getRange('A'+n+':M'+n).format.fill='#FFF2B3';
  count++;
}
if(count!==16)throw new Error('Unexpected repair count '+count);
wb.recalculate();
const img=await wb.render({sheetName:'Switchs Ruijie',range:'M1:M7',scale:1.6});
await fs.writeFile('.xlsx-repair-work/switch-status.png',new Uint8Array(await img.arrayBuffer()));
const file=await SpreadsheetFile.exportXlsx(wb);
await file.save('outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/Switch_Ruijie_corrected.xlsx');
