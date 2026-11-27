import fs from 'node:fs/promises';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const root='C:/Users/oxtek/Desktop/scraping';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(`${root}/outputs/chuwi/chuwi_products_corrected.xlsx`));
if(process.argv.includes('--preview')){
  console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:1800})).ndjson);
  const image=await wb.render({sheetName:'Laptops',range:'C1:D3',scale:1,format:'png'});
  await fs.writeFile(`${root}/debug/chuwi_artifact/seo_before.png`,new Uint8Array(await image.arrayBuffer()));
  const rows=[];
  for(let i=0;i<8;i++){
    const sheet=wb.worksheets.getItemAt(i);
    const values=sheet.getUsedRange().values;
    const headers=values[0];
    for(const row of values.slice(1))if(row[0])rows.push(Object.fromEntries(headers.map((key,j)=>[key,row[j]])));
  }
  await fs.writeFile(`${root}/debug/chuwi_seo_input.json`,JSON.stringify(rows,null,2));
} else {
  const content=JSON.parse(await fs.readFile(`${root}/debug/chuwi_seo_content.json`,'utf8'));
  let count=0;
  for(let i=0;i<8;i++){
    const sheet=wb.worksheets.getItemAt(i);
    const values=sheet.getUsedRange().values;
    const headers=values[0];
    for(let j=1;j<values.length;j++){
      const id=values[j][0];if(!id)continue;
      if(!content[id])throw new Error(`Missing content: ${id}`);
      for(const column of ['Meta Title fr','Meta Description fr','Description']){
        const index=headers.indexOf(column);
        sheet.getCell(j,index).values=[[content[id][column]]];
      }
      const lines=content[id]['Description'].split('\n').reduce((n,line)=>n+Math.max(1,Math.ceil(line.length/180)),0);
      const rowRange=sheet.getRangeByIndexes(j,0,1,headers.length);
      const previousHeight=Number(rowRange.format.rowHeight)||0;
      rowRange.format.rowHeight=Math.max(previousHeight,lines*13+10);
      count++;
    }
  }
  if(count!==55)throw new Error(`Unexpected product count: ${count}`);
  wb.recalculate();
  for(let i=0;i<8;i++){
    const sheet=wb.worksheets.getItemAt(i);
    console.log((await wb.inspect({kind:'table',range:`'${sheet.name}'!C1:D2`,include:'values',maxChars:600,tableMaxRows:2,tableMaxCols:2})).ndjson);
    for(const [label,range] of [['meta','C1:D2'],['description','P1:P2']]){
      const png=await wb.render({sheetName:sheet.name,range,scale:1,format:'png'});
      await fs.writeFile(`${root}/debug/chuwi_artifact/seo_${i}_${label}.png`,new Uint8Array(await png.arrayBuffer()));
    }
  }
  const errorCheck=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},maxChars:500});
  console.log(errorCheck.ndjson);
  const result=await SpreadsheetFile.exportXlsx(wb);
  await result.save(`${root}/outputs/chuwi/chuwi_products_seo.xlsx`);
}
