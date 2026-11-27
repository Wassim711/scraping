import fs from 'node:fs/promises';
import {FileBlob,SpreadsheetFile,Workbook} from '@oai/artifact-tool';
const root='C:/Users/oxtek/Desktop/scraping';
const source=await SpreadsheetFile.importXlsx(await FileBlob.load(`${root}/huijie_products.partial.xlsx`));
if(process.argv.includes('--preview')){
  console.log((await source.inspect({kind:'sheet',include:'id,name',maxChars:1600})).ndjson);
  const image=await source.render({sheetName:'Bluetooth Speakers',range:'A1:G4',scale:1,format:'png'});
  await fs.writeFile(`${root}/debug/huijie_quote/source.png`,new Uint8Array(await image.arrayBuffer()));
} else {
  const rows=JSON.parse(await fs.readFile(`${root}/debug/huijie_quote/cleaned.json`,'utf8'));
  const originalColumns=source.worksheets.getItemAt(0).getUsedRange().values[0];
  const extra=['Quoted Model','Quotation Page','Quotation Date','Quotation Validity','Quoted Power','Quoted Battery','Match Basis','Quotation Notes','Price Source'];
  const columns=[...originalColumns,...extra];
  const wb=Workbook.create();
  const groups=Map.groupBy(rows,r=>r.Category);
  for(const [category,products] of groups){
    const sheet=wb.worksheets.add(category);
    const matrix=[columns,...products.map(r=>columns.map(k=>k==='Quotation Date'?new Date(r[k]+'T00:00:00Z'):r[k]??null))];
    const range=sheet.getRangeByIndexes(0,0,matrix.length,columns.length);
    range.values=matrix;
    range.format.font={name:'Calibri',size:11};
    range.format.verticalAlignment='top';range.format.wrapText=true;
    range.format.columnWidth=24;
    for(const key of ['Name fr','Data Notes','Product Link','Match Basis','Quotation Notes','Price Source']){
      sheet.getRangeByIndexes(0,columns.indexOf(key),matrix.length,1).format.columnWidth=55;
    }
    for(const key of ['Caractéristiques','Image URLs']){
      sheet.getRangeByIndexes(0,columns.indexOf(key),matrix.length,1).format.columnWidth=90;
    }
    const header=sheet.getRangeByIndexes(0,0,1,columns.length);
    header.format={fill:'#243B53',font:{name:'Calibri',size:11,bold:true,color:'#FFFFFF'},wrapText:true,verticalAlignment:'center',rowHeight:32};
    for(let n=0;n<products.length;n++){
      const r=products[n];
      const height=Math.min(400,Math.max(72,(Math.floor(r['Caractéristiques'].length/115)+1)*14));
      sheet.getRangeByIndexes(n+1,0,1,columns.length).format.rowHeight=height;
      if(r['Match Basis'].includes('PRO AURACAST')){
        sheet.getCell(n+1,columns.indexOf('Price Status')).format.fill='#FFF2CC';
        sheet.getCell(n+1,columns.indexOf('Quoted Model')).format.fill='#FFF2CC';
        sheet.getCell(n+1,columns.indexOf('Quotation Notes')).format.fill='#FFF2CC';
      }
    }
    sheet.getRangeByIndexes(1,3,products.length,2).setNumberFormat('#,##0.00');
    sheet.getRangeByIndexes(1,columns.indexOf('Quotation Date'),products.length,1).setNumberFormat('yyyy-mm-dd');
    sheet.freezePanes.freezeRows(1);
    // Retain source filter behavior, with the new pricing provenance included.
    const table=sheet.tables.add(`A1:X${matrix.length}`,true,`Huijie${category.replace(/[^a-z]/gi,'')}Priced`);
    table.showFilterButton=true;
    sheet.showGridLines=false;
  }
  wb.recalculate();
  for(const [category,products] of groups){
    console.log((await wb.inspect({kind:'table',range:`'${category}'!A1:G3`,include:'values',tableMaxRows:3,tableMaxCols:7,maxChars:900})).ndjson);
    for(const [suffix,range] of [['prices','A1:G4'],['provenance','P1:X3']]){
      const preview=await wb.render({sheetName:category,range,scale:1,format:'png'});
      await fs.writeFile(`${root}/debug/huijie_quote/${category.replaceAll(' ','_')}_${suffix}.png`,new Uint8Array(await preview.arrayBuffer()));
    }
  }
  console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},maxChars:600})).ndjson);
  await fs.mkdir(`${root}/outputs/huijie`,{recursive:true});
  const output=await SpreadsheetFile.exportXlsx(wb);
  await output.save(`${root}/outputs/huijie/huijie_products_priced_cleaned.xlsx`);
}
