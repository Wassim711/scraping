import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile, Workbook} from '@oai/artifact-tool';
const root='C:/Users/oxtek/Desktop/scraping';
if(process.argv.includes('--preview-source')) {
  const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(`${root}/chuwi_products.xlsx`));
  console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:1000})).ndjson);
  const png=await wb.render({sheetName:'Chuwi',range:'A1:D4',scale:1,format:'png'});
  await fs.writeFile(`${root}/debug/chuwi_artifact/source.png`,new Uint8Array(await png.arrayBuffer()));
} else {
  const rows=JSON.parse(await fs.readFile(`${root}/debug/chuwi_enriched.json`,'utf8'));
  const columns=JSON.parse(await fs.readFile(`${root}/debug/chuwi_columns.json`,'utf8'));
  const wb=Workbook.create();
  const order=['Laptops','Tablets','Mini PCs','All-in-One PCs','Mice','Keyboards','Laptop Bags','Power Adapters'];
  const groups=new Map([...Map.groupBy(rows,r=>r['Product Category'])].sort((a,b)=>order.indexOf(a[0])-order.indexOf(b[0])));
  for(const [category,products] of groups) {
    const sheet=wb.worksheets.add(category);
    const matrix=[columns,...products.map(p=>columns.map(k=>p[k]??null))];
    sheet.getRangeByIndexes(0,0,matrix.length,columns.length).values=matrix;
    const all=sheet.getRangeByIndexes(0,0,matrix.length,columns.length);
    all.format.font={name:'Arial',size:10};
    all.format.verticalAlignment='top';
    all.format.columnWidth=22;
    all.format.rowHeight=24;
    const header=sheet.getRangeByIndexes(0,0,1,columns.length);
    header.format={fill:'#243B53',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'},wrapText:true,rowHeight:38};
    sheet.getRangeByIndexes(1,1,products.length,1).format.columnWidth=68;
    sheet.getRangeByIndexes(1,1,products.length,1).format.wrapText=true;
    for(const key of ['Meta Title fr','Meta Description fr','Description','Caractéristiques','Image URLs','Product Link','Catégorie','Specification Notes']) {
      const i=columns.indexOf(key);
      sheet.getRangeByIndexes(0,i,matrix.length,1).format.columnWidth=key==='Caractéristiques'?130:key==='Description'?160:65;
      sheet.getRangeByIndexes(1,i,products.length,1).format.wrapText=true;
    }
    for(let n=0;n<products.length;n++) {
      const spec=products[n]['Caractéristiques']||'';
      const description=products[n]['Description']||'';
      const name=products[n]['Name fr']||'';
      const lines=Math.max(Math.ceil(spec.length/145),Math.ceil(description.length/180),Math.ceil(name.length/85),2);
      sheet.getRangeByIndexes(n+1,0,1,columns.length).format.rowHeight=Math.min(400,Math.max(42,lines*13));
    }
    sheet.getRangeByIndexes(1,5,products.length,2).setNumberFormat('#,##0.00');
    sheet.getRangeByIndexes(0,0,matrix.length,1).setNumberFormat('@');
    const table=sheet.tables.add(`A1:${String.fromCharCode(64+columns.length)}${matrix.length}`,true,`Chuwi${category.replace(/[^a-z]/gi,'')}Table`);
    table.showFilterButton=true;
    sheet.freezePanes.freezeRows(1);
    sheet.showGridLines=false;
  }
  wb.recalculate();
  const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:50},maxChars:1000});
  console.log(errors.ndjson);
  const specsPreview=await wb.render({sheetName:'Tablets',range:'K1:K2',scale:1,format:'png'});
  await fs.writeFile(`${root}/debug/chuwi_artifact/specifications.png`,new Uint8Array(await specsPreview.arrayBuffer()));
  console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:1800})).ndjson);
  for(const [category,products] of groups) {
    console.log((await wb.inspect({kind:'table',range:`'${category}'!A1:B3`,include:'values',maxChars:650,tableMaxRows:3,tableMaxCols:2})).ndjson);
    const png=await wb.render({sheetName:category,range:`A1:B${Math.min(products.length+1,4)}`,scale:1,format:'png'});
    await fs.writeFile(`${root}/debug/chuwi_artifact/${category.replace(/ /g,'_')}.png`,new Uint8Array(await png.arrayBuffer()));
  }
  await fs.mkdir(`${root}/outputs/chuwi`,{recursive:true});
  const xlsx=await SpreadsheetFile.exportXlsx(wb);
  await xlsx.save(`${root}/outputs/chuwi/chuwi_products_corrected.xlsx`);
}
