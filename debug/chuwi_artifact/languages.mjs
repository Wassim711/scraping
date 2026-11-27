import fs from 'node:fs/promises';
import {FileBlob,SpreadsheetFile,Workbook} from '@oai/artifact-tool';
const root='C:/Users/oxtek/Desktop/scraping';
const sourcePath=`${root}/chuwi_products_seo.xlsx`;
const dir=`${root}/outputs/chuwi/languages`;
const pack=JSON.parse(await fs.readFile(`${root}/debug/chuwi_language_packs.json`,'utf8'));
const labels=(name,lang)=>({
  'Name fr':`Name ${lang}`,
  'Meta Title fr':`Meta Title ${lang}`,
  'Meta Description fr':`Meta Description ${lang}`,
  'Description':`Description ${lang}`,
  'Caractéristiques':`Specifications ${lang}`,
  'Catégorie':`Category Path ${lang}`,
  'Product Category':`Category ${lang}`,
  'Specification Notes':`Specification Notes ${lang}`,
  'prix reduit':'Reduced Price',
  'URL SIMPLIFIÉE':'URL Slug',
  'IMAGE DE COUVERTURE URL':'Cover Image URL',
}[name]??name);
if(process.argv.includes('--preview')){
  const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(sourcePath));
  console.log(wb.help('*',{search:'rename|Worksheet.*name',include:'index,examples',maxChars:2200}).ndjson);
  const image=await wb.render({sheetName:'Laptops',range:'A1:D2',scale:1,format:'png'});
  await fs.writeFile(`${root}/debug/chuwi_artifact/languages_source.png`,new Uint8Array(await image.arrayBuffer()));
}else{
  await fs.mkdir(dir,{recursive:true});
  for(const lang of ['eng','fr','esp','ita']){
    const source=await SpreadsheetFile.importXlsx(await FileBlob.load(sourcePath));
    const wb=Workbook.create();
    const lookup=new Map(pack[lang].map(r=>[r.Reference,r]));
    const checks=[];
    for(let n=0;n<8;n++){
      const originalSheet=source.worksheets.getItemAt(n);
      const used=originalSheet.getUsedRange().values;
      const columns=[...used[0],'FX HKD per EUR','FX Date','FX Source'];
      const names=columns.map(c=>labels(c,lang));
      const tableNames=originalSheet.tables.items.map(t=>t.name);
      let targetName=originalSheet.name;
      const data=[];
      for(let j=1;j<used.length;j++){
        if(!used[j][0])continue;
        const row=lookup.get(used[j][0]);
        if(!row)throw new Error('Missing record '+used[j][0]);
        targetName=row.sheet;
        data.push(columns.map(c=>c==='FX Date'?new Date(row[c]+'T00:00:00Z'):row[c]??null));
      }
      const sheet=wb.worksheets.add(targetName);
      const range=sheet.getRangeByIndexes(0,0,data.length+1,columns.length);
      range.values=[names,...data];
      range.format.font={name:'Arial',size:10};
      range.format.verticalAlignment='top';
      range.format.wrapText=true;
      range.format.columnWidth=22;
      sheet.getRangeByIndexes(0,1,data.length+1,1).format.columnWidth=68;
      for(const key of ['Meta Title fr','Meta Description fr','Description','Caractéristiques','Image URLs','Product Link','Catégorie','Specification Notes']){
        sheet.getRangeByIndexes(0,columns.indexOf(key),data.length+1,1).format.columnWidth=key==='Caractéristiques'?130:key==='Description'?160:65;
      }
      const header=sheet.getRangeByIndexes(0,0,1,columns.length);
      header.format={fill:'#243B53',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'},wrapText:true,rowHeight:38};
      sheet.getRangeByIndexes(1,5,data.length,2).setNumberFormat('"€" #,##0.00');
      sheet.getRangeByIndexes(0,22,data.length+1,1).format.columnWidth=20;
      sheet.getRangeByIndexes(1,22,data.length,1).setNumberFormat('0.0000');
      sheet.getRangeByIndexes(0,23,data.length+1,1).format.columnWidth=16;
      sheet.getRangeByIndexes(1,23,data.length,1).setNumberFormat('yyyy-mm-dd');
      sheet.getRangeByIndexes(0,24,data.length+1,1).format.columnWidth=65;
      sheet.getRangeByIndexes(1,22,data.length,3).format.font={name:'Arial',size:10};
      sheet.getRangeByIndexes(1,22,data.length,3).format.wrapText=true;
      sheet.getRangeByIndexes(1,22,data.length,3).format.verticalAlignment='top';
      for(let j=1;j<=data.length;j++){
        const row=lookup.get(used[j][0]);
        const description=row.Description;
        const lines=description.split('\n').reduce((total,line)=>total+Math.max(1,Math.ceil(line.length/175)),0);
        const rowRange=sheet.getRangeByIndexes(j,0,1,columns.length);
        const existing=Number(originalSheet.getRangeByIndexes(j,0,1,used[0].length).format.rowHeight)||0;
        const specHeight=Math.ceil(row['Caractéristiques'].length/135)*13+12;
        rowRange.format.rowHeight=Math.min(400,Math.max(existing,lines*13+12,specHeight));
      }
      const table=sheet.tables.add(`A1:Y${data.length+1}`,true,tableNames[0]??`Chuwi${n}`);
      table.showFilterButton=true;
      sheet.freezePanes.freezeRows(1);
      sheet.showGridLines=false;
      checks.push({name:sheet.name,count:data.length});
    }
    wb.recalculate();
    console.log(lang,JSON.stringify(checks));
    console.log((await wb.inspect({kind:'table',range:`'${checks[0].name}'!A1:G2`,include:'values',tableMaxRows:2,tableMaxCols:7,maxChars:1100})).ndjson);
    console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},maxChars:500})).ndjson);
    for(let n=0;n<checks.length;n++){
      const image=await wb.render({sheetName:checks[n].name,range:'A1:D2',scale:1,format:'png'});
      await fs.writeFile(`${root}/debug/chuwi_artifact/lang_${lang}_${n}.png`,new Uint8Array(await image.arrayBuffer()));
    }
    for(const [key,range] of [['description','P1:P2'],['specifications','K1:K2'],['currency','F1:G3']]){
      const image=await wb.render({sheetName:checks[0].name,range,scale:1,format:'png'});
      await fs.writeFile(`${root}/debug/chuwi_artifact/lang_${lang}_${key}.png`,new Uint8Array(await image.arrayBuffer()));
    }
    const result=await SpreadsheetFile.exportXlsx(wb);
    await result.save(`${dir}/chuwi_products_${lang}_eur.xlsx`);
  }
}
