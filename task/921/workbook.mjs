import { Workbook,SpreadsheetFile } from '@oai/artifact-tool';
import fs from 'node:fs';
import {fileURLToPath} from 'node:url';
process.chdir(fileURLToPath(new URL('.',import.meta.url)));
const book=Workbook.create();
const tables=JSON.parse(fs.readFileSync('output/tables.json','utf8'));
for (let [name,rows] of Object.entries(tables)){
 const sh=book.worksheets.add(name), n=rows.length,m=rows[0].length;
 sh.showGridLines=false;
 const full=sh.getRangeByIndexes(0,0,n,m);
 full.values=rows;
 full.format.font={name:"Calibri",size:11,color:'#203A51'};
 full.format.rowHeight=19;
 const first=sh.getRangeByIndexes(0,0,1,m);
 first.format.fill='#1F3B57'; first.format.font={bold:true,color:'#FFFFFF',name:'Calibri',size:11};first.format.rowHeight=26;
 for(let i=0;i<m;i++){
  const w=Math.max(...rows.map(row=>typeof row[i]==='string'?row[i].length:11));
  sh.getRangeByIndexes(0,i,n,1).format.columnWidth=Math.min(118,Math.max(14,Math.ceil(w*1.1)+3));
 }
 if(m===2){sh.getRangeByIndexes(1,0,n-1,1).format.fill='#E8EEF5';sh.getRangeByIndexes(1,1,n-1,1).format.wrapText=true;full.format.rowHeight=33}
 if(name==='KFOLD')sh.getRange('E2:J21').setNumberFormat('0.0000');
 if(name==='PERFORMANCE_SUMMARY')sh.getRange('B2:M3').setNumberFormat('0.0000');
 if(name==='PREDICTIONS')sh.getRange('G2:G1601').setNumberFormat('0.00000000');
 if(name==='RUNTIME')sh.getRange('D2:G11').setNumberFormat('0.000000');
 sh.freezePanes.freezeRows(1);
}
await (await SpreadsheetFile.exportXlsx(book)).save('output/development.xlsx');
