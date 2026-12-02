import {inventoryRows,phoneRows,routeRows,text} from './unified-schema.mjs';

// Fit the visible notes after task metadata has been packed. Keep supplied
// fonts, colors and larger row heights (including images). Give complete phone
// identifiers a little more room in the compact master view.
export function fitLedgerText(workbook,kind){
  const widths={inventory:9,phones:9,routes:8,master:11,monitor:6},width=widths[kind];
  if(!width)return;
  const fit=(sheet,index,minimum=0)=>{
    const row=sheet.getRangeByIndexes(index,0,1,width),prior=row.format.rowHeight||0;
    row.format.wrapText=true;
    row.format.autofitRows();
    row.format.rowHeight=Math.min(409,Math.max(prior,minimum,Math.ceil((row.format.rowHeight||14)+2)));
  };
  for(const sheet of workbook.worksheets.items){
    if(kind==='master'){
      const first=sheet.getRange('A1:A'+sheet.getUsedRange(false).values.length);
      first.format.columnWidth=Math.max(first.format.columnWidth||0,12);
    }
    if(kind==='inventory')for(const row of [4,5,7,8])fit(sheet,row-1,22);
    if(kind==='routes')for(const row of [4,5])fit(sheet,row-1,22);
    if(kind==='phones')fit(sheet,3,34);
    const header=kind==='master'||kind==='monitor'?5:kind==='inventory'?null:7;
    if(header)fit(sheet,header-1);
    if(kind==='master'||kind==='monitor'){
      const values=sheet.getUsedRange(false).values;
      for(let i=5;i<values.length;i++)if(text(values[i][0])&&!text(values[i][0]).includes(' · '))fit(sheet,i);
    }
  }
  const records=kind==='inventory'?inventoryRows(workbook):kind==='phones'?phoneRows(workbook):kind==='routes'?routeRows(workbook):[];
  for(const record of records)fit(record.sheet,record.rowIndex);
}
