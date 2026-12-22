// Google Sheets • Pasang di spreadsheet yang berisi Usulan dan Panduan.
function siapkanKategori(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName('Usulan');
  aturKategori(ss, sh, 2, sh.getMaxRows()-1);
}
function onEdit(e){
  if(!e)return;
  const r=e.range, sh=r.getSheet();
  if(sh.getName()!=='Usulan'||r.getColumn()>2||r.getLastColumn()<2||r.getLastRow()<2)return;
  const start=Math.max(2,r.getRow());
  aturKategori(e.source,sh,start,r.getLastRow()-start+1);
}
function aturKategori(ss,sh,start,n){
  const list=ss.getSheetByName('Panduan').getRange('A2:C15').getValues();
  const rules=sh.getRange(start,2,n,1).getValues().map(([jenis])=>{
    const items=list.filter(x=>x[0]===jenis&&x[2]).map(x=>String(x[2]));
    const rule=SpreadsheetApp.newDataValidation().setAllowInvalid(false);
    return [(items.length?rule.requireValueInList(items,true):rule.requireFormulaSatisfied('=FALSE()')).build()];
  });
  sh.getRange(start,3,n,1).setDataValidations(rules);
}
