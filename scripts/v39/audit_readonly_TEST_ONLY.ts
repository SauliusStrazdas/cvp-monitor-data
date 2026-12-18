// Read-only Excel Online audit for a copy. No formatting, writes, or scripts triggered.
function main(workbook:ExcelScript.Workbook,todayIso:string):string {
  if(!workbook.getName().startsWith("Mokyklos_TEST_"))throw new Error("Tik testavimo darbaknygė");
  if(!/^\d{4}-\d{2}-\d{2}$/.test(todayIso)||isNaN(Date.parse(todayIso)))throw new Error("Neteisinga data");
  const errors:string[]=[];
  const data=(name:string):{h:string[],r:(string|number|boolean)[][]}=>{
    const t=workbook.getTable(name);
    if(!t)throw new Error("Trūksta "+name);
    const h=t.getHeaderRowRange().getValues()[0].map(v=>String(v).trim());
    if(new Set(h).size!==h.length)throw new Error("Pasikartojanti antraštė: "+name);
    return {h,r:t.getRowCount()?t.getRangeBetweenHeaderAndTotal().getValues().filter(r=>r.some(v=>String(v).trim()!=="")):[]};
  };
  const cell=(d:{h:string[]},r:(string|number|boolean)[],col:string):string=>{
    const i=d.h.indexOf(col);if(i<0)throw new Error("Trūksta "+col);return String(r[i]).trim();
  };
  const iso=(v:string):string=>/^\d+(\.\d+)?$/.test(v)?new Date(Math.round((Number(v)-25569)*86400000)).toISOString().slice(0,10):v.slice(0,10);
  const c=data("tblAktuali"),a=data("tblCVP_Archyvas"),g=data("tblRegistracija"),d=data("tblSutartiesDokumentai"),l=data("tblSutartysPadaliniai");
  const reg=new Map<string,string>();
  for(const r of g.r){const code=cell(g,r,"Juridinis_kodas");if(reg.has(code)||!/^\d{9}$/.test(code))errors.push("Registro kodas "+code);reg.set(code,cell(g,r,"Tikrinti"));}
  if(reg.size!==57)errors.push("Ne 57 juridiniai kodai");
  const arc=new Map<string,(string|number|boolean)[]>();
  for(const r of a.r){const id=cell(a,r,"Sutarties_ID");const p=arc.get(id);if(!p||iso(cell(a,p,"Paskutinio_redagavimo_data"))<=iso(cell(a,r,"Paskutinio_redagavimo_data")))arc.set(id,r);}
  const active=new Map<string,string>();let cents=0;
  for(const r of c.r){
    const id=cell(c,r,"Sutarties_ID"),code=cell(c,r,"Juridinis_kodas"),prior=arc.get(id);
    if(!id||active.has(id))errors.push("Neunikalus aktualus ID "+id);
    active.set(id,code);
    if(reg.get(code)!=="TAIP")errors.push("Nestebimas kodas "+id);
    if(iso(cell(c,r,"Galioja_iki"))<todayIso)errors.push("Pasibaigusi aktuali sutartis "+id);
    if(r.some(v=>String(v).trim()===""))errors.push("Tuščias aktualus laukas "+id);
    if(!prior)errors.push("Nėra archyve "+id);
    else {
      if(!/(^|[;,|\s])55\d{6}(?:-\d)?(?=$|[;,|\s])/.test(cell(a,prior,"BVPZ_kodas")))errors.push("Ne 55 "+id);
      for(const field of ["Juridinis_kodas","Tiekejas","Objektas","Verte","Galioja_iki"])if(cell(c,r,field)!==cell(a,prior,field))errors.push("Nesutampa "+id+" "+field);
    }
    const value=Number(cell(c,r,"Verte").replace(/\s/g,"").replace(",","."));
    if(!isFinite(value))errors.push("Netinkama vertė "+id);else cents+=Math.round(value*100);
  }
  const linkIds=new Set<string>(),pairs=new Set<string>();let unknown=0;
  for(const r of l.r){const id=cell(l,r,"Sutarties_ID"),code=cell(l,r,"Juridinis_kodas"),p=id+"|"+cell(l,r,"Vietos_raktas");if(active.get(id)!==code||pairs.has(p))errors.push("Netinkamas ryšys "+id);pairs.add(p);linkIds.add(id);if(cell(l,r,"Ryšio_būsena")==="VIETA_NENUSTATYTA")unknown++;}
  for(const id of active.keys())if(!linkIds.has(id))errors.push("Nėra ryšio "+id);
  let guaranteeNoDate=0,publishedGuaranteeNoDate=0,unpublishedGuaranteeNoDate=0;const docTypes:{[key:string]:number}={};
  for(const r of d.r){const id=cell(d,r,"Sutarties_ID"),type=cell(d,r,"Dokumento_tipas");docTypes[type]=(docTypes[type]||0)+1;if(!arc.has(id))errors.push("Dokumentas be sutarties "+id);if(/garant/i.test(type)&&!cell(d,r,"Garantinio_rasto_data")){guaranteeNoDate++;if(cell(d,r,"Dokumento_yra")==="TAIP")publishedGuaranteeNoDate++;else unpublishedGuaranteeNoDate++;}}
  let formulas=0,cellErrors=0;
  for(const s of workbook.getWorksheets()){const range=s.getUsedRange(true);if(!range)continue;for(const row of range.getFormulas())for(const v of row)if(typeof v==="string"&&v.startsWith("="))formulas++;for(const row of range.getValueTypes())for(const v of row)if(v===ExcelScript.RangeValueType.error)cellErrors++;}
  if(cellErrors)errors.push("Excel klaidų: "+cellErrors);
  const cf=workbook.getTables().map(t=>({name:t.getName(),rows:t.getRowCount(),address:t.getRange().getAddress(),rules:t.getRange().getConditionalFormats().map(f=>({type:String(f.getType()),range:f.getRanges().getAddress(),formula:f.getType()===ExcelScript.ConditionalFormatType.custom?f.getCustom().getRule().getFormula():""}))}));
  return JSON.stringify({status:errors.length?"ERROR":"OK",errors,registry:reg.size,watched:[...reg.values()].filter(v=>v==="TAIP").length,current:active.size,archive:a.r.length,documents:d.r.length,docTypes,guaranteeNoDate,publishedGuaranteeNoDate,unpublishedGuaranteeNoDate,links:l.r.length,unknown,activeValue:cents/100,formulas,cellErrors,cf});
}
