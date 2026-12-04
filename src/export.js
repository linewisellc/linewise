/* ---------- Company data export (Ownership Agreement §4.4 / §6.3): one ZIP with an Excel workbook, the raw records and every stored file ---------- */
const isDataOwner=()=>!!S.me&&isAdmin()&&/^\s*jordan\s+smith\s*$/i.test(S.me.name||"");
function xbEsc(s){return String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c])).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,"");}
function xbCol(i){let s="";i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26);}return s;}
/* multi-sheet .xlsx writer: sheets = [{name, rows:[[cell…]…]}]; row 1 is the header */
async function xbBook(sheets){const Z=window.JSZip;if(!Z)throw new Error("The spreadsheet tool didn't load. Refresh and try again.");const z=new Z();
  const n=sheets.length,ids=sheets.map((_,i)=>i+1);
  z.file("[Content_Types].xml",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+ids.map(i=>'<Override PartName="/xl/worksheets/sheet'+i+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join("")+'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  z.file("_rels/.rels",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  const used=new Set();const nm=s=>{let b=String(s).replace(/[\\\/\?\*\[\]:]/g," ").slice(0,31)||"Sheet";let t=b,k=2;while(used.has(t.toLowerCase()))t=b.slice(0,28)+" "+k++;used.add(t.toLowerCase());return t;};
  z.file("xl/workbook.xml",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+sheets.map((s,i)=>'<sheet name="'+xbEsc(nm(s.name))+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join("")+"</sheets></workbook>");
  z.file("xl/_rels/workbook.xml.rels",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+ids.map(i=>'<Relationship Id="rId'+i+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+i+'.xml"/>').join("")+'<Relationship Id="rId'+(n+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file("xl/styles.xml",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sheets.forEach((s,si)=>{const rows=s.rows;const w=(rows[0]||[]).map((_,ci)=>Math.min(60,Math.max(8,...rows.slice(0,200).map(r=>String(r[ci]==null?"":r[ci]).length+2))));
    const xml=rows.map((r,ri)=>'<row r="'+(ri+1)+'">'+r.map((v,ci)=>{const ref=xbCol(ci)+(ri+1);const st=ri===0?' s="1"':"";if(v===""||v==null)return'<c r="'+ref+'"'+st+"/>";
      return typeof v==="number"&&isFinite(v)?'<c r="'+ref+'"'+st+"><v>"+v+"</v></c>":'<c r="'+ref+'"'+st+' t="inlineStr"><is><t xml:space="preserve">'+xbEsc(String(v).slice(0,32000))+"</t></is></c>";}).join("")+"</row>").join("");
    z.file("xl/worksheets/sheet"+(si+1)+".xml",'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+w.map((x,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+x+'" customWidth="1"/>').join("")+"</cols><sheetData>"+xml+"</sheetData></worksheet>");});
  return z.generateAsync({type:"uint8array"});}

function exDocs(type){return[...S.docs.entries()].filter(([,d])=>d&&d.type===type).map(([id,d])=>Object.assign({_id:id},d));}
function exPeople(list){return(list||[]).filter(w=>w&&w.name).map(w=>w.name+(w.role?" ("+w.role+")":"")).join("; ");}
function exEquip(list){return(list||[]).map(e=>typeof e==="string"?e:[e.name||e.unit||e.label||e.type||"",e.no||e.number||""].filter(Boolean).join(" ")).filter(Boolean).join("; ");}
function exStatus(s){return ST_LABEL[s]||s||"";}

/* the workbook: one tab per kind of record */
function exportWorkbookSheets(){
  const ix=S.index||{};const jobsAll=ix.jobs||[];const jn=id=>{const j=jobsAll.find(x=>x.id===id);return j?j.name:"";};
  const sh=exDocs("sheet").sort((a,b)=>String(a.no||"").localeCompare(String(b.no||"")));
  const inv=exDocs("invoice").sort((a,b)=>String(a.date||"").localeCompare(String(b.date||"")));
  const ros=exDocs("roster").map(r=>roNorm(r)).sort((a,b)=>String(a.date||"").localeCompare(String(b.date||"")));
  const T=[];
  T.push({name:"Jobs",rows:[["Job ID","Job","Customer","Billing type","PO","WO / Job #","Town","Construction Manager","General Foremen assigned","Status","Locations","Created","Created by"]].concat(jobsAll.map(j=>[j.id,j.name||"",j.customer||"",j.billing==="te"?"T&E":j.billing==="roster"?"Roster only":"Units",j.po||"",j.wo||"",j.town||"",j.gf||"",(typeof gfAssignedNames==="function"?gfAssignedNames(j):[]).join("; "),j.archived?"Closed":"Active",(j.poles||[]).length,j.createdAt||"",j.createdBy||""]))});
  const L=[["Job","#","Ticket","ES pole","Street","Town","WO / Job #","Pricing area","Started / work status","Pre Flight units","Pre Flight notes","Dig Safe ticket","Dig Safe clear","Dig Safe expires","Notes"]];
  jobsAll.forEach(j=>(j.poles||[]).forEach(p=>L.push([j.name||"",p.n==null?"":p.n,p.ticket||"",p.esPole||"",p.street||"",p.town||"",p.woJob||"",p.area||j.area||"",p.work?(p.work.status||"")+(p.work.date?" "+p.work.date:""):"",p.pf&&p.pf.units?Object.entries(p.pf.units).map(([k,q])=>k+" × "+q).join("; "):"",p.pf&&p.pf.notes||"",p.digsafe&&p.digsafe.ticket||"",p.digsafe&&p.digsafe.clear||"",p.digsafe&&p.digsafe.expires||"",p.notes||""])));
  T.push({name:"Locations",rows:L});
  const S1=[["Sheet #","Type","Job","Location","Work date","Crew / lead","Status","Summary","Amount (USD)","Invoice","Created","Created by","Last updated","Updated by"]];
  const S2=[["Sheet #","Job","Location","Unit key","Unit","Quantity","Note"]];
  sh.forEach(d=>{let amt="";try{const p=priceSheet(d);if(p&&p.total!=null)amt=Math.round(p.total*100)/100;}catch(e){}
    let loc="";try{loc=sheetPoleText(d);}catch(e){}let sum="";try{sum=unitsText(d);}catch(e){}
    S1.push([d.no||d._id,d.kind==="te"?"T&E":"Unit sheet",jn(d.jobId),loc,d.workDate||"",d.crew||"",exStatus(d.status),sum,amt,d.invoiceNo||d.invNo||"",d.createdAt||"",d.createdBy||"",d.updatedAt||"",d.updatedBy||""]);
    (d.lines||[]).forEach(l=>{let u={};try{u=unitInfo(l.key,sheetProg(d))||{};}catch(e){}S2.push([d.no||d._id,jn(d.jobId),loc,l.key||"",u.item||"",Number(l.qty)||0,l.note||""]);});});
  T.push({name:"Unit Sheets",rows:S1});T.push({name:"Sheet Units",rows:S2});
  const TE=[["Sheet #","Job","Work date","Name","Role / class","Hours","Equipment"]];
  sh.filter(d=>d.kind==="te").forEach(d=>{(d.labor||[]).forEach(w=>TE.push([d.no||d._id,jn(d.jobId),d.workDate||"",w.name||"",w.role||w.cls||w.code||"",Number(w.hours!=null?w.hours:(Number(w.st||0)+Number(w.ot||0)+Number(w.dt||0)))||0,""]));
    (d.equip||[]).forEach(e=>TE.push([d.no||d._id,jn(d.jobId),d.workDate||"","","",Number(e.hours||e.qty||0)||0,exEquip([e])]));});
  T.push({name:"T&E Labor & Equipment",rows:TE});
  T.push({name:"Invoices",rows:[["Invoice #","Date","Job","Customer","Type","Locations / days","Total (USD)","Adjustment (USD)","Adjustment label","Billed (USD)","Status","Created by"]].concat(inv.map(i=>{const adj=i.adj&&Number(i.adj.amount)||0;const tot=Number(i.total)||0;
    return[i.no||i._id,i.date||"",i.jobName||jn(i.jobId),i.customer||"",i.kind==="te"?"T&E":"Units",i.kind==="te"?(i.days||[]).length:(i.poles||[]).length,tot,adj||"",i.adj&&i.adj.label||"",Math.round((tot+adj)*100)/100,i.status||"",i.createdBy||""];}))});
  const R=[["Date","General Foreman","Crew","Work area","Job","Lead lineman","People","Equipment","Notes"]];const RP=[["Date","General Foreman","Crew","Name","Role","Hours"]];
  ros.forEach(r=>{const sup=[r.gf,r.foreman].filter(w=>w&&w.name);
    R.push([r.date||"",r.gfName||"","Supervision","","","",exPeople(sup),exEquip([].concat(r.gfEquip||[],r.fmEquip||[])),r.notes||""]);
    sup.forEach(w=>RP.push([r.date||"",r.gfName||"","Supervision",w.name,w.role||"",w.hours==null?"":Number(w.hours)||0]));
    (r.crews||[]).forEach((c,ci)=>{const ppl=[c.lead].concat(c.workers||[]).filter(w=>w&&w.name);
      R.push([r.date||"",r.gfName||"","Crew "+(ci+1),c.area||"",jn(c.jobId),c.lead&&c.lead.name||"",exPeople(ppl),exEquip(c.equip),c.notes||""]);
      ppl.forEach(w=>RP.push([r.date||"",r.gfName||"","Crew "+(ci+1),w.name,w.role||"",w.hours==null?"":Number(w.hours)||0]));});});
  T.push({name:"Rosters",rows:R});T.push({name:"Roster People",rows:RP});
  T.push({name:"Crew List",rows:[["Name","Role / classification","General Foreman"]].concat((ix.roster||[]).map(p=>[p.name||"",p.role||"",p.gfName||""]))});
  T.push({name:"Users",rows:[["Name","Username","Role"]].concat(Object.values(ix.profiles||{}).map(p=>[p.name||"",p.username||"",p.role||""]))});
  return T;}

/* every stored file (photos, unit sheet PDFs, job packages, templates), named after the record that uses it */
function exFileRefs(){const refs=new Map();const add=(f,label)=>{if(typeof f!=="string"||!/\.enc\.json$/.test(f))return;if(!refs.has(f))refs.set(f,label);};
  const walk=(o,label,depth)=>{if(!o||typeof o!=="object"||depth>8)return;if(Array.isArray(o)){o.forEach(x=>walk(x,label,depth+1));return;}
    if(typeof o.file==="string")add(o.file.replace(/^files\//,""),[label,o.kind||"",o.name||""].filter(Boolean).join(" "));
    for(const k in o)if(k!=="history"&&o[k]&&typeof o[k]==="object")walk(o[k],label,depth+1);};
  (S.index.jobs||[]).forEach(j=>{walk(j.pkg,"Job "+(j.name||j.id)+" package",0);(j.poles||[]).forEach(p=>walk(p,"Job "+(j.name||"")+" loc "+(p.n==null?"":p.n),0));walk(j.teSheets||j.locSheets,"Job "+(j.name||"")+" sheet",0);});
  for(const [id,d] of S.docs){if(!d||!d.type||d.type==="blob")continue;walk(d,(d.type==="sheet"?(d.no||id):d.type==="invoice"?"Invoice "+(d.no||id):d.type+" "+(d.date||id)),0);}
  walk(S.index.payTpl,"Pay sheet template",0);return refs;}
function exExt(o,f){const n=String(o&&o.name||"");const m=/\.[A-Za-z0-9]{2,5}$/.exec(n);if(m)return m[0].toLowerCase();const t=String(o&&o.type||"");
  return /jpeg|jpg/.test(t)?".jpg":/png/.test(t)?".png":/pdf/.test(t)?".pdf":/spreadsheetml/.test(t)?".xlsx":/ms-excel/.test(t)?".xlsm":/^files?-?pdf/.test(f)?".pdf":".bin";}
const exSafe=s=>String(s||"").replace(/[^A-Za-z0-9 _.#&()-]+/g,"-").replace(/\s+/g," ").trim().slice(0,90);

async function exportAllCompanyData(btn,msg){
  if(!isDataOwner())throw new Error("Only Jordan Smith can export all company data.");
  const say=t=>{if(msg)msg.textContent=t;};
  const Z=window.JSZip;if(!Z)throw new Error("The ZIP tool didn't load. Refresh and try again.");
  say("Refreshing records…");await loadAll();
  const z=new Z();const today=new Date().toISOString().slice(0,10);
  say("Building the Excel workbook…");z.file("PG-Power-Co_Data_"+today+".xlsx",await xbBook(exportWorkbookSheets()));
  const ixCopy=JSON.parse(JSON.stringify(S.index||{}));delete ixCopy.ghToken;
  const recs=[...S.docs.entries()].filter(([,d])=>d&&d.type!=="blob").map(([id,d])=>Object.assign({id},d));
  z.file("records/all-records.json",JSON.stringify({exportedAt:new Date().toISOString(),exportedBy:S.me.name,company:"P&G Power Co.",software:"Linewise (LINEWISE L.L.C.)",index:ixCopy,records:recs},null,1));
  const refs=exFileRefs();let names=[];
  if(hasToken()){try{names=(await ghList("data/files")).filter(x=>x.type==="file"&&/\.enc\.json$/.test(x.name)).map(x=>x.name);}catch(e){console.warn(e);}}
  if(!names.length)names=[...refs.keys()];
  let done=0,failed=[];const q=names.slice();
  const worker=async()=>{while(q.length){const f=q.shift();
    try{let box;if(hasToken()){const g=await ghGet("data/files/"+f);if(!g)throw new Error("missing");box=JSON.parse(g.text);}else box=await pagesGet("data/files/"+f);
      const o=await decJson(S.dek,box);if(!o||!o.b64)throw new Error("empty");
      const label=refs.get(f)||"Unlinked";z.file("files/"+exSafe(label)+"__"+f.replace(/\.enc\.json$/,"")+exExt(o,f),unb64(o.b64));}
    catch(e){failed.push(f);}
    done++;say("Downloading files… "+done+" of "+names.length);}};
  await Promise.all([worker(),worker(),worker(),worker()]);
  z.file("README.txt",["P&G Power Co. — complete company data export from Linewise","Exported "+new Date().toLocaleString()+" by "+S.me.name+".","",
    "This export is provided under Section 4.4 of the Linewise Software Ownership and License Agreement between LINEWISE L.L.C. and P&G Power Co.","",
    "PG-Power-Co_Data_"+today+".xlsx  One tab per kind of record: jobs, locations, unit sheets, sheet units, T&E labor and equipment, invoices, rosters, roster people, crew list and users (no passwords).",
    "records/all-records.json  Every record exactly as stored, for a complete machine-readable copy. Access keys are removed.",
    "files/  Every stored file: before/after photos, unit sheet PDFs, job packages and templates, named after the record that uses it.",
    failed.length?"\nFiles that could not be read ("+failed.length+"): "+failed.join(", "):"\nAll "+names.length+" stored files were included."].join("\r\n"));
  say("Packing the ZIP…");
  const blob=await z.generateAsync({type:"blob",compression:"DEFLATE",compressionOptions:{level:6}});
  download(blob,"PG-Power-Co_Linewise_Data_Export_"+today+".zip");
  return{files:names.length,failed:failed.length,records:recs.length};}
function openDataExport(){
  if(!isDataOwner())return;
  const m=modal("Export all company data",'<p style="margin-top:0">Downloads one ZIP with everything P&amp;G Power Co. has in Linewise:</p><ul class="sub" style="margin:0 0 8px 18px;padding:0"><li>An Excel workbook with a tab per record type (jobs, locations, unit sheets, invoices, rosters, timesheets, crew list, users without passwords)</li><li>Every record as stored (JSON)</li><li>Every photo, unit sheet PDF, job package and template</li></ul><p class="sub">This can take a few minutes with many photos. Keep this tab open until the download starts.</p><div class="sub" data-msg aria-live="polite"></div>',
    '<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="dx-go">Export everything</button>');
  m.querySelector("#dx-go").onclick=e=>busyRun(e.target,m,async()=>{const r=await exportAllCompanyData(e.target,m.querySelector("[data-msg]"));
    closeOverlay();toast("Export downloaded: "+r.records+" records, "+(r.files-r.failed)+" files"+(r.failed?" ("+r.failed+" could not be read — listed in README.txt)":"")+".",8000);});}
