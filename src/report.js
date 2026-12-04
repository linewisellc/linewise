/* ---------- Daily Work Report (Admin + Construction Manager): locations completed, units, crews — by day, job or General Foreman; Excel export; every run is logged ---------- */
const canReports=()=>["admin","gf"].includes(role());
const rpProf=()=>(S.index&&S.index.profiles)||{};
const rpGfs=()=>{const p=rpProf();const keys=new Set(Object.keys(p).filter(k=>p[k].role==="crew"&&(!myProg()||profProg(k)===myProg())));rosters().forEach(r=>{if(r.gfKey)keys.add(r.gfKey);});
  return[...keys].map(k=>({key:k,name:(p[k]&&p[k].name)||roGfName(k)})).sort((a,b)=>a.name.localeCompare(b.name));};
const rpAddDays=(d,n)=>{const x=new Date(d+"T12:00:00");x.setDate(x.getDate()+n);return x.getFullYear()+"-"+String(x.getMonth()+1).padStart(2,"0")+"-"+String(x.getDate()).padStart(2,"0");};
const rpWeekStart=d=>{const x=new Date(d+"T12:00:00");return rpAddDays(d,-((x.getDay()+6)%7));};
const rpCharged=s=>[ST.GF,ST.OK,ST.INV].includes(s.status);
const rpSpan=f=>1+Math.round((new Date(f.to+"T12:00:00")-new Date(f.from+"T12:00:00"))/864e5);
const rpPct=x=>(Math.round(x*1000)/10).toLocaleString("en-US",{maximumFractionDigits:1})+"%";
const rpBar=(a,b)=>'<div style="display:flex;height:12px;border-radius:6px;overflow:hidden;background:var(--line,#dde2ec)" role="img" aria-label="'+rpPct(a)+" to "+rpPct(b)+'"><span style="width:'+(a*100).toFixed(1)+'%;background:var(--navy)"></span><span style="width:'+((b-a)*100).toFixed(1)+'%;background:#C8102E"></span></div>';
const rpDay8=s=>String(s||"").slice(0,10);
const rpLocalDay=iso=>{const x=new Date(iso);return isNaN(x)?rpDay8(iso):x.getFullYear()+"-"+String(x.getMonth()+1).padStart(2,"0")+"-"+String(x.getDate()).padStart(2,"0");};
function rpFilterText(f){const j=f.job?jobById(f.job):null;const g=f.gf?rpGfs().find(x=>x.key===f.gf):null;
  return(f.from===f.to?fmtD(f.from):fmtD(f.from)+" – "+fmtD(f.to))+(f.prog?" · Program: "+progById(f.prog).name:"")+" · Job: "+(j?j.name:"All")+" · General Foreman: "+(g?g.name:"All");}

/* who a unit sheet belongs to: the General Foreman who entered it, else the job's assigned GFs */
function rpSheetGf(s,gf){const p=rpProf()[s.createdByKey];if(p&&p.role==="crew")return s.createdByKey===gf;const j=jobById(s.jobId);return!!(j&&(j.gfKeys||[]).includes(gf));}

function rpBuild(f){const inR=d=>!!d&&d>=f.from&&d<=f.to;const priced=can.seePrice();
  const js=jobs().filter(j=>!j.test&&(!f.prog||progOf(j)===f.prog)&&(!f.job||j.id===f.job));const jIds=new Set(js.map(j=>j.id));
  /* unit sheets by work date (any stage) */
  const sh=sheets().filter(s=>!isTe(s)&&s.status!==ST.DUP&&jIds.has(s.jobId)&&inR(rpDay8(s.workDate))&&(!f.gf||rpSheetGf(s,f.gf))).sort((a,b)=>rpDay8(a.workDate).localeCompare(rpDay8(b.workDate))||String(a.no).localeCompare(String(b.no)));
  const shRows=sh.map(s=>{const pr=priced?priceSheet(s):null;const j=jobById(s.jobId);
    return{s,j,date:rpDay8(s.workDate),loc:sheetPoleText(s),units:unitsText(s),pr,total:pr?pr.total:null,incomplete:!!(pr&&pr.total==null&&(s.lines||[]).length)};});
  /* units summed per job + unit */
  const um=new Map();shRows.forEach(r=>{const pl=r.pr?r.pr.lines:(r.s.lines||[]).map(l=>{const u=unitInfo(l.key,sheetProg(r.s));return{key:l.key,workType:u.workType,item:u.item,qty:Number(l.qty),rate:null,ext:null};});
    pl.forEach(l=>{const k=r.j.id+"|"+l.key;const e=um.get(k)||{job:r.j.name,workType:l.workType,item:l.item,qty:0,ext:0,miss:false,sheets:new Set()};e.qty+=Number(l.qty)||0;if(l.ext==null)e.miss=true;else e.ext+=l.ext;e.sheets.add(r.s.id);um.set(k,e);});});
  const units=[...um.values()].sort((a,b)=>a.job.localeCompare(b.job)||String(a.workType).localeCompare(String(b.workType))||String(a.item).localeCompare(String(b.item)));
  /* locations completed (completed date in range) */
  /* a location counts as complete the same way the job page shows it: a completed date set by hand, a unit sheet sent in as complete
     (dated by the sheet's work date) or, on T&E jobs, the Complete box */
  /* job progress: share of each job's locations complete at the start of the range and at its end, by the same completion dates */
  const prog=new Map();js.filter(j=>!isRoJob(j)&&(j.poles||[]).length).forEach(j=>prog.set(j.id,{j,total:j.poles.length,start:0,end:0,inRange:0}));
  const allSh=sheets();const locs=[];js.forEach(j=>(j.poles||[]).forEach(p=>{const psh=allSh.filter(s=>s.jobId===j.id&&s.poleId===p.id);if(workSt(j,p,psh).k!=="done")return;
    let d="",by="";const done=psh.filter(s=>s.status!==ST.STA&&s.workDate).sort((a,b)=>rpDay8(a.workDate).localeCompare(rpDay8(b.workDate)));
    if(isTeJob(j)&&p.teDone){d=rpLocalDay(p.teDone.at);by=p.teDone.by||"";}
    else if(p.completed){d=rpDay8(p.completed);by=p.completedBy||"";}
    else if(done.length){d=rpDay8(done[0].workDate);by="Sheet "+(done[0].no||"")+(done[0].crew?" · "+done[0].crew:"");}
    {const g=prog.get(j.id);if(g){if(!d||d<f.from)g.start++;if(!d||d<=f.to)g.end++;}}
    if(!inR(d))return;
    if(f.gf&&!psh.some(s=>rpSheetGf(s,f.gf))&&!(!psh.length&&(j.gfKeys||[]).includes(f.gf)))return;
    locs.push({date:d,j,p,by});}));
  /* sheets sent in as complete for a location that isn't on the job's location list still count, once per location */
  const extra=new Map();allSh.filter(s=>!isTe(s)&&s.status!==ST.STA&&jIds.has(s.jobId)&&!poleById(jobById(s.jobId),s.poleId)).sort((a,b)=>rpDay8(a.workDate).localeCompare(rpDay8(b.workDate))).forEach(s=>{
    const k=s.jobId+"|"+String(s.poleText||s.id).trim().toLowerCase();if(extra.has(k))return;extra.set(k,1);const d=rpDay8(s.workDate);if(!inR(d)||(f.gf&&!rpSheetGf(s,f.gf)))return;
    locs.push({date:d,j:jobById(s.jobId),p:{n:"",street:s.poleText||"Location not on the list",esPole:"",town:"",ticket:""},by:"Sheet "+(s.no||"")+(s.crew?" · "+s.crew:"")+" (not on the location list)"});});
  locs.sort((a,b)=>a.date.localeCompare(b.date)||a.j.name.localeCompare(b.j.name)||(a.p.n||0)-(b.p.n||0));
  /* crews from the rosters */
  const crews=[];rosters().filter(r=>inR(r.date)&&(!f.gf||r.gfKey===f.gf)&&(!f.prog||profProg(r.gfKey)===f.prog)).forEach(r=>{roNorm(r);(r.crews||[]).forEach((c,ci)=>{if(f.job&&c.jobId!==f.job)return;if(!f.job&&c.jobId){const cj=jobById(c.jobId);if(cj&&cj.test)return;}
    const ppl=(c.lead?[c.lead]:[]).concat(c.workers||[]).filter(w=>w&&w.name);const hrs=ppl.reduce((a,w)=>a+roNum(w.st)+roNum(w.ot)+roNum(w.dt),0);const eqh=(c.equip||[]).reduce((a,e)=>a+roNum(e.h),0);
    crews.push({date:r.date,gf:r.gfName,gfKey:r.gfKey,n:ci+1,lead:c.lead?c.lead.name:"",area:c.area||"",job:c.jobId?((jobById(c.jobId)||{}).name||""):"",people:ppl.length,names:ppl.map(w=>w.name).join(", "),hrs,equip:(c.equip||[]).map(roVehTxt).join(", "),eqh,weather:!!r.weather});});});
  crews.sort((a,b)=>a.date.localeCompare(b.date)||a.gf.localeCompare(b.gf)||a.n-b.n);
  /* by day */
  const days=[];for(let d=f.from;d<=f.to&&days.length<370;d=rpAddDays(d,1)){const sr=shRows.filter(r=>r.date===d),cr=crews.filter(c=>c.date===d);
    days.push({date:d,locs:locs.filter(l=>l.date===d).length,sheets:sr.length,value:sr.filter(r=>rpCharged(r.s)).reduce((a,r)=>a+(r.total||0),0),inc:sr.some(r=>r.incomplete&&rpCharged(r.s)),crews:cr.length,people:cr.reduce((a,c)=>a+c.people,0),hrs:cr.reduce((a,c)=>a+c.hrs,0),eqh:cr.reduce((a,c)=>a+c.eqh,0)});}
  /* long ranges: list only the days something happened */
  if(days.length>14)for(let i=days.length-1;i>=0;i--){const d=days[i];if(!d.locs&&!d.sheets&&!d.crews)days.splice(i,1);}
  const T={locs:locs.length,sheets:shRows.length,unitQty:units.reduce((a,u)=>a+u.qty,0),value:shRows.filter(r=>rpCharged(r.s)).reduce((a,r)=>a+(r.total||0),0),inc:shRows.some(r=>r.incomplete&&rpCharged(r.s)),charged:shRows.filter(r=>rpCharged(r.s)).length,crews:crews.length,people:new Set(crews.flatMap(c=>c.names?c.names.toLowerCase().split(", "):[])).size,hrs:crews.reduce((a,c)=>a+c.hrs,0),eqh:crews.reduce((a,c)=>a+c.eqh,0)};
  const progress=[...prog.values()].filter(g=>!f.gf||(g.j.gfKeys||[]).includes(f.gf)||allSh.some(s=>s.jobId===g.j.id&&rpSheetGf(s,f.gf))).map(g=>Object.assign(g,{sp:g.start/g.total,ep:g.end/g.total})).sort((a,b)=>a.j.name.localeCompare(b.j.name));
  return{f,priced,shRows,units,locs,crews,days,T,progress};}

function renderReports(){
  if(!S.rp)S.rp={f:{from:todayStr(),to:todayStr(),job:"",gf:"",prog:""},run:null};const showProg=!myProg()&&progList().length>1;const st=S.rp,f=st.f;
  const js=jobs().filter(j=>!j.test).sort((a,b)=>(a.archived===b.archived?0:a.archived?1:-1)||a.name.localeCompare(b.name));const gfs=rpGfs();
  const log=((S.index&&S.index.reportLog)||[]).slice().reverse();
  const stale=st.run&&JSON.stringify(st.run.f)!==JSON.stringify(f);
  main.innerHTML='<section class="jobhead"><div><h1>Daily Work Report</h1><div class="meta"><span>Locations completed, units and crews worked — by day, job or General Foreman</span></div></div><div class="acts"><button class="btn" type="button" id="rp-x"'+(st.run&&!stale?"":" disabled")+'>Export to Excel</button></div></section>'+
    '<div class="filters" style="flex-wrap:wrap;gap:8px;align-items:flex-end">'+
      '<label class="f" style="margin:0">From<input type="date" id="rp-from" value="'+esc(f.from)+'"></label><label class="f" style="margin:0">To<input type="date" id="rp-to" value="'+esc(f.to)+'"></label>'+
      (showProg?'<label class="f" style="margin:0;min-width:160px">Program<select id="rp-prog"><option value="">All programs</option>'+progList().map(p=>'<option value="'+esc(p.id)+'"'+(p.id===f.prog?" selected":"")+">"+esc(p.name)+"</option>").join("")+"</select></label>":"")+
      '<label class="f" style="margin:0;min-width:200px">Job<select id="rp-job"><option value="">All jobs</option>'+js.map(j=>'<option value="'+esc(j.id)+'"'+(j.id===f.job?" selected":"")+">"+esc(j.name)+(j.archived?" (closed)":"")+"</option>").join("")+"</select></label>"+
      '<label class="f" style="margin:0;min-width:200px">General Foreman<select id="rp-gf"><option value="">All General Foremen</option>'+gfs.map(g=>'<option value="'+esc(g.key)+'"'+(g.key===f.gf?" selected":"")+">"+esc(g.name)+"</option>").join("")+"</select></label>"+
      '<span style="display:flex;gap:6px;flex-wrap:wrap"><button class="btn sm" type="button" data-q="today">Today</button><button class="btn sm" type="button" data-q="yest">Yesterday</button><button class="btn sm" type="button" data-q="week">This week</button><button class="btn sm" type="button" data-q="lweek">Last week</button></span>'+
      '<button class="btn primary" type="button" id="rp-run">Run report</button></div>'+
    '<div id="rp-out">'+(st.run?rpHtml(st.run,stale):'<div class="empty"><b>Pick the dates and filters, then Run report</b>Each run is logged with who ran it and when.</div>')+"</div>"+
    '<h2 class="sec" style="margin-top:22px">Report history</h2><div class="tablebox"><table class="static"><thead><tr><th>Run</th><th>By</th><th>Action</th><th>Filters</th></tr></thead><tbody>'+
      (log.slice(0,50).map(e=>"<tr><td>"+esc(fmtT(e.at))+"</td><td>"+esc(e.by)+"</td><td>"+esc(e.action)+'</td><td class="wrapc sub">'+esc(e.filters)+"</td></tr>").join("")||'<tr><td colspan="4" class="sub">No reports run yet.</td></tr>')+"</tbody></table></div>";
  const g=id=>document.getElementById(id);
  const sync=()=>{f.from=g("rp-from").value||todayStr();f.to=g("rp-to").value||f.from;if(f.to<f.from){const t=f.from;f.from=f.to;f.to=t;}f.job=g("rp-job").value;f.gf=g("rp-gf").value;f.prog=g("rp-prog")?g("rp-prog").value:"";};
  ["rp-from","rp-to","rp-job","rp-gf","rp-prog"].filter(id=>g(id)).forEach(id=>g(id).onchange=()=>{sync();renderReports();});
  main.querySelectorAll("[data-q]").forEach(b=>b.onclick=()=>{const t=todayStr();const q=b.dataset.q;
    if(q==="today"){f.from=f.to=t;}else if(q==="yest"){f.from=f.to=rpAddDays(t,-1);}else if(q==="week"){f.from=rpWeekStart(t);f.to=t;}else{f.from=rpAddDays(rpWeekStart(t),-7);f.to=rpAddDays(f.from,6);}renderReports();});
  g("rp-run").onclick=async e=>{sync();if(rpAddDays(f.from,366)<=f.to){toast("Pick a range of one year or less.");return;}
    const at=new Date().toISOString();st.run=Object.assign(rpBuild(Object.assign({},f)),{at,by:S.me.name});renderReports();await rpLog("Ran report",f,at);};
  const x=g("rp-x");if(x)x.onclick=async()=>{const t=x.textContent;x.disabled=true;x.textContent="Exporting…";try{await rpExport(st.run);}catch(e){toast(errText(e),7000);}finally{x.disabled=false;x.textContent=t;}};
  main.querySelectorAll("[data-sheet]").forEach(tr=>{tr.style.cursor="pointer";tr.onclick=()=>{location.hash="sheet-"+tr.dataset.sheet;};});}

async function rpLog(action,f,at){if(!hasToken()||!S.canWrite)return;
  try{await commitIndex(ix=>{ix.reportLog=ix.reportLog||[];ix.reportLog.push({at:at||new Date().toISOString(),by:S.me.name,byKey:S.myKey,action,filters:rpFilterText(f)});if(ix.reportLog.length>500)ix.reportLog=ix.reportLog.slice(-500);},"Workflow: report run");
    if(S.view==="reports")renderReports();}catch(e){toast("The report ran, but the run couldn't be logged: "+errText(e),7000);}}

function rpHtml(R,stale){const T=R.T,P=R.priced;const mv=v=>money(v);
  const sec=(t,n)=>'<h2 class="sec" style="margin-top:18px">'+t+' <span class="sub">('+n+")</span></h2>";
  return(stale?'<div class="banner" style="margin:10px 0">The filters changed since this run. Run the report again to update it and to export.</div>':"")+
    '<p class="sub" style="margin:10px 0">Run by <b>'+esc(R.by)+"</b> · "+esc(fmtT(R.at))+" · "+esc(rpFilterText(R.f))+"</p>"+
    (()=>{const nd=rpSpan(R.f);const avg=nd?T.locs/nd:0;return'<section class="tiles">'+tile("Locations completed",String(T.locs),R.locs.length?"In this report":"None in this range",false)+
      (P?tile("Total amount charged",money(T.value),T.inc?"Some approved sheets can't be priced yet — left out":T.charged+" CM-approved sheet"+(T.charged===1?"":"s"),T.inc):tile("Total amount charged","—","Prices are hidden",false))+
      tile("Avg locations per day",avg.toLocaleString("en-US",{maximumFractionDigits:2}),T.locs+" location"+(T.locs===1?"":"s")+" ÷ "+nd+" day"+(nd===1?"":"s"),false);})()+"</section>"+
    (R.progress.length?sec("Job progress",R.progress.length)+'<p class="sub" style="margin:-4px 0 8px">Share of each job\u2019s locations complete before '+esc(fmtD(R.f.from))+" (start) and by the end of "+esc(fmtD(R.f.to))+" (end).</p>"+
      '<div class="tablebox"><table class="static"><thead><tr><th>Job</th><th class="num">Locations</th><th class="num">Start</th><th class="num">End</th><th class="num">Change</th><th style="width:28%">Progress</th></tr></thead><tbody>'+
      R.progress.map(g=>"<tr><td><b>"+esc(g.j.name)+'</b></td><td class="mono num">'+g.total+'</td><td class="mono num">'+rpPct(g.sp)+' <span class="sub">('+g.start+')</span></td><td class="mono num"><b>'+rpPct(g.ep)+'</b> <span class="sub">('+g.end+')</span></td><td class="mono num">'+(g.end>g.start?"+":"")+rpPct(g.ep-g.sp)+'</td><td>'+rpBar(g.sp,g.ep)+"</td></tr>").join("")+"</tbody></table></div>":"")+
    (R.days.length>1||R.f.from!==R.f.to&&R.days.length?sec("By day",R.days.length+" day"+(R.days.length===1?"":"s")+(R.days.length<1+Math.round((new Date(R.f.to)-new Date(R.f.from))/864e5)?" with work":""))+'<div class="tablebox"><table class="static"><thead><tr><th>Day</th><th class="num">Locations completed</th><th class="num">Unit sheets</th>'+(P?'<th class="num">Amount charged</th>':"")+'<th class="num">Crews</th><th class="num">People</th><th class="num">Labor hrs</th><th class="num">Equip hrs</th></tr></thead><tbody>'+
      R.days.map(d=>"<tr><td>"+esc(roDay(d.date))+'</td><td class="mono num">'+d.locs+'</td><td class="mono num">'+d.sheets+"</td>"+(P?'<td class="mono num">'+mv(d.value)+(d.inc?" *":"")+"</td>":"")+'<td class="mono num">'+d.crews+'</td><td class="mono num">'+d.people+'</td><td class="mono num">'+fmtN(d.hrs)+'</td><td class="mono num">'+fmtN(d.eqh)+"</td></tr>").join("")+"</tbody></table></div>":"")+
    sec("Locations completed",R.locs.length)+'<div class="tablebox"><table class="static"><thead><tr><th>Completed</th><th>Job</th><th>Location</th><th>Town</th><th>Marked by</th></tr></thead><tbody>'+
      (R.locs.map(l=>"<tr><td>"+esc(fmtD(l.date))+"</td><td>"+esc(l.j.name)+'</td><td class="wrapc">'+(l.p.n!==""&&l.p.n!=null?'<span class="mono sub">#'+esc(l.p.n)+"</span> ":"")+esc(l.p.esPole?poleLabel(l.p):l.p.street)+"</td><td>"+esc(l.p.town||"")+"</td><td>"+esc(l.by)+"</td></tr>").join("")||'<tr><td colspan="5" class="sub">No locations completed in this range.</td></tr>')+"</tbody></table></div>"+
    sec("Units",R.units.length+" unit types")+'<div class="tablebox"><table class="static"><thead><tr><th>Job</th><th>Work type</th><th>Unit</th><th class="num">Qty</th><th class="num">Sheets</th>'+(P?'<th class="num">Value</th>':"")+"</tr></thead><tbody>"+
      (R.units.map(u=>"<tr><td>"+esc(u.job)+"</td><td>"+esc(u.workType)+'</td><td class="wrapc"><b>'+esc(u.item)+'</b></td><td class="mono num">'+fmtN(u.qty)+'</td><td class="mono num">'+u.sheets.size+"</td>"+(P?'<td class="mono num">'+(u.miss?'<span class="late">Not priced</span>':mv(u.ext))+"</td>":"")+"</tr>").join("")||'<tr><td colspan="6" class="sub">No unit sheets with a work date in this range.</td></tr>')+"</tbody></table></div>"+
    (R.shRows.length?'<details style="margin-top:8px"><summary>Unit sheets ('+R.shRows.length+")</summary>"+'<div class="tablebox"><table class="static"><thead><tr><th>Sheet</th><th>Work date</th><th>Job</th><th>Location</th><th>Crew</th><th>Status</th><th>Units</th>'+(P?'<th class="num">Value</th>':"")+"</tr></thead><tbody>"+
      R.shRows.map(r=>'<tr tabindex="0" data-sheet="'+esc(r.s.id)+'"><td class="mono"><b>'+esc(r.s.no||"")+"</b></td><td>"+esc(fmtD(r.date))+"</td><td>"+esc(r.j.name)+'</td><td class="wrapc">'+esc(r.loc)+"</td><td>"+esc(r.s.crew||"")+"</td><td>"+esc(ST_LABEL[r.s.status]||r.s.status||"")+'</td><td class="wrapc sub">'+esc(r.units)+"</td>"+(P?'<td class="mono num">'+(r.incomplete?'<span class="late">Not priced</span>':mv(r.total))+"</td>":"")+"</tr>").join("")+"</tbody></table></div></details>":"")+
    sec("Crews worked",R.crews.length)+'<div class="tablebox"><table class="static"><thead><tr><th>Day</th><th>General Foreman</th><th>Crew</th><th>Area</th><th>Job</th><th class="num">People</th><th class="num">Labor hrs</th><th>Equipment</th><th class="num">Equip hrs</th></tr></thead><tbody>'+
      (R.crews.map(c=>"<tr><td>"+esc(fmtD(c.date))+(c.weather?' <span class="chip c-sch">Weather</span>':"")+"</td><td>"+esc(c.gf)+"</td><td>Crew "+c.n+(c.lead?" — "+esc(c.lead):"")+"</td><td>"+esc(c.area)+"</td><td>"+esc(c.job||"—")+'</td><td class="mono num">'+c.people+'</td><td class="mono num">'+fmtN(c.hrs)+'</td><td class="wrapc sub">'+esc(c.equip||"—")+'</td><td class="mono num">'+fmtN(c.eqh)+"</td></tr>").join("")||'<tr><td colspan="9" class="sub">No crews on the rosters in this range.</td></tr>')+"</tbody></table></div>";}

async function rpExport(R){if(!R)return;const P=R.priced&&!S.hidePrices;const n=v=>v==null||!isFinite(v)?"":Math.round(v*100)/100;
  const stampRows=[["Daily Work Report",""],["Run by",R.by],["Run at",fmtT(R.at)],["Exported by",S.me.name],["Exported at",fmtT(new Date().toISOString())],["Dates",R.f.from===R.f.to?fmtD(R.f.from):fmtD(R.f.from)+" – "+fmtD(R.f.to)],
    ["Job",R.f.job?((jobById(R.f.job)||{}).name||""):"All jobs"],["General Foreman",R.f.gf?((rpGfs().find(g=>g.key===R.f.gf)||{}).name||""):"All General Foremen"],["",""],
    ["Locations completed",R.T.locs],["Days in report",rpSpan(R.f)],["Avg locations per day",Math.round(R.T.locs/rpSpan(R.f)*100)/100],["Unit sheets",R.T.sheets],["Units entered",R.T.unitQty]].concat(P?[["Total amount charged (USD)",n(R.T.value)],["Counts","Unit sheets approved by the CM (Ready to bill or Invoiced), by work date"]].concat(R.T.inc?[["Note","Some approved unit sheets can't be priced yet; they are left out of the amount."]]:[]):[])
    .concat([["Crews worked",R.T.crews],["People",R.T.people],["Labor hours",R.T.hrs],["Equipment hours",R.T.eqh],["",""],["Source","Linewise © 2026 LINEWISE L.L.C. · Licensed to P&G Power Co."]]);
  const book=[{name:"Summary",rows:stampRows},
    {name:"By Day",rows:[["Day","Locations completed","Unit sheets"].concat(P?["Amount charged (USD)"]:[],["Crews","People","Labor hrs","Equipment hrs"])].concat(R.days.map(d=>[fmtD(d.date),d.locs,d.sheets].concat(P?[n(d.value)]:[],[d.crews,d.people,d.hrs,d.eqh])))},
    {name:"Job Progress",rows:[["Job","Locations","Complete at start","Start %","Complete at end","End %","Change (points)"]].concat(R.progress.map(g=>[g.j.name,g.total,g.start,Math.round(g.sp*1000)/10,g.end,Math.round(g.ep*1000)/10,Math.round((g.ep-g.sp)*1000)/10]))},
    {name:"Locations Completed",rows:[["Completed","Job","Loc #","Street","ES pole","Ticket","Town","Marked by"]].concat(R.locs.map(l=>[fmtD(l.date),l.j.name,l.p.n==null?"":l.p.n,l.p.street||"",l.p.esPole||"",l.p.ticket||"",l.p.town||"",l.by]))},
    {name:"Units",rows:[["Job","Work type","Unit","Qty","Sheets"].concat(P?["Value (USD)"]:[])].concat(R.units.map(u=>[u.job,u.workType||"",u.item,u.qty,u.sheets.size].concat(P?[u.miss?"Not priced":n(u.ext)]:[])))},
    {name:"Unit Sheets",rows:[["Sheet","Work date","Job","Location","Crew","Status","Units"].concat(P?["Value (USD)"]:[])].concat(R.shRows.map(r=>[r.s.no||"",fmtD(r.date),r.j.name,r.loc,r.s.crew||"",ST_LABEL[r.s.status]||r.s.status||"",r.units].concat(P?[r.incomplete?"Not priced":n(r.total)]:[])))},
    {name:"Crews",rows:[["Day","General Foreman","Crew","Lead Lineman","Area","Job","Weather day","People","Names","Labor hrs","Equipment","Equipment hrs"]].concat(R.crews.map(c=>[fmtD(c.date),c.gf,"Crew "+c.n,c.lead,c.area,c.job,c.weather?"Yes":"",c.people,c.names,c.hrs,c.equip,c.eqh]))}];
  const bytes=await xbBook(book);const tag=R.f.from===R.f.to?R.f.from:R.f.from+" to "+R.f.to;
  download(new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),"Daily Work Report "+tag+".xlsx");
  await rpLog("Exported to Excel",R.f);}
