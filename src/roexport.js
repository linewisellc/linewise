/* ---------- Roster export (Admin + Construction Manager): one day or a whole week of daily rosters → Excel workbook ---------- */
const canRoExport=()=>["admin","gf"].includes(role());
const RO_FORMATS=[{id:"linewise",name:"Linewise roster (Excel)"}];
function roExportRows(list,week,days){
  const people=[],equip=[];const tot={rosters:list.length,crews:0,st:0,ot:0,dt:0,eqh:0,wx:0};const ppl=new Set(),units=new Set();
  list.forEach(r=>{roNorm(r);const crews=r.crews||[];const supArea=(crews.find(c=>c.area)||{}).area||"";const supJ=crews.map(c=>c.jobId).find(Boolean)||"";
    const jn=id=>{const j=id?jobById(id):null;return j?j.name+(isTeJob(j)?" (T&E)":isRoJob(j)?" (roster only)":""):"";};
    const wx=r.weather?"Yes":"";if(r.weather)tot.wx++;tot.crews+=crews.length;
    const addP=(w,crew,pos,area,job)=>{if(!w||!w.name)return;const st=roNum(w.st),ot=roNum(w.ot),dt=roNum(w.dt);tot.st+=st;tot.ot+=ot;tot.dt+=dt;ppl.add(w.name.toLowerCase());
      people.push({date:r.date,gf:r.gfName,crew,pos,name:w.name,cls:w.role||"",area,job,st,ot,dt,wx});};
    const addE=(e,crew,area,job)=>{if(!e||!e.desc)return;const h=roNum(e.h);tot.eqh+=h;units.add(teNorm(e.desc)+"#"+(e.unitNo||""));
      equip.push([fmtD(r.date),roDay(r.date).slice(0,3),r.gfName,crew,e.desc,e.unitNo||"",(e.items||[]).filter(Boolean).join(" + "),area,job,h,wx]);};
    addP(r.gf,"Supervision","General Foreman",supArea,jn(supJ));addP(r.foreman,"Supervision","Foreman",supArea,jn(supJ));
    (r.gfEquip||[]).forEach(e=>addE(e,"General Foreman vehicle",supArea,jn(supJ)));(r.fmEquip||[]).forEach(e=>addE(e,"Foreman vehicle",supArea,jn(supJ)));
    crews.forEach((c,ci)=>{const cn="Crew "+(ci+1);addP(c.lead,cn,"Lead Lineman",c.area||"",jn(c.jobId));(c.workers||[]).forEach(w=>addP(w,cn,"Crew member",c.area||"",jn(c.jobId)));(c.equip||[]).forEach(e=>addE(e,cn,c.area||"",jn(c.jobId)));});});
  tot.people=ppl.size;tot.units=units.size;
  const P=[["Date","Day","General Foreman","Crew","Position","Name","Classification","Work area","Job","ST","OT","DT","Total hrs","Weather day"]].concat(people.map(p=>[fmtD(p.date),roDay(p.date).slice(0,3),p.gf,p.crew,p.pos,p.name,p.cls,p.area,p.job,p.st,p.ot,p.dt,p.st+p.ot+p.dt,p.wx]));
  const E=[["Date","Day","General Foreman","Assigned to","Equipment","Unit #","Rate item","Work area","Job","Hours","Weather day"]].concat(equip);
  let Wk=null;
  if(week){const m=new Map();people.forEach(p=>{const k=p.gf+"|"+p.name.toLowerCase();const x=m.get(k)||{gf:p.gf,name:p.name,cls:p.cls,pos:p.pos,d:days.map(()=>0),st:0,ot:0,dt:0,n:new Set()};
      const i=days.indexOf(p.date);if(i>=0)x.d[i]+=p.st+p.ot+p.dt;x.st+=p.st;x.ot+=p.ot;x.dt+=p.dt;if(p.st+p.ot+p.dt>0)x.n.add(p.date);m.set(k,x);});
    const ord={"General Foreman":0,"Foreman":1,"Lead Lineman":2,"Crew member":3};
    Wk=[["General Foreman","Name","Classification"].concat(days.map(d=>roDay(d)),["ST","OT","DT","Total hrs","Days worked"])].concat([...m.values()].sort((a,b)=>a.gf.localeCompare(b.gf)||ord[a.pos]-ord[b.pos]||a.name.localeCompare(b.name)).map(x=>[x.gf,x.name,x.cls].concat(x.d,[x.st,x.ot,x.dt,x.st+x.ot+x.dt,x.n.size])));}
  return{P,E,Wk,tot};}
async function roExport(o){
  const days=o.week?roWeekDays(weekMon(o.day)):[o.day];
  const list=rosters().filter(r=>days.includes(r.date)&&(!o.gf||r.gfKey===o.gf)).sort((a,b)=>a.date.localeCompare(b.date)||a.gfName.localeCompare(b.gfName));
  if(!list.length)throw new Error("No rosters for "+(o.week?"the week of "+fmtD(days[0]):roDay(o.day))+(o.gf?" for "+roGfName(o.gf):"")+".");
  const R=roExportRows(list,o.week,days);const T=R.tot;const gfN=o.gf?roGfName(o.gf):"";
  const range=o.week?fmtD(days[0])+" – "+fmtD(days[days.length-1]):roDay(o.day);
  const sum=[[o.week?"Weekly Roster":"Daily Roster",""],["Dates",range],["General Foreman",gfN||"All General Foremen"],["Exported by",S.me.name],["Exported at",fmtT(new Date().toISOString())],["",""],
    ["Rosters",T.rosters],["Crews",T.crews],["People",T.people],["ST hours",T.st],["OT hours",T.ot],["DT hours",T.dt],["Total labor hours",T.st+T.ot+T.dt],["Equipment units",T.units],["Equipment hours",T.eqh],["Inclement Weather Days",T.wx],["",""],
    ["Includes","General Foremen, Foremen and every crew member on the saved daily rosters"],["Source","Linewise © 2026 LINEWISE L.L.C. · Licensed to P&G Power Co."]];
  const book=[{name:"Summary",rows:sum},{name:"Roster",rows:R.P}].concat(R.Wk?[{name:"Weekly Hours",rows:R.Wk}]:[],[{name:"Equipment",rows:R.E}]);
  const bytes=await xbBook(book);
  const fname=("Rosters "+(o.week?"week of "+days[0]:o.day)+(gfN?" - "+gfN:"")).replace(/[\\/:*?"<>|]+/g," ")+".xlsx";
  download(new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),fname);
  return{fname,T};}
function openRosterExport(o){o=o||{};if(!canRoExport())return;
  const day=o.day||S.roDay||todayStr();const ws=weekMon(day);const wd=roWeekDays(ws);
  const gfs=()=>{const m=new Map();rosters().filter(r=>wd.includes(r.date)).forEach(r=>m.set(r.gfKey,r.gfName));return[...m.entries()].sort((a,b)=>a[1].localeCompare(b[1]));};
  const g=gfs();
  const m=modal("Export rosters",
    '<fieldset><legend>Range</legend><label class="chk"><input type="radio" name="rx-r" value="day"'+(o.week?"":" checked")+'> <b>One day</b> — '+esc(roDay(day))+'</label><label class="chk"><input type="radio" name="rx-r" value="week"'+(o.week?" checked":"")+'> <b>Whole week</b> — '+esc(fmtD(ws))+" – "+esc(fmtD(wd[wd.length-1]))+"</label></fieldset>"+
    '<label class="f" for="rx-gf">General Foreman<select id="rx-gf"><option value="">All General Foremen</option>'+g.map(([k,n])=>'<option value="'+esc(k)+'"'+(k===o.gf?" selected":"")+">"+esc(n)+"</option>").join("")+"</select></label>"+
    '<label class="f" for="rx-fmt">Format<select id="rx-fmt">'+RO_FORMATS.map(f=>'<option value="'+f.id+'">'+esc(f.name)+"</option>").join("")+"</select></label>"+
    '<p class="sub" style="margin:4px 0 0">Tabs: Summary, Roster (every person with hours), '+'Weekly Hours (week only) and Equipment. Customer formats for Eversource, NIPSCO and DTE are added once their templates are loaded.</p><p class="sub" id="rx-n" style="margin:6px 0 0"></p>',
    '<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="rx-go">Export to Excel</button>');
  const cur=()=>({day,week:m.querySelector('input[name="rx-r"]:checked').value==="week",gf:m.querySelector("#rx-gf").value});
  const cnt=()=>{const c=cur();const ds=c.week?wd:[day];const n=rosters().filter(r=>ds.includes(r.date)&&(!c.gf||r.gfKey===c.gf)).length;m.querySelector("#rx-n").textContent=n+" roster"+(n===1?"":"s")+" in this export";m.querySelector("#rx-go").disabled=!n;};
  m.querySelectorAll('input[name="rx-r"]').forEach(x=>x.onchange=cnt);m.querySelector("#rx-gf").onchange=cnt;cnt();
  m.querySelector("#rx-go").onclick=e=>busyRun(e.target,m,async()=>{const r=await roExport(cur());closeOverlay();toast("Exported "+r.T.rosters+" roster"+(r.T.rosters===1?"":"s")+": "+r.fname,6000);});}
