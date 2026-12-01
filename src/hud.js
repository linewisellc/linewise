/* ---------- Field HUD on the Overview (admin, billing, CM): crews, people and equipment by work area for a day, from the GFs' daily rosters ---------- */
const WORK_AREAS_DEFAULT=["Western Mass","Boston North","Boston South","New Hampshire","Pittsburg","CT"];
const workAreas=()=>((S.index&&S.index.workAreas)||WORK_AREAS_DEFAULT).slice();
const canHud=()=>["admin","approver","gf"].includes(role());
const HUD_DUE_HOUR=9;  /* a GF's roster counts as missing from 9:00 AM that day */
/* equipment type from the unit's name and rate item */
function eqType(e){const s=(String(e.desc||"")+" "+(e.items||[]).join(" ")).toLowerCase();
  if(/bucket/.test(s))return"Bucket trucks";if(/digger|derrick/.test(s))return"Digger derricks";if(/trailer/.test(s))return"Trailers";
  if(/pick ?up|pickup|chevy|silverado|1500|2500|3500|f-?150|f-?250|f-?350|ram\b/.test(s))return"Pickups";return"Other equipment";}
const EQ_TYPES=["Bucket trucks","Digger derricks","Pickups","Trailers","Other equipment"];
/* GFs expected to send a roster: anyone assigned to an active job */
function hudExpected(){const p=(S.index&&S.index.profiles)||{};const ks=new Set();allJobs().filter(j=>!j.archived&&!j.test).forEach(j=>(j.gfKeys||[]).forEach(k=>{if(p[k]&&p[k].role==="crew")ks.add(k);}));
  return[...ks].map(k=>({key:k,name:p[k].name})).sort((a,b)=>a.name.localeCompare(b.name));}
/* is a missing roster on this date worth flagging? weekdays of the current week only, and today only from 9 AM */
function hudDue(date){const today=todayStr();if(date>today)return false;const dow=new Date(date+"T12:00:00").getDay();if(dow===0||dow===6)return false;
  if(date<weekMon(today))return false;if(date===today&&new Date().getHours()<HUD_DUE_HOUR)return false;return true;}
function hudDay(date){const list=rosters().filter(r=>r.date===date);const A=new Map();
  const get=a=>{const k=a||"Area not set";if(!A.has(k))A.set(k,{area:k,crews:0,people:new Set(),eq:new Map(),gfs:new Set(),wx:0,jobs:new Set()});return A.get(k);};
  list.forEach(r=>{roNorm(r);const crews=r.crews||[];const supA=(crews.find(c=>c.area)||{}).area||"";
    const sa=get(supA);sa.gfs.add(r.gfName);if(r.weather)sa.wx++;[r.gf,r.foreman].forEach(w=>{if(w&&w.name)sa.people.add(w.name.toLowerCase());});
    (r.gfEquip||[]).concat(r.fmEquip||[]).forEach(e=>sa.eq.set(eqType(e)+"|"+e.desc+"#"+(e.unitNo||""),e));
    crews.forEach(c=>{const a=get(c.area);a.crews++;a.gfs.add(r.gfName);if(c.jobId){const j=jobById(c.jobId);if(j)a.jobs.add(j.name);}
      [c.lead].concat(c.workers||[]).forEach(w=>{if(w&&w.name)a.people.add(w.name.toLowerCase());});(c.equip||[]).forEach(e=>a.eq.set(eqType(e)+"|"+e.desc+"#"+(e.unitNo||""),e));});});
  const areas=[...A.values()].map(a=>{const by={};EQ_TYPES.forEach(t=>by[t]=0);[...a.eq.keys()].forEach(k=>{by[k.split("|")[0]]++;});return Object.assign(a,{nPeople:a.people.size,nEq:a.eq.size,by});})
    .sort((x,y)=>(x.area==="Area not set")-(y.area==="Area not set")||y.crews-x.crews||x.area.localeCompare(y.area));
  const exp=hudExpected();const sent=new Set(list.map(r=>r.gfKey));const missing=hudDue(date)?exp.filter(g=>!sent.has(g.key)):[];
  return{list,areas,exp,missing,sent,crews:areas.reduce((s,a)=>s+a.crews,0),people:areas.reduce((s,a)=>s+a.nPeople,0),eq:areas.reduce((s,a)=>s+a.nEq,0),wx:list.filter(r=>r.weather).length};}
function hudWeekMissing(){const today=todayStr();const out=[];const exp=hudExpected();
  roWeekDays(weekMon(today)).filter(d=>d<today&&hudDue(d)).forEach(d=>{const sent=new Set(rosters().filter(r=>r.date===d).map(r=>r.gfKey));exp.forEach(g=>{if(!sent.has(g.key))out.push({date:d,name:g.name,key:g.key});});});return out;}
function hudHtml(){if(!canHud())return"";const date=S.hudDate||todayStr();const h=hudDay(date);const isToday=date===todayStr();
  const before9=isToday&&new Date().getHours()<HUD_DUE_HOUR;const wk=hudWeekMissing();
  return'<section class="hud" aria-label="Field HUD"><div class="hud-h"><h2 class="sec" style="margin:0">Field HUD</h2><label class="sub hud-d">Day <input type="date" id="hud-date" value="'+esc(date)+'" max="'+todayStr()+'"></label>'+
      (isToday?"":'<button class="btn sm" type="button" id="hud-today">Today</button>')+(isAdmin()?'<button class="btn sm" type="button" id="hud-areas">Work areas</button>':"")+'<span class="sub">From the General Foremen\'s daily rosters · '+esc(roDay(date))+"</span></div>"+
    '<section class="tiles">'+tile("Crews working",h.crews,h.list.length+" roster"+(h.list.length===1?"":"s")+" in"+(h.wx?" · "+h.wx+" weather day"+(h.wx===1?"":"s"):""),false)+tile("People",h.people,"On the rosters",false)+tile("Equipment out",h.eq,EQ_TYPES.filter(t=>h.areas.some(a=>a.by[t])).map(t=>h.areas.reduce((s,a)=>s+a.by[t],0)+" "+t.toLowerCase()).join(" · ")||"None on the rosters",false)+
      tile("Rosters in",h.sent.size+" / "+h.exp.length,h.missing.length?h.missing.length+" missing":before9?"Due by 9:00 AM":"All in",h.missing.length>0)+"</section>"+
    (h.missing.length?'<div class="banner bad">'+h.missing.map(g=>"<div><b>"+esc(g.name)+"</b> did not do a roster "+(isToday?"today":"on "+esc(roDay(date)))+".</div>").join("")+"</div>":"")+
    (h.areas.length?'<div class="tablebox"><table class="static"><thead><tr><th>Work area</th><th class="num">Crews</th><th class="num">People</th>'+EQ_TYPES.map(t=>'<th class="num">'+esc(t)+"</th>").join("")+'<th class="num">Equipment total</th><th>General Foremen</th><th>T&amp;E jobs</th></tr></thead><tbody>'+
      h.areas.map(a=>"<tr"+(a.area==="Area not set"?' class="removed"':"")+"><td><b>"+esc(a.area)+"</b>"+(a.wx?' <span class="chip c-sch">Weather</span>':"")+'</td><td class="mono num">'+a.crews+'</td><td class="mono num">'+a.nPeople+"</td>"+EQ_TYPES.map(t=>'<td class="mono num">'+(a.by[t]||"")+"</td>").join("")+'<td class="mono num"><b>'+a.nEq+"</b></td><td>"+esc([...a.gfs].join(", "))+'</td><td class="sub">'+esc([...a.jobs].join(", "))+"</td></tr>").join("")+
      '</tbody><tfoot><tr><td><b>Total</b></td><td class="mono num"><b>'+h.crews+'</b></td><td class="mono num"><b>'+h.people+"</b></td>"+EQ_TYPES.map(t=>'<td class="mono num"><b>'+(h.areas.reduce((s,a)=>s+a.by[t],0)||"")+"</b></td>").join("")+'<td class="mono num"><b>'+h.eq+"</b></td><td></td><td></td></tr></tfoot></table></div>"
      :'<div class="empty"><b>No rosters for '+esc(roDay(date))+"</b>"+(before9?"Rosters are due by 9:00 AM.":"Crews show here once the General Foremen send their daily rosters.")+"</div>")+
    (wk.length?'<p class="sub" style="margin:6px 0 0"><b>Missing earlier this week:</b> '+wk.map(m=>esc(m.name)+" ("+esc(roDay(m.date))+")").join(", ")+"</p>":"")+
    (h.areas.some(a=>a.area==="Area not set")?'<p class="sub" style="margin:4px 0 0">"Area not set" = rosters saved before work areas were added. Opening and saving them asks for the area.</p>':"")+
    '<p class="sub" style="margin:4px 0 0">GF and Foreman vehicles count in the area of the roster\'s first crew. People and equipment are counted once per day per area.</p></section>';}
function bindHud(){const d=document.getElementById("hud-date");if(!d)return;d.onchange=()=>{S.hudDate=d.value||todayStr();renderOverview();};
  const t=document.getElementById("hud-today");if(t)t.onclick=()=>{S.hudDate="";renderOverview();};
  const a=document.getElementById("hud-areas");if(a)a.onclick=openWorkAreas;}
function openWorkAreas(){if(!isAdmin())return;const m=modal("Work areas",'<p class="sub" style="margin:0 0 8px">The areas a General Foreman can pick for each crew on the daily roster. One per line. Removing one here doesn\'t change rosters already saved.</p><label class="f wide">Work areas<textarea id="wa-t" rows="8">'+esc(workAreas().join("\n"))+"</textarea></label>",'<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="wa-go">Save</button>');
  m.querySelector("#wa-go").onclick=e=>busyRun(e.target,m,async()=>{const L=[...new Set(m.querySelector("#wa-t").value.split("\n").map(s=>s.trim()).filter(Boolean))];if(!L.length)throw new Error("Keep at least one work area.");if(!canSave())return;
    await commitIndex(ix=>{ix.workAreas=L;},"Workflow: work areas");closeOverlay();refresh();toast("Work areas saved");});}
