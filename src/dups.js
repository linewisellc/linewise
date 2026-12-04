/* ---------- One set of units per location: a unit counts once at a location, however many sheets the location has ---------- */
const dupLocKey=s=>s.poleId?"p:"+s.poleId:"t:"+String(s.poleText||"").trim().toLowerCase();
const dupUnitSheets=jobId=>allSheets().filter(s=>!isTe(s)&&s.jobId===jobId&&(s.poleId||String(s.poleText||"").trim()));
/* units on `lines` that another sheet for the same location already has */
function dupUnitsFor(jobId,loc,lines,excludeId){const k=dupLocKey(loc);const out=[];
  dupUnitSheets(jobId).filter(s=>s.id!==excludeId&&dupLocKey(s)===k).forEach(s=>(s.lines||[]).forEach(l=>{if((lines||[]).some(x=>x.key===l.key)&&!out.some(o=>o.key===l.key))out.push({key:l.key,no:s.no||""});}));
  return out;}
function dupErr(jobId,loc,lines,excludeId){const d=dupUnitsFor(jobId,loc,lines,excludeId);if(!d.length)return"";const pid=progOf(jobById(jobId));
  return"Each unit counts once per location. Already on another sheet for this location: "+d.map(x=>unitInfo(x.key,pid).item+" ("+x.no+")").join(", ")+". Remove "+(d.length===1?"it":"them")+" from this sheet.";}
const dupOrder=(a,b)=>String(b.workDate||"").localeCompare(String(a.workDate||""))||String(b.no||"").localeCompare(String(a.no||""));
/* the clean-up plan for a job: at each location, invoiced sheets keep their units (they are billed), then the newest sheet keeps its units,
   and each older sheet keeps only units no newer sheet has. Sheets are kept; only repeated unit lines come off. */
function dupPlan(j){const groups=new Map();dupUnitSheets(j.id).forEach(s=>{const k=dupLocKey(s);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(s);});
  const out=[];groups.forEach(list=>{if(list.length<2)return;
    const ord=list.filter(s=>s.status===ST.INV).sort(dupOrder).concat(list.filter(s=>s.status!==ST.INV).sort(dupOrder));
    const seen=new Map();const changes=[];
    ord.forEach(s=>{const rm=[],keep=[];(s.lines||[]).forEach(l=>{if(seen.has(l.key))rm.push(Object.assign({},l,{keptOn:seen.get(l.key)}));else{keep.push(l);seen.set(l.key,s.no||"");}});
      if(rm.length)changes.push({s,rm,keep,value:can.seePrice()?priceSheet(Object.assign({},s,{lines:rm})).total:null});});
    /* a sheet with no units where another sheet at the location has them was entered twice: it needs no CM signature */
    const holder=l=>ord.filter(x=>x!==l&&(x.lines||[]).length);
    ord.forEach(x=>{if(x.status===ST.DUP||x.status===ST.INV)return;const c=changes.find(y=>y.s.id===x.id);const left=c?c.keep:(x.lines||[]);if(left.length)return;const h=holder(x).filter(y=>!(changes.find(z=>z.s.id===y.id)&&!changes.find(z=>z.s.id===y.id).keep.length));if(!h.length)return;
      if(c)c.dupOf=h.map(y=>y.no).join(", ");else changes.push({s:x,rm:[],keep:[],value:0,dupOf:h.map(y=>y.no).join(", ")});});
    if(changes.length)out.push({loc:list[0],sheets:ord,changes});});
  return out;}
function dupBanner(j){if(!isAdmin()||j.archived)return"";const p=dupPlan(j);if(!p.length)return"";
  const val=p.reduce((a,g)=>a+g.changes.reduce((b,c)=>b+(c.value||0),0),0);const n=p.reduce((a,g)=>a+g.changes.length,0);
  return'<div class="banner" style="display:flex;justify-content:space-between;align-items:center;gap:12px"><span><b>'+p.length+" location"+(p.length===1?"":"s")+"</b> have the same units on more than one sheet ("+n+" sheet"+(n===1?"":"s")+" to trim"+(val?", "+money(val)+" counted twice":"")+'). Each unit should count once per location.</span><button class="btn sm primary" type="button" id="jb-dups">Fix duplicate units</button></div>';}
function openDupFix(j){const plan=dupPlan(j);if(!plan.length){toast("No duplicate units on this job.");return;}const pid=progOf(j);
  const locName=s=>{const p=s.poleId?poleById(j,s.poleId):null;return p?"#"+p.n+" "+poleLabel(p):(s.poleText||"Location not on the list");};
  const body='<p class="sub" style="margin:0 0 10px">At each location below, the <b>newest sheet keeps its units</b>. Older sheets keep only units the newer sheets don’t have. Invoiced sheets are never changed: their units stay, and the repeats come off the other sheets. Every sheet is kept, and each change is written to the sheet’s history. A trimmed sheet that was Ready to bill goes back to <b>Awaiting CM signature</b> so the CM can check its units. A sheet left with no units is marked <b>Entered twice</b>: it needs no CM signature and is never billed.</p>'+
    plan.map(g=>'<div class="sec-h" style="margin:14px 0 6px">'+esc(locName(g.loc))+'</div><div class="tablebox"><table class="static"><thead><tr><th>Sheet</th><th>Work date</th><th>Status</th><th>Keeps</th><th>Comes off (already on)</th>'+(can.seePrice()?'<th class="num">Removed</th>':"")+"</tr></thead><tbody>"+
      g.sheets.map(s=>{const c=g.changes.find(x=>x.s.id===s.id);return'<tr><td class="mono"><b>'+esc(s.no||"")+"</b></td><td>"+esc(fmtD(s.workDate))+"</td><td>"+esc(ST_LABEL[s.status]||s.status)+'</td><td class="wrapc sub">'+esc((c?c.keep:(s.lines||[])).map(l=>unitInfo(l.key,pid).item+" × "+fmtN(l.qty)).join(", ")||"— none —")+'</td><td class="wrapc">'+(c?esc(c.rm.map(l=>unitInfo(l.key,pid).item+" × "+fmtN(l.qty)+" ("+l.keptOn+")").join(", "))+(c.dupOf&&!c.keep.length?'<div class="sub">\u2192 Entered twice (units on '+esc(c.dupOf)+")</div>":""):'<span class="sub">nothing</span>')+"</td>"+(can.seePrice()?'<td class="mono num">'+(c?(c.value==null?"—":money(c.value)):"")+"</td>":"")+"</tr>";}).join("")+"</tbody></table></div>").join("");
  const m=modal("Fix duplicate units — "+j.name,body,'<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="dx-go">Apply to '+plan.reduce((a,g)=>a+g.changes.length,0)+" sheets</button>","wide");
  m.querySelector("#dx-go").onclick=e=>busyRun(e.target,m,async()=>{if(!canSave())return;let n=0,skip=[];
    for(const g of plan)for(const c of g.changes){if(c.s.status===ST.INV){skip.push(c.s.no);continue;}const rmKeys=new Set(c.rm.map(l=>l.key));
      const ok=await commitDoc(c.s.id,x=>{if(x.status===ST.INV)throw new Error((x.no||"This sheet")+" was invoiced meanwhile; nothing changed on it.");x.lines=(x.lines||[]).filter(l=>!rmKeys.has(l.key));if(!x.lines.length&&c.dupOf){toDup(x,c.dupOf);return;}if(isReady(x)){x.status=ST.SUB;x.gfAt="";x.gfBy="";x.gfSig=null;x.billAt="";x.billBy="";x.submittedAt=new Date().toISOString();}},
        (c.dupOf&&c.keep.length===0?"Marked Entered twice (units on "+c.dupOf+"); no CM signature needed. ":isReady(c.s)?"Sent back to Awaiting CM signature. ":"")+(c.rm.length?"Duplicate units removed — each unit counts once per location: ":"")+c.rm.map(l=>unitInfo(l.key,pid).item+" × "+fmtN(l.qty)+" (kept on "+l.keptOn+")").join(", "),true);if(ok)n++;}
    closeOverlay();refresh();toast(n+" sheet"+(n===1?"":"s")+" trimmed. Each unit now counts once per location."+(skip.length?" Skipped (invoiced): "+skip.join(", "):""),8000);});}

/* admin: move every unit on a sheet to another sheet at the same location (that sheet's units for the same unit are replaced); this sheet is left empty.
   Either sheet that was Ready to bill goes back to Awaiting CM signature. */
const resetToCm=x=>{if(isReady(x)){x.status=ST.SUB;x.gfAt="";x.gfBy="";x.gfSig=null;x.billAt="";x.billBy="";x.submittedAt=new Date().toISOString();}};
async function moveUnits(src,tgt,why){const pid=sheetProg(src);const L=(src.lines||[]).map(l=>Object.assign({},l));const txt=L.map(l=>unitInfo(l.key,pid).item+" × "+fmtN(l.qty)).join(", ");
  const ok1=await commitDoc(tgt.id,x=>{if(x.status===ST.INV)throw new Error((x.no||"That sheet")+" is invoiced.");const keep=(x.lines||[]).filter(l=>!L.some(m=>m.key===l.key));x.lines=keep.concat(L);if(!x.lines.length)return;if(x.status===ST.DUP){x.status=ST.SUB;x.dupOf="";x.submittedAt=new Date().toISOString();}resetToCm(x);},"Units moved here from "+src.no+(why?" ("+why+")":"")+": "+txt,true);
  if(!ok1)return false;
  return await commitDoc(src.id,x=>{if(x.status===ST.INV)throw new Error((x.no||"This sheet")+" is invoiced.");x.lines=[];toDup(x,tgt.no);},"Marked Entered twice. Units moved to "+tgt.no+(why?" ("+why+")":"")+": "+txt,true);}
function openMoveUnits(d){const others=dupUnitSheets(d.jobId).filter(x=>x.id!==d.id&&dupLocKey(x)===dupLocKey(d)&&x.status!==ST.INV).sort(dupOrder);if(!others.length)return;const pid=sheetProg(d);
  const m=modal("Move units from "+d.no,'<p class="sub" style="margin:0">Every unit on '+esc(d.no)+" moves to the sheet you pick (replacing that sheet\u2019s line for the same unit). "+esc(d.no)+' is kept with no units. A sheet that was Ready to bill goes back to Awaiting CM signature.</p><p class="sub">'+esc((d.lines||[]).map(l=>unitInfo(l.key,pid).item+" × "+fmtN(l.qty)).join(", "))+'</p><label class="f" for="mv-to">Move to<select id="mv-to">'+others.map(x=>'<option value="'+esc(x.id)+'">'+esc(x.no+" · "+fmtD(x.workDate)+" · "+(ST_LABEL[x.status]||x.status)+" · "+(x.lines||[]).length+" unit line(s)")+"</option>").join("")+"</select></label>",
    '<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="mv-go">Move units</button>');
  m.querySelector("#mv-go").onclick=e=>busyRun(e.target,m,async()=>{if(!canSave())return;const t=others.find(x=>x.id===m.querySelector("#mv-to").value);if(await moveUnits(d,t,"")){closeOverlay();refresh();toast("Units moved to "+t.no+".");}});}

/* a sheet entered twice: its units are on another sheet at the same location, so it needs no CM signature and is never billed */
function toDup(x,of){x.status=ST.DUP;x.dupOf=of;x.gfAt="";x.gfBy="";x.gfSig=null;x.billAt="";x.billBy="";}
async function markDup(s,of){return commitDoc(s.id,x=>{if((x.lines||[]).length)throw new Error((x.no||"This sheet")+" still has units.");if(x.status===ST.INV)throw new Error((x.no||"This sheet")+" is invoiced.");toDup(x,of);},"Marked Entered twice (units on "+of+"); no CM signature needed",true);}
