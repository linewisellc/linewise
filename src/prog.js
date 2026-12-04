/* ---------- Customer programs on the Rates page: each program's unit list and prices; Eversource keeps its template page ---------- */
function progTabs(){const cur=S.rateProg||"eversource";const L=progList();
  return'<div class="subtabs" role="tablist" aria-label="Customer programs" style="margin-bottom:16px">'+L.map(p=>'<button role="tab" type="button" data-rp="'+esc(p.id)+'" aria-selected="'+(p.id===cur)+'">'+esc(p.name)+"</button>").join("")+
    (isAdmin()?'<button type="button" id="rp-addprog" class="btn sm" style="margin-left:8px">+ Add customer program</button>':"")+"</div>";}
function bindProgTabs(){main.querySelectorAll("[data-rp]").forEach(b=>b.onclick=()=>{S.rateProg=b.dataset.rp;renderRates();});
  const a=document.getElementById("rp-addprog");if(a)a.onclick=openAddProgram;}
function openAddProgram(){if(!isAdmin()||!canSave())return;
  const m=modal("Add customer program",'<p class="sub" style="margin:0">A program is one customer P&amp;G works for. It gets its own unit list and prices, jobs, Construction Managers and General Foremen. Eversource work is not affected.</p><label class="f" for="np-name">Customer name<input id="np-name" placeholder="e.g. NIPSCO"></label>',
    '<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="np-save">Add program</button>');
  m.querySelector("#np-save").onclick=e=>busyRun(e.target,m,async()=>{const name=m.querySelector("#np-name").value.trim();if(!name)throw new Error("Enter the customer name.");
    const id=name.toLowerCase().replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"")||newId("pg-");
    if(progList().some(p=>p.id===id||p.name.toLowerCase()===name.toLowerCase()))throw new Error(name+" is already a program.");
    await commitIndex(ix=>{ix.programs=ix.programs||[];if(!ix.programs.some(p=>p.id===id))ix.programs.push({id,name,createdAt:new Date().toISOString(),createdBy:S.me.name});},"Workflow: add program "+name);
    closeOverlay();S.rateProg=id;renderRates();toast(name+" added.");});}

function renderProgRates(pid){const p=progById(pid);const r=p.rates||null;const q=(S.rpq||"").toLowerCase();
  const us=r?r.units.filter(u=>!q||(u.key+" "+u.item+" "+(u.workType||"")).toLowerCase().indexOf(q)>=0):[];
  main.innerHTML=progTabs()+'<section class="jobhead"><div><h1>'+esc(p.name)+' unit prices</h1><div class="meta">'+(r&&r.source?"From <b>"+esc(r.source.name)+"</b> · loaded "+esc(fmtT(r.source.at))+" by "+esc(r.source.by)+" · "+r.units.length+" units":"No unit prices loaded yet")+'</div></div><div class="acts"><button class="btn primary" type="button" id="pr-up">Load unit price file</button></div></section>'+
    '<div class="note">These prices apply only to '+esc(p.name)+' jobs. Unit sheets on '+esc(p.name)+' jobs pick from this list. Load an updated file at any time; the app shows every change before saving.</div>'+
    (r?'<div class="filters"><input type="search" id="pr-q" placeholder="Search unit ID or description…" value="'+esc(S.rpq||"")+'" style="max-width:420px"><span class="sub">'+us.length+" of "+r.units.length+" units</span></div>"+
      '<div class="tablebox"><table class="static"><thead><tr><th>Unit ID</th><th>Description</th><th>Work type</th>'+r.areas.map(a=>'<th class="num">'+esc(a)+"</th>").join("")+"</tr></thead><tbody>"+
      us.slice(0,400).map(u=>'<tr><td class="mono"><b>'+esc(u.key)+"</b></td><td class=\"wrapc\">"+esc(u.desc||"")+"</td><td>"+esc(u.workType||"")+"</td>"+r.areas.map(a=>'<td class="mono num">'+(typeof u.rates[a]==="number"?money(u.rates[a]):'<span class="late">No rate</span>')+"</td>").join("")+"</tr>").join("")+
      (us.length>400?'<tr><td colspan="'+(3+r.areas.length)+'" class="sub">Showing 400 of '+us.length+" — search to narrow.</td></tr>":"")+"</tbody></table></div>"
     :'<div class="empty"><b>No unit prices yet</b>Load '+esc(p.name)+'’s unit price file (Excel or CSV) to bring in its units.</div>');
  bindProgTabs();document.getElementById("pr-up").onclick=()=>openProgPriceUpload(pid);
  const qi=document.getElementById("pr-q");if(qi)qi.oninput=()=>{S.rpq=qi.value;const pos=qi.selectionStart;renderProgRates(pid);const n=document.getElementById("pr-q");n.focus();try{n.setSelectionRange(pos,pos);}catch(e){}};
  main.insertAdjacentHTML("beforeend",'<div id="te-rates"></div>');teRatesSection(document.getElementById("te-rates"));}

/* read a price list: a header row with a unit ID column, optional description and work type, and one or more price columns (one per pricing area) */
const PR_KEY=/^(unit\s*(id|#|no\.?|number|code)?|cu(\s*(id|code))?|compatible\s*unit|code|item\s*(id|#|code|no\.?)|id|part\s*(#|no\.?))$/i;
const PR_DESC=/desc|name|item/i,PR_TYPE=/type|category|group|section|class/i,PR_PRICE=/price|rate|\$|cost|amount|unit\s*price|total/i;
function prGuess(aoa){const nz=c=>String(c==null?"":c).trim();let hi=-1,best=0;
  for(let r=0;r<Math.min(aoa.length,20);r++){const row=(aoa[r]||[]).map(nz);let sc=0;row.forEach(c=>{if(PR_KEY.test(c))sc+=3;else if(PR_PRICE.test(c))sc+=2;else if(PR_DESC.test(c))sc+=1;});if(sc>best){best=sc;hi=r;}}
  if(hi<0)hi=0;const H=(aoa[hi]||[]).map(nz);const map={key:-1,desc:-1,type:-1,prices:[]};
  H.forEach((h,i)=>{if(map.key<0&&PR_KEY.test(h))map.key=i;});
  H.forEach((h,i)=>{if(i===map.key)return;if(map.desc<0&&PR_DESC.test(h)&&!PR_PRICE.test(h))map.desc=i;else if(map.type<0&&PR_TYPE.test(h)&&!PR_PRICE.test(h))map.type=i;});
  H.forEach((h,i)=>{if(i===map.key||i===map.desc||i===map.type)return;if(PR_PRICE.test(h))map.prices.push(i);});
  if(!map.prices.length){/* no price header: take numeric columns */const body=aoa.slice(hi+1,hi+40);H.forEach((h,i)=>{if(i===map.key||i===map.desc||i===map.type)return;const nums=body.filter(r=>r&&prNum(r[i])!=null).length;if(nums>=Math.max(3,body.length*0.6))map.prices.push(i);});}
  if(map.key<0)map.key=0;return{hi,H,map};}
function prNum(v){if(typeof v==="number")return isFinite(v)?v:null;const s=String(v==null?"":v).replace(/[$,\s]/g,"");if(!/^-?\d+(\.\d+)?$/.test(s))return null;return Number(s);}
function prBuild(aoa,hi,H,map,names){const units=[],warn=[];const seen=new Set();const areas=map.prices.map((c,i)=>(names&&names[i])||H[c]||("Price "+(i+1)));
  for(let r=hi+1;r<aoa.length;r++){const row=aoa[r]||[];const key=String(row[map.key]==null?"":row[map.key]).trim().toUpperCase();if(!key)continue;
    if(seen.has(key)){warn.push("Unit "+key+" appears more than once; the first row was kept (row "+(r+1)+").");continue;}
    const rates={};let anyP=false;map.prices.forEach((c,i)=>{const n=prNum(row[c]);if(n!=null){rates[areas[i]]=cents(n);anyP=true;}});
    if(!anyP&&map.desc>=0&&!String(row[map.desc]||"").trim())continue;
    seen.add(key);const desc=map.desc>=0?String(row[map.desc]==null?"":row[map.desc]).trim():"";const wt=map.type>=0?String(row[map.type]==null?"":row[map.type]).trim():"";
    units.push({key,desc,item:desc?key+" — "+desc:key,workType:wt,rates});}
  return{areas,units,warn};}
function openProgPriceUpload(pid){if(!canRates()||!canSave())return;const p=progById(pid);
  const m=modal("Load "+p.name+" unit prices",'<p class="sub" style="margin:0">Choose '+esc(p.name)+'’s unit price file (.xlsx or .csv). It needs a column with the unit ID and at least one price column. Each price column becomes a pricing area (for example a region or a year).</p>'+
    '<label class="f" for="pu-file">Price file<input type="file" id="pu-file" accept=".xlsx,.xlsm,.csv,.txt"></label><label class="f" for="pu-sheet" id="pu-sheetw" hidden>Sheet<select id="pu-sheet"></select></label><div id="pu-map"></div><div id="pu-prev"></div>',
    '<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="pu-save" disabled>Save '+esc(p.name)+' prices</button>',"wide");
  let book=null,aoa=null,g=null,built=null,fname="";
  const mapBox=m.querySelector("#pu-map"),prev=m.querySelector("#pu-prev"),save=m.querySelector("#pu-save");
  const colSel=(id,val,blank)=>'<select id="'+id+'">'+(blank?'<option value="-1">— none —</option>':"")+g.H.map((h,i)=>'<option value="'+i+'"'+(i===val?" selected":"")+">"+esc(h||("Column "+(i+1)))+"</option>").join("")+"</select>";
  function drawMap(){if(!g){mapBox.innerHTML="";return;}
    mapBox.innerHTML='<fieldset style="grid-template-columns:1fr 1fr 1fr"><legend>Columns (row '+(g.hi+1)+' is the header)</legend><label class="f">Unit ID'+colSel("pu-key",g.map.key)+'</label><label class="f">Description'+colSel("pu-desc",g.map.desc,true)+'</label><label class="f">Work type'+colSel("pu-type",g.map.type,true)+"</label>"+
      '<div class="f wide"><span style="font-size:13px;font-weight:600">Price columns (each one is a pricing area)</span><div>'+g.H.map((h,i)=>i===g.map.key?"":'<label class="chk" style="display:inline-flex;gap:6px;margin:4px 14px 0 0"><input type="checkbox" data-pc="'+i+'"'+(g.map.prices.includes(i)?" checked":"")+"> "+esc(h||("Column "+(i+1)))+"</label>").join("")+"</div></div></fieldset>";
    const rd=()=>{g.map.key=+mapBox.querySelector("#pu-key").value;g.map.desc=+mapBox.querySelector("#pu-desc").value;g.map.type=+mapBox.querySelector("#pu-type").value;g.map.prices=[...mapBox.querySelectorAll("[data-pc]:checked")].map(x=>+x.dataset.pc);drawPrev();};
    mapBox.querySelectorAll("select,input").forEach(x=>x.onchange=rd);drawPrev();}
  function drawPrev(){built=null;save.disabled=true;if(!g)return;if(!g.map.prices.length){prev.innerHTML='<div class="err">Tick at least one price column.</div>';return;}
    built=prBuild(aoa,g.hi,g.H,g.map);const old=p.rates;const chg=[];const om=new Map((old?old.units:[]).map(u=>[u.key,u]));
    built.units.forEach(u=>{const o=om.get(u.key);if(!o)chg.push([u.item,"new unit"]);else built.areas.forEach(a=>{if(o.rates[a]!==u.rates[a])chg.push([u.key+" · "+a,money(o.rates[a])+" → "+money(u.rates[a])]);});});
    (old?old.units:[]).forEach(o=>{if(!built.units.some(u=>u.key===o.key))chg.push([o.item,"removed"]);});
    const noP=built.units.filter(u=>!Object.keys(u.rates).length).length;
    prev.innerHTML='<div class="okbox">'+built.units.length+" units × "+built.areas.length+" pricing area"+(built.areas.length===1?"":"s")+" ("+built.areas.map(esc).join(", ")+")"+(noP?" · "+noP+" with no price":"")+"</div>"+
      (built.warn.length?'<div class="banner">'+built.warn.slice(0,5).map(esc).join("<br>")+(built.warn.length>5?"<br>+"+(built.warn.length-5)+" more":"")+"</div>":"")+
      '<div class="tablebox" style="max-height:220px;overflow:auto;margin-top:8px"><table class="static"><thead><tr><th>Unit ID</th><th>Description</th><th>Work type</th>'+built.areas.map(a=>'<th class="num">'+esc(a)+"</th>").join("")+"</tr></thead><tbody>"+built.units.slice(0,12).map(u=>'<tr><td class="mono">'+esc(u.key)+"</td><td>"+esc(u.desc)+"</td><td>"+esc(u.workType)+"</td>"+built.areas.map(a=>'<td class="mono num">'+money(u.rates[a])+"</td>").join("")+"</tr>").join("")+"</tbody></table></div>"+
      (old?'<div class="sec-h" style="margin:10px 0 4px">Changes vs. current prices ('+chg.length+")</div>"+(chg.length?'<div class="tablebox" style="max-height:200px;overflow:auto"><table class="static"><tbody>'+chg.slice(0,400).map(c=>"<tr><td>"+esc(c[0])+'</td><td class="mono">'+esc(c[1])+"</td></tr>").join("")+"</tbody></table></div>":'<p class="sub" style="margin:0">No price changes.</p>'):"");
    save.disabled=!built.units.length;}
  const load=async n=>{aoa=book?await book.get(n):aoa;g=prGuess(aoa);drawMap();};
  m.querySelector("#pu-file").onchange=async ev=>{const f=ev.target.files[0];if(!f)return;fname=f.name;prev.innerHTML='<p class="sub">Reading…</p>';
    try{if(/\.(csv|txt)$/i.test(f.name)){book=null;aoa=parseCsv(await f.text());m.querySelector("#pu-sheetw").hidden=true;await load();}
      else{book=await TMPL.tables(await f.arrayBuffer());const sel=m.querySelector("#pu-sheet");sel.innerHTML=book.names.map(n=>"<option>"+esc(n)+"</option>").join("");m.querySelector("#pu-sheetw").hidden=book.names.length<2;sel.onchange=()=>load(sel.value);await load(book.names[0]);}}
    catch(e){prev.innerHTML='<div class="err">'+esc(errText(e))+"</div>";}};
  save.onclick=e=>busyRun(e.target,m,async()=>{if(!built||!built.units.length)return;
    const nr={areas:built.areas,units:built.units,source:{name:fname,at:new Date().toISOString(),by:S.me.name}};
    await commitIndex(ix=>{const t=(ix.programs||[]).find(x=>x.id===pid);if(!t)throw new Error("Program not found.");t.rates=nr;},"Workflow: "+p.name+" unit prices");
    closeOverlay();renderRates();toast(p.name+" prices saved: "+built.units.length+" units.");});}
