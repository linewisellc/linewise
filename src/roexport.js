/* ---------- Roster export (Admin + Construction Manager): crew layout for one day or a whole week → Excel, download or email ---------- */
const canRoExport=()=>["admin","gf"].includes(role());
const RO_FORMATS=[{id:"linewise",name:"Linewise crew layout (Excel)"}];
/* crew layout only: who the General Foreman is and who is on each crew (no hours, no equipment) */
function roExportRows(list){
  const rows=[];const tot={rosters:list.length,crews:0};const ppl=new Set();
  list.forEach(r=>{roNorm(r);const crews=r.crews||[];tot.crews+=crews.length;
    const jn=id=>{const j=id?jobById(id):null;return j?j.name:"";};const dd=[fmtD(r.date),roDay(r.date).slice(0,3),r.gfName];
    const add=(crew,area,job,pos,w)=>{if(!w||!w.name)return;ppl.add(w.name.toLowerCase());rows.push(dd.concat([crew,area,job,pos,w.name,w.role||""]));};
    const supArea=(crews.find(c=>c.area)||{}).area||"";
    add("Supervision",supArea,"","General Foreman",r.gf);add("Supervision",supArea,"","Foreman",r.foreman);
    crews.forEach((c,ci)=>{const cn="Crew "+(ci+1);add(cn,c.area||"",jn(c.jobId),"Lead Lineman",c.lead);(c.workers||[]).forEach(w=>add(cn,c.area||"",jn(c.jobId),"Crew member",w));});});
  tot.people=ppl.size;
  return{rows:[["Date","Day","General Foreman","Crew","Work area","Job","Position","Name","Classification"]].concat(rows),tot};}
async function roExportFile(o){
  const days=o.week?roWeekDays(weekMon(o.day)):[o.day];
  const list=rosters().filter(r=>days.includes(r.date)&&(!o.gf||r.gfKey===o.gf)).sort((a,b)=>a.date.localeCompare(b.date)||a.gfName.localeCompare(b.gfName));
  if(!list.length)throw new Error("No rosters for "+(o.week?"the week of "+fmtD(days[0]):roDay(o.day))+(o.gf?" for "+roGfName(o.gf):"")+".");
  const R=roExportRows(list);const T=R.tot;const gfN=o.gf?roGfName(o.gf):"";
  const range=o.week?fmtD(days[0])+" – "+fmtD(days[days.length-1]):roDay(o.day);
  const gfs=[...new Set(list.map(r=>r.gfName))].sort();
  const sum=[[o.week?"Weekly Roster":"Daily Roster",""],["Dates",range],["General Foreman",gfN||gfs.join(", ")],["Exported by",S.me.name],["Exported at",fmtT(new Date().toISOString())],["",""],
    ["Rosters",T.rosters],["Crews",T.crews],["People",T.people],["",""],["Source","Linewise © 2026 LINEWISE L.L.C. · Licensed to P&G Power Co."]];
  const bytes=await xbBook([{name:"Roster",rows:R.rows},{name:"Summary",rows:sum}]);
  const fname=("Roster "+(o.week?"week of "+days[0]:o.day)+(gfN?" - "+gfN:"")).replace(/[\\/:*?"<>|]+/g," ")+".xlsx";
  return{bytes,fname,T,range,gfs,gfN};}
async function roExport(o){const f=await roExportFile(o);download(new Blob([f.bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),f.fname);return f;}
/* ---------- roster email: a Power Automate flow on Linewise's Microsoft 365 sends from rosters@linewisellc.com ---------- */
const roMail=()=>(S.index&&S.index.rosterMail)||null;
const RO_EMAIL_RX=/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/;
function roB64(u8){let s="";for(let i=0;i<u8.length;i+=0x8000)s+=String.fromCharCode.apply(null,u8.subarray(i,i+0x8000));return btoa(s);}
async function roSendMail(o,to,note){const cfg=roMail();if(!cfg||!cfg.url)throw new Error("Roster email isn't set up yet. An Admin sets it up under Export rosters → Email setup.");
  const f=await roExportFile(o);
  const subject="Roster — "+f.range+(f.gfN?" — "+f.gfN:"");
  const body="<p>"+esc(S.me.name)+" sent you the "+(o.week?"weekly":"daily")+" roster for "+esc(f.range)+".</p><p><b>General Foreman:</b> "+esc(f.gfN||f.gfs.join(", "))+"<br><b>Crews:</b> "+f.T.crews+" · <b>People:</b> "+f.T.people+"</p>"+(note?"<p>"+esc(note).replace(/\n/g,"<br>")+"</p>":"")+'<p style="color:#666">The roster is attached as an Excel file. Sent from Linewise.</p>';
  const payload=JSON.stringify({key:cfg.key||"",to:to.join(";"),subject,body,fileName:f.fname,fileContent:roB64(f.bytes),sentBy:S.me.name});
  let res;try{res=await fetch(cfg.url,{method:"POST",headers:{"Content-Type":"text/plain"},body:payload});}
  catch(e){await fetch(cfg.url,{method:"POST",mode:"no-cors",headers:{"Content-Type":"text/plain"},body:payload});return{f,subject,unconfirmed:true};}
  if(!res.ok&&res.type!=="opaque")throw new Error("The email service answered "+res.status+". Check the flow's run history in Power Automate.");
  return{f,subject};}
function openRosterMailSetup(){if(!isAdmin())return;const cfg=roMail()||{};
  const m=modal("Roster email setup",'<p class="sub" style="margin:0">Paste the web address from the Power Automate flow\'s <b>When an HTTP request is received</b> trigger, and the same secret key you typed into the flow\'s check. Both are stored encrypted with the rest of Linewise\'s data.</p>'+
    '<label class="f" for="rm-url">Flow web address (HTTP URL)<input id="rm-url" type="text" spellcheck="false" autocomplete="off" placeholder="'+(cfg.url?"Saved · paste a new address to replace":"https://…")+'"></label>'+
    '<label class="f" for="rm-key">Secret key<input id="rm-key" type="text" spellcheck="false" autocomplete="off" placeholder="'+(cfg.key?"Saved · type a new key to replace":"e.g. a long random phrase")+'"></label>'+
    (cfg.url?'<p class="sub" style="margin:6px 0 0">Set up by '+esc(cfg.by||"")+" · "+esc(fmtT(cfg.at||""))+'</p>':""),
    (cfg.url?'<button class="btn danger" type="button" id="rm-off" style="margin-right:auto">Turn off email</button>':"")+'<button class="btn" type="button" data-x>Cancel</button><button class="btn primary" type="button" id="rm-save">Save</button>');
  m.querySelector("#rm-save").onclick=e=>busyRun(e.target,m,async()=>{const url=m.querySelector("#rm-url").value.trim()||cfg.url||"";const key=m.querySelector("#rm-key").value.trim()||cfg.key||"";
    if(!/^https:\/\/[^\s]+$/.test(url))throw new Error("Paste the flow's HTTP URL. It starts with https://");if(key.length<12)throw new Error("Use a secret key of at least 12 characters.");
    if(!canSave())return;await commitIndex(ix=>{ix.rosterMail={url,key,by:S.me.name,at:new Date().toISOString()};},"Workflow: roster email setup");closeOverlay();toast("Roster email is set up.",5000);});
  const off=m.querySelector("#rm-off");if(off)off.onclick=e=>busyRun(e.target,m,async()=>{if(!canSave())return;await commitIndex(ix=>{delete ix.rosterMail;},"Workflow: roster email off");closeOverlay();toast("Roster email turned off.");});}
function openRosterExport(o){o=o||{};if(!canRoExport())return;
  const day=o.day||S.roDay||todayStr();const ws=weekMon(day);const wd=roWeekDays(ws);const cfg=roMail();
  const m=new Map();rosters().filter(r=>wd.includes(r.date)).forEach(r=>m.set(r.gfKey,r.gfName));const g=[...m.entries()].sort((a,b)=>a[1].localeCompare(b[1]));
  const md=modal("Export roster",
    '<fieldset><legend>Range</legend><label class="chk"><input type="radio" name="rx-r" value="day"'+(o.week?"":" checked")+'> <b>One day</b> — '+esc(roDay(day))+'</label><label class="chk"><input type="radio" name="rx-r" value="week"'+(o.week?" checked":"")+'> <b>Whole week</b> — '+esc(fmtD(ws))+" – "+esc(fmtD(wd[wd.length-1]))+"</label></fieldset>"+
    '<label class="f" for="rx-gf">General Foreman<select id="rx-gf"><option value="">All General Foremen</option>'+g.map(([k,n])=>'<option value="'+esc(k)+'"'+(k===o.gf?" selected":"")+">"+esc(n)+"</option>").join("")+"</select></label>"+
    '<label class="f" for="rx-fmt">Format<select id="rx-fmt">'+RO_FORMATS.map(f=>'<option value="'+f.id+'">'+esc(f.name)+"</option>").join("")+"</select></label>"+
    '<p class="sub" style="margin:4px 0 0">Crew layout only: the General Foreman, Foreman, and each crew\'s Lead Lineman and members with their classification, work area and job. No hours or equipment.</p><p class="sub" id="rx-n" style="margin:6px 0 0"></p>'+
    '<fieldset style="margin-top:10px"><legend>Email it</legend>'+(cfg&&cfg.url?'<label class="f" for="rx-to">Send to (separate addresses with commas)<input id="rx-to" type="text" inputmode="email" autocomplete="off" placeholder="name@company.com, other@company.com"></label><label class="f" for="rx-note">Message (optional)<textarea id="rx-note" rows="2"></textarea></label><p class="sub" style="margin:0">Sent from rosters@linewisellc.com with the roster attached.</p>':
      '<p class="sub" style="margin:0">Email isn\'t set up yet.'+(isAdmin()?"":" Ask an Admin to set it up.")+"</p>")+(isAdmin()?'<button class="btn sm" type="button" id="rx-setup" style="margin-top:6px">Email setup</button>':"")+"</fieldset>",
    '<button class="btn" type="button" data-x>Cancel</button>'+(cfg&&cfg.url?'<button class="btn" type="button" id="rx-mail">Email roster</button>':"")+'<button class="btn primary" type="button" id="rx-go">Export to Excel</button>');
  const cur=()=>({day,week:md.querySelector('input[name="rx-r"]:checked').value==="week",gf:md.querySelector("#rx-gf").value});
  const cnt=()=>{const c=cur();const ds=c.week?wd:[day];const n=rosters().filter(r=>ds.includes(r.date)&&(!c.gf||r.gfKey===c.gf)).length;md.querySelector("#rx-n").textContent=n+" roster"+(n===1?"":"s")+" in this export";md.querySelector("#rx-go").disabled=!n;const mb=md.querySelector("#rx-mail");if(mb)mb.disabled=!n;};
  md.querySelectorAll('input[name="rx-r"]').forEach(x=>x.onchange=cnt);md.querySelector("#rx-gf").onchange=cnt;cnt();
  {const su=md.querySelector("#rx-setup");if(su)su.onclick=()=>{closeOverlay();openRosterMailSetup();};}
  md.querySelector("#rx-go").onclick=e=>busyRun(e.target,md,async()=>{const r=await roExport(cur());closeOverlay();toast("Exported "+r.T.rosters+" roster"+(r.T.rosters===1?"":"s")+": "+r.fname,6000);});
  const mb=md.querySelector("#rx-mail");if(mb)mb.onclick=e=>busyRun(e.target,md,async()=>{
    const to=md.querySelector("#rx-to").value.split(/[,;\s]+/).map(x=>x.trim()).filter(Boolean);
    if(!to.length)throw new Error("Type at least one email address.");const bad=to.filter(x=>!RO_EMAIL_RX.test(x));if(bad.length)throw new Error("Check this address: "+bad.join(", "));
    e.target.textContent="Sending…";const r=await roSendMail(cur(),to,md.querySelector("#rx-note").value.trim());
    closeOverlay();toast((r.unconfirmed?"Sent to the email service for ":"Roster emailed to ")+to.join(", ")+(r.unconfirmed?". Check the flow's run history if it doesn't arrive.":""),8000);});}
