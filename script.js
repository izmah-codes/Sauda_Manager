(function(){
"use strict";
const $ = (s,r=document)=>r.querySelector(s);
const esc = s => String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const fmt = n => Number(n||0).toLocaleString("en-PK",{maximumFractionDigits:2});
const MON=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const pad=n=>String(n).padStart(2,"0");
const today=()=>{const d=new Date();return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`};
const fmtDate=iso=>{const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(iso||"");return m?`${+m[3]}-${MON[+m[2]-1]}-${m[1]}`:(iso||"")};

/* ---------------- state ---------------- */
let sauda=[], arrivals=[];
const KINDS=[["item","Items","Item"],["supplier","Suppliers","Supplier"],["broker","Brokers","Broker"]];
let lists={item:[],supplier:[],broker:[]};
const sortNames=a=>a.sort((x,y)=>x.localeCompare(y,undefined,{sensitivity:"base"}));
function mergeUsed(){KINDS.forEach(([k])=>{const set=new Map(lists[k].map(n=>[n.toLowerCase(),n]));sauda.forEach(s=>{const v=s[k];if(v&&!set.has(v.toLowerCase()))set.set(v.toLowerCase(),v)});lists[k]=sortNames([...set.values()])})}
const inFrame=(()=>{try{return window.self!==window.top}catch(e){return true}})();
let handle=null, fileName="", fallbackMode=!window.showSaveFilePicker||inFrame, dirty=false, saving=Promise.resolve();
let fItem="",fSup="",fDate="";
let filter="open", query="", expanded=new Set();
let editingId=null;

const arrivedOf=id=>arrivals.filter(a=>a.saudaId===id).reduce((t,a)=>t+a.bags,0);
const infoOf=s=>{const got=arrivedOf(s.id);return {got,bal:s.qty-got,status:got===0?"Pending":got<s.qty?"Partial":got===s.qty?"Completed":"Excess"}}
const isOpen=r=>r.status==="Pending"||r.status==="Partial";
const pos=n=>Math.max(0,n);;

/* ---------------- Excel read / write ---------------- */
function toISO(v){
  if(v==null||v==="")return "";
  if(v instanceof Date)return `${v.getFullYear()}-${pad(v.getMonth()+1)}-${pad(v.getDate())}`;
  if(typeof v==="number"){const p=XLSX.SSF.parse_date_code(v);return p?`${p.y}-${pad(p.m)}-${pad(p.d)}`:""}
  const s=String(v).trim();
  if(/^\d{4}-\d{2}-\d{2}/.test(s))return s.slice(0,10);
  let m=/^(\d{1,2})[-\/ ]([A-Za-z]{3})[a-z]*[-\/ ](\d{4})$/.exec(s);
  if(m){const i=MON.findIndex(x=>x.toLowerCase()===m[2].toLowerCase());if(i>=0)return `${m[3]}-${pad(i+1)}-${pad(m[1])}`}
  m=/^(\d{1,2})[-\/ ]([A-Za-z]{3})[a-z]*$/.exec(s);
  if(m){const i=MON.findIndex(x=>x.toLowerCase()===m[2].toLowerCase());if(i>=0)return `${new Date().getFullYear()}-${pad(i+1)}-${pad(m[1])}`}
  m=/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/.exec(s);
  if(m)return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  return "";
}
function parseWorkbook(buf){
  const wb=XLSX.read(buf,{type:"array"});
  const rows=n=>wb.Sheets[n]?XLSX.utils.sheet_to_json(wb.Sheets[n],{defval:""}):[];
  const S=rows("Sauda").map(r=>({id:+r["Sauda No"],date:toISO(r["Date"]),item:String(r["Item"]).trim(),supplier:String(r["Supplier"]).trim(),broker:String(r["Broker"]).trim(),rate:+r["Rate (per bag)"]||0,qty:+r["Quantity (bags)"]||0,wt:+r["Weight per bag (kg)"]||0})).filter(r=>r.id&&r.item);
  const A=rows("Arrivals").map(r=>({id:+r["Arrival No"],saudaId:+r["Sauda No"],date:toISO(r["Arrival Date"]),bags:+r["Bags Received"]||0})).filter(r=>r.id&&r.saudaId);
  const L={};KINDS.forEach(([k,sheet])=>{L[k]=rows(sheet).map(r=>String(r["Name"]).trim()).filter(Boolean)});
  return {S,A,L,isApp:!!wb.Sheets["Sauda"]};
}
/* Reads the OLD manual sheet (Date, Item, Supplier, Brooker, Rate, Quantity, Arrival Date, Arrival Quant., ...) */
function parseLegacy(buf){
  const wb=XLSX.read(buf,{type:"array"});
  const norm=v=>String(v==null?"":v).toLowerCase().replace(/[^a-z]/g,"");
  const S=[],A=[];let skipped=0;
  for(const name of wb.SheetNames){
    const rows=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:"",raw:true});
    const hi=rows.slice(0,20).findIndex(r=>{const n=r.map(norm);return n.includes("date")&&n.includes("item")&&n.includes("supplier")});
    if(hi<0)continue;
    const H=rows[hi].map(norm),ix=f=>H.findIndex(f);
    const cD=ix(h=>h==="date"),cI=ix(h=>h==="item"),cS=ix(h=>h==="supplier"),cB=ix(h=>h==="brooker"||h==="broker"),
          cR=ix(h=>h==="rate"),cQ=ix(h=>h==="quantity"||h==="qty"),cAD=ix(h=>h==="arrivaldate"),cAQ=ix(h=>h.startsWith("arrivalquant")||h==="arrivalqty");
    for(const r of rows.slice(hi+1)){
      const item=String(r[cI]??"").trim(),qty=Math.round(+r[cQ]||0),date=toISO(r[cD]);
      if(!item&&!qty)continue;                       // empty row
      if(!item||!(qty>0)||!date){skipped++;continue}
      const id=S.length+1;
      S.push({id,date,item,supplier:String(r[cS]??"").trim(),broker:cB>=0?String(r[cB]??"").trim():"",rate:+r[cR]||0,qty,wt:0});
      const got=Math.round(+r[cAQ]||0);
      if(cAQ>=0&&got>0)A.push({id:A.length+1,saudaId:id,date:toISO(r[cAD])||date,bags:got});
    }
  }
  return {S,A,skipped};
}
const serial=iso=>{const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(iso||"");return m?Math.round((Date.UTC(+m[1],+m[2]-1,+m[3])-Date.UTC(1899,11,30))/864e5):null};
function dateCol(ws,col,isos){isos.forEach((iso,i)=>{const s=serial(iso);if(s!=null)ws[XLSX.utils.encode_cell({r:i+1,c:col})]={t:"n",v:s,z:"d-mmm"}})}
function arrivalText(id){
  const ds=[...new Set(arrivals.filter(a=>a.saudaId===id).map(a=>a.date).filter(Boolean))].sort();
  if(!ds.length)return "";
  if(ds.length===1){const [,m,d]=ds[0].split("-");return `${+d}-${MON[+m-1]}`}      // 2-Jan
  return ds.map(x=>{const [,m,d]=x.split("-");return `${+d}/${m}`}).join(", ")}   // 5/01, 7/01, 9/01
function buildWorkbook(){
  const wb=XLSX.utils.book_new();
  const s1=XLSX.utils.json_to_sheet(sauda.map(s=>({"Sauda No":s.id,"Date":s.date,"Item":s.item,"Supplier":s.supplier,"Broker":s.broker,"Rate (per bag)":s.rate,"Quantity (bags)":s.qty,"Weight per bag (kg)":s.wt})),{header:["Sauda No","Date","Item","Supplier","Broker","Rate (per bag)","Quantity (bags)","Weight per bag (kg)"]});
  s1["!cols"]=[8,12,24,24,14,14,16,18].map(w=>({wch:w}));
  const s2=XLSX.utils.json_to_sheet(arrivals.map(a=>({"Arrival No":a.id,"Sauda No":a.saudaId,"Arrival Date":a.date,"Bags Received":a.bags})),{header:["Arrival No","Sauda No","Arrival Date","Bags Received"]});
  s2["!cols"]=[11,10,14,14].map(w=>({wch:w}));
  const sum=sauda.map(s=>{const i=infoOf(s);return {"Sauda No":s.id,"Date":fmtDate(s.date),"Item":s.item,"Supplier":s.supplier,"Broker":s.broker,"Rate":s.rate,"Quantity":s.qty,"Kg per bag":s.wt,"Total Kg":s.wt*s.qty,"Arrival Date":arrivalText(s.id),"Arrived":i.got,"Arrived Kg":s.wt*i.got,"Balance":i.bal,"Balance Kg":s.wt*i.bal,"Status":i.status,"Total Value":s.rate*s.qty,"Pending Value":s.rate*pos(i.bal)}});
  const s3=XLSX.utils.json_to_sheet(sum,{header:["Sauda No","Date","Item","Supplier","Broker","Rate","Quantity","Kg per bag","Total Kg","Arrival Date","Arrived","Arrived Kg","Balance","Balance Kg","Status","Total Value","Pending Value"]});
  s3["!cols"]=[8,13,24,24,14,9,10,10,10,24,9,11,9,11,11,13,14].map(w=>({wch:w}));
  dateCol(s1,1,sauda.map(s=>s.date));dateCol(s2,2,arrivals.map(a=>a.date));dateCol(s3,1,sauda.map(s=>s.date));
  XLSX.utils.book_append_sheet(wb,s3,"Summary (auto)");
  XLSX.utils.book_append_sheet(wb,s1,"Sauda");
  XLSX.utils.book_append_sheet(wb,s2,"Arrivals");
  KINDS.forEach(([k,sheet])=>{const w=XLSX.utils.json_to_sheet(lists[k].map(n=>({"Name":n})),{header:["Name"]});w["!cols"]=[{wch:30}];XLSX.utils.book_append_sheet(wb,w,sheet)});
  return wb;
}
const workbookBytes=()=>XLSX.write(buildWorkbook(),{type:"array",bookType:"xlsx"});

/* ---------------- file handle storage (remember last file) ---------------- */
const idb=()=>new Promise((res,rej)=>{const r=indexedDB.open("sauda-manager",1);r.onupgradeneeded=()=>r.result.createObjectStore("kv");r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)});
async function kvGet(k){try{const db=await idb();return await new Promise(r=>{const q=db.transaction("kv").objectStore("kv").get(k);q.onsuccess=()=>r(q.result);q.onerror=()=>r(null)})}catch(e){return null}}
async function kvSet(k,v){try{const db=await idb();await new Promise(r=>{const t=db.transaction("kv","readwrite");t.objectStore("kv").put(v,k);t.oncomplete=r;t.onerror=r})}catch(e){}}

/* ---------------- saving ---------------- */
function setStatus(kind,text){const c=$("#status");c.hidden=false;c.className="chip "+kind;c.innerHTML=`<span class="dot"></span>${esc(text)}`}
function persist(){
  if(fallbackMode||!handle){dirty=true;setStatus("warn","Not saved to file yet – click Download");$("#btnDownload").hidden=false;return Promise.resolve()}
  setStatus("warn","Saving…");
  saving=saving.then(async()=>{
    try{
      const w=await handle.createWritable();
      await w.write(new Blob([workbookBytes()],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
      await w.close();
      setStatus("ok",`Saved to ${fileName}`);
    }catch(e){
      console.error(e);
      setStatus("err","Could not save – close the file in Excel and try again");
      toast("Save failed. If the Excel file is open in Excel, close it, then add the entry again.");
    }
  });
  return saving;
}
function downloadCopy(){
  const blob=new Blob([workbookBytes()],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=fileName||"Sauda-Data.xlsx";a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),2000);dirty=false;setStatus("ok","Downloaded "+(fileName||"Sauda-Data.xlsx"));
}

/* ---------------- opening / creating files ---------------- */
function loadData(S,A,L){sauda=S;arrivals=A;lists=L?{item:L.item||[],supplier:L.supplier||[],broker:L.broker||[]}:{item:[],supplier:[],broker:[]};mergeUsed();expanded.clear()}
async function ingest(buf,name,h){
  let p;
  try{p=parseWorkbook(buf)}catch(e){console.error(e);alert("This file could not be read as an Excel file.\n\nIt has NOT been changed.");return}
  if(p.isApp){                                   // a normal Sauda Manager file
    loadData(p.S,p.A,p.L);fileName=name;
    if(h){handle=h;await kvSet("file",h);setStatus("ok",`Connected to ${fileName}`)}
    else{handle=null;fallbackMode=true;setStatus("warn","Opened "+fileName+" (use Download to save changes)");$("#btnDownload").hidden=false}
    render();return;
  }
  const leg=parseLegacy(buf);                    // not ours: try the old manual sheet
  if(leg.S.length){
    if(!confirm(`"${name}" is not a Sauda Manager file, but it looks like your old sheet.\n\nFound ${leg.S.length} saudas and ${leg.A.length} arrivals`+(leg.skipped?` (${leg.skipped} incomplete rows skipped)`:"")+`.\n\nImport them? Your original file will NOT be changed. You will choose a NEW file to save the imported data into. Weight per bag will be empty until you edit each sauda.`))return;
    handle=null;fileName="";loadData(leg.S,leg.A,{});
    await pickNew(true);return;
  }
  alert(`Could not find sauda data in "${name}".\n\nThe app looks for either a Sauda Manager file, or a sheet with the columns Date, Item, Supplier, Rate and Quantity.\n\nThe file has NOT been changed.`);
}
async function openFromHandle(h){
  const f=await h.getFile();
  if(!f.size){handle=h;fileName=h.name;loadData([],[],{});await kvSet("file",h);await persist();render();return}   // brand-new empty file
  await ingest(await f.arrayBuffer(),h.name,h);
}
async function pickOpen(){
  if(fallbackMode)return $("#fileIn").click();
  try{const [h]=await window.showOpenFilePicker({types:[{description:"Excel file",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"],"application/vnd.ms-excel":[".xls"]}}]});await openFromHandle(h)}
  catch(e){if(e.name==="SecurityError"){fallbackMode=true;render();$("#fileIn").click()}else if(e.name!=="AbortError"){console.error(e);alert("Could not open that file: "+(e.message||e)+"\n\nIf it is open in Excel, close it and try again. The file has not been changed.")}}
}
async function pickNew(keep){
  if(fallbackMode){if(!keep)loadData([],[]);fileName="Sauda-Data.xlsx";dirty=true;setStatus("warn","New data – click Download to save");$("#btnDownload").hidden=false;return render()}
  try{
    const h=await window.showSaveFilePicker({suggestedName:"Sauda-Data.xlsx",types:[{description:"Excel file",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}}]});
    handle=h;fileName=h.name;if(!keep)loadData([],[]);await kvSet("file",h);await persist();render();
  }catch(e){if(e.name==="SecurityError"){fallbackMode=true;pickNew(keep)}else if(e.name!=="AbortError"){console.error(e);toast("Could not create the file")}}
}
async function reconnect(){
  const h=await kvGet("file");if(!h)return;
  try{
    let p=await h.queryPermission({mode:"readwrite"});
    if(p!=="granted")p=await h.requestPermission({mode:"readwrite"});
    if(p==="granted")await openFromHandle(h);else toast("Permission was not given");
  }catch(e){console.error(e);toast("Could not reopen the file – choose it again with Open")}
}
const fileIn=document.createElement("input");fileIn.type="file";fileIn.accept=".xlsx,.xls";fileIn.id="fileIn";fileIn.hidden=true;document.body.appendChild(fileIn);
fileIn.onchange=async()=>{
  const f=fileIn.files[0];if(!f)return;
  try{await ingest(await f.arrayBuffer(),f.name,null)}catch(e){console.error(e);alert("Could not open that file: "+(e.message||e))}
  fileIn.value="";
};

/* ---------------- UI helpers ---------------- */
let toastT;function toast(msg){const t=$("#toast");t.textContent=msg;t.classList.add("show");clearTimeout(toastT);toastT=setTimeout(()=>t.classList.remove("show"),3200)}

/* ---------------- main render ---------------- */
function render(){
  const app=$("#app");
  updateHeader();
  if(!authed){renderAuth(app);return}
  if(!fileName){renderWelcome(app);return}
  const all=sauda.map(s=>({s,...infoOf(s)}));
    const q=query.trim().toLowerCase();
  const base=all.filter(r=>(!fItem||r.s.item===fItem)&&(!fSup||r.s.supplier===fSup)&&(!fDate||r.s.date===fDate)
    &&(!q||[r.s.item,r.s.supplier,r.s.broker,r.s.id].join(" ").toLowerCase().includes(q)));
  const stat={open:base.filter(isOpen).length,ordered:base.reduce((t,r)=>t+r.s.qty,0),got:base.reduce((t,r)=>t+r.got,0)};
  const totKg=base.reduce((t,r)=>t+r.s.qty*r.s.wt,0), pendKg=base.reduce((t,r)=>t+pos(r.bal)*r.s.wt,0), exBags=base.reduce((t,r)=>t+pos(-r.bal),0);
  const pendBags=base.reduce((t,r)=>t+pos(r.bal),0), pendVal=base.reduce((t,r)=>t+pos(r.bal)*r.s.rate,0);
  const filtered=!!(fItem||fSup||fDate||q);
  let rows=base.filter(r=>filter==="all"||(filter==="open"?isOpen(r):!isOpen(r)));
  rows.sort((a,b)=>b.s.date.localeCompare(a.s.date)||b.s.id-a.s.id);
  app.innerHTML=`
    <div class="stats${filtered?" filt":""}">
      <div class="stat"><div class="l">Open saudas</div><div class="v">${stat.open}</div></div>
      <div class="stat"><div class="l">Bags ordered</div><div class="v">${fmt(stat.ordered)}</div></div>
      <div class="stat"><div class="l">Bags received</div><div class="v">${fmt(stat.got)}</div></div>
      <div class="stat"><div class="l">Bags pending</div><div class="v">${fmt(pendBags)}</div></div>
      <div class="stat"><div class="l">Total weight</div><div class="v">${fmt(totKg)} kg</div></div>
      <div class="stat"><div class="l">Pending weight</div><div class="v">${fmt(pendKg)} kg</div></div>
      ${exBags?`<div class="stat"><div class="l">Excess received</div><div class="v" style="color:#6d28d9">${fmt(exBags)} bags</div></div>`:""}
      <div class="stat"><div class="l">Pending value</div><div class="v">Rs ${fmt(pendVal)}</div></div>
    </div>
    <div class="toolbar">
      <button class="primary" id="btnNew">+ New Sauda</button>
      <button id="btnArr" ${sauda.length?"":"disabled"}>+ Record Arrival</button>
      <button id="btnLists">Manage lists</button>
      <div class="spacer"></div>
      <div class="seg" id="seg">
        ${[["open","Open"],["done","Completed"],["all","All"]].map(([k,l])=>`<button data-f="${k}" class="${filter===k?"on":""}">${l}</button>`).join("")}
      </div>
      <input type="search" id="q" placeholder="Search item, supplier, broker…" value="${esc(query)}">
    </div>
    <div class="fbar">
      <div><label>Item</label><div id="fItem"></div></div>
      <div><label>Supplier</label><div id="fSup"></div></div>
      <div><label>Sauda date</label><input type="date" id="fDate" value="${fDate}"></div>
      <div class="fclear"><button id="fClear" ${filtered?"":"disabled"}>Clear filters</button></div>
    </div>
    ${filtered?`<div class="fnote">Showing ${rows.length} of ${sauda.length} saudas · totals above are for the filtered saudas only</div>`:""}
    <div class="tablewrap"><table>
      <thead><tr><th></th><th>No</th><th>Date</th><th>Item</th><th>Supplier</th><th>Broker</th><th class="num">Rate</th><th class="num">Bags</th><th class="num">Kg/bag</th><th class="num">Total kg</th><th class="num">Received</th><th class="num">Balance</th><th>Status</th><th></th></tr></thead>
      <tbody>${rows.length?rows.map(rowHtml).join(""):`<tr><td colspan="14" class="empty">${sauda.length?(base.length?`No ${filter==="open"?"open":"completed"} saudas match. ${base.length} match in other statuses – click <b>All</b> to see them.`:"No saudas match these filters."):"No saudas yet. Click <b>+ New Sauda</b> to enter your first one."}</td></tr>`}</tbody>
    </table></div>`;
  $("#btnNew").onclick=()=>openSauda();
  $("#btnArr").onclick=()=>openArrival();
  $("#btnLists").onclick=()=>openLists();
  const cfI=Combo($("#fItem"),{placeholder:"All items",allLabel:"All items",clearable:true,options:()=>lists.item.map(n=>({value:n,label:n}))});
  cfI.set(fItem);cfI.onpick=v=>{fItem=v;render()};
  const cfS=Combo($("#fSup"),{placeholder:"All suppliers",allLabel:"All suppliers",clearable:true,options:()=>lists.supplier.map(n=>({value:n,label:n}))});
  cfS.set(fSup);cfS.onpick=v=>{fSup=v;render()};
  $("#fDate").onchange=e=>{fDate=e.target.value;render()};
  $("#fClear").onclick=()=>{fItem=fSup=fDate="";query="";render()};
  $("#seg").onclick=e=>{const b=e.target.closest("button");if(b){filter=b.dataset.f;render()}};
  const qi=$("#q");qi.oninput=()=>{query=qi.value;const pos=qi.selectionStart;render();const n=$("#q");n.focus();n.setSelectionRange(pos,pos)};
  app.querySelector("tbody").onclick=tableClick;
}
function rowHtml(r){
  const s=r.s,open=expanded.has(s.id),pct=Math.min(100,Math.round(r.got/s.qty*100));
  const arr=arrivals.filter(a=>a.saudaId===s.id).sort((a,b)=>a.date.localeCompare(b.date)||a.id-b.id);
  let h=`<tr class="main">
    <td><button class="exp" data-act="exp" data-id="${s.id}" title="Show arrivals">${open?"▼":"▶"}</button></td>
    <td>${s.id}</td><td>${fmtDate(s.date)}</td><td><b>${esc(s.item)}</b></td><td>${esc(s.supplier)}</td><td>${esc(s.broker)}</td>
    <td class="num">${fmt(s.rate)}</td><td class="num">${fmt(s.qty)}</td><td class="num">${s.wt?fmt(s.wt):"–"}</td><td class="num">${s.wt?fmt(s.wt*s.qty):"–"}</td>
    <td class="num">${fmt(r.got)}${s.wt?`<div class="sub">${fmt(r.got*s.wt)} kg</div>`:""}<div class="bar"><i style="width:${pct}%"></i></div></td>
    <td class="num ${r.bal<0?"neg":""}"><b>${fmt(r.bal)}</b>${s.wt?`<div class="sub">${fmt(r.bal*s.wt)} kg</div>`:""}</td>
    <td><span class="badge b-${r.status}">${r.status}</span></td>
    <td class="actions"><button class="sm primary" data-act="recv" data-id="${s.id}">Receive</button>
      <button class="sm" data-act="edit" data-id="${s.id}">Edit</button>
      <button class="sm danger" data-act="del" data-id="${s.id}">Delete</button></td></tr>`;
  if(open)h+=`<tr class="hist"><td colspan="14"><h4>Arrivals for sauda #${s.id}</h4>${arr.length?`<table><thead><tr><th>Arrival date</th><th class="num">Bags</th><th class="num">Weight (kg)</th><th class="num">Balance after (bags)</th><th></th></tr></thead><tbody>${(()=>{let run=s.qty;return arr.map(a=>{run-=a.bags;return `<tr><td>${fmtDate(a.date)}</td><td class="num">${fmt(a.bags)}</td><td class="num">${s.wt?fmt(a.bags*s.wt):"–"}</td><td class="num ${run<0?"neg":""}">${fmt(run)}</td><td><button class="sm danger" data-act="delarr" data-id="${a.id}">Remove</button></td></tr>`}).join("")})()}</tbody></table>`:`<span style="color:var(--muted)">Nothing received yet.</span>`}</td></tr>`;
  return h;
}
function tableClick(e){
  const b=e.target.closest("button[data-act]");if(!b)return;
  const id=+b.dataset.id,act=b.dataset.act;
  if(act==="exp"){expanded.has(id)?expanded.delete(id):expanded.add(id);render()}
  else if(act==="recv")openArrival(id);
  else if(act==="edit")openSauda(id);
  else if(act==="del"){
    const s=sauda.find(x=>x.id===id),n=arrivals.filter(a=>a.saudaId===id).length;
    if(confirm(`Delete sauda #${id} (${s.item} – ${s.supplier})?`+(n?`\n\nThis will also delete its ${n} arrival record(s).`:""))){
      sauda=sauda.filter(x=>x.id!==id);arrivals=arrivals.filter(a=>a.saudaId!==id);persist();render();toast("Sauda deleted")}
  }
  else if(act==="delarr"){
    if(confirm("Remove this arrival? The balance will go back up.")){arrivals=arrivals.filter(a=>a.id!==id);persist();render();toast("Arrival removed")}
  }
}
function renderWelcome(app){
  app.innerHTML=`<div class="welcome"><h2>Sauda Manager</h2>
    <p>Your data is kept in an Excel file on your computer.</p>
    <div class="stack">
      <button class="primary big" id="wReconnect" hidden></button>
      <button class="${fallbackMode?"primary ":""}big" id="wNew">Create a new Excel file</button>
      <button class="big" id="wOpen">Open an existing Excel file</button>
    </div>
    ${fallbackMode?`<small>${inFrame?"This page is open inside a preview, where browsers block saving into a file.":"This browser can't save straight into the file."} For <b>automatic saving</b>, download <b>Sauda-Manager.html</b> and double-click it to open it in <b>Google Chrome</b> or <b>Microsoft Edge</b>. Until then you can still work here and use the Download button to save an Excel copy.</small>`:`<small>Pick the file once. After that, every entry is saved into it automatically.</small>`}</div>`;
  $("#wNew").onclick=pickNew;$("#wOpen").onclick=pickOpen;
  if(!fallbackMode)kvGet("file").then(h=>{if(h){const b=$("#wReconnect");if(!b)return;b.hidden=false;b.textContent="Continue with "+h.name;b.onclick=reconnect}});
}

/* ---------------- searchable dropdown ---------------- */
let activeCombo=null;
window.addEventListener("resize",()=>activeCombo&&activeCombo());
window.addEventListener("scroll",()=>activeCombo&&activeCombo(),true);
function Combo(root,o){
  root.classList.add("combo");
  root.innerHTML=`<input class="ci" autocomplete="off" placeholder="${esc(o.placeholder||"Type to search…")}"><span class="caret">▾</span><div class="cl" hidden></div>`;
  const inp=root.querySelector(".ci"),list=root.querySelector(".cl");
  let value="",label="",items=[],act=-1,open=false;
  const norm=s=>String(s).toLowerCase();
  const api={
    get value(){return value},
    set(v,l){value=v==null?"":String(v);label=value?(l!=null?l:value):"";inp.value=label},
    setValue(v){const x=v===""||v==null?null:o.options().find(z=>z.value===String(v));api.set(v,x?x.label:v)},
    focus(){inp.focus()},
    onpick:null
  };
  function build(typed){
    const q=norm(typed.trim()),all=o.options();
    let m=q?all.filter(x=>norm(x.label+" "+(x.sub||"")+" "+(x.search||"")).includes(q)):all;
    const more=m.length>60;m=m.slice(0,60);items=[];
    if(!q&&o.allLabel)items.push({value:"",label:o.allLabel});
    if(!q&&o.noneLabel)items.push({value:"",label:o.noneLabel});
    items.push(...m);
    if(o.allowNew&&q&&!all.some(x=>norm(x.label)===q))items.push({isNew:true,value:typed.trim(),label:`＋ Add "${typed.trim()}" as new ${o.noun||"name"}`});
    act=q&&items.length?0:-1;
    list.innerHTML=items.length?items.map((x,i)=>`<div class="co${x.isNew?" new":""}${i===act?" on":""}" data-i="${i}">${esc(x.label)}${x.sub?`<span class="sb"> · ${esc(x.sub)}</span>`:""}</div>`).join("")+(more?`<div class="cm">Showing the first 60 – keep typing to narrow down</div>`:""):`<div class="cm">No match</div>`;
  }
  function place(){
    const r=inp.getBoundingClientRect(),vh=window.innerHeight,below=vh-r.bottom-12,above=r.top-12,up=below<170&&above>below;
    list.style.left=r.left+"px";list.style.width=r.width+"px";list.style.maxHeight=Math.max(110,Math.min(280,up?above:below))+"px";
    if(up){list.style.top="auto";list.style.bottom=(vh-r.top+4)+"px"}else{list.style.bottom="auto";list.style.top=(r.bottom+4)+"px"}
  }
  const show=t=>{build(t);list.hidden=false;open=true;place();activeCombo=place};
  const hide=()=>{list.hidden=true;open=false;if(activeCombo===place)activeCombo=null};
  function mark(){[...list.children].forEach((c,i)=>c.classList.toggle("on",i===act));const el=list.children[act];if(el&&el.scrollIntoView)el.scrollIntoView({block:"nearest"})}
  function pick(x){
    if(!x)return;
    if(x.isNew){const name=o.onNew(x.value);if(!name)return;api.set(name)}else api.set(x.value,x.label);
    hide();if(api.onpick)api.onpick(value);
  }
  inp.addEventListener("focus",()=>{inp.select();show("")});
  inp.addEventListener("click",()=>{if(!open)show("")});
  inp.addEventListener("input",()=>show(inp.value));
  inp.addEventListener("keydown",e=>{
    if(e.key==="ArrowDown"||e.key==="ArrowUp"){
      e.preventDefault();
      if(!open){show(inp.value===label?"":inp.value);return}
      if(items.length){act=(act+(e.key==="ArrowDown"?1:-1)+items.length)%items.length;mark()}
    }else if(e.key==="Enter"&&open){e.preventDefault();if(act>=0)pick(items[act])}
    else if(e.key==="Escape"&&open){e.preventDefault();e.stopPropagation();inp.value=label;hide()}
  });
  list.addEventListener("mousedown",e=>{e.preventDefault();const d=e.target.closest(".co");if(d)pick(items[+d.dataset.i])});
  inp.addEventListener("blur",()=>{
    hide();const t=inp.value.trim();if(t===label)return;
    const ex=o.options().find(x=>norm(x.label)===norm(t));
    if(ex){api.set(ex.value,ex.label);if(api.onpick)api.onpick(value)}
    else if(t===""&&(o.clearable||o.allLabel)){api.set("");if(api.onpick)api.onpick("")}
    else inp.value=label;
  });
  return api;
}

/* ---------------- Sauda dialog ---------------- */
const dS=$("#dlgSauda"),dA=$("#dlgArr");
function openSauda(id){
  editingId=id||null;$("#sErr").textContent="";
  const s=id?sauda.find(x=>x.id===id):null;
  $("#saudaTitle").textContent=s?`Edit Sauda #${s.id}`:"New Sauda";
  $("#sDate").value=s?s.date:today();
  CB.item.set(s?s.item:"");CB.supplier.set(s?s.supplier:"");CB.broker.set(s?s.broker:"");
  $("#sRate").value=s?s.rate:"";$("#sQty").value=s?s.qty:"";$("#sWt").value=s&&s.wt?s.wt:"";
  updTotal();dS.showModal();(s?$("#sQty"):CB.item).focus();
}
const CB={};
KINDS.forEach(([k,,label])=>{
  CB[k]=Combo($(k==="item"?"#sItem":k==="supplier"?"#sSupplier":"#sBroker"),{
    options:()=>lists[k].map(n=>({value:n,label:n})),
    allowNew:true,noun:label.toLowerCase(),clearable:k==="broker",noneLabel:k==="broker"?"— none —":"",
    placeholder:k==="broker"?"optional – type to search":`Type to search ${label.toLowerCase()}…`,
    onNew:name=>addToList(k,name)});
});
function addToList(k,name){
  const ex=lists[k].find(n=>n.toLowerCase()===name.toLowerCase());if(ex)return ex;
  lists[k].push(name);sortNames(lists[k]);persist();return name;
}
function askName(title,initial,kind,oldName){
  return new Promise(res=>{
    const d=$("#dlgName");$("#nTitle").textContent=title;$("#nName").value=initial||"";$("#nErr").textContent="";
    let done=false;const finish=v=>{if(done)return;done=true;if(d.open)d.close();res(v)};
    $("#fName").onsubmit=e=>{e.preventDefault();const v=$("#nName").value.trim();
      if(!v){$("#nErr").textContent="Please type a name.";return}
      const dup=lists[kind].find(x=>x.toLowerCase()===v.toLowerCase()&&x!==oldName);
      if(dup){if(oldName===undefined)return finish(dup);$("#nErr").textContent=`"${dup}" already exists.`;return}
      finish(v)};
    $("#nCancel").onclick=()=>finish(null);
    d.oncancel=()=>{if(!done){done=true;res(null)}};
    d.showModal();$("#nName").focus();$("#nName").select();
  });
}
function updTotal(){const r=+$("#sRate").value||0,q=+$("#sQty").value||0,w=+$("#sWt").value||0;$("#sTotal").innerHTML=`Total value: <b>Rs ${fmt(r*q)}</b> (${fmt(q)} bags × Rs ${fmt(r)})<br>Total weight: <b>${fmt(q*w)} kg</b> (${fmt(q)} bags × ${fmt(w)} kg)`}
$("#sRate").oninput=$("#sQty").oninput=$("#sWt").oninput=updTotal;
$("#sCancel").onclick=()=>dS.close();
$("#fSauda").onsubmit=e=>{
  e.preventDefault();
  const rec={date:$("#sDate").value,item:CB.item.value,supplier:CB.supplier.value,broker:CB.broker.value,rate:+$("#sRate").value,qty:Math.round(+$("#sQty").value),wt:+$("#sWt").value};
  const err=m=>{$("#sErr").textContent=m};
  if(!rec.date||!rec.item||!rec.supplier)return err("Please pick the item and supplier from the list (or add a new one).");
  if(!(rec.qty>0))return err("Quantity must be at least 1 bag.");
  if(!(rec.rate>=0)||$("#sRate").value==="")return err("Please enter the rate.");
  if(!(rec.wt>0))return err("Please enter the weight of one bag in kg.");
  if(editingId){
    const got=arrivedOf(editingId);
    const first=arrivals.filter(a=>a.saudaId===editingId).map(a=>a.date).sort()[0];
    if(first&&rec.date>first)return err(`An arrival is dated ${fmtDate(first)} – sauda date can't be after it.`);
    Object.assign(sauda.find(x=>x.id===editingId),rec);toast("Sauda updated");
  }else{
    const id=sauda.reduce((m,x)=>Math.max(m,x.id),0)+1;sauda.push({id,...rec});toast(`Sauda #${id} saved`);filter=filter==="done"?"open":filter;
  }
  dS.close();persist();render();
};

/* ---------------- Manage lists ---------------- */
let lTab="item";
function openLists(){drawLists();$("#dlgLists").showModal();$("#lNew").focus()}
function drawLists(){
  $("#lTabs").innerHTML=KINDS.map(([k,,l])=>`<button type="button" data-k="${k}" class="${lTab===k?"on":""}">${l}s (${lists[k].length})</button>`).join("");
  const label=KINDS.find(x=>x[0]===lTab)[2];$("#lNew").placeholder=`Type a new ${label.toLowerCase()} name…`;
  const names=lists[lTab];
  $("#lList").innerHTML=names.length?names.map((n,i)=>{const used=sauda.filter(s=>s[lTab]===n).length;
    return `<div class="lrow"><span class="n">${esc(n)}</span><span class="u">${used?`used in ${used} sauda${used>1?"s":""}`:"not used yet"}</span>
    <button type="button" class="sm" data-a="ren" data-i="${i}">Rename</button>
    <button type="button" class="sm danger" data-a="del" data-i="${i}" ${used?'disabled title="In use – can\'t delete"':""}>Delete</button></div>`}).join("")
    :`<div class="empty">No ${label.toLowerCase()}s yet. Add the first one above.</div>`;
}
$("#lTabs").onclick=e=>{const b=e.target.closest("button");if(b){lTab=b.dataset.k;drawLists();$("#lNew").focus()}};
$("#lForm").onsubmit=e=>{e.preventDefault();const v=$("#lNew").value.trim();if(!v)return;
  const had=lists[lTab].some(n=>n.toLowerCase()===v.toLowerCase());
  if(had)toast("Already in the list");else{addToList(lTab,v);toast("Added "+v)}
  $("#lNew").value="";drawLists();$("#lNew").focus()};
$("#lList").onclick=async e=>{
  const b=e.target.closest("button[data-a]");if(!b)return;
  const old=lists[lTab][+b.dataset.i];
  if(b.dataset.a==="del"){if(confirm(`Delete "${old}" from the list?`)){lists[lTab]=lists[lTab].filter(n=>n!==old);persist();drawLists()}}
  else{
    const nn=await askName(`Rename "${old}"`,old,lTab,old);
    if(nn&&nn!==old){lists[lTab][+b.dataset.i]=nn;sortNames(lists[lTab]);sauda.forEach(s=>{if(s[lTab]===old)s[lTab]=nn});persist();drawLists();toast("Renamed everywhere")}
  }
};
$("#lClose").onclick=()=>$("#dlgLists").close();
$("#dlgLists").addEventListener("close",render);

/* ---------------- Arrival dialog ---------------- */
const openRowsList=()=>{
  const all=$("#aAll").checked;
  return sauda.map(s=>({s,...infoOf(s)})).filter(r=>all||isOpen(r)).sort((a,b)=>(isOpen(b)-isOpen(a))||b.s.date.localeCompare(a.s.date)||b.s.id-a.s.id)};
const cArr=Combo($("#aSauda"),{
  placeholder:"Type to search sauda…",
  options:()=>openRowsList().map(r=>({value:String(r.s.id),label:`#${r.s.id} · ${r.s.item} · ${r.s.supplier}`,sub:`${fmtDate(r.s.date)} · balance ${fmt(r.bal)} bags${isOpen(r)?"":" · "+r.status.toLowerCase()}`,search:r.s.broker}))});
cArr.onpick=()=>{updArr();$("#aBags").focus()};
$("#aAll").onchange=()=>{if(cArr.value&&!openRowsList().some(r=>String(r.s.id)===cArr.value))cArr.set("");updArr()};
function openArrival(id){
  if(!sauda.length){toast("Add a sauda first, then record its arrivals.");return}
  const target=id?sauda.find(x=>x.id===id):null;
  $("#aAll").checked=!!target&&!isOpen(infoOf(target));          // Receive on a completed sauda: include completed ones
  if(!target&&!sauda.some(s=>isOpen(infoOf(s))))$("#aAll").checked=true;   // nothing open at all
  const rows=openRowsList();
  const pre=target?target.id:(rows.length===1?rows[0].s.id:null);
  pre?cArr.setValue(pre):cArr.set("");
  $("#aDate").value=today();$("#aBags").value="";$("#aErr").textContent="";
  updArr();dA.showModal();(pre?$("#aBags"):cArr).focus();
}
function updArr(){
  const s=sauda.find(x=>x.id===+cArr.value);
  if(!s){$("#aInfo").className="info";$("#aInfo").textContent="Search and choose a sauda above.";return}
  const i=infoOf(s),b=Math.round(+$("#aBags").value)||0,after=i.bal-b,el=$("#aInfo");
  el.className="info"+(after<0?" warn":"");
  el.innerHTML=`Ordered ${fmt(s.qty)} · received so far ${fmt(i.got)} · due ${fmt(i.bal)}`+(s.wt?` · ${fmt(s.wt)} kg/bag`:"")+(b?`<br><b>Balance after this arrival: ${fmt(after)}</b>${after<0?` – <b>${fmt(-after)} bags more than the sauda</b>`:""} · weight ${fmt(b*s.wt)} kg · value Rs ${fmt(b*s.rate)}`:"");
}
$("#aBags").oninput=updArr;
$("#aCancel").onclick=()=>dA.close();
$("#fArr").onsubmit=e=>{
  e.preventDefault();
  const err=m=>{$("#aErr").textContent=m};
  const s=sauda.find(x=>x.id===+cArr.value);if(!s)return err("Please choose a sauda from the list.");
  const i=infoOf(s),bags=Math.round(+$("#aBags").value),date=$("#aDate").value;
  if(!date)return err("Please enter the arrival date.");
  if(date<s.date)return err(`Arrival can't be before the sauda date (${fmtDate(s.date)}).`);
  if(!(bags>0))return err("Enter the number of bags received.");
  const id=arrivals.reduce((m,x)=>Math.max(m,x.id),0)+1;
  arrivals.push({id,saudaId:s.id,date,bags});
  dA.close();persist();expanded.add(s.id);render();
  toast(`${fmt(bags)} bags received – balance ${fmt(i.bal-bags)}`+(i.bal-bags<0?" (more than the sauda)":""));
};

/* ---------------- login ---------------- */
const AUTH_KEY="sauda-auth";
let authed=false,authMode=null,pendingCode="",fails=0,lockUntil=0;
try{authed=sessionStorage.getItem("sauda-session")==="1"&&!!localStorage.getItem(AUTH_KEY)}catch(e){}
const getAuth=()=>{try{return JSON.parse(localStorage.getItem(AUTH_KEY)||"null")}catch(e){return null}};
const putAuth=a=>localStorage.setItem(AUTH_KEY,JSON.stringify(a));
const hexOf=b=>[...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,"0")).join("");
const hasSubtle=()=>!!(window.crypto&&crypto.subtle&&crypto.subtle.importKey);
function rand(n){const b=new Uint8Array(n);if(window.crypto&&crypto.getRandomValues)crypto.getRandomValues(b);else for(let i=0;i<n;i++)b[i]=Math.floor(Math.random()*256);return hexOf(b)}
function sha256hex(msg){
  const rotr=(x,n)=>(x>>>n)|(x<<(32-n)),K=[],H=[],fr=x=>((x-Math.floor(x))*4294967296)|0;
  for(let p=2,c=0;c<64;p++){let ok=true;for(let d=2;d*d<=p;d++)if(p%d===0){ok=false;break}if(ok){if(c<8)H[c]=fr(Math.sqrt(p));K[c]=fr(Math.cbrt(p));c++}}
  const bytes=[...new TextEncoder().encode(msg)],l=bytes.length*8;
  bytes.push(0x80);while(bytes.length%64!==56)bytes.push(0);
  for(let i=7;i>=0;i--)bytes.push(i>=4?0:(l>>>(i*8))&255);
  const h=H.slice(),w=new Array(64);
  for(let o=0;o<bytes.length;o+=64){
    for(let i=0;i<16;i++)w[i]=(bytes[o+4*i]<<24)|(bytes[o+4*i+1]<<16)|(bytes[o+4*i+2]<<8)|bytes[o+4*i+3];
    for(let i=16;i<64;i++){const s0=rotr(w[i-15],7)^rotr(w[i-15],18)^(w[i-15]>>>3),s1=rotr(w[i-2],17)^rotr(w[i-2],19)^(w[i-2]>>>10);w[i]=(w[i-16]+s0+w[i-7]+s1)|0}
    let [a,b,c,d,e,f,g,hh]=h;
    for(let i=0;i<64;i++){const S1=rotr(e,6)^rotr(e,11)^rotr(e,25),ch=(e&f)^(~e&g),t1=(hh+S1+ch+K[i]+w[i])|0,S0=rotr(a,2)^rotr(a,13)^rotr(a,22),mj=(a&b)^(a&c)^(b&c),t2=(S0+mj)|0;hh=g;g=f;f=e;e=(d+t1)|0;d=c;c=b;b=a;a=(t1+t2)|0}
    h[0]=(h[0]+a)|0;h[1]=(h[1]+b)|0;h[2]=(h[2]+c)|0;h[3]=(h[3]+d)|0;h[4]=(h[4]+e)|0;h[5]=(h[5]+f)|0;h[6]=(h[6]+g)|0;h[7]=(h[7]+hh)|0;
  }
  return h.map(x=>(x>>>0).toString(16).padStart(8,"0")).join("");
}
async function hashPw(pw,salt,m){
  if(m==="pbkdf2"){
    const key=await crypto.subtle.importKey("raw",new TextEncoder().encode(pw),"PBKDF2",false,["deriveBits"]);
    return hexOf(await crypto.subtle.deriveBits({name:"PBKDF2",hash:"SHA-256",salt:new TextEncoder().encode(salt),iterations:150000},key,256));
  }
  let x=sha256hex(salt+"|"+pw);for(let i=0;i<4000;i++)x=sha256hex(x+salt);return x;
}
const newMethod=()=>hasSubtle()?"pbkdf2":"sha";
const normCode=s=>String(s).toUpperCase().replace(/[^A-Z0-9]/g,"");
function makeCode(){const ch="ABCDEFGHJKLMNPQRSTUVWXYZ23456789",r=rand(16);let s="";for(let i=0;i<16;i++)s+=ch[parseInt(r.substr(i*2,2),16)%ch.length];return s.match(/.{4}/g).join("-")}
function setAuthed(v){authed=v;try{v?sessionStorage.setItem("sauda-session","1"):sessionStorage.removeItem("sauda-session")}catch(e){}}
function updateHeader(){
  const a=getAuth();
  $("#who").hidden=!authed;$("#who").textContent=authed&&a?"👤 "+a.user:"";
  $("#btnPw").hidden=!authed;$("#btnOut").hidden=!authed;
  $("#btnSwitch").hidden=!(authed&&fileName);
  if(!authed){$("#status").hidden=true;$("#btnDownload").hidden=true}
}
function logout(){
  if(dirty&&!confirm("You have changes that were not downloaded. Log out anyway?"))return;
  setAuthed(false);handle=null;fileName="";sauda=[];arrivals=[];lists={item:[],supplier:[],broker:[]};dirty=false;authMode=null;render();
}
function renderAuth(app){
  const a=getAuth();let mode=authMode||(a?"login":"setup");
  if(!a&&mode!=="code")mode="setup";
  const box=inner=>{app.innerHTML=`<div class="welcome auth"><h2>Sauda Manager</h2>${inner}</div>`};
  const err=m=>{const e=$("#ae");if(e)e.textContent=m};
  if(mode==="login"){
    box(`<p>Log in to continue</p><form id="fa" class="authform">
      <div><label>Username</label><input id="au" autocomplete="username" required></div>
      <div><label>Password</label><input id="ap" type="password" autocomplete="current-password" required></div>
      <div class="err-msg" id="ae"></div>
      <button class="primary big" type="submit">Log in</button>
      <button type="button" class="linkbtn" id="aForgot">Forgot password?</button></form>`);
    $("#au").value=a.user;$("#ap").focus();
    $("#fa").onsubmit=async e=>{
      e.preventDefault();
      if(Date.now()<lockUntil)return err(`Too many wrong attempts. Wait ${Math.ceil((lockUntil-Date.now())/1000)} seconds.`);
      const ok=$("#au").value.trim().toLowerCase()===a.user.toLowerCase()&&(await hashPw($("#ap").value,a.salt,a.m))===a.hash;
      if(ok){fails=0;setAuthed(true);authMode=null;render()}
      else{fails++;if(fails>=5){lockUntil=Date.now()+30000;fails=0}err("Wrong username or password.");$("#ap").value="";$("#ap").focus()}
    };
    $("#aForgot").onclick=()=>{authMode="reset";render()};
  }else if(mode==="setup"){
    box(`<p>First time here – create your login</p><form id="fa" class="authform">
      <div><label>Username</label><input id="au" autocomplete="username" required value="admin"></div>
      <div><label>Password (at least 6 characters)</label><input id="ap" type="password" autocomplete="new-password" required></div>
      <div><label>Repeat password</label><input id="ap2" type="password" autocomplete="new-password" required></div>
      <div class="err-msg" id="ae"></div>
      <button class="primary big" type="submit">Create login</button></form>
      <small>The login is saved in this browser on this device.</small>`);
    $("#au").select();
    $("#fa").onsubmit=async e=>{
      e.preventDefault();
      const user=$("#au").value.trim(),pw=$("#ap").value;
      if(!user)return err("Please enter a username.");
      if(pw.length<6)return err("Password must be at least 6 characters.");
      if(pw!==$("#ap2").value)return err("The two passwords do not match.");
      const m=newMethod(),salt=rand(16),rsalt=rand(16),code=makeCode();
      const rec={user,m,salt,hash:await hashPw(pw,salt,m),rsalt,rhash:await hashPw(normCode(code),rsalt,m)};
      try{putAuth(rec)}catch(x){return err("This browser cannot save the login (private mode or blocked storage).")}
      pendingCode=code;authMode="code";render();
    };
  }else if(mode==="code"){
    box(`<p>Your login is ready. Write down this <b>recovery code</b> and keep it safe. It is the only way to reset a forgotten password.</p>
      <div class="code">${pendingCode}</div>
      <label class="chk" style="justify-content:center"><input type="checkbox" id="ack"> I have saved the recovery code</label>
      <div style="margin-top:16px"><button class="primary big" id="aGo" disabled>Continue</button></div>`);
    $("#ack").onchange=e=>{$("#aGo").disabled=!e.target.checked};
    $("#aGo").onclick=()=>{pendingCode="";authMode=null;setAuthed(true);render()};
  }else{ // reset
    box(`<p>Enter your recovery code and choose a new password</p><form id="fa" class="authform">
      <div><label>Recovery code</label><input id="ac" placeholder="XXXX-XXXX-XXXX-XXXX" autocomplete="off" required></div>
      <div><label>New password (at least 6 characters)</label><input id="ap" type="password" autocomplete="new-password" required></div>
      <div><label>Repeat new password</label><input id="ap2" type="password" autocomplete="new-password" required></div>
      <div class="err-msg" id="ae"></div>
      <button class="primary big" type="submit">Set new password</button>
      <button type="button" class="linkbtn" id="aBack">Back to log in</button></form>`);
    $("#ac").focus();
    $("#aBack").onclick=()=>{authMode=null;render()};
    $("#fa").onsubmit=async e=>{
      e.preventDefault();
      if(Date.now()<lockUntil)return err(`Too many wrong attempts. Wait ${Math.ceil((lockUntil-Date.now())/1000)} seconds.`);
      const pw=$("#ap").value;
      if(pw.length<6)return err("Password must be at least 6 characters.");
      if(pw!==$("#ap2").value)return err("The two passwords do not match.");
      if((await hashPw(normCode($("#ac").value),a.rsalt,a.m))!==a.rhash){fails++;if(fails>=5){lockUntil=Date.now()+30000;fails=0}return err("That recovery code is not correct.")}
      const salt=rand(16);putAuth({...a,salt,hash:await hashPw(pw,salt,a.m)});
      fails=0;authMode=null;render();toast("Password changed. Please log in.");
    };
  }
}
$("#btnOut").onclick=logout;
$("#btnPw").onclick=()=>{["#pwOld","#pwNew","#pwNew2"].forEach(s=>$(s).value="");$("#pwErr").textContent="";$("#dlgPw").showModal();$("#pwOld").focus()};
$("#pwCancel").onclick=()=>$("#dlgPw").close();
$("#fPw").onsubmit=async e=>{
  e.preventDefault();const a=getAuth(),er=m=>{$("#pwErr").textContent=m};
  if(!a)return er("No login is set up.");
  if((await hashPw($("#pwOld").value,a.salt,a.m))!==a.hash)return er("Current password is not correct.");
  if($("#pwNew").value.length<6)return er("New password must be at least 6 characters.");
  if($("#pwNew").value!==$("#pwNew2").value)return er("The new passwords do not match.");
  const salt=rand(16);putAuth({...a,salt,hash:await hashPw($("#pwNew").value,salt,a.m)});
  $("#dlgPw").close();toast("Password changed");
};

/* ---------------- boot ---------------- */
$("#btnDownload").onclick=downloadCopy;
$("#btnSwitch").onclick=()=>{
  if(dirty&&!confirm("You have changes that were not downloaded. Leave anyway?"))return;
  handle=null;fileName="";sauda=[];arrivals=[];lists={item:[],supplier:[],broker:[]};$("#status").hidden=true;$("#btnDownload").hidden=true;render();
};
window.addEventListener("beforeunload",e=>{if(dirty){e.preventDefault();e.returnValue=""}});
window.__sauda={get state(){return {sauda,arrivals,lists}},workbookBytes,parseWorkbook,sha256hex,hashPw};
render();
})();
