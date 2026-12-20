
import React,{useState,useMemo,useRef,useEffect} from "react";
import {createRoot} from "react-dom/client";
import * as XLSX from "xlsx";
import {clean,defReq,MODES} from "./engine.js";

const P={sheet:"M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8zM14 2v6h6M8 13h8M8 17h8M12 13v8",
doc:"M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8zM14 2v6h6M16 13H8M16 17H8M10 9H8",
grid:"M3 3h18v18H3zM3 9h18M3 15h18M9 3v18",trash:"M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v5M14 11v5",
warn:"M12 9v4M12 17h.01M10.3 3.9L1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z",
okc:"M22 11.08V12a10 10 0 1 1-5.93-9.14M22 4L12 14.01l-3-3",check:"M20 6L9 17l-5-5",
copy:"M9 9h11v11H9zM5 15H4V4h11v1",circle:"M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20z",
search:"M11 3a8 8 0 1 0 0 16 8 8 0 0 0 0-16zM21 21l-4.3-4.3",
refresh:"M3 12a9 9 0 0 1 15-6.7L21 8M21 3v5h-5M21 12a9 9 0 0 1-15 6.7L3 16M3 21v-5h5",
spark:"M12 3l1.9 5.8L20 11l-6.1 2.2L12 19l-1.9-5.8L4 11l6.1-2.2zM19 3v4M21 5h-4",
down:"M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3",
cpu:"M5 5h14v14H5zM9 9h6v6H9zM9 1v4M15 1v4M9 19v4M15 19v4M19 9h4M19 14h4M1 9h4M1 14h4",
chev:"M6 9l6 6 6-6",arrow:"M5 12h14M13 6l6 6-6 6"};
const Ic=({n,s=16,c="",w=2})=><svg width={s} height={s} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={w} strokeLinecap="round" strokeLinejoin="round" className={c}><path d={P[n]}/></svg>;

/* ---------- Sample data (40 rows: 28 clean, 6 duplicates, 6 incomplete) ---------- */
const comma=n=>n.toLocaleString("en-US");

/* ---------- Cleaning engine ---------- */
const PK="dc_presets",readP=()=>{try{return JSON.parse(localStorage.getItem(PK)||"[]")}catch(e){return[]}};
function cleanedBytes(rs){const ws=XLSX.utils.aoa_to_sheet([rs.H,...rs.clean.map(r=>r.cells)]);
 rs.clean.forEach((r,n)=>Object.entries(r.nums).forEach(([c,v])=>{ws[XLSX.utils.encode_cell({r:n+1,c:+c})]={t:"n",v,z:Number.isInteger(v)?`"${rs.cur}"#,##0`:`"${rs.cur}"#,##0.00`}}));
 ws["!cols"]=rs.H.map(h=>({wch:Math.max(12,h.length+4)}));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Cleaned Data");
 return new Uint8Array(XLSX.write(wb,{type:"array",bookType:"xlsx"}))}
const BIG_BYTES=6*1024*1024,FREE_ROWS=1000;
const fmtSize=b=>b>=1048576?(b/1048576).toFixed(1)+" MB":Math.max(1,Math.round(b/1024))+" KB";
const fmtTime=s=>{s=Math.round(s||0);const m=Math.floor(s/60);return m?`${m}m ${s%60}s`:`${s}s`};
const doneProg=(r,ms)=>({state:"done",phase:"Completed",pct:100,rows:r.total,rps:ms>0?Math.round(r.total/(ms/1000)):0,elapsed:ms/1000,eta:0,live:{clean:r.clean.length,dupes:r.dupes.length,inc:r.inc.length,inv:r.inv.length}});
const DEF_OPT={region:"US",cur:"$",dates:true,emailCheck:true,fuzzy:true,sens:"balanced",askDupes:true};
const DEF_RULES={incomplete:true,dedupe:true,format:true,text:true};

/* ---------- UI ---------- */
const BORDER="#26334D";
const FREE_LIMIT=25;
function Section({label,children,cls="",id}){
 return <section id={id} className={"rounded-xl overflow-hidden flex flex-col "+cls} style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
  <div className="px-6 py-3.5 text-[11px] font-semibold tracking-wider uppercase text-slate-400" style={{borderBottom:`1px solid ${BORDER}`,background:"#111A2E"}}>{label}</div>
  <div className="flex-1 flex flex-col">{children}</div></section>}
const Check=({on,set,label,sub,children})=><div>
 <label className="flex items-start gap-3 cursor-pointer select-none">
  <span onClick={e=>{e.preventDefault();set(!on)}} className="mt-0.5 h-5 w-5 rounded grid place-items-center shrink-0" style={{background:on?"#10B981":"#1E293B",border:`1px solid ${on?"#10B981":"#475569"}`}}>{on&&<Ic n="check" s={13} w={3} c="text-white"/>}</span>
  <span><span className="block text-[15px] text-slate-100">{label}</span>{sub&&<span className="block text-[13px] text-slate-400 mt-0.5">{sub}</span>}</span></label>
 {children}</div>;

function App(){
 const [raw,setRaw]=useState(null),[req,setReq]=useState(new Set()),[rules,setRules]=useState(DEF_RULES),[mode,setMode]=useState("name_phone");
 const [res,setRes]=useState(null),[running,setRunning]=useState(false),[tab,setTab]=useState("clean"),[q,setQ]=useState(""),[msg,setMsg]=useState(""),[drag,setDrag]=useState(false);
 const [outCols,setOutCols]=useState(new Set()),[wizard,setWizard]=useState(null);
 const [opt,setOpt]=useState(DEF_OPT),[pend,setPend]=useState({}),[dec,setDec]=useState({}),[prog,setProg]=useState({state:"idle"}),[bq,setBq]=useState(null),[review,setReview]=useState(false),[batch,setBatch]=useState(null),[presets,setPresets]=useState(readP),[pname,setPname]=useState(""),[exp,setExp]=useState("xlsx"),[lic,setLic]=useState(null),[showAct,setShowAct]=useState(false),[actKey,setActKey]=useState(""),[actErr,setActErr]=useState("");
 const inp=useRef();

 const load=(d,keepSettings)=>{
  const r=keepSettings?rules:DEF_RULES,m=keepSettings?mode:"name_phone",rq=defReq(d.headers);
  if(!keepSettings){setRules(DEF_RULES);setMode("name_phone")}
  setRaw(d);setReq(rq);setOutCols(new Set(d.headers.map((_,i)=>i)));setWizard(null);setDec({});{const t0=performance.now(),r0=clean(d,rq,r,m,opt);setRes(r0);setProg(doneProg(r0,performance.now()-t0))}setTab("clean");setQ("");setMsg("");
 };
 useEffect(()=>{if(window.desktop)window.desktop.licenseStatus().then(setLic).catch(()=>setLic({licensed:false}));else setLic({licensed:true,name:"Browser preview",plan:"dev"})},[]);

 const choose=(gid,v)=>{const nd={...dec,[gid]:v};setDec(nd);setRes(clean(raw,req,rules,mode,opt,nd))};
 const bulk=k=>{const nd={};if(k!=="first")res.groups.forEach(g=>{nd[g.gid]=k==="all"?"ALL":g.members[g.members.length-1].n});setDec(nd);setRes(clean(raw,req,rules,mode,opt,nd))};
 const savePreset=()=>{const n=pname.trim();if(!n||!raw)return;const H=raw.headers,pr={name:n,rules,opt,mode,req:[...req].map(i=>H[i]),out:[...outCols].map(i=>H[i])};
  const l=[...presets.filter(x=>x.name!==n),pr];try{localStorage.setItem(PK,JSON.stringify(l))}catch(e){}setPresets(l);setPname("");setMsg("Preset \""+n+"\" saved.")};
 const usePreset=n=>{const pr=presets.find(x=>x.name===n);if(!pr||!raw)return;const H=raw.headers,rq=new Set(pr.req.map(h=>H.indexOf(h)).filter(i=>i>=0)),oc=new Set(pr.out.map(h=>H.indexOf(h)).filter(i=>i>=0));
  const oc2=oc.size?oc:new Set(H.map((_,i)=>i));setRules(pr.rules);setOpt(pr.opt);setMode(pr.mode);setReq(rq);setOutCols(oc2);if(!raw.big)setRes(clean(raw,rq,pr.rules,pr.mode,pr.opt,dec));setMsg("Preset \""+n+"\" applied.")};
 const delPreset=n=>{const l=presets.filter(x=>x.name!==n);try{localStorage.setItem(PK,JSON.stringify(l))}catch(e){}setPresets(l)};
 const readBatch=async fl=>{const items=[];
  for(const f of fl){try{const wb=XLSX.read(await f.arrayBuffer(),{type:"array"});
   const aoa=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:"",raw:false}).filter(r=>r.some(c=>String(c).trim()!==""));
   if(aoa.length<2){items.push({name:f.name,error:"No data rows"});continue}
   const headers=aoa[0].map((h,i)=>String(h).trim()||`Column ${i+1}`),rs=clean({headers,rows:aoa.slice(1).map(r=>headers.map((_,i)=>r[i]??""))},defReq(headers),rules,mode,opt,{});
   items.push({name:f.name,rs,total:rs.total,clean:rs.clean.length,dupes:rs.dupes.length,inc:rs.inc.length,inv:rs.inv.length})}catch(e){items.push({name:f.name,error:e.message})}}
  setBatch(items)};
 const saveAll=async()=>{const files=batch.filter(b=>!b.error).map(b=>({name:b.name.replace(/\.[^.]+$/,"")+"_cleaned.xlsx",bytes:cleanedBytes(b.rs)}));
  if(!window.desktop){setMsg("Batch saving works in the desktop app.");return}
  const r=await window.desktop.saveMany(files);if(r.dir){setMsg("Saved "+r.count+" cleaned files to "+r.dir);setBatch(null)}else if(r.error)setMsg(r.error)};
 const pick=fl=>window.desktop&&window.desktop.pathOf?handlePaths(fl.map(f=>({path:window.desktop.pathOf(f),name:f.name,size:f.size}))):(fl.length>1?readBatch(fl):readFile(fl[0]));
 const wbRef=useRef(null);
 useEffect(()=>{if(!raw||raw.big||!res)return;
  const t=setTimeout(()=>{const t0=performance.now(),r=clean(raw,req,rules,mode,opt,dec);setRes(r);setProg(doneProg(r,performance.now()-t0))},250);return()=>clearTimeout(t)},[rules,opt,mode,req]);
 const applyReview=()=>{setDec(pend);setRes(clean(raw,req,rules,mode,opt,pend));setReview(false);setTab("clean")};
 const _unused=0,fileRef=useRef({name:"",size:0});
 const parseSheet=n=>{const aoa=XLSX.utils.sheet_to_json(wbRef.current.Sheets[n],{header:1,defval:"",raw:false}).filter(r=>r.some(c=>String(c).trim()!==""));
  if(aoa.length<2)return null;const headers=aoa[0].map((h,i)=>String(h).trim()||`Column ${i+1}`);
  return{headers,rows:aoa.slice(1).map(r=>headers.map((_,i)=>r[i]??""))}};
 const openSheet=(n,pt)=>{const dd=parseSheet(n);if(!dd){setMsg("Sheet \""+n+"\" has no data rows.");return}
  const names=wbRef.current.SheetNames;
  load({...dd,name:fileRef.current.name+(names.length>1?" · "+n:""),size:fileRef.current.size},true);
  setWizard({type:pt.type,drop:pt.drop,cols:new Set(dd.headers.map((_,i)=>i)),sheet:n,sheets:names})};
 const ingest=(buf,name,size)=>{try{wbRef.current=XLSX.read(buf,{type:"array"});fileRef.current={name,size};
   const names=wbRef.current.SheetNames,first=names.find(n=>parseSheet(n))||names[0];openSheet(first,{type:"clean",drop:true})}
   catch(err){setMsg("Could not read that file: "+err.message)}};
 const readFile=f=>{if(!f)return;const fr=new FileReader();fr.onload=e=>ingest(e.target.result,f.name,f.size);fr.readAsArrayBuffer(f)};
 const handlePaths=async fl=>{
  if(!fl.length)return;
  if(fl.length>1){setBq({files:fl,results:null,started:false});return}
  const f=fl[0],ext=f.name.split(".").pop().toLowerCase();
  try{
   if(f.size>BIG_BYTES&&["xlsx","csv","tsv"].includes(ext)){
    setMsg("Reading file structure…");const ins=await window.desktop.bigInspect(f.path),hd=ins.headers;
    setRaw({headers:hd,rows:[],name:f.name,size:f.size,big:true,path:f.path});setReq(defReq(hd));setOutCols(new Set(hd.map((_,i)=>i)));
    setRes(null);setDec({});setProg({state:"idle"});setTab("clean");setMsg("");setWizard({type:"clean",cols:new Set(hd.map((_,i)=>i)),drop:true})
   }else{const bt=await window.desktop.readFile(f.path);ingest(bt,f.name,f.size)}
  }catch(e){setMsg("Could not open that file: "+(e.message||e))}};
 const openDialog=async()=>{if(window.desktop&&window.desktop.pickFiles){const fl=await window.desktop.pickFiles();if(fl.length)handlePaths(fl)}else inp.current.click()};
 const startBig=async(o={})=>{
  const rl=o.rules||rules,rq=o.req||req,oc=o.out||outCols,H=raw.headers;
  setRes(null);setRunning(true);setProg({state:"running",phase:"Starting…",pct:0,rows:0,rps:0,elapsed:0,eta:null,live:{clean:0,dupes:0,inc:0,inv:0},fileName:raw.name});
  try{const r=await window.desktop.bigStart({files:[raw.path],fmt:exp==="csv"?"csv":"xlsx",settings:{rules:rl,opt,mode,reqNames:[...rq].map(i=>H[i]),outNames:[...oc].map(i=>H[i])}});
   if(r.canceled||r.error){setRunning(false);setProg({state:"idle"});if(r.error)setMsg(r.error)}
   else if(!r.licensed)setMsg("Free mode: only the first "+comma(FREE_ROWS)+" rows are processed and each output file holds "+FREE_LIMIT+" rows. Activate a license to process the whole file.")}
  catch(e){setRunning(false);setProg({state:"error",note:e.message})}};
 const startBatch=async()=>{
  if(!(lic&&lic.licensed))return;
  setRunning(true);setProg({state:"running",phase:"Starting…",pct:0,rows:0,rps:0,elapsed:0,eta:null,live:{clean:0,dupes:0,inc:0,inv:0}});
  try{const r=await window.desktop.bigStart({files:bq.files.map(f=>f.path),fmt:exp==="csv"?"csv":"xlsx",settings:{rules,opt,mode,auto:true}});
   if(r.canceled||r.error){setRunning(false);setProg({state:"idle"});if(r.error)setMsg(r.error)}else setBq(b=>({...b,started:true,results:{}}))}
  catch(e){setRunning(false);setProg({state:"error",note:e.message})}};
 const cancelBig=()=>window.desktop&&window.desktop.bigCancel();
 const openOut=p=>window.desktop&&window.desktop.openPath(p||(res&&res.outDir));
 useEffect(()=>{if(!window.desktop||!window.desktop.onBig)return;
  return window.desktop.onBig(m=>{
   if(m.type==="fileStart")setProg(p=>({...p,state:"running",phase:"Opening file…",file:{i:m.fileIndex,n:m.fileCount},fileName:m.fileName}));
   else if(m.type==="progress")setProg(p=>({...p,state:"running",phase:m.phase,pct:m.pct,rows:m.rows,rps:m.rps,elapsed:m.elapsed,eta:m.eta,live:m.live,file:{i:m.fileIndex,n:m.fileCount},fileName:m.fileName}));
   else if(m.type==="done"){
    if(m.fileCount>1)setBq(b=>b&&{...b,results:{...b.results,[m.fileIndex]:{counts:m.counts,outDir:m.outDir}}});
    else{setRes({big:true,H:m.H,clean:m.preview.clean,dupes:m.preview.dupes,inc:m.preview.inc,inv:m.preview.inv,groups:[],log:[],ix:{},cur:m.cur,total:m.counts.total,changed:m.counts.changed,pct:m.pct,counts:m.counts,missByCol:m.missByCol,files:m.files,outDir:m.outDir,truncated:m.truncated});
     setProg({state:"done",phase:"Completed",pct:100,rows:m.counts.total,rps:m.rps,elapsed:m.elapsed,eta:0,live:{clean:m.counts.clean,dupes:m.counts.dupes,inc:m.counts.inc,inv:m.counts.inv}});setTab("clean")}}
   else if(m.type==="fileError"){setBq(b=>b&&{...b,results:{...b.results,[m.fileIndex]:{error:m.message}}});setProg(p=>({...p,state:"error",note:m.fileName+": "+m.message}))}
   else if(m.type==="allDone"){setRunning(false);setProg(p=>p.state==="running"?{...p,state:"done",phase:"Completed",pct:100}:p)}
   else if(m.type==="cancelled"){setRunning(false);setProg({state:"cancelled"})}})},[]);
 const saveBytes=async(name,out)=>{try{if(window.desktop){const r=await window.desktop.saveXlsx(name,out);if(r&&r.error)setMsg("Save failed: "+r.error)}
   else{const u=URL.createObjectURL(new Blob([out]));const a=document.createElement("a");a.href=u;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(u),2000)}}catch(e){setMsg("Save failed: "+(e.message||e))}};
 const sheetBytes=(rows,cols,extra)=>{const H=cols.map(i=>res.H[i]);
  const ws=XLSX.utils.aoa_to_sheet([extra?[...H,extra[0]]:H,...rows.map(r=>[...cols.map(i=>r.cells[i]),...(extra?[extra[1](r)]:[])])]);
  rows.forEach((r,n)=>cols.forEach((i,p)=>{const v=r.nums[i];if(v!==undefined)ws[XLSX.utils.encode_cell({r:n+1,c:p})]={t:"n",v,z:Number.isInteger(v)?`"${res.cur}"#,##0`:`"${res.cur}"#,##0.00`}}));
  ws["!cols"]=cols.map((i,p)=>({wch:Math.min(36,Math.max(H[p].length+4,12))}));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Data");
  return new Uint8Array(XLSX.write(wb,{type:"array",bookType:"xlsx"}))};
 const freeCut=a=>lic&&lic.licensed?a:a.slice(0,FREE_LIMIT);
 const freeMsg=n=>{if(!(lic&&lic.licensed)&&n>FREE_LIMIT)setMsg("Free mode: saved the first "+FREE_LIMIT+" rows only. Activate a license to save all "+comma(n)+" rows.")};
 const dlTab=()=>{if(!res||res.big||tab==="log")return;const lst=list,nm={clean:"Cleaned_Data",dupes:"Removed_Duplicates",inc:"Incomplete_Rows",inv:"Invalid_Data"}[tab];
  const cols=tab==="clean"?[...outCols].sort((a,b)=>a-b):res.H.map((_,i)=>i);
  saveBytes(nm+".xlsx",sheetBytes(freeCut(lst),cols,tab==="clean"?null:["Reason",r=>r.note]));freeMsg(lst.length)};
 const dlMissing=h=>{const rs=[res.clean,res.dupes,res.inc,res.inv].flat().filter(r=>r.miss.includes(h));
  saveBytes("Missing - "+h.replace(/[\\/:*?"<>|]/g,"_")+".xlsx",sheetBytes(freeCut(rs),res.H.map((_,i)=>i),null));freeMsg(rs.length)};
 const resetAll=()=>{if(running)return;setRaw(null);setRes(null);setReq(new Set());setOutCols(new Set());setDec({});setPend({});setProg({state:"idle"});setTab("clean");setQ("");setMsg("");
  setWizard(null);setReview(false);setBq(null);setRules(DEF_RULES);setOpt(DEF_OPT);setMode("name_phone");wbRef.current=null};
 const openReview=()=>{setPend({...dec});setReview(true)};
 const run=()=>{if(!raw){setMsg("Open an Excel or CSV file first.");return}if(running)return;if(raw.big){startBig();return}
  setRunning(true);setProg({state:"running",phase:"Cleaning…",pct:0,rows:0,rps:0,elapsed:0,eta:null,live:{clean:0,dupes:0,inc:0,inv:0}});
  setTimeout(()=>{const t0=performance.now(),r=clean(raw,req,rules,mode,opt,dec);setRes(r);setProg(doneProg(r,performance.now()-t0));setRunning(false);setTab("clean");if(opt.askDupes&&r.groups.length)openReview()},250)};
const activate=async()=>{setActErr("");if(!window.desktop){setActErr("Licensing works inside the desktop app.");return}
  try{const r=await window.desktop.licenseActivate(actKey);if(r.licensed){setLic(r);setActKey("");setShowAct(false);setMsg("")}else setActErr(r.error||"Activation failed.")}catch(e){setActErr(e.message)}};
 const deactivate=async()=>{try{setLic(await window.desktop.licenseDeactivate())}catch(e){}};
 const apply=()=>{const w=wizard,all=new Set(raw.headers.map((_,i)=>i));
  const oc=w.type==="clean"?all:(w.cols.size?w.cols:all);
  const rq=(w.type==="clean"||w.drop)?new Set(oc):new Set();
  const nr={...rules,incomplete:rq.size>0};
  setOutCols(oc);setReq(rq);setRules(nr);if(raw.big){setWizard(null);startBig({rules:nr,req:rq,out:oc});return}const t0=performance.now(),r=clean(raw,rq,nr,mode,opt,dec);setRes(r);setProg(doneProg(r,performance.now()-t0));setTab("clean");setWizard(null);if(opt.askDupes&&r.groups.length)openReview()};
 const download=async()=>{
  const idx=[...outCols].sort((a,b)=>a-b);
  if(!idx.length){setMsg("Select at least one output column first.");return}
  const full=!!(lic&&lic.licensed),cut=a=>full?a:a.slice(0,FREE_LIMIT),rowsOut=cut(res.clean);
  const freeNote=full||res.clean.length<=FREE_LIMIT?"":"Free mode: exported the first "+FREE_LIMIT+" rows only. Activate a license to export all "+comma(res.clean.length)+" rows.";
  const H=idx.map(i=>res.H[i]);
  const mk=(rows,extra)=>{const ws=XLSX.utils.aoa_to_sheet([extra?[...H,extra[0]]:H,...rows.map(r=>[...idx.map(i=>r.cells[i]),...(extra?[extra[1](r)]:[])])]);
   rows.forEach((r,n)=>idx.forEach((i,p)=>{const v=r.nums[i];if(v!==undefined)ws[XLSX.utils.encode_cell({r:n+1,c:p})]={t:"n",v,z:Number.isInteger(v)?`"${res.cur}"#,##0`:`"${res.cur}"#,##0.00`}}));
   ws["!cols"]=[...idx,"x"].slice(0,extra?idx.length+1:idx.length).map((i,p)=>({wch:p>=idx.length?34:Math.min(36,Math.max(H[p].length+4,...rows.slice(0,200).map(r=>r.cells[i].length+2)))}));return ws};
  let out,name;
  if(exp==="csv"){out=new TextEncoder().encode("\ufeff"+XLSX.utils.sheet_to_csv(mk(rowsOut)));name="cleaned_deduplicated_data.csv"}
  else{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,mk(rowsOut),"Cleaned Data");
   if(exp==="report"){
    if(res.dupes.length)XLSX.utils.book_append_sheet(wb,mk(cut(res.dupes),["Reason",r=>r.note]),"Removed Duplicates");
    if(res.inc.length)XLSX.utils.book_append_sheet(wb,mk(cut(res.inc),["Problem",r=>r.note]),"Incomplete Rows");
    if(res.inv.length)XLSX.utils.book_append_sheet(wb,mk(cut(res.inv),["Problem",r=>r.note]),"Invalid Data");
    if(res.log.length){const lw=XLSX.utils.aoa_to_sheet([["Row ID","Column","Before","After"],...cut(res.log).map(r=>r.cells)]);lw["!cols"]=[{wch:10},{wch:18},{wch:36},{wch:36}];XLSX.utils.book_append_sheet(wb,lw,"Change Log")}
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([["Metric","Value"],["Source file",raw.name],["Original rows",res.total],["Cleaned rows",res.clean.length],["Duplicates removed",res.dupes.length],["Incomplete rows removed",res.inc.length],["Invalid rows removed",res.inv.length],["Cells auto-fixed",res.changed],["Duplicate key",MODES[mode]],["Generated",new Date().toLocaleString()]]),"Summary")}
   out=new Uint8Array(XLSX.write(wb,{type:"array",bookType:"xlsx"}));name=exp==="report"?"data_cleaning_report.xlsx":"cleaned_deduplicated_data.xlsx"}
  try{
   if(window.desktop){const r=await window.desktop.saveXlsx(name,out);if(r&&r.error)setMsg("Save failed: "+r.error);else setMsg(freeNote)}
   else{const u=URL.createObjectURL(new Blob([out]));const a=document.createElement("a");a.href=u;a.download=name;a.click();setMsg(freeNote);setTimeout(()=>URL.revokeObjectURL(u),2000)}
  }catch(e){setMsg("Download failed: "+(e.message||e))}};
 const list=res?({clean:res.clean,dupes:res.dupes,inc:res.inc,inv:res.inv,log:res.log}[tab]||[]):[];
 const rows=useMemo(()=>{const s=q.trim().toLowerCase();return s?list.filter(r=>(r.cells.join(" ")+" "+(r.note||"")).toLowerCase().includes(s)):list},[list,q]);
 const C=res?(res.big?res.counts:{clean:res.clean.length,dupes:res.dupes.length,inc:res.inc.length,inv:res.inv.length,changed:res.changed}):null;
 const nRules=Object.values(rules).filter(Boolean).length+(opt.emailCheck?1:0)+(opt.dates?1:0);
 const kb=raw?Math.max(1,Math.round(raw.size/1024)):0;
 const missCounts=useMemo(()=>{if(!res)return{};if(res.big)return res.missByCol||{};const o={};[res.clean,res.dupes,res.inc,res.inv].forEach(l=>l.forEach(r=>r.miss.forEach(h=>{o[h]=(o[h]||0)+1})));return o},[res]);
 const tabs=res?[["clean",`Cleaned Data (${comma(C.clean)})`,"check","#10B981"],["dupes",`Removed Duplicates (${comma(C.dupes)})`,"copy","#F43F5E"],["inc",`Incomplete Rows (${comma(C.inc)})`,"circle","#F59E0B"],["inv",`Invalid Data (${comma(C.inv)})`,"warn","#FB923C"],["log",`Change Log (${comma(C.changed)})`,"doc","#38BDF8"]]:[];
 const Kpi=({icon,label,val,color,tb})=><div role="button" onClick={()=>{setTab(tb);const e=document.getElementById("preview");if(e&&e.scrollIntoView)e.scrollIntoView({behavior:"smooth"})}} title="Click to view these rows" className="rounded-xl p-4 cursor-pointer hover:brightness-125 transition" style={{background:"#1A253C",border:"1px solid #2B3A57"}}>
  <Ic n={icon} s={30} c="text-slate-400 mb-4" w={1.6}/><div className="text-[13px] text-slate-400">{label}</div><div className="text-3xl font-bold tn mt-1" style={{color}}>{comma(val)}</div></div>;
 const Pipe=({color,bg,icon,title,sub,subCls,pill,glow})=><div className={"flex-1 rounded-xl p-4 flex flex-col items-center text-center min-h-[240px] "+(glow?"pulse":"")} style={{border:`2px solid ${color}`,background:bg,boxShadow:glow?undefined:`0 0 22px ${color}33`}}>
  <Ic n={icon} s={38} w={1.6} c="mb-3" /><div className="font-bold text-[15px] uppercase leading-tight text-white">{title}</div>
  <div className={"text-[13px] mt-2 "+subCls}>{sub}</div>
  <div className="mt-auto pt-3 w-full text-[13px] text-slate-300 tn" style={{borderTop:"1px solid #ffffff22"}}>{pill}</div></div>;
 const Arrow=({color})=><div className="grid place-items-center px-1 rotate-90 md:rotate-0 self-center" style={{color,filter:`drop-shadow(0 0 6px ${color})`}}><Ic n="arrow" s={26} w={2.2}/></div>;

 return <div className="min-h-screen">
  {/* top nav */}
  <header className="px-6 lg:px-12 py-4 flex flex-wrap items-center justify-between gap-4" style={{background:"#0F1729",borderBottom:`1px solid ${BORDER}`}}>
   <div className="flex items-center gap-4">
    <div className="h-14 w-14 rounded-xl grid place-items-center text-white shrink-0" style={{background:"linear-gradient(135deg,#059669,#10B981)",boxShadow:"0 4px 18px #10B98155"}}><Ic n="sheet" s={28} w={1.8}/></div>
    <div><h1 className="text-2xl font-bold text-white leading-tight">AI Excel Data Cleaner &amp; Deduplicator</h1>
     <span className="inline-block mt-1 rounded-full px-3 py-0.5 text-xs text-slate-300" style={{background:"#1A253C",border:`1px solid ${BORDER}`}}>Offline Desktop • Excel &amp; CSV • Automated Cleaning</span></div>
   </div>
   <div className="flex flex-wrap items-center gap-3">
    <button onClick={openDialog} className="inline-flex items-center gap-2 rounded-lg px-4 py-2.5 text-sm font-medium text-slate-100 hover:brightness-125" style={{background:"#1E293B",border:"1px solid #334155"}}><Ic n="sheet" c="text-emerald-300"/>Open File…</button>
    <button onClick={resetAll} title="Reset everything" className="h-10 w-10 grid place-items-center rounded-lg text-slate-300 hover:brightness-125" style={{background:"#1E293B",border:"1px solid #334155"}}><Ic n="refresh"/></button>
    <button onClick={()=>setShowAct(true)} className="inline-flex items-center gap-2 rounded-full px-3.5 py-1.5 text-sm hover:brightness-125" style={lic&&lic.licensed?{background:"#0F3A2E",border:"1px solid #166A4E",color:"#34D399"}:{background:"#3A2A0B",border:"1px solid #92400E",color:"#FBBF24"}}>{lic&&lic.licensed?"● Licensed • "+(lic.plan||"pro"):"🔑 Activate License"}</button>
    <button onClick={()=>setShowAct(true)} title="License" className="inline-flex items-center gap-2.5 text-sm font-semibold text-white hover:brightness-125"><span className="h-10 w-10 rounded-full grid place-items-center text-sm" style={{background:"linear-gradient(135deg,#0EA5E9,#6366F1)"}}>{((lic&&lic.licensed?lic.name:"Free Mode").match(/\b\w/g)||["F"]).slice(0,2).join("").toUpperCase()}</span>{lic&&lic.licensed?lic.name:"Free Mode"}</button>
   </div>
  </header>

  <main className="px-6 lg:px-12 py-8 space-y-6">
   {msg&&<div className="flex justify-between gap-3 rounded-lg px-4 py-2.5 text-sm text-amber-200" style={{background:"#3A2A0B",border:"1px solid #92400E"}}><span>{msg}</span><button onClick={()=>setMsg("")}>✕</button></div>}
   <div className="grid lg:grid-cols-12 gap-5">

    {/* LEFT */}
    <Section label="Input & Settings" cls="lg:col-span-3">
     <div className="p-6 flex-1 flex flex-col gap-5">
      <h2 className="text-xl font-semibold text-white">Input &amp; Rules</h2>
      <div onClick={openDialog} onDragOver={e=>{e.preventDefault();setDrag(true)}} onDragLeave={()=>setDrag(false)} onDrop={e=>{e.preventDefault();setDrag(false);pick([...e.dataTransfer.files])}}
       className="rounded-xl p-5 flex items-center gap-4 cursor-pointer" style={{border:`2px dashed ${drag?"#0EA5E9":"#334155"}`,background:"#17223A"}}>
       <span className="relative text-emerald-400 shrink-0"><Ic n="sheet" s={36} w={1.5}/><span className="absolute -right-1 -bottom-1 h-4 w-4 rounded-full bg-emerald-500 grid place-items-center text-white"><Ic n="check" s={10} w={3.5}/></span></span>
       <div className="min-w-0"><div className="font-medium text-white truncate">{raw?raw.name:"Drop .xlsx / .csv"}</div>
        <div className="text-[13px] text-slate-400 tn">{raw?(raw.big?`Large file • ${fmtSize(raw.size)}`:`${comma(raw.rows.length)} rows uploaded • ${comma(kb)} KB`):"or click to browse (select several files to batch clean)"}</div></div>
       <input ref={inp} type="file" multiple accept=".xlsx,.xls,.csv" className="hidden" onChange={e=>{pick([...e.target.files]);e.target.value=""}}/>
      </div>
      {raw&&<div>
       <div className="flex items-center justify-between mb-2"><span className="text-[15px] font-medium text-white">Output Columns</span>
        <span className="text-xs text-sky-400 flex gap-3"><button onClick={()=>setOutCols(new Set(raw.headers.map((_,i)=>i)))}>All</button><button onClick={()=>setOutCols(new Set())}>None</button></span></div>
       <div className="flex flex-wrap gap-1.5">{raw.headers.map((h,i)=>{const on=outCols.has(i);return <button key={i} onClick={()=>setOutCols(s=>{const n=new Set(s);n.has(i)?n.delete(i):n.add(i);return n})} className="rounded-md px-2.5 py-1 text-xs" style={{background:on?"#0F3A2E":"#1E293B",color:on?"#34D399":"#94A3B8",border:`1px solid ${on?"#10B981":"#2B3A57"}`}}>{h}</button>})}</div>
       <p className="text-xs text-slate-500 mt-2">Only these columns appear in the preview and the downloaded Excel.</p></div>}
      <div>
       <div className="text-[15px] font-medium text-white mb-2">Presets</div>
       <div className="flex flex-wrap gap-1.5 mb-2">{presets.map(pr=><span key={pr.name} className="inline-flex rounded-md overflow-hidden text-xs" style={{border:"1px solid #2B3A57",background:"#1E293B"}}><button onClick={()=>usePreset(pr.name)} className="px-2.5 py-1 text-sky-300">{pr.name}</button><button onClick={()=>delPreset(pr.name)} className="px-1.5 text-slate-500 hover:text-rose-400">✕</button></span>)}{!presets.length&&<span className="text-xs text-slate-500">No saved presets yet</span>}</div>
       <div className="flex gap-2"><input value={pname} onChange={e=>setPname(e.target.value)} placeholder="Name this setup" className="flex-1 min-w-0 rounded-lg px-3 py-2 text-sm text-slate-100 placeholder-slate-500 outline-none" style={{background:"#17223A",border:"1px solid #334155"}}/>
        <button onClick={savePreset} className="rounded-lg px-3 text-sm text-white" style={{background:"#1E293B",border:"1px solid #334155"}}>Save</button></div></div>
      <div className="text-[15px] font-medium text-white -mb-1">Validation Rules</div>
      <div className="space-y-4">
       <Check on={rules.incomplete} set={v=>setRules({...rules,incomplete:v})} label="Filter Incomplete Records" sub="Tap the columns that must not be empty. Each one gets its own Missing file.">
        {raw&&<div className="flex flex-wrap gap-1.5 mt-2.5 ml-8">{raw.headers.map((h,i)=>{const on=req.has(i);
         return <button key={i} onClick={()=>setReq(s=>{const n=new Set(s);n.has(i)?n.delete(i):n.add(i);return n})} title="Toggle mandatory column"
          className="rounded-md px-2.5 py-1 text-xs transition" style={{background:on?"#0C4A6E":"#1E293B",color:on?"#7DD3FC":"#94A3B8",border:`1px solid ${on?"#0EA5E9":"#2B3A57"}`}}>{h}</button>})}</div>}
       </Check>
       <Check on={rules.dedupe} set={v=>setRules({...rules,dedupe:v})} label="Remove Duplicates (Composite Key)">
        <div className="relative mt-2.5 ml-8"><select value={mode} onChange={e=>setMode(e.target.value)} className="w-full appearance-none rounded-lg px-3.5 py-2.5 pr-9 text-[15px] text-slate-100 outline-none focus:border-sky-500" style={{background:"#17223A",border:"1px solid #334155"}}>
         {Object.entries(MODES).map(([k,v])=><option key={k} value={k}>{v}</option>)}</select>
         <Ic n="chev" c="absolute right-3 top-3.5 text-slate-400 pointer-events-none"/></div>
        <div className="ml-8 mt-3 space-y-2.5">
         <Check on={opt.fuzzy} set={v=>setOpt({...opt,fuzzy:v})} label="Find similar names (fuzzy)" sub="Jon Smith = John Smith (needs the same phone or ID)"/>
         {opt.fuzzy&&<select value={opt.sens} onChange={e=>setOpt({...opt,sens:e.target.value})} className="w-full appearance-none rounded-lg px-3 py-2 text-sm text-slate-100 outline-none" style={{background:"#17223A",border:"1px solid #334155"}}><option value="strict">Strict (95% similar)</option><option value="balanced">Balanced (90% similar)</option><option value="loose">Loose (85% similar)</option></select>}
         <Check on={opt.askDupes} set={v=>setOpt({...opt,askDupes:v})} label="Ask me before removing duplicates" sub="Review groups: keep one, or keep all"/></div>
       </Check>
       <Check on={rules.format} set={v=>setRules({...rules,format:v})} label="Format Phone, Email & Currency" sub="Standardize phones, emails & prices (see below)"/>
       <Check on={rules.text} set={v=>setRules({...rules,text:v})} label="Text Normalization & Trim Spaces" sub="Trim whitespace & Title Case strings"/>
       <Check on={opt.emailCheck} set={v=>setOpt({...opt,emailCheck:v})} label="Validate Email Addresses" sub="Invalid emails go to the Invalid Data tab"/>
       <Check on={opt.dates} set={v=>setOpt({...opt,dates:v})} label="Standardize Dates" sub="Any date format becomes YYYY-MM-DD"/>
       <div className="grid grid-cols-2 gap-2">
        <label className="text-xs text-slate-400">Phone format<select value={opt.region} onChange={e=>setOpt({...opt,region:e.target.value})} className="w-full appearance-none rounded-lg px-3 py-2 text-sm text-slate-100 outline-none" style={{background:"#17223A",border:"1px solid #334155"}} ><option value="US">US +1</option><option value="PK">Pakistan +92</option><option value="UK">UK +44</option></select></label>
        <label className="text-xs text-slate-400">Currency<select value={opt.cur} onChange={e=>setOpt({...opt,cur:e.target.value})} className="w-full appearance-none rounded-lg px-3 py-2 text-sm text-slate-100 outline-none" style={{background:"#17223A",border:"1px solid #334155"}} ><option value="$">$ USD</option><option value="€">€ EUR</option><option value="£">£ GBP</option><option value="Rs ">Rs PKR</option></select></label>
       </div>
      </div>
      <button onClick={run} disabled={running} className="mt-auto w-full rounded-lg py-3.5 text-sm font-bold tracking-wide text-white hover:brightness-110 disabled:opacity-80" style={{background:"linear-gradient(90deg,#0EA5E9,#0284C7)",boxShadow:"0 4px 20px #0EA5E955"}}>{running?"PROCESSING…":"RUN AI DATA CLEANING"}</button>
     </div>
    </Section>

    {/* CENTER */}
    <Section label="Live Processing" cls="lg:col-span-6">
     <div className="p-6 flex-1 flex flex-col gap-5">
      {(()=>{const st=prog.state||"idle",L=prog.live||{clean:0,dupes:0,inc:0,inv:0},T=({l,v,c})=><div className="rounded-xl p-3" style={{background:"#1A253C",border:"1px solid #2B3A57"}}><div className="text-[12px] text-slate-400">{l}</div><div className="text-xl font-bold tn mt-0.5" style={{color:c||"#fff"}}>{v}</div></div>;
       const lab={idle:["Ready","#94A3B8","#1E293B"],running:["Processing…","#7DD3FC","#0C4A6E"],done:["Completed","#34D399","#0F3A2E"],error:["Error","#FB7185","#3B1824"],cancelled:["Cancelled","#FBBF24","#3A2A0B"]}[st];
       const pct=st==="done"?100:Math.max(0,Math.min(100,prog.pct||0));
       return <>
        <div className="flex items-center justify-between gap-3"><h2 className="text-xl font-semibold text-white">Processing Status</h2>
         <span className="rounded-full px-3 py-1 text-xs font-semibold" style={{color:lab[1],background:lab[2],border:`1px solid ${lab[1]}55`}}>{lab[0]}</span></div>
        {prog.file&&prog.file.n>1&&<div className="rounded-lg px-4 py-2.5 text-sm text-sky-200" style={{background:"#0C2B44",border:"1px solid #0EA5E9"}}>File {Math.min(prog.file.i+1,prog.file.n)} of {prog.file.n}{prog.fileName?" • "+prog.fileName:""}</div>}
        {(!prog.file||prog.file.n<=1)&&prog.fileName&&st==="running"&&<div className="text-sm text-slate-400 truncate">{prog.fileName}</div>}
        <div><div className="flex justify-between text-sm mb-2"><span className="text-slate-300">{st==="idle"?"Load a file, then press RUN AI DATA CLEANING":(prog.phase||"")}</span><span className="tn text-white font-semibold">{st==="idle"?"0%":pct.toFixed(st==="done"?0:0)+"%"}</span></div>
         <div className="h-4 rounded-full overflow-hidden" style={{background:"#1A253C",border:"1px solid #2B3A57"}}><div className="h-full rounded-full transition-all duration-300" style={{width:pct+"%",background:st==="done"?"linear-gradient(90deg,#059669,#10B981)":"linear-gradient(90deg,#0284C7,#0EA5E9)"}}/></div></div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
         <T l="Rows processed" v={comma(prog.rows||0)}/><T l="Speed" v={prog.rps?comma(prog.rps)+"/s":"—"}/><T l="Elapsed" v={st==="idle"?"—":fmtTime(prog.elapsed)}/><T l="Time left" v={st==="running"&&prog.eta!=null?fmtTime(prog.eta):"—"}/></div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
         <T l="Clean" v={comma(L.clean)} c="#10B981"/><T l="Duplicates" v={comma(L.dupes)} c="#F43F5E"/><T l="Incomplete" v={comma(L.inc)} c="#F59E0B"/><T l="Invalid" v={comma(L.inv)} c="#FB923C"/></div>
        {st==="error"&&<div className="text-sm text-rose-400">{prog.note||"Something went wrong."}</div>}
        {st==="done"&&res&&res.big&&<div className="rounded-lg p-4 text-sm space-y-1" style={{background:"#0F3A2E",border:"1px solid #166A4E"}}>
          <div className="text-emerald-300 font-semibold">Saved {res.files.length} files to your folder</div>
          <div className="text-slate-300 break-all">{res.outDir}</div>
          <div className="text-slate-400">{res.files.map(f=>f.name+(f.rows!=null?" ("+comma(f.rows)+")":"")).join("  •  ")}</div></div>}
        {st==="done"&&res&&res.truncated&&<div className="text-sm text-amber-300">Free mode stopped after the first {comma(FREE_ROWS)} rows. Activate a license to process the whole file.</div>}
        {st==="done"&&!(res&&res.big)&&<div className="text-sm text-slate-400">Cleaned {comma(prog.rows)} rows in {prog.elapsed<1?"under a second":fmtTime(prog.elapsed)}.</div>}
        {st==="running"&&(raw&&raw.big||(bq&&bq.started))&&<button onClick={cancelBig} className="self-start rounded-lg px-4 py-2 text-sm text-rose-200" style={{background:"#3B1824",border:"1px solid #9F1239"}}>Cancel</button>}
       </>})()}
     </div>
    </Section>

    {/* RIGHT */}
    <Section label="Cleaning Metrics Summary" cls="lg:col-span-3">
     <div className="p-6 flex-1 flex flex-col gap-4">
      <h2 className="text-xl font-semibold text-white">Cleaning Metrics</h2>
      {res&&<div className="grid grid-cols-2 gap-3">
       <Kpi tb="clean" icon="grid" label="Total Processed" val={res.total} color="#fff"/>
       <Kpi tb="dupes" icon="trash" label="Duplicates Deleted" val={C.dupes} color="#F43F5E"/>
       <Kpi tb="inc" icon="warn" label="Incomplete Purged" val={C.inc} color="#F59E0B"/>
       <Kpi tb="clean" icon="okc" label="Final Clean Rows" val={C.clean} color="#10B981"/></div>}
      {res&&<div className="inline-flex self-start items-center gap-2 rounded-full px-3.5 py-1.5 text-[13px]" style={{background:"#0F3A2E",border:"1px solid #166A4E",color:"#34D399"}}><Ic n="check" s={14}/>Data Completeness: {res.pct}% Validated</div>}
      {res&&<div className="text-[13px] text-slate-400 tn">{comma(C.changed)} cells auto-fixed • {comma(C.inv)} invalid rows</div>}
      {res&&res.groups.length>0&&<button onClick={openReview} className="self-start rounded-lg px-3.5 py-2 text-sm font-medium text-rose-200 hover:brightness-125" style={{background:"#3B1824",border:"1px solid #9F1239"}}>Review {res.groups.length} duplicate group{res.groups.length>1?"s":""}</button>}
      {res&&Object.keys(missCounts).length>0&&<div className="rounded-xl p-3 space-y-1.5" style={{background:"#1A253C",border:"1px solid #2B3A57"}}>
       <div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">Missing Data by Column</div>
       {Object.entries(missCounts).map(([h,n])=><div key={h} className="flex items-center justify-between gap-2 text-sm"><span className="text-slate-200 truncate">{h}</span>
        <span className="flex items-center gap-2 shrink-0"><span className="text-amber-400 tn">{comma(n)} rows</span>{res.big?<span className="text-xs text-emerald-400">saved</span>:<button onClick={()=>dlMissing(h)} className="text-xs text-sky-300 hover:text-sky-200">↓ Download</button>}</span></div>)}</div>}
      <select value={exp} onChange={e=>setExp(e.target.value)} className="w-full appearance-none rounded-lg px-3 py-2.5 text-sm text-slate-100 outline-none mt-auto" style={{background:"#17223A",border:"1px solid #334155"}}>{raw&&raw.big?<><option value="xlsx">Output format: Excel (.xlsx)</option><option value="csv">Output format: CSV (.csv)</option></>:<><option value="xlsx">Export: Cleaned Excel (.xlsx)</option><option value="report">Export: Full Report (all sheets)</option><option value="csv">Export: Cleaned CSV (.csv)</option></>}</select>
      <button onClick={res&&res.big?()=>openOut():download} disabled={!res} className="w-full rounded-lg py-3.5 text-[15px] font-semibold text-white inline-flex items-center justify-center gap-2 hover:brightness-110" style={{background:"#10B981",boxShadow:"0 4px 20px #10B98144"}}><Ic n="down"/>{res&&res.big?"Open Output Folder":(lic&&lic.licensed?{xlsx:"Download Cleaned Excel (.xlsx)",report:"Download Full Report (.xlsx)",csv:"Download Cleaned CSV (.csv)"}[exp]:`Download (Free: ${FREE_LIMIT} rows)`)}</button>
     </div>
    </Section>
   </div>

   {/* PREVIEW */}
   <Section id="preview" label="Data Preview (Cleaned & Deduplicated)">
    {!res&&!running&&<div className="p-10 text-center text-slate-500">Upload an Excel or CSV file to see your cleaned data here.</div>}
    {res&&<div className="p-6 pt-0">
     <div className="flex flex-wrap gap-2 mb-5" style={{borderBottom:`1px solid ${BORDER}`}}>
      {tabs.map(([k,l,ic,col])=><button key={k} onClick={()=>setTab(k)} className="px-4 py-3.5 inline-flex items-center gap-2 text-[15px] -mb-px" style={{color:tab===k?col:"#94A3B8",borderBottom:`2px solid ${tab===k?col:"transparent"}`}}><Ic n={ic} s={16}/>{l}</button>)}
      {!res.big&&tab!=="log"&&<button onClick={dlTab} className="ml-auto rounded-lg px-3.5 py-2 text-sm text-slate-200 hover:brightness-125 self-center" style={{background:"#1E293B",border:"1px solid #334155"}}>↓ Download this tab</button>}
     </div>
     <div className="relative max-w-md mb-5"><Ic n="search" c="absolute left-3.5 top-3 text-slate-400"/>
      <input value={q} onChange={e=>setQ(e.target.value)} placeholder="Search rows..." className="w-full rounded-lg pl-10 pr-3 py-2.5 text-[15px] text-slate-100 placeholder-slate-400 outline-none focus:border-sky-500" style={{background:"#17223A",border:"1px solid #334155"}}/></div>
     {tab==="log"?<div className="overflow-auto max-h-[32rem] rounded-lg"><table className="w-full text-[15px] text-left"><thead className="sticky top-0" style={{background:"#2A3752"}}><tr className="text-slate-100">{["Row ID","Column","Before","After"].map(h=><th key={h} className="px-4 py-3 font-semibold">{h}</th>)}</tr></thead>
      <tbody>{rows.slice(0,300).map((r,n)=><tr key={n} style={{borderBottom:"1px solid #1E2A44"}}><td className="px-4 py-2.5 tn text-slate-400">{r.cells[0]}</td><td className="px-4 py-2.5 text-slate-200">{r.cells[1]}</td><td className="px-4 py-2.5 text-rose-300 line-through decoration-rose-400/40">{r.cells[2]}</td><td className="px-4 py-2.5 text-emerald-300">{r.cells[3]}</td></tr>)}
      {!rows.length&&<tr><td colSpan={4} className="p-8 text-center text-slate-500">{res.big?"Change log is only recorded for files under 6 MB.":"No changes were needed."}</td></tr>}</tbody></table></div>:<div className="overflow-auto max-h-[32rem] rounded-lg"><table className="w-full text-[15px] text-left">
      <thead className="sticky top-0" style={{background:"#2A3752"}}><tr className="text-slate-100">
       {res.H.map((h,i)=>outCols.has(i)&&<th key={i} className="px-4 py-3 font-semibold whitespace-nowrap">{h}</th>)}<th className="px-4 py-3 font-semibold whitespace-nowrap">Status</th></tr></thead>
      <tbody>{rows.slice(0,300).map((r,n)=><tr key={n} className="hover:bg-[#17223A]" style={{borderBottom:"1px solid #1E2A44"}}>
       {r.cells.map((v,i)=>outCols.has(i)&&<td key={i} className="px-4 py-3 whitespace-nowrap tn text-slate-200">{v||<span className="text-slate-600">—</span>}</td>)}
       <td className="px-4 py-3 whitespace-nowrap font-medium" style={{color:tab==="clean"?(r.miss.length?"#F59E0B":"#34D399"):tab==="dupes"?"#FB7185":"#FBBF24"}}>
        {tab==="clean"?(r.miss.length?"⚠ Missing: "+r.miss.join(", "):rules.dedupe?"✓ Complete & Unique":"✓ Complete"):r.note}</td></tr>)}
       {!rows.length&&<tr><td colSpan={outCols.size+1} className="p-8 text-center text-slate-500">No rows to show.</td></tr>}</tbody>
     </table></div>}
     {res.big&&<p className="mt-3 text-xs text-slate-500">Preview shows the first 300 rows of each list. Every row is saved in the output files.</p>}
     {rows.length>300&&<p className="mt-3 text-xs text-slate-500">Showing the first 300 of {comma(rows.length)} rows. The download contains every cleaned row.</p>}
    </div>}
   </Section>
  </main>
  {review&&res&&(()=>{
   const pv=g=>pend[g.gid]===undefined?g.members[0].n:pend[g.gid],isKept=(g,m)=>pv(g)==="ALL"||pv(g)===m.n;
   const removing=res.groups.reduce((a,g)=>a+(pv(g)==="ALL"?0:g.members.length-1),0);
   const setAll=k=>{const nd={};if(k!=="first")res.groups.forEach(g=>{nd[g.gid]=k==="all"?"ALL":g.members[g.members.length-1].n});setPend(nd)};
   const hdr=res.H;
   return <div className="fixed inset-0 z-50 grid place-items-center p-4" style={{background:"rgba(5,10,20,.78)"}}>
   <div className="w-full max-w-5xl rounded-xl p-6 max-h-[92vh] flex flex-col gap-4" style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
    <div className="flex justify-between items-start"><div><div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">Duplicate Review</div>
     <h2 className="text-xl font-semibold text-white mt-1">{res.groups.length} group{res.groups.length===1?"":"s"} of duplicates found</h2>
     <p className="text-sm text-slate-400">Rows in one group have the same information. Press <b className="text-slate-200">Keep this one</b> on the row you want, or <b className="text-slate-200">Keep all</b>. Nothing changes until you press APPLY.</p></div>
     <button onClick={()=>setReview(false)} className="text-slate-400 hover:text-white">✕</button></div>
    <div className="flex flex-wrap gap-2">
     {[["first","Keep first in every group"],["last","Keep latest in every group"],["all","Keep all (remove nothing)"]].map(([k,l])=><button key={k} onClick={()=>setAll(k)} className="rounded-lg px-3.5 py-2 text-sm text-slate-200 hover:brightness-125" style={{background:"#1E293B",border:"1px solid #334155"}}>{l}</button>)}</div>
    <div className="overflow-auto flex-1 space-y-3 pr-1">{res.groups.map((g,gi)=>{const all=pv(g)==="ALL";
     return <div key={g.gid} className="rounded-xl p-3" style={{background:"#17223A",border:"1px solid #2B3A57"}}>
      <div className="flex items-center justify-between mb-2"><span className="text-xs font-semibold tracking-wider uppercase" style={{color:g.kind==="exact"?"#FB7185":"#FBBF24"}}>Group {gi+1} • {g.kind==="exact"?"Exact match":"Similar match"}</span>
       <button onClick={()=>setPend(pd=>({...pd,[g.gid]:"ALL"}))} className="text-xs rounded-md px-2.5 py-1" style={{background:all?"#0F3A2E":"#1E293B",color:all?"#34D399":"#94A3B8",border:`1px solid ${all?"#10B981":"#334155"}`}}>{all?"✓ Keeping all":"Keep all"}</button></div>
      {g.members.map(m=>{const kept=isKept(g,m);return <div key={m.n} className="flex items-center gap-3 rounded-lg px-3 py-2 mb-1.5 text-sm" style={{background:kept?"#0F3A2E":"transparent",border:`1px solid ${kept?"#166A4E":"#26334D"}`}}>
       <div className="min-w-0 flex-1 flex flex-wrap gap-x-4 gap-y-0.5">{m.cells.map((v,i)=>v!==""&&<span key={i} className="text-slate-300"><span className="text-slate-500">{hdr[i]}: </span>{v}</span>)}</div>
       <button onClick={()=>setPend(pd=>({...pd,[g.gid]:m.n}))} className="shrink-0 rounded-md px-3 py-1.5 text-xs font-semibold" style={kept&&!all?{background:"#10B981",color:"#fff"}:{background:"#1E293B",color:"#CBD5E1",border:"1px solid #334155"}}>{kept&&!all?"✓ Keeping this":"Keep this one"}</button>
       <span className="w-16 text-right text-xs font-semibold shrink-0" style={{color:kept?"#34D399":"#FB7185"}}>{kept?"KEEP":"REMOVE"}</span></div>})}</div>})}</div>
    <div className="flex items-center justify-between gap-3"><span className="text-sm text-slate-400 tn">{removing} duplicate row{removing===1?"":"s"} will be removed</span>
     <div className="flex gap-3"><button onClick={()=>setReview(false)} className="rounded-lg px-5 py-2.5 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>Cancel</button>
      <button onClick={applyReview} className="rounded-lg px-6 py-2.5 text-sm font-bold text-white" style={{background:"linear-gradient(90deg,#0EA5E9,#0284C7)"}}>APPLY</button></div></div>
   </div></div>})()}
  {batch&&<div className="fixed inset-0 z-50 grid place-items-center p-4" style={{background:"rgba(5,10,20,.78)"}}>
   <div className="w-full max-w-3xl rounded-xl p-6 space-y-4 max-h-[92vh] overflow-auto" style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
    <div className="flex justify-between items-start"><div><div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">Batch Cleaning</div>
     <h2 className="text-xl font-semibold text-white mt-1">{batch.length} files cleaned</h2>
     <p className="text-sm text-slate-400">Your current rules and options were applied to every file. In batch mode the first record of each duplicate group is kept.</p></div>
     <button onClick={()=>setBatch(null)} className="text-slate-400 hover:text-white">✕</button></div>
    <div className="overflow-auto rounded-lg"><table className="w-full text-sm text-left"><thead style={{background:"#2A3752"}}><tr className="text-slate-100">{["File","Rows","Clean","Duplicates","Incomplete","Invalid"].map(h=><th key={h} className="px-3 py-2.5 font-semibold">{h}</th>)}</tr></thead>
     <tbody>{batch.map((b,i)=><tr key={i} style={{borderBottom:"1px solid #1E2A44"}}><td className="px-3 py-2.5 text-slate-200 break-all">{b.name}</td>
      {b.error?<td colSpan={5} className="px-3 py-2.5 text-rose-400">{b.error}</td>:[b.total,b.clean,b.dupes,b.inc,b.inv].map((v,j)=><td key={j} className="px-3 py-2.5 tn" style={{color:["#CBD5E1","#34D399","#FB7185","#FBBF24","#FB923C"][j]}}>{comma(v)}</td>)}</tr>)}</tbody></table></div>
    {!(lic&&lic.licensed)&&<div className="text-sm text-amber-300">Batch saving needs an activated license.</div>}
    <div className="flex justify-end gap-3"><button onClick={()=>setBatch(null)} className="rounded-lg px-5 py-2.5 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>Cancel</button>
     <button onClick={saveAll} disabled={!(lic&&lic.licensed)} className="rounded-lg px-6 py-2.5 text-sm font-bold text-white disabled:opacity-40" style={{background:"#10B981"}}>SAVE ALL TO FOLDER</button></div>
   </div></div>}
  {bq&&<div className="fixed inset-0 z-50 grid place-items-center p-4" style={{background:"rgba(5,10,20,.78)"}}>
   <div className="w-full max-w-3xl rounded-xl p-6 space-y-4 max-h-[92vh] overflow-auto" style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
    <div className="flex justify-between items-start"><div><div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">Batch Cleaning</div>
     <h2 className="text-xl font-semibold text-white mt-1">{bq.files.length} files selected</h2>
     <p className="text-sm text-slate-400">Your current rules apply to every file. All columns are kept, and every column except ID is checked for missing values. Each file gets its own result folder.</p></div>
     <button onClick={()=>!running&&setBq(null)} className="text-slate-400 hover:text-white">✕</button></div>
    <div className="overflow-auto rounded-lg"><table className="w-full text-sm text-left"><thead style={{background:"#2A3752"}}><tr className="text-slate-100">{["File","Size","Rows","Clean","Dupes","Incomplete","Invalid",""].map((h,i)=><th key={i} className="px-3 py-2.5 font-semibold">{h}</th>)}</tr></thead>
     <tbody>{bq.files.map((f,i)=>{const r=bq.results&&bq.results[i];return <tr key={i} style={{borderBottom:"1px solid #1E2A44"}}>
      <td className="px-3 py-2.5 text-slate-200 break-all">{f.name}</td><td className="px-3 py-2.5 text-slate-400 tn whitespace-nowrap">{fmtSize(f.size)}</td>
      {r&&r.error?<td colSpan={5} className="px-3 py-2.5 text-rose-400">{r.error}</td>
       :r?[r.counts.total,r.counts.clean,r.counts.dupes,r.counts.inc,r.counts.inv].map((v,j)=><td key={j} className="px-3 py-2.5 tn" style={{color:["#CBD5E1","#34D399","#FB7185","#FBBF24","#FB923C"][j]}}>{comma(v)}</td>).concat([<td key="o" className="px-3 py-2.5"><button onClick={()=>openOut(r.outDir)} className="text-xs text-sky-300">Open</button></td>])
       :<td colSpan={6} className="px-3 py-2.5 text-slate-500">{bq.started?(prog.file&&prog.file.i===i?"Processing… "+Math.round(prog.pct||0)+"%":"Waiting"):"Ready"}</td>}</tr>})}</tbody></table></div>
    {!(lic&&lic.licensed)&&<div className="text-sm text-amber-300">Batch cleaning needs an activated license.</div>}
    <div className="flex justify-end gap-3"><button onClick={()=>running?cancelBig():setBq(null)} className="rounded-lg px-5 py-2.5 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>{running?"Cancel":"Close"}</button>
     {!bq.started&&<button onClick={startBatch} disabled={!(lic&&lic.licensed)||running} className="rounded-lg px-6 py-2.5 text-sm font-bold text-white disabled:opacity-40" style={{background:"#10B981"}}>START BATCH CLEANING</button>}</div>
   </div></div>}
  {showAct&&<div className="fixed inset-0 z-50 grid place-items-center p-4" style={{background:"rgba(5,10,20,.78)"}}>
   <div className="w-full max-w-xl rounded-xl p-6 space-y-4" style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
    <div className="flex justify-between items-start"><div><div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">License</div>
     <h2 className="text-xl font-semibold text-white mt-1">{lic&&lic.licensed?"License Active":"Activate Your License"}</h2></div>
     <button onClick={()=>setShowAct(false)} className="text-slate-400 hover:text-white">✕</button></div>
    {lic&&lic.licensed?<div className="space-y-3">
      <div className="rounded-lg p-4 text-sm space-y-1.5" style={{background:"#0F3A2E",border:"1px solid #166A4E"}}>
       <div className="text-emerald-300">✓ Unlimited rows unlocked</div>
       <div className="text-slate-300">Licensed to: <b className="text-white">{lic.name}</b>{lic.email?` (${lic.email})`:""}</div>
       <div className="text-slate-300">Plan: {lic.plan} • {lic.exp?"Expires "+new Date(lic.exp).toLocaleDateString():"Lifetime"} • {lic.bound?"Locked to this computer":"Works on any computer"}</div></div>
      <button onClick={deactivate} className="rounded-lg px-4 py-2 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>Remove license from this computer</button>
     </div>:<>
      <p className="text-sm text-slate-400">Free mode exports the first {FREE_LIMIT} rows. Paste the license key you received to unlock unlimited rows. Activation works fully offline.</p>
      {lic&&lic.machineId&&<div className="rounded-lg p-3 flex items-center justify-between gap-3" style={{background:"#17223A",border:"1px solid #2B3A57"}}>
       <div><div className="text-[11px] uppercase tracking-wider text-slate-400">Your Machine ID</div><div className="font-mono text-sky-300 tn">{lic.machineId}</div></div>
       <button onClick={()=>navigator.clipboard&&navigator.clipboard.writeText(lic.machineId)} className="rounded-md px-3 py-1.5 text-xs text-slate-200" style={{background:"#1E293B",border:"1px solid #334155"}}>Copy</button></div>}
      <textarea value={actKey} onChange={e=>setActKey(e.target.value)} rows={4} placeholder="Paste license key here" className="w-full rounded-lg p-3 text-xs font-mono text-slate-100 placeholder-slate-500 outline-none focus:border-sky-500" style={{background:"#17223A",border:"1px solid #334155"}}/>
      {(actErr||(lic&&lic.error))&&<div className="text-sm text-rose-400">{actErr||lic.error}</div>}
      <div className="flex justify-end gap-3"><button onClick={()=>setShowAct(false)} className="rounded-lg px-5 py-2.5 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>Later</button>
       <button onClick={activate} disabled={!actKey.trim()} className="rounded-lg px-6 py-2.5 text-sm font-bold text-white disabled:opacity-50" style={{background:"linear-gradient(90deg,#0EA5E9,#0284C7)"}}>ACTIVATE</button></div>
     </>}
   </div></div>}
  {wizard&&raw&&<div className="fixed inset-0 z-50 grid place-items-center p-4" style={{background:"rgba(5,10,20,.78)"}}>
   <div className="w-full max-w-2xl rounded-xl p-6 space-y-5 max-h-[92vh] overflow-auto" style={{background:"#131C31",border:`1px solid ${BORDER}`}}>
    <div><div className="text-[11px] font-semibold tracking-wider uppercase text-slate-400">File Detected</div>
     <h2 className="text-xl font-semibold text-white mt-1 break-all">{raw.name}</h2>
     <p className="text-sm text-slate-400 tn">{raw.big?"Large file • "+fmtSize(raw.size):comma(raw.rows.length)+" rows"} • {raw.headers.length} columns detected</p></div>
    {wizard.sheets&&wizard.sheets.length>1&&<div><div className="text-[15px] font-medium text-white mb-2">This workbook has {wizard.sheets.length} sheets. Which one?</div>
     <div className="flex flex-wrap gap-1.5">{wizard.sheets.map(n=><button key={n} onClick={()=>openSheet(n,{type:wizard.type,drop:wizard.drop})} className="rounded-md px-3 py-1.5 text-sm" style={{background:wizard.sheet===n?"#0C4A6E":"#1E293B",color:wizard.sheet===n?"#7DD3FC":"#94A3B8",border:`1px solid ${wizard.sheet===n?"#0EA5E9":"#2B3A57"}`}}>{n}</button>)}</div></div>}
    <div className="text-[15px] font-medium text-white">What output do you need?</div>
    {[["clean","Fully Clean Sheet","All columns. Every row with any missing value is removed, duplicates removed."],["pick","Selected Columns Only","Choose exactly which columns go into the Excel (for example only ID and Name)."]].map(([k,t,d])=>
     <div key={k} onClick={()=>setWizard(w=>({...w,type:k}))} className="rounded-xl p-4 cursor-pointer" style={{background:wizard.type===k?"#0C2B44":"#17223A",border:`2px solid ${wizard.type===k?"#0EA5E9":"#2B3A57"}`}}>
      <div className="font-semibold text-white">{t}</div><div className="text-[13px] text-slate-400 mt-0.5">{d}</div></div>)}
    <div>
     <div className="flex items-center justify-between mb-2"><span className="text-sm text-slate-300">{wizard.type==="pick"?"Tap the columns you want in the output":"Detected columns (all included)"}</span>
      {wizard.type==="pick"&&<span className="text-xs text-sky-400 flex gap-3"><button onClick={()=>setWizard(w=>({...w,cols:new Set(raw.headers.map((_,i)=>i))}))}>All</button><button onClick={()=>setWizard(w=>({...w,cols:new Set()}))}>None</button></span>}</div>
     <div className="flex flex-wrap gap-1.5">{raw.headers.map((h,i)=>{const on=wizard.type==="clean"||wizard.cols.has(i);
      return <button key={i} disabled={wizard.type==="clean"} onClick={()=>setWizard(w=>{const n=new Set(w.cols);n.has(i)?n.delete(i):n.add(i);return{...w,cols:n}})} className="rounded-md px-3 py-1.5 text-sm" style={{background:on?"#0F3A2E":"#1E293B",color:on?"#34D399":"#94A3B8",border:`1px solid ${on?"#10B981":"#2B3A57"}`}}>{h}</button>})}</div>
    </div>
    {wizard.type==="pick"&&<Check on={wizard.drop} set={v=>setWizard(w=>({...w,drop:v}))} label="Remove rows that are missing data in these columns"/>}
    <div className="flex justify-end gap-3 pt-1">
     <button onClick={()=>setWizard(null)} className="rounded-lg px-5 py-2.5 text-sm text-slate-300" style={{background:"#1E293B",border:"1px solid #334155"}}>Cancel</button>
     <button onClick={apply} className="rounded-lg px-6 py-2.5 text-sm font-bold text-white" style={{background:"linear-gradient(90deg,#0EA5E9,#0284C7)"}}>CONTINUE &amp; CLEAN</button></div>
   </div></div>}
 </div>
}
createRoot(document.getElementById("root")).render(<App/>);
