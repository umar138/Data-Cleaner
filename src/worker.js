// Large-file worker: streams a file from disk, cleans it row by row and writes results straight to disk.
import {parentPort,workerData} from "worker_threads";
import fs from "fs";import path from "path";import crypto from "crypto";import {Transform} from "stream";
import ExcelJS from "exceljs";import {parse} from "csv-parse";import * as XLSX from "xlsx";
import {makeProcessor,jw,THR,SHORT,MODES,defReq} from "./engine.js";
const post=m=>parentPort.postMessage(m);
const FREE_ROWS=1000,FREE_OUT=25,SPLIT=1048575;
const safe=s=>String(s).replace(/[\\/:*?"<>|]/g,"_").slice(0,60);
function cellStr(v){
 if(v==null)return"";
 if(v instanceof Date){const b=`${v.getUTCFullYear()}-${String(v.getUTCMonth()+1).padStart(2,"0")}-${String(v.getUTCDate()).padStart(2,"0")}`;return v.getTime()%86400000===0?b:b+" "+v.toISOString().slice(11,19)}
 if(typeof v==="object"){if(v.richText)return v.richText.map(x=>x.text).join("");if("result" in v)return cellStr(v.result);if(v.text!=null)return cellStr(v.text);if(v.error)return"";return String(v)}
 return String(v)}
function sniff(file){const fd=fs.openSync(file,"r"),b=Buffer.alloc(8192),n=fs.readSync(fd,b,0,8192,0);fs.closeSync(fd);
 const t=b.slice(0,n).toString("utf8").split(/\r?\n/)[0]||"",c=[",",";","\t","|"].map(d=>[d,t.split(d).length]).sort((a,b)=>b[1]-a[1]);return c[0][1]>1?c[0][0]:","}
async function* rowsOf(file,ext,bytes){
 if(ext==="xls"){const wb=XLSX.readFile(file),ws=wb.Sheets[wb.SheetNames[0]];for(const r of XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:false}))yield r.map(String);bytes.n=bytes.size;return}
 const rs=fs.createReadStream(file),counter=new Transform({transform(c,e,cb){bytes.n+=c.length;cb(null,c)}});
 rs.on("error",()=>{});counter.on("error",()=>{});rs.pipe(counter);
 try{
  if(ext==="xlsx"){
   const rd=new ExcelJS.stream.xlsx.WorkbookReader(counter,{sharedStrings:"cache",hyperlinks:"ignore",styles:"ignore",worksheets:"emit"});
   for await(const ws of rd){let any=false;for await(const row of ws){any=true;const v=row.values,o=[];for(let i=1;i<v.length;i++)o.push(cellStr(v[i]));yield o}if(any)return}
  }else{
   const p=counter.pipe(parse({bom:true,relax_column_count:true,relax_quotes:true,skip_empty_lines:true,delimiter:sniff(file)}));p.on("error",()=>{});
   for await(const r of p)yield r}
 }finally{rs.destroy();counter.destroy()}}
const extOf=f=>path.extname(f).slice(1).toLowerCase();
const blank=r=>!r.some(c=>c!==""&&c!=null&&String(c).trim()!=="");
const hdrs=r=>r.map((h,i)=>String(h).trim()||`Column ${i+1}`);

async function inspect({file}){
 const bytes={n:0,size:fs.statSync(file).size};let headers=null;const sample=[];
 for await(const r of rowsOf(file,extOf(file),bytes)){if(blank(r))continue;if(!headers){headers=hdrs(r);continue}sample.push(r);if(sample.length>=5)break}
 post({type:"inspected",headers:headers||[],sample,ext:extOf(file),size:bytes.size})}

const esc=v=>{v=String(v??"");return/[",\r\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v};
function makeSink(file,fmt,headers,moneyPos,cur,cap,splitAt){
 let n=0,wb,ws,sheetNo=0,inSheet=0,out,buf=[];const money=new Set(moneyPos);
 if(fmt==="csv"){out=fs.createWriteStream(file);out.write("\ufeff"+headers.map(esc).join(",")+"\r\n")}
 else wb=new ExcelJS.stream.xlsx.WorkbookWriter({filename:file,useStyles:true,useSharedStrings:false});
 const newSheet=()=>{ws=wb.addWorksheet(sheetNo?`Data ${sheetNo+1}`:"Data");sheetNo++;inSheet=0;
  ws.columns=headers.map((h,i)=>({header:h,key:"c"+i,width:Math.min(36,Math.max(12,h.length+4))}))};
 return{get count(){return n},
  write(arr){if(cap&&n>=cap)return;n++;
   if(fmt==="csv"){buf.push(arr.map(esc).join(","));if(buf.length>=2000){out.write(buf.join("\r\n")+"\r\n");buf=[]}return}
   if(!ws||inSheet>=splitAt){if(ws)ws.commit();newSheet()}
   const row=ws.addRow(arr);for(const p of money){const v=arr[p];if(typeof v==="number")row.getCell(p+1).numFmt=Number.isInteger(v)?`"${cur}"#,##0`:`"${cur}"#,##0.00`}
   row.commit();inSheet++},
  async close(){if(fmt==="csv"){if(buf.length)out.write(buf.join("\r\n")+"\r\n");await new Promise(r=>out.end(r))}else{if(ws)ws.commit();await wb.commit()}}}}

async function processJob(job){
 const {file,outDir,licensed,settings,fmt}=job,ext=extOf(file),size=fs.statSync(file).size;
 const rules=settings.rules,opt=settings.opt,mode=settings.mode,splitAt=job.splitAt||SPLIT,fileExt=fmt==="csv"?"csv":"xlsx";
 fs.mkdirSync(outDir,{recursive:true});
 const t0=Date.now(),bytes={n:0,size},cap=licensed?0:FREE_OUT;
 let H=null,P=null,reqSet,outIdx,allIdx,truncated=false,lastP=0;
 const counts={total:0,clean:0,dupes:0,inc:0,inv:0,changed:0},missByCol={},preview={clean:[],dupes:[],inc:[],inv:[]},sinks={};
 let cleanComplete=0;const seen=new Set(),fz=new Map(),thr=THR[opt.sens||"balanced"];
 const live=()=>({clean:counts.clean,dupes:counts.dupes,inc:counts.inc,inv:counts.inv});
 const progress=(phase,force)=>{const now=Date.now();if(!force&&now-lastP<250)return;lastP=now;const el=(now-t0)/1000,pct=size?Math.min(99,bytes.n/size*100):0;
  post({type:"progress",phase,rows:counts.total,pct,rps:el>0?Math.round(counts.total/el):0,elapsed:el,eta:pct>1?el*(100-pct)/pct:null,live:live()})};
 const sink=(key,name,cols,extra)=>sinks[key]||(sinks[key]=Object.assign(makeSink(path.join(outDir,name+"."+fileExt),fileExt,cols.map(i=>H[i]).concat(extra?[extra]:[]),cols.map((c,p)=>P.isMoney[c]?p:-1).filter(p=>p>=0),opt.cur,cap,splitAt),{name,cols}));
 const arr=(p,cols,extra)=>{const a=cols.map(i=>fileExt==="csv"||p.nums[i]===undefined?p.cells[i]:p.nums[i]);if(extra!==undefined)a.push(extra);return a};
 for await(const r of rowsOf(file,ext,bytes)){
  if(!H){if(blank(r))continue;H=hdrs(r);
   const names=settings.auto?null:settings.reqNames;reqSet=settings.auto?defReq(H):new Set(names.map(h=>H.indexOf(h)).filter(i=>i>=0));
   allIdx=H.map((_,i)=>i);outIdx=settings.auto?allIdx:(settings.outNames.map(h=>H.indexOf(h)).filter(i=>i>=0));if(!outIdx.length)outIdx=allIdx;
   P=makeProcessor(H,reqSet,rules,mode,opt);continue}
  if(blank(r))continue;
  if(!licensed&&counts.total>=FREE_ROWS){truncated=true;break}
  counts.total++;const p=P.proc(r,counts.total-1,false);counts.changed+=p.changed;
  for(const h of p.miss){missByCol[h]=(missByCol[h]||0)+1;sink("m:"+h,"Missing - "+safe(h),allIdx).write(arr(p,allIdx))}
  let cat="clean",note="";
  if(rules.incomplete&&p.miss.length){cat="inc";note="Missing: "+p.miss.join(", ")}
  else if(p.bad.length){cat="inv";note="Invalid: "+p.bad.join(", ")}
  else if(rules.dedupe&&p.key){
   const k=p.key.length>48?crypto.createHash("md5").update(p.key).digest("base64"):p.key;
   if(seen.has(k)){cat="dupes";note="Duplicate: "+SHORT[mode]}
   else{
    if(p.sk&&p.nm){const b=fz.get(p.sk);if(b){for(const o of b)if(jw(o,p.nm)>=thr){cat="dupes";note="Similar: "+SHORT[mode];break}}}
    if(cat==="clean"){seen.add(k);if(p.sk&&p.nm){const b=fz.get(p.sk);if(b){if(b.length<200)b.push(p.nm)}else fz.set(p.sk,[p.nm])}}}}
  counts[cat]++;
  if(cat==="clean"){if(!p.miss.length)cleanComplete++;sink("clean","Cleaned Data",outIdx).write(arr(p,outIdx))}
  else if(cat==="dupes")sink("dupes","Removed Duplicates",allIdx,"Reason").write(arr(p,allIdx,note));
  else if(cat==="inc")sink("inc","Incomplete Rows",allIdx,"Missing columns").write(arr(p,allIdx,note));
  else sink("inv","Invalid Data",allIdx,"Problem").write(arr(p,allIdx,note));
  if(preview[cat].length<300)preview[cat].push({id:p.id,cells:p.cells,nums:p.nums,miss:p.miss,note,n:counts.total});
  if((counts.total&1023)===0)progress("Reading & cleaning rows…");
 }
 progress("Saving files…",true);
 const files=[];for(const s of Object.values(sinks)){await s.close();files.push({name:s.name+"."+fileExt,rows:s.count,path:path.join(outDir,s.name+"."+fileExt)})}
 const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet("Summary");const el=(Date.now()-t0)/1000;
 [["Metric","Value"],["Source file",path.basename(file)],["Rows read",counts.total],["Cleaned rows",counts.clean],["Duplicates removed",counts.dupes],["Incomplete rows",counts.inc],["Invalid rows",counts.inv],["Cells auto-fixed",counts.changed],["Duplicate key",MODES[mode]],["Time taken (s)",Math.round(el)],...Object.entries(missByCol).map(([h,n])=>["Missing: "+h,n])].forEach(r=>ws.addRow(r));
 ws.getColumn(1).width=30;ws.getColumn(2).width=28;const sp=path.join(outDir,"Summary.xlsx");await wb.xlsx.writeFile(sp);files.push({name:"Summary.xlsx",rows:null,path:sp});
 post({type:"done",H:H||[],counts,missByCol,preview,files,elapsed:el,rps:el>0?Math.round(counts.total/el):0,pct:counts.clean?Math.round(cleanComplete/counts.clean*100):100,cur:opt.cur,outDir,truncated})}

(async()=>{try{if(workerData.type==="inspect")await inspect(workerData);else await processJob(workerData)}catch(e){post({type:"error",message:e&&e.message||String(e)})}})();
