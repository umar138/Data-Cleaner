// Shared cleaning engine: used by the app UI (small files) and by the large-file worker (streaming).
export const find=(H,re)=>H.findIndex(h=>re.test(h));
export const isMissing=v=>v==null||/^(|n\/a)$/i.test(String(v).trim());
export const title=s=>s.toLowerCase().replace(/(^|[\s\-'])([a-z\u00C0-\u024F])/g,(m,a,b)=>a+b.toUpperCase());
export const MODES={name_phone:"Name + Phone Number",name_id:"Name + ID / CNIC",phone:"Phone Number Only",email:"Email Only",full:"Exact Full Row"};
export const SHORT={name_phone:"Name + Phone",name_id:"Name + ID",phone:"Phone",email:"Email",full:"Full Row"};
export const defReq=H=>new Set(H.map((_,i)=>i).filter(i=>!/^id$/i.test(H[i])));
const EMAIL=/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i;
const pad2=n=>String(n).padStart(2,"0");
const ymd=(y,m,d)=>{const t=new Date(Date.UTC(y,m-1,d));return t.getUTCMonth()===m-1&&t.getUTCDate()===d?`${y}-${pad2(m)}-${pad2(d)}`:null};
export function parseDate(s){let m;
 if(/^\d{5}$/.test(s)){const d=new Date(Math.round((+s-25569)*864e5));return isNaN(d)?null:`${d.getUTCFullYear()}-${pad2(d.getUTCMonth()+1)}-${pad2(d.getUTCDate())}`}
 if(m=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/))return ymd(+m[1],+m[2],+m[3]);
 if(m=s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/))return ymd(+m[3],+m[1],+m[2]);
 if(/[a-z]/i.test(s)){const d=new Date(s+" UTC");if(!isNaN(d))return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth()+1)}-${pad2(d.getUTCDate())}`}
 return null}
export function fmtPhone(s,region){
 const dg=s.replace(/\D/g,"");let n;
 if(region==="US"){if(dg.length===10)return`+1 (${dg.slice(0,3)}) ${dg.slice(3,6)}-${dg.slice(6)}`;if(dg.length===11&&dg[0]==="1")return`+1 (${dg.slice(1,4)}) ${dg.slice(4,7)}-${dg.slice(7)}`}
 if(region==="PK"){n=dg.startsWith("92")?dg.slice(2):dg.startsWith("0")?dg.slice(1):dg;if(n.length===10)return`+92 ${n.slice(0,3)} ${n.slice(3)}`}
 if(region==="UK"){n=dg.startsWith("44")?dg.slice(2):dg.startsWith("0")?dg.slice(1):dg;if(n.length===10)return`+44 ${n.slice(0,4)} ${n.slice(4)}`}
 return s}
export function jw(a,b){if(a===b)return 1;const la=a.length,lb=b.length;if(!la||!lb)return 0;
 const md=Math.max(0,Math.floor(Math.max(la,lb)/2)-1),am=Array(la).fill(false),bm=Array(lb).fill(false);let m=0;
 for(let i=0;i<la;i++){const lo=Math.max(0,i-md),hi=Math.min(lb-1,i+md);for(let j=lo;j<=hi;j++)if(!bm[j]&&a[i]===b[j]){am[i]=bm[j]=true;m++;break}}
 if(!m)return 0;let t=0,k=0;for(let i=0;i<la;i++)if(am[i]){while(!bm[k])k++;if(a[i]!==b[k])t++;k++}
 const j=(m/la+m/lb+(m-t/2)/m)/3;let l=0;while(l<4&&a[l]===b[l])l++;return j+l*0.1*(1-j)}
export const THR={strict:.95,balanced:.9,loose:.85};
const normPhone=v=>{v=v.replace(/\D/g,"");return v.length===11&&v[0]==="1"?v.slice(1):v};
const money2=(x,cur)=>{const a=Math.abs(x),str=Number.isInteger(a)?String(a):a.toFixed(2),[ip,dp]=str.split(".");return(x<0?"-":"")+cur+ip.replace(/\B(?=(\d{3})+(?!\d))/g,",")+(dp?"."+dp:"")};

// Builds a per-row processor. proc(row,index) cleans one row and reports problems.
export function makeProcessor(H,req,rules,mode,opt){
 const ix={id:find(H,/^id$/i),name:find(H,/name/i),city:find(H,/city|town/i),job:find(H,/job|title|position/i),phone:find(H,/phone|mobile|tel|cell/i),email:find(H,/e-?mail/i)};
 const idc=find(H,/cnic|national|ssn/i);ix.idc=idc>=0?idc:find(H,/(^|\W)id$/i);
 const isMoney=H.map(h=>/price|amount|cost|salary|revenue/i.test(h)),isDate=H.map(h=>/date|dob|joined|signup|created/i.test(h));
 const isText=H.map((_,c)=>c>=0&&(c===ix.name||c===ix.city||c===ix.job));
 const parts=({name_phone:[ix.name,ix.phone],name_id:[ix.name,ix.idc],phone:[ix.phone],email:[ix.email],full:H.map((_,i)=>i).filter(i=>i!==ix.id)}[mode]).filter(c=>c>=0);
 const reqArr=[...req],sc=mode==="name_phone"?ix.phone:mode==="name_id"?ix.idc:-1;
 const fz=!!(opt.fuzzy&&ix.name>=0&&sc>=0);
 function proc(r,n,wantLog){
  const nums={},id=ix.id>=0?String(r[ix.id]??"").trim():String(n+1),cells=new Array(H.length),log=wantLog?[]:null;let changed=0;
  for(let c=0;c<H.length;c++){
   const o=String(r[c]??"");let s=o;
   if(rules.text){s=s.replace(/\s+/g," ").trim();if(isText[c])s=title(s)}
   if(rules.format&&!isMissing(s)){
    if(c===ix.email)s=s.replace(/\s/g,"").toLowerCase();
    else if(c===ix.phone)s=fmtPhone(s,opt.region);
    else if(isMoney[c]){const x=parseFloat(s.replace(/[^\d.\-]/g,""));
     if(isFinite(x)&&/^[\s$€£,.\d\-]*(rs\.?)?[\s,.\d]*$/i.test(s)){nums[c]=x;s=money2(x,opt.cur)}}}
   if(opt.dates&&isDate[c]&&!isMissing(s)){const p=parseDate(s.trim());if(p)s=p}
   cells[c]=s;
   if(s!==o){changed++;if(log)log.push([c,o===""?"(empty)":o,s])}
  }
  const miss=reqArr.filter(c=>isMissing(r[c])).map(c=>H[c]),bad=[];
  if(opt.emailCheck&&ix.email>=0&&!isMissing(cells[ix.email])&&!EMAIL.test(cells[ix.email]))bad.push("Email");
  if(opt.dates)for(let c=0;c<H.length;c++)if(isDate[c]&&!isMissing(cells[c])&&!/^\d{4}-\d{2}-\d{2}$/.test(cells[c]))bad.push(H[c]);
  let key="";
  if(rules.dedupe){key=parts.map(c=>{let v=cells[c].toLowerCase().replace(/\s+/g," ").trim();
    if(c===ix.phone)v=normPhone(v);else if(c===ix.idc&&c!==ix.name)v=v.replace(/[^a-z0-9]/g,"");return v}).join("|");if(!key.replace(/\|/g,""))key=""}
  let sk="",nm="";
  if(fz){const v=cells[sc].toLowerCase();sk=sc===ix.phone?normPhone(v):v.replace(/[^a-z0-9]/g,"");nm=cells[ix.name].toLowerCase().split(/\s+/).filter(Boolean).sort().join(" ")}
  return{n,id,cells,nums,miss,bad,key,sk,nm,changed,log}}
 return{ix,proc,isMoney}}

// In-memory cleaning (small files) with duplicate groups the user can review.
export function clean(d,req,rules,mode,opt,dec={}){
 const H=d.headers,{ix,proc}=makeProcessor(H,req,rules,mode,opt);
 const out={clean:[],dupes:[],inc:[],inv:[]},log=[],pool=[];let changed=0;
 d.rows.forEach((r,n)=>{
  const p=proc(r,n,true);changed+=p.changed;
  p.log.forEach(([c,o,v])=>{if(log.length<5000)log.push({cells:[p.id,H[c],o,v],note:""})});
  const row={id:p.id,cells:p.cells,nums:p.nums,miss:p.miss};
  if(rules.incomplete&&p.miss.length){out.inc.push({...row,note:"Missing: "+p.miss.join(", ")});return}
  if(p.bad.length){out.inv.push({...row,note:"Invalid: "+p.bad.join(", ")});return}
  pool.push({...row,n,key:p.key,sk:p.sk,nm:p.nm})});
 const groups=[];
 if(rules.dedupe){
  const par=pool.map((_,i)=>i),root=i=>{while(par[i]!==i){par[i]=par[par[i]];i=par[i]}return i},uni=(x,y)=>{x=root(x);y=root(y);if(x!==y)par[Math.max(x,y)]=Math.min(x,y)};
  const byKey=new Map();pool.forEach((r,i)=>{if(!r.key)return;if(byKey.has(r.key))uni(i,byKey.get(r.key));else byKey.set(r.key,i)});
  if(opt.fuzzy){const thr=THR[opt.sens||"balanced"],bk=new Map();
   pool.forEach((r,i)=>{if(!r.sk||!r.nm)return;(bk.get(r.sk)||bk.set(r.sk,[]).get(r.sk)).push([i,r.nm])});
   bk.forEach(b=>{for(let x=0;x<b.length;x++)for(let y=x+1;y<b.length;y++)if(jw(b[x][1],b[y][1])>=thr)uni(b[x][0],b[y][0])})}
  const cl=new Map();pool.forEach((r,i)=>{const k=root(i);(cl.get(k)||cl.set(k,[]).get(k)).push(i)});
  cl.forEach(ids=>{if(ids.length<2)return;const mem=ids.map(i=>pool[i]),g={gid:"g"+mem[0].n,members:mem,kind:mem.every(m=>m.key&&m.key===mem[0].key)?"exact":"similar"};
   let dv=dec[g.gid];if(dv!=="ALL"&&!mem.some(m=>m.n===dv))dv=mem[0].n;
   g.keepSet=new Set(dv==="ALL"?mem.map(m=>m.n):[dv]);groups.push(g)})}
 const dropped=new Map();groups.forEach(g=>g.members.forEach(m=>{if(!g.keepSet.has(m.n))dropped.set(m.n,g)}));
 pool.forEach(r=>{const g=dropped.get(r.n);if(!g){out.clean.push(r);return}
  const k=g.members.find(m=>g.keepSet.has(m.n));out.dupes.push({...r,note:`${g.kind==="exact"?"Duplicate":"Similar"}: ${SHORT[mode]} (kept ID ${k.id})`})});
 const ok=out.clean.filter(r=>!r.miss.length).length;
 return{...out,groups,log,changed,cur:opt.cur,H,total:d.rows.length,pct:out.clean.length?Math.round(ok/out.clean.length*100):100,ix}}
