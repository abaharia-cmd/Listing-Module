"use client"
import { useState, useMemo, useCallback, useEffect } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, PieChart, Pie, Legend } from "recharts";
import * as XLSX from "xlsx";

const C = {
  bg: "#0B0F1A", card: "#131825", cardH: "#1A2035", bdr: "#1E2A40",
  ac: "#22D3A7", acD: "rgba(34,211,167,0.15)",
  w: "#F59E0B", wD: "rgba(245,158,11,0.12)",
  dn: "#EF4444", dnD: "rgba(239,68,68,0.12)",
  tx: "#E2E8F0", txD: "#64748B", sh: "#96BF48", bl: "#3B82F6",
};
const fmt = n => { if(Math.abs(n)>=1e6) return (n/1e6).toFixed(1)+"M"; if(Math.abs(n)>=1e3) return (n/1e3).toFixed(1)+"K"; return Number(n).toFixed(0); };
const fc = n => "EGP "+fmt(n);
const ttS = {background:C.card,border:`1px solid ${C.bdr}`,borderRadius:8,color:C.tx,fontSize:13};

/* ═══════════ DATA PROCESSING ═══════════ */
const OFFLINE_MAP={"Smouha Pos Team":"Smouha","October POS team":"October","Dokki POS team":"Dokki","Mall OF Arabia":"Mall of Arabia","Zayed POS team":"Zayed","Nasr City POS team":"Nasr City","New Cairo POS team":"New Cairo"};
const SKIP=new Set(["Total Values","Total Sales"]);

function parseXL(file){
  return new Promise((res,rej)=>{
    const r=new FileReader();
    r.onload=e=>{try{const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array",cellDates:true});res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:null,raw:false}));}catch(err){rej(err);}};
    r.onerror=()=>rej(new Error("File read failed"));
    r.readAsArrayBuffer(file);
  });
}

function findHeader(raw){
  for(let i=0;i<Math.min(raw.length,25);i++){
    const row=raw[i];
    if(row&&row.some(v=>String(v).trim()==="Sales Team")&&row.some(v=>String(v).trim()==="Sku")) return i;
  }
  return -1;
}

function parseDate(v){
  if(!v) return null;
  if(v instanceof Date&&!isNaN(v)) return v.toISOString().slice(0,10);
  const s=String(v).trim();
  // Try YYYY-MM-DD or YYYY/MM/DD
  const m=s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if(m) return `${m[1]}-${m[2].padStart(2,"0")}-${m[3].padStart(2,"0")}`;
  // Try DD/MM/YYYY or DD-MM-YYYY
  const m2=s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if(m2) return `${m2[3]}-${m2[2].padStart(2,"0")}-${m2[1].padStart(2,"0")}`;
  // Excel serial number
  const n=Number(v);
  if(n>40000&&n<60000){const d=new Date((n-25569)*86400000);return d.toISOString().slice(0,10);}
  return null;
}

async function parseFiles(retailFile,shopifyFile){
  const [rRaw,sRaw]=await Promise.all([parseXL(retailFile),parseXL(shopifyFile)]);
  const sH=sRaw[0].map(h=>String(h||"").trim());
  const sBCI=sH.indexOf("Product/Barcode");
  const shopBC=new Set();
  for(let i=1;i<sRaw.length;i++){const bc=sRaw[i]?.[sBCI];if(bc!=null&&String(bc).trim()) shopBC.add(String(bc).trim());}

  const hIdx=findHeader(rRaw);
  if(hIdx<0) throw new Error("Could not find header row in Retail file. Ensure it has 'Sales Team' and 'Sku' columns.");
  const hd=rRaw[hIdx].map(h=>String(h||"").trim());
  const ci=name=>hd.indexOf(name);
  const iST=ci("Sales Team"),iSku=ci("Sku"),iBC=ci("Barcode"),iProd=ci("Product"),iVN=ci("Vendor Name"),iCat=ci("Product Category"),iPC=ci("POS Category"),iSub=ci("Subtotal"),iQty=ci("Ordered Quantity"),iMar=ci("Margin");
  const iDate=ci("Order Date")!==-1?ci("Order Date"):ci("Effective Date");

  let lastT=null;const rows=[];let minD=null,maxD=null;
  for(let i=hIdx+1;i<rRaw.length;i++){
    const r=rRaw[i];if(!r) continue;
    const st=r[iST]!=null&&String(r[iST]).trim()?String(r[iST]).trim():lastT;
    if(r[iST]!=null&&String(r[iST]).trim()) lastT=st;
    if(!st||SKIP.has(st)) continue;
    const bc=r[iBC]!=null?String(r[iBC]).trim():null;if(!bc) continue;
    const dt=iDate>=0?parseDate(r[iDate]):null;
    if(dt){if(!minD||dt<minD) minD=dt;if(!maxD||dt>maxD) maxD=dt;}
    rows.push({team:st,bc,sku:r[iSku]!=null?String(r[iSku]).trim():"",product:r[iProd]!=null?String(r[iProd]).substring(0,55):"",vendor:r[iVN]!=null?String(r[iVN]).trim():"",category:r[iCat]!=null?String(r[iCat]).trim():"",posCat:r[iPC]!=null?String(r[iPC]).trim():"",sub:Number(r[iSub])||0,qty:Number(r[iQty])||0,margin:Number(r[iMar])||0,dt});
  }

  const allTeams=new Set(rows.map(r=>r.team));
  const brMap={};
  for(const [f,s] of Object.entries(OFFLINE_MAP)) if(allTeams.has(f)) brMap[f]=s;
  for(const t of allTeams) if(!brMap[t]&&t!=="Shopify"&&t!=="Amazon"&&t!=="Noon"&&t!=="Homzmart"&&t.toLowerCase().includes("pos")) brMap[t]=t.replace(/ POS team| Pos Team/gi,"").trim();
  const BN=Object.values(brMap);

  return {rows,shopBC:Array.from(shopBC),brMap,BN,minDate:minD,maxDate:maxD};
}

function computeMetrics(rows,shopBCArr,BN,brMap){
  const shopBC=new Set(shopBCArr);
  const pMap=new Map();
  for(const r of rows){
    if(!pMap.has(r.bc)) pMap.set(r.bc,{bc:r.bc,sku:r.sku,product:r.product,vendor:r.vendor,category:r.category,totalRev:0,totalQty:0,totalMargin:0,shopRev:0,brRev:Object.fromEntries(BN.map(b=>[b,0])),brQty:Object.fromEntries(BN.map(b=>[b,0]))});
    const p=pMap.get(r.bc);
    p.totalRev+=r.sub;p.totalQty+=r.qty;p.totalMargin+=r.margin;
    if(r.team==="Shopify") p.shopRev+=r.sub;
    if(brMap[r.team]){const bn=brMap[r.team];p.brRev[bn]=(p.brRev[bn]||0)+r.sub;p.brQty[bn]=(p.brQty[bn]||0)+r.qty;}
  }
  const prods=Array.from(pMap.values());
  for(const p of prods){p.onShopify=shopBC.has(p.bc);p.offRev=Object.values(p.brRev).reduce((a,b)=>a+b,0);p.offQty=Object.values(p.brQty).reduce((a,b)=>a+b,0);}

  const ov={total_skus:prods.length,listed:prods.filter(p=>p.onShopify).length,not_listed:prods.filter(p=>!p.onShopify).length,coverage_pct:prods.length>0?+(prods.filter(p=>p.onShopify).length/prods.length*100).toFixed(1):0,offline_rev:prods.reduce((s,p)=>s+p.offRev,0),shopify_rev:prods.reduce((s,p)=>s+p.shopRev,0)};

  const vMap=new Map();
  for(const p of prods){const v=p.vendor||"Unknown";if(!vMap.has(v)) vMap.set(v,{vendor:v,total:0,listed:0,offline_rev:0,shopify_rev:0});const m=vMap.get(v);m.total++;if(p.onShopify) m.listed++;m.offline_rev+=p.offRev;m.shopify_rev+=p.shopRev;}
  const vendors=Array.from(vMap.values()).map(v=>({...v,coverage:+(v.listed/v.total*100).toFixed(1)})).sort((a,b)=>b.total-a.total);

  const cMap=new Map();
  for(const p of prods){const c=p.category||"Unknown";if(!cMap.has(c)) cMap.set(c,{category:c,total:0,listed:0,offline_rev:0,shopify_rev:0});const m=cMap.get(c);m.total++;if(p.onShopify) m.listed++;m.offline_rev+=p.offRev;m.shopify_rev+=p.shopRev;}
  const categories=Array.from(cMap.values()).map(c=>({...c,coverage:+(c.listed/c.total*100).toFixed(1)})).sort((a,b)=>b.total-a.total);

  const branches=BN.map(bn=>{const bp=prods.filter(p=>p.brRev[bn]>0);const l=bp.filter(p=>p.onShopify).length;return{branch:bn,total_skus_sold:bp.length,listed_on_shopify:l,not_listed:bp.length-l,coverage:bp.length>0?+(l/bp.length*100).toFixed(1):0,total_revenue:bp.reduce((s,p)=>s+p.brRev[bn],0)};});

  const unlisted=prods.filter(p=>!p.onShopify).map(p=>({bc:p.bc,sku:p.sku,product:p.product,vendor:p.vendor,category:p.category,oRev:p.offRev,oQty:p.offQty,margin:p.totalMargin,...Object.fromEntries(BN.map(bn=>[`r_${bn}`,p.brRev[bn]]))}));

  const opps=prods.filter(p=>p.offRev>0&&!p.onShopify).sort((a,b)=>b.offRev-a.offRev).slice(0,100).map(p=>({sku:p.sku,product:p.product,vendor:p.vendor,category:p.category,offline_revenue:p.offRev,offline_qty:p.offQty,total_margin:p.totalMargin}));

  const vOpps=vendors.filter(v=>v.total>v.listed).map(v=>{const mr=prods.filter(p=>p.vendor===v.vendor&&!p.onShopify).reduce((s,p)=>s+p.offRev,0);return{...v,not_listed:v.total-v.listed,missed_rev:mr};}).filter(v=>v.missed_rev>0).sort((a,b)=>b.missed_rev-a.missed_rev).slice(0,30);

  return{overall:ov,vendors,categories,branches,unlisted,opportunities:opps,vendorOpps:vOpps,branchNames:BN};
}

/* ═══════════ COMPONENTS ═══════════ */
function Stat({label,value,sub,color=C.ac}){
  return <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:"24px 28px",flex:"1 1 200px",minWidth:200,position:"relative",overflow:"hidden"}}>
    <div style={{position:"absolute",top:0,left:0,right:0,height:3,background:`linear-gradient(90deg,${color},transparent)`}}/>
    <div style={{color:C.txD,fontSize:13,fontWeight:500,letterSpacing:"0.5px",textTransform:"uppercase",marginBottom:8}}>{label}</div>
    <div style={{color:C.tx,fontSize:32,fontWeight:700,fontFamily:"'JetBrains Mono',monospace",lineHeight:1.1}}>{value}</div>
    {sub&&<div style={{color:C.txD,fontSize:13,marginTop:6}}>{sub}</div>}
  </div>;
}

function CBar({pct,h=10}){
  const c=pct>=80?C.ac:pct>=50?C.w:C.dn;
  return <div style={{display:"flex",alignItems:"center",gap:8,width:"100%"}}>
    <div style={{flex:1,height:h,background:C.bdr,borderRadius:h/2,overflow:"hidden"}}><div style={{width:`${Math.min(pct,100)}%`,height:"100%",background:c,borderRadius:h/2,transition:"width 0.6s ease"}}/></div>
    <span style={{color:c,fontFamily:"'JetBrains Mono',monospace",fontSize:13,fontWeight:600,minWidth:48,textAlign:"right"}}>{pct.toFixed(1)}%</span>
  </div>;
}

function ST({columns,data,dSort,pageSize=15}){
  const [sort,setSort]=useState(dSort||{key:columns[0].key,dir:"desc"});
  const [pg,setPg]=useState(0);
  const [fl,setFl]=useState("");
  const fd=useMemo(()=>{if(!fl) return data;const lf=fl.toLowerCase();return data.filter(r=>columns.some(c=>String(r[c.key]||"").toLowerCase().includes(lf)));},[data,fl,columns]);
  const sd=useMemo(()=>[...fd].sort((a,b)=>{const av=a[sort.key],bv=b[sort.key],m=sort.dir==="asc"?1:-1;return typeof av==="number"?(av-bv)*m:String(av||"").localeCompare(String(bv||""))*m;}),[fd,sort]);
  const tp=Math.ceil(sd.length/pageSize);const pd2=sd.slice(pg*pageSize,(pg+1)*pageSize);
  return <div>
    <input type="text" placeholder="Search..." value={fl} onChange={e=>{setFl(e.target.value);setPg(0);}} style={{background:C.bg,border:`1px solid ${C.bdr}`,borderRadius:8,color:C.tx,padding:"10px 14px",marginBottom:12,width:"100%",fontSize:14,outline:"none",boxSizing:"border-box"}}/>
    <div style={{overflowX:"auto"}}><table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
      <thead><tr>{columns.map(c=><th key={c.key} onClick={()=>{setSort(p=>p.key===c.key?{key:c.key,dir:p.dir==="asc"?"desc":"asc"}:{key:c.key,dir:"desc"});setPg(0);}} style={{textAlign:c.align||"left",padding:"10px 12px",color:C.txD,borderBottom:`1px solid ${C.bdr}`,cursor:"pointer",whiteSpace:"nowrap",fontWeight:600,fontSize:12,userSelect:"none"}}>{c.label} {sort.key===c.key?(sort.dir==="asc"?"↑":"↓"):""}</th>)}</tr></thead>
      <tbody>{pd2.map((row,i)=><tr key={i} style={{borderBottom:`1px solid ${C.bdr}`}} onMouseEnter={e=>e.currentTarget.style.background=C.cardH} onMouseLeave={e=>e.currentTarget.style.background="transparent"}>{columns.map(c=><td key={c.key} style={{padding:"10px 12px",color:C.tx,textAlign:c.align||"left",whiteSpace:"nowrap"}}>{c.render?c.render(row[c.key],row):row[c.key]}</td>)}</tr>)}</tbody>
    </table></div>
    {tp>1&&<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:12,color:C.txD,fontSize:13}}>
      <span>Showing {pg*pageSize+1}–{Math.min((pg+1)*pageSize,sd.length)} of {sd.length}</span>
      <div style={{display:"flex",gap:6}}>
        <button onClick={()=>setPg(p=>Math.max(0,p-1))} disabled={pg===0} style={{background:C.bdr,color:C.tx,border:"none",borderRadius:6,padding:"6px 12px",cursor:pg===0?"not-allowed":"pointer",opacity:pg===0?0.4:1}}>Prev</button>
        <button onClick={()=>setPg(p=>Math.min(tp-1,p+1))} disabled={pg>=tp-1} style={{background:C.bdr,color:C.tx,border:"none",borderRadius:6,padding:"6px 12px",cursor:pg>=tp-1?"not-allowed":"pointer",opacity:pg>=tp-1?0.4:1}}>Next</button>
      </div>
    </div>}
  </div>;
}

/* ═══════════ DRILL-DOWN MODAL ═══════════ */
function Drill({vendor,unlisted,branchNames,onClose}){
  const vd=useMemo(()=>unlisted.filter(r=>r.vendor===vendor),[vendor,unlisted]);
  const [copied,setCopied]=useState(false);
  const [showRaw,setShowRaw]=useState(false);
  const csvText=useMemo(()=>{
    const h=["Barcode","SKU","Vendor","Category","Offline Revenue","Offline Qty","Margin",...branchNames.map(b=>"Rev "+b)];
    const rows=vd.map(r=>[r.bc,r.sku,r.vendor,r.category,r.oRev,r.oQty,r.margin,...branchNames.map(b=>r["r_"+b]||0)]);
    return [h.join("\t"),...rows.map(r=>r.join("\t"))].join("\n");
  },[vd,branchNames]);
  const copy=useCallback(()=>{navigator.clipboard.writeText(csvText).then(()=>{setCopied(true);setTimeout(()=>setCopied(false),2000);}).catch(()=>setShowRaw(true));},[csvText]);
  const tRev=vd.reduce((s,r)=>s+r.oRev,0);const tQty=vd.reduce((s,r)=>s+r.oQty,0);
  return <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.7)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:20}} onClick={e=>{if(e.target===e.currentTarget) onClose();}}>
    <div style={{background:C.bg,border:`1px solid ${C.bdr}`,borderRadius:20,width:"95%",maxWidth:1100,maxHeight:"90vh",display:"flex",flexDirection:"column",overflow:"hidden"}}>
      <div style={{padding:"20px 28px",borderBottom:`1px solid ${C.bdr}`,display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexShrink:0}}>
        <div>
          <h2 style={{margin:"0 0 6px 0",fontSize:20,fontWeight:700,color:C.tx}}>{vendor} — <span style={{color:C.dn}}>{vd.length} Unlisted SKUs</span></h2>
          <div style={{display:"flex",gap:20,color:C.txD,fontSize:13}}>
            <span>Offline Revenue: <strong style={{color:C.w}}>{fc(tRev)}</strong></span>
            <span>Units Sold: <strong style={{color:C.tx}}>{tQty.toLocaleString()}</strong></span>
          </div>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center"}}>
          <button onClick={copy} style={{background:`linear-gradient(135deg,${C.ac},#1AAB8A)`,color:"#000",border:"none",borderRadius:10,padding:"10px 20px",fontSize:14,fontWeight:700,cursor:"pointer"}}>{copied?"✓ Copied!":"📋 Copy for Excel"}</button>
          <button onClick={()=>setShowRaw(!showRaw)} style={{background:C.card,color:C.txD,border:`1px solid ${C.bdr}`,borderRadius:10,padding:"10px 14px",fontSize:13,cursor:"pointer"}}>{showRaw?"Hide Raw":"Show Raw"}</button>
          <button onClick={onClose} style={{background:C.card,color:C.txD,border:`1px solid ${C.bdr}`,borderRadius:10,padding:"10px 14px",fontSize:18,cursor:"pointer",lineHeight:1}}>✕</button>
        </div>
      </div>
      <div style={{padding:"16px 28px 28px",overflowY:"auto",flex:1}}>
        {showRaw&&<div style={{marginBottom:16}}>
          <p style={{color:C.txD,fontSize:12,margin:"0 0 8px 0"}}>Select all (Ctrl+A) → Copy (Ctrl+C) → Paste into Excel or Google Sheets</p>
          <textarea readOnly value={csvText} style={{width:"100%",height:200,background:C.card,color:C.tx,border:`1px solid ${C.bdr}`,borderRadius:8,padding:12,fontSize:12,fontFamily:"'JetBrains Mono',monospace",resize:"vertical",boxSizing:"border-box"}} onFocus={e=>e.target.select()}/>
        </div>}
        <ST dSort={{key:"oRev",dir:"desc"}} pageSize={20}
          columns={[{key:"bc",label:"Barcode"},{key:"sku",label:"SKU"},{key:"category",label:"Category"},
            {key:"oRev",label:"Offline Rev.",align:"right",render:v=><span style={{color:C.w,fontWeight:600}}>{fc(v)}</span>},
            {key:"oQty",label:"Qty",align:"right"},
            {key:"margin",label:"Margin",align:"right",render:v=><span style={{color:v>0?C.ac:C.dn}}>{fc(v)}</span>},
            ...branchNames.map(b=>({key:"r_"+b,label:b,align:"right",render:v=>v?<span>{fmt(v)}</span>:<span style={{color:C.bdr}}>—</span>}))
          ]} data={vd}/>
      </div>
    </div>
  </div>;
}

/* ═══════════ STORAGE HELPERS ═══════════ */
async function saveAnalysis(label,data){
  const id="analysis:"+Date.now();
  const record={label,date:new Date().toISOString(),data};
  try{await window.storage.set(id,JSON.stringify(record));return true;}catch(e){console.error("Save failed:",e);return false;}
}
async function listAnalyses(){
  try{const res=await window.storage.list("analysis:");if(!res||!res.keys) return [];
    const items=[];for(const k of res.keys){try{const r=await window.storage.get(k);if(r&&r.value){const parsed=JSON.parse(r.value);items.push({id:k,label:parsed.label,date:parsed.date});}}catch(e){}}
    return items.sort((a,b)=>b.date.localeCompare(a.date));
  }catch(e){return [];}
}
async function loadAnalysis(id){
  try{const r=await window.storage.get(id);if(r&&r.value){const parsed=JSON.parse(r.value);return parsed.data;}return null;}catch(e){return null;}
}
async function deleteAnalysis(id){
  try{await window.storage.delete(id);return true;}catch(e){return false;}
}

/* ═══════════ UPLOAD SCREEN ═══════════ */
function UploadScreen({onReady}){
  const [f1,setF1]=useState(null);const [f2,setF2]=useState(null);
  const [label,setLabel]=useState("");
  const [loading,setLoading]=useState(false);const [error,setError]=useState(null);
  const [saved,setSaved]=useState([]);const [loadingSaved,setLoadingSaved]=useState(true);
  const [loadingId,setLoadingId]=useState(null);const [deletingId,setDeletingId]=useState(null);

  // Load saved analyses on mount
  useEffect(()=>{listAnalyses().then(items=>{setSaved(items);setLoadingSaved(false);}).catch(()=>setLoadingSaved(false));},[]);

  const go=async()=>{
    setLoading(true);setError(null);
    try{
      const parsed=await parseFiles(f1,f2);
      const metrics=computeMetrics(parsed.rows,parsed.shopBC,parsed.BN,parsed.brMap);
      const name=label.trim()||f1.name.replace(/\.[^.]+$/,"")+" — "+new Date().toLocaleDateString("en-GB",{day:"numeric",month:"short",year:"numeric"});
      const ok=await saveAnalysis(name,metrics);
      if(ok){const items=await listAnalyses();setSaved(items);}
      onReady(metrics,name,parsed);
    }catch(e){setError(e.message);setLoading(false);}
  };

  const load=async(id)=>{
    setLoadingId(id);setError(null);
    try{const d=await loadAnalysis(id);const lbl=saved.find(s=>s.id===id)?.label||"";if(d) onReady(d,lbl,null); else setError("Failed to load saved analysis.");}
    catch(e){setError(e.message);}
    setLoadingId(null);
  };

  const del=async(id)=>{
    setDeletingId(id);
    await deleteAnalysis(id);
    const items=await listAnalyses();setSaved(items);
    setDeletingId(null);
  };

  const DS=file=>({border:`2px dashed ${file?C.ac:C.bdr}`,borderRadius:16,padding:"28px 20px",textAlign:"center",cursor:"pointer",transition:"all 0.3s",background:file?C.acD:C.card,flex:1,minWidth:260});
  const FD=({lbl,desc,file,onF,accept})=>(<label style={DS(file)}>
    <input type="file" accept={accept} style={{display:"none"}} onChange={e=>e.target.files[0]&&onF(e.target.files[0])}/>
    <div style={{fontSize:36,marginBottom:10}}>{file?"✓":"📁"}</div>
    <div style={{color:C.tx,fontSize:15,fontWeight:700,marginBottom:4}}>{lbl}</div>
    <div style={{color:C.txD,fontSize:12,lineHeight:1.4}}>{desc}</div>
    {file&&<div style={{color:C.ac,fontSize:13,fontWeight:600,marginTop:10,wordBreak:"break-all"}}>{file.name}</div>}
  </label>);

  return <div style={{background:C.bg,color:C.tx,minHeight:"100vh",fontFamily:"'Inter',-apple-system,sans-serif",display:"flex",flexDirection:"column",alignItems:"center",padding:"40px 32px"}}>
    <link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet"/>
    <div style={{width:40,height:40,borderRadius:10,background:`linear-gradient(135deg,${C.ac},${C.sh})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:20,marginBottom:16}}>⚡</div>
    <h1 style={{margin:"0 0 6px 0",fontSize:26,fontWeight:700,letterSpacing:"-0.5px",textAlign:"center"}}>Odoo × Shopify Coverage Analyzer</h1>
    <p style={{margin:"0 0 32px 0",color:C.txD,fontSize:14,textAlign:"center",maxWidth:500}}>Upload new exports or load a previous analysis from your saved files.</p>

    {/* ── Saved Analyses ── */}
    {!loadingSaved&&saved.length>0&&<div style={{width:"100%",maxWidth:700,marginBottom:32}}>
      <h2 style={{fontSize:16,fontWeight:700,margin:"0 0 14px 0",display:"flex",alignItems:"center",gap:8}}>
        <span style={{fontSize:18}}>📂</span> Saved Analyses
      </h2>
      <div style={{display:"flex",flexDirection:"column",gap:8}}>
        {saved.map(s=><div key={s.id} style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:12,padding:"14px 18px",display:"flex",alignItems:"center",justifyContent:"space-between",gap:12}}>
          <div style={{flex:1,minWidth:0}}>
            <div style={{color:C.tx,fontSize:14,fontWeight:600,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{s.label}</div>
            <div style={{color:C.txD,fontSize:12,marginTop:2}}>{new Date(s.date).toLocaleDateString("en-GB",{day:"numeric",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"})}</div>
          </div>
          <div style={{display:"flex",gap:6,flexShrink:0}}>
            <button onClick={()=>load(s.id)} disabled={!!loadingId} style={{background:C.acD,color:C.ac,border:`1px solid ${C.ac}44`,borderRadius:8,padding:"8px 16px",fontSize:13,fontWeight:600,cursor:loadingId?"wait":"pointer"}}>
              {loadingId===s.id?"Loading...":"Open"}</button>
            <button onClick={()=>del(s.id)} disabled={!!deletingId} style={{background:C.dnD,color:C.dn,border:`1px solid ${C.dn}44`,borderRadius:8,padding:"8px 12px",fontSize:13,cursor:deletingId?"wait":"pointer",opacity:deletingId===s.id?0.5:1}}>✕</button>
          </div>
        </div>)}
      </div>
    </div>}

    {/* ── Divider ── */}
    {!loadingSaved&&saved.length>0&&<div style={{width:"100%",maxWidth:700,display:"flex",alignItems:"center",gap:16,marginBottom:28}}>
      <div style={{flex:1,height:1,background:C.bdr}}/>
      <span style={{color:C.txD,fontSize:13,fontWeight:500}}>or upload new files</span>
      <div style={{flex:1,height:1,background:C.bdr}}/>
    </div>}

    {/* ── Upload Area ── */}
    <div style={{display:"flex",gap:16,flexWrap:"wrap",maxWidth:700,width:"100%",marginBottom:16}}>
      <FD lbl="Retail Sales Report" desc="Odoo export with Sales Team, SKU, Barcode, Vendor, Category, Subtotal..." file={f1} onF={setF1} accept=".xlsx,.xls,.csv"/>
      <FD lbl="Shopify Listed Products" desc="Shopify/Odoo export with Product/Barcode column for listed items" file={f2} onF={setF2} accept=".xlsx,.xls,.csv"/>
    </div>

    {/* ── Label input ── */}
    {f1&&f2&&<input type="text" placeholder="Name this analysis (optional, e.g. 'Jan–Feb 2026 Sales')" value={label} onChange={e=>setLabel(e.target.value)}
      style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:10,color:C.tx,padding:"12px 16px",marginBottom:16,width:"100%",maxWidth:700,fontSize:14,outline:"none",boxSizing:"border-box"}}/>}

    {error&&<div style={{background:C.dnD,border:`1px solid ${C.dn}44`,borderRadius:12,padding:"14px 20px",color:C.dn,fontSize:14,marginBottom:16,maxWidth:700,width:"100%"}}><strong>Error:</strong> {error}</div>}

    <button onClick={go} disabled={!f1||!f2||loading} style={{background:f1&&f2&&!loading?`linear-gradient(135deg,${C.ac},#1AAB8A)`:C.bdr,color:f1&&f2&&!loading?"#000":C.txD,border:"none",borderRadius:14,padding:"16px 48px",fontSize:16,fontWeight:700,cursor:f1&&f2&&!loading?"pointer":"not-allowed",transition:"all 0.3s",minWidth:220}}>
      {loading?"Processing & Saving...":"Analyze & Save"}
    </button>
    {loading&&<div style={{marginTop:16,color:C.txD,fontSize:13}}>Parsing Excel files and computing metrics... This may take a few seconds.</div>}
  </div>;
}

/* ═══════════ DASHBOARD ═══════════ */
const TABS=[{id:"overview",label:"Overview"},{id:"vendors",label:"By Vendor"},{id:"categories",label:"By Category"},{id:"branches",label:"By Branch"},{id:"opportunities",label:"Opportunities"}];

function Dash({data,label,rawData,onReset}){
  const [tab,setTab]=useState("overview");const [drillV,setDrillV]=useState(null);
  const canFilter=!!rawData;
  const [dateFrom,setDateFrom]=useState(rawData?.minDate||"");
  const [dateTo,setDateTo]=useState(rawData?.maxDate||"");
  const [activeFrom,setActiveFrom]=useState("");
  const [activeTo,setActiveTo]=useState("");

  // Recompute metrics when date filter changes
  const filtered=useMemo(()=>{
    if(!canFilter||(!activeFrom&&!activeTo)) return data;
    const fRows=rawData.rows.filter(r=>{
      if(!r.dt) return true;
      if(activeFrom&&r.dt<activeFrom) return false;
      if(activeTo&&r.dt>activeTo) return false;
      return true;
    });
    return computeMetrics(fRows,rawData.shopBC,rawData.BN,rawData.brMap);
  },[canFilter,activeFrom,activeTo,rawData,data]);

  const applyFilter=()=>{setActiveFrom(dateFrom);setActiveTo(dateTo);};
  const clearFilter=()=>{setDateFrom(rawData?.minDate||"");setDateTo(rawData?.maxDate||"");setActiveFrom("");setActiveTo("");};
  const isFiltered=activeFrom||activeTo;

  const {overall:ov,vendors,categories,branches,unlisted,opportunities,vendorOpps,branchNames}=filtered;
  const catChart=categories.map(c=>({name:c.category,coverage:c.coverage,total:c.total})).sort((a,b)=>b.total-a.total);
  const brChart=branches.map(b=>({name:b.branch,coverage:b.coverage,listed:b.listed_on_shopify,not_listed:b.not_listed,revenue:b.total_revenue}));
  const pie=[{name:"Listed",value:ov.listed},{name:"Not Listed",value:ov.not_listed}];

  return <div style={{background:C.bg,color:C.tx,minHeight:"100vh",fontFamily:"'Inter',-apple-system,sans-serif"}}>
    <link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet"/>
    {drillV&&<Drill vendor={drillV} unlisted={unlisted} branchNames={branchNames} onClose={()=>setDrillV(null)}/>}
    <div style={{background:`linear-gradient(135deg,${C.card} 0%,${C.bg} 100%)`,borderBottom:`1px solid ${C.bdr}`,padding:"28px 32px"}}>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:6}}>
        <div style={{display:"flex",alignItems:"center",gap:14}}>
          <div style={{width:40,height:40,borderRadius:10,background:`linear-gradient(135deg,${C.ac},${C.sh})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:20}}>⚡</div>
          <div><h1 style={{margin:0,fontSize:22,fontWeight:700,letterSpacing:"-0.5px"}}>Odoo × Shopify Coverage Analyzer</h1>
          <p style={{margin:0,color:C.txD,fontSize:13}}>{label?<><span style={{color:C.ac,fontWeight:600}}>{label}</span> · </>:null}Product listing gap analysis across {branchNames.length} retail branches & Shopify</p></div>
        </div>
        <button onClick={onReset} style={{background:C.card,color:C.txD,border:`1px solid ${C.bdr}`,borderRadius:10,padding:"10px 18px",fontSize:13,fontWeight:600,cursor:"pointer"}}>↻ New Upload</button>
      </div>
      <div style={{display:"flex",gap:4,marginTop:20,flexWrap:"wrap"}}>
        {TABS.map(t=><button key={t.id} onClick={()=>setTab(t.id)} style={{background:tab===t.id?C.acD:"transparent",color:tab===t.id?C.ac:C.txD,border:tab===t.id?`1px solid ${C.ac}33`:`1px solid transparent`,borderRadius:8,padding:"8px 18px",fontSize:13,fontWeight:600,cursor:"pointer"}}>{t.label}</button>)}
      </div>
    </div>

    {/* ── Date Filter Bar ── */}
    {canFilter&&<div style={{borderBottom:`1px solid ${C.bdr}`,padding:"12px 32px",background:C.card}}>
      <div style={{display:"flex",alignItems:"center",gap:12,flexWrap:"wrap"}}>
        <span style={{color:C.txD,fontSize:13,fontWeight:600,marginRight:2}}>📅 Date Range:</span>
        <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)} min={rawData.minDate} max={rawData.maxDate}
          style={{background:C.bg,border:`1px solid ${C.bdr}`,borderRadius:8,color:C.tx,padding:"7px 12px",fontSize:13,outline:"none",colorScheme:"dark"}}/>
        <span style={{color:C.txD,fontSize:13}}>to</span>
        <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)} min={rawData.minDate} max={rawData.maxDate}
          style={{background:C.bg,border:`1px solid ${C.bdr}`,borderRadius:8,color:C.tx,padding:"7px 12px",fontSize:13,outline:"none",colorScheme:"dark"}}/>
        <button onClick={applyFilter} style={{background:C.acD,color:C.ac,border:`1px solid ${C.ac}44`,borderRadius:8,padding:"7px 16px",fontSize:13,fontWeight:600,cursor:"pointer"}}>Apply</button>
        {isFiltered&&<button onClick={clearFilter} style={{background:C.dnD,color:C.dn,border:`1px solid ${C.dn}44`,borderRadius:8,padding:"7px 14px",fontSize:13,fontWeight:600,cursor:"pointer"}}>✕ Clear</button>}
        {isFiltered&&<span style={{color:C.w,fontSize:12,fontWeight:600,marginLeft:4}}>Filtered: {activeFrom||rawData.minDate} → {activeTo||rawData.maxDate}</span>}
        {!isFiltered&&<span style={{color:C.txD,fontSize:12}}>Full range: {rawData.minDate} → {rawData.maxDate}</span>}
      </div>
      <div style={{display:"flex",gap:6,marginTop:10}}>
        {[{label:"Last 7 days",days:7},{label:"Last 14 days",days:14},{label:"Last 30 days",days:30},{label:"This Month",days:"month"},{label:"All Data",days:0}].map(p=>{
          const click=()=>{
            if(p.days===0){clearFilter();return;}
            const max=new Date(rawData.maxDate);
            let from;
            if(p.days==="month"){from=new Date(max.getFullYear(),max.getMonth(),1);}
            else{from=new Date(max);from.setDate(from.getDate()-p.days+1);}
            const fStr=from.toISOString().slice(0,10);
            setDateFrom(fStr<rawData.minDate?rawData.minDate:fStr);setDateTo(rawData.maxDate);
            setActiveFrom(fStr<rawData.minDate?rawData.minDate:fStr);setActiveTo(rawData.maxDate);
          };
          return <button key={p.label} onClick={click} style={{background:C.bg,color:C.txD,border:`1px solid ${C.bdr}`,borderRadius:6,padding:"5px 12px",fontSize:12,cursor:"pointer",transition:"all 0.15s"}}
            onMouseEnter={e=>{e.currentTarget.style.color=C.ac;e.currentTarget.style.borderColor=C.ac+"66";}}
            onMouseLeave={e=>{e.currentTarget.style.color=C.txD;e.currentTarget.style.borderColor=C.bdr;}}>{p.label}</button>;
        })}
      </div>
    </div>}

    <div style={{padding:"24px 32px",maxWidth:1280,margin:"0 auto"}}>

      {tab==="overview"&&<div>
        <div style={{display:"flex",gap:16,flexWrap:"wrap",marginBottom:28}}>
          <Stat label="Total Odoo SKUs" value={ov.total_skus.toLocaleString()} color={C.bl}/>
          <Stat label="Listed on Shopify" value={ov.listed.toLocaleString()} sub={`${ov.coverage_pct}% coverage`} color={C.sh}/>
          <Stat label="Not Listed" value={ov.not_listed.toLocaleString()} sub="Missing from Shopify" color={C.dn}/>
          <Stat label="Offline Revenue" value={fc(ov.offline_rev)} color={C.ac}/>
          <Stat label="Shopify Revenue" value={fc(ov.shopify_rev)} color={C.sh}/>
        </div>
        <div style={{display:"flex",gap:20,flexWrap:"wrap",marginBottom:28}}>
          <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,flex:"1 1 320px",minWidth:300}}>
            <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Overall Coverage</h3>
            <ResponsiveContainer width="100%" height={260}>
              <PieChart><Pie data={pie} cx="50%" cy="50%" innerRadius={65} outerRadius={95} paddingAngle={3} dataKey="value" stroke="none">
                {pie.map((_,i)=><Cell key={i} fill={[C.ac,C.dn][i]}/>)}</Pie>
                <Legend formatter={v=><span style={{color:C.tx,fontSize:13}}>{v}</span>}/>
                <Tooltip contentStyle={ttS}/></PieChart>
            </ResponsiveContainer>
          </div>
          <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,flex:"2 1 500px",minWidth:400}}>
            <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Coverage by Category</h3>
            <ResponsiveContainer width="100%" height={260}>
              <BarChart data={catChart} layout="vertical" margin={{left:120}}>
                <XAxis type="number" domain={[0,100]} tick={{fill:C.txD,fontSize:11}} tickFormatter={v=>v+"%"}/>
                <YAxis type="category" dataKey="name" tick={{fill:C.txD,fontSize:11}} width={115}/>
                <Tooltip contentStyle={ttS} formatter={v=>[v+"%","Coverage"]}/>
                <Bar dataKey="coverage" radius={[0,4,4,0]} barSize={14}>
                  {catChart.map((c,i)=><Cell key={i} fill={c.coverage>=80?C.ac:c.coverage>=50?C.w:C.dn}/>)}</Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24}}>
          <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Branch Shopify Coverage (% of sold SKUs listed)</h3>
          <ResponsiveContainer width="100%" height={280}>
            <BarChart data={brChart} margin={{bottom:10}}>
              <XAxis dataKey="name" tick={{fill:C.txD,fontSize:12}}/><YAxis domain={[0,100]} tick={{fill:C.txD,fontSize:11}} tickFormatter={v=>v+"%"}/>
              <Tooltip contentStyle={ttS} formatter={(v,n)=>n==="coverage"?[v+"%","Coverage"]:[v.toLocaleString(),n]}/>
              <Bar dataKey="coverage" radius={[6,6,0,0]} barSize={42}>{brChart.map((b,i)=><Cell key={i} fill={b.coverage>=80?C.ac:b.coverage>=50?C.w:C.dn}/>)}</Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>}

      {tab==="vendors"&&<div>
        {/* Underperforming Online */}
        {(()=>{
          const up=vendors.filter(v=>v.coverage>=50&&v.offline_rev>0&&v.shopify_rev>=0).map(v=>{
            const totalRev=v.offline_rev+v.shopify_rev;
            const onlineShare=totalRev>0?v.shopify_rev/totalRev*100:0;
            return {...v,not_listed:v.total-v.listed,online_share:+onlineShare.toFixed(1),total_rev:totalRev};
          }).filter(v=>v.total_rev>5000).sort((a,b)=>a.online_share-b.online_share);
          return up.length>0&&<div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,marginBottom:20}}>
            <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:4}}>
              <span style={{fontSize:20}}>🔍</span>
              <h3 style={{margin:0,fontSize:15,fontWeight:600,color:C.w}}>Listed but Underperforming Online</h3>
            </div>
            <p style={{margin:"0 0 16px 0",color:C.txD,fontSize:13}}>Vendors with ≥50% listing coverage but Shopify revenue is a small share of total — potential to boost online sales with better visibility, pricing, or marketing.</p>
            <ST dSort={{key:"online_share",dir:"asc"}} pageSize={10}
              columns={[
                {key:"vendor",label:"Vendor"},
                {key:"total",label:"SKUs",align:"right"},
                {key:"coverage",label:"Coverage",align:"right",render:v=><CBar pct={v}/>},
                {key:"offline_rev",label:"Offline Rev.",align:"right",render:v=>fc(v)},
                {key:"shopify_rev",label:"Shopify Rev.",align:"right",render:v=><span style={{color:C.sh}}>{fc(v)}</span>},
                {key:"online_share",label:"Online Share",align:"right",render:(v)=>{
                  const c=v<=5?C.dn:v<=15?C.w:C.ac;
                  return <div style={{display:"flex",alignItems:"center",gap:6,justifyContent:"flex-end"}}>
                    <div style={{width:50,height:6,background:C.bdr,borderRadius:3,overflow:"hidden"}}><div style={{width:`${Math.min(v,100)}%`,height:"100%",background:c,borderRadius:3}}/></div>
                    <span style={{color:c,fontFamily:"'JetBrains Mono',monospace",fontSize:13,fontWeight:600,minWidth:40}}>{v}%</span>
                  </div>;
                }},
              ]} data={up}/>
          </div>;
        })()}
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24}}>
        <h3 style={{margin:"0 0 4px 0",fontSize:15,fontWeight:600}}>Vendor Coverage Breakdown</h3>
        <p style={{margin:"0 0 16px 0",color:C.txD,fontSize:13}}>All {vendors.length} vendors — click the red "Not Listed" count to drill down & copy data</p>
        <ST dSort={{key:"total",dir:"desc"}}
          columns={[{key:"vendor",label:"Vendor"},{key:"total",label:"Total SKUs",align:"right"},
            {key:"listed",label:"Listed",align:"right",render:v=><span style={{color:C.ac}}>{v}</span>},
            {key:"not_listed",label:"Not Listed",align:"right",render:(_,row)=>{const nl=row.total-row.listed;return nl>0?<button onClick={e=>{e.stopPropagation();setDrillV(row.vendor);}} style={{background:C.dnD,color:C.dn,border:`1px solid ${C.dn}44`,borderRadius:6,padding:"3px 10px",cursor:"pointer",fontWeight:600,fontSize:13,fontFamily:"'JetBrains Mono',monospace"}}>{nl} →</button>:<span style={{color:C.txD}}>0</span>;}},
            {key:"coverage",label:"Coverage",align:"right",render:v=><CBar pct={v}/>},
            {key:"offline_rev",label:"Offline Rev.",align:"right",render:v=>fc(v)},
            {key:"shopify_rev",label:"Shopify Rev.",align:"right",render:v=><span style={{color:C.sh}}>{fc(v)}</span>},
          ]} data={vendors.map(v=>({...v,not_listed:v.total-v.listed}))}/>
      </div>
      </div>}

      {tab==="categories"&&<div>
        {/* Underperforming Online Categories */}
        {(()=>{
          const up=categories.filter(c=>c.coverage>=50&&c.offline_rev>0).map(c=>{
            const totalRev=c.offline_rev+c.shopify_rev;
            const onlineShare=totalRev>0?c.shopify_rev/totalRev*100:0;
            return {...c,online_share:+onlineShare.toFixed(1),total_rev:totalRev};
          }).filter(c=>c.total_rev>1000).sort((a,b)=>a.online_share-b.online_share);
          return up.length>0&&<div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,marginBottom:20}}>
            <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:4}}>
              <span style={{fontSize:20}}>🔍</span>
              <h3 style={{margin:0,fontSize:15,fontWeight:600,color:C.w}}>Listed but Underperforming Online</h3>
            </div>
            <p style={{margin:"0 0 16px 0",color:C.txD,fontSize:13}}>Categories with ≥50% listing coverage but where Shopify captures only a small share of total revenue — signals potential for online growth through promotions, SEO, or better product pages.</p>
            <div style={{overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                <thead><tr>
                  {["Category","SKUs","Coverage","Offline Rev.","Shopify Rev.","Online Share"].map((h,i)=>
                    <th key={i} style={{textAlign:i>0?"right":"left",padding:"10px 12px",color:C.txD,borderBottom:`1px solid ${C.bdr}`,fontWeight:600,fontSize:12,whiteSpace:"nowrap"}}>{h}</th>)}
                </tr></thead>
                <tbody>{up.map((r,i)=><tr key={i} style={{borderBottom:`1px solid ${C.bdr}`}} onMouseEnter={e=>e.currentTarget.style.background=C.cardH} onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                  <td style={{padding:"10px 12px",color:C.tx}}>{r.category}</td>
                  <td style={{padding:"10px 12px",color:C.tx,textAlign:"right"}}>{r.total}</td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}><CBar pct={r.coverage}/></td>
                  <td style={{padding:"10px 12px",color:C.tx,textAlign:"right"}}>{fc(r.offline_rev)}</td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}><span style={{color:C.sh}}>{fc(r.shopify_rev)}</span></td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}>{(()=>{
                    const c2=r.online_share<=5?C.dn:r.online_share<=15?C.w:C.ac;
                    return <div style={{display:"flex",alignItems:"center",gap:6,justifyContent:"flex-end"}}>
                      <div style={{width:50,height:6,background:C.bdr,borderRadius:3,overflow:"hidden"}}><div style={{width:`${Math.min(r.online_share,100)}%`,height:"100%",background:c2,borderRadius:3}}/></div>
                      <span style={{color:c2,fontFamily:"'JetBrains Mono',monospace",fontSize:13,fontWeight:600,minWidth:40}}>{r.online_share}%</span>
                    </div>;
                  })()}</td>
                </tr>)}</tbody>
              </table>
            </div>
          </div>;
        })()}
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,marginBottom:20}}>
          <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Category Coverage</h3>
          <ResponsiveContainer width="100%" height={360}>
            <BarChart data={catChart} margin={{bottom:60}}>
              <XAxis dataKey="name" tick={{fill:C.txD,fontSize:11,angle:-35,textAnchor:"end"}} height={80}/>
              <YAxis domain={[0,100]} tick={{fill:C.txD,fontSize:11}} tickFormatter={v=>v+"%"}/>
              <Tooltip contentStyle={ttS}/><Bar dataKey="coverage" radius={[6,6,0,0]} barSize={30}>{catChart.map((c,i)=><Cell key={i} fill={c.coverage>=80?C.ac:c.coverage>=50?C.w:C.dn}/>)}</Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24}}>
          <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Category Detail Table</h3>
          <ST dSort={{key:"total",dir:"desc"}} columns={[{key:"category",label:"Category"},{key:"total",label:"Total SKUs",align:"right"},
            {key:"listed",label:"Listed",align:"right",render:v=><span style={{color:C.ac}}>{v}</span>},
            {key:"not_listed",label:"Not Listed",align:"right",render:(_,r)=><span style={{color:r.total-r.listed>0?C.dn:C.txD}}>{r.total-r.listed}</span>},
            {key:"coverage",label:"Coverage",align:"right",render:v=><CBar pct={v}/>},
            {key:"offline_rev",label:"Offline Rev.",align:"right",render:v=>fc(v)},
            {key:"shopify_rev",label:"Shopify Rev.",align:"right",render:v=><span style={{color:C.sh}}>{fc(v)}</span>},
          ]} data={categories}/>
        </div>
      </div>}

      {tab==="branches"&&<div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))",gap:16,marginBottom:24}}>
          {branches.map(b=><div key={b.branch} style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:20,position:"relative",overflow:"hidden"}}>
            <div style={{position:"absolute",top:0,left:0,right:0,height:3,background:`linear-gradient(90deg,${b.coverage>=80?C.ac:b.coverage>=50?C.w:C.dn},transparent)`}}/>
            <h4 style={{margin:"0 0 14px 0",fontSize:16,fontWeight:700}}>{b.branch}</h4>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:14}}>
              <div><div style={{color:C.txD,fontSize:11,textTransform:"uppercase"}}>SKUs Sold</div><div style={{fontSize:20,fontWeight:700,fontFamily:"'JetBrains Mono',monospace"}}>{b.total_skus_sold.toLocaleString()}</div></div>
              <div><div style={{color:C.txD,fontSize:11,textTransform:"uppercase"}}>Revenue</div><div style={{fontSize:20,fontWeight:700,fontFamily:"'JetBrains Mono',monospace"}}>{fmt(b.total_revenue)}</div></div>
              <div><div style={{color:C.txD,fontSize:11,textTransform:"uppercase"}}>On Shopify</div><div style={{fontSize:18,fontWeight:600,color:C.ac}}>{b.listed_on_shopify.toLocaleString()}</div></div>
              <div><div style={{color:C.txD,fontSize:11,textTransform:"uppercase"}}>Missing</div><div style={{fontSize:18,fontWeight:600,color:C.dn}}>{b.not_listed.toLocaleString()}</div></div>
            </div><CBar pct={b.coverage} h={8}/>
          </div>)}
        </div>
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24}}>
          <h3 style={{margin:"0 0 16px 0",fontSize:15,fontWeight:600}}>Listed vs Missing by Branch</h3>
          <ResponsiveContainer width="100%" height={320}>
            <BarChart data={brChart}><XAxis dataKey="name" tick={{fill:C.txD,fontSize:12}}/><YAxis tick={{fill:C.txD,fontSize:11}}/><Tooltip contentStyle={ttS}/>
              <Bar dataKey="listed" name="Listed on Shopify" fill={C.ac} radius={[4,4,0,0]} barSize={28} stackId="a"/>
              <Bar dataKey="not_listed" name="Not on Shopify" fill={C.dn} radius={[4,4,0,0]} barSize={28} stackId="a"/>
              <Legend formatter={v=><span style={{color:C.tx,fontSize:13}}>{v}</span>}/>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>}

      {tab==="opportunities"&&<div>
        <div style={{background:`linear-gradient(135deg,${C.wD},${C.dnD})`,border:`1px solid ${C.bdr}`,borderRadius:16,padding:20,marginBottom:20}}>
          <h3 style={{margin:"0 0 6px 0",fontSize:16,fontWeight:700,color:C.w}}>Revenue Opportunity</h3>
          <p style={{margin:0,color:C.txD,fontSize:14,lineHeight:1.5}}>SKUs that sell well offline but are <strong style={{color:C.dn}}>not listed on Shopify</strong>. Listing them could capture online demand.</p>
        </div>
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24,marginBottom:20}}>
          <h3 style={{margin:"0 0 4px 0",fontSize:15,fontWeight:600}}>Top Vendor Opportunities</h3>
          <p style={{margin:"0 0 16px 0",color:C.txD,fontSize:13}}>Vendors with highest unlisted offline revenue</p>
          <ST dSort={{key:"missed_rev",dir:"desc"}} columns={[{key:"vendor",label:"Vendor"},{key:"total",label:"Total SKUs",align:"right"},
            {key:"not_listed",label:"Not Listed",align:"right",render:v=><span style={{color:C.dn}}>{v}</span>},
            {key:"coverage",label:"Coverage",align:"right",render:v=><CBar pct={v}/>},
            {key:"missed_rev",label:"Unlisted Offline Rev.",align:"right",render:v=><span style={{color:C.w,fontWeight:600}}>{fc(v)}</span>},
          ]} data={vendorOpps}/>
        </div>
        <div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:16,padding:24}}>
          <h3 style={{margin:"0 0 4px 0",fontSize:15,fontWeight:600}}>Top SKU Opportunities</h3>
          <p style={{margin:"0 0 16px 0",color:C.txD,fontSize:13}}>Individual SKUs with highest offline revenue not on Shopify</p>
          <ST dSort={{key:"offline_revenue",dir:"desc"}} columns={[{key:"sku",label:"SKU"},
            {key:"product",label:"Product",render:v=><span style={{maxWidth:250,display:"inline-block",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{v}</span>},
            {key:"vendor",label:"Vendor"},{key:"category",label:"Category"},
            {key:"offline_revenue",label:"Offline Rev.",align:"right",render:v=><span style={{color:C.w,fontWeight:600}}>{fc(v)}</span>},
            {key:"offline_qty",label:"Units Sold",align:"right"},
            {key:"total_margin",label:"Margin",align:"right",render:v=><span style={{color:v>0?C.ac:C.dn}}>{fc(v)}</span>},
          ]} data={opportunities}/>
        </div>
      </div>}

    </div>
  </div>;
}

/* ═══════════ APP ROOT ═══════════ */
export default function App(){
  const [data,setData]=useState(null);
  const [activeLabel,setActiveLabel]=useState("");
  const [rawData,setRawData]=useState(null);
  const handleReady=(d,lbl,raw)=>{setData(d);setActiveLabel(lbl||"");setRawData(raw||null);};
  if(!data) return <UploadScreen onReady={handleReady}/>;
  return <Dash data={data} label={activeLabel} rawData={rawData} onReset={()=>{setData(null);setActiveLabel("");setRawData(null);}}/>;
}