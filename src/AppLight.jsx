import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

// ─── DATA & LOGIC ─────────────────────────────────────────────────────────────
const DEFAULT_RULES = [
  { id:"r1",  category:"IGNORAR",                  moneda:"ARS", sign:"positive", keywords:["saldo inicial"], banco:"santander" },
  { id:"r2",  category:"Ingresos en Dólares",       moneda:"USD", sign:"positive", keywords:["deel payroll payment","comext.orden de pago"] },
  { id:"r3",  category:"Ingresos Bancarizados",     moneda:"ARS", sign:"positive", keywords:["venta de titulo","venta de títulos","venta de valores","bono","interes capitalizado","interés capitalizado","cambio usdc ars"] },
  { id:"r4",  category:"Salidas en Dólares",        moneda:"USD", sign:"negative", keywords:["comp. titulo","compra de titulo","compra de valores","debito comisiones varias","cambio usdc"] },
  { id:"r5",  category:"Movimientos entre cuentas", moneda:"ARS", sign:"both",     keywords:["canetti","rocío belen","rocio belen","transferencia a cuenta propia","ctas propias","cuenta propia"] },
  { id:"r6",  category:"Devoluciones",              moneda:"ARS", sign:"positive", keywords:["transferencia recibida","credito","crédito","reintegro","promocion","promoción"] },
  { id:"r7",  category:"Servicios",                 moneda:"ARS", sign:"negative", keywords:["edea","camuzzi","municipal","spotify","mubi","pago de servicios","afip","arca","claro","personal","movistar"] },
  { id:"r8",  category:"Tarjetas",                  moneda:"ARS", sign:"negative", keywords:["pago tarjeta"] },
  { id:"r9",  category:"Gastos de cuentas",         moneda:"ARS", sign:"negative", keywords:["iva","impuesto de sellos","impuesto ley","comision servicio de cuenta","descubierto","comision y derechos","custodia"] },
  { id:"r10", category:"Deportes",                  moneda:"ARS", sign:"negative", keywords:["27317340651","centro andino mar del plata","33714581479"] },
  { id:"r11", category:"Nadia",                     moneda:"ARS", sign:"negative", keywords:["casas particu","70123651","transferencia a terceros no 27386"] },
  { id:"r12", category:"Contador Guido",            moneda:"ARS", sign:"negative", keywords:["0170090940000045494653","20362170185"] },
  { id:"r13", category:"Transporte",                moneda:"ARS", sign:"negative", keywords:["cabify","ypf","axion","shell"] },
  { id:"r14", category:"Alimentos e insumos",       moneda:"ARS", sign:"negative", keywords:["mardelcabo","mar del cabo","granvia","splinter sa","a limpiar","alimpiar"] },
  { id:"r15", category:"Salidas y delivery",        moneda:"ARS", sign:"negative", keywords:["cinemacenter","restaurante","brasa","villa alumine","pedidosya","pedidos ya","manolo"," sao "] },
  { id:"r16", category:"Ahorro",                    moneda:"ARS", sign:"negative", keywords:["ripio","cdears","compra bursatil"] },
];
const DEFAULT_CATEGORIES = ["Ingresos en Dólares","Ingresos Bancarizados","Salidas en Dólares","Movimientos entre cuentas","Devoluciones","Servicios","Tarjetas","Gastos de cuentas","Deportes","Nadia","Contador Guido","Transporte","Alimentos e insumos","Salidas y delivery","Ahorro","Gastos Varios","Ingresos desconocidos","Salidas en dólares desconocidas","Ingresos en dólares desconocidos","IGNORAR"];

function classify(desc, monto, banco, moneda, rules) {
  const d=(desc||"").toLowerCase(),b=(banco||"").toLowerCase(),m=(moneda||"ARS").toUpperCase();
  const sign=monto>0?"positive":"negative";
  for (const rule of rules) {
    if (rule.moneda!==m&&rule.moneda!=="BOTH") continue;
    if (rule.sign!=="both"&&rule.sign!==sign) continue;
    if (rule.banco&&!b.includes(rule.banco.toLowerCase())) continue;
    for (const kw of rule.keywords) if (d.includes(kw.toLowerCase())) return rule.category;
  }
  if (m==="ARS") return sign==="positive"?"Ingresos desconocidos":"Gastos Varios";
  return sign==="positive"?"Ingresos en dólares desconocidos":"Salidas en dólares desconocidas";
}
async function toBase64(f){return new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result.split(",")[1]);r.onerror=rej;r.readAsDataURL(f);});}

// ─── THEME ────────────────────────────────────────────────────────────────────
const C={
  bg:"#F4F4EF", white:"#FFFFFF",
  lime:"#CCFF57", limeHover:"#BBEE44",
  mint:"#C2EDE4", mintDark:"#8EDDD0",
  yellow:"#F0FF88", sage:"#DFF0D0",
  black:"#0F0F0F", gray800:"#2A2A2A", gray600:"#5A5A5A",
  gray400:"#9A9A9A", gray200:"#D8D8D0", gray100:"#EFEFEA",
  border:"#E0E0D8",
  red:"#E03030", green:"#1A9E5C",
};

const CAT_COLORS={
  "Ingresos en Dólares":C.lime,"Ingresos Bancarizados":C.mint,"Devoluciones":"#AAFFD0",
  "Salidas en Dólares":"#FFCCCC","Gastos de cuentas":"#FFE0DC","Tarjetas":"#FFCCEE",
  "Servicios":C.yellow,"Transporte":"#FFE8AA","Alimentos e insumos":"#CCF0FF",
  "Salidas y delivery":"#E8CCFF","Ahorro":C.mint,"Deportes":"#CCFFEE",
  "Nadia":"#FFE4CC","Contador Guido":"#EEFFCC","Movimientos entre cuentas":C.gray100,
  "Gastos Varios":C.gray100,"IGNORAR":C.gray100,
};
const catClr=c=>CAT_COLORS[c]||C.gray100;

// ─── SVG ICONS ────────────────────────────────────────────────────────────────
const IcoUpload=()=><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>;
const IcoTable=()=><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="9" x2="9" y2="21"/></svg>;
const IcoChart=()=><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>;
const IcoGear=()=><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 00.33 1.82l.06.06a2 2 0 010 2.83 2 2 0 01-2.83 0l-.06-.06a1.65 1.65 0 00-1.82-.33 1.65 1.65 0 00-1 1.51V21a2 2 0 01-4 0v-.09A1.65 1.65 0 009 19.4a1.65 1.65 0 00-1.82.33l-.06.06a2 2 0 01-2.83-2.83l.06-.06A1.65 1.65 0 004.68 15a1.65 1.65 0 00-1.51-1H3a2 2 0 010-4h.09A1.65 1.65 0 004.6 9a1.65 1.65 0 00-.33-1.82l-.06-.06a2 2 0 012.83-2.83l.06.06A1.65 1.65 0 009 4.68a1.65 1.65 0 001-1.51V3a2 2 0 014 0v.09a1.65 1.65 0 001 1.51 1.65 1.65 0 001.82-.33l.06-.06a2 2 0 012.83 2.83l-.06.06A1.65 1.65 0 0019.4 9a1.65 1.65 0 001.51 1H21a2 2 0 010 4h-.09a1.65 1.65 0 00-1.51 1z"/></svg>;
const IcoSearch=()=><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>;

const NAV=[
  {id:"upload", Ico:IcoUpload, label:"Cargar"},
  {id:"table",  Ico:IcoTable,  label:"Transacciones"},
  {id:"summary",Ico:IcoChart,  label:"Resumen"},
  {id:"rules",  Ico:IcoGear,   label:"Reglas"},
];

// ─── APP ─────────────────────────────────────────────────────────────────────
export default function AppLight() {
  const [tab,setTab]=useState("upload");
  const [transactions,setTransactions]=useState([]);
  const [rules,setRules]=useState(DEFAULT_RULES);
  const [categories,setCategories]=useState(DEFAULT_CATEGORIES);
  const [search,setSearch]=useState("");
  const [filterCat,setFilterCat]=useState("All");
  const [filterMoneda,setFilterMoneda]=useState("All");
  const [editingId,setEditingId]=useState(null);
  const [toast,setToast]=useState(null);

  const notify=(msg,type="success")=>{setToast({msg,type});setTimeout(()=>setToast(null),2800);};
  const reclassify=(txs,r)=>txs.map(t=>({...t,category:classify(t.descripcion,t.monto,t.banco,t.moneda,r)}));
  const addTransactions=newTxs=>{
    const cl=reclassify(newTxs,rules);
    setTransactions(prev=>{const ex=new Set(prev.map(t=>t.id));return[...prev,...cl.filter(t=>!ex.has(t.id))];});
  };
  const removeByTxIds=ids=>{const s=new Set(ids);setTransactions(p=>p.filter(t=>!s.has(t.id)));};
  const updateCategory=(id,cat)=>setTransactions(p=>p.map(t=>t.id===id?{...t,category:cat,manualOverride:true}:t));
  const deleteTransaction=id=>setTransactions(p=>p.filter(t=>t.id!==id));
  const deleteManyTransactions=ids=>{const s=new Set(ids);setTransactions(p=>p.filter(t=>!s.has(t.id)));};
  const changeCategoryMany=(ids,cat)=>{const s=new Set(ids);setTransactions(p=>p.map(t=>s.has(t.id)?{...t,category:cat,manualOverride:true}:t));};

  const visible=transactions.filter(t=>t.category!=="IGNORAR");
  const filtered=visible.filter(t=>{
    if(filterCat!=="All"&&t.category!==filterCat)return false;
    if(filterMoneda!=="All"&&t.moneda!==filterMoneda)return false;
    if(search&&!t.descripcion.toLowerCase().includes(search.toLowerCase()))return false;
    return true;
  });
  const ars=visible.filter(t=>t.moneda==="ARS"),usd=visible.filter(t=>t.moneda==="USD");
  const sumARS=ars.reduce((a,t)=>a+t.monto,0),sumUSD=usd.reduce((a,t)=>a+t.monto,0);
  const catSummary={};
  visible.forEach(t=>{
    if(!catSummary[t.category])catSummary[t.category]={ars:0,usd:0,count:0};
    if(t.moneda==="ARS")catSummary[t.category].ars+=t.monto;else catSummary[t.category].usd+=t.monto;
    catSummary[t.category].count++;
  });

  const downloadCSV=()=>{
    const rows=[["Fecha","Descripción","Moneda","Monto","Banco","Categoría"],...filtered.map(t=>[t.fecha,t.descripcion,t.moneda,t.monto,t.banco,t.category])];
    const csv=rows.map(r=>r.map(c=>`"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([csv],{type:"text/csv"}));a.download="gastos.csv";a.click();
    notify("CSV exportado ✓");
  };

  const title=NAV.find(n=>n.id===tab)?.label||"";

  return(
    <div style={{display:"flex",height:"100vh",fontFamily:"'Helvetica Neue',Arial,sans-serif",background:C.bg,color:C.black,overflow:"hidden"}}>

      {/* ── SIDEBAR ── */}
      <aside style={{width:68,background:C.white,borderRight:`1px solid ${C.border}`,display:"flex",flexDirection:"column",alignItems:"center",padding:"20px 0",flexShrink:0}}>
        {/* Logomark */}
        <div style={{width:38,height:38,background:C.black,borderRadius:12,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:36,flexShrink:0}}>
          <span style={{color:C.lime,fontWeight:900,fontSize:18,letterSpacing:"-0.05em"}}>f</span>
        </div>
        {/* Icons */}
        <div style={{display:"flex",flexDirection:"column",gap:6,flex:1}}>
          {NAV.map(({id,Ico,label})=>{
            const active=tab===id;
            return(
              <button key={id} onClick={()=>setTab(id)} title={label} style={{
                width:46,height:46,borderRadius:14,border:"none",cursor:"pointer",
                display:"flex",alignItems:"center",justifyContent:"center",
                background:active?C.black:"transparent",
                color:active?C.lime:C.gray400,
                transition:"all 0.15s",position:"relative",
              }}>
                <Ico/>
                {id==="table"&&visible.length>0&&(
                  <span style={{position:"absolute",top:8,right:8,width:6,height:6,borderRadius:"50%",background:C.lime,border:`1.5px solid ${active?C.black:C.white}`}}/>
                )}
              </button>
            );
          })}
        </div>
      </aside>

      {/* ── MAIN ── */}
      <div style={{flex:1,display:"flex",flexDirection:"column",overflow:"hidden",minWidth:0}}>

        {/* Header */}
        <header style={{background:C.white,borderBottom:`1px solid ${C.border}`,padding:"18px 36px",display:"flex",alignItems:"center",justifyContent:"space-between",flexShrink:0}}>
          <div>
            <div style={{fontSize:10,fontWeight:700,letterSpacing:"0.12em",textTransform:"uppercase",color:C.gray400,marginBottom:3}}>fintrack · agosto 2025</div>
            <h1 style={{fontSize:30,fontWeight:900,letterSpacing:"-0.04em",lineHeight:1}}>{title}</h1>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:20}}>
            {visible.length>0&&(
              <div style={{display:"flex",gap:24}}>
                <div style={{textAlign:"right"}}>
                  <div style={{fontSize:10,color:C.gray400,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:2}}>ARS</div>
                  <div style={{fontSize:16,fontWeight:800,letterSpacing:"-0.03em",color:sumARS>=0?C.green:C.red}}>{sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"})}</div>
                </div>
                <div style={{textAlign:"right"}}>
                  <div style={{fontSize:10,color:C.gray400,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:2}}>USD</div>
                  <div style={{fontSize:16,fontWeight:800,letterSpacing:"-0.03em",color:sumUSD>=0?C.green:C.red}}>{sumUSD>=0?"+":""}{sumUSD.toFixed(2)}</div>
                </div>
              </div>
            )}
            {tab==="table"&&filtered.length>0&&(
              <button onClick={downloadCSV} style={{background:C.black,color:C.lime,border:"none",borderRadius:12,padding:"10px 22px",fontWeight:800,fontSize:12,cursor:"pointer",letterSpacing:"0.02em"}}>↓ Exportar CSV</button>
            )}
          </div>
        </header>

        {/* Content */}
        <main style={{flex:1,overflow:"auto",padding:"30px 36px"}}>
          {tab==="upload"&&<UploadTab onAdd={addTransactions} onRemoveSource={removeByTxIds} notify={notify}/>}
          {tab==="table"&&<TableTab filtered={filtered} categories={categories} search={search} setSearch={setSearch} filterCat={filterCat} setFilterCat={setFilterCat} filterMoneda={filterMoneda} setFilterMoneda={setFilterMoneda} catSummary={catSummary} editingId={editingId} setEditingId={setEditingId} onCategoryChange={updateCategory} onDelete={deleteTransaction} onDeleteMany={deleteManyTransactions} onCategoryChangeMany={changeCategoryMany}/>}
          {tab==="summary"&&<SummaryTab catSummary={catSummary} sumARS={sumARS} sumUSD={sumUSD} arsCount={ars.length} usdCount={usd.length}/>}
          {tab==="rules"&&<RulesTab rules={rules} setRules={setRules} categories={categories} setCategories={setCategories} notify={notify} onReclassify={()=>{setTransactions(p=>reclassify(p,rules));notify("Reclasificado ✓");}}/>}
        </main>
      </div>

      {/* Toast */}
      {toast&&(
        <div style={{position:"fixed",bottom:28,right:28,zIndex:999,background:toast.type==="error"?C.red:C.black,color:toast.type==="error"?"#fff":C.lime,padding:"12px 22px",borderRadius:14,fontSize:13,fontWeight:800,boxShadow:"0 8px 40px rgba(0,0,0,0.18)",animation:"fadeUp 0.2s ease"}}>
          {toast.msg}
        </div>
      )}

      <style>{`
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:4px;height:4px;}
        ::-webkit-scrollbar-track{background:transparent;}
        ::-webkit-scrollbar-thumb{background:${C.gray200};border-radius:4px;}
        @keyframes fadeUp{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
        @keyframes spin{to{transform:rotate(360deg)}}
        input,select{font-family:inherit;}
        input::placeholder{color:${C.gray400};}
      `}</style>
    </div>
  );
}

// ─── UPLOAD TAB ───────────────────────────────────────────────────────────────
function UploadTab({onAdd,onRemoveSource,notify}){
  const sources=[
    {id:"galicia-ars",label:"Galicia — Pesos",  format:"xlsx / csv",          accept:".xlsx,.csv",banco:"Galicia",  multi:false,accent:C.mint},
    {id:"galicia-usd",label:"Galicia — Dólares",format:"xlsx / csv",          accept:".xlsx,.csv",banco:"Galicia",  multi:false,accent:C.lime},
    {id:"santander",  label:"Santander",         format:"JPG / PNG · múltiples",accept:"image/*",  banco:"Santander",multi:true, accent:C.yellow},
    {id:"dolarapp",   label:"DolarApp",           format:"PDF",                accept:".pdf",      banco:"DolarApp", multi:false,accent:C.sage},
  ];
  const[sourceFiles,setSourceFiles]=useState({});

  const updateFile=(sid,fid,patch)=>setSourceFiles(prev=>({...prev,[sid]:(prev[sid]||[]).map(f=>f.id===fid?{...f,...patch}:f)}));

  const processFile=async(file,sourceId,banco)=>{
    const fileId=`${sourceId}-${file.name}-${Date.now()}`;
    setSourceFiles(prev=>({...prev,[sourceId]:[...(prev[sourceId]||[]),{id:fileId,name:file.name,status:"processing",count:0,txIds:[]}]}));
    try{
      let rows=[];
      if(sourceId.startsWith("galicia")){
        const data=await file.arrayBuffer();
        if(file.name.endsWith(".csv")){
          const text=await file.text();
          rows=text.trim().split("\n").map((line,i)=>{
            const p=line.split("|").map(s=>s.trim());
            if(p.length<4)return null;
            const monto=parseFloat(p[3].replace(/\./g,"").replace(",","."));
            return{id:`${banco}-${sourceId}-${i}-${Date.now()}`,fecha:p[0],descripcion:p[1],moneda:p[2],monto,banco};
          }).filter(r=>r&&!isNaN(r.monto));
        }else{
          const wb=XLSX.read(data,{type:"array"});
          const ws=wb.Sheets[wb.SheetNames[0]];
          rows=XLSX.utils.sheet_to_json(ws,{header:1}).map((r,i)=>{
            if(!r||r.length<4)return null;
            const monto=parseFloat(String(r[3]||"").replace(/\./g,"").replace(",","."));
            return{id:`${banco}-${i}-${Date.now()}`,fecha:String(r[0]),descripcion:String(r[1]),moneda:String(r[2]),monto,banco};
          }).filter(r=>r&&!isNaN(r.monto));
        }
      }else if(sourceId==="dolarapp"){
        const b64=await toBase64(file);
        const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:1000,messages:[{role:"user",content:[{type:"document",source:{type:"base64",media_type:"application/pdf",data:b64}},{type:"text",text:"Extract all transactions. Return ONLY a JSON array. Each item: fecha (DD/MM/YYYY), descripcion, moneda (USD or ARS), monto (number, negative for sales/withdrawals). No markdown."}]}]})});
        const result=await res.json();
        const parsed=JSON.parse((result.content?.map(c=>c.text||"").join("")||"[]").replace(/```json|```/g,"").trim());
        rows=parsed.map((r,i)=>({...r,id:`DolarApp-${i}-${Date.now()}`,banco:"DolarApp"}));
      }else if(sourceId==="santander"){
        const b64=await toBase64(file);
        const mt=file.type||"image/jpeg";
        const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:2000,messages:[{role:"user",content:[{type:"image",source:{type:"base64",media_type:mt,data:b64}},{type:"text",text:"Extract all transactions from this bank statement image. Return ONLY a JSON array. Each item: fecha (DD/MM/YYYY), descripcion (combine movement name + detail), moneda (ARS), monto (number, negative for debits). No markdown."}]}]})});
        const result=await res.json();
        const parsed=JSON.parse((result.content?.map(c=>c.text||"").join("")||"[]").replace(/```json|```/g,"").trim());
        rows=parsed.map((r,i)=>({...r,id:`Santander-${i}-${Date.now()}`,banco:"Santander"}));
      }
      const txIds=rows.map(r=>r.id);
      onAdd(rows);
      updateFile(sourceId,fileId,{status:"done",count:rows.length,txIds});
    }catch(e){
      updateFile(sourceId,fileId,{status:"error",error:e.message});
      notify(`Error: ${e.message}`,"error");
    }
  };

  const handleFiles=(files,sid,banco)=>Array.from(files).forEach(f=>processFile(f,sid,banco));
  const handleDelete=(sid,fid,txIds)=>{
    onRemoveSource(txIds);
    setSourceFiles(prev=>({...prev,[sid]:(prev[sid]||[]).filter(f=>f.id!==fid)}));
  };

  return(
    <div>
      <p style={{fontSize:13,color:C.gray400,marginBottom:24,fontWeight:500}}>Arrastrá o seleccioná los archivos de cada fuente. Santander acepta múltiples imágenes.</p>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(268px,1fr))",gap:14}}>
        {sources.map(src=>(
          <SourceCard key={src.id} source={src} files={sourceFiles[src.id]||[]}
            onFiles={files=>handleFiles(files,src.id,src.banco)}
            onDeleteFile={(fid,txIds)=>handleDelete(src.id,fid,txIds)}/>
        ))}
      </div>
    </div>
  );
}

function SourceCard({source,files,onFiles,onDeleteFile}){
  const[dragging,setDragging]=useState(false);
  const ref=useRef();
  const hasFiles=files.length>0;
  const isProcessing=files.some(f=>f.status==="processing");
  const totalTx=files.filter(f=>f.status==="done").reduce((a,f)=>a+f.count,0);

  return(
    <div style={{background:C.white,borderRadius:20,border:`1.5px solid ${dragging?C.black:C.border}`,overflow:"hidden",transition:"border-color 0.2s,box-shadow 0.2s",boxShadow:dragging?"0 0 0 3px rgba(0,0,0,0.07)":"0 1px 3px rgba(0,0,0,0.04)"}}>
      {/* Accent header */}
      <div style={{background:source.accent,padding:"16px 18px 14px"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
          <div>
            <div style={{fontWeight:900,fontSize:14,letterSpacing:"-0.025em",color:C.black}}>{source.label}</div>
            <div style={{fontSize:11,color:C.gray800,opacity:0.7,marginTop:2,fontWeight:500}}>{source.format}</div>
          </div>
          {totalTx>0&&<span style={{background:C.black,color:C.white,fontSize:10,fontWeight:800,borderRadius:99,padding:"3px 10px",letterSpacing:"0.02em"}}>{totalTx} mov.</span>}
        </div>
      </div>
      {/* Drop zone */}
      <div style={{padding:"12px 14px",borderBottom:hasFiles?`1px solid ${C.border}`:"none"}}>
        <div
          onDragOver={e=>{e.preventDefault();setDragging(true);}}
          onDragLeave={()=>setDragging(false)}
          onDrop={e=>{e.preventDefault();setDragging(false);if(e.dataTransfer.files.length)onFiles(e.dataTransfer.files);}}
          onClick={()=>ref.current.click()}
          style={{border:`1.5px dashed ${dragging?C.black:C.gray200}`,borderRadius:12,padding:"13px",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:7,background:dragging?"rgba(0,0,0,0.015)":"transparent",transition:"all 0.15s",color:dragging?C.black:C.gray400,fontSize:12,fontWeight:600}}
        >
          <IcoUpload/>
          {dragging?"Soltá acá":isProcessing?"Procesando…":"Arrastrá o hacé click"}
        </div>
        <input ref={ref} type="file" accept={source.accept} multiple={source.multi} style={{display:"none"}} onChange={e=>{if(e.target.files.length)onFiles(e.target.files);e.target.value="";}}/>
      </div>
      {/* File list */}
      {hasFiles&&(
        <div style={{padding:"10px 14px",display:"grid",gap:5}}>
          {files.map(f=>(
            <div key={f.id} style={{display:"flex",alignItems:"center",gap:8,padding:"7px 10px",borderRadius:10,background:C.gray100}}>
              <span style={{fontSize:12,color:f.status==="done"?C.green:f.status==="error"?C.red:C.gray400,display:"inline-block",animation:f.status==="processing"?"spin 1s linear infinite":"none",flexShrink:0}}>
                {f.status==="done"?"✓":f.status==="error"?"✗":"⟳"}
              </span>
              <span style={{flex:1,fontSize:11,color:C.gray600,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:500}} title={f.name}>{f.name}</span>
              <span style={{fontSize:10,color:f.status==="done"?C.green:f.status==="error"?C.red:C.gray400,flexShrink:0,fontWeight:700}}>
                {f.status==="done"?`${f.count} mov.`:f.status==="error"?"error":"…"}
              </span>
              {f.status!=="processing"&&(
                <button onClick={()=>onDeleteFile(f.id,f.txIds||[])} style={{background:"transparent",border:"none",color:C.gray200,cursor:"pointer",fontSize:15,padding:"0 2px",lineHeight:1,flexShrink:0,transition:"color 0.1s"}} onMouseOver={e=>e.target.style.color=C.red} onMouseOut={e=>e.target.style.color=C.gray200}>×</button>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── TABLE TAB ────────────────────────────────────────────────────────────────
function TableTab({filtered,categories,search,setSearch,filterCat,setFilterCat,filterMoneda,setFilterMoneda,catSummary,editingId,setEditingId,onCategoryChange,onDelete,onDeleteMany,onCategoryChangeMany}){
  const[selected,setSelected]=useState(new Set());
  const[hoveredId,setHoveredId]=useState(null);
  const[bulkCatOpen,setBulkCatOpen]=useState(false);
  const[bulkCat,setBulkCat]=useState("");

  const allIds=filtered.map(t=>t.id);
  const allSelected=allIds.length>0&&allIds.every(id=>selected.has(id));
  const someSelected=selected.size>0;
  const toggleOne=id=>setSelected(prev=>{const n=new Set(prev);n.has(id)?n.delete(id):n.add(id);return n;});
  const toggleAll=()=>setSelected(allSelected?new Set():new Set(allIds));
  const clearSel=()=>setSelected(new Set());
  const handleBulkDelete=()=>{onDeleteMany([...selected]);clearSel();};
  const handleBulkCat=()=>{if(!bulkCat)return;onCategoryChangeMany([...selected],bulkCat);setBulkCatOpen(false);setBulkCat("");clearSel();};

  const sBase={border:`1px solid ${C.border}`,borderRadius:10,padding:"8px 12px",fontSize:13,background:C.white,color:C.black};

  return(
    <div style={{display:"flex",flexDirection:"column",gap:14}}>
      {/* Filters row */}
      <div style={{display:"flex",gap:10,flexWrap:"wrap",alignItems:"center"}}>
        <div style={{position:"relative",flex:1,minWidth:180,maxWidth:300}}>
          <span style={{position:"absolute",left:11,top:"50%",transform:"translateY(-50%)",color:C.gray400,pointerEvents:"none"}}><IcoSearch/></span>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar…" style={{...sBase,paddingLeft:32,width:"100%"}}/>
        </div>
        <select value={filterMoneda} onChange={e=>setFilterMoneda(e.target.value)} style={{...sBase,cursor:"pointer"}}>
          <option>All</option><option>ARS</option><option>USD</option>
        </select>
        <select value={filterCat} onChange={e=>setFilterCat(e.target.value)} style={{...sBase,cursor:"pointer",maxWidth:220}}>
          <option value="All">Todas las categorías</option>
          {Object.keys(catSummary).sort().map(c=><option key={c}>{c}</option>)}
        </select>
      </div>

      {/* Bulk bar */}
      {someSelected&&(
        <div style={{display:"flex",alignItems:"center",gap:10,background:C.black,borderRadius:14,padding:"10px 18px",animation:"fadeUp 0.15s ease",flexWrap:"wrap"}}>
          <span style={{fontSize:12,fontWeight:800,color:C.lime,letterSpacing:"-0.01em"}}>{selected.size} selec.</span>
          <div style={{width:1,height:14,background:"#333"}}/>
          {bulkCatOpen?(
            <div style={{display:"flex",gap:6,alignItems:"center"}}>
              <select value={bulkCat} onChange={e=>setBulkCat(e.target.value)} autoFocus style={{background:"#1a1a1a",border:"1px solid #444",borderRadius:8,color:"#eee",padding:"4px 8px",fontSize:12}}>
                <option value="">— categoría —</option>
                {categories.map(c=><option key={c}>{c}</option>)}
              </select>
              <button onClick={handleBulkCat} disabled={!bulkCat} style={{background:C.lime,color:C.black,border:"none",borderRadius:8,padding:"5px 12px",fontSize:11,fontWeight:800,cursor:"pointer"}}>Aplicar</button>
              <button onClick={()=>{setBulkCatOpen(false);setBulkCat("");}} style={{background:"#2a2a2a",border:"none",color:"#888",borderRadius:8,padding:"5px 10px",fontSize:11,cursor:"pointer"}}>✕</button>
            </div>
          ):(
            <button onClick={()=>setBulkCatOpen(true)} style={{background:"#1a1a1a",border:"none",color:"#bbb",borderRadius:8,padding:"5px 12px",fontSize:11,cursor:"pointer",fontWeight:600}}>🏷 Cambiar categoría</button>
          )}
          <button onClick={handleBulkDelete} style={{background:"rgba(220,48,48,0.15)",border:"1px solid rgba(220,48,48,0.3)",color:"#ff7070",borderRadius:8,padding:"5px 12px",fontSize:11,cursor:"pointer",fontWeight:600}}>🗑 Eliminar</button>
          <button onClick={clearSel} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#555",cursor:"pointer",fontSize:13}}>✕</button>
        </div>
      )}

      {filtered.length===0?(
        <div style={{display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",background:C.white,borderRadius:20,border:`1px solid ${C.border}`,padding:"60px 20px",gap:12}}>
          <span style={{fontSize:44}}>📭</span>
          <span style={{fontWeight:800,fontSize:15}}>Sin transacciones</span>
          <span style={{fontSize:13,color:C.gray400}}>Cargá archivos en la pestaña Cargar.</span>
        </div>
      ):(
        <div style={{background:C.white,borderRadius:20,border:`1px solid ${C.border}`,overflow:"hidden"}}>
          <div style={{overflowX:"auto"}}>
            <div style={{overflowY:"auto",maxHeight:"calc(100vh - 340px)"}}>
              <table style={{width:"100%",minWidth:840,borderCollapse:"collapse",fontSize:12}}>
                <thead>
                  <tr style={{background:C.white,borderBottom:`2px solid ${C.border}`,position:"sticky",top:0,zIndex:2}}>
                    <th style={{padding:"10px 16px",width:36}}>
                      <input type="checkbox" checked={allSelected} ref={el=>{if(el)el.indeterminate=someSelected&&!allSelected;}} onChange={toggleAll} style={{cursor:"pointer",accentColor:C.black}}/>
                    </th>
                    {["Fecha","Descripción","Banco","Moneda","Monto","Categoría",""].map(h=>(
                      <th key={h} style={{padding:"10px 14px",textAlign:"left",color:C.gray400,fontWeight:700,fontSize:10,letterSpacing:"0.08em",textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((t,i)=>{
                    const isSel=selected.has(t.id),isHov=hoveredId===t.id;
                    return(
                      <tr key={t.id} onMouseEnter={()=>setHoveredId(t.id)} onMouseLeave={()=>setHoveredId(null)}
                        style={{borderBottom:`1px solid ${C.border}`,background:isSel?`${C.lime}30`:isHov?C.gray100:"transparent",transition:"background 0.1s"}}>
                        <td style={{padding:"9px 16px"}}><input type="checkbox" checked={isSel} onChange={()=>toggleOne(t.id)} style={{cursor:"pointer",accentColor:C.black}}/></td>
                        <td style={{padding:"9px 14px",color:C.gray400,whiteSpace:"nowrap"}}>{t.fecha}</td>
                        <td style={{padding:"9px 14px",maxWidth:320,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:500,color:C.black}}>
                          {t.descripcion}
                          {t.manualOverride&&<span style={{marginLeft:5,fontSize:9,color:C.gray200}}>✎</span>}
                        </td>
                        <td style={{padding:"9px 14px",color:C.gray400}}>{t.banco}</td>
                        <td style={{padding:"9px 14px"}}>
                          <span style={{background:t.moneda==="USD"?`${C.lime}55`:C.mint,color:C.black,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:800}}>{t.moneda}</span>
                        </td>
                        <td style={{padding:"9px 14px",fontWeight:800,fontSize:13,color:t.monto>=0?C.green:C.red,whiteSpace:"nowrap"}}>
                          {t.monto>=0?"+":""}{t.monto.toLocaleString("es-AR",{minimumFractionDigits:2,maximumFractionDigits:2})}
                        </td>
                        <td style={{padding:"9px 14px"}}>
                          {editingId===t.id?(
                            <select value={t.category} onChange={e=>onCategoryChange(t.id,e.target.value)} onBlur={()=>setEditingId(null)} autoFocus
                              style={{border:`1.5px solid ${C.black}`,borderRadius:8,padding:"3px 8px",fontSize:11,background:C.white,color:C.black}}>
                              {categories.map(c=><option key={c}>{c}</option>)}
                            </select>
                          ):(
                            <span onClick={()=>setEditingId(t.id)} style={{background:catClr(t.category),color:C.black,borderRadius:8,padding:"3px 10px",fontSize:10,fontWeight:800,cursor:"pointer",whiteSpace:"nowrap",display:"inline-block",letterSpacing:"-0.01em"}}>
                              {t.category}
                            </span>
                          )}
                        </td>
                        <td style={{padding:"9px 10px",whiteSpace:"nowrap"}}>
                          <div style={{display:"flex",gap:4,opacity:isHov||isSel?1:0,transition:"opacity 0.15s"}}>
                            <button onClick={()=>setEditingId(t.id)} style={{background:C.gray100,border:"none",color:C.gray600,borderRadius:8,padding:"4px 8px",fontSize:10,cursor:"pointer",fontWeight:600}}>🏷</button>
                            <button onClick={()=>onDelete(t.id)} style={{background:`${C.red}12`,border:`1px solid ${C.red}30`,color:C.red,borderRadius:8,padding:"4px 8px",fontSize:10,cursor:"pointer",fontWeight:600}}>🗑</button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── SUMMARY TAB ──────────────────────────────────────────────────────────────
function SummaryTab({catSummary,sumARS,sumUSD,arsCount,usdCount}){
  const cats=Object.entries(catSummary).sort((a,b)=>Math.abs(b[1].ars)-Math.abs(a[1].ars));
  const maxAbs=Math.max(...cats.map(([,d])=>Math.abs(d.ars)||0),1);

  return(
    <div style={{display:"grid",gap:20}}>
      {/* Stat cards - lime/mint/yellow/sage like the reference */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:14}}>
        {[
          {label:"Balance ARS",value:sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"}),sub:sumARS>=0?"↑ positivo":"↓ negativo",bg:C.lime},
          {label:"Balance USD",value:`$${Math.abs(sumUSD).toFixed(2)}`,sub:sumUSD>=0?"↑ positivo":"↓ negativo",bg:C.mint},
          {label:"Mov. ARS",value:arsCount,sub:"transacciones",bg:C.yellow},
          {label:"Mov. USD",value:usdCount,sub:"transacciones",bg:C.sage},
        ].map(s=>(
          <div key={s.label} style={{background:s.bg,borderRadius:20,padding:"20px 20px"}}>
            <div style={{fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",color:C.gray800,marginBottom:10,opacity:0.7}}>{s.label}</div>
            <div style={{fontSize:28,fontWeight:900,letterSpacing:"-0.04em",lineHeight:1,marginBottom:6,color:C.black}}>{s.value}</div>
            <div style={{fontSize:11,fontWeight:600,color:C.gray800,opacity:0.6}}>{s.sub}</div>
          </div>
        ))}
      </div>

      {/* Category list */}
      <div style={{background:C.white,borderRadius:20,border:`1px solid ${C.border}`,overflow:"hidden"}}>
        <div style={{padding:"18px 22px",borderBottom:`1px solid ${C.border}`,display:"flex",alignItems:"center",justifyContent:"space-between"}}>
          <h3 style={{fontWeight:900,fontSize:14,letterSpacing:"-0.02em"}}>Desglose por categoría</h3>
          <span style={{fontSize:11,color:C.gray400,fontWeight:500}}>{cats.length} categorías</span>
        </div>
        <div style={{padding:"14px 22px",display:"grid",gap:12}}>
          {cats.map(([cat,data])=>{
            const pct=Math.abs(data.ars)/maxAbs*100;
            return(
              <div key={cat} style={{display:"grid",gridTemplateColumns:"1fr auto",gap:16,alignItems:"center"}}>
                <div>
                  <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
                    <span style={{background:catClr(cat),borderRadius:6,padding:"2px 10px",fontSize:11,fontWeight:800,color:C.black,letterSpacing:"-0.01em"}}>{cat}</span>
                    <span style={{fontSize:10,color:C.gray400,fontWeight:500}}>{data.count} mov.</span>
                  </div>
                  <div style={{height:4,background:C.gray100,borderRadius:99}}>
                    <div style={{height:4,width:`${pct}%`,background:C.black,borderRadius:99,transition:"width 0.4s ease"}}/>
                  </div>
                </div>
                <div style={{textAlign:"right",minWidth:130}}>
                  {data.ars!==0&&<div style={{fontSize:13,fontWeight:800,color:data.ars>=0?C.green:C.red,letterSpacing:"-0.02em"}}>{data.ars.toLocaleString("es-AR",{style:"currency",currency:"ARS"})}</div>}
                  {data.usd!==0&&<div style={{fontSize:11,color:data.usd>=0?C.green:C.red,fontWeight:600}}>{data.usd>=0?"+":""}{data.usd.toFixed(2)} USD</div>}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─── RULES TAB ────────────────────────────────────────────────────────────────
function RulesTab({rules,setRules,categories,setCategories,notify,onReclassify}){
  const[newCat,setNewCat]=useState("");
  const[newRule,setNewRule]=useState({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});

  const addCategory=()=>{if(!newCat.trim())return;setCategories(p=>[...p,newCat.trim()]);setNewCat("");notify(`"${newCat}" agregada`);};
  const addRule=()=>{
    const kws=newRule.keywords.split(",").map(k=>k.trim().toLowerCase()).filter(Boolean);
    if(!kws.length){notify("Agregá al menos una keyword","error");return;}
    setRules(p=>[{id:`r-${Date.now()}`,...newRule,keywords:kws},...p]);
    setNewRule({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});
    notify("Regla agregada");
  };

  const IS={border:`1px solid ${C.border}`,borderRadius:10,padding:"8px 12px",fontSize:13,background:C.white,color:C.black,width:"100%",fontFamily:"inherit"};

  return(
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:28}}>
      <div>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
          <h3 style={{fontWeight:900,fontSize:15,letterSpacing:"-0.02em"}}>Reglas</h3>
          <button onClick={onReclassify} style={{background:C.lime,color:C.black,border:"none",borderRadius:10,padding:"7px 16px",fontWeight:800,fontSize:11,cursor:"pointer",letterSpacing:"0.02em"}}>↻ Reclasificar</button>
        </div>
        <div style={{background:C.white,borderRadius:16,border:`1px solid ${C.border}`,padding:18,marginBottom:14}}>
          <div style={{fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",color:C.gray400,marginBottom:12}}>Nueva regla</div>
          <div style={{display:"grid",gap:8}}>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8}}>
              <select value={newRule.moneda} onChange={e=>setNewRule(p=>({...p,moneda:e.target.value}))} style={IS}><option>ARS</option><option>USD</option><option>BOTH</option></select>
              <select value={newRule.sign} onChange={e=>setNewRule(p=>({...p,sign:e.target.value}))} style={IS}><option value="negative">negativo</option><option value="positive">positivo</option><option value="both">ambos</option></select>
              <input value={newRule.banco} onChange={e=>setNewRule(p=>({...p,banco:e.target.value}))} placeholder="Banco (opc.)" style={IS}/>
            </div>
            <select value={newRule.category} onChange={e=>setNewRule(p=>({...p,category:e.target.value}))} style={IS}>{categories.map(c=><option key={c}>{c}</option>)}</select>
            <input value={newRule.keywords} onChange={e=>setNewRule(p=>({...p,keywords:e.target.value}))} placeholder="keywords, separadas, por, coma" style={IS}/>
            <button onClick={addRule} style={{background:C.black,color:C.lime,border:"none",borderRadius:10,padding:"10px",fontWeight:800,fontSize:13,cursor:"pointer",letterSpacing:"-0.01em"}}>+ Agregar regla</button>
          </div>
        </div>
        <div style={{display:"grid",gap:6,maxHeight:420,overflowY:"auto"}}>
          {rules.map(r=>(
            <div key={r.id} style={{background:C.white,borderRadius:12,border:`1px solid ${C.border}`,padding:"11px 14px",display:"flex",alignItems:"flex-start",gap:10}}>
              <div style={{flex:1}}>
                <div style={{display:"flex",gap:5,flexWrap:"wrap",marginBottom:5}}>
                  <span style={{background:catClr(r.category),borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:800,color:C.black}}>{r.category}</span>
                  <span style={{background:C.gray100,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:700,color:C.gray600}}>{r.moneda}</span>
                  <span style={{background:r.sign==="negative"?`${C.red}15`:r.sign==="positive"?`${C.green}15`:C.yellow,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:700,color:r.sign==="negative"?C.red:r.sign==="positive"?C.green:C.gray600}}>{r.sign}</span>
                  {r.banco&&<span style={{background:C.gray100,borderRadius:6,padding:"2px 8px",fontSize:10,color:C.gray400}}>{r.banco}</span>}
                </div>
                <div style={{fontSize:10,color:C.gray200,fontFamily:"monospace",lineHeight:1.4}}>{r.keywords.join(" · ")}</div>
              </div>
              <button onClick={()=>setRules(p=>p.filter(x=>x.id!==r.id))} style={{background:"transparent",border:"none",color:C.gray200,cursor:"pointer",fontSize:15,lineHeight:1,flexShrink:0,transition:"color 0.1s"}} onMouseOver={e=>e.target.style.color=C.red} onMouseOut={e=>e.target.style.color=C.gray200}>×</button>
            </div>
          ))}
        </div>
      </div>

      <div>
        <h3 style={{fontWeight:900,fontSize:15,letterSpacing:"-0.02em",marginBottom:16}}>Categorías</h3>
        <div style={{background:C.white,borderRadius:16,border:`1px solid ${C.border}`,padding:18,marginBottom:14}}>
          <div style={{display:"flex",gap:8}}>
            <input value={newCat} onChange={e=>setNewCat(e.target.value)} onKeyDown={e=>e.key==="Enter"&&addCategory()} placeholder="Nueva categoría…" style={IS}/>
            <button onClick={addCategory} style={{background:C.black,color:C.lime,border:"none",borderRadius:10,padding:"8px 18px",fontWeight:800,fontSize:14,cursor:"pointer",flexShrink:0}}>+</button>
          </div>
        </div>
        <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
          {categories.map(c=>(
            <div key={c} style={{display:"flex",alignItems:"center",gap:5,background:catClr(c),borderRadius:99,padding:"4px 4px 4px 12px",border:`1px solid rgba(0,0,0,0.06)`}}>
              <span style={{fontSize:11,fontWeight:800,color:C.black,letterSpacing:"-0.01em"}}>{c}</span>
              <button onClick={()=>{setCategories(p=>p.filter(x=>x!==c));setRules(p=>p.filter(r=>r.category!==c));}} style={{background:"rgba(0,0,0,0.1)",border:"none",color:C.black,cursor:"pointer",borderRadius:"50%",width:17,height:17,display:"flex",alignItems:"center",justifyContent:"center",fontSize:10,flexShrink:0}}>×</button>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
