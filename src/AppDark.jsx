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
const D = {
  bg:       "#13131A",
  surface:  "#1C1C27",
  surfaceHi:"#242433",
  surfaceHo:"#2A2A3D",
  border:   "#2E2E42",
  borderHi: "#3D3D58",
  purple:   "#7C4DFF",
  purpleHi: "#9965FF",
  purpleDim:"#7C4DFF22",
  teal:     "#00C9A7",
  tealDim:  "#00C9A720",
  tealCard: "#1EEFC9",
  gold:     "#FFB547",
  goldDim:  "#FFB54720",
  blue:     "#4D9FFF",
  blueDim:  "#4D9FFF20",
  red:      "#FF5C6A",
  redDim:   "#FF5C6A20",
  green:    "#00C9A7",
  text:     "#EEEEF5",
  textMid:  "#A0A0C0",
  textDim:  "#5A5A7A",
  white:    "#FFFFFF",
};

const CAT_COLORS = {
  "Ingresos en Dólares":   D.teal,
  "Ingresos Bancarizados": "#4DD9C0",
  "Devoluciones":          "#6BFFCC",
  "Salidas en Dólares":    D.red,
  "Gastos de cuentas":     "#FF8FA0",
  "Tarjetas":              "#FF6EC7",
  "Servicios":             D.gold,
  "Transporte":            "#FFD080",
  "Alimentos e insumos":   D.blue,
  "Salidas y delivery":    "#B47DFF",
  "Ahorro":                D.purple,
  "Deportes":              "#4DFFDD",
  "Nadia":                 "#FF9F6B",
  "Contador Guido":        "#AEFF6B",
  "Movimientos entre cuentas": D.textDim,
  "Gastos Varios":         D.textDim,
  "IGNORAR":               "#333350",
};
const catClr = c => CAT_COLORS[c] || D.textDim;

// ─── HOOKS ────────────────────────────────────────────────────────────────────
function useIsMobile() {
  const [mobile, setMobile] = useState(window.innerWidth < 768);
  useEffect(() => {
    const h = () => setMobile(window.innerWidth < 768);
    window.addEventListener("resize", h);
    return () => window.removeEventListener("resize", h);
  }, []);
  return mobile;
}

// ─── SVG ICONS ────────────────────────────────────────────────────────────────
const IcoUpload  = ({size=20}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>;
const IcoTable   = ({size=20}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="9" x2="9" y2="21"/></svg>;
const IcoChart   = ({size=20}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>;
const IcoGear    = ({size=20}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 00.33 1.82l.06.06a2 2 0 010 2.83 2 2 0 01-2.83 0l-.06-.06a1.65 1.65 0 00-1.82-.33 1.65 1.65 0 00-1 1.51V21a2 2 0 01-4 0v-.09A1.65 1.65 0 009 19.4a1.65 1.65 0 00-1.82.33l-.06.06a2 2 0 01-2.83-2.83l.06-.06A1.65 1.65 0 004.68 15a1.65 1.65 0 00-1.51-1H3a2 2 0 010-4h.09A1.65 1.65 0 004.6 9a1.65 1.65 0 00-.33-1.82l-.06-.06a2 2 0 012.83-2.83l.06.06A1.65 1.65 0 009 4.68a1.65 1.65 0 001-1.51V3a2 2 0 014 0v.09a1.65 1.65 0 001 1.51 1.65 1.65 0 001.82-.33l.06-.06a2 2 0 012.83 2.83l-.06.06A1.65 1.65 0 0019.4 9a1.65 1.65 0 001.51 1H21a2 2 0 010 4h-.09a1.65 1.65 0 00-1.51 1z"/></svg>;
const IcoSearch  = ({size=14}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>;
const IcoDownload= ({size=16}) => <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>;

const NAV = [
  {id:"upload",  Ico:IcoUpload,  label:"Cargar"},
  {id:"table",   Ico:IcoTable,   label:"Transacciones"},
  {id:"summary", Ico:IcoChart,   label:"Resumen"},
  {id:"rules",   Ico:IcoGear,    label:"Reglas"},
];

// ─── APP ─────────────────────────────────────────────────────────────────────
export default function AppDark() {
  const [tab, setTab]           = useState("upload");
  const [transactions, setTx]   = useState([]);
  const [rules, setRules]       = useState(DEFAULT_RULES);
  const [categories, setCats]   = useState(DEFAULT_CATEGORIES);
  const [search, setSearch]     = useState("");
  const [filterCat, setFCat]    = useState("All");
  const [filterMoneda, setFMon] = useState("All");
  const [editingId, setEditId]  = useState(null);
  const [toast, setToast]       = useState(null);
  const isMobile = useIsMobile();

  const notify = (msg, type="success") => { setToast({msg,type}); setTimeout(()=>setToast(null),2800); };
  const reclassify = (txs, r) => txs.map(t=>({...t, category:classify(t.descripcion,t.monto,t.banco,t.moneda,r)}));
  const addTx = newTxs => {
    const cl = reclassify(newTxs, rules);
    setTx(prev => { const ex=new Set(prev.map(t=>t.id)); return [...prev, ...cl.filter(t=>!ex.has(t.id))]; });
  };
  const removeByIds   = ids  => { const s=new Set(ids); setTx(p=>p.filter(t=>!s.has(t.id))); };
  const updateCat     = (id,cat) => setTx(p=>p.map(t=>t.id===id?{...t,category:cat,manualOverride:true}:t));
  const deleteTx      = id   => setTx(p=>p.filter(t=>t.id!==id));
  const deleteMany    = ids  => { const s=new Set(ids); setTx(p=>p.filter(t=>!s.has(t.id))); };
  const changeCatMany = (ids,cat) => { const s=new Set(ids); setTx(p=>p.map(t=>s.has(t.id)?{...t,category:cat,manualOverride:true}:t)); };

  const visible  = transactions.filter(t=>t.category!=="IGNORAR");
  const filtered = visible.filter(t => {
    if (filterCat!=="All" && t.category!==filterCat) return false;
    if (filterMoneda!=="All" && t.moneda!==filterMoneda) return false;
    if (search && !t.descripcion.toLowerCase().includes(search.toLowerCase())) return false;
    return true;
  });
  const ars = visible.filter(t=>t.moneda==="ARS"), usd = visible.filter(t=>t.moneda==="USD");
  const sumARS = ars.reduce((a,t)=>a+t.monto,0), sumUSD = usd.reduce((a,t)=>a+t.monto,0);
  const catSummary = {};
  visible.forEach(t => {
    if (!catSummary[t.category]) catSummary[t.category]={ars:0,usd:0,count:0};
    t.moneda==="ARS" ? catSummary[t.category].ars+=t.monto : catSummary[t.category].usd+=t.monto;
    catSummary[t.category].count++;
  });

  const downloadCSV = () => {
    const rows=[["Fecha","Descripción","Moneda","Monto","Banco","Categoría"],...filtered.map(t=>[t.fecha,t.descripcion,t.moneda,t.monto,t.banco,t.category])];
    const csv=rows.map(r=>r.map(c=>`"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([csv],{type:"text/csv"}));a.download="gastos.csv";a.click();
    notify("CSV exportado ✓");
  };

  const curNav = NAV.find(n=>n.id===tab);

  // ── LAYOUT ──
  const sidebarW = 72;

  return (
    <div style={{display:"flex", flexDirection: isMobile?"column":"row", height:"100vh", background:D.bg, color:D.text, fontFamily:"'Inter','Segoe UI',sans-serif", overflow:"hidden"}}>

      {/* ── SIDEBAR (desktop) / BOTTOM NAV (mobile) ── */}
      {!isMobile ? (
        <aside style={{width:sidebarW, background:D.surface, borderRight:`1px solid ${D.border}`, display:"flex", flexDirection:"column", alignItems:"center", padding:"22px 0", flexShrink:0, zIndex:10}}>
          {/* Logo */}
          <div style={{width:40,height:40,borderRadius:14,background:`linear-gradient(135deg,${D.purple},${D.purpleHi})`,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:32,flexShrink:0,boxShadow:`0 4px 16px ${D.purpleDim}`}}>
            <span style={{color:"#fff",fontWeight:900,fontSize:18,letterSpacing:"-0.05em"}}>f</span>
          </div>
          {NAV.map(({id,Ico,label}) => {
            const active = tab===id;
            return (
              <button key={id} onClick={()=>setTab(id)} title={label} style={{
                width:48,height:48,borderRadius:14,border:"none",cursor:"pointer",
                display:"flex",alignItems:"center",justifyContent:"center",
                background: active ? D.purpleDim : "transparent",
                color: active ? D.purple : D.textDim,
                transition:"all 0.2s", marginBottom:4, position:"relative",
              }}>
                <Ico/>
                {id==="table" && visible.length>0 && (
                  <span style={{position:"absolute",top:8,right:8,width:7,height:7,borderRadius:"50%",background:D.teal,boxShadow:`0 0 6px ${D.teal}`}}/>
                )}
              </button>
            );
          })}
        </aside>
      ) : (
        <nav style={{order:2,background:D.surface,borderTop:`1px solid ${D.border}`,display:"flex",justifyContent:"space-around",padding:"10px 0 14px",flexShrink:0,zIndex:10}}>
          {NAV.map(({id,Ico,label}) => {
            const active = tab===id;
            return (
              <button key={id} onClick={()=>setTab(id)} style={{
                display:"flex",flexDirection:"column",alignItems:"center",gap:4,
                border:"none",background:"transparent",cursor:"pointer",padding:"4px 12px",
                color: active ? D.purple : D.textDim, transition:"color 0.15s",
              }}>
                <Ico size={22}/>
                <span style={{fontSize:9,fontWeight:active?700:400,letterSpacing:"0.04em"}}>{label}</span>
              </button>
            );
          })}
        </nav>
      )}

      {/* ── MAIN ── */}
      <div style={{flex:1,display:"flex",flexDirection:"column",overflow:"hidden",minWidth:0, order: isMobile?1:0}}>

        {/* Header */}
        <header style={{
          background: D.surface,
          borderBottom:`1px solid ${D.border}`,
          padding: isMobile ? "16px 18px" : "18px 32px",
          display:"flex", alignItems:"center", justifyContent:"space-between", flexShrink:0,
        }}>
          <div>
            {!isMobile && <div style={{fontSize:10,fontWeight:600,letterSpacing:"0.12em",textTransform:"uppercase",color:D.textDim,marginBottom:2}}>agosto 2025</div>}
            <h1 style={{fontSize: isMobile?20:26, fontWeight:800, letterSpacing:"-0.03em", color:D.text}}>{curNav?.label}</h1>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:16}}>
            {!isMobile && visible.length>0 && (
              <div style={{display:"flex",gap:20}}>
                {[{label:"ARS",val:sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"}),pos:sumARS>=0},
                  {label:"USD",val:`$${sumUSD.toFixed(2)}`,pos:sumUSD>=0}].map(s=>(
                  <div key={s.label} style={{textAlign:"right"}}>
                    <div style={{fontSize:9,color:D.textDim,letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:2}}>{s.label}</div>
                    <div style={{fontSize:15,fontWeight:800,color:s.pos?D.teal:D.red,letterSpacing:"-0.02em"}}>{s.val}</div>
                  </div>
                ))}
              </div>
            )}
            {tab==="table" && filtered.length>0 && (
              <button onClick={downloadCSV} style={{background:`linear-gradient(135deg,${D.purple},${D.purpleHi})`,color:"#fff",border:"none",borderRadius:12,padding: isMobile?"8px 14px":"10px 20px",fontWeight:700,fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:6,boxShadow:`0 4px 16px ${D.purpleDim}`}}>
                <IcoDownload/>{!isMobile&&"Exportar CSV"}
              </button>
            )}
          </div>
        </header>

        {/* Content */}
        <main style={{flex:1, overflow:"auto", padding: isMobile?"16px":"28px 32px"}}>
          {tab==="upload"  && <UploadTab onAdd={addTx} onRemoveSource={removeByIds} notify={notify} isMobile={isMobile}/>}
          {tab==="table"   && <TableTab filtered={filtered} categories={categories} search={search} setSearch={setSearch} filterCat={filterCat} setFilterCat={setFCat} filterMoneda={filterMoneda} setFilterMoneda={setFMon} catSummary={catSummary} editingId={editingId} setEditingId={setEditId} onCategoryChange={updateCat} onDelete={deleteTx} onDeleteMany={deleteMany} onCategoryChangeMany={changeCatMany} isMobile={isMobile}/>}
          {tab==="summary" && <SummaryTab catSummary={catSummary} sumARS={sumARS} sumUSD={sumUSD} arsCount={ars.length} usdCount={usd.length} isMobile={isMobile}/>}
          {tab==="rules"   && <RulesTab rules={rules} setRules={setRules} categories={categories} setCategories={setCats} notify={notify} isMobile={isMobile} onReclassify={()=>{setTx(p=>reclassify(p,rules));notify("Reclasificado ✓");}}/>}
        </main>
      </div>

      {/* Toast */}
      {toast && (
        <div style={{position:"fixed",bottom:isMobile?80:28,right:16,zIndex:999,background:toast.type==="error"?D.red:D.purple,color:"#fff",padding:"12px 20px",borderRadius:14,fontSize:13,fontWeight:700,boxShadow:`0 8px 32px ${toast.type==="error"?D.redDim:D.purpleDim}`,animation:"fadeUp 0.2s ease"}}>
          {toast.msg}
        </div>
      )}

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:4px;height:4px;}
        ::-webkit-scrollbar-track{background:transparent;}
        ::-webkit-scrollbar-thumb{background:${D.border};border-radius:4px;}
        @keyframes fadeUp{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
        @keyframes spin{to{transform:rotate(360deg)}}
        @keyframes glow{0%,100%{box-shadow:0 0 8px ${D.purple}44}50%{box-shadow:0 0 20px ${D.purple}88}}
        input,select{font-family:inherit;outline:none;}
        input::placeholder{color:${D.textDim};}
        select option{background:${D.surfaceHi};color:${D.text};}
      `}</style>
    </div>
  );
}

// ─── UPLOAD TAB ───────────────────────────────────────────────────────────────
function UploadTab({onAdd, onRemoveSource, notify, isMobile}) {
  const sources = [
    {id:"galicia-ars", label:"Galicia — Pesos",   format:"xlsx / csv",    accept:".xlsx,.csv", banco:"Galicia",   multi:false, gradient:`linear-gradient(135deg,${D.teal},#00A896)`},
    {id:"galicia-usd", label:"Galicia — Dólares", format:"xlsx / csv",    accept:".xlsx,.csv", banco:"Galicia",   multi:false, gradient:`linear-gradient(135deg,${D.gold},#E8A030)`},
    {id:"santander",   label:"Santander",          format:"JPG / PNG · múltiples", accept:"image/*", banco:"Santander", multi:true, gradient:`linear-gradient(135deg,${D.purple},${D.purpleHi})`},
    {id:"dolarapp",    label:"DolarApp",            format:"PDF",           accept:".pdf",       banco:"DolarApp",  multi:false, gradient:`linear-gradient(135deg,${D.blue},#3A8FFF)`},
  ];
  const [sourceFiles, setSF] = useState({});

  const updateFile = (sid,fid,patch) => setSF(prev=>({...prev,[sid]:(prev[sid]||[]).map(f=>f.id===fid?{...f,...patch}:f)}));

  const processFile = async (file, sourceId, banco) => {
    const fileId = `${sourceId}-${file.name}-${Date.now()}`;
    setSF(prev=>({...prev,[sourceId]:[...(prev[sourceId]||[]),{id:fileId,name:file.name,status:"processing",count:0,txIds:[]}]}));
    try {
      let rows=[];
      if (sourceId.startsWith("galicia")) {
        const data=await file.arrayBuffer();
        if (file.name.endsWith(".csv")) {
          const text=await file.text();
          rows=text.trim().split("\n").map((line,i)=>{
            const p=line.split("|").map(s=>s.trim());
            if(p.length<4)return null;
            const monto=parseFloat(p[3].replace(/\./g,"").replace(",","."));
            return{id:`${banco}-${sourceId}-${i}-${Date.now()}`,fecha:p[0],descripcion:p[1],moneda:p[2],monto,banco};
          }).filter(r=>r&&!isNaN(r.monto));
        } else {
          const wb=XLSX.read(data,{type:"array"});
          const ws=wb.Sheets[wb.SheetNames[0]];
          rows=XLSX.utils.sheet_to_json(ws,{header:1}).map((r,i)=>{
            if(!r||r.length<4)return null;
            const monto=parseFloat(String(r[3]||"").replace(/\./g,"").replace(",","."));
            return{id:`${banco}-${i}-${Date.now()}`,fecha:String(r[0]),descripcion:String(r[1]),moneda:String(r[2]),monto,banco};
          }).filter(r=>r&&!isNaN(r.monto));
        }
      } else if (sourceId==="dolarapp") {
        const b64=await toBase64(file);
        const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:1000,messages:[{role:"user",content:[{type:"document",source:{type:"base64",media_type:"application/pdf",data:b64}},{type:"text",text:"Extract all transactions. Return ONLY a JSON array. Each item: fecha (DD/MM/YYYY), descripcion, moneda (USD or ARS), monto (number, negative for sales/withdrawals). No markdown."}]}]})});
        const result=await res.json();
        const parsed=JSON.parse((result.content?.map(c=>c.text||"").join("")||"[]").replace(/```json|```/g,"").trim());
        rows=parsed.map((r,i)=>({...r,id:`DolarApp-${i}-${Date.now()}`,banco:"DolarApp"}));
      } else if (sourceId==="santander") {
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
    } catch(e) {
      updateFile(sourceId,fileId,{status:"error",error:e.message});
      notify(`Error: ${e.message}`,"error");
    }
  };

  const handleFiles = (files,sid,banco) => Array.from(files).forEach(f=>processFile(f,sid,banco));
  const handleDelete = (sid,fid,txIds) => {
    onRemoveSource(txIds);
    setSF(prev=>({...prev,[sid]:(prev[sid]||[]).filter(f=>f.id!==fid)}));
  };

  return (
    <div>
      <p style={{fontSize:13,color:D.textMid,marginBottom:24}}>Arrastrá o seleccioná archivos de cada fuente. Santander acepta múltiples imágenes.</p>
      <div style={{display:"grid",gridTemplateColumns: isMobile?"1fr":"repeat(auto-fill,minmax(260px,1fr))",gap:14}}>
        {sources.map(src=>(
          <SourceCard key={src.id} source={src} files={sourceFiles[src.id]||[]}
            onFiles={files=>handleFiles(files,src.id,src.banco)}
            onDeleteFile={(fid,txIds)=>handleDelete(src.id,fid,txIds)}/>
        ))}
      </div>
    </div>
  );
}

function SourceCard({source,files,onFiles,onDeleteFile}) {
  const [dragging,setDragging] = useState(false);
  const ref = useRef();
  const hasFiles = files.length>0;
  const isProcessing = files.some(f=>f.status==="processing");
  const totalTx = files.filter(f=>f.status==="done").reduce((a,f)=>a+f.count,0);

  return (
    <div style={{background:D.surface,borderRadius:20,border:`1.5px solid ${dragging?D.purple:D.border}`,overflow:"hidden",transition:"border-color 0.2s,box-shadow 0.2s",boxShadow:dragging?`0 0 0 3px ${D.purpleDim}`:"none"}}>
      {/* Gradient header */}
      <div style={{background:source.gradient,padding:"18px 18px 16px",position:"relative"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
          <div>
            <div style={{fontWeight:800,fontSize:15,color:"#fff",letterSpacing:"-0.02em"}}>{source.label}</div>
            <div style={{fontSize:11,color:"rgba(255,255,255,0.7)",marginTop:2}}>{source.format}</div>
          </div>
          {totalTx>0 && <span style={{background:"rgba(255,255,255,0.2)",color:"#fff",fontSize:11,fontWeight:700,borderRadius:99,padding:"3px 10px",backdropFilter:"blur(8px)"}}>{totalTx} mov.</span>}
        </div>
      </div>

      {/* Drop zone */}
      <div style={{padding:"12px 14px",borderBottom:hasFiles?`1px solid ${D.border}`:"none"}}>
        <div
          onDragOver={e=>{e.preventDefault();setDragging(true);}}
          onDragLeave={()=>setDragging(false)}
          onDrop={e=>{e.preventDefault();setDragging(false);if(e.dataTransfer.files.length)onFiles(e.dataTransfer.files);}}
          onClick={()=>ref.current.click()}
          style={{border:`1.5px dashed ${dragging?D.purple:D.border}`,borderRadius:12,padding:"14px",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:8,background:dragging?D.purpleDim:"transparent",transition:"all 0.15s",color:dragging?D.purple:D.textDim,fontSize:12,fontWeight:500}}
        >
          <IcoUpload size={15}/>
          {dragging?"Soltá acá":isProcessing?"Procesando…":"Arrastrá o hacé click"}
        </div>
        <input ref={ref} type="file" accept={source.accept} multiple={source.multi} style={{display:"none"}} onChange={e=>{if(e.target.files.length)onFiles(e.target.files);e.target.value="";}}/>
      </div>

      {/* File list */}
      {hasFiles && (
        <div style={{padding:"10px 14px",display:"grid",gap:6}}>
          {files.map(f=>(
            <div key={f.id} style={{display:"flex",alignItems:"center",gap:8,padding:"8px 10px",borderRadius:10,background:D.surfaceHi}}>
              <span style={{fontSize:13,color:f.status==="done"?D.teal:f.status==="error"?D.red:D.purple,display:"inline-block",animation:f.status==="processing"?"spin 1s linear infinite":"none",flexShrink:0}}>
                {f.status==="done"?"✓":f.status==="error"?"✗":"⟳"}
              </span>
              <span style={{flex:1,fontSize:11,color:D.textMid,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}} title={f.name}>{f.name}</span>
              <span style={{fontSize:10,color:f.status==="done"?D.teal:f.status==="error"?D.red:D.textDim,flexShrink:0,fontWeight:700}}>
                {f.status==="done"?`${f.count} mov.`:f.status==="error"?"error":"…"}
              </span>
              {f.status!=="processing"&&(
                <button onClick={()=>onDeleteFile(f.id,f.txIds||[])} style={{background:"transparent",border:"none",color:D.textDim,cursor:"pointer",fontSize:15,padding:"0 2px",transition:"color 0.1s",flexShrink:0}} onMouseOver={e=>e.target.style.color=D.red} onMouseOut={e=>e.target.style.color=D.textDim}>×</button>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── TABLE TAB ────────────────────────────────────────────────────────────────
function TableTab({filtered,categories,search,setSearch,filterCat,setFilterCat,filterMoneda,setFilterMoneda,catSummary,editingId,setEditingId,onCategoryChange,onDelete,onDeleteMany,onCategoryChangeMany,isMobile}) {
  const [selected,setSel]   = useState(new Set());
  const [hoveredId,setHov]  = useState(null);
  const [bulkCatOpen,setBCO]= useState(false);
  const [bulkCat,setBC]     = useState("");

  const allIds = filtered.map(t=>t.id);
  const allSel = allIds.length>0 && allIds.every(id=>selected.has(id));
  const someSel = selected.size>0;
  const toggle  = id => setSel(p=>{const n=new Set(p);n.has(id)?n.delete(id):n.add(id);return n;});
  const togAll  = () => setSel(allSel?new Set():new Set(allIds));
  const clrSel  = () => setSel(new Set());
  const bulkDel = () => { onDeleteMany([...selected]); clrSel(); };
  const bulkCatApply = () => { if(!bulkCat)return; onCategoryChangeMany([...selected],bulkCat); setBCO(false); setBC(""); clrSel(); };

  const iStyle = {border:`1px solid ${D.border}`,borderRadius:10,padding:"8px 12px",fontSize:13,background:D.surfaceHi,color:D.text};

  return (
    <div style={{display:"flex",flexDirection:"column",gap:12}}>
      {/* Filters */}
      <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"center"}}>
        <div style={{position:"relative",flex:1,minWidth:160,maxWidth:280}}>
          <span style={{position:"absolute",left:11,top:"50%",transform:"translateY(-50%)",color:D.textDim,pointerEvents:"none"}}><IcoSearch/></span>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar…" style={{...iStyle,paddingLeft:32,width:"100%"}}/>
        </div>
        <select value={filterMoneda} onChange={e=>setFilterMoneda(e.target.value)} style={{...iStyle,cursor:"pointer"}}>
          <option>All</option><option>ARS</option><option>USD</option>
        </select>
        {!isMobile && (
          <select value={filterCat} onChange={e=>setFilterCat(e.target.value)} style={{...iStyle,cursor:"pointer",maxWidth:200}}>
            <option value="All">Todas</option>
            {Object.keys(catSummary).sort().map(c=><option key={c}>{c}</option>)}
          </select>
        )}
      </div>

      {/* Bulk bar */}
      {someSel && (
        <div style={{display:"flex",alignItems:"center",gap:10,background:D.surfaceHi,border:`1px solid ${D.purple}55`,borderRadius:14,padding:"10px 16px",animation:"fadeUp 0.15s ease",flexWrap:"wrap"}}>
          <span style={{fontSize:12,fontWeight:800,color:D.purple}}>{selected.size} selec.</span>
          <div style={{width:1,height:14,background:D.border}}/>
          {bulkCatOpen?(
            <div style={{display:"flex",gap:6,alignItems:"center"}}>
              <select value={bulkCat} onChange={e=>setBC(e.target.value)} autoFocus style={{...iStyle,fontSize:12}}>
                <option value="">— categoría —</option>
                {categories.map(c=><option key={c}>{c}</option>)}
              </select>
              <button onClick={bulkCatApply} disabled={!bulkCat} style={{background:D.purple,color:"#fff",border:"none",borderRadius:8,padding:"5px 12px",fontSize:11,fontWeight:700,cursor:"pointer"}}>Aplicar</button>
              <button onClick={()=>{setBCO(false);setBC("");}} style={{background:D.surfaceHi,border:"none",color:D.textDim,borderRadius:8,padding:"5px 10px",fontSize:11,cursor:"pointer"}}>✕</button>
            </div>
          ):(
            <button onClick={()=>setBCO(true)} style={{background:D.surfaceHi,border:`1px solid ${D.border}`,color:D.textMid,borderRadius:8,padding:"5px 12px",fontSize:11,cursor:"pointer",fontWeight:500}}>🏷 Categoría</button>
          )}
          <button onClick={bulkDel} style={{background:D.redDim,border:`1px solid ${D.red}44`,color:D.red,borderRadius:8,padding:"5px 12px",fontSize:11,cursor:"pointer",fontWeight:600}}>🗑 Eliminar</button>
          <button onClick={clrSel} style={{marginLeft:"auto",background:"transparent",border:"none",color:D.textDim,cursor:"pointer",fontSize:13}}>✕</button>
        </div>
      )}

      {filtered.length===0 ? (
        <div style={{display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",background:D.surface,borderRadius:20,border:`1px solid ${D.border}`,padding:"60px 20px",gap:12}}>
          <span style={{fontSize:44}}>📭</span>
          <span style={{fontWeight:800,fontSize:15,color:D.text}}>Sin transacciones</span>
          <span style={{fontSize:13,color:D.textDim}}>Cargá archivos en la pestaña Cargar.</span>
        </div>
      ) : isMobile ? (
        /* ── MOBILE CARD VIEW ── */
        <div style={{display:"grid",gap:10}}>
          {filtered.map(t => (
            <TxCard key={t.id} t={t} categories={categories} editingId={editingId} setEditingId={setEditingId} onCategoryChange={onCategoryChange} onDelete={onDelete} selected={selected.has(t.id)} onToggle={toggle}/>
          ))}
        </div>
      ) : (
        /* ── DESKTOP TABLE VIEW ── */
        <div style={{background:D.surface,borderRadius:20,border:`1px solid ${D.border}`,overflow:"hidden"}}>
          <div style={{overflowX:"auto"}}>
            <div style={{overflowY:"auto",maxHeight:"calc(100vh - 340px)"}}>
              <table style={{width:"100%",minWidth:840,borderCollapse:"collapse",fontSize:12}}>
                <thead>
                  <tr style={{background:D.surfaceHi,borderBottom:`1px solid ${D.border}`,position:"sticky",top:0,zIndex:2}}>
                    <th style={{padding:"10px 16px",width:36}}>
                      <input type="checkbox" checked={allSel} ref={el=>{if(el)el.indeterminate=someSel&&!allSel;}} onChange={togAll} style={{cursor:"pointer",accentColor:D.purple}}/>
                    </th>
                    {["Fecha","Descripción","Banco","Moneda","Monto","Categoría",""].map(h=>(
                      <th key={h} style={{padding:"10px 14px",textAlign:"left",color:D.textDim,fontWeight:600,fontSize:10,letterSpacing:"0.08em",textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((t,i)=>{
                    const isSel=selected.has(t.id),isHov=hoveredId===t.id;
                    return (
                      <tr key={t.id} onMouseEnter={()=>setHov(t.id)} onMouseLeave={()=>setHov(null)}
                        style={{borderBottom:`1px solid ${D.border}44`,background:isSel?D.purpleDim:isHov?D.surfaceHo:"transparent",transition:"background 0.1s"}}>
                        <td style={{padding:"9px 16px"}}><input type="checkbox" checked={isSel} onChange={()=>toggle(t.id)} style={{cursor:"pointer",accentColor:D.purple}}/></td>
                        <td style={{padding:"9px 14px",color:D.textDim,whiteSpace:"nowrap",fontSize:11}}>{t.fecha}</td>
                        <td style={{padding:"9px 14px",maxWidth:320,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",color:D.text,fontWeight:500}}>
                          {t.descripcion}
                          {t.manualOverride&&<span style={{marginLeft:5,fontSize:9,color:D.textDim}}>✎</span>}
                        </td>
                        <td style={{padding:"9px 14px",color:D.textDim,fontSize:11}}>{t.banco}</td>
                        <td style={{padding:"9px 14px"}}>
                          <span style={{background:t.moneda==="USD"?D.tealDim:D.purpleDim,color:t.moneda==="USD"?D.teal:D.purple,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:700}}>{t.moneda}</span>
                        </td>
                        <td style={{padding:"9px 14px",fontWeight:800,fontSize:13,color:t.monto>=0?D.green:D.red,whiteSpace:"nowrap"}}>
                          {t.monto>=0?"+":""}{t.monto.toLocaleString("es-AR",{minimumFractionDigits:2,maximumFractionDigits:2})}
                        </td>
                        <td style={{padding:"9px 14px"}}>
                          {editingId===t.id?(
                            <select value={t.category} onChange={e=>onCategoryChange(t.id,e.target.value)} onBlur={()=>setEditingId(null)} autoFocus
                              style={{border:`1px solid ${D.purple}`,borderRadius:8,padding:"3px 8px",fontSize:11,background:D.surfaceHi,color:D.text}}>
                              {categories.map(c=><option key={c}>{c}</option>)}
                            </select>
                          ):(
                            <span onClick={()=>setEditingId(t.id)} style={{background:`${catClr(t.category)}22`,color:catClr(t.category),borderRadius:8,padding:"3px 10px",fontSize:10,fontWeight:700,cursor:"pointer",whiteSpace:"nowrap",display:"inline-block",border:`1px solid ${catClr(t.category)}44`}}>
                              {t.category}
                            </span>
                          )}
                        </td>
                        <td style={{padding:"9px 10px",whiteSpace:"nowrap"}}>
                          <div style={{display:"flex",gap:4,opacity:isHov||isSel?1:0,transition:"opacity 0.15s"}}>
                            <button onClick={()=>setEditingId(t.id)} style={{background:D.surfaceHi,border:`1px solid ${D.border}`,color:D.textMid,borderRadius:8,padding:"4px 8px",fontSize:11,cursor:"pointer"}}>🏷</button>
                            <button onClick={()=>onDelete(t.id)} style={{background:D.redDim,border:`1px solid ${D.red}33`,color:D.red,borderRadius:8,padding:"4px 8px",fontSize:11,cursor:"pointer"}}>🗑</button>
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

/* Mobile Transaction Card */
function TxCard({t, categories, editingId, setEditingId, onCategoryChange, onDelete, selected, onToggle}) {
  const [open, setOpen] = useState(false);
  return (
    <div style={{background:D.surface,borderRadius:16,border:`1.5px solid ${selected?D.purple:D.border}`,padding:"14px 16px",transition:"border-color 0.15s",boxShadow:selected?`0 0 0 3px ${D.purpleDim}`:"none"}}>
      <div style={{display:"flex",alignItems:"flex-start",gap:10}}>
        <input type="checkbox" checked={selected} onChange={()=>onToggle(t.id)} style={{marginTop:2,accentColor:D.purple,flexShrink:0}}/>
        <div style={{flex:1,minWidth:0}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:8,marginBottom:6}}>
            <span style={{fontSize:13,fontWeight:600,color:D.text,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",flex:1}}>{t.descripcion}</span>
            <span style={{fontSize:15,fontWeight:800,color:t.monto>=0?D.green:D.red,flexShrink:0,whiteSpace:"nowrap"}}>
              {t.monto>=0?"+":""}{Math.abs(t.monto).toLocaleString("es-AR",{minimumFractionDigits:0,maximumFractionDigits:0})}
            </span>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
            <span style={{fontSize:10,color:D.textDim}}>{t.fecha}</span>
            <span style={{fontSize:10,color:D.textDim}}>·</span>
            <span style={{fontSize:10,color:D.textDim}}>{t.banco}</span>
            <span style={{background:t.moneda==="USD"?D.tealDim:D.purpleDim,color:t.moneda==="USD"?D.teal:D.purple,borderRadius:4,padding:"1px 6px",fontSize:9,fontWeight:700}}>{t.moneda}</span>
            {editingId===t.id ? (
              <select value={t.category} onChange={e=>onCategoryChange(t.id,e.target.value)} onBlur={()=>setEditingId(null)} autoFocus
                style={{border:`1px solid ${D.purple}`,borderRadius:6,padding:"1px 6px",fontSize:10,background:D.surfaceHi,color:D.text}}>
                {categories.map(c=><option key={c}>{c}</option>)}
              </select>
            ):(
              <span onClick={()=>setEditingId(t.id)} style={{background:`${catClr(t.category)}22`,color:catClr(t.category),borderRadius:6,padding:"1px 8px",fontSize:10,fontWeight:700,cursor:"pointer",border:`1px solid ${catClr(t.category)}33`}}>
                {t.category}
              </span>
            )}
          </div>
        </div>
        <button onClick={()=>onDelete(t.id)} style={{background:D.redDim,border:"none",color:D.red,borderRadius:8,padding:"5px 7px",fontSize:12,cursor:"pointer",flexShrink:0}}>🗑</button>
      </div>
    </div>
  );
}

// ─── SUMMARY TAB ──────────────────────────────────────────────────────────────
function SummaryTab({catSummary, sumARS, sumUSD, arsCount, usdCount, isMobile}) {
  const cats = Object.entries(catSummary).sort((a,b)=>Math.abs(b[1].ars)-Math.abs(a[1].ars));
  const maxAbs = Math.max(...cats.map(([,d])=>Math.abs(d.ars)||0), 1);

  return (
    <div style={{display:"grid",gap:16}}>
      {/* Balance cards — teal/purple gradient like reference */}
      <div style={{display:"grid",gridTemplateColumns: isMobile?"1fr 1fr":"repeat(4,1fr)",gap:12}}>
        {[
          {label:"Balance ARS", value:sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"}), sub:sumARS>=0?"↑ positivo":"↓ negativo", gradient:`linear-gradient(135deg,${D.teal},#00A896)`, positive:sumARS>=0},
          {label:"Balance USD", value:`$${Math.abs(sumUSD).toFixed(2)}`, sub:sumUSD>=0?"↑ positivo":"↓ negativo", gradient:`linear-gradient(135deg,${D.purple},${D.purpleHi})`, positive:sumUSD>=0},
          {label:"Mov. ARS",    value:arsCount, sub:"transacciones", gradient:`linear-gradient(135deg,${D.gold},#D49030)`},
          {label:"Mov. USD",    value:usdCount, sub:"transacciones", gradient:`linear-gradient(135deg,${D.blue},#3A8FFF)`},
        ].map(s=>(
          <div key={s.label} style={{background:s.gradient,borderRadius:18,padding:"18px 18px",position:"relative",overflow:"hidden"}}>
            <div style={{position:"absolute",top:-20,right:-20,width:80,height:80,borderRadius:"50%",background:"rgba(255,255,255,0.07)"}}/>
            <div style={{fontSize:10,fontWeight:600,letterSpacing:"0.1em",textTransform:"uppercase",color:"rgba(255,255,255,0.7)",marginBottom:8}}>{s.label}</div>
            <div style={{fontSize: isMobile?20:24,fontWeight:900,letterSpacing:"-0.03em",color:"#fff",lineHeight:1,marginBottom:4}}>{s.value}</div>
            <div style={{fontSize:11,color:"rgba(255,255,255,0.6)",fontWeight:500}}>{s.sub}</div>
          </div>
        ))}
      </div>

      {/* Category breakdown */}
      <div style={{background:D.surface,borderRadius:20,border:`1px solid ${D.border}`,overflow:"hidden"}}>
        <div style={{padding:"16px 20px",borderBottom:`1px solid ${D.border}`,display:"flex",alignItems:"center",justifyContent:"space-between"}}>
          <h3 style={{fontWeight:800,fontSize:14,color:D.text}}>Desglose por categoría</h3>
          <span style={{fontSize:11,color:D.textDim}}>{cats.length} categorías</span>
        </div>
        <div style={{padding:"12px 20px",display:"grid",gap:12}}>
          {cats.map(([cat,data])=>{
            const pct=Math.abs(data.ars)/maxAbs*100;
            const clr=catClr(cat);
            return (
              <div key={cat} style={{display:"grid",gridTemplateColumns:"1fr auto",gap:12,alignItems:"center"}}>
                <div>
                  <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
                    <span style={{background:`${clr}22`,color:clr,border:`1px solid ${clr}44`,borderRadius:7,padding:"2px 10px",fontSize:11,fontWeight:700,whiteSpace:"nowrap"}}>{cat}</span>
                    <span style={{fontSize:10,color:D.textDim}}>{data.count} mov.</span>
                  </div>
                  <div style={{height:4,background:D.border,borderRadius:99}}>
                    <div style={{height:4,width:`${pct}%`,background:clr,borderRadius:99,transition:"width 0.4s ease",boxShadow:`0 0 6px ${clr}66`}}/>
                  </div>
                </div>
                <div style={{textAlign:"right",minWidth:120}}>
                  {data.ars!==0&&<div style={{fontSize:13,fontWeight:800,color:data.ars>=0?D.teal:D.red,letterSpacing:"-0.02em"}}>{data.ars.toLocaleString("es-AR",{style:"currency",currency:"ARS"})}</div>}
                  {data.usd!==0&&<div style={{fontSize:11,color:data.usd>=0?D.teal:D.red,fontWeight:600}}>{data.usd>=0?"+":""}{data.usd.toFixed(2)} USD</div>}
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
function RulesTab({rules, setRules, categories, setCategories, notify, onReclassify, isMobile}) {
  const [newCat,setNewCat] = useState("");
  const [newRule,setNewRule] = useState({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});

  const addCategory = () => { if(!newCat.trim())return; setCategories(p=>[...p,newCat.trim()]); setNewCat(""); notify(`"${newCat}" agregada`); };
  const addRule = () => {
    const kws=newRule.keywords.split(",").map(k=>k.trim().toLowerCase()).filter(Boolean);
    if(!kws.length){notify("Agregá al menos una keyword","error");return;}
    setRules(p=>[{id:`r-${Date.now()}`,...newRule,keywords:kws},...p]);
    setNewRule({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});
    notify("Regla agregada");
  };

  const IS = {border:`1px solid ${D.border}`,borderRadius:10,padding:"8px 12px",fontSize:13,background:D.surfaceHi,color:D.text,width:"100%",fontFamily:"inherit"};

  return (
    <div style={{display:"grid",gridTemplateColumns: isMobile?"1fr":"1fr 1fr",gap:24}}>
      {/* Rules */}
      <div>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
          <h3 style={{fontWeight:800,fontSize:15,color:D.text}}>Reglas</h3>
          <button onClick={onReclassify} style={{background:`linear-gradient(135deg,${D.teal},#00A896)`,color:"#fff",border:"none",borderRadius:10,padding:"7px 16px",fontWeight:700,fontSize:11,cursor:"pointer",boxShadow:`0 4px 12px ${D.tealDim}`}}>↻ Reclasificar</button>
        </div>

        <div style={{background:D.surface,borderRadius:16,border:`1px solid ${D.border}`,padding:16,marginBottom:12}}>
          <div style={{fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",color:D.textDim,marginBottom:12}}>Nueva regla</div>
          <div style={{display:"grid",gap:8}}>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8}}>
              <select value={newRule.moneda} onChange={e=>setNewRule(p=>({...p,moneda:e.target.value}))} style={IS}><option>ARS</option><option>USD</option><option>BOTH</option></select>
              <select value={newRule.sign} onChange={e=>setNewRule(p=>({...p,sign:e.target.value}))} style={IS}><option value="negative">negativo</option><option value="positive">positivo</option><option value="both">ambos</option></select>
              <input value={newRule.banco} onChange={e=>setNewRule(p=>({...p,banco:e.target.value}))} placeholder="Banco (opc.)" style={IS}/>
            </div>
            <select value={newRule.category} onChange={e=>setNewRule(p=>({...p,category:e.target.value}))} style={IS}>{categories.map(c=><option key={c}>{c}</option>)}</select>
            <input value={newRule.keywords} onChange={e=>setNewRule(p=>({...p,keywords:e.target.value}))} placeholder="keywords, separadas, por, coma" style={IS}/>
            <button onClick={addRule} style={{background:`linear-gradient(135deg,${D.purple},${D.purpleHi})`,color:"#fff",border:"none",borderRadius:10,padding:"10px",fontWeight:700,fontSize:13,cursor:"pointer",boxShadow:`0 4px 14px ${D.purpleDim}`}}>+ Agregar regla</button>
          </div>
        </div>

        <div style={{display:"grid",gap:6,maxHeight:400,overflowY:"auto"}}>
          {rules.map(r=>(
            <div key={r.id} style={{background:D.surface,borderRadius:12,border:`1px solid ${D.border}`,padding:"11px 14px",display:"flex",alignItems:"flex-start",gap:10}}>
              <div style={{flex:1}}>
                <div style={{display:"flex",gap:5,flexWrap:"wrap",marginBottom:5}}>
                  <span style={{background:`${catClr(r.category)}22`,color:catClr(r.category),border:`1px solid ${catClr(r.category)}33`,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:700}}>{r.category}</span>
                  <span style={{background:D.surfaceHi,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:600,color:D.textMid}}>{r.moneda}</span>
                  <span style={{background:r.sign==="negative"?D.redDim:r.sign==="positive"?D.tealDim:D.goldDim,borderRadius:6,padding:"2px 8px",fontSize:10,fontWeight:700,color:r.sign==="negative"?D.red:r.sign==="positive"?D.teal:D.gold}}>{r.sign}</span>
                  {r.banco&&<span style={{background:D.surfaceHi,borderRadius:6,padding:"2px 8px",fontSize:10,color:D.textDim}}>{r.banco}</span>}
                </div>
                <div style={{fontSize:10,color:D.textDim,fontFamily:"monospace"}}>{r.keywords.join(" · ")}</div>
              </div>
              <button onClick={()=>setRules(p=>p.filter(x=>x.id!==r.id))} style={{background:"transparent",border:"none",color:D.textDim,cursor:"pointer",fontSize:15,lineHeight:1,flexShrink:0,transition:"color 0.1s"}} onMouseOver={e=>e.target.style.color=D.red} onMouseOut={e=>e.target.style.color=D.textDim}>×</button>
            </div>
          ))}
        </div>
      </div>

      {/* Categories */}
      <div>
        <h3 style={{fontWeight:800,fontSize:15,color:D.text,marginBottom:14}}>Categorías</h3>
        <div style={{background:D.surface,borderRadius:16,border:`1px solid ${D.border}`,padding:16,marginBottom:12}}>
          <div style={{display:"flex",gap:8}}>
            <input value={newCat} onChange={e=>setNewCat(e.target.value)} onKeyDown={e=>e.key==="Enter"&&addCategory()} placeholder="Nueva categoría…" style={IS}/>
            <button onClick={addCategory} style={{background:`linear-gradient(135deg,${D.purple},${D.purpleHi})`,color:"#fff",border:"none",borderRadius:10,padding:"8px 18px",fontWeight:700,fontSize:14,cursor:"pointer",flexShrink:0}}>+</button>
          </div>
        </div>
        <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
          {categories.map(c=>(
            <div key={c} style={{display:"flex",alignItems:"center",gap:5,background:`${catClr(c)}15`,border:`1px solid ${catClr(c)}33`,borderRadius:99,padding:"4px 4px 4px 10px"}}>
              <span style={{fontSize:11,fontWeight:700,color:catClr(c)}}>{c}</span>
              <button onClick={()=>{setCategories(p=>p.filter(x=>x!==c));setRules(p=>p.filter(r=>r.category!==c));}} style={{background:`${catClr(c)}33`,border:"none",color:catClr(c),cursor:"pointer",borderRadius:"50%",width:16,height:16,display:"flex",alignItems:"center",justifyContent:"center",fontSize:10,flexShrink:0}}>×</button>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
