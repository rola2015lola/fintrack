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
const G = {
  cream:    "#FAF6F0",
  paper:    "#F5F0E8",
  white:    "#FFFFFF",
  black:    "#1A1A1A",
  red:      "#E8352A",
  redLight: "#FDECEA",
  yellow:   "#FFCA28",
  yellowLight:"#FFF9E6",
  green:    "#2ECC71",
  greenLight:"#E8F8EF",
  blue:     "#4A90D9",
  blueLight:"#E8F2FC",
  orange:   "#FF7043",
  orangeLight:"#FFF0EC",
  purple:   "#9B59B6",
  purpleLight:"#F5ECF9",
  pink:     "#FF4081",
  pinkLight:"#FEE8F0",
  teal:     "#00BCD4",
  tealLight:"#E0F7FA",
  border:   "#E8E0D5",
  textMid:  "#5A5048",
  textDim:  "#9A8F85",
  // speech bubble colors from reference
  bubble1:  "#E8352A",  // red
  bubble2:  "#FFCA28",  // yellow
  bubble3:  "#FF9800",  // orange
  bubble4:  "#4A90D9",  // blue
  bubble5:  "#C5A3F0",  // lavender
};

const CAT_COLORS = {
  "Ingresos en Dólares":    {bg:"#2ECC71", text:"#fff"},
  "Ingresos Bancarizados":  {bg:"#27AE60", text:"#fff"},
  "Devoluciones":           {bg:"#00BCD4", text:"#fff"},
  "Salidas en Dólares":     {bg:"#E8352A", text:"#fff"},
  "Gastos de cuentas":      {bg:"#FF5252", text:"#fff"},
  "Tarjetas":               {bg:"#FF4081", text:"#fff"},
  "Servicios":              {bg:"#FF9800", text:"#fff"},
  "Transporte":             {bg:"#FFCA28", text:"#1A1A1A"},
  "Alimentos e insumos":    {bg:"#4A90D9", text:"#fff"},
  "Salidas y delivery":     {bg:"#9B59B6", text:"#fff"},
  "Ahorro":                 {bg:"#3498DB", text:"#fff"},
  "Deportes":               {bg:"#1ABC9C", text:"#fff"},
  "Nadia":                  {bg:"#FF7043", text:"#fff"},
  "Contador Guido":         {bg:"#8BC34A", text:"#fff"},
  "Movimientos entre cuentas":{bg:"#90A4AE",text:"#fff"},
  "Gastos Varios":          {bg:"#B0BEC5", text:"#fff"},
  "IGNORAR":                {bg:"#CFD8DC", text:"#607D8B"},
};
const catClr = c => CAT_COLORS[c] || {bg:"#B0BEC5",text:"#fff"};

// ─── RESPONSIVE HOOK ──────────────────────────────────────────────────────────
function useIsMobile() {
  const [m,setM] = useState(window.innerWidth<768);
  useEffect(()=>{const h=()=>setM(window.innerWidth<768);window.addEventListener("resize",h);return()=>window.removeEventListener("resize",h);},[]);
  return m;
}

// ─── SVG ILLUSTRATIONS ────────────────────────────────────────────────────────

// Wobbly blob background shape
const BlobA = ({color,style}) => (
  <svg viewBox="0 0 200 200" xmlns="http://www.w3.org/2000/svg" style={{position:"absolute",opacity:0.18,...style}}>
    <path fill={color} d="M44.7,-76.4C58.8,-69.2,71.8,-59.1,79.6,-45.8C87.4,-32.5,90,-16.3,88.5,-0.9C87,14.6,81.4,29.2,73.2,42.2C65,55.2,54.2,66.7,41.2,74.1C28.2,81.5,14.1,84.8,-0.9,86.3C-15.9,87.8,-31.8,87.5,-44.8,80.4C-57.8,73.3,-67.9,59.4,-75.4,44.2C-82.9,29,-87.8,12.5,-87.1,-3.8C-86.4,-20.1,-80.2,-36.3,-70.5,-49.3C-60.8,-62.3,-47.5,-72.1,-33.5,-79.1C-19.5,-86.1,-4.8,-90.3,8.8,-88.1C22.4,-85.9,30.6,-83.6,44.7,-76.4Z" transform="translate(100 100)"/>
  </svg>
);

const BlobB = ({color,style}) => (
  <svg viewBox="0 0 200 200" xmlns="http://www.w3.org/2000/svg" style={{position:"absolute",opacity:0.15,...style}}>
    <path fill={color} d="M39.9,-68.1C52.3,-61.6,63.2,-52.4,70.8,-40.4C78.4,-28.4,82.7,-13.5,82.4,1.2C82.1,15.9,77.2,30.4,69.5,43.1C61.8,55.8,51.3,66.7,38.7,73.5C26.1,80.3,11.4,83,-2.8,87.4C-17,91.8,-30.9,97.8,-43.2,93.3C-55.5,88.8,-66.2,73.8,-73.8,57.4C-81.4,41,-85.9,23.2,-85.1,5.9C-84.3,-11.4,-78.2,-28.2,-68.4,-41.6C-58.6,-55,-45.1,-65,-31,-71.7C-16.9,-78.4,-2.2,-81.8,10.2,-78.5C22.6,-75.2,27.5,-74.6,39.9,-68.1Z" transform="translate(100 100)"/>
  </svg>
);

// Squiggly line decoration
const Squiggle = ({color="#E8352A",style}) => (
  <svg width="120" height="24" viewBox="0 0 120 24" style={{position:"absolute",opacity:0.4,...style}}>
    <path d="M0,12 C15,2 25,22 40,12 C55,2 65,22 80,12 C95,2 105,22 120,12" fill="none" stroke={color} strokeWidth="3" strokeLinecap="round"/>
  </svg>
);

// Star sticker
const StarSticker = ({color,style}) => (
  <svg width="32" height="32" viewBox="0 0 32 32" style={{position:"absolute",...style}}>
    <path fill={color} d="M16,2 L19.5,11.5 L29,12.5 L22,19 L24,28.5 L16,24 L8,28.5 L10,19 L3,12.5 L12.5,11.5 Z"/>
  </svg>
);

// Circle dot
const Dot = ({color,style}) => (
  <div style={{position:"absolute",width:12,height:12,borderRadius:"50%",background:color,...style}}/>
);

// Pill/blob shape for category stickers
const CAT_ICONS = {
  "Ingresos en Dólares":"💵","Ingresos Bancarizados":"🏦","Devoluciones":"↩️",
  "Salidas en Dólares":"💸","Gastos de cuentas":"🏛️","Tarjetas":"💳",
  "Servicios":"⚡","Transporte":"🚗","Alimentos e insumos":"🛒",
  "Salidas y delivery":"🍕","Ahorro":"🐷","Deportes":"⚽",
  "Nadia":"💝","Contador Guido":"📊","Movimientos entre cuentas":"🔄",
  "Gastos Varios":"💰","IGNORAR":"🚫","Ingresos desconocidos":"❓",
  "Salidas en dólares desconocidas":"❓","Ingresos en dólares desconocidos":"❓",
};

// ─── NAV ─────────────────────────────────────────────────────────────────────
const NAV = [
  {id:"upload",  label:"Cargar",       emoji:"📂"},
  {id:"table",   label:"Movimientos",  emoji:"📋"},
  {id:"summary", label:"Resumen",      emoji:"📊"},
  {id:"rules",   label:"Reglas",       emoji:"⚙️"},
];

// ─── APP ─────────────────────────────────────────────────────────────────────
export default function AppGenZ() {
  const [tab,setTab]         = useState("upload");
  const [transactions,setTx] = useState([]);
  const [rules,setRules]     = useState(DEFAULT_RULES);
  const [categories,setCats] = useState(DEFAULT_CATEGORIES);
  const [search,setSearch]   = useState("");
  const [filterCat,setFCat]  = useState("All");
  const [filterMon,setFMon]  = useState("All");
  const [editId,setEditId]   = useState(null);
  const [toast,setToast]     = useState(null);
  const isMobile = useIsMobile();

  const notify=(msg,type="ok")=>{setToast({msg,type});setTimeout(()=>setToast(null),2800);};
  const reclassify=(txs,r)=>txs.map(t=>({...t,category:classify(t.descripcion,t.monto,t.banco,t.moneda,r)}));
  const addTx=newTxs=>{const cl=reclassify(newTxs,rules);setTx(p=>{const ex=new Set(p.map(t=>t.id));return[...p,...cl.filter(t=>!ex.has(t.id))];});};
  const removeByIds=ids=>{const s=new Set(ids);setTx(p=>p.filter(t=>!s.has(t.id)));};
  const updateCat=(id,cat)=>setTx(p=>p.map(t=>t.id===id?{...t,category:cat,manualOverride:true}:t));
  const deleteTx=id=>setTx(p=>p.filter(t=>t.id!==id));
  const deleteMany=ids=>{const s=new Set(ids);setTx(p=>p.filter(t=>!s.has(t.id)));};
  const changeCatMany=(ids,cat)=>{const s=new Set(ids);setTx(p=>p.map(t=>s.has(t.id)?{...t,category:cat,manualOverride:true}:t));};

  const visible=transactions.filter(t=>t.category!=="IGNORAR");
  const filtered=visible.filter(t=>{
    if(filterCat!=="All"&&t.category!==filterCat)return false;
    if(filterMon!=="All"&&t.moneda!==filterMon)return false;
    if(search&&!t.descripcion.toLowerCase().includes(search.toLowerCase()))return false;
    return true;
  });
  const ars=visible.filter(t=>t.moneda==="ARS"),usd=visible.filter(t=>t.moneda==="USD");
  const sumARS=ars.reduce((a,t)=>a+t.monto,0),sumUSD=usd.reduce((a,t)=>a+t.monto,0);
  const catSummary={};
  visible.forEach(t=>{
    if(!catSummary[t.category])catSummary[t.category]={ars:0,usd:0,count:0};
    t.moneda==="ARS"?catSummary[t.category].ars+=t.monto:catSummary[t.category].usd+=t.monto;
    catSummary[t.category].count++;
  });

  const downloadCSV=()=>{
    const rows=[["Fecha","Descripción","Moneda","Monto","Banco","Categoría"],...filtered.map(t=>[t.fecha,t.descripcion,t.moneda,t.monto,t.banco,t.category])];
    const csv=rows.map(r=>r.map(c=>`"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([csv],{type:"text/csv"}));a.download="gastos.csv";a.click();
    notify("¡CSV exportado! 🎉");
  };

  return(
    <div style={{display:"flex",flexDirection:isMobile?"column":"row",height:"100vh",background:G.cream,color:G.black,fontFamily:"'Helvetica Neue',Arial,sans-serif",overflow:"hidden"}}>

      {/* ── SIDEBAR (desktop) ── */}
      {!isMobile&&(
        <aside style={{width:220,background:G.white,borderRight:`2px solid ${G.border}`,display:"flex",flexDirection:"column",padding:"28px 0",flexShrink:0,position:"relative",overflow:"hidden"}}>
          {/* Blob decoration in sidebar */}
          <BlobA color={G.yellow} style={{width:200,height:200,top:-60,right:-80}}/>
          <BlobB color={G.red} style={{width:160,height:160,bottom:40,left:-60}}/>
          <Dot color={G.red} style={{top:40,right:28}}/>
          <Dot color={G.blue} style={{bottom:100,right:16}}/>

          {/* Logo */}
          <div style={{padding:"0 24px 28px",position:"relative"}}>
            <div style={{display:"flex",alignItems:"center",gap:10}}>
              <div style={{width:42,height:42,background:G.red,borderRadius:16,display:"flex",alignItems:"center",justifyContent:"center",border:"3px solid "+G.black,boxShadow:"3px 3px 0 "+G.black,flexShrink:0}}>
                <span style={{color:"#fff",fontWeight:900,fontSize:20,letterSpacing:"-0.05em"}}>f</span>
              </div>
              <div>
                <div style={{fontWeight:900,fontSize:18,letterSpacing:"-0.04em",lineHeight:1}}>fintrack</div>
                <div style={{fontSize:10,color:G.textDim,fontWeight:500}}>tus guitas 💸</div>
              </div>
            </div>
          </div>

          {/* Nav */}
          <nav style={{padding:"0 12px",flex:1,position:"relative",zIndex:1}}>
            {NAV.map(({id,label,emoji})=>{
              const active=tab===id;
              return(
                <button key={id} onClick={()=>setTab(id)} style={{
                  display:"flex",alignItems:"center",gap:12,width:"100%",padding:"11px 14px",
                  borderRadius:14,marginBottom:4,border:active?"2.5px solid "+G.black:"2.5px solid transparent",
                  background:active?G.yellow:"transparent",cursor:"pointer",transition:"all 0.15s",
                  color:G.black,fontSize:14,fontWeight:active?800:500,textAlign:"left",
                  boxShadow:active?"3px 3px 0 "+G.black:"none",
                }}>
                  <span style={{fontSize:18}}>{emoji}</span>
                  {label}
                  {id==="table"&&visible.length>0&&(
                    <span style={{marginLeft:"auto",background:G.red,color:"#fff",fontSize:10,fontWeight:800,borderRadius:99,padding:"1px 8px",border:"1.5px solid "+G.black}}>{visible.length}</span>
                  )}
                </button>
              );
            })}
          </nav>

          {/* Bottom doodle */}
          <div style={{padding:"20px 24px",position:"relative",zIndex:1}}>
            <div style={{background:G.cream,borderRadius:16,padding:"14px 16px",border:"2px solid "+G.border}}>
              <div style={{fontSize:11,color:G.textDim,marginBottom:4,fontWeight:600}}>agosto 2025</div>
              <div style={{fontSize:13,fontWeight:800,color:sumARS>=0?G.green:G.red}}>{sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"})}</div>
              <div style={{fontSize:11,color:sumUSD>=0?G.green:G.red,fontWeight:600}}>{sumUSD>=0?"+":""}{sumUSD.toFixed(2)} USD</div>
            </div>
          </div>
        </aside>
      )}

      {/* ── MAIN ── */}
      <div style={{flex:1,display:"flex",flexDirection:"column",overflow:"hidden",minWidth:0,order:isMobile?1:0}}>
        {/* Header */}
        <header style={{background:G.white,borderBottom:`2px solid ${G.border}`,padding:isMobile?"14px 18px":"18px 36px",display:"flex",alignItems:"center",justifyContent:"space-between",flexShrink:0,position:"relative",overflow:"hidden"}}>
          {/* Header blobs */}
          <BlobA color={G.yellow} style={{width:180,height:180,top:-80,right:isMobile?-40:80,opacity:0.12}}/>
          <Squiggle color={G.red} style={{bottom:6,left:"30%"}}/>

          <div style={{position:"relative"}}>
            <div style={{fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",color:G.textDim,marginBottom:2}}>{NAV.find(n=>n.id===tab)?.emoji} agosto 2025</div>
            <h1 style={{fontSize:isMobile?22:32,fontWeight:900,letterSpacing:"-0.04em",lineHeight:1}}>{NAV.find(n=>n.id===tab)?.label}</h1>
          </div>

          <div style={{display:"flex",gap:10,alignItems:"center",position:"relative"}}>
            {tab==="table"&&filtered.length>0&&(
              <button onClick={downloadCSV} style={{background:G.red,color:"#fff",border:"2.5px solid "+G.black,borderRadius:14,padding:"9px 18px",fontWeight:800,fontSize:12,cursor:"pointer",boxShadow:"3px 3px 0 "+G.black,display:"flex",alignItems:"center",gap:6,letterSpacing:"-0.01em"}}>
                ↓ {!isMobile&&"Exportar "} CSV
              </button>
            )}
          </div>
        </header>

        {/* Content */}
        <main style={{flex:1,overflow:"auto",padding:isMobile?"16px":"28px 36px"}}>
          {tab==="upload"  && <UploadTab  onAdd={addTx} onRemoveSource={removeByIds} notify={notify} isMobile={isMobile}/>}
          {tab==="table"   && <TableTab   filtered={filtered} categories={categories} search={search} setSearch={setSearch} filterCat={filterCat} setFilterCat={setFCat} filterMon={filterMon} setFilterMon={setFMon} catSummary={catSummary} editId={editId} setEditId={setEditId} onCatChange={updateCat} onDelete={deleteTx} onDeleteMany={deleteMany} onCatChangeMany={changeCatMany} isMobile={isMobile}/>}
          {tab==="summary" && <SummaryTab catSummary={catSummary} sumARS={sumARS} sumUSD={sumUSD} arsCount={ars.length} usdCount={usd.length} isMobile={isMobile}/>}
          {tab==="rules"   && <RulesTab   rules={rules} setRules={setRules} categories={categories} setCategories={setCats} notify={notify} isMobile={isMobile} onReclassify={()=>{setTx(p=>reclassify(p,rules));notify("Reclasificado ✓");}}/>}
        </main>
      </div>

      {/* ── BOTTOM NAV (mobile) ── */}
      {isMobile&&(
        <nav style={{order:2,background:G.white,borderTop:`2px solid ${G.border}`,display:"flex",justifyContent:"space-around",padding:"10px 0 16px",flexShrink:0}}>
          {NAV.map(({id,label,emoji})=>{
            const active=tab===id;
            return(
              <button key={id} onClick={()=>setTab(id)} style={{
                display:"flex",flexDirection:"column",alignItems:"center",gap:3,
                border:"none",background:active?G.yellow:"transparent",cursor:"pointer",
                padding:"6px 14px",borderRadius:12,transition:"all 0.15s",
                border:active?"2px solid "+G.black:"2px solid transparent",
                boxShadow:active?"2px 2px 0 "+G.black:"none",
              }}>
                <span style={{fontSize:20}}>{emoji}</span>
                <span style={{fontSize:9,fontWeight:active?800:500,color:G.black}}>{label}</span>
              </button>
            );
          })}
        </nav>
      )}

      {/* Toast */}
      {toast&&(
        <div style={{position:"fixed",bottom:isMobile?90:28,right:20,zIndex:999,background:toast.type==="error"?G.red:G.black,color:toast.type==="error"?"#fff":G.yellow,padding:"12px 20px",borderRadius:16,fontSize:13,fontWeight:800,boxShadow:"4px 4px 0 "+(toast.type==="error"?G.black:G.yellow),border:"2px solid "+(toast.type==="error"?G.black:G.yellow),animation:"popIn 0.2s cubic-bezier(0.34,1.56,0.64,1)"}}>
          {toast.msg}
        </div>
      )}

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800;900&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:6px;height:6px;}
        ::-webkit-scrollbar-track{background:transparent;}
        ::-webkit-scrollbar-thumb{background:${G.border};border-radius:99px;}
        @keyframes popIn{from{opacity:0;transform:scale(0.8) translateY(10px)}to{opacity:1;transform:scale(1) translateY(0)}}
        @keyframes spin{to{transform:rotate(360deg)}}
        @keyframes float{0%,100%{transform:translateY(0)}50%{transform:translateY(-6px)}}
        input,select{font-family:inherit;outline:none;}
        input::placeholder{color:${G.textDim};}
        select option{background:#fff;color:${G.black};}
      `}</style>
    </div>
  );
}

// ─── UPLOAD TAB ───────────────────────────────────────────────────────────────
const SOURCE_CONFIG = [
  {id:"galicia-ars", label:"Galicia Pesos",   emoji:"🟢", bg:G?.greenLight||"#E8F8EF", accent:"#2ECC71", accept:".xlsx,.csv", banco:"Galicia",  multi:false},
  {id:"galicia-usd", label:"Galicia Dólares", emoji:"💛", bg:G?.yellowLight||"#FFF9E6", accent:"#FFCA28", accept:".xlsx,.csv", banco:"Galicia",  multi:false},
  {id:"santander",   label:"Santander",        emoji:"🔴", bg:G?.redLight||"#FDECEA",   accent:"#E8352A", accept:"image/*",    banco:"Santander",multi:true},
  {id:"dolarapp",    label:"DolarApp",          emoji:"🔵", bg:G?.blueLight||"#E8F2FC",  accent:"#4A90D9", accept:".pdf",       banco:"DolarApp", multi:false},
];

function UploadTab({onAdd,onRemoveSource,notify,isMobile}){
  const[sf,setSF]=useState({});

  const updateFile=(sid,fid,patch)=>setSF(prev=>({...prev,[sid]:(prev[sid]||[]).map(f=>f.id===fid?{...f,...patch}:f)}));

  const processFile=async(file,sourceId,banco)=>{
    const fid=`${sourceId}-${file.name}-${Date.now()}`;
    setSF(prev=>({...prev,[sourceId]:[...(prev[sourceId]||[]),{id:fid,name:file.name,status:"processing",count:0,txIds:[]}]}));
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
        const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:2000,messages:[{role:"user",content:[{type:"image",source:{type:"base64",media_type:mt,data:b64}},{type:"text",text:"Extract all transactions from this bank statement. Return ONLY a JSON array. Each item: fecha (DD/MM/YYYY), descripcion, moneda (ARS), monto (negative for debits). No markdown."}]}]})});
        const result=await res.json();
        const parsed=JSON.parse((result.content?.map(c=>c.text||"").join("")||"[]").replace(/```json|```/g,"").trim());
        rows=parsed.map((r,i)=>({...r,id:`Santander-${i}-${Date.now()}`,banco:"Santander"}));
      }
      const txIds=rows.map(r=>r.id);
      onAdd(rows);
      updateFile(sourceId,fid,{status:"done",count:rows.length,txIds});
    }catch(e){
      updateFile(sourceId,fid,{status:"error"});
      notify(`Error: ${e.message}`,"error");
    }
  };

  const handleFiles=(files,sid,banco)=>Array.from(files).forEach(f=>processFile(f,sid,banco));
  const handleDelete=(sid,fid,txIds)=>{
    onRemoveSource(txIds);
    setSF(prev=>({...prev,[sid]:(prev[sid]||[]).filter(f=>f.id!==fid)}));
  };

  return(
    <div>
      {/* Hero text */}
      <div style={{marginBottom:24,position:"relative"}}>
        <p style={{fontSize:15,color:G.textMid,fontWeight:600,maxWidth:480,lineHeight:1.5}}>
          Subí tus extractos y en segundos los tenés clasificados. Sin drama. 🙌
        </p>
        <Squiggle color={G.red} style={{bottom:-8,left:0}}/>
      </div>

      <div style={{display:"grid",gridTemplateColumns:isMobile?"1fr":"repeat(2,1fr)",gap:16}}>
        {SOURCE_CONFIG.map(src=>(
          <SourceCard key={src.id} source={src} files={sf[src.id]||[]}
            onFiles={files=>handleFiles(files,src.id,src.banco)}
            onDeleteFile={(fid,txIds)=>handleDelete(src.id,fid,txIds)}/>
        ))}
      </div>
    </div>
  );
}

function SourceCard({source,files,onFiles,onDeleteFile}){
  const[drag,setDrag]=useState(false);
  const ref=useRef();
  const done=files.filter(f=>f.status==="done").reduce((a,f)=>a+f.count,0);
  const proc=files.some(f=>f.status==="processing");

  return(
    <div style={{background:G.white,borderRadius:24,border:`2.5px solid ${drag?source.accent:G.black}`,overflow:"hidden",boxShadow:drag?`4px 4px 0 ${source.accent}`:`4px 4px 0 ${G.black}`,transition:"all 0.15s",position:"relative"}}>
      {/* Blob decoration */}
      <BlobA color={source.accent} style={{width:140,height:140,top:-40,right:-30,opacity:0.2,zIndex:0}}/>
      <StarSticker color={source.accent} style={{top:14,right:14,opacity:0.6,zIndex:1}}/>

      {/* Header */}
      <div style={{padding:"18px 20px 14px",position:"relative",zIndex:2}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:4}}>
          <span style={{fontSize:28,animation:"float 3s ease-in-out infinite"}}>{source.emoji}</span>
          <div>
            <div style={{fontWeight:900,fontSize:16,letterSpacing:"-0.02em"}}>{source.label}</div>
            <div style={{fontSize:11,color:G.textDim,fontWeight:500}}>{source.accept.replace(/\./g,"").toUpperCase()}</div>
          </div>
          {done>0&&<span style={{marginLeft:"auto",background:source.accent,color:"#fff",fontSize:11,fontWeight:800,borderRadius:99,padding:"3px 12px",border:"2px solid "+G.black,boxShadow:"2px 2px 0 "+G.black}}>{done} mov.</span>}
        </div>
      </div>

      {/* Drop zone */}
      <div style={{padding:"0 16px 14px",position:"relative",zIndex:2}}>
        <div
          onDragOver={e=>{e.preventDefault();setDrag(true);}}
          onDragLeave={()=>setDrag(false)}
          onDrop={e=>{e.preventDefault();setDrag(false);if(e.dataTransfer.files.length)onFiles(e.dataTransfer.files);}}
          onClick={()=>ref.current.click()}
          style={{border:`2px dashed ${drag?source.accent:G.border}`,borderRadius:16,padding:"16px",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:8,background:drag?source.accent+"15":"transparent",transition:"all 0.15s",color:drag?source.accent:G.textDim,fontSize:13,fontWeight:700}}
        >
          {drag?"¡Soltá acá! 🎯":proc?"Procesando… ⏳":"↑ Arrastrá o hacé click"}
        </div>
        <input ref={ref} type="file" accept={source.accept} multiple={source.multi} style={{display:"none"}} onChange={e=>{if(e.target.files.length)onFiles(e.target.files);e.target.value="";}}/>
      </div>

      {/* File list */}
      {files.length>0&&(
        <div style={{padding:"0 16px 14px",display:"grid",gap:6,position:"relative",zIndex:2}}>
          {files.map(f=>(
            <div key={f.id} style={{display:"flex",alignItems:"center",gap:8,padding:"8px 12px",borderRadius:12,background:G.cream,border:`1.5px solid ${G.border}`}}>
              <span style={{fontSize:14,display:"inline-block",animation:f.status==="processing"?"spin 1s linear infinite":"none",color:f.status==="done"?G.green:f.status==="error"?G.red:G.textDim,flexShrink:0}}>
                {f.status==="done"?"✓":f.status==="error"?"✗":"⟳"}
              </span>
              <span style={{flex:1,fontSize:11,color:G.textMid,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:600}} title={f.name}>{f.name}</span>
              <span style={{fontSize:10,fontWeight:800,color:f.status==="done"?G.green:f.status==="error"?G.red:G.textDim,flexShrink:0}}>
                {f.status==="done"?`${f.count} mov.`:f.status==="error"?"error":"…"}
              </span>
              {f.status!=="processing"&&(
                <button onClick={()=>onDeleteFile(f.id,f.txIds||[])} style={{background:"transparent",border:"none",color:G.textDim,cursor:"pointer",fontSize:15,flexShrink:0,transition:"color 0.1s"}} onMouseOver={e=>e.target.style.color=G.red} onMouseOut={e=>e.target.style.color=G.textDim}>×</button>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── TABLE TAB ────────────────────────────────────────────────────────────────
// Bubble colors for speech-bubble cards (mobile)
const BUBBLE_COLORS = ["#FFCA28","#E8F2FC","#FFE0E0","#E8F8EF","#F5ECF9","#FFF0EC","#E0F7FA"];

function TableTab({filtered,categories,search,setSearch,filterCat,setFilterCat,filterMon,setFilterMon,catSummary,editId,setEditId,onCatChange,onDelete,onDeleteMany,onCatChangeMany,isMobile}){
  const[sel,setSel]=useState(new Set());
  const[hov,setHov]=useState(null);
  const[bco,setBco]=useState(false);
  const[bc,setBc]=useState("");

  const allIds=filtered.map(t=>t.id);
  const allSel=allIds.length>0&&allIds.every(id=>sel.has(id));
  const someSel=sel.size>0;
  const tog=id=>setSel(p=>{const n=new Set(p);n.has(id)?n.delete(id):n.add(id);return n;});
  const togAll=()=>setSel(allSel?new Set():new Set(allIds));
  const clr=()=>setSel(new Set());
  const bulkDel=()=>{onDeleteMany([...sel]);clr();};
  const bulkCat=()=>{if(!bc)return;onCatChangeMany([...sel],bc);setBco(false);setBc("");clr();};

  const IS={border:`2px solid ${G.border}`,borderRadius:12,padding:"8px 14px",fontSize:13,background:G.white,color:G.black,fontFamily:"inherit",fontWeight:600};

  return(
    <div style={{display:"flex",flexDirection:"column",gap:14}}>
      {/* Filters */}
      <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"center"}}>
        <div style={{position:"relative",flex:1,minWidth:160,maxWidth:280}}>
          <span style={{position:"absolute",left:12,top:"50%",transform:"translateY(-50%)",fontSize:14,pointerEvents:"none"}}>🔍</span>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar…" style={{...IS,paddingLeft:36,width:"100%"}}/>
        </div>
        <select value={filterMon} onChange={e=>setFilterMon(e.target.value)} style={{...IS,cursor:"pointer"}}>
          <option>All</option><option>ARS</option><option>USD</option>
        </select>
        {!isMobile&&(
          <select value={filterCat} onChange={e=>setFilterCat(e.target.value)} style={{...IS,cursor:"pointer",maxWidth:200}}>
            <option value="All">Todas</option>
            {Object.keys(catSummary).sort().map(c=><option key={c}>{c}</option>)}
          </select>
        )}
      </div>

      {/* Bulk bar */}
      {someSel&&(
        <div style={{display:"flex",alignItems:"center",gap:10,background:G.yellow,border:"2px solid "+G.black,borderRadius:16,padding:"10px 16px",boxShadow:"3px 3px 0 "+G.black,animation:"popIn 0.2s cubic-bezier(0.34,1.56,0.64,1)",flexWrap:"wrap"}}>
          <span style={{fontSize:13,fontWeight:800}}>{sel.size} selec. 👀</span>
          {bco?(
            <div style={{display:"flex",gap:6,alignItems:"center"}}>
              <select value={bc} onChange={e=>setBc(e.target.value)} autoFocus style={{...IS,fontSize:12}}>
                <option value="">— elegí —</option>
                {categories.map(c=><option key={c}>{c}</option>)}
              </select>
              <button onClick={bulkCat} disabled={!bc} style={{background:G.black,color:G.yellow,border:"2px solid "+G.black,borderRadius:10,padding:"5px 14px",fontSize:11,fontWeight:800,cursor:"pointer"}}>Ok ✓</button>
              <button onClick={()=>{setBco(false);setBc("");}} style={{background:"transparent",border:"2px solid "+G.border,borderRadius:10,padding:"5px 10px",fontSize:11,cursor:"pointer"}}>✕</button>
            </div>
          ):(
            <button onClick={()=>setBco(true)} style={{background:G.white,border:"2px solid "+G.black,borderRadius:10,padding:"5px 14px",fontSize:11,cursor:"pointer",fontWeight:700}}>🏷 Categoría</button>
          )}
          <button onClick={bulkDel} style={{background:G.red,color:"#fff",border:"2px solid "+G.black,borderRadius:10,padding:"5px 14px",fontSize:11,cursor:"pointer",fontWeight:700,boxShadow:"2px 2px 0 "+G.black}}>🗑 Borrar</button>
          <button onClick={clr} style={{marginLeft:"auto",background:"transparent",border:"none",cursor:"pointer",fontSize:16}}>✕</button>
        </div>
      )}

      {filtered.length===0?(
        <div style={{display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",background:G.white,borderRadius:24,border:`2px solid ${G.border}`,padding:"60px 20px",gap:12,boxShadow:`4px 4px 0 ${G.border}`,position:"relative",overflow:"hidden"}}>
          <BlobB color={G.yellow} style={{width:200,height:200,top:-60,right:-60,opacity:0.15}}/>
          <span style={{fontSize:52,animation:"float 2s ease-in-out infinite"}}>📭</span>
          <span style={{fontWeight:900,fontSize:18,letterSpacing:"-0.02em"}}>Nada por acá</span>
          <span style={{fontSize:13,color:G.textDim,fontWeight:500}}>Cargá archivos en la pestaña Cargar.</span>
        </div>
      ):isMobile?(
        /* ── MOBILE: SPEECH BUBBLE CARDS ── */
        <div style={{display:"grid",gap:10}}>
          {filtered.map((t,i)=>{
            const bubbleBg=BUBBLE_COLORS[i%BUBBLE_COLORS.length];
            const cc=catClr(t.category);
            const isSel=sel.has(t.id);
            return(
              <div key={t.id} style={{
                background:isSel?G.yellow:bubbleBg,
                borderRadius:20,border:`2px solid ${isSel?G.black:G.border}`,
                padding:"14px 16px",boxShadow:isSel?"3px 3px 0 "+G.black:"2px 2px 0 "+G.border,
                transition:"all 0.15s",position:"relative",
              }}>
                <Dot color={cc.bg} style={{top:12,right:12,width:10,height:10}}/>
                <div style={{display:"flex",alignItems:"flex-start",gap:10}}>
                  <input type="checkbox" checked={isSel} onChange={()=>tog(t.id)} style={{marginTop:3,accentColor:G.black,flexShrink:0}}/>
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{display:"flex",justifyContent:"space-between",gap:8,marginBottom:5}}>
                      <span style={{fontSize:13,fontWeight:700,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",flex:1,letterSpacing:"-0.01em"}}>{t.descripcion}</span>
                      <span style={{fontSize:16,fontWeight:900,color:t.monto>=0?G.green:G.red,flexShrink:0,whiteSpace:"nowrap",letterSpacing:"-0.03em"}}>
                        {t.monto>=0?"+":""}{Math.abs(t.monto).toLocaleString("es-AR",{minimumFractionDigits:0})}
                      </span>
                    </div>
                    <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                      <span style={{fontSize:10,color:G.textMid,fontWeight:500}}>{t.fecha}</span>
                      <span style={{fontSize:10,color:G.textMid}}>·</span>
                      <span style={{fontSize:10,color:G.textMid}}>{t.banco}</span>
                      <span style={{background:G.black,color:t.moneda==="USD"?G.yellow:"#fff",borderRadius:6,padding:"1px 7px",fontSize:9,fontWeight:800}}>{t.moneda}</span>
                      {editId===t.id?(
                        <select value={t.category} onChange={e=>onCatChange(t.id,e.target.value)} onBlur={()=>setEditId(null)} autoFocus
                          style={{border:"2px solid "+G.black,borderRadius:8,padding:"1px 8px",fontSize:10,background:G.white,fontWeight:700}}>
                          {categories.map(c=><option key={c}>{c}</option>)}
                        </select>
                      ):(
                        <span onClick={()=>setEditId(t.id)} style={{background:cc.bg,color:cc.text,borderRadius:8,padding:"1px 8px",fontSize:10,fontWeight:800,cursor:"pointer",display:"flex",alignItems:"center",gap:3}}>
                          {CAT_ICONS[t.category]||"💰"} {t.category}
                        </span>
                      )}
                    </div>
                  </div>
                  <button onClick={()=>onDelete(t.id)} style={{background:G.red,border:"1.5px solid "+G.black,color:"#fff",borderRadius:8,padding:"5px 7px",fontSize:11,cursor:"pointer",flexShrink:0,boxShadow:"1px 1px 0 "+G.black}}>🗑</button>
                </div>
              </div>
            );
          })}
        </div>
      ):(
        /* ── DESKTOP TABLE ── */
        <div style={{background:G.white,borderRadius:24,border:`2px solid ${G.black}`,overflow:"hidden",boxShadow:`4px 4px 0 ${G.black}`}}>
          <div style={{overflowX:"auto"}}>
            <div style={{overflowY:"auto",maxHeight:"calc(100vh - 330px)"}}>
              <table style={{width:"100%",minWidth:860,borderCollapse:"collapse",fontSize:12}}>
                <thead>
                  <tr style={{background:G.cream,borderBottom:`2px solid ${G.black}`}}>
                    <th style={{padding:"10px 16px",width:36}}>
                      <input type="checkbox" checked={allSel} ref={el=>{if(el)el.indeterminate=someSel&&!allSel;}} onChange={togAll} style={{cursor:"pointer",accentColor:G.black}}/>
                    </th>
                    {["Fecha","Descripción","Banco","Moneda","Monto","Categoría",""].map(h=>(
                      <th key={h} style={{padding:"10px 14px",textAlign:"left",color:G.textDim,fontWeight:800,fontSize:10,letterSpacing:"0.08em",textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((t,i)=>{
                    const isSel=sel.has(t.id),isHov=hov===t.id;
                    const cc=catClr(t.category);
                    return(
                      <tr key={t.id} onMouseEnter={()=>setHov(t.id)} onMouseLeave={()=>setHov(null)}
                        style={{borderBottom:`1.5px solid ${G.border}`,background:isSel?G.yellow:isHov?G.cream:"transparent",transition:"background 0.1s"}}>
                        <td style={{padding:"9px 16px"}}><input type="checkbox" checked={isSel} onChange={()=>tog(t.id)} style={{cursor:"pointer",accentColor:G.black}}/></td>
                        <td style={{padding:"9px 14px",color:G.textDim,whiteSpace:"nowrap",fontSize:11,fontWeight:600}}>{t.fecha}</td>
                        <td style={{padding:"9px 14px",maxWidth:320,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:700,letterSpacing:"-0.01em"}}>
                          {t.descripcion}
                          {t.manualOverride&&<span style={{marginLeft:5,fontSize:9}}>✎</span>}
                        </td>
                        <td style={{padding:"9px 14px",color:G.textDim,fontSize:11,fontWeight:500}}>{t.banco}</td>
                        <td style={{padding:"9px 14px"}}>
                          <span style={{background:G.black,color:t.moneda==="USD"?G.yellow:"#fff",borderRadius:7,padding:"2px 8px",fontSize:10,fontWeight:800}}>{t.moneda}</span>
                        </td>
                        <td style={{padding:"9px 14px",fontWeight:900,fontSize:14,color:t.monto>=0?G.green:G.red,whiteSpace:"nowrap",letterSpacing:"-0.03em"}}>
                          {t.monto>=0?"+":""}{t.monto.toLocaleString("es-AR",{minimumFractionDigits:2,maximumFractionDigits:2})}
                        </td>
                        <td style={{padding:"9px 14px"}}>
                          {editId===t.id?(
                            <select value={t.category} onChange={e=>onCatChange(t.id,e.target.value)} onBlur={()=>setEditId(null)} autoFocus
                              style={{border:"2px solid "+G.black,borderRadius:8,padding:"3px 8px",fontSize:11,background:G.white,fontWeight:700}}>
                              {categories.map(c=><option key={c}>{c}</option>)}
                            </select>
                          ):(
                            <span onClick={()=>setEditId(t.id)} style={{background:cc.bg,color:cc.text,borderRadius:8,padding:"3px 10px",fontSize:10,fontWeight:800,cursor:"pointer",whiteSpace:"nowrap",display:"inline-flex",alignItems:"center",gap:4,border:"1.5px solid "+G.black,boxShadow:"1px 1px 0 "+G.black}}>
                              {CAT_ICONS[t.category]||"💰"} {t.category}
                            </span>
                          )}
                        </td>
                        <td style={{padding:"9px 10px",whiteSpace:"nowrap"}}>
                          <div style={{display:"flex",gap:4,opacity:isHov||isSel?1:0,transition:"opacity 0.15s"}}>
                            <button onClick={()=>setEditId(t.id)} style={{background:G.cream,border:"1.5px solid "+G.border,color:G.black,borderRadius:8,padding:"4px 8px",fontSize:11,cursor:"pointer",fontWeight:700}}>🏷</button>
                            <button onClick={()=>onDelete(t.id)} style={{background:G.red,border:"1.5px solid "+G.black,color:"#fff",borderRadius:8,padding:"4px 8px",fontSize:11,cursor:"pointer",boxShadow:"1px 1px 0 "+G.black}}>🗑</button>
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
function SummaryTab({catSummary,sumARS,sumUSD,arsCount,usdCount,isMobile}){
  const cats=Object.entries(catSummary).sort((a,b)=>Math.abs(b[1].ars)-Math.abs(a[1].ars));
  const maxAbs=Math.max(...cats.map(([,d])=>Math.abs(d.ars)||0),1);

  const statCards=[
    {label:"Balance ARS",value:sumARS.toLocaleString("es-AR",{style:"currency",currency:"ARS"}),sub:sumARS>=0?"en positivo 🥳":"en negativo 😬",bg:sumARS>=0?G.greenLight:G.redLight,accent:sumARS>=0?G.green:G.red,emoji:"💰"},
    {label:"Balance USD",value:`$${Math.abs(sumUSD).toFixed(2)}`,sub:sumUSD>=0?"en positivo":"en negativo",bg:sumUSD>=0?G.blueLight:G.redLight,accent:G.blue,emoji:"💵"},
    {label:"Mov. ARS",value:arsCount,sub:"transacciones",bg:G.yellowLight,accent:G.yellow,emoji:"📊"},
    {label:"Mov. USD",value:usdCount,sub:"transacciones",bg:G.purpleLight,accent:G.purple,emoji:"📈"},
  ];

  return(
    <div style={{display:"grid",gap:20}}>
      {/* Stat cards */}
      <div style={{display:"grid",gridTemplateColumns:isMobile?"1fr 1fr":"repeat(4,1fr)",gap:14}}>
        {statCards.map((s,i)=>(
          <div key={s.label} style={{background:s.bg,borderRadius:22,border:`2px solid ${G.black}`,padding:"18px 18px",boxShadow:`4px 4px 0 ${G.black}`,position:"relative",overflow:"hidden"}}>
            <BlobA color={s.accent} style={{width:120,height:120,top:-30,right:-30,opacity:0.2}}/>
            <StarSticker color={s.accent} style={{bottom:12,right:12,width:20,height:20,opacity:0.5}}/>
            <span style={{fontSize:isMobile?26:32,display:"block",marginBottom:6,animation:"float 2.5s ease-in-out infinite",animationDelay:`${i*0.3}s`}}>{s.emoji}</span>
            <div style={{fontSize:10,fontWeight:800,letterSpacing:"0.08em",textTransform:"uppercase",color:G.textDim,marginBottom:5}}>{s.label}</div>
            <div style={{fontSize:isMobile?18:24,fontWeight:900,letterSpacing:"-0.04em",lineHeight:1,marginBottom:4}}>{s.value}</div>
            <div style={{fontSize:11,fontWeight:600,color:G.textMid}}>{s.sub}</div>
          </div>
        ))}
      </div>

      {/* Category breakdown */}
      <div style={{background:G.white,borderRadius:24,border:`2px solid ${G.black}`,overflow:"hidden",boxShadow:`4px 4px 0 ${G.black}`}}>
        <div style={{padding:"16px 22px",borderBottom:`2px solid ${G.border}`,display:"flex",alignItems:"center",justifyContent:"space-between",background:G.cream}}>
          <h3 style={{fontWeight:900,fontSize:16,letterSpacing:"-0.03em"}}>Por categoría 🗂️</h3>
          <span style={{background:G.black,color:G.yellow,fontSize:11,fontWeight:800,borderRadius:99,padding:"2px 10px"}}>{cats.length} cats</span>
        </div>
        <div style={{padding:"14px 22px",display:"grid",gap:14}}>
          {cats.map(([cat,data])=>{
            const pct=Math.abs(data.ars)/maxAbs*100;
            const cc=catClr(cat);
            return(
              <div key={cat} style={{display:"grid",gridTemplateColumns:"1fr auto",gap:12,alignItems:"center"}}>
                <div>
                  <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:6}}>
                    <span style={{background:cc.bg,color:cc.text,borderRadius:10,padding:"3px 12px",fontSize:11,fontWeight:800,display:"inline-flex",alignItems:"center",gap:4,border:"1.5px solid "+G.black,boxShadow:"1.5px 1.5px 0 "+G.black,whiteSpace:"nowrap"}}>
                      {CAT_ICONS[cat]||"💰"} {cat}
                    </span>
                    <span style={{fontSize:10,color:G.textDim,fontWeight:500}}>{data.count} mov.</span>
                  </div>
                  <div style={{height:6,background:G.cream,borderRadius:99,border:"1px solid "+G.border}}>
                    <div style={{height:"100%",width:`${pct}%`,background:cc.bg,borderRadius:99,transition:"width 0.5s cubic-bezier(0.34,1.56,0.64,1)",minWidth:pct>0?6:0}}/>
                  </div>
                </div>
                <div style={{textAlign:"right",minWidth:130}}>
                  {data.ars!==0&&<div style={{fontSize:14,fontWeight:900,color:data.ars>=0?G.green:G.red,letterSpacing:"-0.03em"}}>{data.ars.toLocaleString("es-AR",{style:"currency",currency:"ARS"})}</div>}
                  {data.usd!==0&&<div style={{fontSize:11,color:data.usd>=0?G.green:G.red,fontWeight:700}}>{data.usd>=0?"+":""}{data.usd.toFixed(2)} USD</div>}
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
function RulesTab({rules,setRules,categories,setCategories,notify,onReclassify,isMobile}){
  const[newCat,setNC]=useState("");
  const[nr,setNR]=useState({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});

  const addCat=()=>{if(!newCat.trim())return;setCategories(p=>[...p,newCat.trim()]);setNC("");notify(`"${newCat}" agregada 🎉`);};
  const addRule=()=>{
    const kws=nr.keywords.split(",").map(k=>k.trim().toLowerCase()).filter(Boolean);
    if(!kws.length){notify("Agregá al menos una keyword 👀","error");return;}
    setRules(p=>[{id:`r-${Date.now()}`,...nr,keywords:kws},...p]);
    setNR({category:"Gastos Varios",moneda:"ARS",sign:"negative",keywords:"",banco:""});
    notify("Regla agregada ✓");
  };

  const IS={border:`2px solid ${G.border}`,borderRadius:12,padding:"8px 14px",fontSize:13,background:G.white,color:G.black,width:"100%",fontFamily:"inherit",fontWeight:600};

  return(
    <div style={{display:"grid",gridTemplateColumns:isMobile?"1fr":"1fr 1fr",gap:24}}>
      <div>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
          <h3 style={{fontWeight:900,fontSize:16,letterSpacing:"-0.03em"}}>Reglas ⚙️</h3>
          <button onClick={onReclassify} style={{background:G.green,color:"#fff",border:"2px solid "+G.black,borderRadius:12,padding:"7px 16px",fontWeight:800,fontSize:11,cursor:"pointer",boxShadow:"2px 2px 0 "+G.black}}>↻ Reclasificar</button>
        </div>

        <div style={{background:G.white,borderRadius:20,border:"2px solid "+G.black,padding:16,marginBottom:12,boxShadow:"3px 3px 0 "+G.black}}>
          <div style={{fontSize:10,fontWeight:800,letterSpacing:"0.1em",textTransform:"uppercase",color:G.textDim,marginBottom:10}}>Nueva regla</div>
          <div style={{display:"grid",gap:8}}>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8}}>
              <select value={nr.moneda} onChange={e=>setNR(p=>({...p,moneda:e.target.value}))} style={IS}><option>ARS</option><option>USD</option><option>BOTH</option></select>
              <select value={nr.sign} onChange={e=>setNR(p=>({...p,sign:e.target.value}))} style={IS}><option value="negative">negativo</option><option value="positive">positivo</option><option value="both">ambos</option></select>
              <input value={nr.banco} onChange={e=>setNR(p=>({...p,banco:e.target.value}))} placeholder="Banco" style={IS}/>
            </div>
            <select value={nr.category} onChange={e=>setNR(p=>({...p,category:e.target.value}))} style={IS}>{categories.map(c=><option key={c}>{c}</option>)}</select>
            <input value={nr.keywords} onChange={e=>setNR(p=>({...p,keywords:e.target.value}))} placeholder="keywords, separadas, por, coma" style={IS}/>
            <button onClick={addRule} style={{background:G.black,color:G.yellow,border:"2px solid "+G.black,borderRadius:12,padding:"10px",fontWeight:800,fontSize:13,cursor:"pointer",boxShadow:"3px 3px 0 "+G.yellow}}>+ Agregar regla</button>
          </div>
        </div>

        <div style={{display:"grid",gap:8,maxHeight:400,overflowY:"auto"}}>
          {rules.map(r=>{
            const cc=catClr(r.category);
            return(
              <div key={r.id} style={{background:G.white,borderRadius:14,border:"1.5px solid "+G.border,padding:"11px 14px",display:"flex",alignItems:"flex-start",gap:10,boxShadow:"2px 2px 0 "+G.border}}>
                <div style={{flex:1}}>
                  <div style={{display:"flex",gap:5,flexWrap:"wrap",marginBottom:5}}>
                    <span style={{background:cc.bg,color:cc.text,border:"1.5px solid "+G.black,borderRadius:8,padding:"2px 8px",fontSize:10,fontWeight:800}}>{CAT_ICONS[r.category]||"💰"} {r.category}</span>
                    <span style={{background:G.cream,border:"1px solid "+G.border,borderRadius:8,padding:"2px 8px",fontSize:10,fontWeight:700}}>{r.moneda}</span>
                    <span style={{background:r.sign==="negative"?G.redLight:r.sign==="positive"?G.greenLight:G.yellowLight,border:"1px solid "+G.border,borderRadius:8,padding:"2px 8px",fontSize:10,fontWeight:700,color:r.sign==="negative"?G.red:r.sign==="positive"?G.green:G.black}}>{r.sign}</span>
                  </div>
                  <div style={{fontSize:10,color:G.textDim,fontFamily:"monospace",fontWeight:500}}>{r.keywords.join(" · ")}</div>
                </div>
                <button onClick={()=>setRules(p=>p.filter(x=>x.id!==r.id))} style={{background:"transparent",border:"none",cursor:"pointer",fontSize:15,color:G.textDim,transition:"color 0.1s",flexShrink:0}} onMouseOver={e=>e.target.style.color=G.red} onMouseOut={e=>e.target.style.color=G.textDim}>×</button>
              </div>
            );
          })}
        </div>
      </div>

      <div>
        <h3 style={{fontWeight:900,fontSize:16,letterSpacing:"-0.03em",marginBottom:14}}>Categorías 🏷️</h3>
        <div style={{background:G.white,borderRadius:20,border:"2px solid "+G.black,padding:16,marginBottom:12,boxShadow:"3px 3px 0 "+G.black}}>
          <div style={{display:"flex",gap:8}}>
            <input value={newCat} onChange={e=>setNC(e.target.value)} onKeyDown={e=>e.key==="Enter"&&addCat()} placeholder="Nueva categoría…" style={IS}/>
            <button onClick={addCat} style={{background:G.black,color:G.yellow,border:"2px solid "+G.black,borderRadius:12,padding:"8px 18px",fontWeight:800,fontSize:14,cursor:"pointer",flexShrink:0,boxShadow:"2px 2px 0 "+G.yellow}}>+</button>
          </div>
        </div>
        <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
          {categories.map(c=>{
            const cc=catClr(c);
            return(
              <div key={c} style={{display:"flex",alignItems:"center",gap:5,background:cc.bg,borderRadius:99,padding:"5px 5px 5px 12px",border:"1.5px solid "+G.black,boxShadow:"2px 2px 0 "+G.black}}>
                <span style={{fontSize:11,fontWeight:800,color:cc.text}}>{CAT_ICONS[c]||"💰"} {c}</span>
                <button onClick={()=>{setCategories(p=>p.filter(x=>x!==c));setRules(p=>p.filter(r=>r.category!==c));}} style={{background:"rgba(0,0,0,0.15)",border:"none",color:cc.text,cursor:"pointer",borderRadius:"50%",width:18,height:18,display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,flexShrink:0}}>×</button>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
