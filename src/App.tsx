import { useState, useMemo, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import { getImageBase64 } from "./logoUtils";

const SUPABASE_URL = "https://wlisbvcqqjlgzfvbnscp.supabase.co";
const SUPABASE_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6IndsaXNidmNxcWpsZ3pmdmJuc2NwIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzI0Njg5MDIsImV4cCI6MjA4ODA0NDkwMn0.66Ly-QcVzj0rM5DyH6o3NDE-jfPSlPgRuJYyTDMlW4g";

const authApi = async (path: string, opts: any = {}, token?: string) => {
  return fetch(`${SUPABASE_URL}${path}`, {
    ...opts,
    headers: {
      apikey: SUPABASE_KEY,
      "Content-Type": "application/json",
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
      ...(opts.headers || {}),
    },
  });
};

const sbAuth = {
  async signIn(email: string, password: string) {
    const res = await authApi("/auth/v1/token?grant_type=password", { method:"POST", body:JSON.stringify({email,password}) });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error_description || "Error al iniciar sesión");
    return data;
  },
  async signOut(token: string) { await authApi("/auth/v1/logout",{method:"POST"},token); },
  async getProfile(userId: string, token: string) {
    const res = await authApi(`/rest/v1/profiles?id=eq.${userId}&select=*`,{},token);
    return (await res.json())[0] || null;
  },
};

const sbDb = {
  async getReservations(token: string) {
    const res = await authApi("/rest/v1/reservations?select=*&order=created_at.asc",{},token);
    if (!res.ok) throw new Error("Error al cargar");
    return res.json();
  },
  async insert(row: any, token: string) {
    const res = await authApi("/rest/v1/reservations",{method:"POST",body:JSON.stringify(row),headers:{Prefer:"return=representation"}},token);
    if (!res.ok) throw new Error("Error al guardar");
    return (await res.json())[0];
  },
  async remove(id: number, token: string) {
    const res = await authApi(`/rest/v1/reservations?id=eq.${id}`,{method:"DELETE"},token);
    if (!res.ok) throw new Error("Error al eliminar");
  },
};

// ── CONSTANTS ─────────────────────────────────────────────────────────────────
const PROGRAMS: Record<string,{color:string;bg:string;border:string;icon:string;iconBg:string}> = {
  "Química":     {color:"#F472B6",bg:"rgba(244,114,182,0.15)",border:"#F472B6",icon:"⚛️", iconBg:"rgba(244,114,182,0.2)"},
  "Biología":    {color:"#4ADE80",bg:"rgba(74,222,128,0.15)", border:"#4ADE80",icon:"🧬", iconBg:"rgba(74,222,128,0.2)"},
  "Física":      {color:"#60A5FA",bg:"rgba(96,165,250,0.15)", border:"#60A5FA",icon:"🧲", iconBg:"rgba(96,165,250,0.2)"},
  "Matemáticas": {color:"#FB923C",bg:"rgba(251,146,60,0.15)", border:"#FB923C",icon:"π",  iconBg:"rgba(251,146,60,0.2)"},
};

const ROOMS = ["AUDITORIO","1001","1002 Sala Sis","1003 Sala Sis","1004","1005","1006","1007","1008","1009","1010 Sala Sis","1101","1102 Sala Sis","1103 Sala Sis","1104","1105","1106","1107","1108","1109","1110 Sala Sis","SALA ESP. (PISO 4)"];
const DAYS  = ["Lunes","Martes","Miércoles","Jueves","Viernes","Sábado"];
const HOURS = Array.from({length:10},(_,i)=>`${String(i+6).padStart(2,"0")}:00`);
const EMPTY = {program:"",subject:"",teacher:"",day:"Lunes",hour:"",hour_end:"",room:""};

const ROLE_CONFIG: Record<string,{label:string;icon:string;color:string}> = {
  superadmin:{label:"Super Admin", icon:"👑",color:"#818cf8"},
  editor:    {label:"Editor",      icon:"✏️",color:"#4ade80"},
  viewer:    {label:"Solo lectura",icon:"👁️",color:"#60a5fa"},
};

// ── THEME ─────────────────────────────────────────────────────────────────────
// Azul institucional UD: #003087 / acento: #0066CC
const T = {
  udBlue:    "#003087",
  udAccent:  "#0066CC",
  udLight:   "#E8F0FE",
  dark:      "#060C1A",
  dark2:     "#0A1628",
  dark3:     "#0F1E3C",
  border:    "#1A2E52",
  border2:   "#243a6e",
  text:      "#E2E8F0",
  muted:     "#64748b",
  mutedLight:"#94a3b8",
};

const globalStyle = `
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Montserrat:wght@600;700;800&display=swap');
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Inter', system-ui, sans-serif; background: ${T.dark}; color: ${T.text}; }
  ::-webkit-scrollbar { width: 6px; height: 6px; }
  ::-webkit-scrollbar-track { background: ${T.dark2}; }
  ::-webkit-scrollbar-thumb { background: ${T.border2}; border-radius: 3px; }
  ::-webkit-scrollbar-thumb:hover { background: ${T.udAccent}; }
  @media (max-width: 768px) {
    .hide-mobile { display: none !important; }
    .header-actions { gap: 6px !important; }
    .stats-grid { grid-template-columns: repeat(2,1fr) !important; }
    .day-tabs { gap: 4px !important; }
    .day-tab { padding: 5px 10px !important; font-size: 11px !important; }
  }
`;

// ── HELPERS ───────────────────────────────────────────────────────────────────
function getHoursBetween(start:string,end:string):string[]{
  const si=HOURS.indexOf(start),ei=HOURS.indexOf(end);
  if(si===-1||ei===-1||ei<si)return[start];
  return HOURS.slice(si,ei+1);
}
function getEndHourOptions(h:string):string[]{
  const i=HOURS.indexOf(h); return i===-1?[]:HOURS.slice(i);
}

// ── EXPORT ────────────────────────────────────────────────────────────────────
function exportToExcel(data:any[],filters:{program:string;teacher:string}){
  let f=[...data];
  if(filters.program)f=f.filter(r=>r.program===filters.program);
  if(filters.teacher)f=f.filter(r=>r.teacher.toLowerCase().includes(filters.teacher.toLowerCase()));
  const rows=f.map(r=>({"Programa":r.program,"Asignatura":r.subject,"Docente":r.teacher,"Día":r.day,"H. Inicio":r.hour,"H. Fin":r.hour_end||r.hour,"Salón":r.room}));
  const ws=XLSX.utils.json_to_sheet(rows);
  ws["!cols"]=[{wch:14},{wch:24},{wch:26},{wch:12},{wch:10},{wch:10},{wch:20}];
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,"Reservas");
  saveAs(new Blob([XLSX.write(wb,{bookType:"xlsx",type:"array"})],{type:"application/octet-stream"}),`reservas_FCMN_${Date.now()}.xlsx`);
}

async function exportToPDF(data:any[],filters:{program:string;teacher:string}){
  let f=[...data];
  if(filters.program)f=f.filter(r=>r.program===filters.program);
  if(filters.teacher)f=f.filter(r=>r.teacher.toLowerCase().includes(filters.teacher.toLowerCase()));

  // Cargar logos
  const udLogo   = await getImageBase64("/logo-ud.png");
  const fcmnLogo = await getImageBase64("/logo-fcmn.png");

  const doc=new jsPDF({orientation:"landscape"});

  // Franja azul institucional
  doc.setFillColor(0,48,135);
  doc.rect(0,0,297,38,"F");
  doc.setFillColor(0,102,204);
  doc.rect(0,34,297,4,"F");

  // Logos
  doc.addImage(udLogo,   "PNG", 8,  6, 22, 22);
  doc.addImage(fcmnLogo, "PNG", 34, 6, 22, 22);

  // Línea separadora entre logos y texto
  doc.setDrawColor(255,255,255);
  doc.setLineWidth(0.3);
  doc.line(62, 6, 62, 30);

  // Textos institucionales
  doc.setTextColor(255,255,255);
  doc.setFontSize(14);
  doc.setFont("helvetica","bold");
  doc.text("Universidad Distrital Francisco José de Caldas",92,14);
  doc.setFontSize(10);
  doc.setFont("helvetica","normal");
  doc.setTextColor(180,210,255);
  doc.text("Facultad de Ciencias y Matemáticas · Sistema de Gestión de Espacios",92,22);
  doc.setFontSize(8);
  doc.setTextColor(140,180,255);
  doc.text(`Generado: ${new Date().toLocaleDateString("es-CO")} ${new Date().toLocaleTimeString("es-CO")}`,92,29);
  if(filters.program) doc.text(`Programa: ${filters.program}`, 230, 22);

  // Tabla
  const PC:Record<string,[number,number,number]>={
    "Química":[244,114,182],
    "Biología":[74,222,128],
    "Física":[96,165,250],
    "Matemáticas":[251,146,60]
  };

  autoTable(doc,{
    startY:42,
    head:[["Programa","Asignatura","Docente","Día","H. Inicio","H. Fin","Salón"]],
    body:f.map(r=>[r.program,r.subject,r.teacher,r.day,r.hour,r.hour_end||r.hour,r.room]),
    styles:{fontSize:9,cellPadding:4,textColor:[226,232,240]},
    headStyles:{fillColor:[0,48,135],textColor:[255,255,255],fontStyle:"bold"},
    alternateRowStyles:{fillColor:[10,22,50]},
    bodyStyles:{fillColor:[6,12,26]},
    didParseCell:(d)=>{
      if(d.column.index===0&&d.section==="body"){
        const c=PC[d.cell.raw as string];
        if(c)d.cell.styles.textColor=c;
      }
    },
    margin:{left:14,right:14},
  });

  // Footer con logos pequeños
  const n=(doc as any).internal.getNumberOfPages();
  for(let i=1;i<=n;i++){
    doc.setPage(i);
    const h=doc.internal.pageSize.height;
    doc.setFillColor(0,48,135);
    doc.rect(0,h-12,297,12,"F");
    doc.addImage(udLogo,  "PNG", 10, h-11, 8, 8);
    doc.addImage(fcmnLogo,"PNG", 20, h-11, 8, 8);
    doc.setFontSize(7);
    doc.setTextColor(180,210,255);
    doc.text("Universidad Distrital · FCMN · Sistema de Gestión de Espacios", 32, h-5);
    doc.text(`Página ${i} de ${n} · Total: ${f.length} reservas`, 230, h-5);
  }

  doc.save(`Reporte_FCMN_${Date.now()}.pdf`);
}

// ── UD LOGO SVG ───────────────────────────────────────────────────────────────
const UDLogo = () => (
  <div style={{display:"flex",alignItems:"center",gap:8,height:65}}>
    <img 
      src="/logo-ud.png" 
      alt="Universidad Distrital"
      style={{height:65,width:"auto",objectFit:"contain"}}
    />
  </div>
);

const FCMNLogo = () => (
  <div style={{display:"flex",alignItems:"center",gap:8,height:45}}>
    <img 
      src="/logo-fcmn.png" 
      alt="FCMN"
      style={{height:45,width:"auto",objectFit:"contain"}}
    />
  </div>
);

// ── STYLES ────────────────────────────────────────────────────────────────────
const S: Record<string,any> = {
  page:      {minHeight:"100vh",background:T.dark,fontFamily:"'Inter',system-ui,sans-serif",color:T.text},
  hdr:       {background:`linear-gradient(135deg,${T.dark3},${T.dark2})`,borderBottom:`1px solid ${T.border}`,padding:"10px 20px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:50,backdropFilter:"blur(10px)"},
  addBtn:    {background:`linear-gradient(135deg,${T.udBlue},${T.udAccent})`,color:"#fff",border:"none",borderRadius:8,padding:"8px 16px",fontSize:13,fontWeight:600,cursor:"pointer",display:"flex",alignItems:"center",gap:6,boxShadow:`0 4px 15px rgba(0,102,204,0.3)`},
  outlineBtn:{background:"transparent",border:`1px solid ${T.border}`,color:T.mutedLight,borderRadius:8,padding:"7px 12px",fontSize:12,cursor:"pointer"},
  sCard:     {background:`linear-gradient(135deg,${T.dark3},${T.dark2})`,borderRadius:12,border:`1px solid ${T.border}`,padding:"16px 18px",display:"flex",alignItems:"center",gap:12,transition:"transform .2s,box-shadow .2s"},
  gridWrap:  {background:T.dark2,borderRadius:12,border:`1px solid ${T.border}`,overflow:"hidden"},
  th:        {color:T.muted,fontWeight:600,padding:"8px 6px",borderRight:`1px solid ${T.border}`,borderBottom:`1px solid ${T.border}`,textAlign:"center",fontSize:10,minWidth:98,background:T.dark3},
  hourTd:    {position:"sticky",left:0,zIndex:10,background:T.dark2,color:T.mutedLight,fontFamily:"monospace",fontWeight:700,padding:"4px 10px",borderRight:`1px solid ${T.border}`,borderBottom:`1px solid ${T.border}`,textAlign:"center",fontSize:11,width:58},
  cell:      {borderRight:`1px solid ${T.border}`,borderBottom:`1px solid ${T.border}`,padding:2,height:56,verticalAlign:"top"},
  overlay:   {position:"fixed",inset:0,zIndex:100,display:"flex",alignItems:"center",justifyContent:"center",padding:16,background:"rgba(0,0,0,0.85)",backdropFilter:"blur(8px)"},
  mBox:      {background:`linear-gradient(135deg,${T.dark3},${T.dark2})`,borderRadius:16,border:`1px solid ${T.border2}`,width:"100%",maxWidth:480,boxShadow:`0 30px 60px rgba(0,0,0,0.8),0 0 0 1px ${T.border}`,maxHeight:"90vh",overflowY:"auto"},
  inp:       {width:"100%",background:T.dark3,border:`1px solid ${T.border2}`,color:T.text,borderRadius:8,padding:"9px 12px",fontSize:13,outline:"none",boxSizing:"border-box",transition:"border-color .2s"},
  sel:       {width:"100%",background:T.dark3,border:`1px solid ${T.border2}`,color:T.text,borderRadius:8,padding:"9px 12px",fontSize:13,outline:"none"},
  lbl:       {display:"block",fontSize:11,fontWeight:500,color:T.muted,marginBottom:5,letterSpacing:"0.05em",textTransform:"uppercase" as const},
  saveBtn:   {flex:1,padding:"11px",borderRadius:8,border:"none",color:"#fff",background:`linear-gradient(135deg,${T.udBlue},${T.udAccent})`,fontSize:13,fontWeight:600,cursor:"pointer",boxShadow:`0 4px 15px rgba(0,102,204,0.3)`},
  cancelBtn: {flex:1,padding:"11px",borderRadius:8,border:`1px solid ${T.border2}`,color:T.mutedLight,background:"transparent",fontSize:13,fontWeight:500,cursor:"pointer"},
  dayBtn:    (a:boolean)=>({padding:"7px 16px",borderRadius:8,fontSize:12,fontWeight:500,cursor:"pointer",border:a?"none":`1px solid ${T.border}`,background:a?`linear-gradient(135deg,${T.udBlue},${T.udAccent})`:T.dark3,color:a?"#fff":T.mutedLight,transition:"all .15s",boxShadow:a?`0 4px 12px rgba(0,102,204,0.3)`:"none"}),
};

// ── EXPORT MODAL ──────────────────────────────────────────────────────────────
function ExportModal({reservations,onClose}:{reservations:any[];onClose:()=>void}){
  const [fp,setFp]=useState("");
  const [ft,setFt]=useState("");
  const filtered=useMemo(()=>{
    let d=[...reservations];
    if(fp)d=d.filter(r=>r.program===fp);
    if(ft)d=d.filter(r=>r.teacher.toLowerCase().includes(ft.toLowerCase()));
    return d;
  },[reservations,fp,ft]);
  const teachers=useMemo(()=>[...new Set(reservations.map(r=>r.teacher))].sort(),[reservations]);
  return(
    <div style={S.overlay} onClick={e=>{if(e.target===e.currentTarget)onClose();}}>
      <div style={{...S.mBox,maxWidth:460}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"16px 22px",borderBottom:`1px solid ${T.border}`}}>
          <div>
            <div style={{fontSize:15,fontWeight:700,color:"#fff",fontFamily:"Montserrat,sans-serif"}}>📊 Exportar Reporte</div>
            <div style={{fontSize:11,color:T.muted,marginTop:2}}>{filtered.length} reserva(s) seleccionadas</div>
          </div>
          <button onClick={onClose} style={{background:"transparent",border:"none",color:T.muted,fontSize:20,cursor:"pointer"}}>✕</button>
        </div>
        <div style={{padding:22,display:"flex",flexDirection:"column",gap:16}}>
          <div>
            <label style={S.lbl}>Filtrar por Programa</label>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
              <button onClick={()=>setFp("")} style={{padding:"8px 10px",borderRadius:8,border:`1px solid ${!fp?T.udAccent:T.border2}`,background:!fp?`rgba(0,102,204,0.15)`:"transparent",color:!fp?"#60a5fa":T.muted,fontSize:12,cursor:"pointer",fontWeight:!fp?600:400}}>
                Todos
              </button>
              {Object.entries(PROGRAMS).map(([prog,{color,bg,icon}])=>(
                <button key={prog} onClick={()=>setFp(prog)}
                  style={{display:"flex",alignItems:"center",gap:6,padding:"8px 10px",borderRadius:8,border:`1px solid ${fp===prog?color:T.border2}`,background:fp===prog?bg:"transparent",color:fp===prog?color:T.muted,fontSize:12,cursor:"pointer"}}>
                  <span>{icon}</span>{prog}
                </button>
              ))}
            </div>
          </div>
          <div>
            <label style={S.lbl}>Filtrar por Docente</label>
            <select style={S.sel} value={ft} onChange={e=>setFt(e.target.value)}>
              <option value="">Todos los docentes</option>
              {teachers.map(t=><option key={t}>{t}</option>)}
            </select>
          </div>
          <div style={{background:T.dark,borderRadius:10,padding:14,border:`1px solid ${T.border}`}}>
            <div style={{fontSize:11,color:T.muted,marginBottom:10,fontWeight:600,textTransform:"uppercase",letterSpacing:"0.05em"}}>Vista previa</div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(2,1fr)",gap:8}}>
              {Object.entries(PROGRAMS).map(([prog,{color,icon}])=>{
                const n=filtered.filter(r=>r.program===prog).length;
                return(
                  <div key={prog} style={{display:"flex",alignItems:"center",gap:6,fontSize:12}}>
                    <span style={{fontSize:14}}>{icon}</span>
                    <span style={{color:T.mutedLight}}>{prog}:</span>
                    <span style={{color:"#fff",fontWeight:700}}>{n}</span>
                  </div>
                );
              })}
            </div>
            <div style={{marginTop:10,paddingTop:10,borderTop:`1px solid ${T.border}`,fontSize:12,color:T.mutedLight,display:"flex",justifyContent:"space-between"}}>
              <span>Total reservas:</span>
              <span style={{color:"#fff",fontWeight:700}}>{filtered.length}</span>
            </div>
          </div>
          {filtered.length===0&&<div style={{background:"rgba(239,68,68,0.1)",border:"1px solid rgba(239,68,68,0.3)",color:"#f87171",fontSize:13,padding:"10px 12px",borderRadius:8,textAlign:"center"}}>⚠ Sin resultados con los filtros actuales</div>}
        </div>
        <div style={{padding:"0 22px 22px",display:"flex",gap:10}}>
          <button onClick={onClose} style={S.cancelBtn}>Cancelar</button>
          <button disabled={filtered.length===0} onClick={()=>{exportToExcel(filtered,{program:fp,teacher:ft});onClose();}}
            style={{flex:1,padding:"11px",borderRadius:8,border:"none",color:"#fff",background:"linear-gradient(135deg,#059669,#10b981)",fontSize:13,fontWeight:600,cursor:filtered.length===0?"not-allowed":"pointer",opacity:filtered.length===0?0.5:1}}>
            📗 Excel
          </button>
          <button disabled={filtered.length===0} onClick={()=>{exportToPDF(filtered,{program:fp,teacher:ft});onClose();}}
            style={{flex:1,padding:"11px",borderRadius:8,border:"none",color:"#fff",background:"linear-gradient(135deg,#dc2626,#ef4444)",fontSize:13,fontWeight:600,cursor:filtered.length===0?"not-allowed":"pointer",opacity:filtered.length===0?0.5:1}}>
            📕 PDF
          </button>
        </div>
      </div>
    </div>
  );
}

// ── SEARCH MODAL ──────────────────────────────────────────────────────────────
function SearchModal({reservations,query,onClose,onJump}:{reservations:any[];query:string;onClose:()=>void;onJump:(day:string)=>void;}){
  const q=query.toLowerCase().trim();
  const results=useMemo(()=>{
    if(!q)return[];
    return reservations.filter(r=>r.teacher.toLowerCase().includes(q)||r.subject.toLowerCase().includes(q)||r.room.toLowerCase().includes(q)||r.program.toLowerCase().includes(q));
  },[reservations,q]);
  return(
    <div style={S.overlay} onClick={e=>{if(e.target===e.currentTarget)onClose();}}>
      <div style={{...S.mBox,maxWidth:520}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"16px 22px",borderBottom:`1px solid ${T.border}`}}>
          <div>
            <div style={{fontSize:15,fontWeight:700,color:"#fff",fontFamily:"Montserrat,sans-serif"}}>🔍 Resultados de búsqueda</div>
            <div style={{fontSize:11,color:T.muted,marginTop:2}}>{results.length} resultado{results.length!==1?"s":""} para "<span style={{color:"#60a5fa"}}>{query}</span>"</div>
          </div>
          <button onClick={onClose} style={{background:"transparent",border:"none",color:T.muted,fontSize:20,cursor:"pointer"}}>✕</button>
        </div>
        <div style={{padding:16,maxHeight:460,overflowY:"auto"}}>
          {results.length===0?(
            <div style={{textAlign:"center",padding:40,color:T.muted}}>
              <div style={{fontSize:40,marginBottom:12}}>🔎</div>
              <div style={{fontSize:14}}>Sin resultados para "<b style={{color:T.mutedLight}}>{query}</b>"</div>
            </div>
          ):(
            <div style={{display:"flex",flexDirection:"column",gap:8}}>
              {results.map(r=>{
                const prog=PROGRAMS[r.program];
                return(
                  <div key={r.id} onClick={()=>{onJump(r.day);onClose();}}
                    style={{background:T.dark3,borderRadius:10,padding:"12px 14px",border:`1px solid ${prog.border}25`,borderLeft:`3px solid ${prog.border}`,cursor:"pointer",transition:"all .15s"}}
                    onMouseEnter={e=>(e.currentTarget as HTMLElement).style.background=T.dark2}
                    onMouseLeave={e=>(e.currentTarget as HTMLElement).style.background=T.dark3}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:6}}>
                      <div style={{display:"flex",alignItems:"center",gap:6}}>
                        <span style={{fontSize:16}}>{prog.icon}</span>
                        <span style={{fontSize:11,color:prog.color,fontWeight:600}}>{r.program}</span>
                      </div>
                      <span style={{fontSize:10,color:T.muted,background:T.dark,padding:"2px 8px",borderRadius:99}}>
                        {r.day} · {r.hour}{r.hour_end&&r.hour_end!==r.hour?` → ${r.hour_end}`:""}
                      </span>
                    </div>
                    <div style={{fontSize:13,fontWeight:600,color:"#f1f5f9",marginBottom:4}}>{r.subject}</div>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
                      <span style={{fontSize:11,color:T.mutedLight}}>👤 {r.teacher}</span>
                      <span style={{fontSize:11,color:T.muted}}>📍 {r.room}</span>
                    </div>
                    <div style={{fontSize:10,color:"#4ade80",marginTop:4}}>→ Clic para ir al día</div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

// ── LOGIN ─────────────────────────────────────────────────────────────────────
function LoginScreen({onLogin}:{onLogin:(s:any,p:any)=>void}){
  const [email,setEmail]=useState("");
  const [password,setPassword]=useState("");
  const [loading,setLoading]=useState(false);
  const [error,setError]=useState("");

  const handle=async()=>{
    if(!email||!password){setError("Ingresa tu correo y contraseña.");return;}
    try{
      setLoading(true);setError("");
      const session=await sbAuth.signIn(email,password);
      const profile=await sbAuth.getProfile(session.user.id,session.access_token);
      onLogin(session,profile);
    }catch(e:any){setError(e.message||"Correo o contraseña incorrectos.");}
    finally{setLoading(false);}
  };

  return(
    <div style={{
      minHeight:"100vh",
      display:"flex",alignItems:"center",justifyContent:"center",
      fontFamily:"'Inter',system-ui,sans-serif",
      position:"relative",overflow:"hidden",
      background:`linear-gradient(135deg,${T.dark} 0%,#0a1628 50%,#0d1f3c 100%)`,
    }}>
      {/* Animated background elements */}
      <div style={{position:"absolute",inset:0,overflow:"hidden",pointerEvents:"none"}}>
        {/* Math formulas background */}
        {["∫","∑","π","∞","√","Δ","∇","λ","σ","α","β","γ","⚛","🧬"].map((sym,i)=>(
          <div key={i} style={{
            position:"absolute",
            left:`${(i*7.3)%100}%`,
            top:`${(i*11.7)%100}%`,
            fontSize:`${20+i%3*10}px`,
            color:`rgba(0,102,204,${0.05+i%3*0.04})`,
            fontFamily:"serif",
            transform:`rotate(${i*25}deg)`,
            userSelect:"none",
          }}>{sym}</div>
        ))}
        {/* Gradient orbs */}
        <div style={{position:"absolute",width:400,height:400,borderRadius:"50%",background:`radial-gradient(circle,rgba(0,48,135,0.3),transparent)`,top:"-10%",left:"-5%",filter:"blur(40px)"}}/>
        <div style={{position:"absolute",width:300,height:300,borderRadius:"50%",background:`radial-gradient(circle,rgba(0,102,204,0.2),transparent)`,bottom:"0",right:"10%",filter:"blur(40px)"}}/>
        <div style={{position:"absolute",width:200,height:200,borderRadius:"50%",background:`radial-gradient(circle,rgba(96,165,250,0.1),transparent)`,top:"40%",right:"30%",filter:"blur(30px)"}}/>
      </div>

      <div style={{width:"100%",maxWidth:420,padding:16,position:"relative",zIndex:1}}>
        {/* Logos */}
        <div style={{display:"flex",alignItems:"center",justifyContent:"center",gap:16,marginBottom:32}}>
          <UDLogo/>
          <div style={{width:1,height:40,background:T.border2}}/>
          <FCMNLogo/>
        </div>

        {/* Glassmorphism card */}
        <div style={{
          background:"rgba(10,22,40,0.7)",
          backdropFilter:"blur(20px)",
          WebkitBackdropFilter:"blur(20px)",
          borderRadius:20,
          border:`1px solid rgba(0,102,204,0.3)`,
          padding:32,
          boxShadow:`0 25px 50px rgba(0,0,0,0.5),0 0 0 1px rgba(255,255,255,0.05),inset 0 1px 0 rgba(255,255,255,0.1)`,
        }}>
          <div style={{textAlign:"center",marginBottom:28}}>
            <div style={{fontSize:13,fontWeight:600,color:"#60a5fa",letterSpacing:"0.15em",textTransform:"uppercase" as const,fontFamily:"Montserrat,sans-serif"}}>
              Sistema de Gestión de Espacios
            </div>
            <h1 style={{fontSize:24,fontWeight:800,color:"#fff",marginTop:6,fontFamily:"Montserrat,sans-serif",lineHeight:1.2}}>
              Bienvenido
            </h1>
            <p style={{fontSize:13,color:T.muted,marginTop:4}}>Ingresa con tu correo institucional</p>
          </div>

          <div style={{marginBottom:16}}>
            <label style={S.lbl}>Correo electrónico</label>
            <input style={{...S.inp,background:"rgba(15,30,60,0.8)"}} type="email" placeholder="usuario@udistrital.edu.co"
              value={email} onChange={e=>setEmail(e.target.value)} onKeyDown={e=>e.key==="Enter"&&handle()}/>
          </div>
          <div style={{marginBottom:20}}>
            <label style={S.lbl}>Contraseña</label>
            <input style={{...S.inp,background:"rgba(15,30,60,0.8)"}} type="password" placeholder="••••••••"
              value={password} onChange={e=>setPassword(e.target.value)} onKeyDown={e=>e.key==="Enter"&&handle()}/>
          </div>

          {error&&(
            <div style={{background:"rgba(239,68,68,0.12)",border:"1px solid rgba(239,68,68,0.3)",color:"#f87171",fontSize:13,padding:"10px 12px",borderRadius:8,marginBottom:16,display:"flex",gap:8}}>
              <span>⚠</span><span>{error}</span>
            </div>
          )}

          <button onClick={handle} disabled={loading}
            style={{...S.saveBtn,width:"100%",padding:"13px",fontSize:14,opacity:loading?0.8:1,borderRadius:10,letterSpacing:"0.03em"}}>
            {loading?"Verificando credenciales…":"Ingresar al Sistema"}
          </button>

          <div style={{marginTop:20,padding:"14px 16px",background:"rgba(0,48,135,0.2)",borderRadius:10,border:`1px solid rgba(0,102,204,0.2)`,fontSize:11,color:T.muted,lineHeight:1.8}}>
            <div style={{color:T.mutedLight,fontWeight:600,marginBottom:4,fontSize:12}}>Niveles de acceso:</div>
            <div>👑 <b style={{color:"#818cf8"}}>Super Admin</b> — Ver, crear y eliminar reservas</div>
            <div>✏️ <b style={{color:"#4ade80"}}>Editor</b> — Ver y crear reservas</div>
            <div>👁️ <b style={{color:"#60a5fa"}}>Viewer</b> — Solo lectura del horario</div>
          </div>
        </div>

        <div style={{textAlign:"center",marginTop:16,fontSize:11,color:T.muted}}>
          © {new Date().getFullYear()} Universidad Distrital · FCMN · Todos los derechos reservados
        </div>
      </div>
    </div>
  );
}

// ── MAIN APP ──────────────────────────────────────────────────────────────────
export default function App(){
  const [session,setSession]=useState<any>(null);
  const [profile,setProfile]=useState<any>(null);
  const [reservations,setReservations]=useState<any[]>([]);
  const [selDay,setSelDay]=useState("Lunes");
  const [modal,setModal]=useState(false);
  const [exportModal,setExportModal]=useState(false);
  const [searchQuery,setSearchQuery]=useState("");
  const [searchOpen,setSearchOpen]=useState(false);
  const [form,setForm]=useState(EMPTY);
  const [err,setErr]=useState("");
  const [toast,setToast]=useState({msg:"",type:"ok"});
  const [hovered,setHovered]=useState<number|null>(null);
  const [loading,setLoading]=useState(false);
  const [saving,setSaving]=useState(false);

  const role=profile?.role||"viewer";
  const isSuperAdmin=role==="superadmin";
  const isEditor=role==="editor";
  const canCreate=isSuperAdmin||isEditor;
  const canDelete=isSuperAdmin;
  const roleInfo=ROLE_CONFIG[role]||ROLE_CONFIG.viewer;

  const showToast=(msg:string,type="ok")=>{
    setToast({msg,type});
    setTimeout(()=>setToast({msg:"",type:"ok"}),3000);
  };

  const handleLogin=(sess:any,prof:any)=>{setSession(sess);setProfile(prof);};
  const handleLogout=async()=>{
    if(session)await sbAuth.signOut(session.access_token);
    setSession(null);setProfile(null);setReservations([]);
  };

  const load=useCallback(async()=>{
    if(!session)return;
    try{setLoading(true);setReservations(await sbDb.getReservations(session.access_token));}
    catch{showToast("Error al cargar reservas","err");}
    finally{setLoading(false);}
  },[session]);

  useEffect(()=>{load();},[load]);

  const highlightedIds=useMemo(()=>{
    if(!searchQuery.trim())return new Set<number>();
    const q=searchQuery.toLowerCase();
    return new Set(reservations.filter(r=>r.teacher.toLowerCase().includes(q)||r.subject.toLowerCase().includes(q)||r.room.toLowerCase().includes(q)||r.program.toLowerCase().includes(q)).map(r=>r.id));
  },[reservations,searchQuery]);

  const resMap=useMemo(()=>{
    const m:Record<string,any>={};
    reservations.forEach(r=>{getHoursBetween(r.hour,r.hour_end||r.hour).forEach(h=>{m[`${r.day}|${h}|${r.room}`]=r;});});
    return m;
  },[reservations]);

  const firstHourMap=useMemo(()=>{
    const m:Record<number,string>={};
    reservations.forEach(r=>{m[r.id]=r.hour;});
    return m;
  },[reservations]);

  const openModal=(room="",hour="")=>{setForm({...EMPTY,day:selDay,room,hour,hour_end:hour});setErr("");setModal(true);};
  const closeModal=()=>{setModal(false);setErr("");};
  const upd=(p:any)=>setForm(f=>({...f,...p}));

  const save=async()=>{
    const{program,subject,teacher,day,hour,hour_end,room}=form;
    if(!program||!subject||!teacher||!hour||!hour_end||!room){setErr("Todos los campos son obligatorios.");return;}
    const blockHours=getHoursBetween(hour,hour_end);
    for(const h of blockHours){
      if(resMap[`${day}|${h}|${room}`]){setErr(`El salón "${room}" ya está ocupado el ${day} a las ${h}.`);return;}
      const clash=reservations.find(r=>{const rH=getHoursBetween(r.hour,r.hour_end||r.hour);return r.day===day&&rH.includes(h)&&r.teacher.trim().toLowerCase()===teacher.trim().toLowerCase();});
      if(clash){setErr(`"${teacher}" ya tiene clase en ${clash.room} a las ${h}.`);return;}
    }
    try{
      setSaving(true);
      const saved=await sbDb.insert({program,subject,teacher,day,hour,hour_end,room},session.access_token);
      setReservations(p=>[...p,saved]);
      showToast(`✓ Reserva guardada · ${blockHours.length} bloque${blockHours.length>1?"s":""}`);
      closeModal();
    }catch{setErr("Error al guardar. Verifica tu conexión.");}
    finally{setSaving(false);}
  };

  const del=async(id:number)=>{
    try{await sbDb.remove(id,session.access_token);setReservations(p=>p.filter(r=>r.id!==id));showToast("Reserva eliminada","warn");}
    catch{showToast("Error al eliminar","err");}
  };

  if(!session)return(
    <>
      <style>{globalStyle}</style>
      <LoginScreen onLogin={handleLogin}/>
    </>
  );

  const isSearchActive=searchQuery.trim().length>0;

  return(
    <>
      <style>{globalStyle}</style>
      <div style={S.page}>

        {/* HEADER */}
        <header style={S.hdr}>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            <UDLogo/>
            <div style={{width:1,height:36,background:T.border2}} className="hide-mobile"/>
            <FCMNLogo/>
            <div style={{width:1,height:36,background:T.border2}} className="hide-mobile"/>
            <div className="hide-mobile">
              <div style={{fontSize:11,fontWeight:600,color:T.mutedLight,fontFamily:"Montserrat,sans-serif"}}>Gestión de Espacios</div>
              <div style={{fontSize:10,color:T.muted}}>Sistema de Reservas Académicas</div>
            </div>
          </div>

          <div style={{display:"flex",alignItems:"center",gap:8}} className="header-actions">
            {/* Search */}
            <div style={{position:"relative"}} className="hide-mobile">
              <input type="text" placeholder="🔍 Buscar docente, asignatura…"
                value={searchQuery} onChange={e=>setSearchQuery(e.target.value)}
                onKeyDown={e=>{if(e.key==="Enter"&&searchQuery.trim())setSearchOpen(true);}}
                style={{background:T.dark3,border:`1px solid ${isSearchActive?T.udAccent:T.border2}`,color:T.text,borderRadius:8,padding:"7px 32px 7px 12px",fontSize:12,outline:"none",width:240,transition:"border-color .2s"}}/>
              {searchQuery&&(
                <button onClick={()=>setSearchQuery("")} style={{position:"absolute",right:8,top:"50%",transform:"translateY(-50%)",background:"transparent",border:"none",color:T.muted,cursor:"pointer",fontSize:14}}>✕</button>
              )}
            </div>

            {/* DB status */}
            <div style={{display:"flex",alignItems:"center",gap:5,fontSize:11,color:loading?"#f59e0b":"#4ade80"}} className="hide-mobile">
              <span style={{width:7,height:7,borderRadius:"50%",background:loading?"#f59e0b":"#4ade80",boxShadow:`0 0 6px ${loading?"#f59e0b":"#4ade80"}`,display:"inline-block"}}/>
              {loading?"Sync…":"Online"}
            </div>

            {/* Toast */}
            {toast.msg&&(
              <span style={{fontSize:12,padding:"6px 12px",borderRadius:8,
                color:toast.type==="err"?"#f87171":toast.type==="warn"?"#fb923c":"#4ade80",
                background:toast.type==="err"?"rgba(248,113,113,0.1)":toast.type==="warn"?"rgba(251,146,60,0.1)":"rgba(74,222,128,0.1)",
                border:`1px solid ${toast.type==="err"?"rgba(248,113,113,0.25)":toast.type==="warn"?"rgba(251,146,60,0.25)":"rgba(74,222,128,0.25)"}`}}>
                {toast.msg}
              </span>
            )}

            {/* User badge */}
            <div style={{display:"flex",alignItems:"center",gap:8,background:T.dark3,borderRadius:8,padding:"6px 12px",border:`1px solid ${T.border}`}}>
              <div style={{width:28,height:28,borderRadius:"50%",background:`linear-gradient(135deg,${T.udBlue},${T.udAccent})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:14}}>
                {roleInfo.icon}
              </div>
              <div className="hide-mobile">
                <div style={{fontSize:11,color:"#f1f5f9",fontWeight:600}}>{profile?.email?.split("@")[0]}</div>
                <div style={{fontSize:10,color:roleInfo.color}}>{roleInfo.label}</div>
              </div>
            </div>

            <button style={S.outlineBtn} onClick={()=>setExportModal(true)} className="hide-mobile">📊 Exportar</button>
            {canCreate&&(
              <button style={S.addBtn} onClick={()=>openModal()}>
                <span style={{fontSize:16,lineHeight:1}}>＋</span>
                <span className="hide-mobile">Nueva Reserva</span>
              </button>
            )}
            <button onClick={handleLogout} style={S.outlineBtn}>Salir</button>
          </div>
        </header>

        <div style={{padding:"16px 20px"}}>

          {/* Search banner */}
          {isSearchActive&&(
            <div style={{background:"rgba(0,102,204,0.1)",border:`1px solid rgba(0,102,204,0.3)`,borderRadius:10,padding:"10px 16px",marginBottom:16,fontSize:13,color:"#93c5fd",display:"flex",alignItems:"center",justifyContent:"space-between"}}>
              <span>🔍 "<b>{searchQuery}</b>" — <b style={{color:"#60a5fa"}}>{highlightedIds.size}</b> resultado{highlightedIds.size!==1?"s":""}</span>
              <div style={{display:"flex",gap:8}}>
                <button onClick={()=>setSearchOpen(true)} style={{background:"rgba(0,102,204,0.2)",border:`1px solid rgba(0,102,204,0.4)`,color:"#60a5fa",borderRadius:6,padding:"4px 10px",fontSize:11,cursor:"pointer"}}>Ver lista</button>
                <button onClick={()=>setSearchQuery("")} style={{background:"transparent",border:"none",color:T.muted,cursor:"pointer"}}>✕</button>
              </div>
            </div>
          )}

          {/* STATS */}
          <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:20}} className="stats-grid">
            {Object.entries(PROGRAMS).map(([prog,{color,icon,iconBg}])=>{
              const n=reservations.filter(r=>r.program===prog).length;
              return(
                <div key={prog} style={{...S.sCard,cursor:"default"}}
                  onMouseEnter={e=>{(e.currentTarget as HTMLElement).style.transform="translateY(-2px)";(e.currentTarget as HTMLElement).style.boxShadow=`0 8px 25px rgba(0,0,0,0.3)`;}}
                  onMouseLeave={e=>{(e.currentTarget as HTMLElement).style.transform="translateY(0)";(e.currentTarget as HTMLElement).style.boxShadow="none";}}>
                  <div style={{width:42,height:42,borderRadius:10,background:iconBg,display:"flex",alignItems:"center",justifyContent:"center",fontSize:22,flexShrink:0,border:`1px solid ${color}30`}}>
                    {icon}
                  </div>
                  <div>
                    <div style={{fontSize:11,color:T.muted,fontWeight:500}}>{prog}</div>
                    <div style={{fontSize:26,fontWeight:800,color:"#fff",lineHeight:1.1,fontFamily:"Montserrat,sans-serif"}}>{n}</div>
                    <div style={{fontSize:10,color:color}}>reserva{n!==1?"s":""}</div>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Role banners */}
          {!canCreate&&(
            <div style={{background:`rgba(0,102,204,0.08)`,border:`1px solid rgba(0,102,204,0.2)`,borderRadius:10,padding:"10px 16px",marginBottom:16,fontSize:13,color:"#93c5fd",display:"flex",gap:8}}>
              👁️ Estás en <b>modo lectura</b>. Contacta al administrador para obtener acceso de edición.
            </div>
          )}
          {isEditor&&(
            <div style={{background:"rgba(74,222,128,0.06)",border:"1px solid rgba(74,222,128,0.18)",borderRadius:10,padding:"10px 16px",marginBottom:16,fontSize:13,color:"#86efac",display:"flex",gap:8}}>
              ✏️ Puedes <b>crear reservas</b> en espacios libres. Solo el Super Admin puede eliminar.
            </div>
          )}

          {/* DAY TABS */}
          <div style={{display:"flex",gap:8,marginBottom:16,flexWrap:"wrap"}} className="day-tabs">
            {DAYS.map(d=>{
              const n=reservations.filter(r=>r.day===d).length;
              const nh=isSearchActive?reservations.filter(r=>r.day===d&&highlightedIds.has(r.id)).length:0;
              return(
                <button key={d} style={S.dayBtn(selDay===d)} onClick={()=>setSelDay(d)} className="day-tab">
                  {d}
                  {n>0&&<span style={{marginLeft:5,fontSize:10,background:"rgba(255,255,255,0.2)",borderRadius:99,padding:"1px 6px"}}>{n}</span>}
                  {isSearchActive&&nh>0&&<span style={{marginLeft:4,fontSize:10,background:"rgba(0,102,204,0.4)",borderRadius:99,padding:"1px 5px",color:"#bfdbfe"}}>🔍{nh}</span>}
                </button>
              );
            })}
          </div>

          {/* GRID */}
          {loading?(
            <div style={{...S.gridWrap,padding:60,textAlign:"center"}}>
              <div style={{fontSize:40,marginBottom:16}}>⚛️</div>
              <div style={{color:T.muted,fontSize:14,fontFamily:"Montserrat,sans-serif"}}>Cargando reservas desde Supabase…</div>
            </div>
          ):(
            <div style={S.gridWrap}>
              <div style={{padding:"12px 18px",borderBottom:`1px solid ${T.border}`,display:"flex",alignItems:"center",justifyContent:"space-between",background:`linear-gradient(135deg,${T.dark3},${T.dark2})`}}>
                <div>
                  <div style={{fontSize:14,fontWeight:700,color:"#fff",fontFamily:"Montserrat,sans-serif"}}>{selDay} — 06:00 a 16:00</div>
                  <div style={{fontSize:11,color:T.muted,marginTop:2}}>
                    {reservations.filter(r=>r.day===selDay).length} reserva(s)
                    {isSuperAdmin&&" · Clic en celda vacía · Hover para eliminar"}
                    {isEditor&&" · Clic en celda vacía para reservar"}
                    {!canCreate&&" · Modo solo lectura"}
                  </div>
                </div>
                <div style={{display:"flex",gap:14,flexWrap:"wrap"}}>
                  {Object.entries(PROGRAMS).map(([prog,{color,icon}])=>(
                    <span key={prog} style={{display:"flex",alignItems:"center",gap:4,fontSize:11,color:T.muted}}>
                      <span>{icon}</span><span style={{color}}>{prog}</span>
                    </span>
                  ))}
                </div>
              </div>
              <div style={{overflowX:"auto"}}>
                <table style={{borderCollapse:"collapse",minWidth:ROOMS.length*100+70}}>
                  <thead>
                    <tr>
                      <th style={{...S.th,position:"sticky",left:0,zIndex:10,textAlign:"left",paddingLeft:10,width:58}}>Hora</th>
                      {ROOMS.map(room=>(
                        <th key={room} style={S.th}>
                          <span style={{display:"block",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",maxWidth:90}} title={room}>{room}</span>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {HOURS.map(hour=>(
                      <tr key={hour} style={{background:T.dark2}}>
                        <td style={S.hourTd}>{hour}</td>
                        {ROOMS.map(room=>{
                          const res=resMap[`${selDay}|${hour}|${room}`];
                          const prog=res?PROGRAMS[res.program]:null;
                          const isFirst=res&&firstHourMap[res.id]===hour;
                          const isContinuation=res&&!isFirst;
                          const isHighlighted=res&&highlightedIds.has(res.id);
                          const isDimmed=isSearchActive&&res&&!isHighlighted;
                          return(
                            <td key={room} style={S.cell}>
                              {res?(
                                <div
                                  onMouseEnter={()=>canDelete&&isFirst&&setHovered(res.id)}
                                  onMouseLeave={()=>setHovered(null)}
                                  style={{
                                    height:"100%",borderRadius:5,padding:"3px 6px",
                                    display:"flex",flexDirection:"column",justifyContent:"center",
                                    background:prog!.bg,
                                    borderLeft:`3px solid ${prog!.border}`,
                                    borderTop:isContinuation?`1px dashed ${prog!.border}25`:"none",
                                    position:"relative",cursor:"default",
                                    opacity:isDimmed?0.2:isContinuation?0.65:1,
                                    boxShadow:isHighlighted&&isFirst?`0 0 0 2px ${prog!.color},inset 0 0 10px ${prog!.color}15`:"none",
                                    transition:"opacity .2s,box-shadow .2s",
                                  }}>
                                  {isFirst&&(
                                    <>
                                      <div style={{fontWeight:700,fontSize:10,color:"#f1f5f9",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",display:"flex",alignItems:"center",gap:3}}>
                                        <span style={{fontSize:9}}>{prog!.icon}</span>
                                        <span title={res.subject}>{res.subject}</span>
                                      </div>
                                      <div style={{fontSize:10,color:"#cbd5e1",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}} title={res.teacher}>{res.teacher}</div>
                                      {res.hour_end&&res.hour_end!==res.hour&&(
                                        <div style={{fontSize:9,color:prog!.color}}>⏱ {res.hour}–{res.hour_end}</div>
                                      )}
                                    </>
                                  )}
                                  {isContinuation&&<div style={{fontSize:9,color:prog!.color,textAlign:"center"}}>┃</div>}
                                  {canDelete&&isFirst&&hovered===res.id&&(
                                    <button onClick={()=>del(res.id)}
                                      style={{position:"absolute",top:2,right:2,color:"#f87171",background:"rgba(6,8,24,0.9)",border:"none",borderRadius:4,padding:"0 4px",fontSize:10,fontWeight:700,cursor:"pointer",lineHeight:"16px"}}>✕</button>
                                  )}
                                </div>
                              ):canCreate?(
                                <div onClick={()=>openModal(room,hour)}
                                  style={{height:"100%",borderRadius:5,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",transition:"all .15s"}}
                                  onMouseEnter={e=>{(e.currentTarget as HTMLElement).style.background=`rgba(0,102,204,0.12)`;(e.currentTarget as HTMLElement).style.outline=`1px dashed rgba(0,102,204,0.4)`;}}
                                  onMouseLeave={e=>{(e.currentTarget as HTMLElement).style.background="transparent";(e.currentTarget as HTMLElement).style.outline="none";}}>
                                  <span style={{color:"rgba(0,102,204,0.3)",fontSize:18}}>+</span>
                                </div>
                              ):<div style={{height:"100%"}}/>}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>

        {exportModal&&<ExportModal reservations={reservations} onClose={()=>setExportModal(false)}/>}
        {searchOpen&&<SearchModal reservations={reservations} query={searchQuery} onClose={()=>setSearchOpen(false)} onJump={d=>{setSelDay(d);}}/>}

        {/* RESERVATION MODAL */}
        {modal&&canCreate&&(
          <div style={S.overlay} onClick={e=>{if(e.target===e.currentTarget)closeModal();}}>
            <div style={S.mBox}>
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"16px 22px",borderBottom:`1px solid ${T.border}`,background:`linear-gradient(135deg,${T.dark3},${T.dark2})`}}>
                <div>
                  <div style={{fontSize:15,fontWeight:700,color:"#fff",fontFamily:"Montserrat,sans-serif"}}>Nueva Reserva</div>
                  {form.room&&form.hour&&<div style={{fontSize:11,color:"#60a5fa",marginTop:2}}>{form.room} · {form.hour}{form.hour_end&&form.hour_end!==form.hour?` → ${form.hour_end}`:""}</div>}
                </div>
                <button onClick={closeModal} style={{background:"transparent",border:"none",color:T.muted,fontSize:20,cursor:"pointer"}}>✕</button>
              </div>
              <div style={{padding:22,display:"flex",flexDirection:"column",gap:14}}>
                <div>
                  <label style={S.lbl}>Programa Académico *</label>
                  <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
                    {Object.entries(PROGRAMS).map(([prog,{color,bg,icon}])=>{
                      const active=form.program===prog;
                      return(
                        <button key={prog} type="button" onClick={()=>upd({program:prog})}
                          style={{display:"flex",alignItems:"center",gap:8,padding:"9px 12px",borderRadius:8,border:`1px solid ${active?color:T.border2}`,background:active?bg:"transparent",color:active?color:T.muted,fontSize:13,fontWeight:active?600:400,cursor:"pointer",transition:"all .15s"}}>
                          <span style={{fontSize:18}}>{icon}</span>{prog}
                        </button>
                      );
                    })}
                  </div>
                </div>
                <div>
                  <label style={S.lbl}>Asignatura *</label>
                  <input style={S.inp} type="text" value={form.subject} placeholder="Ej: Cálculo Diferencial" onChange={e=>upd({subject:e.target.value})}/>
                </div>
                <div>
                  <label style={S.lbl}>Docente *</label>
                  <input style={S.inp} type="text" value={form.teacher} placeholder="Nombre completo del docente" onChange={e=>upd({teacher:e.target.value})}/>
                </div>
                <div>
                  <label style={S.lbl}>Día *</label>
                  <select style={S.sel} value={form.day} onChange={e=>upd({day:e.target.value})}>
                    {DAYS.map(d=><option key={d}>{d}</option>)}
                  </select>
                </div>
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12}}>
                  <div>
                    <label style={S.lbl}>Hora inicio *</label>
                    <select style={S.sel} value={form.hour} onChange={e=>upd({hour:e.target.value,hour_end:e.target.value})}>
                      <option value="">Seleccionar</option>
                      {HOURS.map(h=><option key={h}>{h}</option>)}
                    </select>
                  </div>
                  <div>
                    <label style={S.lbl}>Hora fin *</label>
                    <select style={S.sel} value={form.hour_end} disabled={!form.hour} onChange={e=>upd({hour_end:e.target.value})}>
                      <option value="">Seleccionar</option>
                      {getEndHourOptions(form.hour).map(h=><option key={h}>{h}</option>)}
                    </select>
                  </div>
                </div>
                {form.hour&&form.hour_end&&(
                  <div style={{background:T.dark,borderRadius:8,padding:"10px 14px",border:`1px solid ${T.border}`,fontSize:12}}>
                    <span style={{color:T.muted}}>Bloques a reservar: </span>
                    <span style={{color:"#60a5fa",fontWeight:600}}>{getHoursBetween(form.hour,form.hour_end).join(" · ")}</span>
                    <span style={{color:T.muted,marginLeft:8}}>({getHoursBetween(form.hour,form.hour_end).length}h)</span>
                  </div>
                )}
                <div>
                  <label style={S.lbl}>Salón *</label>
                  <select style={S.sel} value={form.room} onChange={e=>upd({room:e.target.value})}>
                    <option value="">Seleccionar salón</option>
                    {ROOMS.map(r=><option key={r}>{r}</option>)}
                  </select>
                </div>
                {err&&(
                  <div style={{background:"rgba(239,68,68,0.1)",border:"1px solid rgba(239,68,68,0.35)",color:"#f87171",fontSize:13,padding:"10px 12px",borderRadius:8,display:"flex",gap:8}}>
                    <span>⚠</span><span>{err}</span>
                  </div>
                )}
              </div>
              <div style={{padding:"0 22px 22px",display:"flex",gap:10}}>
                <button style={S.cancelBtn} onClick={closeModal} disabled={saving}>Cancelar</button>
                <button style={{...S.saveBtn,opacity:saving?0.7:1}} onClick={save} disabled={saving}>
                  {saving?"Guardando…":"Guardar Reserva"}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </>
  );
}