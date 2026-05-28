import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

/* ── Global Styles: hover, focus, scrollbar ──────────────────────────────── */
function GlobalStyles() {
  return (
    <style>{`
      button {
        transition: filter 0.13s ease, transform 0.1s ease, box-shadow 0.13s ease;
      }
      button:hover:not(:disabled) {
        filter: brightness(1.15) saturate(1.08);
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.2);
      }
      button:active:not(:disabled) {
        transform: translateY(0px) scale(0.97);
        filter: brightness(0.95);
        box-shadow: none;
      }
      button:disabled { cursor: not-allowed; filter: none !important; transform: none !important; }
      input, select, textarea {
        transition: border-color 0.13s ease, box-shadow 0.13s ease;
      }
      input:focus, select:focus, textarea:focus {
        outline: none !important;
        border-color: #F59E0B !important;
        box-shadow: 0 0 0 3px rgba(245,158,11,0.2) !important;
      }
      ::-webkit-scrollbar { width:5px; height:5px; }
      ::-webkit-scrollbar-track { background:transparent; }
      ::-webkit-scrollbar-thumb { background:rgba(128,128,128,0.28); border-radius:10px; }
      ::-webkit-scrollbar-thumb:hover { background:rgba(128,128,128,0.48); }
      @keyframes pulse { 0%,100%{opacity:.3} 50%{opacity:1} }
    `}</style>
  );
}

/* ── Constants ─────────────────────────────────────────────────────────────── */
const LOCALS = ["Mall Plaza Sur", "Mall Plaza Los Dominicos", "DyP La Reina", "Central"];
const LOCAL_META = {
  "Mall Plaza Sur":          { icon: "🏬", color: "#3B82F6" },
  "Mall Plaza Los Dominicos":{ icon: "🛍️", color: "#10B981" },
  "DyP La Reina":            { icon: "⭐", color: "#8B5CF6" },
  "Central":                 { icon: "🏢", color: "#F59E0B" },
};
const ALL_PERMS = [
  { id: "view_inventory",  label: "Ver inventario" },
  { id: "edit_inventory",  label: "Agregar / editar vehículos" },
  { id: "import_excel",    label: "Importar Excel" },
  { id: "view_pending",    label: "Mis Pendientes" },
  { id: "view_calendar",   label: "Ver calendario" },
  { id: "edit_calendar",   label: "Gestionar calendario" },
  { id: "view_general",    label: "Vista general (todos los locales)" },
  { id: "view_all_locals",      label: "Acceso a múltiples locales" },
  { id: "manage_preparations", label: "Gestionar preparaciones de vehículos" },
  { id: "manage_locations",    label: "Configurar ubicaciones por local" },
];
const MONTHS_ES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
const DAYS_ES   = ["Dom","Lun","Mar","Mié","Jue","Vie","Sáb"];
const genId = () => Math.random().toString(36).slice(2,9);
const todayStr = () => new Date().toISOString().slice(0,10);
const fmtDate = (d) => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;

/* ── Initial Data ───────────────────────────────────────────────────────────── */
const INIT_ROLES = [
  { id:"r0", name:"Administrador",  permissions:["all"] },
  { id:"r1", name:"Vendedor",       permissions:["view_inventory","view_calendar"] },
  { id:"r2", name:"Preparador",     permissions:["view_inventory","edit_inventory","import_excel","view_pending","manage_preparations"] },
  { id:"r3", name:"Encargado",      permissions:["view_inventory","edit_inventory","import_excel","view_pending","view_calendar","edit_calendar","view_general","view_all_locals","manage_preparations","manage_locations"] },
];
const INIT_USERS = [
  { id:"u0", username:"admin",    password:"admin123", name:"Admin Sistema",  roleId:"r0", localId:null },
  { id:"u1", username:"jperez",   password:"1234",     name:"Juan Pérez",     roleId:"r1", localId:"Mall Plaza Sur" },
  { id:"u2", username:"mlopez",   password:"1234",     name:"María López",    roleId:"r2", localId:"Mall Plaza Los Dominicos" },
  { id:"u3", username:"cjara",    password:"1234",     name:"Carlos Jara",    roleId:"r3", localId:"DyP La Reina" },
];
const INIT_VEHICLES = [
  { id:"v1", brand:"Toyota",    model:"Corolla",  color:"Blanco Perla",  internalNum:"MPS-001", vin:"1HGCM82633A004352", plate:"ABCD12", localId:"Mall Plaza Sur",          condition:"new" },
  { id:"v2", brand:"Honda",     model:"HR-V",     color:"Negro Cristal", internalNum:"MPS-002", vin:"2HGFG12567H512345", plate:"",       localId:"Mall Plaza Sur",          condition:"new" },
  { id:"v3", brand:"Mazda",     model:"CX-5",     color:"Rojo Alma",     internalNum:"MPD-001", vin:"3GNFK16397G123456", plate:"EFGH34", localId:"Mall Plaza Los Dominicos", condition:"new" },
  { id:"v4", brand:"Kia",       model:"Sportage", color:"Gris Platino",  internalNum:"LR-001",  vin:"5XYZU3LB8EG123456", plate:"",       localId:"DyP La Reina",            condition:"used" },
  { id:"v5", brand:"Hyundai",   model:"Tucson",   color:"Azul Zafiro",   internalNum:"CEN-001", vin:"KM8J3CA4XLU123456", plate:"IJKL56", localId:"Central",                 condition:"used" },
  { id:"v6", brand:"Chevrolet", model:"Tracker",  color:"Blanco",        internalNum:"CEN-002", vin:"KL8CD6SA4LC123789", plate:"",       localId:"Central",                 condition:"new"  },
];
const INIT_LOCATIONS = [
  { id:"loc1", name:"Zona A — Nivel 1",       localId:"Mall Plaza Sur" },
  { id:"loc2", name:"Zona B — Nivel 2",       localId:"Mall Plaza Sur" },
  { id:"loc3", name:"Exhibición Interior",    localId:"Mall Plaza Los Dominicos" },
  { id:"loc4", name:"Estacionamiento Ext.",   localId:"Mall Plaza Los Dominicos" },
  { id:"loc5", name:"Bodega Principal",       localId:"DyP La Reina" },
  { id:"loc6", name:"Área de Preparación",   localId:"DyP La Reina" },
  { id:"loc7", name:"Piso Showroom",          localId:"Central" },
  { id:"loc8", name:"Estacionamiento P1",     localId:"Central" },
];
const INIT_EVENTS = [
  { id:"e1", title:"Revisión Toyota Corolla", date:todayStr(), time:"10:00", type:"Revisión", localId:"Mall Plaza Sur",  userId:"u0", status:"pending", isPersonal:false },
  { id:"e2", title:"Entrega Kia Sportage",    date:todayStr(), time:"14:00", type:"Entrega",  localId:"DyP La Reina",    userId:"u3", status:"pending", isPersonal:false },
];

/* ── Theme ──────────────────────────────────────────────────────────────────── */
const T = (dark) => ({
  bg:           dark ? "#0B0B0E" : "#F2F0EC",
  card:         dark ? "#16161A" : "#FFFFFF",
  card2:        dark ? "#1E1E24" : "#F0EEE9",
  border:       dark ? "#2A2A35" : "#DDD9CF",
  text:         dark ? "#EDECE8" : "#18181C",
  muted:        dark ? "#7A7A8C" : "#807C74",
  accent:       "#F59E0B",
  accentText:   "#1A1A20",
  danger:       dark ? "#F87171" : "#DC2626",
  success:      dark ? "#4ADE80" : "#16A34A",
  info:         dark ? "#60A5FA" : "#2563EB",
  sidebar:      dark ? "#0D0D11" : "#18181C",
  sidebarText:  "#EDECE8",
  sidebarMuted: "#6B6B7A",
  sidebarActive:"#F59E0B",
  sidebarActiveBg:"rgba(245,158,11,0.14)",
});

/* ── Helpers ────────────────────────────────────────────────────────────────── */
const hasPerm = (u, roles, p) => {
  if (!u) return false;
  const r = roles.find(r => r.id === u.roleId);
  if (!r) return false;
  return r.permissions.includes("all") || r.permissions.includes(p);
};
const isAdmin = (u, roles) => {
  if (!u) return false;
  const r = roles.find(r => r.id === u.roleId);
  return !!(r && r.permissions.includes("all"));
};

/* ── Shared Style Builders ─────────────────────────────────────────────────── */
const inp = (t) => ({
  background:t.card2, border:`1px solid ${t.border}`, borderRadius:8,
  color:t.text, padding:"8px 12px", fontSize:14, width:"100%",
  outline:"none", boxSizing:"border-box",
});
const btn = (t, v="default") => {
  const map = {
    default: { background:t.card2, border:`1px solid ${t.border}`,       color:t.text },
    primary: { background:t.accent, border:"none",                        color:t.accentText },
    danger:  { background:"#EF4444", border:"none",                       color:"#fff" },
    ghost:   { background:"transparent", border:"none",                   color:t.muted },
    success: { background:"#22C55E", border:"none",                       color:"#fff" },
  };
  return { ...map[v], borderRadius:8, padding:"7px 14px", fontSize:13, fontWeight:600,
    cursor:"pointer", display:"inline-flex", alignItems:"center", gap:6 };
};
const modalOverlay = {
  position:"fixed", inset:0, background:"rgba(0,0,0,0.65)", zIndex:200,
  display:"flex", alignItems:"center", justifyContent:"center", padding:16,
};
const modalBox = (t) => ({
  background:t.card, border:`1px solid ${t.border}`, borderRadius:14,
  padding:24, width:"100%", maxWidth:540, maxHeight:"92vh", overflowY:"auto",
});


/* ── Condition Toggle (Nuevos / Usados sliding pill) ───────────────────── */
function ConditionToggle({ value, onChange, t, counts }) {
  const isNew = value === "new";
  return (
    <div style={{ display:"flex", alignItems:"center", gap:10 }}>
      <div style={{ position:"relative", display:"flex",
        background:t.card2, border:`1px solid ${t.border}`,
        borderRadius:30, padding:3, width:220, flexShrink:0 }}>
        {/* Sliding pill */}
        <div style={{
          position:"absolute", top:3,
          left: isNew ? 3 : "calc(50% + 1px)",
          width:"calc(50% - 4px)", height:"calc(100% - 6px)",
          background:"#F59E0B", borderRadius:24,
          transition:"left 0.22s cubic-bezier(0.4,0,0.2,1)",
          pointerEvents:"none",
        }} />
        {[["new","🆕 Nuevos"],["used","🔄 Usados"]].map(([v,label]) => (
          <button key={v} onClick={() => onChange(v)} style={{
            flex:1, padding:"8px 0", border:"none", borderRadius:24,
            background:"transparent", cursor:"pointer", fontSize:13,
            fontWeight: value===v ? 800 : 500,
            color: value===v ? "#1A1A20" : t.muted,
            position:"relative", zIndex:1, transition:"color 0.15s",
          }}>{label}</button>
        ))}
      </div>
      {counts && (
        <span style={{ fontSize:12, color:t.muted }}>
          <strong style={{ color:t.text }}>{counts[value]}</strong> vehículo{counts[value]!==1?"s":""}
          <span style={{ margin:"0 6px", opacity:0.4 }}>·</span>
          {counts[value==="new"?"used":"new"]} en la otra pestaña
        </span>
      )}
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   APP ROOT
══════════════════════════════════════════════════════════════════════════════ */
export default function App() {
  const [dark,       setDark]       = useState(true);
  const [users,      setUsers]      = useState(INIT_USERS);
  const [roles,      setRoles]      = useState(INIT_ROLES);
  const [vehicles,   setVehicles]   = useState(INIT_VEHICLES);
  const [events,     setEvents]     = useState(INIT_EVENTS);
  const [pending,    setPending]    = useState([]);
  const [preps,      setPreps]      = useState([]);
  const [locations,  setLocations]  = useState(INIT_LOCATIONS);
  const [history,    setHistory]    = useState([]);
  const addHistory = (vehicleId, action, details, userId, userName) =>
    setHistory(prev => [...prev, { id:genId(), vehicleId, action, details, userId, userName,
      timestamp: new Date().toLocaleString("es-CL") }]);
  const [currentUser,setCurrentUser]= useState(null);
  const [local,      setLocal]      = useState(null);
  const [view,       setView]       = useState("inventory");
  const [showGeneral,setShowGeneral] = useState(false);

  if (!currentUser)
    return (<><GlobalStyles /><LoginScreen dark={dark} setDark={setDark} users={users}
      onLogin={(u) => {
        setCurrentUser(u);
        if (!hasPerm(u, roles, "view_all_locals") && u.localId) setLocal(u.localId);
      }} /></>);
  if (showGeneral && !local)
    return (<><GlobalStyles /><GeneralView t={T(dark)} dark={dark} setDark={setDark}
              vehicles={vehicles} events={events} pending={pending}
              currentUser={currentUser} roles={roles}
              onSelectLocal={(l) => { setLocal(l); setShowGeneral(false); setView("inventory"); }}
              onBack={() => setShowGeneral(false)}
              standalone={true} /></>);
  if (!local)
    return (<><GlobalStyles /><LocalSelector dark={dark} setDark={setDark} currentUser={currentUser} roles={roles}
              onSelect={setLocal} onLogout={() => setCurrentUser(null)}
              onViewGeneral={() => setShowGeneral(true)} /></>);

  return (
    <><GlobalStyles />
    <MainLayout
      dark={dark} setDark={setDark}
      currentUser={currentUser} roles={roles} setRoles={setRoles}
      local={local} setLocal={setLocal}
      onLogout={() => { setCurrentUser(null); setLocal(null); setShowGeneral(false); }}
      setShowGeneral={setShowGeneral}
      view={view} setView={setView}
      vehicles={vehicles} setVehicles={setVehicles}
      events={events} setEvents={setEvents}
      pending={pending} setPending={setPending}
      preps={preps} setPreps={setPreps}
      locations={locations} setLocations={setLocations}
      history={history} addHistory={addHistory}
      users={users} setUsers={setUsers}
    /></>
  );
}


/* ══════════════════════════════════════════════════════════════════════════════
   GENERAL VIEW — Vista de todos los locales
══════════════════════════════════════════════════════════════════════════════ */
function GeneralView({ t, dark, setDark, vehicles, events, pending, currentUser, roles,
  onSelectLocal, onBack, standalone }) {

  const can = (p) => hasPerm(currentUser, roles, p);

  // ── Global stats
  const totalVehicles = vehicles.length;
  const noPlate       = vehicles.filter(v => !v.plate);
  const allVins       = vehicles.map(v => v.vin).filter(Boolean);
  const dupVins       = [...new Set(allVins.filter((v,i) => allVins.indexOf(v) !== i))];
  const pendingEvts   = events.filter(e => e.status === "pending");
  const todayEvts     = pendingEvts.filter(e => e.date === todayStr());

  // ── Per-local stats
  const localStats = LOCALS.map(name => {
    const lv   = vehicles.filter(v => v.localId === name);
    const le   = events.filter(e => e.localId === name && e.status === "pending");
    const lnp  = lv.filter(v => !v.plate);
    const brands = {};
    lv.forEach(v => { if (v.brand) brands[v.brand] = (brands[v.brand]||0) + 1; });
    const topBrand = Object.entries(brands).sort((a,b)=>b[1]-a[1])[0];
    const newCount  = lv.filter(v=>(v.condition||"new")==="new").length;
    const usedCount = lv.filter(v=>v.condition==="used").length;
    return { name, meta: LOCAL_META[name], count: lv.length, events: le.length,
      noPlate: lnp.length, vehicles: lv, topBrand: topBrand ? `${topBrand[0]} (${topBrand[1]})` : "—",
      newCount, usedCount };
  });
  const maxCount = Math.max(...localStats.map(s => s.count), 1);

  const StatCard = ({ icon, value, label, color, warn }) => (
    <div style={{ background:t.card, border:`1px solid ${warn&&value>0 ? color+"66" : t.border}`,
      borderRadius:12, padding:"16px 20px", flex:1, minWidth:140,
      borderLeft: warn&&value>0 ? `3px solid ${color}` : `3px solid transparent` }}>
      <div style={{ fontSize:22, marginBottom:6 }}>{icon}</div>
      <div style={{ fontSize:28, fontWeight:900, color: warn&&value>0 ? color : t.text, lineHeight:1 }}>{value}</div>
      <div style={{ fontSize:12, color:t.muted, marginTop:4 }}>{label}</div>
    </div>
  );

  const content = (
    <div style={{ fontFamily:"system-ui,sans-serif" }}>
      {/* ── Header */}
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between",
        marginBottom:24, flexWrap:"wrap", gap:12 }}>
        <div>
          <h2 style={{ margin:0, fontSize:22, fontWeight:900, color:t.text }}>
            🌐 Vista General
          </h2>
          <p style={{ margin:"4px 0 0", fontSize:13, color:t.muted }}>
            Resumen de los 4 locales · {currentUser.name}
          </p>
        </div>
        {standalone && (
          <div style={{ display:"flex", gap:8 }}>
            {setDark && <button onClick={() => setDark(d=>!d)} style={btn(t)}>{dark?"☀️":"🌙"}</button>}
            <button onClick={onBack} style={btn(t)}>← Volver</button>
          </div>
        )}
      </div>

      {/* ── Global KPI bar */}
      <div style={{ display:"flex", gap:14, marginBottom:24, flexWrap:"wrap" }}>
        <StatCard icon="🚘" value={totalVehicles} label="Vehículos en total" color={t.info} />
        <StatCard icon="⚠️" value={noPlate.length} label="Sin patente" color="#F59E0B" warn />
        <StatCard icon="📅" value={todayEvts.length} label="Eventos hoy" color={t.info} />
        <StatCard icon="🔴" value={dupVins.length} label="VINs duplicados" color={t.danger} warn />
      </div>

      {/* ── Alerts (only real issues: duplicate VINs) */}
      {dupVins.length > 0 && (
        <div style={{ background: t.danger+"11", border:`1px solid ${t.danger}44`,
          borderRadius:12, padding:"14px 18px", marginBottom:24 }}>
          <p style={{ margin:"0 0 8px", fontWeight:700, color:t.danger, fontSize:14 }}>⚠️ Alerta del sistema</p>
          <p style={{ margin:0, fontSize:13, color:t.text }}>
            <strong>VINs duplicados ({dupVins.length}):</strong>{" "}
            {dupVins.map(vin => {
              const matches = vehicles.filter(v=>v.vin===vin);
              return `${vin} (${matches.map(v=>v.localId).join(", ")})`;
            }).join(" · ")}
          </p>
        </div>
      )}

      {/* ── Per-local grid */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit, minmax(280px, 1fr))", gap:16 }}>
        {localStats.map(s => (
          <div key={s.name} style={{ background:t.card, border:`1px solid ${t.border}`,
            borderRadius:14, overflow:"hidden" }}>
            {/* Color bar */}
            <div style={{ height:5, background:s.meta.color }} />
            <div style={{ padding:"16px 18px" }}>
              {/* Local header */}
              <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:14 }}>
                <div style={{ width:40, height:40, borderRadius:10,
                  background:s.meta.color+"22", display:"flex",
                  alignItems:"center", justifyContent:"center", fontSize:20 }}>
                  {s.meta.icon}
                </div>
                <div>
                  <div style={{ fontWeight:800, color:t.text, fontSize:14 }}>{s.name}</div>
                  <div style={{ fontSize:11, color:t.muted }}>{s.count} vehículo{s.count!==1?"s":""}</div>
                </div>
              </div>

              {/* Progress bar */}
              <div style={{ marginBottom:14 }}>
                <div style={{ display:"flex", justifyContent:"space-between", fontSize:11,
                  color:t.muted, marginBottom:4 }}>
                  <span>Stock</span>
                  <span style={{ fontWeight:700, color:t.text }}>{s.count} / {totalVehicles}</span>
                </div>
                <div style={{ height:7, background:t.card2, borderRadius:10, overflow:"hidden" }}>
                  <div style={{ height:"100%", width:`${(s.count/maxCount)*100}%`,
                    background:`linear-gradient(90deg, ${s.meta.color}, ${s.meta.color}bb)`,
                    borderRadius:10, transition:"width 0.4s" }} />
                </div>
              </div>

              {/* New/Used mini breakdown */}
              <div style={{ display:"flex", gap:6, marginBottom:10, fontSize:11 }}>
                <span style={{ background:"#22C55E22", color:"#22C55E", borderRadius:6,
                  padding:"2px 10px", fontWeight:700 }}>🆕 {s.newCount} nuevos</span>
                <span style={{ background:"#8B5CF622", color:"#8B5CF6", borderRadius:6,
                  padding:"2px 10px", fontWeight:700 }}>🔄 {s.usedCount} usados</span>
              </div>

              {/* Stats row */}
              <div style={{ display:"flex", gap:8, marginBottom:14 }}>
                <div style={{ flex:1, background:t.card2, borderRadius:8, padding:"8px 10px", textAlign:"center" }}>
                  <div style={{ fontSize:18, fontWeight:800,
                    color: s.noPlate>0 ? "#F59E0B" : t.success }}>{s.noPlate}</div>
                  <div style={{ fontSize:10, color:t.muted }}>Sin patente</div>
                </div>
                <div style={{ flex:1, background:t.card2, borderRadius:8, padding:"8px 10px", textAlign:"center" }}>
                  <div style={{ fontSize:18, fontWeight:800, color:t.info }}>{s.events}</div>
                  <div style={{ fontSize:10, color:t.muted }}>Eventos pend.</div>
                </div>
                <div style={{ flex:1, background:t.card2, borderRadius:8, padding:"8px 10px", textAlign:"center" }}>
                  <div style={{ fontSize:12, fontWeight:700, color:t.text, lineHeight:1.4 }}>{s.topBrand}</div>
                  <div style={{ fontSize:10, color:t.muted }}>Top marca</div>
                </div>
              </div>

              {/* Vehicle list (if can view inventory) */}
              {can("view_inventory") && s.vehicles.length > 0 && (
                <div style={{ marginBottom:14, maxHeight:90, overflowY:"auto",
                  borderRadius:8, border:`1px solid ${t.border}` }}>
                  {s.vehicles.map(v => (
                    <div key={v.id} style={{ padding:"5px 10px", fontSize:12,
                      borderBottom:`1px solid ${t.border}`, display:"flex",
                      justifyContent:"space-between", alignItems:"center" }}>
                      <span style={{ color:t.text, fontWeight:600 }}>{v.brand} {v.model}</span>
                      <span style={{ display:"flex", gap:6, alignItems:"center" }}>
                        {v.plate
                          ? <span style={{ color:t.info, fontFamily:"monospace", fontSize:11 }}>{v.plate}</span>
                          : <span style={{ color:"#F59E0B", fontSize:10 }}>Sin patente</span>}
                      </span>
                    </div>
                  ))}
                </div>
              )}

              {/* Enter local button */}
              <button onClick={() => onSelectLocal(s.name)} style={{
                ...btn(t, "primary"), width:"100%", justifyContent:"center",
                background: s.meta.color, color:"#fff",
              }}>
                Entrar a {s.name.split(" ").slice(-2).join(" ")} →
              </button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );

  if (standalone) {
    return (
      <div style={{ minHeight:"100vh", background:t.bg, fontFamily:"system-ui,sans-serif" }}>
        <div style={{ background:t.card, borderBottom:`1px solid ${t.border}`,
          padding:"14px 24px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
          <span style={{ fontSize:17, fontWeight:900, color:"#F59E0B", letterSpacing:0.5 }}>🚗 AutoStock Pro</span>
          <span style={{ fontSize:13, color:t.muted }}>{currentUser.name} · {roles.find(r=>r.id===currentUser.roleId)?.name}</span>
        </div>
        <div style={{ maxWidth:960, margin:"0 auto", padding:"32px 24px" }}>
          {content}
        </div>
      </div>
    );
  }

  return content;
}

/* ══════════════════════════════════════════════════════════════════════════════
   LOGIN SCREEN
══════════════════════════════════════════════════════════════════════════════ */
function LoginScreen({ dark, setDark, users, onLogin }) {
  const t = T(dark);
  const [username,setUsername] = useState("");
  const [password,setPassword] = useState("");
  const [error,   setError]    = useState("");

  const submit = () => {
    const u = users.find(u => u.username===username && u.password===password);
    if (u) { setError(""); onLogin(u); }
    else setError("Usuario o contraseña incorrectos");
  };

  return (
    <div style={{ minHeight:"100vh", background:t.bg, display:"flex", alignItems:"center",
      justifyContent:"center", fontFamily:"system-ui,sans-serif" }}>
      <button onClick={() => setDark(!dark)} style={{
        ...btn(t), position:"fixed", top:16, right:16,
        background:t.card, border:`1px solid ${t.border}`,
      }}>{dark ? "☀️ Claro" : "🌙 Oscuro"}</button>

      <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:18,
        padding:"40px 36px", width:"100%", maxWidth:380, boxShadow:"0 8px 40px rgba(0,0,0,0.25)" }}>
        <div style={{ textAlign:"center", marginBottom:32 }}>
          <div style={{ fontSize:44, marginBottom:10 }}>🚗</div>
          <h1 style={{ margin:0, fontSize:24, fontWeight:800, color:t.text, letterSpacing:-0.5 }}>AutoStock Pro</h1>
          <p style={{ margin:"6px 0 0", fontSize:13, color:t.muted }}>Sistema de Gestión de Inventario Vehicular</p>
        </div>

        <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>USUARIO</label>
        <input style={{ ...inp(t), marginBottom:12 }} value={username}
          onChange={e => setUsername(e.target.value)} placeholder="jperez" />

        <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>CONTRASEÑA</label>
        <input style={{ ...inp(t), marginBottom:4 }} type="password" value={password}
          onChange={e => setPassword(e.target.value)} onKeyDown={e => e.key==="Enter" && submit()} placeholder="••••••••" />

        {error && <p style={{ color:t.danger, fontSize:13, margin:"6px 0 12px" }}>⚠️ {error}</p>}
        {!error && <div style={{ height:24 }} />}

        <button onClick={submit} style={{ ...btn(t,"primary"), width:"100%", justifyContent:"center",
          padding:"11px 0", fontSize:15, borderRadius:10 }}>Ingresar</button>

        <div style={{ marginTop:20, padding:"12px 14px", background:t.card2, borderRadius:10,
          border:`1px solid ${t.border}`, fontSize:12, color:t.muted }}>
          <strong style={{ color:t.text }}>Credenciales de prueba:</strong><br/>
          Admin: <code>admin</code> / <code>admin123</code> &nbsp;·&nbsp; Vendedor: <code>jperez</code> / <code>1234</code>
        </div>
      </div>
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   LOCAL SELECTOR
══════════════════════════════════════════════════════════════════════════════ */
function LocalSelector({ dark, setDark, currentUser, roles, onSelect, onLogout, onViewGeneral }) {
  const t = T(dark);
  const role = roles.find(r => r.id === currentUser.roleId);
  return (
    <div style={{ minHeight:"100vh", background:t.bg, fontFamily:"system-ui,sans-serif" }}>
      <div style={{ background:t.card, borderBottom:`1px solid ${t.border}`,
        padding:"14px 24px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
        <span style={{ fontSize:17, fontWeight:800, color:t.accent, letterSpacing:0.5 }}>🚗 AutoStock Pro</span>
        <div style={{ display:"flex", gap:8, alignItems:"center" }}>
          <span style={{ fontSize:13, color:t.muted }}>{currentUser.name} · {role?.name}</span>
          <button onClick={() => setDark(!dark)} style={btn(t)}>{dark ? "☀️" : "🌙"}</button>
          <button onClick={onLogout} style={btn(t)}>Salir</button>
        </div>
      </div>

      <div style={{ maxWidth:680, margin:"0 auto", padding:"64px 24px", textAlign:"center" }}>
        <h2 style={{ fontSize:30, fontWeight:800, color:t.text, margin:"0 0 8px" }}>Seleccionar Local</h2>
        <p style={{ color:t.muted, marginBottom:44, fontSize:15 }}>¿En qué sucursal trabajarás hoy?</p>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16 }}>
          {LOCALS.map(name => {
            const meta = LOCAL_META[name];
            return (
              <button key={name} onClick={() => onSelect(name)}
                onMouseOver={e => { e.currentTarget.style.borderColor=meta.color; e.currentTarget.style.background=t.card2; }}
                onMouseOut={e => { e.currentTarget.style.borderColor=t.border; e.currentTarget.style.background=t.card; }}
                style={{ background:t.card, border:`2px solid ${t.border}`, borderRadius:16,
                  padding:"30px 20px", cursor:"pointer", textAlign:"center", color:t.text,
                  transition:"all 0.18s" }}>
                <div style={{ width:52, height:52, borderRadius:14, background:meta.color+"22",
                  margin:"0 auto 14px", display:"flex", alignItems:"center", justifyContent:"center", fontSize:26 }}>
                  {meta.icon}
                </div>
                <p style={{ margin:0, fontWeight:700, fontSize:15, color:t.text }}>{name}</p>
              </button>
            );
          })}
        </div>

        {hasPerm(currentUser, roles, "view_general") && (
          <div style={{ marginTop:28, textAlign:"center" }}>
            <div style={{ height:"1px", background:t.border, marginBottom:24, position:"relative" }}>
              <span style={{ position:"absolute", top:"50%", left:"50%", transform:"translate(-50%,-50%)",
                background:t.bg, padding:"0 14px", fontSize:12, color:t.muted, fontWeight:600 }}>
                — O TAMBIÉN —
              </span>
            </div>
            <button onClick={onViewGeneral} style={{
              background:"transparent",
              border:`2px solid ${t.border}`,
              borderRadius:14, padding:"18px 40px", cursor:"pointer",
              display:"inline-flex", flexDirection:"column", alignItems:"center", gap:8,
              transition:"all 0.18s",
            }}
              onMouseOver={e => { e.currentTarget.style.borderColor="#F59E0B"; e.currentTarget.style.background=t.card; }}
              onMouseOut={e => { e.currentTarget.style.borderColor=t.border; e.currentTarget.style.background="transparent"; }}>
              <span style={{ fontSize:28 }}>🌐</span>
              <span style={{ fontWeight:700, fontSize:15, color:t.text }}>Vista General</span>
              <span style={{ fontSize:12, color:t.muted }}>Estadísticas de los 4 locales</span>
            </button>
          </div>
        )}
      </div>
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   MAIN LAYOUT
══════════════════════════════════════════════════════════════════════════════ */
function MainLayout({ dark, setDark, currentUser, roles, setRoles, local, setLocal, onLogout,
  view, setView, vehicles, setVehicles, events, setEvents, pending, setPending,
  preps, setPreps, users, setUsers, setShowGeneral,
  locations, setLocations, history, addHistory }) {

  const t = T(dark);
  const can = (p) => hasPerm(currentUser, roles, p);
  const adm = isAdmin(currentUser, roles);
  const [chatOpen, setChatOpen] = useState(false);
  const myPendingCount = pending.filter(p => p.userId === currentUser.id).length;

  const navItems = [
    can("view_inventory")  && { id:"inventory", icon:"🚘", label:"Inventario" },
    can("view_pending")    && { id:"pending",   icon:"⏳", label:"Mis Pendientes", badge: myPendingCount || null },
    { id:"calendar",  icon:"📅", label:"Calendario" },
    can("manage_preparations") && { id:"preparations", icon:"🔧", label:"Preparaciones",
      badge: preps.filter(p=>p.localId===local && p.status!=="completed").length || null },
    can("view_general")    && { id:"general",    icon:"🌐", label:"Vista General" },
    adm                    && { id:"admin",      icon:"⚙️", label:"Administración" },
  ].filter(Boolean);

  const activeView = navItems.find(n => n.id === view) ? view : navItems[0]?.id;

  return (
    <div style={{ display:"flex", height:"100vh", background:t.bg, fontFamily:"system-ui,sans-serif", overflow:"hidden" }}>

      {/* ── Sidebar ── */}
      <div style={{ width:224, background:t.sidebar, display:"flex", flexDirection:"column",
        flexShrink:0, borderRight:`1px solid rgba(255,255,255,0.06)` }}>
        <div style={{ padding:"20px 16px 14px", borderBottom:"1px solid rgba(255,255,255,0.07)" }}>
          <div style={{ fontSize:19, fontWeight:900, color:"#F59E0B", letterSpacing:1 }}>AutoStock</div>
          <div style={{ fontSize:11, color:t.sidebarMuted, marginTop:3 }}>{local}</div>
        </div>
        <nav style={{ flex:1, padding:"10px 8px", overflowY:"auto" }}>
          {navItems.map(item => (
            <button key={item.id} onClick={() => setView(item.id)} style={{
              display:"flex", alignItems:"center", gap:10, width:"100%",
              padding:"10px 12px", borderRadius:8, border:"none", cursor:"pointer",
              background: activeView===item.id ? t.sidebarActiveBg : "transparent",
              color: activeView===item.id ? t.sidebarActive : t.sidebarText,
              fontSize:14, fontWeight: activeView===item.id ? 700 : 400, marginBottom:2,
            }}>
              <span>{item.icon}</span>
              <span style={{ flex:1, textAlign:"left" }}>{item.label}</span>
              {item.badge ? <span style={{ background:"#F59E0B", color:"#1A1A20", borderRadius:10,
                padding:"1px 7px", fontSize:11, fontWeight:800 }}>{item.badge}</span> : null}
            </button>
          ))}
        </nav>
        <div style={{ padding:"10px 8px", borderTop:"1px solid rgba(255,255,255,0.07)" }}>
          <div style={{ padding:"8px 12px", marginBottom:6 }}>
            <div style={{ fontSize:13, fontWeight:700, color:t.sidebarText }}>{currentUser.name}</div>
            <div style={{ fontSize:11, color:t.sidebarMuted }}>{roles.find(r=>r.id===currentUser.roleId)?.name}</div>
          </div>
          {can("view_all_locals") && (
            <button onClick={() => setLocal(null)} style={{ background:"rgba(255,255,255,0.07)",
              border:"none", color:t.sidebarText, borderRadius:8, padding:"8px 0", width:"100%",
              cursor:"pointer", fontSize:13, marginBottom:4 }}>🔄 Cambiar Local</button>
          )}
          <button onClick={onLogout} style={{ background:"rgba(239,68,68,0.14)",
            border:"none", color:"#F87171", borderRadius:8, padding:"8px 0", width:"100%",
            cursor:"pointer", fontSize:13 }}>🚪 Cerrar Sesión</button>
        </div>
      </div>

      {/* ── Content Area ── */}
      <div style={{ flex:1, display:"flex", flexDirection:"column", overflow:"hidden" }}>
        {/* Top bar */}
        <div style={{ background:t.card, borderBottom:`1px solid ${t.border}`,
          padding:"12px 24px", display:"flex", alignItems:"center", justifyContent:"space-between", flexShrink:0 }}>
          <div>
            <h1 style={{ margin:0, fontSize:17, fontWeight:800, color:t.text }}>
              {navItems.find(n=>n.id===activeView)?.icon} {navItems.find(n=>n.id===activeView)?.label}
            </h1>
            <p style={{ margin:0, fontSize:12, color:t.muted }}>
              {activeView==="general" ? "🌐 Todos los locales" : `${LOCAL_META[local]?.icon||""} ${local}`}
            </p>
          </div>
          <div style={{ display:"flex", gap:8 }}>
            <button onClick={() => setChatOpen(o => !o)} style={{
              ...btn(t, chatOpen ? "primary" : "default"), fontSize:13,
              boxShadow: chatOpen ? "0 0 0 2px #F59E0B44" : "none"
            }}>
              🤖 {chatOpen ? "Cerrar IA" : "AutoStock IA"}
            </button>
            <button onClick={() => setDark(!dark)} style={{ ...btn(t), fontSize:13 }}>
              {dark ? "☀️ Claro" : "🌙 Oscuro"}
            </button>
          </div>
        </div>
        {/* Main scroll area */}
        <div style={{ flex:1, overflowY:"auto", padding:24 }}>
          {activeView==="inventory" &&
            <InventoryView t={t} vehicles={vehicles} setVehicles={setVehicles}
              local={local} can={can} currentUser={currentUser}
              pending={pending} setPending={setPending}
              preps={preps} setPreps={setPreps}
              events={events} setEvents={setEvents} users={users}
              locations={locations} history={history} addHistory={addHistory} />}
          {activeView==="pending" &&
            <PendingView t={t} pending={pending} setPending={setPending}
              currentUser={currentUser} setVehicles={setVehicles} />}
          {activeView==="calendar" &&
            <CalendarView t={t} events={events} setEvents={setEvents}
              local={local} currentUser={currentUser} can={can} />}
          {activeView==="preparations" && can("manage_preparations") &&
            <PreparationsView t={t} preps={preps} setPreps={setPreps}
              vehicles={vehicles} events={events} setEvents={setEvents}
              local={local} currentUser={currentUser} users={users} can={can} />}
          {activeView==="general" && can("view_general") &&
            <GeneralView t={t} vehicles={vehicles} events={events} pending={pending}
              currentUser={currentUser} roles={roles}
              onSelectLocal={(l) => { setLocal(l); setView("inventory"); }}
              standalone={false} />}
          {activeView==="admin" && adm &&
            <AdminView t={t} users={users} setUsers={setUsers}
              roles={roles} setRoles={setRoles} currentUser={currentUser}
              locations={locations} setLocations={setLocations} local={local} />}
        </div>
      </div>

      <ChatPanel
        t={t} open={chatOpen} onClose={() => setChatOpen(false)}
        vehicles={vehicles} setVehicles={setVehicles}
        events={events} setEvents={setEvents}
        pending={pending} preps={preps} setPreps={setPreps}
        history={history} addHistory={addHistory}
        locations={locations} users={users}
        local={local} currentUser={currentUser} roles={roles}
      />
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   INVENTORY VIEW
══════════════════════════════════════════════════════════════════════════════ */
function InventoryView({ t, vehicles, setVehicles, local, can, currentUser, pending, setPending, preps, setPreps, events, setEvents, users, locations, history, addHistory }) {
  const [search,     setSearch]     = useState("");
  const [showAdd,    setShowAdd]    = useState(false);
  const [editing,    setEditing]    = useState(null);
  const [confirmDel, setConfirmDel] = useState(null);
  const [showImport,    setShowImport]    = useState(false);
  const [selectedIds,   setSelectedIds]   = useState(new Set());
  const [confirmBulkDel,setConfirmBulkDel]= useState(false);
  const [assignPrepVehicle, setAssignPrepVehicle] = useState(null);
  const [condition,     setCondition]     = useState("new");
  const [showExportMenu,setShowExportMenu] = useState(false);

  const exportExcel = (scope) => {
    const data = scope === "local" ? vehicles.filter(v => v.localId === local) : vehicles;
    const rows2 = data.map(v => ({
      "Marca": v.brand||"", "Modelo": v.model||"", "Color": v.color||"",
      "N Interno": v.internalNum||"", "N de Chasis (VIN)": v.vin||"",
      "Patente": v.plate||"", "Local Asignado": v.localId||"",
      "Condicion": (v.condition||"new")==="new"?"Nuevo":"Usado",
    }));
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows2);
    ws["!cols"] = [14,16,14,12,20,10,22,10].map(w => ({wch:w}));
    XLSX.utils.book_append_sheet(wb, ws, scope==="local"?local.split(" ").pop():"General");
    const fname = scope==="local"
      ? "inventario-"+local.toLowerCase().replace(/ /g,"-")+".xlsx"
      : "inventario-general.xlsx";
    XLSX.writeFile(wb, fname);
    setShowExportMenu(false);
  };
  const [historyVehicle,setHistoryVehicle]= useState(null);
  const [quickLocVehicle,setQuickLocVehicle]=useState(null);
  const localLocations = locations.filter(l=>l.localId===local);

  useEffect(() => { setSelectedIds(new Set()); }, [local]);

  const toggleSelect    = (id) => setSelectedIds(prev => { const s=new Set(prev); s.has(id)?s.delete(id):s.add(id); return s; });
  const allSelected     = localVehicles => localVehicles.length > 0 && localVehicles.every(v => selectedIds.has(v.id));
  const toggleSelectAll = (localVehicles) => {
    if (allSelected(localVehicles)) setSelectedIds(new Set());
    else setSelectedIds(new Set(localVehicles.map(v=>v.id)));
  };
  const handleBulkDelete = () => {
    setVehicles(prev => prev.filter(v => !selectedIds.has(v.id)));
    setSelectedIds(new Set());
    setConfirmBulkDel(false);
  };

  const allLocalVehicles = vehicles.filter(v => v.localId === local);
  const conditionCounts = { new: allLocalVehicles.filter(v=>(v.condition||"new")==="new").length, used: allLocalVehicles.filter(v=>v.condition==="used").length };
  const localVehicles = allLocalVehicles.filter(v => (v.condition||"new") === condition && (!search ||
    [v.brand,v.model,v.color,v.internalNum,v.vin,v.plate].some(f=>f?.toLowerCase().includes(search.toLowerCase()))
  ));

  const handleSave = (data) => {
    if (editing) {
      setVehicles(prev => prev.map(v => v.id===editing.id ? {...v,...data} : v));
      addHistory(editing.id, "edited", `Datos editados: ${data.brand} ${data.model}`, currentUser.id, currentUser.name);
    } else {
      const newId = genId();
      setVehicles(prev => [...prev, { id:newId, ...data, localId:local }]);
      addHistory(newId, "created", `Ingresado al inventario: ${data.brand} ${data.model} (${(data.condition||"new")==="new"?"Nuevo":"Usado"})`, currentUser.id, currentUser.name);
    }
    setShowAdd(false); setEditing(null);
  };
  const handleDelete = (id) => {
    const v = vehicles.find(x=>x.id===id);
    if (v) addHistory(id, "deleted", `Eliminado del inventario: ${v.brand} ${v.model}`, currentUser.id, currentUser.name);
    setVehicles(prev => prev.filter(v => v.id!==id));
    setConfirmDel(null);
  };

  const handleImport = (items) => {
    const stamped = items.map(i => ({ id:genId(), ...i, localId: i.localId || local }));
    setVehicles(prev => [...prev, ...stamped]);
    stamped.forEach(v => addHistory(v.id, "imported", `Importado desde Excel: ${v.brand} ${v.model} → ${v.localId}`, currentUser.id, currentUser.name));
  };
  const handlePending = (items) => setPending(prev => [...prev,
    { id:genId(), userId:currentUser.id, items, localId:local, date:new Date().toLocaleDateString("es-CL") }]);

  return (
    <div>
      {/* Toolbar */}
      <div style={{ marginBottom:14 }}>
        <ConditionToggle value={condition} onChange={(v)=>{setCondition(v);setSelectedIds(new Set());}} t={t} counts={conditionCounts} />
      </div>
      <div style={{ display:"flex", gap:10, marginBottom:18, flexWrap:"wrap", alignItems:"center" }}>
        <input style={{ ...inp(t), maxWidth:320 }} value={search}
          onChange={e=>setSearch(e.target.value)} placeholder="🔍  Buscar marca, modelo, VIN..." />
        <div style={{ marginLeft:"auto", display:"flex", gap:8 }}>
          {can("edit_inventory") && selectedIds.size > 0 && (
            <button onClick={() => setConfirmBulkDel(true)} style={{ ...btn(t,"danger") }}>
              🗑️ Eliminar {selectedIds.size} seleccionado{selectedIds.size!==1?"s":""}
            </button>
          )}
          {can("import_excel") && <button onClick={() => setShowImport(true)} style={btn(t)}>Importar Excel</button>}
          {can("import_excel") && (
            <div style={{position:"relative"}}>
              <button onClick={() => setShowExportMenu(p=>!p)} style={btn(t)}>
                Exportar Excel
              </button>
              {showExportMenu && (
                <div style={{position:"absolute", top:"calc(100% + 6px)", right:0, background:t.card,
                  border:`1px solid ${t.border}`, borderRadius:10, padding:6, zIndex:50,
                  minWidth:200, boxShadow:"0 4px 20px rgba(0,0,0,0.3)"}}>
                  <button onClick={() => exportExcel("local")}
                    style={{...btn(t), width:"100%", justifyContent:"flex-start", marginBottom:4, fontSize:13}}>
                    {LOCAL_META[local]?.icon} Solo {local.split(" ").pop()}
                  </button>
                  <button onClick={() => exportExcel("all")}
                    style={{...btn(t), width:"100%", justifyContent:"flex-start", fontSize:13}}>
                    Todos los locales
                  </button>
                </div>
              )}
            </div>
          )}
          {can("edit_inventory") && <button onClick={() => setShowAdd(true)} style={btn(t,"primary")}>＋ Agregar Vehículo</button>}
        </div>
      </div>

      {/* Summary badge */}
      <div style={{ marginBottom:12 }}>
        <span style={{ background:LOCAL_META[local]?.color+"22", color:LOCAL_META[local]?.color,
          borderRadius:20, padding:"4px 14px", fontSize:13, fontWeight:700 }}>
          {condition==="new" ? "🆕" : "🔄"} {localVehicles.length} {condition==="new"?"nuevo":"usado"}{localVehicles.length!==1?"s":""} — {local}
        </span>
      </div>

      {/* Table */}
      <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden" }}>
        <div style={{ overflowX:"auto" }}>
          <table style={{ width:"100%", borderCollapse:"collapse", fontSize:14, minWidth:700 }}>
            <thead>
              <tr style={{ background:t.card2 }}>
                {can("edit_inventory") && (
                  <th style={{ padding:"11px 14px", borderBottom:`1px solid ${t.border}`, width:40 }}>
                    <input type="checkbox"
                      checked={allSelected(localVehicles)}
                      onChange={() => toggleSelectAll(localVehicles)}
                      style={{ accentColor:"#F59E0B", width:16, height:16, cursor:"pointer" }} />
                  </th>
                )}
                {["Marca","Modelo","Color","N° Interno","VIN / Chasis","Patente","📍 Ubicación",""].map((h,i) => (
                  <th key={i} style={{ padding:"11px 14px", textAlign:"left", fontWeight:700,
                    color:t.muted, fontSize:11, borderBottom:`1px solid ${t.border}`,
                    whiteSpace:"nowrap", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {localVehicles.length===0 ? (
                <tr><td colSpan={9} style={{ padding:"48px 16px", textAlign:"center", color:t.muted, fontSize:15 }}>
                  No hay vehículos registrados en este local
                </td></tr>
              ) : localVehicles.map(v => (
                <tr key={v.id} style={{ borderBottom:`1px solid ${t.border}` }}
                  onMouseOver={e => e.currentTarget.style.background = t.card2}
                  onMouseOut={e  => e.currentTarget.style.background = ""}>
                  {can("edit_inventory") && (
                    <td style={{ padding:"11px 14px" }} onClick={e=>e.stopPropagation()}>
                      <input type="checkbox" checked={selectedIds.has(v.id)}
                        onChange={() => toggleSelect(v.id)}
                        style={{ accentColor:"#F59E0B", width:16, height:16, cursor:"pointer" }} />
                    </td>
                  )}
                  <td style={{ padding:"11px 14px", color:t.text, fontWeight:700 }}>
                    {v.brand}
                    <span style={{ marginLeft:6, fontSize:10,
                      background:(v.condition||"new")==="new"?"#22C55E22":"#8B5CF622",
                      color:(v.condition||"new")==="new"?"#22C55E":"#8B5CF6",
                      borderRadius:4, padding:"1px 5px", fontWeight:700 }}>
                      {(v.condition||"new")==="new"?"N":"U"}
                    </span>
                  </td>
                  <td style={{ padding:"11px 14px", color:t.text }}>{v.model}</td>
                  <td style={{ padding:"11px 14px", color:t.text }}>{v.color}</td>
                  <td style={{ padding:"11px 14px" }}>
                    <span style={{ background:"#F59E0B22", color:"#F59E0B", borderRadius:6,
                      padding:"3px 9px", fontWeight:700, fontSize:13, fontFamily:"monospace" }}>{v.internalNum}</span>
                  </td>
                  <td style={{ padding:"11px 14px", color:t.text, fontFamily:"monospace", fontSize:12 }}>{v.vin}</td>
                  <td style={{ padding:"11px 14px" }}>
                    {v.plate
                      ? <span style={{ background:t.info+"22", color:t.info, borderRadius:6,
                          padding:"3px 9px", fontWeight:700, fontSize:13, fontFamily:"monospace" }}>{v.plate}</span>
                      : <span style={{ color:t.muted, fontSize:12, fontStyle:"italic" }}>Sin patente</span>}
                  </td>
                  <td style={{ padding:"11px 14px" }}>
                    {(() => {
                      const loc = locations.find(l=>l.id===v.locationId);
                      return loc
                        ? <button onClick={()=>setQuickLocVehicle(v)} style={{ ...btn(t), padding:"3px 10px", fontSize:11,
                            background:"#3B82F622", color:"#3B82F6", borderColor:"#3B82F644" }}>
                            📍 {loc.name}
                          </button>
                        : <button onClick={()=>setQuickLocVehicle(v)} style={{ ...btn(t), padding:"3px 10px", fontSize:11,
                            color:t.muted, borderStyle:"dashed" }}>
                            📍 Sin ubicar
                          </button>;
                    })()}
                  </td>
                  <td style={{ padding:"11px 14px" }}>
                    {can("edit_inventory") && (
                      <div style={{ display:"flex", gap:6 }}>
                        <button onClick={() => setEditing(v)}       style={{ ...btn(t), padding:"5px 10px" }}>✏️</button>
                        <button onClick={() => setConfirmDel(v.id)} style={{ ...btn(t), padding:"5px 10px", color:t.danger }}>🗑️</button>
                        <button onClick={() => setHistoryVehicle(v)}
                          style={{ ...btn(t), padding:"5px 10px", color:t.muted }} title="Ver historial">🕐</button>
                        {can("manage_preparations") && (() => {
                          const active = preps.find(p=>p.vehicleId===v.id && (p.status==="pending"||p.status==="in_progress"));
                          return (
                            <button onClick={() => setAssignPrepVehicle(v)}
                              style={{ ...btn(t), padding:"5px 10px",
                                color: active ? "#F59E0B" : t.muted,
                                borderColor: active ? "#F59E0B44" : t.border }}
                              title={active ? "En preparación" : "Asignar preparación"}>
                              🔧{active ? " ●" : ""}
                            </button>
                          );
                        })()}
                      </div>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {(showAdd || editing) &&
        <VehicleModal t={t} vehicle={editing} localLocations={localLocations} onSave={handleSave}
          onClose={() => { setShowAdd(false); setEditing(null); }} />}
      {confirmDel &&
        <ConfirmModal t={t} message="¿Eliminar este vehículo del inventario?"
          onConfirm={() => handleDelete(confirmDel)} onCancel={() => setConfirmDel(null)} />}
      {confirmBulkDel &&
        <ConfirmModal t={t}
          message={`¿Eliminar los ${selectedIds.size} vehículos seleccionados? Esta acción no se puede deshacer.`}
          confirmLabel={`Eliminar ${selectedIds.size} vehículos`}
          onConfirm={handleBulkDelete} onCancel={() => setConfirmBulkDel(false)} />}
      {quickLocVehicle &&
        <QuickLocationModal t={t} vehicle={quickLocVehicle} localLocations={localLocations}
          onSave={(locationId) => {
            const loc = localLocations.find(l=>l.id===locationId);
            addHistory(quickLocVehicle.id, "location_changed",
              `Ubicación → ${loc ? loc.name : "Sin ubicar"}`, currentUser.id, currentUser.name);
            setVehicles(prev => prev.map(v => v.id===quickLocVehicle.id ? {...v, locationId} : v));
            setQuickLocVehicle(null);
          }}
          onClose={() => setQuickLocVehicle(null)} />}
      {historyVehicle &&
        <VehicleHistoryModal t={t} vehicle={historyVehicle} history={history} users={users}
          onClose={() => setHistoryVehicle(null)} />}
      {assignPrepVehicle &&
        <AssignPreparationModal t={t} vehicle={assignPrepVehicle}
          currentUser={currentUser} users={users}
          existingPrep={preps.find(p=>p.vehicleId===assignPrepVehicle.id && (p.status==="pending"||p.status==="in_progress"))}
          cancelPrep={(id) => {
            setPreps(prev => prev.map(p => p.id===id ? {...p, status:"cancelled", cancelledAt:new Date().toLocaleDateString("es-CL")} : p));
            setEvents(prev => prev.filter(e => e.prepId!==id));
          }}
          onSave={(prep) => {
            setPreps(prev => [...prev.filter(p=>!(p.vehicleId===assignPrepVehicle.id && p.status!=="completed")), prep]);
            setEvents(prev => [...prev, {
              id:genId(), title:`🔧 ${assignPrepVehicle.brand} ${assignPrepVehicle.model}`,
              date:prep.dueDate, time:"09:00", type:"Preparación",
              localId:assignPrepVehicle.localId, userId:currentUser.id,
              status:"pending", isPersonal:false, prepId:prep.id
            }]);
            setAssignPrepVehicle(null);
          }}
          onClose={() => setAssignPrepVehicle(null)} />}
      {showImport &&
        <ImportModal t={t} local={local} currentUser={currentUser}
          onImport={handleImport} onPending={handlePending} onClose={() => setShowImport(false)} />}
    </div>
  );
}

/* ── Vehicle Modal ── */
function VehicleModal({ t, vehicle, onSave, onClose, localLocations=[] }) {
  const [f, setF] = useState({
    brand: vehicle?.brand||"", model: vehicle?.model||"", color: vehicle?.color||"",
    internalNum: vehicle?.internalNum||"", vin: vehicle?.vin||"", plate: vehicle?.plate||"",
    condition:  vehicle?.condition||"new",
    locationId: vehicle?.locationId||null,
  });
  const set = (k,v) => setF(p => ({...p,[k]:v}));
  const valid = f.brand && f.model && f.vin && f.internalNum;

  return (
    <div style={modalOverlay}>
      <div style={modalBox(t)}>
        <h3 style={{ margin:"0 0 20px", color:t.text, fontSize:17 }}>
          {vehicle ? "✏️ Editar Vehículo" : "＋ Agregar Vehículo"}
        </h3>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:14 }}>
          {[["brand","Marca *"],["model","Modelo *"],["color","Color"],["internalNum","N° Interno *"]].map(([k,label]) => (
            <div key={k}>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>{label.toUpperCase()}</label>
              <input style={inp(t)} value={f[k]} onChange={e=>set(k,e.target.value)} />
            </div>
          ))}
          <div style={{ gridColumn:"1/-1" }}>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>VIN / CHASIS *</label>
            <input style={inp(t)} value={f.vin} onChange={e=>set("vin",e.target.value)} placeholder="17 caracteres" />
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>CONDICIÓN *</label>
            <div style={{ display:"flex", background:t.card2, border:`1px solid ${t.border}`, borderRadius:8, overflow:"hidden" }}>
              {[["new","🆕 Nuevo"],["used","🔄 Usado"]].map(([v,label])=>(
                <button key={v} onClick={()=>set("condition",v)} style={{
                  flex:1, padding:"8px 0", border:"none", cursor:"pointer", fontSize:13, fontWeight:600,
                  background: f.condition===v ? "#F59E0B" : "transparent",
                  color:      f.condition===v ? "#1A1A20" : t.muted,
                }}>{label}</button>
              ))}
            </div>
          </div>
          <div style={{ gridColumn:"1/-1" }}>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>UBICACIÓN</label>
            <select style={inp(t)} value={f.locationId||""} onChange={e=>set("locationId",e.target.value||null)}>
              <option value="">— Sin ubicación asignada —</option>
              {(localLocations||[]).map(l=><option key={l.id} value={l.id}>{l.name}</option>)}
            </select>
          </div>
          <div style={{ gridColumn:"1/-1" }}>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>PATENTE (OPCIONAL)</label>
            <input style={inp(t)} value={f.plate} onChange={e=>set("plate",e.target.value)} placeholder="Dejar vacío si el auto no tiene patente aún" />
            <p style={{ fontSize:11, color:t.muted, margin:"5px 0 0" }}>
              ✅ Los autos nuevos pueden no tener patente — este campo no es obligatorio
            </p>
          </div>
        </div>
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end", marginTop:22 }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => valid && onSave(f)} style={{ ...btn(t,"primary"), opacity:valid?1:0.45 }}>
            {vehicle ? "Guardar cambios" : "Agregar al inventario"}
          </button>
        </div>
      </div>
    </div>
  );
}

/* ── Confirm Modal ── */
function ConfirmModal({ t, message, onConfirm, onCancel, confirmLabel="Eliminar", confirmVariant="danger" }) {
  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:360, textAlign:"center" }}>
        <div style={{ fontSize:40, marginBottom:14 }}>⚠️</div>
        <p style={{ color:t.text, fontSize:15, marginBottom:26, lineHeight:1.5 }}>{message}</p>
        <div style={{ display:"flex", gap:10, justifyContent:"center" }}>
          <button onClick={onCancel}  style={btn(t)}>Cancelar</button>
          <button onClick={onConfirm} style={btn(t,confirmVariant)}>{confirmLabel}</button>
        </div>
      </div>
    </div>
  );
}

/* ── Import Excel Modal ── */

// Normalize a column header: lowercase, strip accents, replace symbols/spaces with single space
const normKey = (k) =>
  String(k).toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, " ").trim();

// Find a value in a row by matching normalized header against keyword list
const findCol = (row, ...kws) => {
  for (const key of Object.keys(row)) {
    const n = normKey(key);
    if (kws.some(kw => n.includes(kw))) {
      const v = row[key];
      if (v === null || v === undefined || v === "") return "";
      // Numbers (e.g. N° Interno stored as numeric in Excel) → clean integer string
      if (typeof v === "number") return String(Number.isInteger(v) ? v : Math.round(v));
      return String(v).trim();
    }
  }
  return "";
};

// Map column name → which field it was assigned to (for display)
const buildColMap = (headers) => {
  const fields = {
    brand:       ["marca"],
    model:       ["modelo"],
    color:       ["color"],
    internalNum: ["interno", "n interno", "num interno", "numero interno", "int"],
    vin:         ["vin", "chasis", "chassis", "n de chasis", "num chasis", "numero chasis", "n chasis"],
    plate:       ["patente", "placa", "matricula", "ppv"],
    localId:     ["local", "sucursal", "sede", "tienda"],
  };
  const map = {};
  for (const h of headers) {
    const n = normKey(h);
    for (const [field, kws] of Object.entries(fields)) {
      if (!map[field] && kws.some(kw => n.includes(kw))) {
        map[field] = h;
        break;
      }
    }
  }
  return map;
};

// Match a raw Excel local value to the exact LOCALS array entry (fuzzy, accent/case insensitive)
const matchLocal = (val) => {
  if (!val) return null;
  const n = normKey(String(val));
  // Exact normalized match first
  for (const L of LOCALS) { if (normKey(L) === n) return L; }
  // Partial: Excel value contained in local name or vice-versa
  for (const L of LOCALS) { if (normKey(L).includes(n) || n.includes(normKey(L))) return L; }
  // Word-level: any word ≥4 chars that appears in a local name
  for (const word of n.split(" ").filter(w => w.length >= 4))
    for (const L of LOCALS) { if (normKey(L).includes(word)) return L; }
  return null;
};


function ImportModal({ t, local, currentUser, onImport, onPending, onClose }) {
  const fileRef = useRef();
  const [step,    setStep]    = useState("upload");
  const [rows,    setRows]    = useState([]);
  const [actions, setActions] = useState({});
  const [colMap,  setColMap]  = useState({});

  const handleFile = (e) => {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb   = XLSX.read(ev.target.result, { type:"binary" });
        const ws   = wb.Sheets[wb.SheetNames[0]];
        const raw  = XLSX.utils.sheet_to_json(ws, { defval:"" });
        if (!raw.length) { alert("El archivo esta vacio."); return; }
        const headers = Object.keys(raw[0]);
        const cm = buildColMap(headers);
        const parsed = raw.map(row => {
          const localRaw = findCol(row,"local","sucursal","sede","tienda");
          const condRaw  = findCol(row,"condicion","tipo","estado","nuevo","usado","condition").toLowerCase();
          return {
            id: genId(),
            brand:       findCol(row,"marca"),
            model:       findCol(row,"modelo"),
            color:       findCol(row,"color"),
            internalNum: findCol(row,"interno","n interno","num interno","numero interno","nro interno","int"),
            vin:         findCol(row,"vin","chasis","chassis","n de chasis","num chasis","numero chasis","n chasis","nro chasis"),
            plate:       findCol(row,"patente","placa","matricula","ppv"),
            localId:     matchLocal(localRaw) || local,
            localResolved: !!matchLocal(localRaw),
            condition:   condRaw.includes("us")||condRaw==="u" ? "used" : "new",
          };
        });
        const acts = {}; parsed.forEach(r => acts[r.id] = "import");
        setRows(parsed); setActions(acts); setColMap(cm); setStep("preview");
      } catch(err) { alert("Error al leer el archivo."); }
    };
    reader.readAsBinaryString(file);
  };

  const setAction = (id, action) => setActions(p => ({...p, [id]:action}));
  const handleConfirm = () => {
    const toImport  = rows.filter(r => actions[r.id]==="import");
    const toPending = rows.filter(r => actions[r.id]==="pending");
    if (toImport.length)  onImport(toImport);
    if (toPending.length) onPending(toPending);
    onClose();
  };

  return (
    <div style={modalOverlay}>
      <div style={{...modalBox(t), maxWidth:740}}>
        <h3 style={{margin:"0 0 4px", color:t.text, fontSize:17}}>Importar desde Excel</h3>
        <p style={{fontSize:12, color:t.muted, marginBottom:16}}>
          Local destino: <strong style={{color:t.text}}>{local}</strong>
        </p>

        {step==="upload" ? (
          <div>
            <div style={{textAlign:"center", padding:"32px 20px 20px"}}>
              <div style={{fontSize:48, marginBottom:12}}>📊</div>
              <p style={{color:t.muted, margin:"0 0 20px", lineHeight:1.6}}>
                Selecciona el archivo Excel. El sistema detecta las columnas
                automaticamente sin importar el orden.
              </p>
              <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} style={{display:"none"}}/>
              <button onClick={() => fileRef.current?.click()} style={{...btn(t,"primary"), padding:"11px 28px", fontSize:14}}>
                Seleccionar Archivo
              </button>
            </div>
            <div style={{background:t.card2, border:`1px solid ${t.border}`, borderRadius:10, padding:"10px 14px", fontSize:12, color:t.muted}}>
              Detecta automaticamente: <strong style={{color:t.text}}>Marca, Modelo, Color, N Interno, VIN, Patente, Local, Condicion</strong>. Patente y condicion son opcionales.
            </div>
            <div style={{display:"flex", justifyContent:"flex-end", marginTop:14}}>
              <button onClick={onClose} style={btn(t)}>Cancelar</button>
            </div>
          </div>
        ) : (
          <>
            {Object.keys(colMap).length > 0 && (
              <div style={{background:t.card2, border:`1px solid ${t.border}`, borderRadius:8,
                padding:"8px 12px", marginBottom:12, fontSize:12, display:"flex", flexWrap:"wrap", gap:"6px 14px"}}>
                <span style={{color:t.text, fontWeight:700}}>Columnas detectadas:</span>
                {Object.entries(colMap).map(([field,col]) => (
                  <span key={field} style={{color:t.muted}}>{field}: <strong style={{color:t.text}}>{col}</strong></span>
                ))}
              </div>
            )}
            <div style={{display:"flex", gap:10, marginBottom:12, alignItems:"center"}}>
              <p style={{fontSize:13, color:t.muted, margin:0}}>
                <strong style={{color:t.text}}>{rows.length}</strong> vehiculos encontrados:
              </p>
              <div style={{marginLeft:"auto", display:"flex", gap:6}}>
                <button onClick={() => {const a={};rows.forEach(r=>a[r.id]="import");setActions(a);}}
                  style={{...btn(t,"primary"), padding:"4px 10px", fontSize:12}}>Importar todos</button>
                <button onClick={() => {const a={};rows.forEach(r=>a[r.id]="pending");setActions(a);}}
                  style={{...btn(t), padding:"4px 10px", fontSize:12, color:t.accent, borderColor:t.accent+"44"}}>Todos en pendiente</button>
              </div>
            </div>
            <div style={{maxHeight:320, overflowY:"auto", border:`1px solid ${t.border}`, borderRadius:10, overflowX:"auto"}}>
              <table style={{width:"100%", borderCollapse:"collapse", fontSize:12}}>
                <thead><tr style={{background:t.card2, position:"sticky", top:0}}>
                  {["Marca","Modelo","N Int.","VIN","Patente","Local","Cond.","Accion"].map(h => (
                    <th key={h} style={{padding:"8px 10px", textAlign:"left", color:t.muted,
                      fontWeight:700, fontSize:10, borderBottom:`1px solid ${t.border}`, whiteSpace:"nowrap"}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {rows.map(row => (
                    <tr key={row.id} style={{borderBottom:`1px solid ${t.border}`}}>
                      <td style={{padding:"7px 10px", color:row.brand?t.text:t.danger, fontWeight:600}}>{row.brand||"sin marca"}</td>
                      <td style={{padding:"7px 10px", color:t.text}}>{row.model||"--"}</td>
                      <td style={{padding:"7px 10px", color:t.accent, fontFamily:"monospace", fontSize:11}}>{row.internalNum||"--"}</td>
                      <td style={{padding:"7px 10px", color:row.vin?t.text:t.danger, fontFamily:"monospace", fontSize:10}}>{row.vin||"sin VIN"}</td>
                      <td style={{padding:"7px 10px", color:row.plate?t.text:t.muted, fontSize:11, fontStyle:row.plate?"normal":"italic"}}>{row.plate||"sin patente"}</td>
                      <td style={{padding:"7px 10px", fontSize:10}}>
                        {row.localResolved
                          ? <span style={{background:(LOCAL_META[row.localId]?.color||"#888")+"22", color:LOCAL_META[row.localId]?.color||t.muted, borderRadius:5, padding:"2px 7px", fontWeight:700}}>
                              {LOCAL_META[row.localId]?.icon} {row.localId.split(" ").pop()}
                            </span>
                          : <span style={{color:"#F59E0B"}}>{row.localId.split(" ").pop()}</span>}
                      </td>
                      <td style={{padding:"7px 10px"}}>
                        <span style={{fontSize:10, background:(row.condition||"new")==="new"?"#22C55E22":"#8B5CF622",
                          color:(row.condition||"new")==="new"?"#22C55E":"#8B5CF6", borderRadius:4, padding:"2px 6px"}}>
                          {(row.condition||"new")==="new"?"Nuevo":"Usado"}
                        </span>
                      </td>
                      <td style={{padding:"7px 10px"}}>
                        <div style={{display:"flex", gap:4}}>
                          <button onClick={() => setAction(row.id,"import")} style={{...btn(t,actions[row.id]==="import"?"primary":"default"), padding:"3px 7px", fontSize:10}}>OK</button>
                          <button onClick={() => setAction(row.id,"pending")} style={{...btn(t,"default"), padding:"3px 7px", fontSize:10, borderColor:actions[row.id]==="pending"?t.accent:t.border, color:actions[row.id]==="pending"?t.accent:t.muted}}>Pend.</button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{marginTop:6, fontSize:11, color:t.muted}}>
              {rows.filter(r=>actions[r.id]==="import").length} al inventario
              {" "}&middot;{" "}
              {rows.filter(r=>actions[r.id]==="pending").length} en pendiente
              {" "}&middot;{" "}
              {rows.filter(r=>r.localResolved).length} con local detectado
            </div>
            <div style={{display:"flex", gap:8, justifyContent:"flex-end", marginTop:12}}>
              <button onClick={() => {setStep("upload");setRows([]);setColMap({});}} style={btn(t)}>Volver</button>
              <button onClick={onClose} style={btn(t)}>Cancelar</button>
              <button onClick={handleConfirm} style={btn(t,"primary")}>Confirmar</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   PENDING VIEW
══════════════════════════════════════════════════════════════════════════════ */
function PendingView({ t, pending, setPending, currentUser, setVehicles }) {
  const [confirmBatch, setConfirmBatch] = useState(null);
  const [confirmItem,  setConfirmItem]  = useState(null);
  const myBatches = pending.filter(b => b.userId===currentUser.id);

  const completeItem = (batchId, item) => {
    setVehicles(prev => [...prev, { id:genId(), ...item,
      localId: item.localId || pending.find(b=>b.id===batchId)?.localId || "Central" }]);
    setPending(prev =>
      prev.map(b => b.id===batchId ? {...b, items:b.items.filter(i=>i.id!==item.id)} : b)
          .filter(b => b.items.length>0)
    );
  };
  const deleteItem = (batchId, itemId) => {
    setPending(prev =>
      prev.map(b => b.id===batchId ? {...b, items:b.items.filter(i=>i.id!==itemId)} : b)
          .filter(b => b.items.length>0)
    );
    setConfirmItem(null);
  };
  const deleteBatch = (batchId) => {
    setPending(prev => prev.filter(b => b.id!==batchId));
    setConfirmBatch(null);
  };

  if (myBatches.length===0) return (
    <div style={{ textAlign:"center", padding:"80px 20px" }}>
      <div style={{ fontSize:52, marginBottom:14 }}>✅</div>
      <h3 style={{ margin:0, color:t.text, fontSize:20 }}>Sin pendientes</h3>
      <p style={{ color:t.muted, marginTop:6 }}>No tienes importaciones pendientes</p>
    </div>
  );

  return (
    <div>
      <div style={{ marginBottom:22 }}>
        <h2 style={{ margin:0, color:t.text, fontSize:20, fontWeight:800 }}>Mis Pendientes</h2>
        <p style={{ color:t.muted, margin:"4px 0 0", fontSize:13 }}>
          🔒 Esta bandeja es privada — solo tú ves tus importaciones incompletas
        </p>
      </div>
      {myBatches.map(batch => (
        <div key={batch.id} style={{ background:t.card, border:`1px solid ${t.border}`,
          borderRadius:12, marginBottom:18, overflow:"hidden" }}>
          <div style={{ padding:"12px 16px", background:t.card2, borderBottom:`1px solid ${t.border}`,
            display:"flex", alignItems:"center", justifyContent:"space-between" }}>
            <div>
              <span style={{ fontWeight:700, color:t.text, fontSize:14 }}>Importación del {batch.date}</span>
              <span style={{ color:t.muted, fontSize:13, marginLeft:12 }}>📍 {batch.localId}</span>
              <span style={{ color:t.muted, fontSize:13, marginLeft:8 }}>· {batch.items.length} vehículo{batch.items.length!==1?"s":""}</span>
            </div>
            <button onClick={() => setConfirmBatch(batch.id)} style={{ ...btn(t), color:t.danger, fontSize:12 }}>
              🗑️ Eliminar todo
            </button>
          </div>
          <div style={{ overflowX:"auto" }}>
            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
              <thead><tr style={{ background:t.card2 }}>
                {["Marca","Modelo","VIN","Patente","Acciones"].map(h => (
                  <th key={h} style={{ padding:"9px 14px", textAlign:"left", color:t.muted,
                    fontWeight:700, fontSize:11, borderBottom:`1px solid ${t.border}`,
                    textTransform:"uppercase" }}>{h}</th>
                ))}
              </tr></thead>
              <tbody>
                {batch.items.map(item => (
                  <tr key={item.id} style={{ borderBottom:`1px solid ${t.border}` }}>
                    <td style={{ padding:"10px 14px", color:t.text, fontWeight:700 }}>{item.brand}</td>
                    <td style={{ padding:"10px 14px", color:t.text }}>{item.model}</td>
                    <td style={{ padding:"10px 14px", color:t.text, fontFamily:"monospace", fontSize:12 }}>{item.vin}</td>
                    <td style={{ padding:"10px 14px", color:item.plate?t.text:t.muted, fontStyle:item.plate?"normal":"italic", fontSize:12 }}>
                      {item.plate||"Sin patente"}
                    </td>
                    <td style={{ padding:"10px 14px" }}>
                      <div style={{ display:"flex", gap:6 }}>
                        <button onClick={() => completeItem(batch.id, item)}
                          style={{ ...btn(t,"success"), padding:"5px 12px", fontSize:12 }}>✅ Completado</button>
                        <button onClick={() => setConfirmItem({batchId:batch.id, itemId:item.id})}
                          style={{ ...btn(t), color:t.danger, padding:"5px 12px", fontSize:12 }}>🗑️ Eliminar</button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ))}
      {confirmBatch &&
        <ConfirmModal t={t} message="¿Eliminar toda esta importación pendiente?"
          onConfirm={() => deleteBatch(confirmBatch)} onCancel={() => setConfirmBatch(null)} />}
      {confirmItem &&
        <ConfirmModal t={t} message="¿Eliminar este vehículo de los pendientes?"
          onConfirm={() => deleteItem(confirmItem.batchId, confirmItem.itemId)}
          onCancel={() => setConfirmItem(null)} />}
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   CALENDAR VIEW — Local + Personal
══════════════════════════════════════════════════════════════════════════════ */
function CalendarView({ t, events, setEvents, local, currentUser, can }) {
  const canLocal    = can("view_calendar");
  const [calTab,    setCalTab]    = useState(canLocal ? "local" : "personal");
  const [calView,   setCalView]   = useState("month");
  const [curDate,   setCurDate]   = useState(new Date());
  const [showAdd,   setShowAdd]   = useState(false);
  const [confirmDel,setConfirmDel]= useState(null);

  // ── Each tab's event set
  const localEvents    = events.filter(e => !e.isPersonal && e.localId === local);
  const personalEvents = events.filter(e =>  e.isPersonal && e.userId  === currentUser.id);
  const activeEvents   = calTab === "local" ? localEvents : personalEvents;

  // ── Who can edit each tab
  const canEdit = calTab === "local" ? can("edit_calendar") : true;

  // ── Tab accent colors
  const ACCENT_LOCAL    = "#F59E0B";
  const ACCENT_PERSONAL = "#8B5CF6";
  const tabAccent = calTab === "local" ? ACCENT_LOCAL : ACCENT_PERSONAL;

  const completeEvent = (id) => setEvents(p => p.map(e => e.id===id ? {...e,status:"completed"} : e));
  const deleteEvent   = (id) => { setEvents(p => p.filter(e => e.id!==id)); setConfirmDel(null); };
  const addEvent = (data) => {
    setEvents(p => [...p, {
      id:genId(), ...data, userId:currentUser.id, localId:local,
      status:"pending", isPersonal: calTab === "personal"
    }]);
    setShowAdd(false);
  };

  const navigate = (dir) => {
    const d = new Date(curDate);
    if (calView==="month") d.setMonth(d.getMonth()+dir);
    else if (calView==="week") d.setDate(d.getDate()+dir*7);
    else d.setDate(d.getDate()+dir);
    setCurDate(d);
  };

  const getDaysInMonth = (date) => {
    const [y,m] = [date.getFullYear(), date.getMonth()];
    const first = new Date(y,m,1).getDay();
    const total = new Date(y,m+1,0).getDate();
    const days = [];
    for (let i=0;i<first;i++) days.push(null);
    for (let d=1;d<=total;d++) days.push(new Date(y,m,d));
    return days;
  };

  const getWeekDays = (date) => {
    const d = new Date(date);
    return Array.from({length:7},(_,i)=>new Date(d.getFullYear(),d.getMonth(),d.getDate()-d.getDay()+i));
  };

  const EventCard = ({ event, compact=false }) => {
    const accent = event.isPersonal ? ACCENT_PERSONAL : ACCENT_LOCAL;
    const canAct  = event.isPersonal ? (event.userId===currentUser.id) : can("edit_calendar");
    return (
      <div style={{
        background: event.status==="completed" ? t.card2 : t.card,
        border:`1px solid ${event.status==="completed" ? t.border : accent+"55"}`,
        borderLeft:`3px solid ${event.status==="completed" ? t.muted : accent}`,
        borderRadius:8, padding: compact?"5px 8px":"11px 14px", marginBottom:8,
        opacity: event.status==="completed" ? 0.6 : 1,
      }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", gap:6 }}>
          <div style={{ flex:1, minWidth:0 }}>
            <div style={{ fontWeight:700, color:t.text, fontSize:compact?11:14,
              textDecoration:event.status==="completed"?"line-through":"none",
              overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>
              {event.isPersonal && !compact && <span style={{ fontSize:10, background:ACCENT_PERSONAL+"22",
                color:ACCENT_PERSONAL, borderRadius:4, padding:"1px 5px", marginRight:6, fontWeight:600 }}>Personal</span>}
              {event.title}
            </div>
            {!compact && <div style={{ fontSize:12, color:t.muted, marginTop:3 }}>
              {event.time} · {event.type} · {event.date}
            </div>}
          </div>
          {event.status==="completed" &&
            <span style={{ fontSize:10, background:"#22C55E22", color:"#22C55E",
              borderRadius:5, padding:"2px 6px", whiteSpace:"nowrap", flexShrink:0 }}>✓ Listo</span>}
        </div>
        {event.status!=="completed" && canAct && !compact && (
          <div style={{ display:"flex", gap:6, marginTop:10 }}>
            <button onClick={() => completeEvent(event.id)}
              style={{ ...btn(t,"success"), padding:"5px 12px", fontSize:12 }}>✅ Completado</button>
            <button onClick={() => setConfirmDel(event.id)}
              style={{ ...btn(t), color:t.danger, padding:"5px 12px", fontSize:12 }}>🗑️ Eliminar</button>
          </div>
        )}
        {event.status!=="completed" && canAct && compact && (
          <div style={{ display:"flex", gap:3, marginTop:4 }}>
            <button onClick={() => completeEvent(event.id)}
              style={{ ...btn(t,"success"), padding:"2px 6px", fontSize:10, flex:1, justifyContent:"center" }}>✅</button>
            <button onClick={() => setConfirmDel(event.id)}
              style={{ ...btn(t), color:t.danger, padding:"2px 6px", fontSize:10 }}>🗑️</button>
          </div>
        )}
      </div>
    );
  };

  const curDateStr  = fmtDate(curDate);
  const todayStr_   = fmtDate(new Date());

  return (
    <div>
      {/* ── Tab switcher ── */}
      <div style={{ display:"flex", gap:12, marginBottom:22, alignItems:"center", flexWrap:"wrap" }}>
        <div style={{ display:"flex", background:t.card2, border:`1px solid ${t.border}`,
          borderRadius:10, padding:4, gap:4 }}>
          {canLocal && (
            <button onClick={() => setCalTab("local")} style={{
              padding:"9px 20px", borderRadius:8, border:"none", cursor:"pointer",
              fontWeight:700, fontSize:14, transition:"all 0.15s",
              background: calTab==="local" ? ACCENT_LOCAL : "transparent",
              color:      calTab==="local" ? "#1A1A20" : t.muted,
            }}>📅 Local — {local.split(" ").slice(-2).join(" ")}</button>
          )}
          <button onClick={() => setCalTab("personal")} style={{
            padding:"9px 20px", borderRadius:8, border:"none", cursor:"pointer",
            fontWeight:700, fontSize:14, transition:"all 0.15s",
            background: calTab==="personal" ? ACCENT_PERSONAL : "transparent",
            color:      calTab==="personal" ? "#fff" : t.muted,
          }}>👤 Personal</button>
        </div>

        {/* Info badge */}
        <div style={{ fontSize:12, color:t.muted, background:t.card2,
          border:`1px solid ${t.border}`, borderRadius:20, padding:"4px 12px" }}>
          {calTab==="local"
            ? `${localEvents.filter(e=>e.status==="pending").length} evento${localEvents.filter(e=>e.status==="pending").length!==1?"s":""} pendiente${localEvents.filter(e=>e.status==="pending").length!==1?"s":""}${!canEdit?" · Solo lectura":""}`
            : `${personalEvents.filter(e=>e.status==="pending").length} tarea${personalEvents.filter(e=>e.status==="pending").length!==1?"s":""} pendiente${personalEvents.filter(e=>e.status==="pending").length!==1?"s":""}  · Solo tú ves esto 🔒`}
        </div>

        <div style={{ marginLeft:"auto", display:"flex", gap:8, alignItems:"center" }}>
          {/* View toggle */}
          <div style={{ display:"flex", background:t.card, border:`1px solid ${t.border}`, borderRadius:8, overflow:"hidden" }}>
            {[["month","Mes"],["week","Sem"],["day","Día"]].map(([id,label]) => (
              <button key={id} onClick={() => setCalView(id)} style={{
                padding:"6px 14px", border:"none", cursor:"pointer", fontSize:12, fontWeight:600,
                background: calView===id ? tabAccent : "transparent",
                color:      calView===id ? (calTab==="personal"?"#fff":"#1A1A20") : t.text,
              }}>{label}</button>
            ))}
          </div>
          <button onClick={() => navigate(-1)} style={{ ...btn(t), padding:"6px 10px" }}>◀</button>
          <span style={{ fontWeight:700, color:t.text, minWidth:150, textAlign:"center", fontSize:13 }}>
            {calView==="month" && `${MONTHS_ES[curDate.getMonth()]} ${curDate.getFullYear()}`}
            {calView==="week"  && `${getWeekDays(curDate)[0].getDate()} – ${getWeekDays(curDate)[6].getDate()} ${MONTHS_ES[curDate.getMonth()]}`}
            {calView==="day"   && `${curDate.getDate()} ${MONTHS_ES[curDate.getMonth()]}`}
          </span>
          <button onClick={() => navigate(1)}  style={{ ...btn(t), padding:"6px 10px" }}>▶</button>
          <button onClick={() => setCurDate(new Date())} style={{ ...btn(t), fontSize:11 }}>Hoy</button>
          {canEdit && (
            <button onClick={() => setShowAdd(true)} style={{
              ...btn(t,"primary"),
              background: tabAccent,
              color: calTab==="personal" ? "#fff" : "#1A1A20",
            }}>＋ Nuevo</button>
          )}
        </div>
      </div>

      {/* ── Month view ── */}
      {calView==="month" && (
        <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden" }}>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(7, 1fr)",
            background:t.card2, borderBottom:`1px solid ${t.border}` }}>
            {DAYS_ES.map(d => <div key={d} style={{ padding:"9px 6px", textAlign:"center",
              fontSize:11, fontWeight:700, color:t.muted }}>{d}</div>)}
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(7, 1fr)" }}>
            {getDaysInMonth(curDate).map((day,i) => {
              const ds = day ? fmtDate(day) : null;
              const dayEvs = day ? activeEvents.filter(e=>e.date===ds) : [];
              const isToday = day && ds===todayStr_;
              return (
                <div key={i} style={{ minHeight:82, padding:"5px 5px",
                  borderBottom:`1px solid ${t.border}`,
                  borderRight:(i+1)%7===0?"none":`1px solid ${t.border}`,
                  background: day ? t.card : t.card2+"88" }}>
                  {day && <>
                    <div style={{ width:22, height:22, borderRadius:"50%", display:"flex",
                      alignItems:"center", justifyContent:"center", marginBottom:3, fontSize:11,
                      fontWeight:isToday?700:400, background:isToday?tabAccent:"transparent",
                      color:isToday?(calTab==="personal"?"#fff":"#1A1A20"):t.muted }}>
                      {day.getDate()}
                    </div>
                    {dayEvs.slice(0,2).map(e => (
                      <div key={e.id} style={{ fontSize:10,
                        background: e.status==="completed" ? t.muted+"22" : tabAccent+"22",
                        color:      e.status==="completed" ? t.muted : tabAccent,
                        borderRadius:3, padding:"2px 4px", marginBottom:2,
                        overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>
                        {e.title}
                      </div>
                    ))}
                    {dayEvs.length>2 && <div style={{ fontSize:9, color:t.muted }}>+{dayEvs.length-2}</div>}
                  </>}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ── Week view ── */}
      {calView==="week" && (
        <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden" }}>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(7, 1fr)" }}>
            {getWeekDays(curDate).map(day => {
              const ds = fmtDate(day);
              const dayEvs = activeEvents.filter(e=>e.date===ds);
              const isToday = ds===todayStr_;
              return (
                <div key={ds} style={{ borderRight:`1px solid ${t.border}`, minHeight:220 }}>
                  <div style={{ padding:"9px 6px", textAlign:"center",
                    borderBottom:`1px solid ${t.border}`,
                    background: isToday ? tabAccent+"18" : t.card2 }}>
                    <div style={{ fontSize:10, color:t.muted, fontWeight:700 }}>{DAYS_ES[day.getDay()]}</div>
                    <div style={{ fontSize:18, fontWeight:800,
                      color: isToday ? tabAccent : t.text, lineHeight:1.2 }}>{day.getDate()}</div>
                  </div>
                  <div style={{ padding:5 }}>
                    {dayEvs.map(e => <EventCard key={e.id} event={e} compact />)}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ── Day view ── */}
      {calView==="day" && (
        <div>
          {activeEvents.filter(e=>e.date===curDateStr).length===0 ? (
            <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12,
              padding:"52px 20px", textAlign:"center", color:t.muted }}>
              {calTab==="local" ? "📅 Sin eventos del local para este día" : "👤 Sin tareas personales para este día"}
            </div>
          ) : (
            activeEvents.filter(e=>e.date===curDateStr).map(e => <EventCard key={e.id} event={e} />)
          )}
        </div>
      )}

      {/* ── Pending list ── */}
      {activeEvents.filter(e=>e.status==="pending").length > 0 && (
        <div style={{ marginTop:24 }}>
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:12 }}>
            <h3 style={{ margin:0, color:t.text, fontSize:15, fontWeight:700 }}>
              {calTab==="local" ? `📋 Pendientes — ${local}` : "📋 Mis tareas pendientes"}
            </h3>
            <span style={{ fontSize:11, background:tabAccent+"22", color:tabAccent,
              borderRadius:10, padding:"2px 10px", fontWeight:700 }}>
              {activeEvents.filter(e=>e.status==="pending").length}
            </span>
          </div>
          {activeEvents.filter(e=>e.status==="pending").map(e => <EventCard key={e.id} event={e} />)}
        </div>
      )}

      {showAdd && <EventModal t={t} tabAccent={tabAccent} isPersonal={calTab==="personal"}
        onSave={addEvent} onClose={() => setShowAdd(false)} />}
      {confirmDel && <ConfirmModal t={t} message="¿Eliminar este evento?"
        onConfirm={() => deleteEvent(confirmDel)} onCancel={() => setConfirmDel(null)} />}
    </div>
  );
}

function EventModal({ t, onSave, onClose, isPersonal=false, tabAccent="#F59E0B" }) {
  const [f, setF] = useState({ title:"", date:todayStr(), time:"10:00", type:"Revisión" });
  const set = (k,v) => setF(p=>({...p,[k]:v}));
  const valid = f.title && f.date;
  return (
    <div style={modalOverlay}>
      <div style={modalBox(t)}>
        <h3 style={{ margin:"0 0 6px", color:t.text, fontSize:17 }}>
          {isPersonal ? "👤 Nueva Tarea Personal" : "📅 Nuevo Evento del Local"}
        </h3>
        <p style={{ fontSize:12, color:t.muted, marginBottom:18 }}>
          {isPersonal ? "🔒 Solo tú verás esta tarea" : "👥 Visible para todos en este local"}
        </p>
        <div style={{ display:"grid", gap:14 }}>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>TÍTULO *</label>
            <input style={inp(t)} value={f.title} onChange={e=>set("title",e.target.value)}
              placeholder={isPersonal ? "Ej: Revisar documentación" : "Ej: Entrega Toyota Corolla"} />
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
            <div>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>FECHA *</label>
              <input style={inp(t)} type="date" value={f.date} onChange={e=>set("date",e.target.value)} />
            </div>
            <div>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>HORA</label>
              <input style={inp(t)} type="time" value={f.time} onChange={e=>set("time",e.target.value)} />
            </div>
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>TIPO</label>
            <select style={inp(t)} value={f.type} onChange={e=>set("type",e.target.value)}>
              {(isPersonal
                ? ["Tarea","Recordatorio","Reunión","Capacitación","Otro"]
                : ["Revisión","Entrega","Preparación","Mantención","Venta","Otro"]
              ).map(o=><option key={o}>{o}</option>)}
            </select>
          </div>
        </div>
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end", marginTop:22 }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => valid && onSave(f)} style={{
            ...btn(t,"primary"), opacity:valid?1:0.45,
            background:tabAccent, color: isPersonal?"#fff":"#1A1A20",
          }}>
            {isPersonal ? "Agregar tarea" : "Agregar evento"}
          </button>
        </div>
      </div>
    </div>
  );
}


/* ══════════════════════════════════════════════════════════════════════════════
   AI CHAT PANEL — AutoStock IA (Claude Haiku 4.5)
══════════════════════════════════════════════════════════════════════════════ */
const SUGGESTIONS = [
  "¿Cuántos autos sin patente hay en total?",
  "¿Hay VINs duplicados entre locales?",
  "Resumen del inventario de este local",
  "¿Qué eventos hay pendientes hoy?",
  "¿Cuántos autos hay por marca?",
  "¿Qué local tiene más stock?",
];

function ChatPanel({ t, open, onClose, vehicles, setVehicles, events, setEvents,
  pending, preps, setPreps, history, addHistory,
  locations, users, local, currentUser, roles }) {

  const greeting = "¡Hola, " + currentUser.name.split(" ")[0] + "! 👋 Soy **AutoStock IA**. Tengo acceso al inventario, historial y preparaciones. Pregúntame lo que quieras. ¿En qué te ayudo?";

  const [msgs,         setMsgs]        = useState([{ role:"assistant", content:greeting }]);
  const [input,        setInput]       = useState("");
  const [loading,      setLoading]     = useState(false);
  const [shownVehicle, setShownVehicle]= useState(null);
  const bottomRef = useRef();
  const inputRef  = useRef();

  useEffect(() => { bottomRef.current?.scrollIntoView({ behavior:"smooth" }); }, [msgs]);
  useEffect(() => { if (open) setTimeout(() => inputRef.current?.focus(), 80); }, [open]);

  const buildContext = () => {
    try {
      const role = roles.find(r => r.id === currentUser.roleId);
      const vehLines = (vehicles||[]).map(v => {
        const loc = (locations||[]).find(l => l.id === v.locationId);
        return "[" + v.id + "] " + (v.localId||"") + " | " + (v.brand||"") + " " + (v.model||"") +
          " | " + ((v.condition||"new")==="new"?"Nuevo":"Usado") +
          " | Int:" + (v.internalNum||"-") + " | VIN:" + (v.vin||"-") +
          " | Pat:" + (v.plate||"sin patente") + " | Ubic:" + (loc ? loc.name : "sin ubicar");
      }).join("\n");

      const histMap = {};
      (history||[]).forEach(h => { if (!histMap[h.vehicleId]) histMap[h.vehicleId]=[]; histMap[h.vehicleId].push(h); });
      const histLines = Object.entries(histMap).map(([vid, entries]) => {
        const v = (vehicles||[]).find(x => x.id === vid);
        const lbl = v ? v.brand + " " + v.model + " (" + (v.internalNum||vid) + ")" : vid;
        return lbl + ":\n" + entries.slice(-4).map(e =>
          "  [" + e.timestamp + "] " + e.action + ": " + e.details + " — " + e.userName
        ).join("\n");
      }).join("\n");

      const prepLines = (preps||[]).filter(p => p.status !== "completed").map(p => {
        const v = (vehicles||[]).find(x => x.id === p.vehicleId);
        const u = (users||[]).find(x => x.id === p.assignedToId);
        const today = new Date(); today.setHours(0,0,0,0);
        const due = p.dueDate ? new Date(p.dueDate) : null;
        const diff = due ? Math.floor((due-today)/86400000) : null;
        const urg = diff===null?"sin fecha":diff<0?"VENCIDA hace "+(-diff)+"d":diff===0?"vence HOY":"vence en "+diff+"d";
        return (v ? v.brand+" "+v.model+" ("+v.internalNum+")" : "?") + " | " + p.status + " | " + urg + " | asig:" + (u?u.name:"nadie");
      }).join("\n");

      const evtLines = (events||[]).filter(e => e.status==="pending").slice(0,10)
        .map(e => "["+e.localId+"] "+e.date+" "+e.time+": "+e.title).join("\n");

      return "Eres AutoStock IA, asistente de inventario vehicular de una automotora chilena con 4 sucursales.\n" +
        "USUARIO: " + currentUser.name + " | Rol: " + (role?.name||"-") + " | Local activo: " + local + "\n\n" +
        "=== INVENTARIO (" + (vehicles||[]).length + " vehículos) ===\n" +
        "Formato: [id] Local | Marca Modelo | Condición | Int | VIN | Patente | Ubicación\n" +
        (vehLines || "Sin vehículos") + "\n\n" +
        "=== HISTORIAL ===\n" + (histLines || "Sin historial") + "\n\n" +
        "=== PREPARACIONES ACTIVAS ===\n" + (prepLines || "Sin preparaciones") + "\n\n" +
        "=== EVENTOS PENDIENTES ===\n" + (evtLines || "Sin eventos") + "\n\n" +
        "INSTRUCCIONES:\n" +
        "- Responde SIEMPRE en español, sé directo y preciso\n" +
        "- Cuando el usuario pida VER o MOSTRAR algo, incluye [SHOW_HISTORY:id] o [SHOW_CARD:id] en tu respuesta\n" +
        "- Nunca inventes datos, solo usa lo que está en el inventario\n" +
        "- Usa **negrita** para destacar y • para listas";
    } catch(e) {
      return "Eres AutoStock IA. Responde siempre en español sobre el inventario vehicular.";
    }
  };

  /* ── Smart local query engine with context + actions ── */
  const [lastVehicle, setLastVehicle] = useState(null);

  /* ── Local query engine — context-aware + action support ── */
  const nk = s => String(s||"").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");

  const parseDate = (text) => {
    const n=nk(text), today=new Date(); today.setHours(0,0,0,0);
    const fmt=d=>d.toISOString().slice(0,10);
    if (n.includes("manana")||n.includes("ma\xf1ana")){const d=new Date(today);d.setDate(d.getDate()+1);return fmt(d);}
    if (n.includes("pasado")){const d=new Date(today);d.setDate(d.getDate()+2);return fmt(d);}
    if (n.includes("hoy")) return fmt(today);
    const days={lunes:1,martes:2,miercoles:3,jueves:4,viernes:5,sabado:6,domingo:0};
    for (const [day,num] of Object.entries(days)) {
      if (n.includes(day)){const d=new Date(today),diff=(num-d.getDay()+7)%7||7;d.setDate(d.getDate()+diff);return fmt(d);}
    }
    const m2=n.match(/(\d+)\s*dias?/);
    if (m2){const d=new Date(today);d.setDate(d.getDate()+parseInt(m2[1]));return fmt(d);}
    const d=new Date(today);d.setDate(d.getDate()+1);return fmt(d);
  };

  const findUser_ = (text) => {
    const n=nk(text);
    return (users||[]).find(u=>n.includes(nk(u.username))||n.includes(nk(u.name))||nk(u.name).split(" ").some(w=>w.length>2&&n.includes(w)));
  };

  const getCtxVeh = () => {
    for (const m of [...msgs].reverse()) {
      if (m.role==="action"&&m.vehicle) return m.vehicle;
      if (typeof m.content==="string") {
        const mn=nk(m.content);
        for (const v of (vehicles||[])) {
          const terms=[v.brand,v.model,v.internalNum,v.vin,v.plate].filter(Boolean);
          if (terms.some(t=>nk(t).length>1&&mn.includes(nk(t)))) return v;
        }
      }
    }
    return null;
  };

  const processQuery = (q) => {
    const n=nk(q), veh=vehicles||[], allPreps=preps||[];
    const mentionedLocal=LOCALS.find(L=>{const ln=nk(L);return n.includes(ln)||ln.split(" ").filter(w=>w.length>=4).some(w=>n.includes(w));});
    const scopeLocal=mentionedLocal||(n.match(/todos|total|todas|general|global/)?null:local);

    const filterVehs=(base=veh)=>{
      let r=[...base];
      if (scopeLocal) r=r.filter(v=>v.localId===scopeLocal);
      if (n.includes("nuevo")) r=r.filter(v=>(v.condition||"new")==="new");
      if (n.includes("usado")) r=r.filter(v=>v.condition==="used");
      const brands=[...new Set(veh.map(v=>v.brand).filter(Boolean))];
      for (const b of brands){if (n.includes(nk(b))){r=r.filter(v=>nk(v.brand)===nk(b));break;}}
      const models=[...new Set(veh.map(v=>v.model).filter(Boolean))];
      for (const m of models){if (nk(m).length>2&&n.includes(nk(m))){r=r.filter(v=>nk(v.model)===nk(m));break;}}
      return r;
    };
    const findVeh=()=>{
      for (const v of veh){const terms=[v.brand,v.model,v.internalNum,v.vin,v.plate].filter(Boolean);if (terms.some(t=>nk(t).length>1&&n.includes(nk(t)))) return v;}
      return null;
    };

    // Short queries use conversation context
    if (q.trim().split(" ").length<=5) {
      const ctxVeh=findVeh()||getCtxVeh();
      if (ctxVeh) {
        if (n.match(/usado|es.*usado/)) return {text:(ctxVeh.condition==="used"?"\u2705 S\xed":"\u274c No")+", el **"+ctxVeh.brand+" "+ctxVeh.model+"** es **"+(ctxVeh.condition==="used"?"Usado":"Nuevo")+"**.",action:null};
        if (n.match(/nuevo|0.*km/)) return {text:((ctxVeh.condition||"new")==="new"?"\u2705 S\xed, es **Nuevo**.":"\u274c No, es **Usado**."),action:null};
        if (n.match(/patente|placa/)) return {text:ctxVeh.plate?"Patente: **"+ctxVeh.plate+"**":"Sin patente asignada.",action:null};
        if (n.match(/historial/)) return {text:"Historial de **"+ctxVeh.brand+" "+ctxVeh.model+"**:",action:{type:"history",vehicle:ctxVeh}};
        if (n.match(/ficha|detalle/)) return {text:"Ficha:",action:{type:"card",vehicle:ctxVeh}};
        if (n.match(/donde|ubic/)) return {text:"Est\xe1 en **"+ctxVeh.localId+"**.",action:null};
      }
    }

    // Create preparation (ACTION — modifies state)
    if (n.match(/prepar|pon.*prep|asigna.*prep|crea.*prep/)) {
      const candidates=filterVehs();
      const targetVeh=findVeh()||(candidates.length===1?candidates[0]:null);
      if (!targetVeh) {
        if (candidates.length>1) return {text:"Encontr\xe9 **"+candidates.length+" veh\xedculos**, \xbfcu\xe1l?\n"+candidates.map(v=>"\u2022 "+v.brand+" "+v.model+" ("+v.internalNum+")").join("\n"),action:null};
        return {text:"No encontr\xe9 el veh\xedculo. Menciona marca, modelo o N\xb0 Interno.",action:null};
      }
      const assignedUser=findUser_(q)||null;
      const dueDate=parseDate(q);
      const prep={id:genId(),vehicleId:targetVeh.id,localId:targetVeh.localId,
        assignedToId:assignedUser?.id||null,assignedById:currentUser.id,
        dueDate,notes:"Creado desde AutoStock IA",status:"pending",
        createdAt:new Date().toLocaleDateString("es-CL")};
      return {
        text:"\u2705 **Preparaci\xf3n creada:**\n\u2022 Veh\xedculo: **"+targetVeh.brand+" "+targetVeh.model+"** ("+targetVeh.internalNum+")\n\u2022 Fecha l\xedmite: **"+dueDate+"**\n\u2022 Asignado a: **"+(assignedUser?assignedUser.name:"Sin asignar")+"**\n\u2022 Local: "+targetVeh.localId+"\n\nEvento agregado al calendario.",
        action:null,
        stateChanges:{type:"create_prep",prep,
          event:{id:genId(),title:"\uD83D\uDD27 "+targetVeh.brand+" "+targetVeh.model,date:dueDate,time:"09:00",type:"Preparaci\xf3n",localId:targetVeh.localId,userId:currentUser.id,status:"pending",isPersonal:false,prepId:prep.id},
          histEntry:{vehicleId:targetVeh.id,action:"prep_assigned",details:"Preparaci\xf3n asignada"+(assignedUser?" a "+assignedUser.name:"")+" para "+dueDate,userId:currentUser.id,userName:currentUser.name}}
      };
    }

    // History / card
    if (n.match(/historial|que paso|pas\xf3|movimientos/)) {
      const v=findVeh()||getCtxVeh();
      if (!v) return {text:"\xbfDe qu\xe9 veh\xedculo? Menciona la marca o N\xb0 Interno.",action:null};
      return {text:"Historial de **"+v.brand+" "+v.model+"**:",action:{type:"history",vehicle:v}};
    }
    if (n.match(/ficha|detalle|mostrar/)&&!n.match(/cuant/)) {
      const v=findVeh()||getCtxVeh();
      if (v) return {text:"Ficha de **"+v.brand+" "+v.model+"**:",action:{type:"card",vehicle:v}};
    }

    // Condition
    if (n.match(/es.*nuevo|es.*usado|condicion/)) {
      const v=findVeh()||getCtxVeh();
      if (v) return {text:"El **"+v.brand+" "+v.model+"** es **"+(((v.condition||"new")==="new")?"Nuevo":"Usado")+"**.",action:null};
    }

    // Preparations list
    if (n.match(/preparac/)) {
      const today=new Date();today.setHours(0,0,0,0);
      let ps=[...allPreps].filter(p=>p.status!=="completed"&&p.status!=="cancelled");
      if (n.includes("vencid")) ps=ps.filter(p=>{const d=p.dueDate?new Date(p.dueDate):null;return d&&d<today;});
      if (scopeLocal) ps=ps.filter(p=>{const v=veh.find(x=>x.id===p.vehicleId);return v?.localId===scopeLocal;});
      if (!ps.length) return {text:"No hay preparaciones activas"+(scopeLocal?" en "+scopeLocal:"")+".",action:null};
      const lines=ps.map(p=>{
        const v=veh.find(x=>x.id===p.vehicleId),u=(users||[]).find(x=>x.id===p.assignedToId);
        const d=p.dueDate?new Date(p.dueDate):null,t2=new Date();t2.setHours(0,0,0,0);
        const diff=d?Math.floor((d-t2)/86400000):null;
        const urg=diff===null?"sin fecha":diff<0?"\uD83D\uDD34 vencida hace "+(-diff)+"d":diff===0?"\uD83D\uDFE0 hoy":"\uD83D\uDFE1 "+diff+"d";
        return "\u2022 "+(v?v.brand+" "+v.model+" ("+v.internalNum+")":"?")+" | "+urg+(u?" \u2192 "+u.name:"");
      }).join("\n");
      return {text:"**"+ps.length+" preparaci\xf3n"+(ps.length!==1?"es":"")+" activa"+(ps.length!==1?"s":"")+":**\n"+lines,action:null};
    }

    // VINs
    if (n.match(/vin|duplic/)) {
      const vins=veh.map(v=>v.vin).filter(Boolean),dups=[...new Set(vins.filter((v,i)=>vins.indexOf(v)!==i))];
      if (!dups.length) return {text:"\u2705 No hay VINs duplicados.",action:null};
      return {text:"\u26a0\ufe0f "+dups.length+" VIN(s) duplicado(s):\n"+dups.map(vin=>"\u2022 **"+vin+"** \u2192 "+veh.filter(v=>v.vin===vin).map(v=>v.brand+" "+v.model+" en "+v.localId).join(", ")).join("\n"),action:null};
    }

    // Count / summary
    if (n.match(/cuant[oa]s?|total|hay |resumen|estadistic|por local/)) {
      if (n.match(/resumen|estadistic|por local/)) {
        const lines=LOCALS.map(L=>{const lv=veh.filter(v=>v.localId===L);const nw=lv.filter(v=>(v.condition||"new")==="new").length;const us=lv.filter(v=>v.condition==="used").length;return (LOCAL_META[L]?.icon||"\uD83D\uDCCD")+" **"+L+"**: "+lv.length+" ("+nw+" nuevos \u00b7 "+us+" usados)";}).join("\n");
        return {text:"**Inventario \u2014 "+veh.length+" veh\xedculos:**\n"+lines,action:null};
      }
      const filtered=filterVehs();
      if (!filtered.length) return {text:"No encontr\xe9 veh\xedculos con esos criterios"+(scopeLocal?" en "+scopeLocal:"")+".",action:null};
      const byBrand={};filtered.forEach(v=>{byBrand[v.brand||"?"]=(byBrand[v.brand||"?"]||0)+1;});
      const brandLines=Object.entries(byBrand).sort((a,b)=>b[1]-a[1]).map(([b,c])=>"\u2022 **"+b+"**: "+c).join("\n");
      const cond=n.includes("nuevo")?" nuevos":n.includes("usado")?" usados":"";
      return {text:"**"+filtered.length+" veh\xedculo"+(filtered.length!==1?"s":"")+cond+(scopeLocal?" en **"+scopeLocal+"**":" en total")+"**\n"+brandLines,action:null};
    }

    // Fallback
    const found=filterVehs();
    if (found.length>0&&found.length<=8) return {text:"**"+found.length+" veh\xedculo"+(found.length!==1?"s":"")+":**\n"+found.map(v=>"\u2022 **"+v.brand+" "+v.model+"** | "+((v.condition||"new")==="new"?"\uD83C\uDD95":"\uD83D\uDD04")+" | "+v.internalNum+" | "+(v.plate||"sin patente")+" | "+v.localId).join("\n"),action:null};
    if (found.length>8) return {text:"Encontr\xe9 **"+found.length+" veh\xedculos**. \xbfFiltro por marca, condici\xf3n o local?",action:null};

    return {text:"No entend\xed la consulta \uD83D\uDE15 Ejemplos:\n\u2022 _\xbfCu\xe1ntos Mazda nuevos en Los Dominicos?_\n\u2022 _Pon a preparar el Mazda para ma\xf1ana, asigna a Jperez_\n\u2022 _Historial del Toyota Corolla_\n\u2022 _Resumen del inventario_\n\u2022 _\xbfHay VINs duplicados?_",action:null};
  };

  const send = async () => {
    if (!input.trim()||loading) return;
    const userText=input.trim();
    setMsgs(prev=>[...prev,{role:"user",content:userText},{role:"assistant",content:"__loading__"}]);
    setInput("");setLoading(true);
    await new Promise(r=>setTimeout(r,280));
    try {
      const {text,action,stateChanges}=processQuery(userText);
      if (stateChanges?.type==="create_prep"){
        setPreps(prev=>[...prev,stateChanges.prep]);
        setEvents(prev=>[...prev,stateChanges.event]);
        addHistory(stateChanges.histEntry.vehicleId,stateChanges.histEntry.action,stateChanges.histEntry.details,stateChanges.histEntry.userId,stateChanges.histEntry.userName);
      }
      const actionMsgs=[];
      if (action?.type==="history"&&action.vehicle){setShownVehicle(action.vehicle);actionMsgs.push({role:"action",actionType:"history",vehicle:action.vehicle});}
      if (action?.type==="card"&&action.vehicle) actionMsgs.push({role:"action",actionType:"card",vehicle:action.vehicle});
      setMsgs(prev=>{const base=prev.slice(0,-1);return [...base,...actionMsgs,{role:"assistant",content:text}];});
    } catch(err) {
      setMsgs(prev=>{const u=[...prev];u[u.length-1]={role:"assistant",content:"\u274c "+err.message};return u;});
    } finally {setLoading(false);}
  };  const render = (text) => {
    if (text === "__loading__") return (
      <span style={{ display:"inline-flex", gap:5, alignItems:"center" }}>
        {[0,0.2,0.4].map((d,i) => (
          <span key={i} style={{ width:7, height:7, borderRadius:"50%", background:"#F59E0B",
            animation:"pulse 1s ease-in-out " + d + "s infinite" }} />
        ))}
      </span>
    );
    return text.split("\n").map((line, i, arr) => {
      const parts = line.split(/\*\*(.*?)\*\*/g).map((p,j) =>
        j%2===1 ? <strong key={j}>{p}</strong> : p
      );
      return <span key={i}>{parts}{i < arr.length-1 ? <br/> : null}</span>;
    });
  };

  const renderActionCard = (msg) => {
    const v = msg.vehicle;
    if (!v) return null;
    const vehHistory = (history||[]).filter(h => h.vehicleId === v.id);
    const loc = (locations||[]).find(l => l.id === v.locationId);

    if (msg.actionType === "history") return (
      <div style={{ background:t.card, border:"2px solid #F59E0B44",
        borderLeft:"3px solid #F59E0B", borderRadius:12, overflow:"hidden", width:"100%" }}>
        <div style={{ background:"#F59E0B18", padding:"10px 14px",
          display:"flex", alignItems:"center", gap:8, borderBottom:"1px solid " + t.border }}>
          <span style={{ fontSize:16 }}>📋</span>
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:700, color:t.text, fontSize:13 }}>Historial — {v.brand} {v.model}</div>
            <div style={{ fontSize:11, color:t.muted }}>{v.internalNum||"–"} · {v.vin}</div>
          </div>
          <button onClick={() => setShownVehicle(v)}
            style={{ ...btn(t,"primary"), padding:"4px 12px", fontSize:12 }}>
            Ver completo →
          </button>
        </div>
        <div style={{ padding:"10px 14px", maxHeight:160, overflowY:"auto" }}>
          {vehHistory.length === 0
            ? <p style={{ margin:0, color:t.muted, fontSize:12, fontStyle:"italic" }}>Sin movimientos registrados aún</p>
            : vehHistory.slice().reverse().slice(0,5).map((h,i) => {
                const meta = ACTION_META[h.action] || { icon:"📌", color:t.muted };
                return (
                  <div key={i} style={{ display:"flex", gap:8, marginBottom:8,
                    paddingBottom:8, borderBottom: i<Math.min(vehHistory.length,5)-1 ? "1px solid "+t.border : "none" }}>
                    <span style={{ fontSize:14, flexShrink:0 }}>{meta.icon}</span>
                    <div>
                      <div style={{ fontSize:12, color:t.text }}>{h.details}</div>
                      <div style={{ fontSize:11, color:t.muted }}>{h.userName} · {h.timestamp}</div>
                    </div>
                  </div>
                );
              })}
        </div>
      </div>
    );

    if (msg.actionType === "card") return (
      <div style={{ background:t.card, border:"2px solid #3B82F644",
        borderLeft:"3px solid #3B82F6", borderRadius:12, padding:"12px 14px", width:"100%" }}>
        <div style={{ display:"flex", alignItems:"center", gap:8, marginBottom:10 }}>
          <span style={{ fontSize:20 }}>🚘</span>
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:800, color:t.text, fontSize:14 }}>{v.brand} {v.model}</div>
            <div style={{ fontSize:11, color:t.muted }}>{v.localId}</div>
          </div>
          <span style={{ fontSize:11, fontWeight:700,
            background:(v.condition||"new")==="new"?"#22C55E22":"#8B5CF622",
            color:(v.condition||"new")==="new"?"#22C55E":"#8B5CF6",
            borderRadius:6, padding:"2px 8px" }}>
            {(v.condition||"new")==="new"?"🆕 Nuevo":"🔄 Usado"}
          </span>
        </div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:6, fontSize:12 }}>
          {[
            ["🎨 Color", v.color||"–"],
            ["🔢 N° Interno", v.internalNum||"–"],
            ["🆔 VIN", v.vin||"–"],
            ["🚗 Patente", v.plate||"Sin patente"],
            ["📍 Ubicación", loc ? loc.name : "Sin ubicar"],
            ["📊 Historial", (history||[]).filter(h=>h.vehicleId===v.id).length + " movimiento(s)"],
          ].map(([label, val]) => (
            <div key={label} style={{ background:t.card2, borderRadius:8, padding:"6px 10px" }}>
              <div style={{ color:t.muted, fontSize:10, marginBottom:2 }}>{label}</div>
              <div style={{ color:t.text, fontWeight:600 }}>{val}</div>
            </div>
          ))}
        </div>
      </div>
    );
    return null;
  };

  if (!open) return null;

  const QUICK = [
    "¿Cuántos vehículos hay por local?",
    "¿Cuántos Mazda nuevos en Los Dominicos?",
    "¿Hay VINs duplicados?",
    "Abre el historial del Toyota Corolla",
    "Muéstrame la ficha del Kia Sportage",
    "¿Cuántos autos nuevos vs usados?",
  ];

  return (
    <div style={{ position:"fixed", right:0, top:0, bottom:0, width:400, zIndex:80,
      display:"flex", flexDirection:"column", background:t.card,
      borderLeft:"1px solid "+t.border, boxShadow:"-8px 0 40px rgba(0,0,0,0.28)" }}>

      {/* Header */}
      <div style={{ padding:"14px 18px", borderBottom:"1px solid "+t.border,
        background:t.card2, flexShrink:0 }}>
        <div style={{ display:"flex", alignItems:"center", gap:12 }}>
          <div style={{ width:40, height:40, borderRadius:"50%", flexShrink:0,
            background:"linear-gradient(135deg,#F59E0B,#D97706)",
            display:"flex", alignItems:"center", justifyContent:"center", fontSize:19 }}>🤖</div>
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:800, color:t.text, fontSize:15 }}>AutoStock IA</div>
            <div style={{ fontSize:11, color:t.muted }}>
              Motor local · {(vehicles||[]).length} vehículos · sin conexión
            </div>
          </div>
          <button onClick={() => setMsgs([{ role:"assistant", content:greeting }])}
            style={{ ...btn(t), padding:"5px 10px", fontSize:12 }} title="Limpiar">🗑️</button>
          <button onClick={onClose}
            style={{ ...btn(t), padding:"5px 10px", fontSize:12 }}>✕</button>
        </div>
      </div>

      {/* Messages */}
      <div style={{ flex:1, overflowY:"auto", padding:"14px 14px 6px",
        display:"flex", flexDirection:"column", gap:12 }}>
        {msgs.map((msg, i) => {
          if (msg.role === "action") return (
            <div key={i} style={{ display:"flex", gap:8, alignItems:"flex-start" }}>
              <div style={{ width:28, height:28, borderRadius:"50%", flexShrink:0,
                background:"linear-gradient(135deg,#F59E0B,#D97706)",
                display:"flex", alignItems:"center", justifyContent:"center", fontSize:14 }}>🤖</div>
              <div style={{ flex:1, minWidth:0 }}>{renderActionCard(msg)}</div>
            </div>
          );
          return (
            <div key={i} style={{ display:"flex", alignItems:"flex-end", gap:8,
              flexDirection: msg.role==="user" ? "row-reverse" : "row" }}>
              {msg.role==="assistant" && (
                <div style={{ width:28, height:28, borderRadius:"50%", flexShrink:0,
                  background:"linear-gradient(135deg,#F59E0B,#D97706)",
                  display:"flex", alignItems:"center", justifyContent:"center", fontSize:14 }}>🤖</div>
              )}
              <div style={{
                maxWidth:"80%", padding:"10px 14px", lineHeight:1.6, fontSize:13,
                borderRadius:16,
                borderBottomRightRadius: msg.role==="user" ? 4 : 16,
                borderBottomLeftRadius:  msg.role==="assistant" ? 4 : 16,
                background: msg.role==="user" ? "#F59E0B" : t.card2,
                color: msg.role==="user" ? "#1A1A20" : t.text,
                border: msg.role==="assistant" ? "1px solid "+t.border : "none",
              }}>
                {render(msg.content)}
              </div>
            </div>
          );
        })}
        <div ref={bottomRef} />
      </div>

      {/* Quick suggestions */}
      {msgs.length === 1 && (
        <div style={{ padding:"6px 14px 8px", display:"flex", flexWrap:"wrap",
          gap:6, flexShrink:0 }}>
          {QUICK.map(q => (
            <button key={q} onClick={() => setInput(q)} style={{
              ...btn(t), fontSize:11, padding:"4px 10px",
              borderColor:"#F59E0B33", color:"#F59E0B",
            }}>{q}</button>
          ))}
        </div>
      )}

      {/* Full history modal */}
      {shownVehicle && (
        <VehicleHistoryModal t={t} vehicle={shownVehicle} history={history||[]} users={users||[]}
          onClose={() => setShownVehicle(null)} />
      )}

      {/* Input */}
      <div style={{ padding:"12px 14px", borderTop:"1px solid "+t.border,
        background:t.card2, flexShrink:0 }}>
        <div style={{ display:"flex", gap:8 }}>
          <input ref={inputRef}
            style={{ ...inp(t), flex:1, background:t.card, borderRadius:12, fontSize:13, padding:"9px 14px" }}
            value={input}
            onChange={e => setInput(e.target.value)}
            onKeyDown={e => { if(e.key==="Enter"&&!e.shiftKey){ e.preventDefault(); send(); }}}
            placeholder="Pregunta cualquier cosa sobre el inventario..."
            disabled={loading}
          />
          <button onClick={send} disabled={loading||!input.trim()} style={{
            ...btn(t,"primary"), padding:"9px 18px", borderRadius:12, fontSize:16,
            opacity: loading||!input.trim() ? 0.45 : 1,
          }}>{loading ? "…" : "↑"}</button>
        </div>
        <p style={{ margin:"6px 0 0", fontSize:10, color:t.muted, textAlign:"center" }}>
          Motor de consultas local · {(vehicles||[]).length} vehículos · instantáneo
        </p>
      </div>
    </div>
  );
}


function PreparationsView({ t, preps, setPreps, vehicles, events, setEvents, local, currentUser, users, can }) {
  const [filter, setFilter] = useState("active");

  const localPreps = preps.filter(p => p.localId === local);
  const shown = localPreps
    .filter(p => {
      if (filter === "all")       return true;
      if (filter === "active")    return p.status === "pending" || p.status === "in_progress";
      if (filter === "completed") return p.status === "completed";
      if (filter === "cancelled") return p.status === "cancelled";
      return true;
    })
    .map(p => ({ ...p, vehicle: vehicles.find(v=>v.id===p.vehicleId), urgency: getUrgency(p.dueDate) }))
    .sort((a,b) => a.urgency.order - b.urgency.order);

  const activeCount    = localPreps.filter(p=>p.status==="pending"||p.status==="in_progress").length;
  const criticalCount  = localPreps.filter(p=>(p.status==="pending"||p.status==="in_progress") && getUrgency(p.dueDate).level==="critical").length;
  const todayCount     = localPreps.filter(p=>(p.status==="pending"||p.status==="in_progress") && getUrgency(p.dueDate).level==="high").length;
  const cancelledCount = localPreps.filter(p=>p.status==="cancelled").length;

  const completePrep = (id) => {
    setPreps(prev => prev.map(p => p.id===id ? {...p, status:"completed", completedAt:todayStr()} : p));
    setEvents(prev => prev.map(e => e.prepId===id ? {...e, status:"completed"} : e));
  };
  const cancelPrep = (id) => {
    setPreps(prev => prev.map(p => p.id===id ? {...p, status:"cancelled", cancelledAt:todayStr()} : p));
    setEvents(prev => prev.filter(e => e.prepId!==id));
  };
  const deletePrep = (id) => {
    setPreps(prev => prev.filter(p => p.id!==id));
    setEvents(prev => prev.filter(e => e.prepId!==id));
  };

  return (
    <div>
      {/* ── Stats bar ── */}
      <div style={{ display:"flex", gap:14, marginBottom:22, flexWrap:"wrap" }}>
        {[
          { label:"Activas",       val:activeCount,    color:t.info,    icon:"🔧" },
          { label:"Vencidas",      val:criticalCount,  color:"#EF4444", icon:"🔴" },
          { label:"Vencen hoy",    val:todayCount,     color:"#F97316", icon:"🟠" },
          { label:"Completadas",   val:localPreps.filter(p=>p.status==="completed").length, color:t.success, icon:"✅" },
          { label:"Canceladas",    val:cancelledCount, color:t.muted,   icon:"⛔" },
        ].map(s => (
          <div key={s.label} style={{ background:t.card, border:`1px solid ${s.val>0&&s.color!==t.info&&s.color!==t.success&&s.color!==t.muted?s.color+"33":t.border}`,
            borderRadius:12, padding:"14px 18px", flex:1, minWidth:110 }}>
            <div style={{ fontSize:20, marginBottom:4 }}>{s.icon}</div>
            <div style={{ fontSize:26, fontWeight:900, color:s.val>0?s.color:t.muted }}>{s.val}</div>
            <div style={{ fontSize:12, color:t.muted }}>{s.label}</div>
          </div>
        ))}
      </div>

      {/* ── Filter tabs ── */}
      <div style={{ display:"flex", gap:4, marginBottom:18, background:t.card2,
        border:`1px solid ${t.border}`, borderRadius:10, padding:4, width:"fit-content" }}>
        {[["active","Activas"],["completed","Completadas"],["cancelled","Canceladas"],["all","Todas"]].map(([id,label]) => (
          <button key={id} onClick={() => setFilter(id)} style={{
            padding:"7px 18px", borderRadius:8, border:"none", cursor:"pointer",
            fontWeight:600, fontSize:13,
            background: filter===id ? "#F59E0B" : "transparent",
            color:      filter===id ? "#1A1A20"  : t.muted,
          }}>{label}</button>
        ))}
      </div>

      {/* ── Preparations list ── */}
      {shown.length === 0 ? (
        <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12,
          padding:"56px 20px", textAlign:"center", color:t.muted }}>
          <div style={{ fontSize:44, marginBottom:12 }}>🔧</div>
          <p style={{ margin:0, fontSize:15 }}>
            {filter==="active" ? "No hay preparaciones activas en este local" : "Sin preparaciones en esta categoría"}
          </p>
        </div>
      ) : shown.map(prep => {
        const v   = prep.vehicle;
        const u   = users.find(u=>u.id===prep.assignedToId);
        const urg = prep.urgency;
        return (
          <div key={prep.id} style={{ background:t.card, borderRadius:14, marginBottom:14,
            border:`1px solid ${prep.status==="completed"||prep.status==="cancelled" ? t.border : urg.color+"44"}`,
            borderLeft:`4px solid ${prep.status==="completed" ? t.success : prep.status==="cancelled" ? t.muted : urg.color}`,
            opacity: prep.status==="completed"||prep.status==="cancelled" ? 0.6 : 1 }}>
            <div style={{ display:"flex", gap:14, padding:"16px 18px", flexWrap:"wrap" }}>
              {/* Urgency badge */}
              <div style={{ display:"flex", flexDirection:"column", alignItems:"center",
                justifyContent:"center", minWidth:72, gap:4 }}>
                <div style={{ fontSize:28 }}>
                  {prep.status==="completed" ? "✅" : prep.status==="cancelled" ? "⛔" : urg.icon}
                </div>
                <span style={{ fontSize:10, fontWeight:700,
                  color: prep.status==="completed" ? t.success : prep.status==="cancelled" ? t.muted : urg.color,
                  background:(prep.status==="completed"?t.success:prep.status==="cancelled"?t.muted:urg.color)+"18",
                  borderRadius:20, padding:"2px 8px", textAlign:"center", whiteSpace:"nowrap" }}>
                  {prep.status==="completed" ? "Completado" : prep.status==="cancelled" ? "Cancelado" : urg.label}
                </span>
              </div>

              {/* Vehicle info */}
              <div style={{ flex:1, minWidth:180 }}>
                <div style={{ fontWeight:800, fontSize:15, color:t.text, marginBottom:4 }}>
                  {v ? `${v.brand} ${v.model}` : "Vehículo no encontrado"}
                </div>
                <div style={{ display:"flex", gap:10, flexWrap:"wrap", fontSize:12, color:t.muted }}>
                  {v?.plate && <span style={{ background:t.info+"22", color:t.info,
                    borderRadius:5, padding:"2px 7px", fontFamily:"monospace" }}>{v.plate}</span>}
                  {v?.internalNum && <span>Int: <strong style={{color:t.text}}>{v.internalNum}</strong></span>}
                  {v?.color && <span>🎨 {v.color}</span>}
                </div>
                {prep.notes && <p style={{ margin:"6px 0 0", fontSize:12, color:t.muted,
                  background:t.card2, borderRadius:6, padding:"5px 8px" }}>📝 {prep.notes}</p>}
              </div>

              {/* Metadata */}
              <div style={{ display:"flex", flexDirection:"column", gap:4, fontSize:12,
                color:t.muted, minWidth:140 }}>
                <span>📅 Fecha límite: <strong style={{color: prep.status!=="completed"?urg.color:t.muted}}>
                  {prep.dueDate || "Sin fecha"}</strong></span>
                <span>👤 Asignado a: <strong style={{color:t.text}}>{u ? u.name : "Sin asignar"}</strong></span>
                <span>🕐 Creado: {prep.createdAt}</span>
                {prep.status==="completed" && prep.completedAt &&
                  <span>✅ Completado: {prep.completedAt}</span>}
                {prep.status==="cancelled" && prep.cancelledAt &&
                  <span style={{color:t.muted}}>⛔ Cancelado: {prep.cancelledAt}</span>}
              </div>

              {/* Actions */}
              {(prep.status === "pending" || prep.status === "in_progress") && (
                <div style={{ display:"flex", flexDirection:"column", gap:6, justifyContent:"center" }}>
                  <button onClick={() => completePrep(prep.id)}
                    style={{ ...btn(t,"success"), padding:"7px 14px", fontSize:13 }}>✅ Completar</button>
                  <button onClick={() => cancelPrep(prep.id)}
                    style={{ ...btn(t), padding:"7px 14px", fontSize:13,
                      color:"#F97316", borderColor:"#F97316" + "44" }}>⛔ Quitar prep.</button>
                  <button onClick={() => deletePrep(prep.id)}
                    style={{ ...btn(t), color:t.danger, padding:"7px 14px", fontSize:13 }}>🗑️ Eliminar</button>
                </div>
              )}
            </div>
          </div>
        );
      })}
    </div>
  );
}

/* ── Assign Preparation Modal ── */
function AssignPreparationModal({ t, vehicle, currentUser, users, existingPrep, onSave, onClose, cancelPrep }) {
  const tomorrow = new Date(); tomorrow.setDate(tomorrow.getDate()+1);
  const tomorrowStr = tomorrow.toISOString().slice(0,10);
  const [f, setF] = useState({
    dueDate:    existingPrep?.dueDate    || tomorrowStr,
    assignedToId: existingPrep?.assignedToId || currentUser.id,
    notes:      existingPrep?.notes      || "",
  });
  const set = (k,v) => setF(p=>({...p,[k]:v}));
  const urg = getUrgency(f.dueDate);

  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:480 }}>
        <h3 style={{ margin:"0 0 4px", color:t.text, fontSize:17 }}>
          🔧 {existingPrep ? "Editar preparación" : "Asignar preparación"}
        </h3>
        <div style={{ background:t.card2, border:`1px solid ${t.border}`, borderRadius:10,
          padding:"10px 14px", marginBottom:20, display:"flex", gap:12, alignItems:"center" }}>
          <div>
            <div style={{ fontWeight:700, color:t.text }}>{vehicle.brand} {vehicle.model}</div>
            <div style={{ fontSize:12, color:t.muted }}>
              {vehicle.internalNum && `Int: ${vehicle.internalNum} · `}
              {vehicle.plate ? vehicle.plate : "Sin patente"} · {vehicle.color}
            </div>
          </div>
        </div>

        <div style={{ display:"grid", gap:14 }}>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
              FECHA LÍMITE *
            </label>
            <input style={inp(t)} type="date" value={f.dueDate}
              onChange={e=>set("dueDate",e.target.value)} />
            {f.dueDate && (
              <div style={{ marginTop:6, display:"inline-flex", alignItems:"center", gap:6,
                background:urg.color+"18", borderRadius:8, padding:"4px 12px" }}>
                <span>{urg.icon}</span>
                <span style={{ fontSize:12, fontWeight:700, color:urg.color }}>{urg.label}</span>
              </div>
            )}
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
              ASIGNAR A
            </label>
            <select style={inp(t)} value={f.assignedToId||""}
              onChange={e=>set("assignedToId",e.target.value||null)}>
              <option value="">— Sin asignar —</option>
              {users.map(u=><option key={u.id} value={u.id}>{u.name}</option>)}
            </select>
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
              NOTAS / INSTRUCCIONES
            </label>
            <textarea style={{ ...inp(t), height:72, resize:"vertical", fontFamily:"inherit" }}
              value={f.notes} onChange={e=>set("notes",e.target.value)}
              placeholder="Ej: Lavar, revisar neumáticos, cargar combustible..." />
          </div>
        </div>

        <div style={{ display:"flex", gap:8, justifyContent:"space-between", marginTop:22 }}>
          {existingPrep && (
            <button onClick={() => { cancelPrep && cancelPrep(existingPrep.id); onClose(); }}
              style={{ ...btn(t), color:"#F97316", borderColor:"#F97316"+"44", fontSize:13 }}>
              ⛔ Quitar preparación
            </button>
          )}
          <div style={{ display:"flex", gap:8, marginLeft:"auto" }}>
            <button onClick={onClose} style={btn(t)}>Cerrar</button>
            <button onClick={() => onSave({
              id: existingPrep?.id || genId(),
              vehicleId:    vehicle.id,
              localId:      vehicle.localId,
              assignedToId: f.assignedToId,
              assignedById: currentUser.id,
              dueDate:      f.dueDate,
              notes:        f.notes,
              status:       existingPrep?.status || "pending",
              createdAt:    existingPrep?.createdAt || new Date().toLocaleDateString("es-CL"),
            })} style={btn(t,"primary")}>
              {existingPrep ? "Actualizar" : "Asignar preparación"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}


/* ── Quick Location Modal ─────────────────────────────────────────────────── */
function QuickLocationModal({ t, vehicle, localLocations, onSave, onClose }) {
  const [locationId, setLocationId] = useState(vehicle.locationId||"");
  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:380 }}>
        <h3 style={{ margin:"0 0 6px", color:t.text, fontSize:16 }}>📍 Asignar Ubicación</h3>
        <p style={{ fontSize:12, color:t.muted, marginBottom:16 }}>
          {vehicle.brand} {vehicle.model} · {vehicle.internalNum||vehicle.vin}
        </p>
        {localLocations.length === 0 ? (
          <div style={{ background:t.card2, border:`1px solid ${t.border}`, borderRadius:10,
            padding:"20px", textAlign:"center", color:t.muted, marginBottom:16 }}>
            <div style={{ fontSize:28, marginBottom:8 }}>🗺️</div>
            <p style={{ margin:0, fontSize:13 }}>No hay ubicaciones configuradas para este local.</p>
            <p style={{ margin:"4px 0 0", fontSize:12 }}>Ve a Administración → Ubicaciones para crearlas.</p>
          </div>
        ) : (
          <div style={{ display:"grid", gap:8, marginBottom:16 }}>
            <button onClick={() => setLocationId("")}
              style={{ ...btn(t, !locationId?"primary":"default"), justifyContent:"flex-start",
                padding:"10px 14px", fontSize:13 }}>
              🚫 Sin ubicación asignada
            </button>
            {localLocations.map(l => (
              <button key={l.id} onClick={() => setLocationId(l.id)}
                style={{ ...btn(t, locationId===l.id?"primary":"default"),
                  justifyContent:"flex-start", padding:"10px 14px", fontSize:13 }}>
                📍 {l.name}
              </button>
            ))}
          </div>
        )}
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end" }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => onSave(locationId||null)} style={btn(t,"primary")}>Guardar</button>
        </div>
      </div>
    </div>
  );
}

/* ── Vehicle History Modal ────────────────────────────────────────────────── */
const ACTION_META = {
  created:          { icon:"✨", label:"Ingresado",        color:"#22C55E" },
  edited:           { icon:"✏️",  label:"Editado",          color:"#3B82F6" },
  location_changed: { icon:"📍", label:"Ubicación",        color:"#8B5CF6" },
  prep_assigned:    { icon:"🔧", label:"Preparación asig.", color:"#F59E0B" },
  prep_completed:   { icon:"✅", label:"Preparación OK",   color:"#22C55E" },
  prep_cancelled:   { icon:"⛔", label:"Prep. cancelada",  color:"#EF4444" },
  imported:         { icon:"📥", label:"Importado",        color:"#06B6D4" },
  deleted:          { icon:"🗑️", label:"Eliminado",        color:"#EF4444" },
};

function VehicleHistoryModal({ t, vehicle, history, users, onClose }) {
  const vehicleHistory = history
    .filter(h => h.vehicleId === vehicle.id)
    .sort((a,b) => b.id.localeCompare(a.id)); // newest first (genId is time-based random, but close enough)

  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:560 }}>
        {/* Header */}
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:18 }}>
          <div>
            <h3 style={{ margin:0, color:t.text, fontSize:17 }}>
              🕐 Historial del Vehículo
            </h3>
            <p style={{ margin:"4px 0 0", fontSize:13, color:t.muted }}>
              {vehicle.brand} {vehicle.model} · {vehicle.internalNum||"–"} ·{" "}
              <span style={{ fontFamily:"monospace" }}>{vehicle.vin}</span>
            </p>
          </div>
          <button onClick={onClose} style={{ ...btn(t), padding:"5px 10px" }}>✕</button>
        </div>

        {/* Timeline */}
        {vehicleHistory.length === 0 ? (
          <div style={{ textAlign:"center", padding:"40px 20px", color:t.muted }}>
            <div style={{ fontSize:40, marginBottom:10 }}>📋</div>
            <p style={{ margin:0 }}>Este vehículo aún no tiene movimientos registrados.</p>
            <p style={{ margin:"4px 0 0", fontSize:12 }}>Las acciones futuras aparecerán aquí.</p>
          </div>
        ) : (
          <div style={{ maxHeight:420, overflowY:"auto", paddingRight:4 }}>
            {vehicleHistory.map((entry, i) => {
              const meta = ACTION_META[entry.action] || { icon:"📌", label:entry.action, color:t.muted };
              const user = users.find(u=>u.id===entry.userId);
              return (
                <div key={entry.id} style={{ display:"flex", gap:12, marginBottom:16, position:"relative" }}>
                  {/* Vertical line */}
                  {i < vehicleHistory.length-1 && (
                    <div style={{ position:"absolute", left:18, top:36, width:2,
                      height:"calc(100% + 4px)", background:t.border }} />
                  )}
                  {/* Icon */}
                  <div style={{ width:36, height:36, borderRadius:"50%", flexShrink:0,
                    background:meta.color+"22", border:`2px solid ${meta.color}44`,
                    display:"flex", alignItems:"center", justifyContent:"center",
                    fontSize:16, position:"relative", zIndex:1 }}>
                    {meta.icon}
                  </div>
                  {/* Content */}
                  <div style={{ flex:1, paddingTop:4 }}>
                    <div style={{ display:"flex", gap:8, alignItems:"center", flexWrap:"wrap" }}>
                      <span style={{ fontSize:11, fontWeight:700, color:meta.color,
                        background:meta.color+"18", borderRadius:5, padding:"1px 7px" }}>
                        {meta.label}
                      </span>
                      <span style={{ fontSize:11, color:t.muted }}>{entry.timestamp}</span>
                    </div>
                    <p style={{ margin:"4px 0 2px", fontSize:13, color:t.text, lineHeight:1.4 }}>
                      {entry.details}
                    </p>
                    <div style={{ fontSize:11, color:t.muted }}>
                      👤 {entry.userName || (user?.name) || "Usuario desconocido"}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}

        <div style={{ marginTop:16, paddingTop:14, borderTop:`1px solid ${t.border}`,
          fontSize:12, color:t.muted, display:"flex", justifyContent:"space-between" }}>
          <span>{vehicleHistory.length} registro{vehicleHistory.length!==1?"s":""} en total</span>
          <button onClick={onClose} style={btn(t)}>Cerrar</button>
        </div>
      </div>
    </div>
  );
}

/* ══════════════════════════════════════════════════════════════════════════════
   ADMIN VIEW
══════════════════════════════════════════════════════════════════════════════ */
function AdminView({ t, users, setUsers, roles, setRoles, currentUser, locations, setLocations, local }) {
  const [tab, setTab] = useState("users");
  const [locName, setLocName] = useState("");
  const [editingLoc, setEditingLoc] = useState(null);
  const [filterLocal, setFilterLocal] = useState(local||LOCALS[0]);
  const [editUser,  setEditUser]  = useState(null);
  const [showAddU,  setShowAddU]  = useState(false);
  const [delUserId, setDelUserId] = useState(null);
  const [editRole,  setEditRole]  = useState(null);
  const [showAddR,  setShowAddR]  = useState(false);
  const [delRoleId, setDelRoleId] = useState(null);

  const saveUser = (data) => {
    if (editUser) setUsers(p => p.map(u => u.id===editUser.id ? {...u,...data} : u));
    else          setUsers(p => [...p, { id:genId(), ...data }]);
    setEditUser(null); setShowAddU(false);
  };
  const deleteUser = (id) => { setUsers(p=>p.filter(u=>u.id!==id)); setDelUserId(null); };

  const saveRole = (data) => {
    if (editRole) setRoles(p => p.map(r => r.id===editRole.id ? {...r,...data} : r));
    else          setRoles(p => [...p, { id:genId(), ...data }]);
    setEditRole(null); setShowAddR(false);
  };
  const deleteRole = (id) => { setRoles(p=>p.filter(r=>r.id!==id)); setDelRoleId(null); };

  return (
    <div>
      {/* Tab bar */}
      <div style={{ display:"flex", gap:4, marginBottom:24, background:t.card2,
        borderRadius:10, padding:4, width:"fit-content", border:`1px solid ${t.border}` }}>
        {[["users","👥 Usuarios"],["roles","🔐 Roles y Permisos"],["locations","📍 Ubicaciones"]].map(([id,label])=>(
          <button key={id} onClick={()=>setTab(id)} style={{
            padding:"8px 22px", borderRadius:8, border:"none", cursor:"pointer",
            fontWeight:700, fontSize:14,
            background: tab===id ? "#F59E0B" : "transparent",
            color:      tab===id ? "#1A1A20"  : t.muted,
          }}>{label}</button>
        ))}
      </div>

      {/* ── USERS TAB ── */}
      {tab==="users" && (
        <div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:14 }}>
            <h3 style={{ margin:0, color:t.text, fontSize:17, fontWeight:800 }}>Cuentas de Empleados</h3>
            <button onClick={() => setShowAddU(true)} style={btn(t,"primary")}>＋ Crear Usuario</button>
          </div>
          <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden" }}>
            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:14 }}>
              <thead><tr style={{ background:t.card2 }}>
                {["Nombre","Usuario","Contraseña","Rol","Acciones"].map(h=>(
                  <th key={h} style={{ padding:"11px 14px", textAlign:"left", color:t.muted,
                    fontWeight:700, fontSize:11, borderBottom:`1px solid ${t.border}`,
                    textTransform:"uppercase" }}>{h}</th>
                ))}
              </tr></thead>
              <tbody>
                {users.map(u => {
                  const role = roles.find(r=>r.id===u.roleId);
                  return (
                    <tr key={u.id} style={{ borderBottom:`1px solid ${t.border}` }}
                      onMouseOver={e=>e.currentTarget.style.background=t.card2}
                      onMouseOut={e=>e.currentTarget.style.background=""}>
                      <td style={{ padding:"11px 14px", color:t.text, fontWeight:700 }}>
                        {u.name}
                        {u.id===currentUser.id && <span style={{ fontSize:11, color:"#F59E0B", marginLeft:6 }}>(tú)</span>}
                      </td>
                      <td style={{ padding:"11px 14px", color:t.text, fontFamily:"monospace" }}>{u.username}</td>
                      <td style={{ padding:"11px 14px", color:t.muted, fontFamily:"monospace", letterSpacing:2 }}>{"•".repeat(Math.min(u.password.length,8))}</td>
                      <td style={{ padding:"11px 14px" }}>
                        <span style={{ background:"#F59E0B22", color:"#F59E0B", borderRadius:6,
                          padding:"3px 10px", fontSize:12, fontWeight:700 }}>{role?.name||"—"}</span>
                      </td>
                      <td style={{ padding:"11px 14px" }}>
                        <div style={{ display:"flex", gap:6 }}>
                          <button onClick={() => setEditUser(u)} style={{ ...btn(t), padding:"5px 10px" }}>✏️</button>
                          {u.id!==currentUser.id &&
                            <button onClick={() => setDelUserId(u.id)} style={{ ...btn(t), color:t.danger, padding:"5px 10px" }}>🗑️</button>}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          {(showAddU||editUser) &&
            <UserModal t={t} user={editUser} roles={roles} onSave={saveUser}
              onClose={() => { setShowAddU(false); setEditUser(null); }} />}
          {delUserId &&
            <ConfirmModal t={t} message="¿Eliminar esta cuenta de usuario?"
              onConfirm={() => deleteUser(delUserId)} onCancel={() => setDelUserId(null)} />}
        </div>
      )}

      {/* ── LOCATIONS TAB ── */}
      {tab==="locations" && (
        <div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
            <h3 style={{ margin:0, color:t.text, fontSize:17, fontWeight:800 }}>📍 Ubicaciones por Local</h3>
          </div>
          {/* Local filter */}
          <div style={{ display:"flex", gap:8, marginBottom:20, flexWrap:"wrap" }}>
            {LOCALS.map(l => (
              <button key={l} onClick={() => setFilterLocal(l)} style={{
                ...btn(t, filterLocal===l ? "primary" : "default"), fontSize:12,
                background: filterLocal===l ? LOCAL_META[l].color : t.card2,
                color: filterLocal===l ? "#fff" : t.text,
              }}>{LOCAL_META[l].icon} {l.split(" ").slice(-2).join(" ")}</button>
            ))}
          </div>
          {/* Add location */}
          <div style={{ display:"flex", gap:8, marginBottom:20 }}>
            <input style={{ ...inp(t), flex:1 }} value={locName}
              onChange={e=>setLocName(e.target.value)}
              placeholder={`Ej: Zona A — Nivel 1, Exhibición Interior...`}
              onKeyDown={e => { if (e.key==="Enter" && locName.trim()) {
                if (editingLoc) {
                  setLocations(prev=>prev.map(l=>l.id===editingLoc?{...l,name:locName.trim()}:l));
                  setEditingLoc(null);
                } else {
                  setLocations(prev=>[...prev,{id:genId(),name:locName.trim(),localId:filterLocal}]);
                }
                setLocName("");
              }}} />
            <button onClick={() => {
              if (!locName.trim()) return;
              if (editingLoc) {
                setLocations(prev=>prev.map(l=>l.id===editingLoc?{...l,name:locName.trim()}:l));
                setEditingLoc(null);
              } else {
                setLocations(prev=>[...prev,{id:genId(),name:locName.trim(),localId:filterLocal}]);
              }
              setLocName("");
            }} style={btn(t,"primary")}>{editingLoc ? "Guardar" : "＋ Agregar"}</button>
            {editingLoc && <button onClick={()=>{setEditingLoc(null);setLocName("");}} style={btn(t)}>Cancelar</button>}
          </div>
          {/* Location list */}
          <div style={{ display:"grid", gap:8 }}>
            {locations.filter(l=>l.localId===filterLocal).length === 0 ? (
              <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:10,
                padding:"32px 20px", textAlign:"center", color:t.muted }}>
                Sin ubicaciones configuradas para {filterLocal}
              </div>
            ) : locations.filter(l=>l.localId===filterLocal).map(loc => (
              <div key={loc.id} style={{ background:t.card, border:`1px solid ${t.border}`,
                borderRadius:10, padding:"12px 16px", display:"flex",
                alignItems:"center", justifyContent:"space-between" }}>
                <span style={{ color:t.text, fontSize:14 }}>📍 {loc.name}</span>
                <div style={{ display:"flex", gap:6 }}>
                  <button onClick={() => { setEditingLoc(loc.id); setLocName(loc.name); }}
                    style={{ ...btn(t), padding:"4px 10px", fontSize:12 }}>✏️</button>
                  <button onClick={() => setLocations(prev=>prev.filter(l=>l.id!==loc.id))}
                    style={{ ...btn(t), padding:"4px 10px", fontSize:12, color:t.danger }}>🗑️</button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* ── ROLES TAB ── */}
      {tab==="roles" && (
        <div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:14 }}>
            <h3 style={{ margin:0, color:t.text, fontSize:17, fontWeight:800 }}>Roles y Permisos</h3>
            <button onClick={() => setShowAddR(true)} style={btn(t,"primary")}>＋ Crear Rol</button>
          </div>
          <div style={{ display:"grid", gap:14 }}>
            {roles.map(role => (
              <div key={role.id} style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, padding:18 }}>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:12 }}>
                  <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                    <span style={{ fontWeight:800, color:t.text, fontSize:16 }}>{role.name}</span>
                    {role.id==="r0" && <span style={{ fontSize:11, background:"#F59E0B22", color:"#F59E0B",
                      borderRadius:5, padding:"2px 8px" }}>Rol protegido</span>}
                    <span style={{ fontSize:12, color:t.muted }}>
                      {users.filter(u=>u.roleId===role.id).length} usuario(s)
                    </span>
                  </div>
                  <div style={{ display:"flex", gap:6 }}>
                    <button onClick={() => setEditRole(role)} style={btn(t)}>✏️ Editar</button>
                    {role.id!=="r0" &&
                      <button onClick={() => setDelRoleId(role.id)} style={{ ...btn(t), color:t.danger }}>🗑️</button>}
                  </div>
                </div>
                <div style={{ display:"flex", flexWrap:"wrap", gap:6 }}>
                  {role.permissions.includes("all") ? (
                    <span style={{ background:"#F59E0B22", color:"#F59E0B", borderRadius:6,
                      padding:"4px 12px", fontSize:12, fontWeight:700 }}>✅ Acceso completo al sistema</span>
                  ) : role.permissions.length===0 ? (
                    <span style={{ color:t.muted, fontSize:13, fontStyle:"italic" }}>Sin permisos asignados</span>
                  ) : role.permissions.map(p => {
                    const perm = ALL_PERMS.find(x=>x.id===p);
                    return perm ? (
                      <span key={p} style={{ background:t.info+"22", color:t.info,
                        borderRadius:6, padding:"4px 10px", fontSize:12 }}>{perm.label}</span>
                    ) : null;
                  })}
                </div>
              </div>
            ))}
          </div>
          {(showAddR||editRole) &&
            <RoleModal t={t} role={editRole} onSave={saveRole}
              onClose={() => { setShowAddR(false); setEditRole(null); }} />}
          {delRoleId &&
            <ConfirmModal t={t}
              message="¿Eliminar este rol? Los usuarios asignados quedarán sin permisos."
              onConfirm={() => deleteRole(delRoleId)} onCancel={() => setDelRoleId(null)} />}
        </div>
      )}
    </div>
  );
}

function UserModal({ t, user, roles, onSave, onClose }) {
  const [f, setF] = useState({
    name:     user?.name||"",
    username: user?.username||"",
    password: user?.password||"",
    roleId:   user?.roleId||roles[0]?.id||"",
    localId:  user?.localId||null,
  });
  const set = (k,v) => setF(p=>({...p,[k]:v}));
  const valid = f.name && f.username && f.password && f.roleId;
  return (
    <div style={modalOverlay}>
      <div style={modalBox(t)}>
        <h3 style={{ margin:"0 0 20px", color:t.text, fontSize:17 }}>
          {user ? "✏️ Editar Usuario" : "＋ Crear Usuario"}
        </h3>
        <div style={{ display:"grid", gap:14 }}>
          {[["name","Nombre completo *"],["username","Nombre de usuario *"],["password","Contraseña *"]].map(([k,label])=>(
            <div key={k}>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>{label.toUpperCase()}</label>
              <input style={inp(t)} value={f[k]} onChange={e=>set(k,e.target.value)} />
            </div>
          ))}
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>ROL *</label>
            <select style={inp(t)} value={f.roleId} onChange={e=>set("roleId",e.target.value)}>
              {roles.map(r=><option key={r.id} value={r.id}>{r.name}</option>)}
            </select>
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>LOCAL ASIGNADO</label>
            <select style={inp(t)} value={f.localId||""} onChange={e=>set("localId",e.target.value||null)}>
              <option value="">— Sin local fijo (puede cambiar) —</option>
              {LOCALS.map(l=><option key={l} value={l}>{l}</option>)}
            </select>
            <p style={{ fontSize:11, color:t.muted, margin:"4px 0 0" }}>
              Si el rol tiene "Acceso a múltiples locales", podrá cambiar igual.
            </p>
          </div>
        </div>
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end", marginTop:22 }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => valid && onSave(f)} style={{ ...btn(t,"primary"), opacity:valid?1:0.45 }}>
            {user ? "Guardar cambios" : "Crear usuario"}
          </button>
        </div>
      </div>
    </div>
  );
}

function RoleModal({ t, role, onSave, onClose }) {
  const [name,  setName]  = useState(role?.name||"");
  const [perms, setPerms] = useState(
    role?.permissions.includes("all") ? [] : (role?.permissions||[])
  );
  const toggle = (p) => setPerms(prev => prev.includes(p) ? prev.filter(x=>x!==p) : [...prev,p]);
  const valid = name.trim();
  return (
    <div style={modalOverlay}>
      <div style={modalBox(t)}>
        <h3 style={{ margin:"0 0 20px", color:t.text, fontSize:17 }}>
          {role ? "✏️ Editar Rol" : "＋ Crear Rol"}
        </h3>
        <div>
          <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>NOMBRE DEL ROL *</label>
          <input style={{ ...inp(t), marginBottom:20 }} value={name}
            onChange={e=>setName(e.target.value)} placeholder="Ej: Vendedor Senior" />
          <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:10 }}>PERMISOS</label>
          <div style={{ display:"grid", gap:8 }}>
            {ALL_PERMS.map(p => (
              <label key={p.id} style={{
                display:"flex", alignItems:"center", gap:10, cursor:"pointer",
                padding:"10px 14px", borderRadius:8,
                background: perms.includes(p.id) ? "#F59E0B14" : t.card2,
                border: `1px solid ${perms.includes(p.id) ? "#F59E0B66" : t.border}`,
              }}>
                <input type="checkbox" checked={perms.includes(p.id)} onChange={() => toggle(p.id)}
                  style={{ accentColor:"#F59E0B", width:16, height:16 }} />
                <span style={{ color:t.text, fontSize:14 }}>{p.label}</span>
              </label>
            ))}
          </div>
        </div>
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end", marginTop:22 }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => valid && onSave({ name:name.trim(), permissions:perms })}
            style={{ ...btn(t,"primary"), opacity:valid?1:0.45 }}>
            {role ? "Guardar cambios" : "Crear rol"}
          </button>
        </div>
      </div>
    </div>
  );
}
