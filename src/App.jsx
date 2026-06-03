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
        border-color: #DC2626 !important;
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
  "Central":                 { icon: "🏢", color: "#DC2626" },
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
  { id: "request_prep",         label: "Solicitar preparaciones de vehículos" },
  { id: "manage_prep_config",   label: "Configurar sistema de preparaciones" },
  { id: "view_reports",         label: "Ver resumen y reportes históricos" },
  { id: "view_all_stock",       label: "Ver stock de todos los locales (solo lectura)" },
  { id: "request_transfer",     label: "Solicitar traslado de vehículos" },
  { id: "manage_transfers",     label: "Confirmar/rechazar traslados entrantes" },
  { id: "request_reservation",  label: "Solicitar reserva de vehículos" },
];

const VEHICLE_STATUS = {
  available:  { label:"Disponible",     color:"#22C55E", icon:"✅" },
  sold:       { label:"Vendido",        color:"#8B5CF6", icon:"💰" },
  reserved:   { label:"Reservado",      color:"#3B82F6", icon:"📌" },
  in_prep:    { label:"En preparación", color:"#DC2626", icon:"🔧" },
  in_transit: { label:"En tránsito",    color:"#06B6D4", icon:"🚛" },
};

const PENDING_BLOCKS = [
  { id:"pending_tasks",     label:"Tareas personales",            icon:"📝", desc:"Notas y tareas libres del usuario" },
  { id:"my_preps",          label:"Mis preparaciones asignadas",  icon:"🔧", desc:"Preparaciones asignadas a mí" },
  { id:"prep_requests",     label:"Solicitudes de preparación",   icon:"📋", desc:"Solicitudes pendientes de aprobación" },
  { id:"vehicles_no_loc",   label:"Vehículos sin ubicar",         icon:"📍", desc:"Autos sin ubicación asignada en mi local" },
  { id:"upcoming_events",   label:"Eventos próximos",             icon:"📅", desc:"Eventos del calendario en los próximos 7 días" },
  { id:"vehicles_no_plate", label:"Vehículos sin patente",        icon:"🚗", desc:"Autos sin patente en mi local" },
  { id:"cupos_status",      label:"Estado de cupos",              icon:"🎯", desc:"Cupos de preparación disponibles hoy" },
];
const MONTHS_ES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
const DAYS_ES   = ["Dom","Lun","Mar","Mié","Jue","Vie","Sáb"];
const genId = () => Math.random().toString(36).slice(2,9);
const todayStr = () => new Date().toISOString().slice(0,10);
const fmtDate = (d) => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;

/* ── Initial Data ───────────────────────────────────────────────────────────── */
const INIT_ROLES = [
  { id:"r0", name:"Administrador",  permissions:["all"], pendingBlocks:["pending_tasks","prep_requests","vehicles_no_loc","upcoming_events","vehicles_no_plate"] },
  { id:"r1", name:"Vendedor",       permissions:["view_inventory","view_calendar","view_pending","request_prep","view_all_stock","request_transfer","request_reservation"], pendingBlocks:["pending_tasks","upcoming_events"] },
  { id:"r2", name:"Preparador",     permissions:["view_inventory","edit_inventory","import_excel","view_pending","manage_preparations"], pendingBlocks:["my_preps","upcoming_events","vehicles_no_loc"] },
  { id:"r3", name:"Encargado",      permissions:["view_inventory","edit_inventory","import_excel","view_pending","view_calendar","edit_calendar","view_general","view_all_locals","manage_preparations","manage_locations","manage_prep_config","manage_transfers","request_transfer","request_reservation","view_all_stock","view_reports"], pendingBlocks:["pending_tasks","prep_requests","vehicles_no_loc","upcoming_events","vehicles_no_plate","cupos_status"] },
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
  accent:       "#DC2626",
  accentText:   "#1A1A20",
  danger:       dark ? "#F87171" : "#DC2626",
  success:      dark ? "#4ADE80" : "#16A34A",
  info:         dark ? "#60A5FA" : "#2563EB",
  sidebar:      dark ? "#0D0D11" : "#18181C",
  sidebarText:  "#EDECE8",
  sidebarMuted: "#6B6B7A",
  sidebarActive:"#DC2626",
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
          background:"#DC2626", borderRadius:24,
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
  const [prepConfig,   setPrepConfig]   = useState({ mode:"solicitud", cuposDiarios:3, cuposSemanales:15 });
  const [prepRequests, setPrepRequests]  = useState([]);
  const [transfers,    setTransfers]    = useState([]);
  const [reservations, setReservations] = useState([]);
  const [notifications,setNotifications]= useState([]);
  const [stockMinimums,setStockMinimums]= useState({});
  const [accessLog,    setAccessLog]    = useState([]);
  const addAccessLog = (userId, userName, localId, action) =>
    setAccessLog(prev => [...prev, { id:genId(), userId, userName, localId, action,
      timestamp: new Date().toLocaleString("es-CL"),
      date: new Date().toLocaleDateString("es-CL") }]);

  const addNotification = (userId, type, message, vehicleId=null) =>
    setNotifications(prev => [...prev, { id:genId(), userId, type, message, vehicleId,
      read:false, createdAt:new Date().toLocaleString("es-CL") }]);
  const addHistory = (vehicleId, action, details, userId, userName) =>
    setHistory(prev => [...prev, { id:genId(), vehicleId, action, details, userId, userName,
      timestamp: new Date().toLocaleString("es-CL") }]);
  const [currentUser,setCurrentUser]= useState(null);
  const [local,      setLocal]      = useState(null);
  const [view,       setView]       = useState("inventory");
  const [showGeneral,setShowGeneral] = useState(false);

  // Auto-reminders: check on load and every 10 min
  useEffect(() => {
    const check = () => {
      if (!currentUser) return;
      const today = new Date(); today.setHours(0,0,0,0);
      // Overdue preps
      preps.filter(p => p.status==="pending" && p.dueDate && new Date(p.dueDate) < today)
        .forEach(p => {
          const v = vehicles.find(x=>x.id===p.vehicleId);
          const assignee = users.find(u=>u.id===p.assignedToId);
          if (assignee) {
            const alreadyNotified = notifications.some(n =>
              n.type==="prep_overdue" && n.vehicleId===p.vehicleId && n.read===false);
            if (!alreadyNotified) {
              setNotifications(prev => [...prev, {
                id:genId(), userId:assignee.id, type:"prep_overdue",
                message:`⚠️ Preparación vencida: ${v?v.brand+" "+v.model:"vehículo"} — lleva ${Math.abs(Math.floor((new Date(p.dueDate)-today)/86400000))} días vencida`,
                vehicleId:p.vehicleId, read:false,
                createdAt: new Date().toLocaleString("es-CL")
              }]);
            }
          }
        });
      // Idle vehicles (no history in last 30 days)
      const thirtyAgo = new Date(); thirtyAgo.setDate(thirtyAgo.getDate()-30);
      vehicles.filter(v => v.status==="available").forEach(v => {
        const lastMove = history.filter(h=>h.vehicleId===v.id)
          .sort((a,b)=>b.id.localeCompare(a.id))[0];
        if (!lastMove) return; // no history = newly added
        const lastDate = new Date(lastMove.timestamp.split(",")[0].split("/").reverse().join("-"));
        if (lastDate < thirtyAgo) {
          const alreadyNotified = notifications.some(n =>
            n.type==="vehicle_idle" && n.vehicleId===v.id && !n.read);
          if (!alreadyNotified) {
            // Notify encargados of that local
            users.filter(u => {
              const r = roles.find(x=>x.id===u.roleId);
              return u.localId===v.localId && r?.permissions?.includes("manage_preparations");
            }).forEach(u => {
              setNotifications(prev => [...prev, {
                id:genId(), userId:u.id, type:"vehicle_idle",
                message:`🕐 ${v.brand} ${v.model} (${v.internalNum||v.vin}) sin movimientos en más de 30 días`,
                vehicleId:v.id, read:false,
                createdAt: new Date().toLocaleString("es-CL")
              }]);
            });
          }
        }
      });
    };
    if (currentUser) { check(); const t2=setInterval(check,600000); return ()=>clearInterval(t2); }
  }, [currentUser]);

  if (!currentUser)
    return (<><GlobalStyles /><LoginScreen dark={dark} setDark={setDark} users={users}
      addAccessLog={addAccessLog}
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
      onLogout={() => { addAccessLog(currentUser.id,currentUser.name,local||"","logout"); setCurrentUser(null); setLocal(null); setShowGeneral(false); }}
      setShowGeneral={setShowGeneral}
      view={view} setView={setView}
      vehicles={vehicles} setVehicles={setVehicles}
      events={events} setEvents={setEvents}
      pending={pending} setPending={setPending}
      preps={preps} setPreps={setPreps}
      locations={locations} setLocations={setLocations}
      history={history} addHistory={addHistory}
      prepConfig={prepConfig} setPrepConfig={setPrepConfig}
      prepRequests={prepRequests} setPrepRequests={setPrepRequests}
      transfers={transfers} setTransfers={setTransfers}
      reservations={reservations} setReservations={setReservations}
      notifications={notifications} setNotifications={setNotifications} addNotification={addNotification}
      stockMinimums={stockMinimums} setStockMinimums={setStockMinimums}
      accessLog={accessLog} addAccessLog={addAccessLog}
      users={users} setUsers={setUsers}
    /></>
  );
}


/* ══════════════════════════════════════════════════════════════════════════════
   GENERAL VIEW — Vista de todos los locales
══════════════════════════════════════════════════════════════════════════════ */
function GeneralView({ t, dark, setDark, vehicles, events, pending, currentUser, roles, transfers, reservations, history, stockMinimums, setStockMinimums,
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
        <StatCard icon="⚠️" value={noPlate.length} label="Sin patente" color="#DC2626" warn />
        <StatCard icon="📅" value={todayEvts.length} label="Eventos hoy" color={t.info} />
        <StatCard icon="🔴" value={dupVins.length} label="VINs duplicados" color={t.danger} warn />
      </div>

      {/* ── Activity log (recent 10 history entries) */}
      {(history||[]).length > 0 && (
        <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:14,
          padding:"16px 20px", marginBottom:24 }}>
          <h3 style={{ margin:"0 0 12px", color:t.text, fontSize:15, fontWeight:700 }}>
            📋 Actividad Reciente
          </h3>
          <div style={{ display:"flex", flexDirection:"column", gap:8 }}>
            {[...history].reverse().slice(0,10).map(h => {
              const v = vehicles.find(x=>x.id===h.vehicleId);
              const meta = ACTION_META[h.action]||{icon:"📌",color:t.muted};
              return (
                <div key={h.id} style={{ display:"flex", gap:10, alignItems:"flex-start",
                  padding:"8px 12px", background:t.card2, borderRadius:8 }}>
                  <span style={{ fontSize:16, flexShrink:0 }}>{meta.icon}</span>
                  <div style={{ flex:1 }}>
                    <div style={{ fontSize:13, color:t.text }}>
                      {h.details}
                      {v && <span style={{ color:t.muted, marginLeft:6, fontSize:12 }}>
                        — {v.brand} {v.model}
                      </span>}
                    </div>
                    <div style={{ fontSize:11, color:t.muted }}>
                      {h.userName} · {h.timestamp}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ── Pending transfers summary ── */}
      {(transfers||[]).filter(t2=>t2.status==="pending").length > 0 && (
        <div style={{ background:"#3B82F615", border:"1px solid #3B82F644",
          borderRadius:14, padding:"14px 18px", marginBottom:24 }}>
          <h3 style={{ margin:"0 0 10px", color:"#3B82F6", fontSize:14, fontWeight:700 }}>
            🚛 Traslados en tránsito ({(transfers||[]).filter(t2=>t2.status==="pending").length})
          </h3>
          {(transfers||[]).filter(t2=>t2.status==="pending").map(tr => {
            const v=vehicles.find(x=>x.id===tr.vehicleId);
            return (
              <div key={tr.id} style={{ fontSize:13, color:t.text, marginBottom:4 }}>
                <strong>{v?`${v.brand} ${v.model}`:"Vehículo"}</strong>
                {" "}{tr.fromLocal} → {tr.toLocal}
                {" · "}Responsable: {tr.assignedTo} · {tr.estimatedDate}
              </div>
            );
          })}
        </div>
      )}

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
                    color: s.noPlate>0 ? "#DC2626" : t.success }}>{s.noPlate}</div>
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
                          : <span style={{ color:"#DC2626", fontSize:10 }}>Sin patente</span>}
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
          <span style={{ fontSize:17, fontWeight:900, color:"#DC2626", letterSpacing:0.5 }}>🚗 AutoStock Pro</span>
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
function LoginScreen({ dark, setDark, users, onLogin, addAccessLog }) {
  const t = T(dark);
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [error,    setError]    = useState("");
  const [loading,  setLoading]  = useState(false);
  const pwRef = useRef();

  const handleLogin = () => {
    if (loading) return;
    const u = users.find(x => x.username===username && x.password===password);
    if (u) {
      setLoading(true);
      if (addAccessLog) addAccessLog(u.id, u.name, u.localId||"General", "login");
      setTimeout(() => onLogin(u), 500);
    } else {
      setError("Usuario o contraseña incorrectos");
      setTimeout(() => setError(""), 3000);
    }
  };

  return (
    <div style={{ minHeight:"100vh", background:dark?"#0D0D12":"#F0F2F5",
      display:"flex", alignItems:"center", justifyContent:"center",
      fontFamily:"system-ui,sans-serif", padding:16 }}>

      <button onClick={() => setDark(!dark)} style={{
        ...btn(t), position:"fixed", top:16, right:16, fontSize:12,
        background:t.card, border:`1px solid ${t.border}`,
      }}>{dark ? "☀️" : "🌙"}</button>

      <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:20,
        padding:"40px 36px", width:"100%", maxWidth:360,
        boxShadow:dark?"0 24px 64px rgba(0,0,0,0.5)":"0 8px 48px rgba(0,0,0,0.10)" }}>

        {/* Logo area */}
        <div style={{ display:"flex", flexDirection:"column", alignItems:"center",
          marginBottom:28, gap:12 }}>
          <div style={{ width:72, height:72, borderRadius:16,
            background:dark?"#1a1a2a":"#EEF2FF",
            border:`1.5px solid ${dark?"#2a2a4a":"#C7D2FE"}`,
            display:"flex", flexDirection:"column", alignItems:"center",
            justifyContent:"center", gap:2 }}>
            {/* ↓ Replace this div with <img src="logo-derco.png" /> when you have the file */}
            <span style={{ fontSize:15, fontWeight:800, letterSpacing:1,
              color:dark?"#818CF8":"#4338CA" }}>DERCO</span>
            <span style={{ fontSize:9, color:dark?"#6366F1":"#6366F1",
              letterSpacing:0.5, fontWeight:600 }}>NUEVOS S.A.</span>
          </div>
          <div style={{ textAlign:"center" }}>
            <h1 style={{ margin:0, fontSize:20, fontWeight:700, color:t.text,
              letterSpacing:-0.3 }}>AutoStock Pro</h1>
            <p style={{ margin:"3px 0 0", fontSize:12, color:t.muted }}>
              Sistema de Gestión de Inventario Vehicular
            </p>
          </div>
        </div>

        {/* Divider */}
        <div style={{ height:1, background:t.border, marginBottom:24 }}/>

        {/* Form */}
        <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
          <div>
            <label style={{ display:"block", fontSize:10, fontWeight:700,
              color:t.muted, marginBottom:5, letterSpacing:0.8 }}>USUARIO</label>
            <input style={{ ...inp(t), fontSize:14, padding:"10px 14px" }}
              value={username} onChange={e=>setUsername(e.target.value)}
              onKeyDown={e=>e.key==="Enter"&&pwRef.current?.focus()}
              placeholder="tu.usuario" autoComplete="username" autoFocus />
          </div>
          <div>
            <label style={{ display:"block", fontSize:10, fontWeight:700,
              color:t.muted, marginBottom:5, letterSpacing:0.8 }}>CONTRASEÑA</label>
            <input ref={pwRef} type="password"
              style={{ ...inp(t), fontSize:14, padding:"10px 14px" }}
              value={password} onChange={e=>setPassword(e.target.value)}
              onKeyDown={e=>e.key==="Enter"&&handleLogin()}
              placeholder="••••••••" autoComplete="current-password" />
          </div>

          {error ? (
            <div style={{ background:t.danger+"15", border:`1px solid ${t.danger}44`,
              borderRadius:8, padding:"9px 12px", fontSize:12, color:t.danger }}>
              ⚠️ {error}
            </div>
          ) : <div style={{ height:0 }}/>}

          <button onClick={handleLogin} disabled={loading||!username||!password}
            style={{ ...btn(t,"primary"), width:"100%", justifyContent:"center",
              padding:"11px 0", fontSize:14, borderRadius:10, marginTop:4,
              opacity:loading||!username||!password?0.5:1,
              transition:"opacity 0.2s" }}>
            {loading ? "Ingresando..." : "Ingresar →"}
          </button>
        </div>

        {/* Credentials hint */}
        <details style={{ marginTop:18 }}>
          <summary style={{ fontSize:11, color:t.muted, cursor:"pointer",
            listStyle:"none", display:"flex", alignItems:"center", gap:4 }}>
            <span>▸</span> Cuentas de prueba
          </summary>
          <div style={{ marginTop:10, background:t.card2, borderRadius:10,
            border:`1px solid ${t.border}`, overflow:"hidden" }}>
            {[["admin","admin123","Administrador","#6366F1"],
              ["jperez","1234","Vendedor","#22C55E"],
              ["cjara","1234","Encargado","#DC2626"]].map(([u,p,r,c])=>(
              <div key={u} onClick={()=>{setUsername(u);setPassword(p);}}
                style={{ padding:"8px 12px", display:"flex",
                  justifyContent:"space-between", alignItems:"center",
                  cursor:"pointer", borderBottom:`1px solid ${t.border}`,
                  transition:"background 0.12s" }}
                onMouseOver={e=>e.currentTarget.style.background=t.card}
                onMouseOut={e=>e.currentTarget.style.background=""}>
                <span style={{ fontSize:12, color:t.text }}>
                  <code style={{ color:"#F59E0B" }}>{u}</code>
                  <span style={{ color:t.muted }}> / {p}</span>
                </span>
                <span style={{ fontSize:10, fontWeight:700, padding:"2px 8px",
                  borderRadius:20, background:c+"18", color:c }}>{r}</span>
              </div>
            ))}
          </div>
        </details>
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
              onMouseOver={e => { e.currentTarget.style.borderColor="#DC2626"; e.currentTarget.style.background=t.card; }}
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
  locations, setLocations, history, addHistory,
  prepConfig, setPrepConfig, prepRequests, setPrepRequests,
  transfers, setTransfers, reservations, setReservations,
  notifications, setNotifications, addNotification,
  stockMinimums, setStockMinimums,
  accessLog, addAccessLog }) {

  const t = T(dark);
  const can = (p) => hasPerm(currentUser, roles, p);
  const adm = isAdmin(currentUser, roles);
  const [chatOpen,    setChatOpen]    = useState(false);
  const [isMobile,    setIsMobile]    = useState(window.innerWidth < 768);
  useEffect(() => {
    const onResize = () => setIsMobile(window.innerWidth < 768);
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);
  const [globalSearch,setGlobalSearch] = useState("");
  const [showGSearch, setShowGSearch]  = useState(false);
  const myPendingCount = pending.filter(p => p.userId === currentUser.id).length;
  const gResults = globalSearch.trim().length > 1 ? [
    ...(vehicles||[]).filter(v => {
      const q = globalSearch.toLowerCase();
      return [v.brand,v.model,v.internalNum,v.vin,v.plate,v.color]
        .some(f => f && String(f).toLowerCase().includes(q));
    }).slice(0,6).map(v => ({ type:"vehicle", label:`${v.brand} ${v.model}`, sub:`${v.internalNum||v.vin} · ${v.localId}`, icon:"🚘", localId:v.localId, v })),
    ...(users||[]).filter(u => u.name.toLowerCase().includes(globalSearch.toLowerCase())||
      u.username.toLowerCase().includes(globalSearch.toLowerCase())
    ).slice(0,3).map(u => ({ type:"user", label:u.name, sub:u.username, icon:"👤" })),
  ] : [];

  const myTransferAlerts = transfers.filter(t2 =>
    t2.status==="pending" && t2.toLocal===local).length +
    reservations.filter(r => r.status==="pending" && r.fromLocal===local).length +
    (notifications||[]).filter(n => n.userId===currentUser.id && !n.read).length;

  const navItems = [
    can("view_inventory")  && { id:"inventory",   icon:"🚘", label:"Inventario" },
    can("view_all_stock") && !can("view_all_locals") && { id:"stock_global", icon:"🌐", label:"Stock Global" },
    can("view_pending")    && { id:"pending",     icon:"⏳", label:"Mis Pendientes",
      badge: (myPendingCount + myTransferAlerts) || null },
    { id:"calendar",  icon:"📅", label:"Calendario" },
    can("manage_preparations") && { id:"preparations", icon:"🔧", label:"Preparaciones",
      badge: preps.filter(p=>p.localId===local && p.status!=="completed").length || null },
    can("view_general")    && { id:"general",    icon:"🌐", label:"Vista General" },
    can("view_reports")    && { id:"reports",    icon:"📊", label:"Resumen" },
    adm                    && { id:"admin",      icon:"⚙️", label:"Administración" },
  ].filter(Boolean);

  const activeView = navItems.find(n => n.id === view) ? view : navItems[0]?.id;

  return (
    <div style={{ display:"flex", height:"100vh", background:t.bg, fontFamily:"system-ui,sans-serif", overflow:"hidden" }}>

      {/* ── Sidebar ── */}
      <div className="sidebar" style={{ width:isMobile?0:224, background:t.sidebar, display:isMobile?"none":"flex", flexDirection:"column",
        flexShrink:0, borderRight:`1px solid rgba(255,255,255,0.06)` }}>
        <div style={{ padding:"20px 16px 14px", borderBottom:"1px solid rgba(255,255,255,0.07)",
          cursor:"pointer" }} onClick={() => setView(navItems[0]?.id||"inventory")}
          title="Volver al inicio">
          <div style={{ fontSize:19, fontWeight:900, color:"#DC2626", letterSpacing:1 }}>AutoStock</div>
          <div style={{ fontSize:11, color:t.sidebarMuted, marginTop:3 }}>{local}</div>
        </div>
        <nav style={{ flex:1, padding:"10px 8px", overflowY:"auto" }}>
          {navItems.map(item => (
            <button key={item.id} onClick={() => { setView(item.id); addAccessLog(currentUser.id,currentUser.name,local,`view:${item.id}`); }} style={{
              display:"flex", alignItems:"center", gap:10, width:"100%",
              padding:"10px 12px", borderRadius:8, border:"none", cursor:"pointer",
              background: activeView===item.id ? t.sidebarActiveBg : "transparent",
              color: activeView===item.id ? t.sidebarActive : t.sidebarText,
              fontSize:14, fontWeight: activeView===item.id ? 700 : 400, marginBottom:2,
            }}>
              <span>{item.icon}</span>
              <span style={{ flex:1, textAlign:"left" }}>{item.label}</span>
              {item.badge ? <span style={{ background:"#DC2626", color:"#1A1A20", borderRadius:10,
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
          {/* Global search */}
          <div style={{ position:"relative" }}>
            <input
              value={globalSearch}
              onChange={e => { setGlobalSearch(e.target.value); setShowGSearch(true); }}
              onFocus={() => setShowGSearch(true)}
              onBlur={() => setTimeout(()=>setShowGSearch(false),200)}
              placeholder="🔍 Buscar vehículo, VIN, usuario..."
              style={{ ...inp(t), width:260, fontSize:13, padding:"7px 14px", borderRadius:10 }}
            />
            {showGSearch && gResults.length > 0 && (
              <div style={{ position:"absolute", top:"calc(100% + 6px)", left:0, width:340,
                background:t.card, border:`1px solid ${t.border}`, borderRadius:12,
                boxShadow:"0 8px 32px rgba(0,0,0,0.3)", zIndex:100, overflow:"hidden" }}>
                {gResults.map((r,i) => (
                  <div key={i} onClick={() => {
                    if (r.type==="vehicle") {
                      if (r.v.localId !== local && can("view_all_locals")) setLocal(r.v.localId);
                      setView("inventory");
                    }
                    setGlobalSearch(""); setShowGSearch(false);
                  }} style={{ padding:"10px 14px", display:"flex", gap:10,
                    alignItems:"center", cursor:"pointer",
                    borderBottom:i<gResults.length-1?`1px solid ${t.border}`:"none" }}
                    onMouseOver={e=>e.currentTarget.style.background=t.card2}
                    onMouseOut={e=>e.currentTarget.style.background=""}>
                    <span style={{ fontSize:20 }}>{r.icon}</span>
                    <div>
                      <div style={{ fontWeight:600, color:t.text, fontSize:13 }}>{r.label}</div>
                      <div style={{ fontSize:11, color:t.muted }}>{r.sub}</div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
          <div style={{ display:"flex", gap:8 }}>
            <button onClick={() => setChatOpen(o => !o)} style={{
              ...btn(t, chatOpen ? "primary" : "default"), fontSize:13,
              boxShadow: chatOpen ? "0 0 0 2px #DC262644" : "none"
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
              locations={locations} history={history} addHistory={addHistory}
              prepRequests={prepRequests} setPrepRequests={setPrepRequests}
              prepConfig={prepConfig}
              transfers={transfers} setTransfers={setTransfers}
              addNotification={addNotification}
              reservations={reservations} setReservations={setReservations} />}
          {activeView==="pending" &&
            <PendingView t={t} pending={pending} setPending={setPending}
              currentUser={currentUser} users={users} roles={roles}
              vehicles={vehicles} preps={preps} events={events} local={local}
              transfers={transfers} setTransfers={setTransfers}
              reservations={reservations} setReservations={setReservations}
              notifications={notifications} setNotifications={setNotifications}
              addNotification={addNotification}
              prepRequests={prepRequests} setPrepRequests={setPrepRequests}
              stockMinimums={stockMinimums} setStockMinimums={setStockMinimums}
              can={can} addHistory={addHistory} setPreps={setPreps}
              setEvents={setEvents} />}
          {activeView==="stock_global" && can("view_all_stock") &&
            <StockSpectatorView t={t} vehicles={vehicles} local={local}
              currentUser={currentUser} users={users} locations={locations}
              transfers={transfers} setTransfers={setTransfers}
              reservations={reservations} setReservations={setReservations}
              notifications={notifications} addNotification={addNotification}
              addHistory={addHistory} />}
          {activeView==="calendar" &&
            <CalendarView t={t} events={events} setEvents={setEvents}
              local={local} currentUser={currentUser} can={can} />}
          {activeView==="preparations" && can("manage_preparations") &&
            <PreparationsView t={t} preps={preps} setPreps={setPreps}
              vehicles={vehicles} events={events} setEvents={setEvents}
              local={local} currentUser={currentUser} users={users} can={can}
              prepConfig={prepConfig} setPrepConfig={setPrepConfig}
              prepRequests={prepRequests} setPrepRequests={setPrepRequests}
              addHistory={addHistory} addNotification={addNotification} />}
          {activeView==="reports" && can("view_reports") &&
            <ReportsView t={t} vehicles={vehicles} history={history}
              preps={preps} transfers={transfers} users={users}
              local={local} can={can} currentUser={currentUser} />}
          {activeView==="general" && can("view_general") &&
            <GeneralView t={t} vehicles={vehicles} events={events} pending={pending}
              currentUser={currentUser} roles={roles}
              onSelectLocal={(l) => { setLocal(l); setView("inventory"); }}
              standalone={false}
              transfers={transfers} reservations={reservations}
              history={history} stockMinimums={stockMinimums}
              setStockMinimums={setStockMinimums} />}
          {activeView==="admin" && adm &&
            <AdminView t={t} users={users} setUsers={setUsers}
              roles={roles} setRoles={setRoles} currentUser={currentUser}
              locations={locations} setLocations={setLocations} local={local}
              accessLog={accessLog} />}
        </div>
      </div>

      {/* Mobile bottom nav */}
      {isMobile && (
        <div style={{ position:"fixed", bottom:0, left:0, right:0,
          background:t.sidebar, borderTop:"1px solid rgba(255,255,255,0.08)",
          padding:"6px 4px", zIndex:90, display:"flex", justifyContent:"space-around" }}>
          {navItems.slice(0,5).map(item => (
            <button key={item.id} onClick={()=>setView(item.id)} style={{
              background:"none", border:"none",
              color:activeView===item.id?t.sidebarActive:t.sidebarMuted,
              display:"flex", flexDirection:"column", alignItems:"center", gap:1,
              padding:"4px 8px", cursor:"pointer", flex:1, minWidth:0 }}>
              <span style={{ fontSize:20 }}>{item.icon}</span>
              <span style={{ fontSize:9, fontWeight:activeView===item.id?700:400 }}>
                {item.label.split(" ")[0]}
              </span>
              {item.badge ? <span style={{ background:"#DC2626", color:"#1A1A20", borderRadius:8,
                padding:"0 4px", fontSize:9, fontWeight:800 }}>{item.badge}</span> : null}
            </button>
          ))}
        </div>
      )}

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
   DASHBOARD VIEW
══════════════════════════════════════════════════════════════════════════════ */
function DashboardView({ t, vehicles, preps, transfers, reservations, prepRequests,
  notifications, history, currentUser, local, can, setView, roles, users }) {

  const role = roles.find(r => r.id === currentUser.roleId);
  const now  = new Date(); now.setHours(0,0,0,0);

  // Stats
  const localVehs   = vehicles.filter(v => v.localId === local);
  const activePreps = preps.filter(p => p.localId===local && p.status==="pending");
  const overduePreps= activePreps.filter(p => p.dueDate && new Date(p.dueDate)<now);
  const pendingTransfers = transfers.filter(t2 => t2.toLocal===local && t2.status==="pending");
  const pendingRequests  = prepRequests.filter(r => r.localId===local && r.status==="pending");
  const unreadNotifs = notifications.filter(n => n.userId===currentUser.id && !n.read);
  const recentHistory = [...history].reverse().slice(0,5);

  // Vehicle status breakdown
  const byStatus = {};
  localVehs.forEach(v => {
    const s = v.status||"available";
    byStatus[s] = (byStatus[s]||0)+1;
  });

  const hour = new Date().getHours();
  const greeting = hour < 12 ? "Buenos días" : hour < 19 ? "Buenas tardes" : "Buenas noches";

  const StatCard = ({ icon, value, label, color, sub, onClick }) => (
    <div onClick={onClick} style={{ background:t.card, border:`1px solid ${t.border}`,
      borderRadius:14, padding:"18px 20px", flex:1, minWidth:140,
      cursor:onClick?"pointer":"default",
      transition:"transform 0.15s, box-shadow 0.15s",
      boxShadow: onClick?"0 2px 8px rgba(0,0,0,0.1)":"none" }}
      onMouseOver={e=>{if(onClick){e.currentTarget.style.transform="translateY(-2px)";e.currentTarget.style.boxShadow="0 8px 24px rgba(0,0,0,0.15)";}}}
      onMouseOut={e=>{e.currentTarget.style.transform="";e.currentTarget.style.boxShadow=onClick?"0 2px 8px rgba(0,0,0,0.1)":"none";}}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:12 }}>
        <div style={{ width:40, height:40, borderRadius:10, background:color+"22",
          display:"flex", alignItems:"center", justifyContent:"center", fontSize:20 }}>{icon}</div>
        {sub && <span style={{ fontSize:11, color:"#EF4444", fontWeight:700,
          background:"#EF444418", borderRadius:20, padding:"2px 8px" }}>{sub}</span>}
      </div>
      <div style={{ fontSize:32, fontWeight:900, color:t.text, lineHeight:1 }}>{value}</div>
      <div style={{ fontSize:12, color:t.muted, marginTop:4 }}>{label}</div>
    </div>
  );

  const ActionCard = ({ icon, label, desc, color, onClick }) => (
    <button onClick={onClick} style={{ ...btn(t), flexDirection:"column", alignItems:"flex-start",
      padding:"16px", height:"auto", gap:8, flex:1, minWidth:140, textAlign:"left",
      border:`1px solid ${color}33`, background:color+"0A" }}
      onMouseOver={e=>{e.currentTarget.style.background=color+"18";e.currentTarget.style.borderColor=color+"66";}}
      onMouseOut={e=>{e.currentTarget.style.background=color+"0A";e.currentTarget.style.borderColor=color+"33";}}>
      <span style={{ fontSize:24 }}>{icon}</span>
      <div>
        <div style={{ fontWeight:700, color:t.text, fontSize:13 }}>{label}</div>
        <div style={{ fontSize:11, color:t.muted, marginTop:2 }}>{desc}</div>
      </div>
    </button>
  );

  return (
    <div style={{ padding:"28px 32px", maxWidth:1100, margin:"0 auto" }}>

      {/* Header */}
      <div style={{ marginBottom:28 }}>
        <h1 style={{ margin:"0 0 4px", fontSize:26, fontWeight:900, color:t.text }}>
          {greeting}, {currentUser.name.split(" ")[0]} 👋
        </h1>
        <p style={{ margin:0, color:t.muted, fontSize:14 }}>
          {LOCAL_META[local]?.icon} {local} · {role?.name} ·{" "}
          {new Date().toLocaleDateString("es-CL",{weekday:"long",day:"numeric",month:"long"})}
        </p>
      </div>

      {/* Alerts bar */}
      {(overduePreps.length>0 || pendingTransfers.length>0 || unreadNotifs.length>0) && (
        <div style={{ background:"#EF444410", border:"1px solid #EF444433",
          borderRadius:12, padding:"12px 18px", marginBottom:24,
          display:"flex", gap:16, flexWrap:"wrap", alignItems:"center" }}>
          <span style={{ fontWeight:700, color:"#EF4444", fontSize:14 }}>⚠️ Requiere atención:</span>
          {overduePreps.length>0 && <span style={{ fontSize:13, color:"#EF4444" }}>{overduePreps.length} preparación{overduePreps.length!==1?"es":""} vencida{overduePreps.length!==1?"s":""}</span>}
          {pendingTransfers.length>0 && <span style={{ fontSize:13, color:"#DC2626" }}>· {pendingTransfers.length} traslado{pendingTransfers.length!==1?"s":""} por confirmar</span>}
          {unreadNotifs.length>0 && <span style={{ fontSize:13, color:"#3B82F6" }}>· {unreadNotifs.length} notificación{unreadNotifs.length!==1?"es":""} sin leer</span>}
        </div>
      )}

      {/* Main stats */}
      <div style={{ display:"flex", gap:14, flexWrap:"wrap", marginBottom:24 }}>
        <StatCard icon="🚘" value={localVehs.length} label="Vehículos en inventario"
          color="#3B82F6" onClick={()=>setView("inventory")} />
        <StatCard icon="✅" value={localVehs.filter(v=>(v.status||"available")==="available").length}
          label="Disponibles" color="#22C55E" onClick={()=>setView("inventory")} />
        <StatCard icon="🔧" value={activePreps.length}
          label="Preparaciones activas" color="#DC2626"
          sub={overduePreps.length>0?overduePreps.length+" vencidas":null}
          onClick={()=>setView("preparations")} />
        {(pendingTransfers.length>0||pendingRequests.length>0) && (
          <StatCard icon="📋" value={pendingTransfers.length+pendingRequests.length}
            label="Solicitudes pendientes" color="#8B5CF6"
            onClick={()=>setView("pending")} />
        )}
      </div>

      {/* Status breakdown */}
      <div style={{ display:"flex", gap:8, flexWrap:"wrap", marginBottom:24 }}>
        {Object.entries(VEHICLE_STATUS).map(([k,v]) => {
          const count = byStatus[k]||0;
          if (!count) return null;
          return (
            <span key={k} style={{ fontSize:12, fontWeight:700, padding:"5px 14px",
              borderRadius:20, background:v.color+"18", color:v.color,
              border:`1px solid ${v.color}33` }}>
              {v.icon} {v.label}: {count}
            </span>
          );
        })}
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:20 }}>

        {/* Quick actions */}
        <div>
          <h3 style={{ margin:"0 0 12px", color:t.text, fontSize:15, fontWeight:700 }}>
            ⚡ Acciones rápidas
          </h3>
          <div style={{ display:"flex", gap:10, flexWrap:"wrap" }}>
            {can("edit_inventory") && (
              <ActionCard icon="➕" label="Agregar vehículo"
                desc="Ingresar un auto al inventario" color="#22C55E"
                onClick={()=>setView("inventory")} />
            )}
            {can("manage_preparations") && (
              <ActionCard icon="🔧" label="Nueva preparación"
                desc="Asignar prep a un vehículo" color="#DC2626"
                onClick={()=>setView("preparations")} />
            )}
            {can("request_transfer") && (
              <ActionCard icon="🔄" label="Ver stock global"
                desc="Consultar otros locales" color="#3B82F6"
                onClick={()=>setView(can("view_all_locals")?"general":"stock_global")} />
            )}
            <ActionCard icon="📅" label="Calendario"
              desc="Eventos y recordatorios" color="#8B5CF6"
              onClick={()=>setView("calendar")} />
          </div>
        </div>

        {/* Recent activity */}
        <div>
          <h3 style={{ margin:"0 0 12px", color:t.text, fontSize:15, fontWeight:700 }}>
            📋 Actividad reciente
          </h3>
          {recentHistory.length===0 ? (
            <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12,
              padding:"24px", textAlign:"center", color:t.muted }}>
              <div style={{ fontSize:32, marginBottom:8 }}>📋</div>
              <p style={{ margin:0, fontSize:13 }}>Sin actividad registrada aún</p>
            </div>
          ) : (
            <div style={{ background:t.card, border:`1px solid ${t.border}`,
              borderRadius:12, overflow:"hidden" }}>
              {recentHistory.map((h,i) => {
                const v   = vehicles.find(x=>x.id===h.vehicleId);
                const meta= ACTION_META[h.action]||{icon:"📌",color:t.muted};
                return (
                  <div key={h.id} style={{ padding:"11px 16px", display:"flex", gap:10,
                    alignItems:"center",
                    borderBottom:i<recentHistory.length-1?`1px solid ${t.border}`:"none" }}>
                    <span style={{ fontSize:18, flexShrink:0 }}>{meta.icon}</span>
                    <div style={{ flex:1, minWidth:0 }}>
                      <div style={{ fontSize:13, color:t.text, fontWeight:500,
                        overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>
                        {h.details}
                      </div>
                      <div style={{ fontSize:11, color:t.muted }}>
                        {h.userName} · {h.timestamp}
                      </div>
                    </div>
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


/* ══════════════════════════════════════════════════════════════════════════════
   REPORTS VIEW
══════════════════════════════════════════════════════════════════════════════ */
function ReportsView({ t, vehicles, history, preps, transfers, users, local, can, currentUser }) {
  const [period,      setPeriod]      = useState("weekly");   // weekly | monthly | annual
  const [showHistory, setShowHistory] = useState(false);

  /* ── Date helpers ── */
  const parseTs = ts => {
    if (!ts) return null;
    try {
      // Format: "3/6/2025, 14:23:45" or "03-06-2025 14:23"
      const parts = ts.split(",")[0].trim().split("/");
      if (parts.length === 3) {
        const [d,m,y] = parts;
        return new Date(parseInt(y), parseInt(m)-1, parseInt(d));
      }
    } catch(e) {}
    return new Date(ts);
  };

  const getRange = (p, offset=0) => {
    const now = new Date();
    let start, end, label, shortLabel;
    if (p === "weekly") {
      const day = now.getDay() || 7;
      start = new Date(now); start.setDate(now.getDate() - day + 1 - offset*7); start.setHours(0,0,0,0);
      end   = new Date(start); end.setDate(start.getDate() + 6); end.setHours(23,59,59,999);
      const opts = {day:"numeric",month:"short"};
      label = `Semana del ${start.toLocaleDateString("es-CL",opts)} al ${end.toLocaleDateString("es-CL",opts)}${offset===0?" (actual)":""}`;
      shortLabel = `S-${Math.ceil((start.getDate())/7)} ${start.toLocaleDateString("es-CL",{month:"short",year:"2-digit"})}`;
    } else if (p === "monthly") {
      start = new Date(now.getFullYear(), now.getMonth() - offset, 1);
      end   = new Date(now.getFullYear(), now.getMonth() - offset + 1, 0, 23, 59, 59);
      label = start.toLocaleDateString("es-CL",{month:"long",year:"numeric"});
      shortLabel = start.toLocaleDateString("es-CL",{month:"short",year:"2-digit"});
      if (offset===0) label += " (en curso)";
    } else {
      const yr = now.getFullYear() - offset;
      start = new Date(yr, 0, 1);
      end   = new Date(yr, 11, 31, 23, 59, 59);
      label = `Año ${yr}${offset===0?" (en curso)":""}`;
      shortLabel = String(yr);
    }
    return { start, end, label, shortLabel };
  };

  const calcStats = (start, end) => {
    const inRange = h => {
      const d = parseTs(h.timestamp);
      return d && d >= start && d <= end;
    };
    const hInRange = history.filter(inRange);

    const ingresados   = hInRange.filter(h=>h.action==="created"||h.action==="imported").length;
    const completadas  = hInRange.filter(h=>h.action==="prep_completed").length;
    const traslados    = hInRange.filter(h=>h.action==="transfer_confirmed").length;
    const vendidos     = hInRange.filter(h=>h.action==="status_changed"&&h.details?.includes("Vendido")).length;
    const ubicaciones  = hInRange.filter(h=>h.action==="location_changed").length;
    const movimientos  = hInRange.length;

    // Stock al final del período
    const localStock = vehicles.filter(v => v.localId === local).length;

    // Top usuarios activos
    const userActivity = {};
    hInRange.forEach(h => {
      if (!h.userName) return;
      userActivity[h.userName] = (userActivity[h.userName]||0)+1;
    });
    const topUsers = Object.entries(userActivity)
      .sort((a,b)=>b[1]-a[1]).slice(0,3);

    // Desglose por tipo de acción
    const byAction = {};
    hInRange.forEach(h => { byAction[h.action]=(byAction[h.action]||0)+1; });

    return { ingresados, completadas, traslados, vendidos, ubicaciones, movimientos, localStock, topUsers, byAction, total:hInRange.length };
  };

  const currentRange = getRange(period, 0);
  const stats        = calcStats(currentRange.start, currentRange.end);

  // Progress within period
  const now = new Date();
  const totalMs    = currentRange.end - currentRange.start;
  const elapsedMs  = Math.min(now - currentRange.start, totalMs);
  const progress   = Math.round((elapsedMs/totalMs)*100);

  // Historical periods (last 8w / 12m / 3y)
  const histCount = period==="weekly"?8:period==="monthly"?12:3;
  const historicalPeriods = Array.from({length:histCount},(_, i)=>i+1).map(i => {
    const r = getRange(period, i);
    return { ...r, stats: calcStats(r.start, r.end) };
  });

  const STAT_DEFS = [
    { key:"ingresados",  label:"Vehículos ingresados", icon:"📥", color:"#3B82F6" },
    { key:"vendidos",    label:"Marcados como vendidos",icon:"💰", color:"#8B5CF6" },
    { key:"completadas", label:"Preparaciones hechas",  icon:"✅", color:"#22C55E" },
    { key:"traslados",   label:"Traslados confirmados", icon:"🔄", color:"#06B6D4" },
    { key:"movimientos", label:"Movimientos en historial",icon:"📋",color:"#DC2626" },
  ];

  return (
    <div style={{ padding:"24px 28px", maxWidth:900, margin:"0 auto" }}>

      {/* Header */}
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start",
        marginBottom:24, flexWrap:"wrap", gap:12 }}>
        <div>
          <h2 style={{ margin:"0 0 4px", fontSize:20, fontWeight:800, color:t.text }}>
            📊 Resumen
          </h2>
          <p style={{ margin:0, fontSize:13, color:t.muted }}>
            {local} · Estadísticas de actividad del inventario
          </p>
        </div>
        <div style={{ display:"flex", gap:6 }}>
          {[["weekly","Semanal"],["monthly","Mensual"],["annual","Anual"]].map(([p,l])=>(
            <button key={p} onClick={()=>{setPeriod(p);setShowHistory(false);}}
              style={{ ...btn(t, period===p?"primary":"default"), fontSize:13, padding:"6px 16px" }}>
              {l}
            </button>
          ))}
        </div>
      </div>

      {/* Current period header */}
      <div style={{ background:t.card, border:`1px solid ${t.border}`,
        borderRadius:14, padding:"16px 20px", marginBottom:20 }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center",
          marginBottom:10, flexWrap:"wrap", gap:8 }}>
          <span style={{ fontWeight:700, color:t.text, fontSize:15 }}>
            {currentRange.label}
          </span>
          <span style={{ fontSize:12, color:t.muted }}>
            {progress}% del período transcurrido
          </span>
        </div>
        {/* Progress bar */}
        <div style={{ height:6, background:t.card2, borderRadius:6, overflow:"hidden" }}>
          <div style={{ height:"100%", width:`${progress}%`,
            background:"linear-gradient(90deg,#3B82F6,#8B5CF6)",
            borderRadius:6, transition:"width 0.5s ease" }}/>
        </div>
      </div>

      {/* Stats grid */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(150px,1fr))",
        gap:12, marginBottom:24 }}>
        {STAT_DEFS.map(d => (
          <div key={d.key} style={{ background:t.card, border:`1px solid ${t.border}`,
            borderRadius:12, padding:"16px 18px" }}>
            <div style={{ width:36, height:36, borderRadius:8,
              background:d.color+"18", display:"flex", alignItems:"center",
              justifyContent:"center", fontSize:18, marginBottom:10 }}>{d.icon}</div>
            <div style={{ fontSize:28, fontWeight:800, color:t.text,
              lineHeight:1 }}>{stats[d.key]||0}</div>
            <div style={{ fontSize:11, color:t.muted, marginTop:4,
              lineHeight:1.3 }}>{d.label}</div>
          </div>
        ))}
      </div>

      {/* Top users + breakdown row */}
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16, marginBottom:24 }}>

        {/* Top usuarios */}
        <div style={{ background:t.card, border:`1px solid ${t.border}`,
          borderRadius:12, padding:"16px 18px" }}>
          <p style={{ margin:"0 0 12px", fontWeight:700, color:t.text, fontSize:14 }}>
            👤 Usuarios más activos
          </p>
          {stats.topUsers.length===0 ? (
            <p style={{ margin:0, color:t.muted, fontSize:13, fontStyle:"italic" }}>
              Sin actividad en este período
            </p>
          ) : stats.topUsers.map(([name,count],i)=>(
            <div key={name} style={{ display:"flex", alignItems:"center", gap:10,
              marginBottom:8, padding:"8px 10px", background:t.card2, borderRadius:8 }}>
              <span style={{ fontSize:16, fontWeight:800, color:t.muted,
                width:20, textAlign:"center" }}>{i+1}</span>
              <span style={{ flex:1, fontSize:13, color:t.text, fontWeight:600 }}>{name}</span>
              <span style={{ fontSize:12, fontWeight:700, padding:"2px 8px",
                borderRadius:12, background:t.accent+"22", color:t.accent }}>
                {count} acciones
              </span>
            </div>
          ))}
        </div>

        {/* Desglose por acción */}
        <div style={{ background:t.card, border:`1px solid ${t.border}`,
          borderRadius:12, padding:"16px 18px" }}>
          <p style={{ margin:"0 0 12px", fontWeight:700, color:t.text, fontSize:14 }}>
            📋 Tipos de movimiento
          </p>
          {Object.keys(stats.byAction).length===0 ? (
            <p style={{ margin:0, color:t.muted, fontSize:13, fontStyle:"italic" }}>
              Sin movimientos en este período
            </p>
          ) : Object.entries(stats.byAction).slice(0,5).map(([action,count])=>{
            const meta = ACTION_META[action]||{icon:"📌",label:action,color:t.muted};
            return (
              <div key={action} style={{ display:"flex", alignItems:"center", gap:8,
                marginBottom:7 }}>
                <span style={{ fontSize:14, flexShrink:0 }}>{meta.icon}</span>
                <span style={{ flex:1, fontSize:12, color:t.muted }}>{meta.label||action}</span>
                <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                  <div style={{ height:4, borderRadius:4,
                    width:Math.max(8,Math.round((count/stats.total)*80))+"px",
                    background:meta.color||t.accent }}/>
                  <span style={{ fontSize:11, fontWeight:700, color:t.text,
                    minWidth:16, textAlign:"right" }}>{count}</span>
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* Historical toggle */}
      <button onClick={()=>setShowHistory(p=>!p)}
        style={{ ...btn(t), width:"100%", justifyContent:"center", padding:"10px",
          fontSize:13, marginBottom:showHistory?14:0 }}>
        {showHistory?"▲ Ocultar historial":"▼ Ver períodos anteriores"}
      </button>

      {/* Historical periods */}
      {showHistory && (
        <div style={{ display:"grid",
          gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))", gap:12 }}>
          {historicalPeriods.map((hp,i) => (
            <div key={i} style={{ background:t.card, border:`1px solid ${t.border}`,
              borderRadius:12, padding:"14px 16px" }}>
              <p style={{ margin:"0 0 10px", fontSize:12, fontWeight:700,
                color:t.muted }}>{hp.shortLabel}</p>
              {STAT_DEFS.slice(0,3).map(d=>(
                <div key={d.key} style={{ display:"flex", justifyContent:"space-between",
                  marginBottom:6, fontSize:12 }}>
                  <span style={{ color:t.muted }}>{d.icon} {d.label.split(" ")[0]}</span>
                  <span style={{ fontWeight:700, color:hp.stats[d.key]>0?t.text:t.muted }}>
                    {hp.stats[d.key]||0}
                  </span>
                </div>
              ))}
              <div style={{ marginTop:8, paddingTop:8, borderTop:`1px solid ${t.border}`,
                fontSize:11, color:t.muted, display:"flex", justifyContent:"space-between" }}>
                <span>Total movimientos</span>
                <span style={{ fontWeight:700, color:t.text }}>{hp.stats.movimientos||0}</span>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}


/* ══════════════════════════════════════════════════════════════════════════════
   INVENTORY VIEW
══════════════════════════════════════════════════════════════════════════════ */
/* ── Bulk Prep Modal ─────────────────────────────────────────────────────── */
function BulkPrepModal({ t, vehicles, currentUser, users, local, can, prepConfig, onSave, onClose }) {
  const [dueDate,      setDueDate]      = useState(todayStr());
  const [assignedToId, setAssignedToId] = useState("");
  const [notes,        setNotes]        = useState("");
  const isManager = can("manage_preparations");

  return (
    <div style={modalOverlay}>
      <div style={{...modalBox(t), maxWidth:440}}>
        <h3 style={{margin:"0 0 4px", color:t.text, fontSize:16}}>
          🔧 {isManager?"Asignar Preparación":"Solicitar Preparación"} — {vehicles.length} vehículos
        </h3>
        <div style={{background:t.card2, border:`1px solid ${t.border}`, borderRadius:10,
          padding:"10px 14px", marginBottom:14}}>
          <div style={{fontSize:12, color:t.muted, marginBottom:4}}>Vehículos seleccionados:</div>
          <div style={{display:"flex", flexWrap:"wrap", gap:4}}>
            {vehicles.map(v => (
              <span key={v.id} style={{background:t.card, border:`1px solid ${t.border}`,
                borderRadius:6, padding:"2px 8px", fontSize:11, color:t.text}}>
                {v.brand} {v.model} ({v.internalNum||v.vin})
              </span>
            ))}
          </div>
        </div>
        <div style={{display:"grid", gap:12, marginBottom:16}}>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              FECHA {isManager?"LÍMITE":"DESEADA"}
            </label>
            <input type="date" style={inp(t)} value={dueDate} onChange={e=>setDueDate(e.target.value)}/>
          </div>
          {isManager && (
            <div>
              <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
                ASIGNAR A
              </label>
              <select style={inp(t)} value={assignedToId} onChange={e=>setAssignedToId(e.target.value)}>
                <option value="">— Sin asignar —</option>
                {users.map(u=><option key={u.id} value={u.id}>{u.name}</option>)}
              </select>
            </div>
          )}
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>NOTAS</label>
            <textarea style={{...inp(t), height:64, resize:"vertical"}} value={notes}
              onChange={e=>setNotes(e.target.value)} placeholder="Instrucciones para todos los vehículos..."/>
          </div>
        </div>
        <div style={{display:"flex", gap:8, justifyContent:"flex-end"}}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => onSave({dueDate, assignedToId, notes})} style={btn(t,"primary")}>
            {isManager?"✅ Asignar a los "+vehicles.length+" vehículos":"📋 Enviar solicitudes"}
          </button>
        </div>
      </div>
    </div>
  );
}


function InventoryView({ t, vehicles, setVehicles, local, can, currentUser, pending, setPending, preps, setPreps, events, setEvents, users, locations, history, addHistory, prepRequests, setPrepRequests, prepConfig, transfers, setTransfers, addNotification, reservations, setReservations }) {
  const [search,     setSearch]     = useState("");
  const [showAdd,    setShowAdd]    = useState(false);
  const [editing,    setEditing]    = useState(null);
  const [confirmDel, setConfirmDel] = useState(null);
  const [showImport,    setShowImport]    = useState(false);
  const [selectedIds,    setSelectedIds]    = useState(new Set());
  const [selectionMode,  setSelectionMode]  = useState(false);
  const [confirmBulkDel, setConfirmBulkDel] = useState(false);
  const [bulkAction,     setBulkAction]     = useState(null); // "transfer"|"prep"|"location"
  const [assignPrepVehicle, setAssignPrepVehicle] = useState(null);
  const [condition,     setCondition]     = useState("new");
  const [showExportMenu,setShowExportMenu] = useState(false);
  const [showBrandPanel,setShowBrandPanel] = useState(false);
  const [selectedBrand, setSelectedBrand]  = useState(null);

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
  const [requestPrepVehicle,setRequestPrepVehicle]=useState(null);
  const [transferVehicle,   setTransferVehicle]   = useState(null);
  const localLocations = locations.filter(l=>l.localId===local);

  useEffect(() => { setSelectedIds(new Set()); }, [local]);

  const toggleSelect    = (id) => setSelectedIds(prev => { const s=new Set(prev); s.has(id)?s.delete(id):s.add(id); return s; });
  const allSelected     = localVehicles => localVehicles.length > 0 && localVehicles.every(v => selectedIds.has(v.id));
  const toggleSelectAll = (localVehicles) => {
    if (allSelected(localVehicles)) setSelectedIds(new Set());
    else setSelectedIds(new Set(localVehicles.map(v=>v.id)));
  };
  const handleBulkDelete = () => {
    [...selectedIds].forEach(id => {
      const v = vehicles.find(x=>x.id===id);
      if (v) addHistory(id,"deleted",`Eliminado: ${v.brand} ${v.model}`,currentUser.id,currentUser.name);
    });
    setVehicles(prev => prev.filter(v => !selectedIds.has(v.id)));
    setSelectedIds(new Set());
    setConfirmBulkDel(false);
    setSelectionMode(false);
  };

  const exitSelection = () => { setSelectionMode(false); setSelectedIds(new Set()); setBulkAction(null); };

  const allLocalVehicles = vehicles.filter(v => v.localId === local);
  const conditionCounts = { new: allLocalVehicles.filter(v=>(v.condition||"new")==="new").length, used: allLocalVehicles.filter(v=>v.condition==="used").length };
  const localVehicles = allLocalVehicles.filter(v => (v.condition||"new") === condition && (!search ||
    [v.brand,v.model,v.color,v.internalNum,v.vin,v.plate].some(f=>f?.toLowerCase().includes(search.toLowerCase()))
  ));

  const selectedVehicles = localVehicles.filter(v => selectedIds.has(v.id));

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
          {can("edit_inventory") && (
            <button onClick={() => selectionMode ? exitSelection() : setSelectionMode(true)}
              style={{ ...btn(t, selectionMode?"primary":"default"), fontWeight:600 }}>
              {selectionMode ? `✕ Cancelar (${selectedIds.size})` : "☑️ Seleccionar"}
            </button>
          )}
          {can("import_excel") && !selectionMode && <button onClick={() => setShowImport(true)} style={btn(t)}>Importar Excel</button>}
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

      {/* ── Bulk action bar ── */}
      {selectionMode && selectedIds.size > 0 && (
        <div style={{ position:"sticky", top:0, zIndex:40, background:t.card,
          border:`2px solid ${t.accent}`, borderRadius:14, padding:"12px 18px",
          marginBottom:14, display:"flex", alignItems:"center", gap:10, flexWrap:"wrap",
          boxShadow:"0 4px 24px rgba(245,158,11,0.2)" }}>
          <span style={{ fontWeight:800, color:t.accent, fontSize:14 }}>
            ☑️ {selectedIds.size} seleccionado{selectedIds.size!==1?"s":""}
          </span>
          <div style={{ flex:1 }}/>
          {can("request_transfer") && (
            <button onClick={() => setBulkAction("transfer")}
              style={{ ...btn(t), color:"#3B82F6", borderColor:"#3B82F644", fontSize:13 }}>
              🔄 Trasladar
            </button>
          )}
          {(can("manage_preparations")||can("request_prep")) && (
            <button onClick={() => setBulkAction("prep")}
              style={{ ...btn(t), color:"#DC2626", borderColor:"#DC262644", fontSize:13 }}>
              🔧 Preparar
            </button>
          )}
          {localLocations.length > 0 && (
            <button onClick={() => setBulkAction("location")}
              style={{ ...btn(t), color:"#8B5CF6", borderColor:"#8B5CF644", fontSize:13 }}>
              📍 Mover ubicación
            </button>
          )}
          {can("edit_inventory") && (
            <button onClick={() => setConfirmBulkDel(true)}
              style={{ ...btn(t), color:t.danger, borderColor:t.danger+"44", fontSize:13 }}>
              🗑️ Eliminar
            </button>
          )}
          <button onClick={() => { setSelectedIds(new Set()); }}
            style={{ ...btn(t), fontSize:12, color:t.muted }}>
            Deseleccionar todo
          </button>
        </div>
      )}

      {/* Summary badge */}
      <div style={{ marginBottom:12, display:"flex", alignItems:"center", gap:8 }}>
        <span style={{ background:LOCAL_META[local]?.color+"22", color:LOCAL_META[local]?.color,
          borderRadius:20, padding:"4px 14px", fontSize:13, fontWeight:700 }}>
          {condition==="new" ? "🆕" : "🔄"} {localVehicles.length} {condition==="new"?"nuevo":"usado"}{localVehicles.length!==1?"s":""} — {local}
        </span>
        <button onClick={()=>{setShowBrandPanel(p=>!p);setSelectedBrand(null);}}
          style={{...btn(t, showBrandPanel?"primary":"default"), padding:"4px 14px", fontSize:12}}>
          📊 Por marca
        </button>
      </div>

      {/* Table */}
      <div style={{ background:t.card, border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden" }}>
        <div style={{ overflowX:"auto" }}>
          <table style={{ width:"100%", borderCollapse:"collapse", fontSize:14, minWidth:700 }}>
            <thead>
              <tr style={{ background:t.card2 }}>
                {selectionMode && can("edit_inventory") && (
                  <th style={{ padding:"11px 14px", borderBottom:`1px solid ${t.border}`, width:40 }}>
                    <input type="checkbox"
                      checked={allSelected(localVehicles)}
                      onChange={() => toggleSelectAll(localVehicles)}
                      style={{ accentColor:"#DC2626", width:16, height:16, cursor:"pointer" }} />
                  </th>
                )}
                {["Marca","Modelo","Color","N° Interno","VIN / Chasis","Patente","📍 Ubicación","Estado",""].map((h,i) => (
                  <th key={i} style={{ padding:"11px 14px", textAlign:"left", fontWeight:700,
                    color:t.muted, fontSize:11, borderBottom:`1px solid ${t.border}`,
                    whiteSpace:"nowrap", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {localVehicles.length===0 ? (
                <tr><td colSpan={10} style={{ padding:"56px 20px", textAlign:"center" }}>
                  {search ? (
                    <div>
                      <div style={{ fontSize:40, marginBottom:10 }}>🔍</div>
                      <p style={{ margin:"0 0 6px", fontWeight:700, color:t.text, fontSize:15 }}>
                        Sin resultados para "{search}"
                      </p>
                      <p style={{ margin:0, color:t.muted, fontSize:13 }}>
                        Prueba con otro término — marca, modelo, VIN o N° interno
                      </p>
                    </div>
                  ) : allLocalVehicles.length === 0 ? (
                    <div>
                      <div style={{ fontSize:48, marginBottom:12 }}>🚗</div>
                      <p style={{ margin:"0 0 6px", fontWeight:700, color:t.text, fontSize:16 }}>
                        Este local no tiene vehículos aún
                      </p>
                      <p style={{ margin:"0 0 16px", color:t.muted, fontSize:13 }}>
                        Importa un Excel o agrega el primer vehículo manualmente
                      </p>
                      {can("edit_inventory") && (
                        <button onClick={() => setShowAdd(true)}
                          style={{ ...btn(t,"primary"), padding:"9px 22px", fontSize:14 }}>
                          ➕ Agregar primer vehículo
                        </button>
                      )}
                    </div>
                  ) : (
                    <div>
                      <div style={{ fontSize:40, marginBottom:10 }}>
                        {condition==="new" ? "🆕" : "🔄"}
                      </div>
                      <p style={{ margin:"0 0 6px", fontWeight:700, color:t.text, fontSize:15 }}>
                        No hay vehículos {condition==="new"?"nuevos":"usados"} en {local}
                      </p>
                      <p style={{ margin:0, color:t.muted, fontSize:13 }}>
                        Hay {allLocalVehicles.length} vehículo{allLocalVehicles.length!==1?"s":""} en el otro modo —{" "}
                        <span style={{ color:"#F59E0B", cursor:"pointer", fontWeight:600 }}
                          onClick={() => setCondition(condition==="new"?"used":"new")}>
                          ver {condition==="new"?"usados →":"nuevos →"}
                        </span>
                      </p>
                    </div>
                  )}
                </td></tr>
              ) : localVehicles.map(v => (
                <tr key={v.id} style={{ borderBottom:`1px solid ${t.border}`,
                  background: selectionMode && selectedIds.has(v.id) ? t.accent+"18" : "",
                  cursor: selectionMode ? "pointer" : "default" }}
                  onClick={() => selectionMode && toggleSelect(v.id)}
                  onMouseOver={e => { if (!selectionMode) e.currentTarget.style.background = t.card2; }}
                  onMouseOut={e  => { if (!selectionMode) e.currentTarget.style.background = ""; }}>
                  {selectionMode && can("edit_inventory") && (
                    <td style={{ padding:"11px 14px" }} onClick={e=>e.stopPropagation()}>
                      <input type="checkbox" checked={selectedIds.has(v.id)}
                        onChange={() => toggleSelect(v.id)}
                        style={{ accentColor:"#DC2626", width:16, height:16, cursor:"pointer" }} />
                    </td>
                  )}
                  <td style={{ padding:"11px 14px", color:t.text, fontWeight:700 }}>
                    <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                      {v.photos && v.photos[0] && (
                        <img src={v.photos[0]} alt="" style={{ width:36, height:28,
                          objectFit:"cover", borderRadius:5, flexShrink:0, border:`1px solid ${t.border}` }}/>
                      )}
                      <div>
                        {v.brand}
                    <span style={{ marginLeft:6, fontSize:10,
                      background:(v.condition||"new")==="new"?"#22C55E22":"#8B5CF622",
                      color:(v.condition||"new")==="new"?"#22C55E":"#8B5CF6",
                      borderRadius:4, padding:"1px 5px", fontWeight:700 }}>
                      {(v.condition||"new")==="new"?"N":"U"}
                    </span>
                    </div>
                    </div>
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
                  <td style={{ padding:"9px 12px" }}>
                    {(() => {
                      const st = VEHICLE_STATUS[v.status||"available"];
                      return (
                        <div style={{ position:"relative", display:"inline-block" }}>
                          <select value={v.status||"available"}
                            onChange={e => {
                              const newStatus = e.target.value;
                              setVehicles(prev => prev.map(x => x.id===v.id?{...x,status:newStatus}:x));
                              addHistory(v.id,"status_changed",`Estado → ${VEHICLE_STATUS[newStatus]?.label}`,currentUser.id,currentUser.name);
                            }}
                            style={{ fontSize:11, fontWeight:700, padding:"3px 8px", borderRadius:8, border:"none",
                              background:st.color+"22", color:st.color, cursor:"pointer",
                              appearance:"none", paddingRight:20 }}>
                            {Object.entries(VEHICLE_STATUS).map(([k,v2])=>(
                              <option key={k} value={k}>{v2.icon} {v2.label}</option>
                            ))}
                          </select>
                        </div>
                      );
                    })()}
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
                        {can("request_transfer") && !v.inTransfer && (
                          <button onClick={() => setTransferVehicle(v)}
                            style={{ ...btn(t), padding:"5px 10px", fontSize:12,
                              color:"#3B82F6", borderColor:"#3B82F644" }}
                            title="Trasladar vehículo">🔄 Trasladar</button>
                        )}
                        {v.inTransfer && (
                          <span style={{ fontSize:11, fontWeight:700, padding:"3px 8px",
                            background:"#DC262622", color:"#DC2626", borderRadius:8 }}>
                            🚛 En tránsito
                          </span>
                        )}
                        {can("request_prep") && (
                          <button onClick={() => setRequestPrepVehicle(v)}
                            style={{ ...btn(t), padding:"5px 10px", fontSize:12, color:"#DC2626", borderColor:"#DC262644" }}
                            title="Solicitar preparación">📋 Solicitar</button>
                        )}
                        {can("manage_preparations") && (() => {
                          const active = preps.find(p=>p.vehicleId===v.id && (p.status==="pending"||p.status==="in_progress"));
                          return (
                            <button onClick={() => setAssignPrepVehicle(v)}
                              style={{ ...btn(t), padding:"5px 10px",
                                color: active ? "#DC2626" : t.muted,
                                borderColor: active ? "#DC262644" : t.border }}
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
      {transferVehicle && (
        <TransferModal t={t} vehicle={transferVehicle} currentUser={currentUser}
          users={users} local={local}
          onSave={(transfer) => {
            setTransfers(prev => [...prev, transfer]);
            setVehicles(prev => prev.map(v => v.id===transferVehicle.id
              ? {...v, inTransfer:transfer.id} : v));
            addHistory(transferVehicle.id, "transfer_initiated",
              `Traslado iniciado hacia ${transfer.toLocal} por ${transfer.assignedTo}`,
              currentUser.id, currentUser.name);
            addNotification(null, "transfer_incoming",
              `Viene ${transferVehicle.brand} ${transferVehicle.model} desde ${local}`,
              transferVehicle.id);
            setTransferVehicle(null);
          }}
          onClose={() => setTransferVehicle(null)} />
      )}
      {/* ── Brand panel (slides in from right) ── */}
      {showBrandPanel && (() => {
        const shown2 = vehicles.filter(v => v.localId === local);
        const brands = {};
        shown2.forEach(v => {
          if (!brands[v.brand]) brands[v.brand] = { count:0, models:{}, new:0, used:0 };
          brands[v.brand].count++;
          if ((v.condition||"new")==="new") brands[v.brand].new++;
          else brands[v.brand].used++;
          const m = v.model||"–";
          if (!brands[v.brand].models[m]) brands[v.brand].models[m] = [];
          brands[v.brand].models[m].push(v);
        });
        return (
          <div style={{position:"fixed",right:0,top:0,bottom:0,width:340,zIndex:70,
            background:t.card,borderLeft:`1px solid ${t.border}`,
            boxShadow:"-6px 0 32px rgba(0,0,0,0.2)",display:"flex",flexDirection:"column"}}>
            <div style={{padding:"14px 16px",borderBottom:`1px solid ${t.border}`,
              background:t.card2,display:"flex",alignItems:"center",justifyContent:"space-between"}}>
              <div>
                <div style={{fontWeight:800,color:t.text,fontSize:15}}>📊 Stock por Marca</div>
                <div style={{fontSize:11,color:t.muted}}>{local} · {shown2.length} vehículos</div>
              </div>
              <button onClick={()=>{setShowBrandPanel(false);setSelectedBrand(null);}}
                style={{...btn(t),padding:"5px 10px",fontSize:12}}>✕</button>
            </div>
            <div style={{flex:1,overflowY:"auto",padding:12}}>
              {selectedBrand ? (
                <>
                  <button onClick={()=>setSelectedBrand(null)}
                    style={{...btn(t),padding:"5px 12px",fontSize:12,marginBottom:12}}>
                    ← Volver a marcas
                  </button>
                  <h4 style={{margin:"0 0 10px",color:t.text}}>{selectedBrand}</h4>
                  {Object.entries(brands[selectedBrand]?.models||{}).map(([model,vehs])=>(
                    <div key={model} style={{background:t.card2,border:`1px solid ${t.border}`,
                      borderRadius:10,padding:"10px 12px",marginBottom:8}}>
                      <div style={{fontWeight:700,color:t.text,fontSize:13,marginBottom:6}}>
                        {model} <span style={{color:t.muted,fontWeight:400}}>({vehs.length})</span>
                      </div>
                      {vehs.map(v=>(
                        <div key={v.id} style={{fontSize:12,color:t.muted,
                          padding:"4px 0",borderBottom:`1px solid ${t.border}`,
                          display:"flex",justifyContent:"space-between"}}>
                          <span>{v.internalNum||"–"} · {v.color}</span>
                          <span style={{fontSize:10,fontWeight:700,
                            color:(v.condition||"new")==="new"?"#22C55E":"#8B5CF6"}}>
                            {(v.condition||"new")==="new"?"🆕":"🔄"}
                          </span>
                        </div>
                      ))}
                    </div>
                  ))}
                </>
              ) : (
                Object.entries(brands).sort((a,b)=>b[1].count-a[1].count).map(([brand,data])=>(
                  <button key={brand} onClick={()=>setSelectedBrand(brand)} style={{
                    ...btn(t),width:"100%",justifyContent:"space-between",
                    padding:"11px 14px",marginBottom:6,textAlign:"left",height:"auto"}}>
                    <div>
                      <div style={{fontWeight:700,color:t.text,fontSize:14}}>{brand}</div>
                      <div style={{fontSize:11,color:t.muted,marginTop:2}}>
                        🆕 {data.new} nuevos · 🔄 {data.used} usados
                      </div>
                    </div>
                    <span style={{fontSize:20,fontWeight:800,color:"#F59E0B"}}>{data.count}</span>
                  </button>
                ))
              )}
            </div>
          </div>
        );
      })()}

      {/* Bulk transfer */}
      {bulkAction==="transfer" && selectedVehicles.length>0 && (
        <TransferModal t={t} vehicle={selectedVehicles[0]} currentUser={currentUser}
          users={users} local={local}
          onSave={(transfer) => {
            const newTransfers = selectedVehicles.map(v => ({
              ...transfer, id:genId(), vehicleId:v.id,
            }));
            setTransfers(prev => [...prev, ...newTransfers]);
            selectedVehicles.forEach(v =>
              addHistory(v.id,"transfer_initiated",
                `Traslado masivo hacia ${transfer.toLocal}`,currentUser.id,currentUser.name)
            );
            setBulkAction(null); exitSelection();
          }}
          onClose={() => setBulkAction(null)} />
      )}

      {/* Bulk prep */}
      {bulkAction==="prep" && selectedVehicles.length>0 && (
        <BulkPrepModal t={t} vehicles={selectedVehicles} currentUser={currentUser}
          users={users} local={local} can={can} prepConfig={prepConfig}
          onSave={(prepData) => {
            if (can("manage_preparations")) {
              setPreps(prev => [...prev, ...selectedVehicles.map(v => ({
                id:genId(), vehicleId:v.id, localId:local,
                assignedToId:prepData.assignedToId, assignedById:currentUser.id,
                dueDate:prepData.dueDate, notes:prepData.notes,
                status:"pending", createdAt:new Date().toLocaleDateString("es-CL")
              }))]);
              selectedVehicles.forEach(v =>
                addHistory(v.id,"prep_assigned",`Preparación asignada (masiva) para ${prepData.dueDate}`,currentUser.id,currentUser.name)
              );
            } else {
              setPrepRequests(prev => [...prev, ...selectedVehicles.map(v => ({
                id:genId(), vehicleId:v.id, localId:local,
                requestedById:currentUser.id, requestedBy:currentUser.name,
                notes:prepData.notes, requestedDate:prepData.dueDate,
                status:"pending", createdAt:new Date().toLocaleString("es-CL")
              }))]);
            }
            setBulkAction(null); exitSelection();
          }}
          onClose={() => setBulkAction(null)} />
      )}

      {/* Bulk location */}
      {bulkAction==="location" && selectedVehicles.length>0 && (
        <QuickLocationModal t={t} vehicle={selectedVehicles[0]} localLocations={localLocations}
          onSave={(locationId) => {
            setVehicles(prev => prev.map(v =>
              selectedIds.has(v.id) ? {...v, locationId} : v
            ));
            const loc = localLocations.find(l=>l.id===locationId);
            selectedVehicles.forEach(v =>
              addHistory(v.id,"location_changed",
                `Ubicación masiva → ${loc?loc.name:"Sin ubicar"}`,currentUser.id,currentUser.name)
            );
            setBulkAction(null); exitSelection();
          }}
          onClose={() => setBulkAction(null)} />
      )}

      {requestPrepVehicle && (
        <RequestPrepModal t={t} vehicle={requestPrepVehicle} currentUser={currentUser}
          prepConfig={prepConfig} prepRequests={prepRequests}
          onSave={(req) => {
            setPrepRequests(prev => [...prev, req]);
            setRequestPrepVehicle(null);
          }}
          onClose={() => setRequestPrepVehicle(null)} />
      )}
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
    status:     vehicle?.status||"available",
    photos:     vehicle?.photos||[],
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
                  background: f.condition===v ? "#DC2626" : "transparent",
                  color:      f.condition===v ? "#1A1A20" : t.muted,
                }}>{label}</button>
              ))}
            </div>
          </div>
          <div>
            <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>ESTADO</label>
            <select style={inp(t)} value={f.status||"available"} onChange={e=>set("status",e.target.value)}>
              {Object.entries(VEHICLE_STATUS).map(([k,v2])=>(
                <option key={k} value={k}>{v2.icon} {v2.label}</option>
              ))}
            </select>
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
                      <td style={{padding:"7px 10px", color:"#F59E0B", fontFamily:"monospace", fontSize:11}}>{row.internalNum||"--"}</td>
                      <td style={{padding:"7px 10px", color:row.vin?t.text:t.danger, fontFamily:"monospace", fontSize:10}}>{row.vin||"sin VIN"}</td>
                      <td style={{padding:"7px 10px", color:row.plate?t.text:t.muted, fontSize:11, fontStyle:row.plate?"normal":"italic"}}>{row.plate||"sin patente"}</td>
                      <td style={{padding:"7px 10px", fontSize:10}}>
                        {row.localResolved
                          ? <span style={{background:(LOCAL_META[row.localId]?.color||"#888")+"22", color:LOCAL_META[row.localId]?.color||t.muted, borderRadius:5, padding:"2px 7px", fontWeight:700}}>
                              {LOCAL_META[row.localId]?.icon} {row.localId.split(" ").pop()}
                            </span>
                          : <span style={{color:"#DC2626"}}>{row.localId.split(" ").pop()}</span>}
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
/* ── Transfer Modal ──────────────────────────────────────────────────────── */
function TransferModal({ t, vehicle, currentUser, users, local, onSave, onClose }) {
  const OTHER_LOCALS = ["Mall Plaza Sur","Mall Plaza Los Dominicos","DyP La Reina","Central"]
    .filter(l => l !== local);
  const [toLocal, setToLocal] = useState(OTHER_LOCALS[0]);
  const [assignedToId, setAssignedToId] = useState("");
  const [date, setDate] = useState(todayStr());
  const [note, setNote] = useState("");

  const handleSave = () => {
    const assignedUser = users.find(u => u.id === assignedToId);
    onSave({
      id: genId(),
      vehicleId: vehicle.id,
      fromLocal: local,
      toLocal,
      initiatedById: currentUser.id,
      initiatedBy: currentUser.name,
      assignedToId,
      assignedTo: assignedUser?.name || "Sin asignar",
      estimatedDate: date,
      note,
      status: "pending",
      createdAt: new Date().toLocaleString("es-CL"),
    });
  };

  return (
    <div style={modalOverlay}>
      <div style={{...modalBox(t), maxWidth:460}}>
        <h3 style={{margin:"0 0 4px", color:t.text, fontSize:16}}>🔄 Iniciar Traslado</h3>
        <div style={{background:t.card2, border:`1px solid ${t.border}`, borderRadius:10,
          padding:"10px 14px", marginBottom:16, fontSize:13}}>
          <strong style={{color:t.text}}>{vehicle.brand} {vehicle.model}</strong>
          <span style={{color:t.muted, marginLeft:8}}>{vehicle.internalNum} · {vehicle.plate||"sin patente"}</span>
        </div>
        <div style={{display:"grid", gap:12, marginBottom:16}}>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              LOCAL DESTINO *
            </label>
            <select style={inp(t)} value={toLocal} onChange={e=>setToLocal(e.target.value)}>
              {OTHER_LOCALS.map(l=><option key={l} value={l}>{LOCAL_META[l]?.icon} {l}</option>)}
            </select>
          </div>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              RESPONSABLE DEL TRASLADO
            </label>
            <select style={inp(t)} value={assignedToId} onChange={e=>setAssignedToId(e.target.value)}>
              <option value="">— Sin asignar —</option>
              {users.map(u=><option key={u.id} value={u.id}>{u.name}</option>)}
            </select>
          </div>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              FECHA ESTIMADA
            </label>
            <input type="date" style={inp(t)} value={date} onChange={e=>setDate(e.target.value)}/>
          </div>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              NOTA (opcional)
            </label>
            <textarea style={{...inp(t), height:70, resize:"vertical"}} value={note}
              onChange={e=>setNote(e.target.value)}
              placeholder="Motivo del traslado, instrucciones especiales..."/>
          </div>
        </div>
        <div style={{display:"flex", gap:8, justifyContent:"flex-end"}}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={handleSave} style={btn(t,"primary")}>🔄 Iniciar Traslado</button>
        </div>
      </div>
    </div>
  );
}

/* ── Reservation Modal ───────────────────────────────────────────────────── */
function ReservationModal({ t, vehicle, currentUser, local, onSave, onClose }) {
  const [days, setDays] = useState(3);
  const [reason, setReason] = useState("");

  return (
    <div style={modalOverlay}>
      <div style={{...modalBox(t), maxWidth:420}}>
        <h3 style={{margin:"0 0 4px", color:t.text, fontSize:16}}>📌 Solicitar Reserva</h3>
        <div style={{background:t.card2, border:`1px solid ${t.border}`, borderRadius:10,
          padding:"10px 14px", marginBottom:16, fontSize:13}}>
          <strong style={{color:t.text}}>{vehicle.brand} {vehicle.model}</strong>
          <span style={{color:t.muted, marginLeft:8}}>{vehicle.localId}</span>
        </div>
        <p style={{fontSize:12, color:t.muted, marginBottom:12}}>
          La reserva bloquea el vehículo temporalmente. El encargado del local origen debe aprobarla.
        </p>
        <div style={{display:"grid", gap:12, marginBottom:16}}>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              DURACIÓN (días)
            </label>
            <input type="number" min="1" max="30" style={inp(t)} value={days}
              onChange={e=>setDays(parseInt(e.target.value)||1)}/>
          </div>
          <div>
            <label style={{display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4}}>
              MOTIVO
            </label>
            <textarea style={{...inp(t), height:70, resize:"vertical"}} value={reason}
              onChange={e=>setReason(e.target.value)}
              placeholder="¿Para qué se necesita? ¿Tiene cliente interesado?..."/>
          </div>
        </div>
        <div style={{display:"flex", gap:8, justifyContent:"flex-end"}}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => onSave({
            id:genId(), vehicleId:vehicle.id, vehicleName:`${vehicle.brand} ${vehicle.model}`,
            fromLocal:vehicle.localId, requestedByLocal:local,
            requestedById:currentUser.id, requestedBy:currentUser.name,
            days, reason, status:"pending",
            createdAt:new Date().toLocaleString("es-CL"),
          })} style={btn(t,"primary")}>📌 Solicitar Reserva</button>
        </div>
      </div>
    </div>
  );
}

/* ── Stock Spectator View ─────────────────────────────────────────────────── */
function StockSpectatorView({ t, vehicles, local, currentUser, users, locations,
  transfers, setTransfers, reservations, setReservations, addNotification, addHistory }) {

  const [filterLocal, setFilterLocal] = useState(
    ["Mall Plaza Sur","Mall Plaza Los Dominicos","DyP La Reina","Central"].find(l=>l!==local) || "Mall Plaza Sur"
  );
  const [search,      setSearch]     = useState("");
  const [condFilter,  setCondFilter] = useState("all"); // all | new | used
  const [transferVeh, setTransferVeh]= useState(null);
  const [reserveVeh,  setReserveVeh] = useState(null);

  const OTHER_LOCALS = ["Mall Plaza Sur","Mall Plaza Los Dominicos","DyP La Reina","Central"]
    .filter(l => l !== local);

  const shown = vehicles.filter(v => {
    if (v.localId !== filterLocal) return false;
    if (condFilter==="new" && (v.condition||"new")!=="new") return false;
    if (condFilter==="used" && v.condition!=="used") return false;
    if (!search) return true;
    const q = search.toLowerCase();
    return [v.brand,v.model,v.color,v.internalNum,v.vin,v.plate]
      .some(f => f && String(f).toLowerCase().includes(q));
  });

  return (
    <div>
      <div style={{marginBottom:16}}>
        <h2 style={{margin:"0 0 4px", color:t.text, fontSize:20, fontWeight:800}}>
          🌐 Stock Global
        </h2>
        <p style={{margin:0, color:t.muted, fontSize:13}}>
          Vista de solo lectura. Puedes solicitar traslados y reservas.
        </p>
      </div>

      {/* Local tabs */}
      <div style={{display:"flex", gap:6, flexWrap:"wrap", marginBottom:14}}>
        {OTHER_LOCALS.map(l=>(
          <button key={l} onClick={()=>setFilterLocal(l)} style={{
            ...btn(t, filterLocal===l?"primary":"default"), fontSize:12,
            background:filterLocal===l?LOCAL_META[l].color:t.card2,
            color:filterLocal===l?"#fff":t.text, borderColor:"transparent",
          }}>
            {LOCAL_META[l].icon} {l.split(" ").slice(-2).join(" ")} ({vehicles.filter(v=>v.localId===l).length})
          </button>
        ))}
      </div>

      {/* Search + filter */}
      <div style={{display:"flex",gap:8,marginBottom:14,flexWrap:"wrap",alignItems:"center"}}>
        <input style={{...inp(t),flex:1,minWidth:200,maxWidth:320}} value={search}
          onChange={e=>setSearch(e.target.value)} placeholder="Buscar marca, modelo, VIN..."/>
        <select style={{...inp(t),width:"auto"}} value={condFilter}
          onChange={e=>setCondFilter(e.target.value)}>
          <option value="all">Todos ({vehicles.filter(v=>v.localId===filterLocal).length})</option>
          <option value="new">🆕 Nuevos ({vehicles.filter(v=>v.localId===filterLocal&&(v.condition||"new")==="new").length})</option>
          <option value="used">🔄 Usados ({vehicles.filter(v=>v.localId===filterLocal&&v.condition==="used").length})</option>
        </select>
      </div>

      {/* Table */}
      <div style={{border:`1px solid ${t.border}`, borderRadius:12, overflow:"hidden", overflowX:"auto"}}>
        <table style={{width:"100%", borderCollapse:"collapse", fontSize:13}}>
          <thead><tr style={{background:t.card2}}>
            {["Marca","Modelo","Color","N° Interno","VIN","Patente","Cond.","Estado","Acciones"].map(h=>(
              <th key={h} style={{padding:"9px 12px", textAlign:"left", color:t.muted,
                fontWeight:700, fontSize:10, borderBottom:`1px solid ${t.border}`, whiteSpace:"nowrap"}}>{h}</th>
            ))}
          </tr></thead>
          <tbody>
            {shown.length===0 ? (
              <tr><td colSpan={9} style={{padding:"40px 20px", textAlign:"center", color:t.muted}}>
                Sin vehículos en este local
              </td></tr>
            ) : shown.map(v => {
              const loc = locations.find(l=>l.id===v.locationId);
              const hasTransfer = transfers.find(t2=>t2.vehicleId===v.id&&t2.status==="pending");
              const hasReserve  = reservations.find(r=>r.vehicleId===v.id&&r.status==="approved");
              return (
                <tr key={v.id} style={{borderBottom:`1px solid ${t.border}`,
                  opacity:hasTransfer||hasReserve?0.7:1}}>
                  <td style={{padding:"9px 12px", fontWeight:600, color:t.text}}>{v.brand}</td>
                  <td style={{padding:"9px 12px", color:t.text}}>{v.model}</td>
                  <td style={{padding:"9px 12px", color:t.muted}}>{v.color}</td>
                  <td style={{padding:"9px 12px", color:"#F59E0B", fontFamily:"monospace", fontSize:11}}>{v.internalNum||"—"}</td>
                  <td style={{padding:"9px 12px", fontFamily:"monospace", fontSize:10, color:t.muted}}>{v.vin||"—"}</td>
                  <td style={{padding:"9px 12px", fontSize:11, color:v.plate?t.text:t.muted, fontStyle:v.plate?"normal":"italic"}}>{v.plate||"sin patente"}</td>
                  <td style={{padding:"9px 12px"}}>
                    <span style={{fontSize:10, fontWeight:700, padding:"2px 7px", borderRadius:5,
                      background:(v.condition||"new")==="new"?"#22C55E22":"#8B5CF622",
                      color:(v.condition||"new")==="new"?"#22C55E":"#8B5CF6"}}>
                      {(v.condition||"new")==="new"?"🆕 Nuevo":"🔄 Usado"}
                    </span>
                  </td>
                  <td style={{padding:"9px 12px", fontSize:11}}>
                    {hasTransfer && <span style={{color:"#DC2626",fontWeight:700}}>🚛 En tránsito</span>}
                    {hasReserve  && <span style={{color:"#8B5CF6",fontWeight:700}}>📌 Reservado</span>}
                    {!hasTransfer&&!hasReserve && <span style={{color:"#22C55E"}}>✅ Disponible</span>}
                  </td>
                  <td style={{padding:"9px 12px"}}>
                    {!hasTransfer && !hasReserve && (
                      <div style={{display:"flex", gap:6}}>
                        <button onClick={()=>setTransferVeh(v)}
                          style={{...btn(t), padding:"4px 10px", fontSize:11,
                            color:"#3B82F6", borderColor:"#3B82F644"}}>
                          🔄 Trasladar
                        </button>
                        <button onClick={()=>setReserveVeh(v)}
                          style={{...btn(t), padding:"4px 10px", fontSize:11,
                            color:"#8B5CF6", borderColor:"#8B5CF644"}}>
                          📌 Reservar
                        </button>
                      </div>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {transferVeh && (
        <TransferModal t={t} vehicle={transferVeh} currentUser={currentUser}
          users={users} local={local}
          onSave={(transfer) => {
            setTransfers(prev=>[...prev,transfer]);
            addHistory(transferVeh.id,"transfer_initiated",
              `Traslado solicitado hacia ${transfer.toLocal}`,currentUser.id,currentUser.name);
            setTransferVeh(null);
          }}
          onClose={()=>setTransferVeh(null)} />
      )}
      {reserveVeh && (
        <ReservationModal t={t} vehicle={reserveVeh} currentUser={currentUser} local={local}
          onSave={(res) => {
            setReservations(prev=>[...prev,res]);
            addHistory(reserveVeh.id,"reservation_requested",
              `Reserva solicitada por ${currentUser.name} desde ${local}`,currentUser.id,currentUser.name);
            setReserveVeh(null);
          }}
          onClose={()=>setReserveVeh(null)} />
      )}
    </div>
  );
}


function PendingBlock({ t, icon, title, count, color, children, right }) {
  return (
    <div style={{background:t.card,border:`1px solid ${t.border}`,borderRadius:14,overflow:"hidden",marginBottom:14}}>
      <div style={{padding:"11px 16px",background:t.card2,display:"flex",alignItems:"center",
        gap:8,borderBottom:`1px solid ${t.border}`}}>
        <span style={{fontSize:18}}>{icon}</span>
        <span style={{fontWeight:700,color:t.text,fontSize:14,flex:1}}>{title}</span>
        {count!==undefined && count>0 && (
          <span style={{fontSize:11,fontWeight:800,padding:"2px 9px",borderRadius:20,
            background:(color||t.accent)+"22",color:color||t.accent}}>{count}</span>
        )}
        {right}
      </div>
      <div style={{padding:"12px 16px"}}>{children}</div>
    </div>
  );
}


function PendingView({ t, pending, setPending, currentUser, users, roles, vehicles,
  preps, events, local, transfers, setTransfers, reservations, setReservations,
  notifications, setNotifications, addNotification, prepRequests, setPrepRequests,
  stockMinimums, setStockMinimums, can, addHistory, setPreps, setEvents }) {

  const [newTask, setNewTask]   = useState("");
  const [editId,  setEditId]    = useState(null);
  const [editTxt, setEditTxt]   = useState("");
  const [viewUser,setViewUser]  = useState(currentUser.id); // for team view
  const [showStockCfg, setShowStockCfg] = useState(false);

  const isManager = can("manage_transfers") || can("manage_preparations");
  const isAdmin2  = roles.find(r=>r.id===currentUser.roleId)?.permissions?.includes("all");

  // Who we're viewing (self or another user for managers)
  const viewingUser = users.find(u=>u.id===viewUser) || currentUser;
  const isSelf = viewUser === currentUser.id;

  // Data filtered for viewed user
  const myTasks    = (pending||[]).filter(p => p.userId===viewUser);
  const myPreps    = (preps||[]).filter(p => p.assignedToId===viewUser && p.status!=="completed" && p.status!=="cancelled");
  const incomingTransfers  = (transfers||[]).filter(t2 => t2.toLocal===local && t2.status==="pending");
  const myTransferRequests = (transfers||[]).filter(t2 => t2.initiatedById===viewUser);
  const incomingReserves   = (reservations||[]).filter(r => r.fromLocal===local && r.status==="pending");
  const myReserveRequests  = (reservations||[]).filter(r => r.requestedById===viewUser);
  const myPrepRequests     = (prepRequests||[]).filter(r => r.requestedById===viewUser);
  const myNotifs           = (notifications||[]).filter(n => n.userId===currentUser.id && !n.read);
  const today7             = new Date(); today7.setDate(today7.getDate()+7);
  const upcomingEvts       = (events||[]).filter(e => {
    if (!e.date||e.status==="done") return false;
    const d=new Date(e.date), now=new Date(); now.setHours(0,0,0,0);
    return d>=now && d<=today7 && (e.localId===local||e.userId===viewUser);
  });

  // Stock alert
  const minStock  = stockMinimums[local] || 0;
  const currStock = (vehicles||[]).filter(v=>v.localId===local).length;
  const stockAlert = minStock > 0 && currStock < minStock;

  const addTask = () => {
    if (!newTask.trim()) return;
    setPending(prev=>[...prev,{id:genId(),text:newTask.trim(),done:false,
      userId:currentUser.id,createdAt:new Date().toLocaleDateString("es-CL")}]);
    setNewTask("");
  };

  const empty = msg => <p style={{margin:0,color:t.muted,fontSize:13,fontStyle:'italic'}}>{msg}</p>;

  return (
    <div style={{padding:"24px 28px",maxWidth:780,margin:"0 auto"}}>

      {/* Header + team selector */}
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:20,flexWrap:"wrap",gap:10}}>
        <div>
          <h2 style={{margin:"0 0 4px",color:t.text,fontSize:20,fontWeight:800}}>⏳ Mis Pendientes</h2>
          <p style={{margin:0,color:t.muted,fontSize:13}}>
            {isSelf ? "Tu panel personal" : `Viendo a: ${viewingUser.name}`}
          </p>
        </div>
        {isManager && (
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <span style={{fontSize:12,color:t.muted}}>👥 Ver empleado:</span>
            <select style={{...inp(t),fontSize:12,padding:"6px 10px"}}
              value={viewUser} onChange={e=>setViewUser(e.target.value)}>
              {(isAdmin2
                ? users
                : users.filter(u=>u.localId===local||!u.localId)
              ).map(u=>(
                <option key={u.id} value={u.id}>
                  {u.name}{u.id===currentUser.id?" (yo)":""}
                </option>
              ))}
            </select>
          </div>
        )}
      </div>

      {/* Notifications */}
      {isSelf && myNotifs.length>0 && (
        <div style={{background:"#DC262615",border:"1px solid #DC262644",borderRadius:14,
          padding:"12px 16px",marginBottom:14}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
            <span style={{fontWeight:700,color:"#DC2626",fontSize:14}}>🔔 Notificaciones ({myNotifs.length})</span>
            <button onClick={()=>setNotifications(prev=>prev.map(n=>n.userId===currentUser.id?{...n,read:true}:n))}
              style={{...btn(t),padding:"3px 10px",fontSize:11}}>Marcar todas leídas</button>
          </div>
          {myNotifs.map(n=>(
            <div key={n.id} style={{display:"flex",gap:8,alignItems:"flex-start",marginBottom:6,fontSize:13}}>
              <span>🔔</span>
              <div style={{flex:1}}>
                <div style={{color:t.text}}>{n.message}</div>
                <div style={{fontSize:11,color:t.muted}}>{n.createdAt}</div>
              </div>
              <button onClick={()=>setNotifications(prev=>prev.map(x=>x.id===n.id?{...x,read:true}:x))}
                style={{...btn(t),padding:"2px 7px",fontSize:10}}>✕</button>
            </div>
          ))}
        </div>
      )}

      {/* Stock alert */}
      {isSelf && stockAlert && isManager && (
        <div style={{background:"#EF444415",border:"1px solid #EF444444",borderRadius:14,
          padding:"12px 16px",marginBottom:14}}>
          <span style={{fontWeight:700,color:"#EF4444",fontSize:14}}>
            ⚠️ Stock bajo en {local}: {currStock} vehículos (mínimo configurado: {minStock})
          </span>
        </div>
      )}

      {/* Incoming transfers (managers) */}
      {isSelf && isManager && incomingTransfers.length>0 && (
        <PendingBlock t={t} icon="🚛" title="Traslados por confirmar" count={incomingTransfers.length} color="#3B82F6">
          {incomingTransfers.map(tr=>{
            const v=vehicles.find(x=>x.id===tr.vehicleId);
            return (
              <div key={tr.id} style={{background:t.card2,borderRadius:10,padding:"12px 14px",
                marginBottom:8,display:"flex",justifyContent:"space-between",alignItems:"flex-start",
                flexWrap:"wrap",gap:8}}>
                <div>
                  <div style={{fontWeight:700,color:t.text,fontSize:14}}>
                    {v?`${v.brand} ${v.model} (${v.internalNum})`:"Vehículo desconocido"}
                  </div>
                  <div style={{fontSize:12,color:t.muted}}>
                    Desde <strong style={{color:t.text}}>{tr.fromLocal}</strong>
                    {" · "}Responsable: {tr.assignedTo||"sin asignar"}
                    {" · "}Fecha estimada: {tr.estimatedDate}
                  </div>
                  {tr.note && <div style={{fontSize:12,color:t.muted,marginTop:4}}>💬 {tr.note}</div>}
                </div>
                <div style={{display:"flex",gap:6}}>
                  <button style={{...btn(t),padding:"5px 12px",fontSize:12,color:"#EF4444"}}
                    onClick={()=>{
                      if (!window.confirm(`¿Rechazar el traslado de ${v?v.brand+" "+v.model:"este vehículo"} desde ${tr.fromLocal}? Esta acción no se puede deshacer.`)) return;
                      setTransfers(prev=>prev.map(x=>x.id===tr.id?{...x,status:"rejected"}:x));
                      if(v) addHistory(v.id,"transfer_rejected",`Traslado rechazado desde ${tr.fromLocal}`,currentUser.id,currentUser.name);
                    }}>Rechazar</button>
                  <button style={{...btn(t,"primary"),padding:"5px 12px",fontSize:12}}
                    onClick={()=>{
                      setTransfers(prev=>prev.map(x=>x.id===tr.id?{...x,status:"confirmed",confirmedAt:new Date().toLocaleString("es-CL"),confirmedBy:currentUser.name}:x));
                      if(v) {
                        // Move vehicle to this local
                        // setVehicles would need to be passed... let's just mark transfer confirmed for now
                        addHistory(v.id,"transfer_confirmed",`Traslado confirmado. Vehículo llegó a ${local}`,currentUser.id,currentUser.name);
                        addNotification(tr.initiatedById,"transfer_confirmed",
                          `Tu traslado de ${v.brand} ${v.model} fue confirmado por ${local}`,v.id);
                      }
                    }}>✅ Confirmar recepción</button>
                </div>
              </div>
            );
          })}
        </PendingBlock>
      )}

      {/* Incoming reservations (managers) */}
      {isSelf && isManager && incomingReserves.length>0 && (
        <PendingBlock t={t} icon="📌" title="Reservas por aprobar" count={incomingReserves.length} color="#8B5CF6">
          {incomingReserves.map(res=>{
            const v=vehicles.find(x=>x.id===res.vehicleId);
            return (
              <div key={res.id} style={{background:t.card2,borderRadius:10,padding:"12px 14px",
                marginBottom:8,display:"flex",justifyContent:"space-between",alignItems:"flex-start",
                flexWrap:"wrap",gap:8}}>
                <div>
                  <div style={{fontWeight:700,color:t.text,fontSize:14}}>
                    {v?`${v.brand} ${v.model}`:"Vehículo"} — solicitado por {res.requestedBy}
                  </div>
                  <div style={{fontSize:12,color:t.muted}}>
                    {res.days} días · desde {res.requestedByLocal}
                  </div>
                  {res.reason && <div style={{fontSize:12,color:t.muted,marginTop:4}}>💬 {res.reason}</div>}
                </div>
                <div style={{display:"flex",gap:6}}>
                  <button style={{...btn(t),padding:"5px 12px",fontSize:12,color:"#EF4444"}}
                    onClick={()=>{
                      if (!window.confirm("¿Rechazar esta solicitud de reserva? El solicitante será notificado.")) return;
                      setReservations(prev=>prev.map(x=>x.id===res.id?{...x,status:"rejected"}:x));
                    }}>Rechazar</button>
                  <button style={{...btn(t,"primary"),padding:"5px 12px",fontSize:12}}
                    onClick={()=>{
                      setReservations(prev=>prev.map(x=>x.id===res.id?{...x,status:"approved"}:x));
                      addNotification(res.requestedById,"reservation_approved",
                        `Tu reserva de ${v?v.brand+" "+v.model:"vehículo"} fue aprobada`,res.vehicleId);
                    }}>✅ Aprobar</button>
                </div>
              </div>
            );
          })}
        </PendingBlock>
      )}

      {/* Prep requests (managers) */}
      {isSelf && isManager && (prepRequests||[]).filter(r=>r.status==="pending"&&r.localId===local).length>0 && (
        <PendingBlock t={t} icon="🔧" title="Solicitudes de preparación" count={(prepRequests||[]).filter(r=>r.status==="pending"&&r.localId===local).length} color="#DC2626">
          {(prepRequests||[]).filter(r=>r.status==="pending"&&r.localId===local).map(req=>{
            const v=vehicles.find(x=>x.id===req.vehicleId);
            return (
              <div key={req.id} style={{background:t.card2,borderRadius:10,padding:"10px 14px",
                marginBottom:8,display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:8}}>
                <div>
                  <div style={{fontWeight:700,color:t.text,fontSize:13}}>
                    {v?`${v.brand} ${v.model} (${v.internalNum})`:"?"} — por {req.requestedBy}
                  </div>
                  <div style={{fontSize:12,color:t.muted}}>Fecha deseada: {req.requestedDate}</div>
                  {req.notes&&<div style={{fontSize:12,color:t.muted}}>💬 {req.notes}</div>}
                </div>
                <div style={{display:"flex",gap:6}}>
                  <button style={{...btn(t),padding:"4px 10px",fontSize:11,color:"#EF4444"}}
                    onClick={()=>{
                      if(!window.confirm("¿Rechazar esta solicitud de preparación?")) return;
                      setPrepRequests(prev=>prev.map(r=>r.id===req.id?{...r,status:"rejected"}:r));
                    }}>Rechazar</button>
                  <button style={{...btn(t,"primary"),padding:"4px 10px",fontSize:11}}
                    onClick={()=>{
                      setPreps(prev=>[...prev,{id:genId(),vehicleId:req.vehicleId,localId:req.localId,
                        assignedToId:null,assignedById:currentUser.id,dueDate:req.requestedDate,
                        notes:req.notes||"Aprobado",status:"pending",
                        createdAt:new Date().toLocaleDateString("es-CL")}]);
                      setPrepRequests(prev=>prev.map(r=>r.id===req.id?{...r,status:"approved"}:r));
                    }}>✅ Aprobar</button>
                </div>
              </div>
            );
          })}
        </PendingBlock>
      )}

      {/* My tasks */}
      <PendingBlock t={t} icon="📝" title={isSelf?"Mis Tareas":viewingUser.name+" — Tareas"}
        count={myTasks.filter(p=>!p.done).length} color={t.accent}>
        {isSelf && (
          <div style={{display:"flex",gap:8,marginBottom:12}}>
            <input style={{...inp(t),flex:1}} value={newTask}
              onChange={e=>setNewTask(e.target.value)}
              onKeyDown={e=>e.key==="Enter"&&addTask()}
              placeholder="Nueva tarea..."/>
            <button onClick={addTask} style={{...btn(t,"primary"),padding:"8px 16px"}}>＋</button>
          </div>
        )}
        {myTasks.length===0 ? empty("Sin tareas.") : (
          <div style={{display:"flex",flexDirection:"column",gap:7}}>
            {myTasks.map(p=>(
              <div key={p.id} style={{display:"flex",alignItems:"center",gap:8,
                padding:"8px 10px",background:t.card2,borderRadius:8,opacity:p.done?0.55:1}}>
                {isSelf && <input type="checkbox" checked={p.done}
                  onChange={()=>setPending(prev=>prev.map(x=>x.id===p.id?{...x,done:!x.done}:x))}/>}
                {editId===p.id ? (
                  <>
                    <input style={{...inp(t),flex:1,padding:"3px 8px"}} value={editTxt}
                      onChange={e=>setEditTxt(e.target.value)} autoFocus
                      onKeyDown={e=>e.key==="Enter"&&(setPending(prev=>prev.map(x=>x.id===p.id?{...x,text:editTxt}:x)),setEditId(null))}/>
                    <button onClick={()=>{setPending(prev=>prev.map(x=>x.id===p.id?{...x,text:editTxt}:x));setEditId(null);}}
                      style={{...btn(t,"primary"),padding:"3px 8px",fontSize:11}}>✓</button>
                  </>
                ) : (
                  <>
                    <span style={{flex:1,color:t.text,fontSize:13,
                      textDecoration:p.done?"line-through":"none"}}>{p.text}</span>
                    <span style={{fontSize:11,color:t.muted}}>{p.createdAt}</span>
                    {isSelf && <>
                      <button onClick={()=>{setEditId(p.id);setEditTxt(p.text);}}
                        style={{...btn(t),padding:"2px 7px",fontSize:10}}>✏️</button>
                      <button onClick={()=>setPending(prev=>prev.filter(x=>x.id!==p.id))}
                        style={{...btn(t),padding:"2px 7px",fontSize:10,color:t.danger}}>🗑️</button>
                    </>}
                  </>
                )}
              </div>
            ))}
          </div>
        )}
      </PendingBlock>

      {/* My preps */}
      {myPreps.length>0 && (
        <PendingBlock t={t} icon="🔧" title="Preparaciones asignadas" count={myPreps.length} color="#22C55E">
          {myPreps.map(p=>{
            const v=vehicles.find(x=>x.id===p.vehicleId);
            const today=new Date();today.setHours(0,0,0,0);
            const due=p.dueDate?new Date(p.dueDate):null;
            const diff=due?Math.floor((due-today)/86400000):null;
            const urg=diff===null?"sin fecha":diff<0?"🔴 vencida hace "+(-diff)+"d":diff===0?"🟠 hoy":"🟡 "+diff+"d";
            return (
              <div key={p.id} style={{padding:"9px 12px",background:t.card2,borderRadius:8,
                marginBottom:7,fontSize:13}}>
                <div style={{fontWeight:600,color:t.text}}>
                  {v?`${v.brand} ${v.model} (${v.internalNum})`:"Vehículo eliminado"}
                </div>
                <div style={{color:t.muted,fontSize:12,marginTop:2}}>{urg} · {p.notes||"Sin notas"}</div>
              </div>
            );
          })}
        </PendingBlock>
      )}

      {/* My transfer/reserve requests */}
      {(myTransferRequests.length>0||myReserveRequests.length>0||myPrepRequests.length>0) && (
        <PendingBlock t={t} icon="📋" title="Mis solicitudes" count={myTransferRequests.filter(t2=>t2.status==="pending").length+myReserveRequests.filter(r=>r.status==="pending").length} color="#6B7280">
          {[...myTransferRequests,...myReserveRequests,...myPrepRequests].map(req=>{
            const isTransfer = !!req.toLocal;
            const isPrep = !!req.requestedDate && !req.toLocal && !req.fromLocal;
            const sc=req.status==="pending"?"#DC2626":req.status==="approved"||req.status==="confirmed"?"#22C55E":"#EF4444";
            const sl=req.status==="pending"?"⏳ Pendiente":req.status==="approved"||req.status==="confirmed"?"✅ Aprobado":"❌ Rechazado";
            const v=vehicles.find(x=>x.id===req.vehicleId);
            return (
              <div key={req.id} style={{padding:"8px 12px",background:t.card2,borderRadius:8,
                marginBottom:7,display:"flex",justifyContent:"space-between",alignItems:"center",
                flexWrap:"wrap",gap:8}}>
                <div style={{fontSize:13}}>
                  <span style={{marginRight:8}}>{isTransfer?"🔄":isPrep?"🔧":"📌"}</span>
                  {isTransfer&&`Traslado de ${v?v.brand+" "+v.model:"vehículo"} → ${req.toLocal}`}
                  {!isTransfer&&!isPrep&&`Reserva de ${v?v.brand+" "+v.model:"vehículo"} en ${req.fromLocal}`}
                  {isPrep&&`Prep. de ${v?v.brand+" "+v.model:"vehículo"} para ${req.requestedDate}`}
                </div>
                <span style={{fontSize:11,fontWeight:700,padding:"2px 9px",borderRadius:20,
                  background:sc+"22",color:sc}}>{sl}</span>
              </div>
            );
          })}
        </PendingBlock>
      )}

      {/* Upcoming events */}
      {upcomingEvts.length>0 && (
        <PendingBlock t={t} icon="📅" title="Próximos eventos (7 días)" count={upcomingEvts.length} color="#3B82F6">
          {upcomingEvts.sort((a,b)=>a.date.localeCompare(b.date)).map(e=>(
            <div key={e.id} style={{padding:"7px 12px",background:t.card2,borderRadius:8,
              marginBottom:6,display:"flex",gap:12,fontSize:13}}>
              <span style={{color:t.muted,fontSize:12,whiteSpace:"nowrap"}}>{e.date} {e.time}</span>
              <span style={{color:t.text,flex:1}}>{e.title}</span>
            </div>
          ))}
        </PendingBlock>
      )}

      {/* Stock minimum config (managers only) */}
      {isSelf && isManager && (
        <PendingBlock t={t} icon="📦" title="Stock mínimo por local"
          right={<button onClick={()=>setShowStockCfg(p=>!p)} style={{...btn(t),padding:"3px 10px",fontSize:11}}>
            {showStockCfg?"Cerrar":"Configurar"}</button>}>
          {showStockCfg ? (
            <div style={{display:"grid",gap:8}}>
              {(isAdmin2?["Mall Plaza Sur","Mall Plaza Los Dominicos","DyP La Reina","Central"]:[local]).map(l=>{
                const curr=vehicles.filter(v=>v.localId===l).length;
                const min=stockMinimums[l]||0;
                return (
                  <div key={l} style={{display:"flex",alignItems:"center",gap:10,
                    padding:"8px 12px",background:t.card2,borderRadius:8}}>
                    <span style={{flex:1,fontSize:13,color:t.text}}>{LOCAL_META[l]?.icon} {l.split(" ").slice(-2).join(" ")}</span>
                    <span style={{fontSize:12,color:curr<min&&min>0?"#EF4444":t.muted}}>
                      {curr} vehículos
                    </span>
                    <div style={{display:"flex",alignItems:"center",gap:6}}>
                      <span style={{fontSize:11,color:t.muted}}>Mínimo:</span>
                      <input type="number" min="0" max="50" style={{...inp(t),width:60,padding:"4px 8px",fontSize:12}}
                        value={min} onChange={e=>setStockMinimums(prev=>({...prev,[l]:parseInt(e.target.value)||0}))}/>
                    </div>
                  </div>
                );
              })}
            </div>
          ) : (
            <div style={{display:"flex",gap:10,flexWrap:"wrap"}}>
              {(isAdmin2?["Mall Plaza Sur","Mall Plaza Los Dominicos","DyP La Reina","Central"]:[local]).map(l=>{
                const curr=vehicles.filter(v=>v.localId===l).length;
                const min=stockMinimums[l]||0;
                const alert=min>0&&curr<min;
                return (
                  <div key={l} style={{background:t.card2,borderRadius:8,padding:"8px 14px",
                    border:`1px solid ${alert?"#EF4444":"transparent"}`}}>
                    <div style={{fontSize:11,color:t.muted}}>{LOCAL_META[l]?.icon} {l.split(" ").pop()}</div>
                    <div style={{fontSize:20,fontWeight:800,color:alert?"#EF4444":t.text}}>{curr}</div>
                    {min>0&&<div style={{fontSize:10,color:alert?"#EF4444":t.muted}}>mín: {min}</div>}
                  </div>
                );
              })}
            </div>
          )}
        </PendingBlock>
      )}
    </div>
  );
}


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
  const ACCENT_LOCAL    = "#DC2626";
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

function EventModal({ t, onSave, onClose, isPersonal=false, tabAccent="#DC2626" }) {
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

function ChatPanel({ t, open, onClose }) {
  if (!open) return null;
  return (
    <div style={{ position:"fixed", right:0, top:0, bottom:0, width:400, zIndex:80,
      display:"flex", flexDirection:"column", background:t.card,
      borderLeft:`1px solid ${t.border}`, boxShadow:"-8px 0 40px rgba(0,0,0,0.28)" }}>
      <div style={{ padding:"14px 18px", borderBottom:`1px solid ${t.border}`,
        background:t.card2, display:"flex", alignItems:"center", gap:12 }}>
        <div style={{ width:40, height:40, borderRadius:"50%",
          background:"linear-gradient(135deg,#DC2626,#B91C1C)",
          display:"flex", alignItems:"center", justifyContent:"center", fontSize:19 }}>🤖</div>
        <div style={{ flex:1 }}>
          <div style={{ fontWeight:800, color:t.text, fontSize:15 }}>AutoStock IA</div>
          <div style={{ fontSize:11, color:t.muted }}>Próximamente</div>
        </div>
        <button onClick={onClose} style={{ ...btn(t), padding:"5px 10px", fontSize:12 }}>✕</button>
      </div>
      <div style={{ flex:1, display:"flex", flexDirection:"column", alignItems:"center",
        justifyContent:"center", gap:16, padding:32, textAlign:"center" }}>
        <div style={{ fontSize:56 }}>🚧</div>
        <h3 style={{ color:t.text, margin:0, fontSize:20, fontWeight:800 }}>En Desarrollo</h3>
        <p style={{ color:t.muted, margin:0, lineHeight:1.6, fontSize:14 }}>
          El asistente de IA estará disponible próximamente con acceso completo
          al inventario, historial y preparaciones.
        </p>
        <div style={{ background:t.card2, border:`1px solid ${t.border}`,
          borderRadius:12, padding:"14px 18px", fontSize:13, color:t.muted, maxWidth:280 }}>
          💡 Mientras tanto usa el motor de búsqueda del inventario y los filtros disponibles.
        </div>
      </div>
    </div>
  );
}


/* ── Request Preparation Modal (for vendors) ─────────────────────────────── */
function RequestPrepModal({ t, vehicle, currentUser, prepConfig, prepRequests, onSave, onClose }) {
  const [notes, setNotes] = useState("");
  const [requestedDate, setRequestedDate] = useState(todayStr());

  const todayCount = prepRequests.filter(r =>
    r.status==="pending" && r.localId===vehicle.localId
  ).length;

  const cuposFull = prepConfig.mode==="cupos" && todayCount >= prepConfig.cuposDiarios;

  const handleSend = () => {
    onSave({
      id: genId(),
      vehicleId: vehicle.id,
      localId: vehicle.localId,
      requestedById: currentUser.id,
      requestedBy: currentUser.name,
      notes,
      requestedDate,
      status: "pending",
      createdAt: new Date().toLocaleString("es-CL"),
    });
  };

  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:440 }}>
        <h3 style={{ margin:"0 0 4px", color:t.text, fontSize:16 }}>📋 Solicitar Preparación</h3>
        <p style={{ fontSize:12, color:t.muted, marginBottom:16 }}>
          {vehicle.brand} {vehicle.model} · {vehicle.internalNum}
        </p>

        {cuposFull && (
          <div style={{ background:t.danger+"15", border:`1px solid ${t.danger}44`,
            borderRadius:10, padding:"10px 14px", marginBottom:14, fontSize:13, color:t.danger }}>
            ⚠️ Los cupos del día están completos. Tu solicitud quedará en lista de espera
            y el encargado decidirá cuándo procesarla.
          </div>
        )}

        {prepConfig.mode==="solicitud" && (
          <div style={{ background:"#DC262615", border:`1px solid #DC262644`,
            borderRadius:10, padding:"10px 14px", marginBottom:14, fontSize:12, color:t.muted }}>
            📋 Modo Solicitud activo — el encargado revisará y aprobará tu pedido.
          </div>
        )}

        <div style={{ marginBottom:12 }}>
          <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
            FECHA DESEADA
          </label>
          <input type="date" style={inp(t)} value={requestedDate}
            onChange={e => setRequestedDate(e.target.value)} />
        </div>
        <div style={{ marginBottom:16 }}>
          <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
            NOTAS PARA EL ENCARGADO (opcional)
          </label>
          <textarea style={{ ...inp(t), height:80, resize:"vertical" }}
            value={notes} onChange={e => setNotes(e.target.value)}
            placeholder="Describe qué necesita el vehículo, urgencia, etc..." />
        </div>
        <div style={{ display:"flex", gap:8, justifyContent:"flex-end" }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={handleSend} style={btn(t,"primary")}>
            Enviar Solicitud
          </button>
        </div>
      </div>
    </div>
  );
}

/* ── Prep Config Panel (for encargado) ───────────────────────────────────── */
function PrepConfigPanel({ t, prepConfig, setPrepConfig, onClose }) {
  const [cfg, setCfg] = useState({ ...prepConfig });
  const set = (k,v) => setCfg(p => ({...p, [k]:v}));

  return (
    <div style={modalOverlay}>
      <div style={{ ...modalBox(t), maxWidth:460 }}>
        <h3 style={{ margin:"0 0 4px", color:t.text, fontSize:16 }}>⚙️ Configuración de Preparaciones</h3>
        <p style={{ fontSize:12, color:t.muted, marginBottom:20 }}>
          Define cómo se gestionan las solicitudes de preparación en este local.
        </p>

        {/* Mode selector */}
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:20 }}>
          {[
            { id:"solicitud", icon:"📋", label:"Modo Solicitud", desc:"Sin límites. Todas las solicitudes pasan por tu aprobación." },
            { id:"cupos",     icon:"🎯", label:"Modo Cupos",     desc:"Define un límite diario. Al llenarse, entran en lista de espera." },
          ].map(m => (
            <button key={m.id} onClick={() => set("mode",m.id)} style={{
              ...btn(t, cfg.mode===m.id ? "primary" : "default"),
              flexDirection:"column", alignItems:"flex-start", padding:"14px",
              height:"auto", gap:6, textAlign:"left",
              borderWidth: cfg.mode===m.id ? 2 : 1,
            }}>
              <span style={{ fontSize:24 }}>{m.icon}</span>
              <span style={{ fontWeight:700, fontSize:13 }}>{m.label}</span>
              <span style={{ fontSize:11, color:cfg.mode===m.id?"rgba(255,255,255,0.8)":t.muted, fontWeight:400, lineHeight:1.4 }}>
                {m.desc}
              </span>
            </button>
          ))}
        </div>

        {/* Cupos settings */}
        {cfg.mode==="cupos" && (
          <div style={{ background:t.card2, border:`1px solid ${t.border}`,
            borderRadius:10, padding:"14px 16px", marginBottom:20 }}>
            <p style={{ margin:"0 0 12px", fontWeight:700, color:t.text, fontSize:13 }}>Límites de cupos</p>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
                  CUPOS POR DÍA
                </label>
                <input type="number" min="1" max="20" style={inp(t)}
                  value={cfg.cuposDiarios} onChange={e => set("cuposDiarios", parseInt(e.target.value)||1)} />
              </div>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:t.muted, marginBottom:4 }}>
                  CUPOS POR SEMANA
                </label>
                <input type="number" min="1" max="100" style={inp(t)}
                  value={cfg.cuposSemanales} onChange={e => set("cuposSemanales", parseInt(e.target.value)||1)} />
              </div>
            </div>
          </div>
        )}

        <div style={{ display:"flex", gap:8, justifyContent:"flex-end" }}>
          <button onClick={onClose} style={btn(t)}>Cancelar</button>
          <button onClick={() => { setPrepConfig(cfg); onClose(); }} style={btn(t,"primary")}>
            Guardar Configuración
          </button>
        </div>
      </div>
    </div>
  );
}


const getUrgency = (dueDate) => {
  if (!dueDate) return { level:"none",     icon:"⚪", label:"Sin fecha",     color:"#6B7280", order:4 };
  const today = new Date(); today.setHours(0,0,0,0);
  const due   = new Date(dueDate);
  const diff  = Math.floor((due - today) / 86400000);
  if (diff < 0)  return { level:"critical", icon:"🔴", label:"Vencida",       color:"#EF4444", order:0 };
  if (diff === 0)return { level:"high",     icon:"🟠", label:"Vence hoy",     color:"#F97316", order:1 };
  if (diff <= 2) return { level:"medium",   icon:"🟡", label:`${diff}d`,      color:"#DC2626", order:2 };
  return          { level:"low",      icon:"🟢", label:`${diff}d`,      color:"#22C55E", order:3 };
};


function PreparationsView({ t, preps, setPreps, vehicles, events, setEvents, local, currentUser, users, can, prepConfig, setPrepConfig, prepRequests, setPrepRequests, addHistory, addNotification }) {
  const [filter,      setFilter]      = useState("active");
  const [prepTab,     setPrepTab]     = useState("active"); // active | requests
  const [showPrepCfg, setShowPrepCfg] = useState(false);
  const [assignVehicle, setAssignVehicle] = useState(null);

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
    const prep = preps.find(p => p.id === id);
    const vehicle = prep ? vehicles.find(v => v.id === prep.vehicleId) : null;

    setPreps(prev => prev.map(p => p.id===id ? {...p, status:"completed", completedAt:todayStr()} : p));
    setEvents(prev => prev.map(e => e.prepId===id ? {...e, status:"completed"} : e));

    // Log history
    if (prep && vehicle && addHistory) {
      addHistory(prep.vehicleId, "prep_completed",
        `Preparación completada: ${vehicle.brand} ${vehicle.model}`,
        currentUser.id, currentUser.name);
    }

    // Notify: the person who requested it (from prepRequests) or who initiated it
    if (addNotification && prep && vehicle) {
      const relatedRequest = (prepRequests||[]).find(r =>
        r.vehicleId === prep.vehicleId && r.status === "approved"
      );
      const notifyUserId = relatedRequest?.requestedById || prep.assignedById;
      if (notifyUserId && notifyUserId !== currentUser.id) {
        addNotification(
          notifyUserId,
          "prep_completed",
          `✅ Vehículo listo: ${vehicle.brand} ${vehicle.model} (${vehicle.internalNum||vehicle.vin}) — preparación completada por ${currentUser.name}`,
          vehicle.id
        );
      }
      // Also notify the assigned person if different
      if (prep.assignedToId && prep.assignedToId !== currentUser.id &&
          prep.assignedToId !== notifyUserId) {
        addNotification(
          prep.assignedToId,
          "prep_completed",
          `✅ Preparación marcada como completada: ${vehicle.brand} ${vehicle.model}`,
          vehicle.id
        );
      }
    }
  };
  const cancelPrep = (id) => {
    setPreps(prev => prev.map(p => p.id===id ? {...p, status:"cancelled", cancelledAt:todayStr()} : p));
    setEvents(prev => prev.filter(e => e.prepId!==id));
  };
  const deletePrep = (id) => {
    setPreps(prev => prev.filter(p => p.id!==id));
    setEvents(prev => prev.filter(e => e.prepId!==id));
  };

  const localRequests = (prepRequests||[]).filter(r => r.localId===local);
  const pendingRequests = localRequests.filter(r=>r.status==="pending");

  return (
    <div>
      {showPrepCfg && (
        <PrepConfigPanel t={t} prepConfig={prepConfig} setPrepConfig={setPrepConfig}
          onClose={() => setShowPrepCfg(false)} />
      )}

      {/* ── Tabs ── */}
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center",
        marginBottom:16, flexWrap:"wrap", gap:10 }}>
        <div style={{ display:"flex", gap:6 }}>
          {[
            ["active", "🔧 Preparaciones"],
            ["requests", `📋 Solicitudes ${pendingRequests.length>0?"("+pendingRequests.length+")":""}`],
          ].map(([id,label]) => (
            <button key={id} onClick={() => setPrepTab(id)}
              style={{ ...btn(t, prepTab===id?"primary":"default"), fontSize:13 }}>
              {label}
            </button>
          ))}
        </div>
        <div style={{ display:"flex", gap:6, alignItems:"center" }}>
          <span style={{ fontSize:11, fontWeight:700, padding:"3px 10px", borderRadius:20,
            background:prepConfig?.mode==="cupos"?"#3B82F622":"#DC262622",
            color:prepConfig?.mode==="cupos"?"#3B82F6":"#DC2626" }}>
            {prepConfig?.mode==="cupos"?`🎯 Cupos (${prepConfig.cuposDiarios}/día)`:"📋 Modo Solicitud"}
          </span>
          {can("manage_prep_config") && (
            <button onClick={() => setShowPrepCfg(true)} style={{ ...btn(t), padding:"6px 10px" }} title="Configurar">⚙️</button>
          )}
        </div>
      </div>

      {/* ── REQUESTS TAB ── */}
      {prepTab==="requests" && (
        <div>
          {localRequests.length===0 ? (
            <div style={{ textAlign:"center", padding:"48px 20px", color:t.muted }}>
              <div style={{ fontSize:40, marginBottom:10 }}>📋</div>
              <p>No hay solicitudes de preparación en este local.</p>
            </div>
          ) : (
            <div style={{ display:"grid", gap:10 }}>
              {localRequests.sort((a,b)=>a.status==="pending"?-1:1).map(req => {
                const v=vehicles.find(x=>x.id===req.vehicleId);
                const sc=req.status==="pending"?"#DC2626":req.status==="approved"?"#22C55E":"#EF4444";
                const sl=req.status==="pending"?"⏳ Pendiente":req.status==="approved"?"✅ Aprobada":"❌ Rechazada";
                return (
                  <div key={req.id} style={{ background:"var(--card,#1e1e2e)", border:`1px solid`,
                    borderColor:"var(--border,#333)", borderLeft:`3px solid ${sc}`,
                    borderRadius:12, padding:"14px 16px",
                    backgroundColor:req.status==="pending"?sc+"08":"transparent" }}>
                    <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start",
                      flexWrap:"wrap", gap:8 }}>
                      <div style={{ flex:1 }}>
                        <div style={{ fontWeight:700, color:"var(--text)", fontSize:14 }}>
                          {v?`${v.brand} ${v.model} (${v.internalNum})`:"Vehículo no encontrado"}
                        </div>
                        <div style={{ fontSize:12, color:"var(--muted)", marginTop:2 }}>
                          Solicitado por <strong>{req.requestedBy}</strong> · {req.createdAt}
                        </div>
                        {req.requestedDate && (
                          <div style={{ fontSize:12, color:"var(--muted)" }}>
                            📅 Fecha deseada: {req.requestedDate}
                          </div>
                        )}
                        {req.notes && (
                          <div style={{ fontSize:12, marginTop:6, padding:"6px 10px",
                            background:"var(--card2)", borderRadius:8 }}>
                            💬 {req.notes}
                          </div>
                        )}
                      </div>
                      <div style={{ display:"flex", flexDirection:"column", alignItems:"flex-end", gap:6 }}>
                        <span style={{ fontSize:11, fontWeight:700, padding:"3px 10px",
                          borderRadius:20, background:sc+"22", color:sc }}>{sl}</span>
                        {req.status==="pending" && can("manage_preparations") && (
                          <div style={{ display:"flex", gap:6 }}>
                            <button style={{ ...btn(t), padding:"5px 12px", fontSize:12, color:"#EF4444" }}
                              onClick={() => setPrepRequests(prev=>prev.map(r=>r.id===req.id?{...r,status:"rejected"}:r))}>
                              Rechazar
                            </button>
                            <button style={{ ...btn(t,"primary"), padding:"5px 12px", fontSize:12 }}
                              onClick={() => {
                                const np={id:genId(),vehicleId:req.vehicleId,localId:req.localId,
                                  assignedToId:null,assignedById:currentUser.id,
                                  dueDate:req.requestedDate,notes:req.notes||"Aprobado desde solicitud",
                                  status:"pending",createdAt:new Date().toLocaleDateString("es-CL")};
                                setPreps(prev=>[...prev,np]);
                                setPrepRequests(prev=>prev.map(r=>r.id===req.id?{...r,status:"approved"}:r));
                                if(addHistory) addHistory(req.vehicleId,"prep_assigned","Solicitud aprobada",currentUser.id,currentUser.name);
                              }}>✅ Aprobar</button>
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {prepTab==="active" && <>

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
            background: filter===id ? "#DC2626" : "transparent",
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
      </>}

      {/* ── Assign modal ── */}
      {assignVehicle && (
        <AssignPreparationModal t={t} vehicle={vehicles.find(v=>v.id===assignVehicle)||vehicles[0]}
          currentUser={currentUser} users={users}
          existingPrep={null}
          onSave={(prep) => {
            setPreps(prev => [...prev, prep]);
            setEvents(prev => [...prev, {
              id:genId(), title:"🔧 "+prep.vehicleName, date:prep.dueDate, time:"09:00",
              type:"Preparación", localId:local, userId:currentUser.id,
              status:"pending", isPersonal:false, prepId:prep.id
            }]);
            if(addHistory) addHistory(prep.vehicleId,"prep_assigned","Preparación asignada para "+prep.dueDate,currentUser.id,currentUser.name);
            setAssignVehicle(null);
          }}
          onClose={() => setAssignVehicle(null)}
          cancelPrep={cancelPrep}
        />
      )}
    </div>
  );
}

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
  prep_assigned:    { icon:"🔧", label:"Preparación asig.", color:"#DC2626" },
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
/* ── Access Log View ─────────────────────────────────────────────────────── */
function AccessLogView({ t, accessLog, users, local, isAdmin }) {
  const [selectedUser, setSelectedUser] = useState(null);

  const logs = accessLog
    .filter(l => isAdmin ? true : l.localId===local)
    .sort((a,b) => b.id.localeCompare(a.id));

  const byDate = {};
  logs.forEach(l => {
    if (!byDate[l.date]) byDate[l.date] = [];
    byDate[l.date].push(l);
  });

  const actionLabel = a => {
    if (a==="login")  return { icon:"🟢", label:"Inicio de sesión" };
    if (a==="logout") return { icon:"🔴", label:"Cierre de sesión" };
    if (a.startsWith("view:")) return { icon:"👁️", label:"Vista: "+a.split(":")[1] };
    return { icon:"📌", label:a };
  };

  const userLogs = selectedUser ? logs.filter(l=>l.userId===selectedUser) : null;

  return (
    <div>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
        <h3 style={{ margin:0, color:t.text, fontSize:17, fontWeight:800 }}>📋 Log de Acceso</h3>
        {selectedUser && (
          <button onClick={()=>setSelectedUser(null)} style={{...btn(t), padding:"5px 12px", fontSize:12}}>
            ← Ver todo
          </button>
        )}
      </div>

      {/* User pills */}
      <div style={{ display:"flex", gap:6, flexWrap:"wrap", marginBottom:16 }}>
        {[...new Set(logs.map(l=>l.userId))].map(uid => {
          const u = (users||[]).find(x=>x.id===uid);
          return (
            <button key={uid} onClick={()=>setSelectedUser(selectedUser===uid?null:uid)}
              style={{ ...btn(t, selectedUser===uid?"primary":"default"), fontSize:12, padding:"4px 12px" }}>
              👤 {u?.name||uid}
            </button>
          );
        })}
      </div>

      {/* Timeline */}
      {selectedUser ? (
        <div>
          <h4 style={{ margin:"0 0 12px", color:t.text }}>
            Historial de {users.find(u=>u.id===selectedUser)?.name}
          </h4>
          {userLogs.length===0 ? (
            <p style={{ color:t.muted }}>Sin actividad registrada.</p>
          ) : userLogs.map(l => {
            const al = actionLabel(l.action);
            return (
              <div key={l.id} style={{ display:"flex", gap:10, marginBottom:10 }}>
                <span style={{ fontSize:16, flexShrink:0 }}>{al.icon}</span>
                <div style={{ flex:1, padding:"8px 12px", background:t.card2,
                  borderRadius:8, fontSize:13 }}>
                  <div style={{ color:t.text, fontWeight:600 }}>{al.label}</div>
                  <div style={{ color:t.muted, fontSize:11 }}>{l.localId} · {l.timestamp}</div>
                </div>
              </div>
            );
          })}
        </div>
      ) : (
        Object.entries(byDate).length === 0 ? (
          <div style={{ textAlign:"center", padding:"40px 20px", color:t.muted }}>
            <div style={{ fontSize:40, marginBottom:10 }}>📋</div>
            <p>Sin eventos registrados aún.</p>
            <p style={{ fontSize:12 }}>Los accesos se registran automáticamente al iniciar sesión.</p>
          </div>
        ) : Object.entries(byDate).map(([date, dayLogs]) => (
          <div key={date} style={{ marginBottom:20 }}>
            <div style={{ fontSize:12, fontWeight:700, color:t.muted,
              marginBottom:8, padding:"4px 0", borderBottom:`1px solid ${t.border}` }}>
              📅 {date} — {dayLogs.length} evento{dayLogs.length!==1?"s":""}
            </div>
            {dayLogs.map(l => {
              const al = actionLabel(l.action);
              const u  = (users||[]).find(x=>x.id===l.userId);
              return (
                <div key={l.id} style={{ display:"flex", gap:10, marginBottom:8 }}>
                  <span style={{ fontSize:16, flexShrink:0 }}>{al.icon}</span>
                  <div style={{ flex:1, padding:"8px 12px", background:t.card2,
                    borderRadius:8, fontSize:13, display:"flex",
                    justifyContent:"space-between", alignItems:"center", flexWrap:"wrap", gap:6 }}>
                    <div>
                      <span style={{ fontWeight:600, color:t.text }}>{u?.name||l.userId}</span>
                      <span style={{ color:t.muted, marginLeft:8 }}>{al.label}</span>
                    </div>
                    <div style={{ display:"flex", gap:8, alignItems:"center" }}>
                      <span style={{ fontSize:11, color:t.muted }}>{l.timestamp.split(",")[1]||l.timestamp}</span>
                      <button onClick={()=>setSelectedUser(l.userId)}
                        style={{ ...btn(t), padding:"2px 8px", fontSize:10 }}>Ver historial</button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        ))
      )}
    </div>
  );
}


function AdminView({ t, users, setUsers, roles, setRoles, currentUser, locations, setLocations, local, accessLog }) {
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
        {[["users","👥 Usuarios"],["roles","🔐 Roles y Permisos"],["locations","📍 Ubicaciones"],["access","📋 Log de Acceso"]].map(([id,label])=>(
          <button key={id} onClick={()=>setTab(id)} style={{
            padding:"8px 22px", borderRadius:8, border:"none", cursor:"pointer",
            fontWeight:700, fontSize:14,
            background: tab===id ? "#DC2626" : "transparent",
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
                        {u.id===currentUser.id && <span style={{ fontSize:11, color:"#DC2626", marginLeft:6 }}>(tú)</span>}
                      </td>
                      <td style={{ padding:"11px 14px", color:t.text, fontFamily:"monospace" }}>{u.username}</td>
                      <td style={{ padding:"11px 14px", color:t.muted, fontFamily:"monospace", letterSpacing:2 }}>{"•".repeat(Math.min(u.password.length,8))}</td>
                      <td style={{ padding:"11px 14px" }}>
                        <span style={{ background:"#DC262622", color:"#DC2626", borderRadius:6,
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

      {/* ── ACCESS LOG TAB ── */}
      {tab==="access" && (
        <AccessLogView t={t} accessLog={accessLog||[]} users={users} local={local}
          isAdmin={roles.find(r=>r.id===currentUser.roleId)?.permissions?.includes("all")} />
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
                    {role.id==="r0" && <span style={{ fontSize:11, background:"#DC262622", color:"#DC2626",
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
                    <span style={{ background:"#DC262622", color:"#DC2626", borderRadius:6,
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
                background: perms.includes(p.id) ? "#DC262614" : t.card2,
                border: `1px solid ${perms.includes(p.id) ? "#DC262666" : t.border}`,
              }}>
                <input type="checkbox" checked={perms.includes(p.id)} onChange={() => toggle(p.id)}
                  style={{ accentColor:"#DC2626", width:16, height:16 }} />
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
