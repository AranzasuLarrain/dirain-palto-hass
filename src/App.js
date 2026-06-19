/**
 * ============================================================================
 * DI-RAIN · Palto Hass — Aplicación de soporte a la decisión de riego
 * ============================================================================
 * Tesis: Riego Deficitario Controlado en Palto (Persea americana cv. Hass)
 * Sector: Casablanca-Melipilla, Región de Valparaíso, Chile
 * Autores: Araya & Larraín, PUCV 2026
 *
 * Esta versión usa localStorage (en vez de window.storage) para poder
 * correr en cualquier proyecto React estándar, incluyendo VS Code local.
 * ============================================================================
 */

import { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import {
  Line, Bar,
  XAxis, YAxis, CartesianGrid, Tooltip,
  ReferenceLine, ResponsiveContainer, ComposedChart, LineChart
} from "recharts";

const BASE_CAL = {
  lat: -33.0663, lon: -71.4285,
  p20: 32.46, p80: 38.79, smMin: 25.0, smMax: 43.0,
  doseDI: 2.5, etMean: 2.614, etStd: 2.069,
  alpha: 0.3, maxCredit: 10.0,
  nDays: 29, fecha: "2026-05-25", lugar: "Casablanca-Melipilla, Valparaíso",
};

const STORE_KEY = "dirain-state-v2";

// Historial vacío: la bitácora se construye exclusivamente a partir de
// los cálculos que el usuario realice (subiendo Excel y/o presionando
// "Calcular decisión de riego"). No hay datos de ejemplo precargados.
const SEED_HISTORY = [];

function calcET0(tAvg, tMax, tMin, doy, lat) {
  const lr = (lat * Math.PI) / 180;
  const dr = 1 + 0.033 * Math.cos((2 * Math.PI * doy) / 365);
  const decl = 0.409 * Math.sin((2 * Math.PI * doy) / 365 - 1.39);
  const ws = Math.acos(Math.max(-1, Math.min(1, -Math.tan(lr) * Math.tan(decl))));
  const Ra = ((24 * 60) / Math.PI) * 0.082 * dr *
    (ws * Math.sin(lr) * Math.sin(decl) + Math.cos(lr) * Math.cos(decl) * Math.sin(ws));
  return +Math.min(Math.max(0.0023 * Math.max(Ra, 0) * (tAvg + 17.8) * Math.sqrt(Math.max(tMax - tMin, 1)), 0.1), 10).toFixed(3);
}
function getDOY(s) { const d = new Date(s); return Math.ceil((d - new Date(d.getFullYear(), 0, 0)) / 86400000); }

function diRain(sm, et0, rain, credit, cal) {
  const z = Math.max(-2, Math.min(2, (et0 - cal.etMean) / (cal.etStd + 1e-9)));
  const thr = +(cal.p20 + cal.alpha * z * (cal.p80 - cal.p20)).toFixed(3);
  const creditWithRain = Math.min(credit + rain / (cal.doseDI + 1e-9), cal.maxCredit);
  const stressed = sm < thr;
  let action = "NO_REGAR", dose = 0, finalCr = +creditWithRain.toFixed(3);
  if (stressed) {
    if (creditWithRain >= 1) { finalCr = +(creditWithRain - 1).toFixed(3); action = "OMITIR"; }
    else { action = "REGAR"; dose = cal.doseDI; }
  }
  return { action, dose, thr, z: +z.toFixed(3), finalCr, creditWithRain: +creditWithRain.toFixed(3), stressed };
}

async function fetchRainAPI(lat, lon, startDate, endDate) {
  const today = new Date();
  const diffDays = Math.floor((today - new Date(startDate)) / 86400000);
  const base = diffDays > 7
    ? "https://archive-api.open-meteo.com/v1/archive"
    : "https://api.open-meteo.com/v1/forecast";
  const url = `${base}?latitude=${lat}&longitude=${lon}&daily=precipitation_sum&timezone=America%2FSantiago&start_date=${startDate}&end_date=${endDate}`;
  const r = await fetch(url);
  const d = await r.json();
  if (!d.daily) throw new Error(d.reason || "Sin datos");
  const map = {};
  d.daily.time.forEach((t, i) => { map[t] = d.daily.precipitation_sum[i] ?? 0; });
  return map;
}

async function fetchAllRainSmart(lat, lon, startDate, endDate) {
  const today = new Date(); const cutStr = new Date(today.setDate(today.getDate() - 7)).toISOString().slice(0, 10);
  const map = {};
  if (startDate <= cutStr) {
    const archEnd = endDate < cutStr ? endDate : cutStr;
    Object.assign(map, await fetchRainAPI(lat, lon, startDate, archEnd));
  }
  const recStart = startDate > cutStr ? startDate : cutStr;
  if (recStart <= endDate) { Object.assign(map, await fetchRainAPI(lat, lon, recStart, endDate)); }
  return map;
}

function parseExcel(buf) {
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: null });
  if (!rows.length) throw new Error("Archivo vacío");
  const keys = Object.keys(rows[0]);
  const col = (...kws) => keys.find(k => kws.some(w => k.toLowerCase().includes(w.toLowerCase())));
  const TC = col("time","fecha","date"); const SC = col("moisture","humedad");
  const eC = col("temperature","temperatura"); const EC = col("ec μs","conductiv","ec ");
  const LC = col("latitude","lat"); const OC = col("longitude","lon");
  if (!TC || !SC) throw new Error("Faltan columnas Time / Moisture");
  const avg = a => a.length ? a.reduce((s, v) => s + v, 0) / a.length : NaN;
  const byDate = {};
  for (const r of rows) {
    const rd = r[TC]; const d = rd instanceof Date ? rd : new Date(rd);
    if (isNaN(d)) continue;
    const dk = d.toISOString().slice(0, 10);
    if (!byDate[dk]) byDate[dk] = { sm: [], temp: [], ec: [], lat: [], lon: [] };
    const sm = parseFloat(r[SC]); const temp = eC ? parseFloat(r[eC]) : NaN;
    const ec = EC ? parseFloat(r[EC]) : NaN;
    const lat = LC ? parseFloat(r[LC]) : NaN; const lon = OC ? parseFloat(r[OC]) : NaN;
    if (sm > 5 && sm < 70) byDate[dk].sm.push(sm);
    if (!isNaN(temp) && temp > 0 && temp < 50) byDate[dk].temp.push(temp);
    if (!isNaN(ec) && ec > 0) byDate[dk].ec.push(ec);
    if (!isNaN(lat) && lat < -20 && lat > -56) byDate[dk].lat.push(lat);
    if (!isNaN(lon) && lon < -65 && lon > -76) byDate[dk].lon.push(lon);
  }
  return Object.entries(byDate).filter(([, v]) => v.sm.length > 0)
    .map(([date, v]) => ({ date, sm: +avg(v.sm).toFixed(2), temp: v.temp.length ? +avg(v.temp).toFixed(2) : NaN, ec: v.ec.length ? +avg(v.ec).toFixed(1) : NaN, lat: v.lat[0] ?? NaN, lon: v.lon[0] ?? NaN }))
    .sort((a, b) => a.date.localeCompare(b.date));
}

function enrichCalibrate(parsed, baseCal, doseDI, alpha) {
  const lats = parsed.map(r => r.lat).filter(v => !isNaN(v));
  const lat = lats.length ? lats.reduce((a, b) => a + b) / lats.length : baseCal.lat;
  const lons = parsed.map(r => r.lon).filter(v => !isNaN(v));
  const withET = parsed.map(r => { const doy = getDOY(r.date); const t = isNaN(r.temp) ? 14 : r.temp; return { ...r, et0: calcET0(t, t + 5, t - 5, doy, lat), rain: 0 }; });
  if (withET.length < 5) return { daily: withET, cal: baseCal };
  const sms = withET.map(r => r.sm).sort((a, b) => a - b);
  const ets = withET.map(r => r.et0);
  const etM = ets.reduce((s, v) => s + v, 0) / ets.length;
  const etS = Math.sqrt(ets.reduce((s, v) => s + (v - etM) ** 2, 0) / ets.length);
  const cal = { ...baseCal, doseDI, alpha, p20: +sms[Math.floor(sms.length * 0.2)].toFixed(3), p80: +sms[Math.floor(sms.length * 0.8)].toFixed(3), smMin: +sms[0].toFixed(2), smMax: +sms[sms.length - 1].toFixed(2), etMean: +etM.toFixed(3), etStd: +etS.toFixed(3), lat, lon: lons.length ? lons.reduce((a, b) => a + b) / lons.length : baseCal.lon, nDays: sms.length, fecha: withET[withET.length - 1].date, lugar: baseCal.lugar };
  return { daily: withET, cal };
}

function Gauge({ sm, thr, p20, p80, smMin, smMax }) {
  const cx = 120, cy = 112, R = 86, pad = 2;
  const range = (smMax + pad) - (smMin - pad);
  const toA = v => -150 + ((Math.max(smMin - pad, Math.min(smMax + pad, v)) - (smMin - pad)) / range) * 300;
  const polar = a => { const r = (a - 90) * Math.PI / 180; return [cx + R * Math.cos(r), cy + R * Math.sin(r)]; };
  const arc = (a1, a2, color) => { const [x1, y1] = polar(a1), [x2, y2] = polar(a2); return <path d={`M${x1},${y1}A${R},${R},0,${(a2 - a1) > 180 ? 1 : 0},1,${x2},${y2}`} fill="none" stroke={color} strokeWidth="13" strokeLinecap="round" />; };
  const aP20 = toA(p20), aP80 = toA(p80), aN = toA(sm), aT = toA(thr);
  const [nx, ny] = polar(aN), [tx, ty] = polar(aT);
  const zone = sm < p20 ? "ESTRÉS" : sm > p80 ? "EXCESO" : "ÓPTIMO";
  const color = sm < p20 ? "#DC2626" : sm > p80 ? "#2563EB" : "#16A34A";
  return (
    <svg viewBox="0 0 240 148" style={{ width: "100%", maxWidth: 220 }}>
      {arc(-150, aP20, "#FCA5A5")}{arc(aP20, aP80, "#86EFAC")}{arc(aP80, 150, "#93C5FD")}
      <circle cx={tx} cy={ty} r="5" fill="#D97706" />
      <line x1={cx} y1={cy} x2={nx} y2={ny} stroke="#14532D" strokeWidth="3" strokeLinecap="round" />
      <circle cx={cx} cy={cy} r="6" fill="#14532D" />
      <text x={cx} y={cy + 20} textAnchor="middle" style={{ fontSize: 26, fontWeight: 800, fill: color, fontFamily: "Georgia,serif" }}>{sm.toFixed(1)}%</text>
      <text x={cx} y={cy + 36} textAnchor="middle" style={{ fontSize: 10, fill: color, fontWeight: 600 }}>{zone}</text>
      {[[aP20, p20], [aP80, p80]].map(([a, v], i) => { const [lx, ly] = polar(a); return <text key={i} x={lx} y={ly + 4} textAnchor="middle" style={{ fontSize: 8, fill: "#64748B" }}>{v}%</text>; })}
      <text x={cx} y={cy + 50} textAnchor="middle" style={{ fontSize: 9, fill: "#D97706" }}>▲ Umbral: {thr}%</text>
    </svg>
  );
}

const Tip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (<div style={{ background: "#fff", border: "1px solid #BBF7D0", borderRadius: 8, padding: "8px 12px", fontSize: 12 }}>
    <b style={{ color: "#14532D" }}>{label}</b>
    {payload.map((p, i) => p.value != null && <div key={i} style={{ color: p.color }}>{p.name}: <b>{typeof p.value === "number" ? p.value.toFixed(2) : p.value}</b></div>)}
  </div>);
};

export default function DIRainApp() {
  const [cal, setCal] = useState(BASE_CAL);
  const [daily, setDaily] = useState([]);
  const [history, setHistory] = useState(null);
  const [loaded, setLoaded] = useState(false);
  const [result, setResult] = useState(null);
  const [rain, setRain] = useState(0);
  const [rainTxt, setRainTxt] = useState("");
  const [tab, setTab] = useState("hoy");
  const [drag, setDrag] = useState(false);
  const [loading, setLoading] = useState(false);
  const [rainLoading, setRainLoading] = useState(false);
  const [err, setErr] = useState(""); const [ok, setOk] = useState("");
  const [manMode, setManMode] = useState(false);
  const [manSM, setManSM] = useState(32.1); const [manT, setManT] = useState(12.9);
  const [dose, setDose] = useState(2.5); const [alpha, setAlpha] = useState(0.3);
  const [rainMap, setRainMap] = useState({});
  const fileRef = useRef();

  const G = { bg: "#F0FBF4", dark: "#14532D", mid: "#166534", green: "#16A34A", light: "#4ADE80", pale: "#DCFCE7", mint: "#BBF7D0", amber: "#D97706", blue: "#2563EB", red: "#DC2626", gray: "#6B7280" };
  const S = {
    card: { background: "#fff", border: `1px solid ${G.mint}`, borderRadius: 14, padding: "1rem 1.2rem", marginBottom: "1rem" },
    cTitle: { fontSize: 13, fontWeight: 700, color: G.mid, borderBottom: `2px solid ${G.mint}`, paddingBottom: 5, marginBottom: 10 },
    row: { display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 8 },
    met: { background: "#fff", border: `1.5px solid ${G.mint}`, borderRadius: 10, padding: ".65rem .85rem", flex: 1, minWidth: 90 },
    lbl: { fontSize: 10, color: G.gray, fontWeight: 700, textTransform: "uppercase", letterSpacing: 1, display: "block", marginBottom: 3 },
    inp: { border: `1.5px solid ${G.mint}`, borderRadius: 8, padding: ".4rem .65rem", fontSize: 14, width: "100%", outline: "none", background: "#fff" },
    btn: (c = G.mid, l = false) => ({ background: l ? "#fff" : c, color: l ? c : "#fff", border: `1.5px solid ${c}`, borderRadius: 10, padding: ".5rem 1rem", fontWeight: 700, fontSize: 13, cursor: "pointer", whiteSpace: "nowrap" }),
    bigBtn: { width: "100%", padding: ".8rem", fontSize: 16, fontWeight: 800, background: G.mid, color: "#fff", border: "none", borderRadius: 14, cursor: "pointer", letterSpacing: 1, marginBottom: "1rem" },
    drop: { border: `2.5px dashed ${drag ? G.green : G.light}`, borderRadius: 14, padding: "1.8rem 1rem", textAlign: "center", cursor: "pointer", background: drag ? G.pale : "#fff", transition: "all .2s" },
    err: { background: "#FEF2F2", border: `1px solid ${G.red}`, borderRadius: 8, padding: ".5rem .8rem", fontSize: 12, color: G.red, marginTop: 6 },
    suc: { background: "#DCFCE7", border: `1px solid ${G.green}`, borderRadius: 8, padding: ".5rem .8rem", fontSize: 12, color: G.dark, marginTop: 6 },
    tip: { background: G.pale, borderRadius: 10, padding: ".7rem 1rem", fontSize: 12, color: G.mid, marginTop: 8 },
    info: { background: "#EFF6FF", borderLeft: `3px solid ${G.blue}`, padding: ".6rem .9rem", borderRadius: 6, fontSize: 12, color: G.blue, marginBottom: 8 },
    warn: { background: "#FFF8E1", borderLeft: `4px solid ${G.amber}`, padding: ".7rem 1rem", borderRadius: 8, fontSize: 12, color: "#78350F", marginBottom: 10 },
  };

  const last = daily.length ? daily[daily.length - 1] : null;
  const credit = history && history.length ? history[history.length - 1].creditAfter : 0;

  // ── Persistencia con localStorage ───────────────────────────────
  useEffect(() => {
    try {
      const raw = localStorage.getItem(STORE_KEY);
      if (raw) {
        const s = JSON.parse(raw);
        if (s.cal) setCal(s.cal);
        if (Array.isArray(s.daily)) setDaily(s.daily);
        if (Array.isArray(s.history)) setHistory(s.history);
        else setHistory(SEED_HISTORY);
        if (Array.isArray(s.dailyExtras)) setRainMap(Object.fromEntries(s.dailyExtras));
        if (typeof s.dose === "number") setDose(s.dose);
        if (typeof s.alpha === "number") setAlpha(s.alpha);
      } else {
        setHistory(SEED_HISTORY);
      }
    } catch (e) {
      setHistory(SEED_HISTORY);
    }
    setLoaded(true);
  }, []);

  useEffect(() => {
    if (!loaded || history === null) return;
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify({
        cal, daily, history, dose, alpha,
        dailyExtras: Object.entries(rainMap),
      }));
    } catch (e) { /* ignorar */ }
  }, [cal, daily, history, dose, alpha, rainMap, loaded]);

  const processFile = useCallback(async (file) => {
    setLoading(true); setErr(""); setOk(""); setResult(null);
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const parsed = parseExcel(buf);
      if (!parsed.length) throw new Error("Sin datos de humedad válidos");
      const merged = [...daily];
      for (const r of parsed) {
        const idx = merged.findIndex(m => m.date === r.date);
        if (idx >= 0) merged[idx] = { ...merged[idx], ...r };
        else merged.push(r);
      }
      merged.sort((a, b) => a.date.localeCompare(b.date));
      const { daily: d, cal: newCal } = enrichCalibrate(merged, cal, dose, alpha);
      setCal(newCal);
      setDaily(d);
      setOk(`✓ ${parsed.length} día(s) procesados · ${d.length} día(s) en total${d.length >= 10 ? " · calibración actualizada" : ""}. Ahora ve a "Calcular decisión" para registrar este día en la bitácora.`);
    } catch (e) { setErr(e.message); } finally { setLoading(false); }
  }, [cal, dose, alpha, daily]);

  const onDrop = useCallback(e => { e.preventDefault(); setDrag(false); const f = e.dataTransfer.files[0]; if (f) processFile(f); }, [processFile]);

  const fetchAllRain = async () => {
    if (!daily.length) { setRainTxt("⚠ Sube tu Excel primero"); return; }
    setRainLoading(true); setRainTxt("⏳ Descargando con ERA5 archive (histórico) + forecast (reciente)...");
    try {
      const dates = daily.map(r => r.date);
      const newMap = await fetchAllRainSmart(cal.lat, cal.lon, dates[0], dates[dates.length - 1]);
      setRainMap(rm => ({ ...rm, ...newMap }));
      const total = Object.values(newMap).reduce((s, v) => s + (v || 0), 0);
      const dias = Object.values(newMap).filter(v => v > 0).length;
      setRainTxt(`✓ ${dias} día(s) con lluvia · ${total.toFixed(1)} mm total (ERA5). Estos mm se usarán en el próximo cálculo de decisión.`);
      setDaily(dd => dd.map(r => ({ ...r, rain: newMap[r.date] ?? r.rain ?? 0 })));
    } catch (e) { setRainTxt(`⚠ ${e.message} — ingresa manualmente`); }
    setRainLoading(false);
  };

  const fetchTodayRain = async () => {
    setRainTxt("⏳ Consultando Open-Meteo...");
    try { const today = new Date().toISOString().slice(0, 10); const d = await fetchRainAPI(cal.lat, cal.lon, today, today); const mm = d[today] ?? 0; setRain(mm); setRainTxt(`✓ ${mm} mm hoy`); }
    catch { setRainTxt("⚠ Sin conexión — ingresa manualmente"); }
  };

  const calcDecision = () => {
    if (!loaded || history === null) { setErr("⏳ Espera a que terminen de cargar los datos guardados antes de calcular"); return; }
    const sm = manMode ? manSM : (last?.sm ?? manSM);
    const temp = manMode ? manT : (isNaN(last?.temp) ? 14 : last.temp);
    if (isNaN(sm)) { setErr("Sube tu Excel o usa modo manual"); return; }
    const dateKey = (manMode || !last) ? new Date().toISOString().slice(0, 10) : last.date;
    const doy = getDOY(dateKey);
    const et0 = calcET0(temp, temp + 5, temp - 5, doy, cal.lat);
    const startCredit = history.length ? history[history.length - 1].creditAfter : 0;
    const res = diRain(sm, et0, rain, startCredit, { ...cal, doseDI: dose, alpha });
    setResult({ ...res, sm, et0, rain });
    setErr("");
    if (rain > 0) setRainMap(rm => ({ ...rm, [dateKey]: rain }));
    const entry = {
      ts: dateKey,
      sm: +sm.toFixed(2), et0, rain, thr: res.thr,
      action: res.action, dose: res.dose,
      creditBefore: +startCredit.toFixed(2), creditAfter: res.finalCr,
    };
    setHistory(h => [...h, entry].slice(-300));
  };

  const exportCSV = () => {
    const headers = ["Fecha", "SM_%", "ET0_mm", "Lluvia_mm", "Umbral_%", "Decision", "Dosis_aplicada_mm", "Credito_antes", "Credito_despues"];
    const rows = (history || []).map(h => [
      h.ts, h.sm, h.et0, h.rain, h.thr, h.action, h.action === "REGAR" ? h.dose : 0, h.creditBefore, h.creditAfter
    ]);
    const csv = [headers.join(";"), ...rows.map(r => r.join(";"))].join("\n");
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = `dirain-bitacora-${new Date().toISOString().slice(0,10)}.csv`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const exportData = () => {
    const payload = { exportedAt: new Date().toISOString(), cal, daily, history, dose, alpha, rainMap };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = `dirain-backup-${new Date().toISOString().slice(0,10)}.json`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const chart = daily.slice(-40).map(r => ({ f: r.date.slice(5), sm: r.sm, et0: r.et0, rain: r.rain || 0, thr: r.thr }));
  const decCfg = {
    REGAR:    { bg: "linear-gradient(135deg,#052e16,#15803d)", bdr: "#22c55e", icon: "💧", title: "REGAR",        sub: `Aplicar ${dose} mm ahora`,               bb: "#DCFCE7", fc: G.dark },
    NO_REGAR: { bg: "linear-gradient(135deg,#1e3a8a,#2563eb)", bdr: "#60a5fa", icon: "✅", title: "NO REGAR",     sub: "Humedad en rango óptimo",                bb: "#DBEAFE", fc: G.blue },
    OMITIR:   { bg: "linear-gradient(135deg,#451a03,#b45309)", bdr: "#f59e0b", icon: "🌧️", title: "OMITIR RIEGO", sub: "La lluvia reciente cubre esta dosis",    bb: "#FEF3C7", fc: G.amber },
  };

  const histList = history || [];

  return (
    <div style={{ background: G.bg, minHeight: "100vh", padding: "1rem", fontFamily: "'Segoe UI',system-ui,sans-serif" }}>
      <div style={{ background: `linear-gradient(135deg,${G.dark} 0%,${G.mid} 55%,${G.green} 100%)`, borderRadius: 16, padding: "1.1rem 1.4rem", color: "#fff", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: "1rem" }}>
        <div><div style={{ fontSize: "1.35rem", fontWeight: 800, fontFamily: "Georgia,serif" }}>🌱 DI-Rain · Palto Hass</div><div style={{ fontSize: 11, opacity: .8, marginTop: 2 }}>Riego Deficitario auto-calibrado · {cal.lugar}</div></div>
        <div style={{ display: "flex", flexDirection: "column", gap: 4, alignItems: "flex-end" }}>
          <span style={{ background: "rgba(255,255,255,.2)", borderRadius: 20, padding: "2px 10px", fontSize: 11 }}>P₂₀={cal.p20}% · P₈₀={cal.p80}%</span>
          <span style={{ background: "rgba(255,255,255,.15)", borderRadius: 20, padding: "2px 10px", fontSize: 11 }}>{cal.nDays} días · {cal.fecha}</span>
        </div>
      </div>

      {!loaded && (<div style={{ ...S.card, textAlign: "center", color: G.gray }}>⏳ Cargando datos guardados...</div>)}

      {loaded && <>
      <div style={{ display: "flex", gap: 6, marginBottom: "1rem", flexWrap: "wrap" }}>
        {[["hoy", "💧 Decisión"], ["hist", "📊 Histórico"], ["cal", "⚙️ Calibración"]].map(([id, lbl]) => (
          <button key={id} style={{ padding: ".45rem 1rem", borderRadius: 20, cursor: "pointer", fontWeight: 700, fontSize: 13, border: `1.5px solid ${tab === id ? G.green : G.mint}`, background: tab === id ? G.green : "#fff", color: tab === id ? "#fff" : G.mid }} onClick={() => setTab(id)}>{lbl}</button>
        ))}
      </div>

      {tab === "hoy" && <>
        <div style={S.card}>
          <div style={S.cTitle}>📁 Datos del sensor</div>
          <div style={{ display: "flex", gap: 8, marginBottom: 10 }}>
            <button style={S.btn(G.mid, manMode)} onClick={() => setManMode(false)}>📤 Subir Excel</button>
            <button style={S.btn(G.amber, !manMode)} onClick={() => setManMode(true)}>✏️ Manual</button>
          </div>
          {!manMode ? (
            <div style={S.drop} onDragOver={e => { e.preventDefault(); setDrag(true); }} onDragLeave={() => setDrag(false)} onDrop={onDrop} onClick={() => fileRef.current?.click()}>
              <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={e => e.target.files[0] && processFile(e.target.files[0])} />
              {loading ? <div style={{ color: G.mid, fontWeight: 600 }}>⏳ Procesando...</div>
                : <><div style={{ fontSize: "2rem" }}>📊</div><div style={{ fontWeight: 600, color: G.mid, marginTop: 6 }}>Arrastra el Excel del sensor aquí</div><div style={{ fontSize: 11, color: G.gray, marginTop: 3 }}>Formato nativo app RS485 7-en-1</div></>}
            </div>
          ) : (
            <div style={S.row}>
              <div style={{ flex: 1 }}><label style={S.lbl}>Humedad SM (%)</label><input style={S.inp} type="number" step="0.1" min="5" max="70" value={manSM} onChange={e => setManSM(+e.target.value)} /></div>
              <div style={{ flex: 1 }}><label style={S.lbl}>Temperatura (°C)</label><input style={S.inp} type="number" step="0.1" min="0" max="50" value={manT} onChange={e => setManT(+e.target.value)} /></div>
            </div>
          )}
          {err && <div style={S.err}>⚠ {err}</div>}
          {ok && <div style={S.suc}>{ok}</div>}
        </div>

        <div style={S.card}>
          <div style={S.cTitle}>🌧️ Lluvia</div>
          <div style={{ display: "flex", gap: 8, marginBottom: 10, flexWrap: "wrap" }}>
            {daily.length > 0 && <button style={S.btn(G.blue)} onClick={fetchAllRain} disabled={rainLoading}>{rainLoading ? "⏳ Descargando..." : "🌧️ Descargar lluvia histórica (ERA5 + Forecast)"}</button>}
            <button style={S.btn(G.mid, true)} onClick={fetchTodayRain}>Solo lluvia de hoy</button>
          </div>
          {rainTxt && <div style={{ fontSize: 12, color: rainTxt.startsWith("✓") ? G.dark : G.amber, marginBottom: 8 }}>{rainTxt}</div>}
          <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
            <div><label style={S.lbl}>Lluvia del día a registrar (mm)</label><input style={{ ...S.inp, width: 110 }} type="number" step="0.1" min="0" max="200" value={rain} onChange={e => setRain(+e.target.value)} /></div>
            <div style={{ fontSize: 12, color: G.gray }}>Crédito acumulado actual: <b style={{ color: G.green }}>{credit.toFixed(2)}</b> dosis</div>
          </div>
          <div style={S.tip}>Este valor de lluvia se sumará al crédito SOLO cuando presiones "Calcular decisión de riego" abajo.</div>
        </div>

        <button style={{ ...S.bigBtn, opacity: loaded ? 1 : 0.5, cursor: loaded ? "pointer" : "not-allowed" }} onClick={calcDecision} disabled={!loaded}>🌿 CALCULAR DECISIÓN DE RIEGO</button>

        {!result && last && (
          <div style={{ ...S.card, background: G.pale }}>
            <div style={S.cTitle}>📡 Última lectura cargada — {last.date}</div>
            <div style={S.row}>
              {[["SM", `${last.sm.toFixed(1)}%`, last.sm < cal.p20 ? G.red : G.green, last.sm < cal.p20 ? "⚠ Bajo P₂₀" : "OK"],
                ["Temp", isNaN(last.temp) ? "—" : `${last.temp.toFixed(1)}°C`, G.amber, "suelo"],
                ["ET₀", `${last.et0?.toFixed(2) ?? "—"} mm`, G.amber, "H-S"]].map(([l, v, c, s]) => (
                  <div key={l} style={S.met}><span style={S.lbl}>{l}</span><div style={{ fontSize: "1.2rem", fontWeight: 700, color: c }}>{v}</div><div style={{ fontSize: 10, color: G.gray }}>{s}</div></div>
                ))}
            </div>
            <div style={S.tip}>Esta lectura aún NO está en la bitácora. Presiona "Calcular decisión de riego" para registrarla.</div>
          </div>
        )}

        {result && (() => { const cfg = decCfg[result.action]; return (
          <>
            <div style={{ background: cfg.bg, border: `2px solid ${cfg.bdr}`, borderRadius: 16, padding: "1.3rem", textAlign: "center", color: "#fff", marginBottom: "1rem" }}>
              <div style={{ fontSize: "2.8rem", lineHeight: 1 }}>{cfg.icon}</div>
              <div style={{ fontSize: "1.6rem", fontWeight: 800, letterSpacing: 2, fontFamily: "Georgia,serif", marginTop: 6 }}>{cfg.title}</div>
              <div style={{ fontSize: 13, opacity: .85, marginTop: 4 }}>{cfg.sub}</div>
              <div style={{ display: "flex", justifyContent: "center", gap: 6, marginTop: 10, flexWrap: "wrap" }}>
                {[`SM: ${result.sm.toFixed(1)}%`, `Umbral: ${result.thr}%`, `ET₀: ${result.et0} mm/d`, `Lluvia: ${result.rain} mm`].map(t => (
                  <span key={t} style={{ background: cfg.bb, color: cfg.fc, borderRadius: 20, padding: "2px 10px", fontSize: 11, fontWeight: 600 }}>{t}</span>
                ))}
              </div>
            </div>
            <div style={{ display: "flex", gap: 12, flexWrap: "wrap", alignItems: "flex-start" }}>
              <div style={{ minWidth: 180, maxWidth: 220, flex: "0 0 auto" }}>
                <Gauge sm={result.sm} thr={result.thr} p20={cal.p20} p80={cal.p80} smMin={cal.smMin} smMax={cal.smMax} />
              </div>
              <div style={{ flex: 1, minWidth: 200 }}>
                <div style={S.row}>
                  <div style={S.met}><span style={S.lbl}>Humedad</span><div style={{ fontSize: "1.3rem", fontWeight: 700, color: result.sm < cal.p20 ? G.red : G.green }}>{result.sm.toFixed(1)}%</div><div style={{ fontSize: 10, color: G.gray }}>{result.stressed ? "bajo umbral" : "sobre umbral"}</div></div>
                  <div style={S.met}><span style={S.lbl}>Umbral</span><div style={{ fontSize: "1.3rem", fontWeight: 700, color: G.amber }}>{result.thr}%</div><div style={{ fontSize: 10, color: G.gray }}>z_ET={result.z}</div></div>
                </div>
                <div style={S.row}>
                  <div style={S.met}><span style={S.lbl}>ET₀</span><div style={{ fontSize: "1.3rem", fontWeight: 700, color: G.amber }}>{result.et0} mm</div><div style={{ fontSize: 10, color: G.gray }}>Hargreaves-Samani</div></div>
                  <div style={S.met}><span style={S.lbl}>Crédito final</span><div style={{ fontSize: "1.3rem", fontWeight: 700, color: G.blue }}>{result.finalCr} dosis</div><div style={{ fontSize: 10, color: G.gray }}>queda guardado</div></div>
                </div>
                <div style={S.tip}>
                  <b>¿Por qué?</b> Umbral {result.thr}% = P₂₀ ({cal.p20}%) ajustado por ET₀ de hoy.{" "}
                  {!result.stressed
                    ? `SM ${result.sm.toFixed(1)}% ≥ umbral → suelo bien, NO se gasta el crédito (se mantiene en ${result.finalCr}).`
                    : result.action === "OMITIR"
                      ? `SM bajo el umbral, pero el crédito (${result.creditWithRain}) ≥ 1 dosis → se omite el riego y se descuenta 1.0, quedando en ${result.finalCr}.`
                      : `SM bajo el umbral y crédito (${result.creditWithRain}) < 1 dosis → se riega ${result.dose} mm.`}
                </div>
              </div>
            </div>
          </>
        ); })()}
      </>}

      {tab === "hist" && (!daily.length
        ? <div style={{ ...S.card, textAlign: "center", padding: "3rem", color: G.gray }}><div style={{ fontSize: "2.5rem" }}>📂</div><div style={{ marginTop: 8 }}>Sube tu Excel primero</div></div>
        : <>
          <div style={S.card}>
            <div style={S.cTitle}>Humedad · Umbral · Lluvia — {Math.min(daily.length, 40)} días</div>
            <ResponsiveContainer width="100%" height={230}>
              <ComposedChart data={chart} margin={{ top: 5, right: 14, left: -18, bottom: 5 }}>
                <defs><linearGradient id="smG" x1="0" y1="0" x2="0" y2="1"><stop offset="5%" stopColor={G.green} stopOpacity={0.3} /><stop offset="95%" stopColor={G.green} stopOpacity={0.02} /></linearGradient></defs>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCFCE7" />
                <XAxis dataKey="f" tick={{ fontSize: 10, fill: G.gray }} />
                <YAxis yAxisId="sm" tick={{ fontSize: 10, fill: G.gray }} domain={["auto", "auto"]} />
                <YAxis yAxisId="rain" orientation="right" tick={{ fontSize: 10, fill: G.blue }} domain={[0, "auto"]} />
                <Tooltip content={<Tip />} />
                <ReferenceLine yAxisId="sm" y={cal.p20} stroke={G.red} strokeDasharray="4 3" label={{ value: `P₂₀ ${cal.p20}%`, position: "right", fontSize: 9, fill: G.red }} />
                <ReferenceLine yAxisId="sm" y={cal.p80} stroke={G.blue} strokeDasharray="4 3" label={{ value: `P₈₀ ${cal.p80}%`, position: "right", fontSize: 9, fill: G.blue }} />
                <Line yAxisId="sm" type="monotone" dataKey="sm" stroke={G.green} strokeWidth={2.5} dot={{ r: 3, fill: G.green }} name="SM (%)" />
                <Line yAxisId="sm" type="monotone" dataKey="thr" stroke={G.amber} strokeWidth={1.5} strokeDasharray="5 3" dot={false} name="Umbral (%)" />
                <Bar yAxisId="rain" dataKey="rain" fill={G.blue} opacity={0.5} name="Lluvia (mm)" />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
          <div style={S.card}>
            <div style={S.cTitle}>ET₀ Hargreaves-Samani (mm/día)</div>
            <ResponsiveContainer width="100%" height={120}><LineChart data={chart} margin={{ top: 5, right: 14, left: -18, bottom: 5 }}><CartesianGrid strokeDasharray="3 3" stroke="#DCFCE7" /><XAxis dataKey="f" tick={{ fontSize: 10, fill: G.gray }} /><YAxis tick={{ fontSize: 10, fill: G.gray }} domain={[0, "auto"]} /><Tooltip content={<Tip />} /><Line type="monotone" dataKey="et0" stroke={G.amber} strokeWidth={2} dot={{ r: 3, fill: G.amber }} name="ET₀ (mm/d)" /></LineChart></ResponsiveContainer>
          </div>
          <div style={S.card}>
            <div style={S.cTitle}>Días cargados desde Excel — {daily.length}</div>
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead><tr style={{ background: G.dark, color: "#fff" }}>{["Fecha", "SM (%)", "Temp", "ET₀", "Lluvia"].map(h => <th key={h} style={{ padding: "6px 8px", textAlign: "left", whiteSpace: "nowrap" }}>{h}</th>)}</tr></thead>
                <tbody>{[...daily].reverse().map((r, i) => (
                  <tr key={r.date} style={{ background: i % 2 === 0 ? G.pale : "#fff" }}>
                    <td style={{ padding: "5px 8px", fontWeight: 600 }}>{r.date}</td>
                    <td style={{ padding: "5px 8px", fontWeight: 700, color: r.sm < cal.p20 ? G.red : G.green }}>{r.sm.toFixed(1)}%</td>
                    <td style={{ padding: "5px 8px" }}>{isNaN(r.temp) ? "—" : `${r.temp.toFixed(1)}°C`}</td>
                    <td style={{ padding: "5px 8px" }}>{r.et0?.toFixed(2) ?? "—"}</td>
                    <td style={{ padding: "5px 8px", color: (r.rain || 0) > 0 ? G.blue : G.gray }}>{(r.rain || 0).toFixed(1)} mm</td>
                  </tr>
                ))}</tbody>
              </table>
            </div>
            <div style={S.tip}>Esta tabla muestra los datos crudos del sensor. El crédito y las decisiones reales están en la Bitácora (pestaña Calibración).</div>
          </div>
        </>
      )}

      {tab === "cal" && <div>
        <div style={S.card}>
          <div style={S.cTitle}>📍 Parámetros calibrados</div>
          <div style={S.info}>{cal.nDays} días · {cal.fecha} · {cal.lat.toFixed(4)}°, {cal.lon.toFixed(4)}°</div>
          <div style={S.row}>
            {[["P₂₀ estrés", `${cal.p20}%`, G.red, "SM < P₂₀ → regar"], ["P₈₀ exceso", `${cal.p80}%`, G.blue, "no regar"], ["SM rango", `${cal.smMin}–${cal.smMax}%`, G.gray, "histórico"], ["ET₀ media", `${cal.etMean} mm/d`, G.amber, `σ=${cal.etStd}`]].map(([l, v, c, s]) => (
              <div key={l} style={S.met}><span style={S.lbl}>{l}</span><div style={{ fontSize: "1.2rem", fontWeight: 700, color: c }}>{v}</div><div style={{ fontSize: 10, color: G.gray }}>{s}</div></div>
            ))}
          </div>
          <div style={S.cTitle}>🎚️ Ajustes</div>
          <div style={S.row}>
            <div style={{ flex: 1 }}><label style={S.lbl}>Dosis DI (mm)</label><input style={S.inp} type="number" step="0.1" min="0.5" max="50" value={dose} onChange={e => setDose(+e.target.value)} /></div>
            <div style={{ flex: 1 }}><label style={S.lbl}>Alpha: {alpha}</label><input type="range" min="0" max="1" step="0.05" value={alpha} onChange={e => setAlpha(+e.target.value)} style={{ width: "100%", accentColor: G.green }} /><div style={{ fontSize: 10, color: G.gray }}>0=fijo · 0.3=recomendado</div></div>
          </div>
          <div style={{ ...S.row, alignItems: "center" }}>
            <div style={S.met}><span style={S.lbl}>Crédito lluvia actual</span><div style={{ fontSize: "1.3rem", fontWeight: 700, color: G.green }}>{credit.toFixed(2)} dosis</div></div>
            <button style={S.btn(G.blue)} onClick={exportData}>⬇️ Respaldo (JSON)</button>
          </div>
          <div style={S.tip}>El crédito SIEMPRE es el último valor registrado en la bitácora de abajo. Cambia únicamente cuando presionas "Calcular decisión de riego".</div>
        </div>

        <div style={{ ...S.card, fontSize: 12, color: G.gray, lineHeight: 1.7 }}>
          <div style={S.cTitle}>📐 Lógica del modelo</div>
          <p><b style={{ color: G.mid }}>Umbral:</b> P₂₀ + α × z_ET × (P₈₀ − P₂₀)</p>
          <p><b style={{ color: G.mid }}>z_ET:</b> (ET₀ − ET_media) / ET_std  [clip ±2]</p>
          <p><b style={{ color: G.mid }}>Cada día:</b> crédito += lluvia / dosis (siempre, pase lo que pase)</p>
          <p><b style={{ color: G.mid }}>Si SM ≥ umbral:</b> NO_REGAR. El crédito queda intacto.</p>
          <p><b style={{ color: G.mid }}>Si SM &lt; umbral y crédito ≥ 1:</b> OMITIR. Se descuenta 1.0.</p>
          <p><b style={{ color: G.mid }}>Si SM &lt; umbral y crédito &lt; 1:</b> REGAR la dosis completa.</p>
        </div>

        <div style={S.card}>
          <div style={{ ...S.cTitle, display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 6 }}>
            <span>📒 Bitácora de decisiones ({histList.length})</span>
            <div style={{ display: "flex", gap: 6 }}>
              {histList.length > 0 && <button style={S.btn(G.green)} onClick={exportCSV}>📥 Exportar CSV (Excel)</button>}
              {histList.length > 0 && <button style={S.btn("#DC2626", true)} onClick={() => setHistory([])}>Borrar todo</button>}
            </div>
          </div>
          {histList.length === 0
            ? <div style={{ fontSize: 12, color: G.gray, textAlign: "center", padding: "1rem" }}>Sin registros. Ve a "Decisión" y presiona "Calcular decisión de riego".</div>
            : <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                  <thead><tr style={{ background: G.dark, color: "#fff" }}>{["Fecha", "SM", "ET₀", "Lluvia", "Umbral", "Decisión", "Crédito antes → después"].map(h => <th key={h} style={{ padding: "6px 8px", textAlign: "left", whiteSpace: "nowrap" }}>{h}</th>)}</tr></thead>
                  <tbody>{[...histList].reverse().map((h, i) => {
                    const AL = { REGAR: { c: G.red, t: "💧 Regar" }, NO_REGAR: { c: G.green, t: "✅ No regar" }, OMITIR: { c: G.amber, t: "🌧️ Omitir" } };
                    const a = AL[h.action] || { c: G.gray, t: "—" };
                    return <tr key={`${h.ts}-${i}`} style={{ background: i % 2 === 0 ? G.pale : "#fff" }}>
                      <td style={{ padding: "5px 8px", whiteSpace: "nowrap" }}>{h.ts}</td>
                      <td style={{ padding: "5px 8px", fontWeight: 700 }}>{h.sm}%</td>
                      <td style={{ padding: "5px 8px" }}>{h.et0}</td>
                      <td style={{ padding: "5px 8px", color: h.rain > 0 ? G.blue : G.gray }}>{h.rain} mm</td>
                      <td style={{ padding: "5px 8px" }}>{h.thr}%</td>
                      <td style={{ padding: "5px 8px", fontWeight: 700, color: a.c }}>{a.t}{h.action === "REGAR" ? ` (${h.dose}mm)` : ""}</td>
                      <td style={{ padding: "5px 8px" }}>{h.creditBefore} → <b>{h.creditAfter}</b></td>
                    </tr>;
                  })}</tbody>
                </table>
              </div>}
        </div>
      </div>}
      </>}

      <div style={{ textAlign: "center", fontSize: 10, color: G.gray, paddingTop: ".5rem", borderTop: `1px solid ${G.mint}` }}>
        DI-Rain · Palto Hass · Araya &amp; Larraín · PUCV 2026 · ERA5 archive + Open-Meteo forecast
      </div>
    </div>
  );
}