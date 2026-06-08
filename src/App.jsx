import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ── storage ───────────────────────────────────────────────────────────────────
async function sSave(key, val) { try { await window.storage.set(key, JSON.stringify(val)); } catch {} }
async function sLoad(key) { try { const r = await window.storage.get(key); return r ? JSON.parse(r.value) : null; } catch { return null; } }

// ── helpers ───────────────────────────────────────────────────────────────────
function parseFile(file, cb) {
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: "binary" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
      cb(rows);
    } catch {
      // try csv fallback
      const text = e.target.result;
      const lines = text.trim().split("\n");
      if (lines.length < 2) return cb([]);
      const headers = lines[0].split(",").map(h => h.trim().replace(/"/g, ""));
      const rows = lines.slice(1).map(line => {
        const vals = line.split(",").map(v => v.trim().replace(/"/g, ""));
        return Object.fromEntries(headers.map((h, i) => [h, vals[i] ?? ""]));
      });
      cb(rows);
    }
  };
  reader.readAsBinaryString(file);
}

function norm(s = "") { return s.toLowerCase().replace(/\s+/g, " ").trim(); }
function toNum(v) { const n = parseFloat(String(v).replace(/[^0-9.\-]/g, "")); return isNaN(n) ? 0 : n; }
function uid() { return Math.random().toString(36).slice(2, 8); }

// ── export / import ───────────────────────────────────────────────────────────
function exportJSON(clusters, locData, produksiManual, opnameTxtMap) {
  const payload = { version: 2, exportedAt: new Date().toISOString(), clusters, locData, produksiManual, opnameTxtMap };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = `muezza-data-${new Date().toISOString().slice(0,10)}.json`;
  a.click(); URL.revokeObjectURL(url);
}

function importJSON(file, onSuccess, onError) {
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const data = JSON.parse(e.target.result);
      if (!data.clusters || !data.locData) throw new Error("Format file tidak valid");
      onSuccess(data);
    } catch (err) { onError(err.message); }
  };
  reader.readAsText(file);
}

// ── colors ────────────────────────────────────────────────────────────────────
const C = {
  bg: "#0d0f14", surface: "#13161e", card: "#181c26", border: "#232840",
  accent: "#f0b429", accentDim: "#f0b42922",
  red: "#ff4d6d", redDim: "#ff4d6d22",
  green: "#22d3a0", greenDim: "#22d3a022",
  orange: "#fb923c", orangeDim: "#fb923c22",
  purple: "#a78bfa", blue: "#38bdf8",
  muted: "#5a6080", text: "#e8eaf2", textSub: "#8890b0",
};
const LOC_COLORS = ["#f0b429","#22d3a0","#a78bfa","#38bdf8","#fb7185","#34d399"];

// ── default clusters ──────────────────────────────────────────────────────────
function defaultClusters() {
  return [
    { id: uid(), name: "Aria", gudang: { id: uid(), name: "Gudang Aria" }, tokos: [{ id: uid(), name: "Toko RB" }, { id: uid(), name: "Toko Derwati" }] },
    { id: uid(), name: "Margahayu", gudang: { id: uid(), name: "Gudang Margahayu" }, tokos: [{ id: uid(), name: "Toko Margahayu" }, { id: uid(), name: "Toko Margacinta" }] },
  ];
}

// ── build items ───────────────────────────────────────────────────────────────
function buildItems(locId, locType, locData, produksiManual, mode) {
  const d = locData[locId];
  if (!d || !d.opname || !d.opname.length) return [];

  return d.opname.map(row => {
    const nama = row["Nama Produk"] || row["nama_produk"] || "";
    if (!nama) return null;
    const sku = row["SKU"] || row["sku"] || "";
    const stokSistem = toNum(row["Stok di Sistem"] || row["stok_sistem"] || 0);
    const stokFisik = toNum(row["Stok Sekarang"] || row["stok_sekarang"] || row["Stok Fisik"] || 0);
    const selisih = stokFisik - stokSistem;
    const nm = norm(nama);

    // Mode Cepat — hanya dari opname
    if (mode === "cepat") {
      let reason = "✅ Stok sesuai";
      if (selisih < 0) reason = "🔴 Stok fisik kurang dari sistem";
      else if (selisih > 0) reason = "🟢 Stok fisik lebih dari sistem";
      return { nama, sku, stokSistem, stokFisik, selisih, reason, terjual: null, dibeli: null, mutasiMasuk: null, mutasiKeluar: null, waste: null, produksi: null, produksiRows: [] };
    }

    // Mode Investigasi — gabung semua data transaksi
    let terjual = 0, dibeli = 0, mutasiMasuk = 0, mutasiKeluar = 0, waste = 0, produksi = 0, produksiRows = [];

    if (locType === "gudang") {
      dibeli = (d.pembelian || []).filter(r => norm(r["*Nama Produk"] || r["Nama Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["*Qty"] || r["Qty"] || 0), 0);
      mutasiKeluar = (d.mutasiKeluar || []).filter(r => norm(r["*Nama Produk"] || r["Nama Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["Qty Mutasi"] || 0), 0);
      waste = (d.waste || []).filter(r => norm(r["Nama Produk"] || r["Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["Qty"] || r["qty"] || 0), 0);
      produksiRows = produksiManual.filter(p => norm(p.hasil).includes(nm) || norm(p.bahan).includes(nm));
      produksi = produksiRows.filter(p => norm(p.hasil).includes(nm)).reduce((s, p) => s + toNum(p.qty), 0);
    } else {
      terjual = (d.penjualan || []).filter(r => norm(r["Produk"] || r["Nama Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["Qty"] || r["qty"] || 0), 0);
      mutasiMasuk = (d.mutasiMasuk || []).filter(r => norm(r["*Nama Produk"] || r["Nama Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["Qty Mutasi"] || 0), 0);
      waste = (d.waste || []).filter(r => norm(r["Nama Produk"] || r["Produk"] || "").includes(nm)).reduce((s, r) => s + toNum(r["Qty"] || r["qty"] || 0), 0);
    }

    // reason logic
    let reason = "✅ Stok sesuai";
    if (selisih !== 0) {
      if (selisih < 0) {
        if (waste > 0) reason = "🟠 Ada waste goods — barang rusak/expired";
        else if (produksiRows.length) reason = "🟡 Kemungkinan terkait produksi (pecah karung)";
        else if (mutasiKeluar > 0 || mutasiMasuk > 0) reason = "🟣 Mutasi barang tidak tercatat";
        else if (terjual > stokSistem) reason = "🔵 Penjualan melebihi stok sistem";
        else reason = "🔴 Kemungkinan hilang / kecurian";
      } else {
        if (mutasiMasuk > 0 || mutasiKeluar > 0) reason = "🟣 Mutasi masuk tidak tercatat";
        else if (dibeli > 0) reason = "🟢 Pembelian mungkin belum ter-update";
        else reason = "🟢 Bonus/titipan supplier belum tercatat";
      }
    }

    return { nama, sku, stokSistem, stokFisik, selisih, reason, terjual, dibeli, mutasiMasuk, mutasiKeluar, waste, produksi, produksiRows };
  }).filter(Boolean);
}

// ── components ────────────────────────────────────────────────────────────────
function Badge({ children, color, small }) {
  return <span style={{ background: color+"22", color, border: `1px solid ${color}44`, borderRadius: 5, padding: small?"1px 7px":"2px 9px", fontSize: small?10:11, fontWeight:700, fontFamily:"monospace", letterSpacing:1 }}>{children}</span>;
}

function Btn({ children, onClick, color=C.accent, textColor="#000", style={} }) {
  return <button onClick={onClick} style={{ background:color, color:textColor, border:"none", borderRadius:8, padding:"9px 16px", fontWeight:800, fontSize:12, cursor:"pointer", letterSpacing:1, ...style }}>{children}</button>;
}

function Input({ value, onChange, placeholder, type="text", style={} }) {
  return <input value={value} onChange={onChange} placeholder={placeholder} type={type} style={{ background:C.surface, border:`1px solid ${C.border}`, borderRadius:8, color:C.text, padding:"8px 12px", fontSize:13, outline:"none", width:"100%", boxSizing:"border-box", fontFamily:"inherit", ...style }} />;
}

function UploadCard({ label, icon, onFile, loaded, count, accent }) {
  const ref = useRef();
  const color = accent || C.green;
  return (
    <div onClick={() => ref.current.click()} style={{ border:`1.5px dashed ${loaded ? color : C.border}`, borderRadius:10, padding:"14px 10px", cursor:"pointer", background: loaded ? color+"15" : C.card, textAlign:"center", display:"flex", flexDirection:"column", alignItems:"center", gap:4 }}>
      <span style={{ fontSize:20 }}>{loaded ? "✅" : icon}</span>
      <span style={{ fontSize:11, color: loaded ? color : C.textSub, fontWeight:600 }}>{label}</span>
      {loaded && <span style={{ fontSize:10, color }}>{count} baris · tap ganti</span>}
      <input ref={ref} type="file" accept=".csv,.xlsx,.xls" style={{ display:"none" }} onChange={e => { const f=e.target.files[0]; if(f) onFile(f); e.target.value=""; }} />
    </div>
  );
}

function StatBar({ items }) {
  const minus = items.filter(i => i.selisih < 0).length;
  const plus = items.filter(i => i.selisih > 0).length;
  const ok = items.filter(i => i.selisih === 0).length;
  return (
    <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:8, marginBottom:14 }}>
      {[[minus,"MINUS",C.red],[plus,"PLUS",C.green],[ok,"OK",C.muted]].map(([val,label,color]) => (
        <div key={label} style={{ background:color+"11", border:`1px solid ${color}33`, borderRadius:8, padding:"10px 6px", textAlign:"center" }}>
          <div style={{ fontSize:20, fontWeight:900, color, fontFamily:"monospace" }}>{val}</div>
          <div style={{ fontSize:9, color, letterSpacing:2 }}>{label}</div>
        </div>
      ))}
    </div>
  );
}

function ItemTable({ items, mode }) {
  const [filter, setFilter] = useState("semua");
  const [sort, setSort] = useState("selisih");
  let rows = [...items];
  if (filter==="minus") rows = rows.filter(i => i.selisih < 0);
  else if (filter==="plus") rows = rows.filter(i => i.selisih > 0);
  else if (filter==="ok") rows = rows.filter(i => i.selisih === 0);
  if (sort==="selisih") rows.sort((a,b) => a.selisih - b.selisih);
  else rows.sort((a,b) => a.nama.localeCompare(b.nama));
  return (
    <div>
      <div style={{ display:"flex", gap:6, marginBottom:10, flexWrap:"wrap" }}>
        {[["semua","Semua"],["minus","🔴 Minus"],["plus","🟢 Plus"],["ok","✅ OK"]].map(([k,l]) => (
          <button key={k} onClick={() => setFilter(k)} style={{ background:filter===k?C.accent:C.card, color:filter===k?"#000":C.textSub, border:`1px solid ${filter===k?C.accent:C.border}`, borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:11, fontWeight:700 }}>{l}</button>
        ))}
        <button onClick={() => setSort(s => s==="selisih"?"nama":"selisih")} style={{ marginLeft:"auto", background:C.surface, color:C.textSub, border:`1px solid ${C.border}`, borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:10 }}>
          {sort==="selisih"?"Selisih ↑":"Nama A-Z"}
        </button>
      </div>
      <div style={{ background:C.card, borderRadius:10, border:`1px solid ${C.border}`, overflow:"hidden" }}>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 50px 50px 58px 64px", padding:"8px 12px", background:C.surface, fontSize:10, color:C.muted, letterSpacing:1, fontWeight:700 }}>
          <div>PRODUK</div><div style={{textAlign:"right"}}>SISTEM</div><div style={{textAlign:"right"}}>FISIK</div><div style={{textAlign:"right"}}>SELISIH</div><div style={{textAlign:"right"}}>STATUS</div>
        </div>
        {rows.length===0 && <div style={{ padding:24, textAlign:"center", color:C.muted, fontSize:12 }}>Tidak ada data</div>}
        {rows.map((item,i) => {
          const isMin = item.selisih < 0, isPlus = item.selisih > 0;
          const color = isMin ? C.red : isPlus ? C.green : C.muted;
          return (
            <div key={i} style={{ display:"grid", gridTemplateColumns:"1fr 50px 50px 58px 64px", padding:"9px 12px", borderTop:`1px solid ${C.border}`, background:i%2===0?"transparent":"#ffffff03" }}>
              <div>
                <div style={{ fontSize:12, fontWeight:600, color:C.text }}>{item.nama}</div>
                <div style={{ fontSize:9, color:C.muted, marginTop:1 }}>{item.reason.slice(0,40)}</div>
              </div>
              <div style={{ textAlign:"right", fontSize:12, color:C.textSub, fontFamily:"monospace", alignSelf:"center" }}>{item.stokSistem}</div>
              <div style={{ textAlign:"right", fontSize:12, color:C.textSub, fontFamily:"monospace", alignSelf:"center" }}>{item.stokFisik}</div>
              <div style={{ textAlign:"right", fontSize:13, fontWeight:800, color, fontFamily:"monospace", alignSelf:"center" }}>{isPlus?"+":""}{item.selisih}</div>
              <div style={{ textAlign:"right", alignSelf:"center" }}><Badge color={color} small>{isMin?"MIN":isPlus?"PLUS":"OK"}</Badge></div>
            </div>
          );
        })}
      </div>
      <div style={{ marginTop:6, fontSize:10, color:C.muted, textAlign:"right" }}>{rows.length} dari {items.length} produk</div>
    </div>
  );
}

function DetailCard({ item, locLabel, locColor, mode }) {
  const isMin = item.selisih < 0, isPlus = item.selisih > 0;
  const color = isMin ? C.red : isPlus ? C.green : C.muted;
  return (
    <div style={{ background:C.card, border:`1px solid ${color}44`, borderRadius:12, padding:"16px", marginBottom:10 }}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", flexWrap:"wrap", gap:8, marginBottom:12 }}>
        <div>
          {locLabel && <div style={{ marginBottom:4 }}><Badge color={locColor}>{locLabel}</Badge></div>}
          <div style={{ fontSize:15, fontWeight:800, color:C.text }}>{item.nama}</div>
          <div style={{ fontSize:10, color:C.muted }}>SKU: {item.sku||"—"}</div>
        </div>
        <div style={{ textAlign:"right" }}>
          <div style={{ fontSize:22, fontWeight:900, color, fontFamily:"monospace" }}>{isPlus?"+":""}{item.selisih}</div>
          <Badge color={color}>{isMin?"MINUS":isPlus?"PLUS":"OK"}</Badge>
        </div>
      </div>

      {/* stok boxes */}
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8, marginBottom:10 }}>
        {[["📦 Stok Sistem",item.stokSistem,C.textSub],["🔍 Stok Fisik",item.stokFisik,color]].map(([l,v,c]) => (
          <div key={l} style={{ background:C.surface, borderRadius:7, padding:"10px 12px", border:`1px solid ${C.border}` }}>
            <div style={{ fontSize:10, color:C.muted }}>{l}</div>
            <div style={{ fontSize:18, fontWeight:900, color:c, fontFamily:"monospace" }}>{v}</div>
          </div>
        ))}
      </div>

      {/* investigasi boxes — only mode investigasi */}
      {mode === "investigasi" && (
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(90px,1fr))", gap:7, marginBottom:10 }}>
          {[
            ["💰 Terjual", item.terjual],
            ["🚚 Dibeli", item.dibeli],
            ["📤 Mutasi Keluar", item.mutasiKeluar],
            ["📥 Mutasi Masuk", item.mutasiMasuk],
            ["🗑️ Waste", item.waste],
            ["🏭 Produksi", item.produksi],
          ].filter(([,v]) => v !== null).map(([l,v]) => (
            <div key={l} style={{ background:C.surface, borderRadius:6, padding:"7px 9px", border:`1px solid ${C.border}` }}>
              <div style={{ fontSize:9, color:C.muted }}>{l}</div>
              <div style={{ fontSize:14, fontWeight:700, color: v>0?C.accent:C.text, fontFamily:"monospace" }}>{v||"—"}</div>
            </div>
          ))}
        </div>
      )}

      {/* reason */}
      <div style={{ padding:"9px 12px", background:color+"11", borderRadius:7, border:`1px solid ${color}33`, fontSize:12, color:C.text, fontWeight:600 }}>
        {item.reason}
      </div>

      {/* mode cepat hint */}
      {mode === "cepat" && item.selisih !== 0 && (
        <div style={{ marginTop:8, padding:"8px 12px", background:C.accentDim, borderRadius:7, border:`1px solid ${C.accent}33`, fontSize:11, color:C.accent }}>
          💡 Upload data Penjualan, Mutasi & Waste di Mode Investigasi untuk tau penyebab pastinya
        </div>
      )}
    </div>
  );
}

// ── MAIN ──────────────────────────────────────────────────────────────────────
export default function App() {
  const [clusters, setClusters] = useState([]);
  const [activeClusterId, setActiveClusterId] = useState(null);
  const [locData, setLocData] = useState({});
  const [produksiManual, setProduksiManual] = useState([]);
  const [tab, setTab] = useState("upload");
  const [activeLocId, setActiveLocId] = useState(null);
  const [activeLocType, setActiveLocType] = useState("gudang");
  const [mode, setMode] = useState("cepat"); // "cepat" | "investigasi"
  const [query, setQuery] = useState("");
  const [results, setResults] = useState(null);
  const [saving, setSaving] = useState(false);
  const [appLoaded, setAppLoaded] = useState(false);
  const [showAddCluster, setShowAddCluster] = useState(false);
  const [showAddToko, setShowAddToko] = useState(false);
  const [newClusterName, setNewClusterName] = useState("");
  const [newTokoName, setNewTokoName] = useState("");
  const [pForm, setPForm] = useState({ bahan:"", hasil:"", qty:"", tgl:"" });

  useEffect(() => {
    (async () => {
      const savedClusters = await sLoad("mz_clusters");
      const savedLocData = await sLoad("mz_locdata") || {};
      const savedProd = await sLoad("mz_produksi") || [];
      const savedMode = await sLoad("mz_mode") || "cepat";
      const cl = savedClusters || defaultClusters();
      setClusters(cl);
      setActiveClusterId(cl[0]?.id || null);
      setLocData(savedLocData);
      setProduksiManual(savedProd);
      setMode(savedMode);
      setAppLoaded(true);
    })();
  }, []);

  const save = async (key, val) => { setSaving(true); await sSave(key, val); setSaving(false); };

  const activeCluster = clusters.find(c => c.id === activeClusterId);

  useEffect(() => {
    if (activeCluster) { setActiveLocId(activeCluster.gudang.id); setActiveLocType("gudang"); }
  }, [activeClusterId]);

  const allLocs = activeCluster ? [
    { id: activeCluster.gudang.id, name: activeCluster.gudang.name, type: "gudang", color: C.accent },
    ...activeCluster.tokos.map((t,i) => ({ id: t.id, name: t.name, type: "toko", color: LOC_COLORS[(i+1)%LOC_COLORS.length] }))
  ] : [];

  const activeLoc = allLocs.find(l => l.id === activeLocId) || allLocs[0];

  const handleFile = (locId, field) => (file) => {
    parseFile(file, async rows => {
      const next = { ...locData, [locId]: { ...(locData[locId]||{}), [field]: rows } };
      setLocData(next);
      await save("mz_locdata", next);
    });
  };

  const getLD = (locId) => locData[locId] || {};

  const addCluster = async () => {
    if (!newClusterName.trim()) return;
    const newC = { id: uid(), name: newClusterName.trim(), gudang: { id: uid(), name: `Gudang ${newClusterName.trim()}` }, tokos: [] };
    const next = [...clusters, newC];
    setClusters(next); await save("mz_clusters", next);
    setActiveClusterId(newC.id); setNewClusterName(""); setShowAddCluster(false);
  };

  const addToko = async () => {
    if (!newTokoName.trim() || !activeCluster) return;
    const next = clusters.map(c => c.id===activeClusterId ? { ...c, tokos: [...c.tokos, { id:uid(), name:newTokoName.trim() }] } : c);
    setClusters(next); await save("mz_clusters", next);
    setNewTokoName(""); setShowAddToko(false);
  };

  const deleteToko = async (tokoId) => {
    const next = clusters.map(c => c.id===activeClusterId ? { ...c, tokos: c.tokos.filter(t => t.id!==tokoId) } : c);
    setClusters(next); await save("mz_clusters", next);
    if (activeLocId===tokoId && activeCluster) setActiveLocId(activeCluster.gudang.id);
  };

  const deleteCluster = async (id) => {
    if (clusters.length<=1) { alert("Minimal 1 cluster!"); return; }
    const next = clusters.filter(c => c.id!==id);
    setClusters(next); await save("mz_clusters", next);
    setActiveClusterId(next[0].id);
  };

  const addProduksi = async () => {
    if (!pForm.bahan || !pForm.hasil || !pForm.qty) return;
    const next = [{ ...pForm, clusterId: activeClusterId }, ...produksiManual];
    setProduksiManual(next); await save("mz_produksi", next);
    setPForm({ bahan:"", hasil:"", qty:"", tgl:"" });
  };

  const removeProduksi = async (idx) => {
    const next = produksiManual.filter((_,i) => i!==idx);
    setProduksiManual(next); await save("mz_produksi", next);
  };

  const switchMode = async (m) => { setMode(m); await save("mz_mode", m); };

  const clusterProd = produksiManual.filter(p => !p.clusterId || p.clusterId===activeClusterId);

  const cari = () => {
    if (!query.trim() || !activeCluster) return;
    const q = norm(query);
    const found = [];
    allLocs.forEach(loc => {
      const items = buildItems(loc.id, loc.type, locData, clusterProd, mode);
      items.filter(i => norm(i.nama).includes(q)).forEach(i => found.push({ ...i, loc }));
    });
    setResults(found.length ? found : []);
  };

  if (!appLoaded) return (
    <div style={{ minHeight:"100vh", background:C.bg, display:"flex", alignItems:"center", justifyContent:"center" }}>
      <div style={{ color:C.accent, fontSize:13, fontFamily:"monospace" }}>Memuat data... 💾</div>
    </div>
  );

  return (
    <div style={{ minHeight:"100vh", background:C.bg, color:C.text, fontFamily:"'DM Mono','Fira Mono',monospace", paddingBottom:60 }}>

      {/* ── HEADER ── */}
      <div style={{ background:C.surface, borderBottom:`1px solid ${C.border}`, padding:"14px 18px" }}>
        <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", flexWrap:"wrap", gap:8, marginBottom:12 }}>
          <div>
            <div style={{ fontSize:9, color:C.accent, letterSpacing:3, fontWeight:700 }}>MUEZZA PETSHOP</div>
            <div style={{ fontSize:17, fontWeight:900 }}>Rekap Selisih Stok</div>
          </div>
          <div style={{ display:"flex", gap:6, alignItems:"center" }}>
            {saving && <span style={{ fontSize:10, color:C.accent }}>💾...</span>}
            <button onClick={() => exportJSON(clusters, locData, produksiManual, {})} style={{ background:C.greenDim, color:C.green, border:`1px solid ${C.green}44`, borderRadius:7, padding:"6px 10px", cursor:"pointer", fontSize:11, fontWeight:700 }}>⬇️ Export</button>
            <label style={{ background:C.accentDim, color:C.accent, border:`1px solid ${C.accent}44`, borderRadius:7, padding:"6px 10px", cursor:"pointer", fontSize:11, fontWeight:700 }}>
              ⬆️ Import
              <input type="file" accept=".json" style={{ display:"none" }} onChange={e => {
                const f=e.target.files[0]; if(!f) return;
                importJSON(f, async data => {
                  setClusters(data.clusters); setLocData(data.locData);
                  setProduksiManual(data.produksiManual||[]);
                  setActiveClusterId(data.clusters[0]?.id||null);
                  await sSave("mz_clusters", data.clusters); await sSave("mz_locdata", data.locData);
                  await sSave("mz_produksi", data.produksiManual||[]);
                  alert("✅ Data berhasil diimport!");
                }, err => alert("❌ "+err));
                e.target.value="";
              }} />
            </label>
          </div>
        </div>

        {/* mode toggle */}
        <div style={{ display:"flex", gap:8, marginBottom:12, alignItems:"center" }}>
          <span style={{ fontSize:10, color:C.muted, letterSpacing:1 }}>MODE:</span>
          {[["cepat","⚡ Cepat","1 file opname saja"],["investigasi","🔬 Investigasi","+ Penjualan, Mutasi, Waste"]].map(([key,label,desc]) => (
            <button key={key} onClick={() => switchMode(key)} style={{
              background: mode===key ? (key==="cepat"?C.green:C.purple)+"33" : C.card,
              color: mode===key ? (key==="cepat"?C.green:C.purple) : C.textSub,
              border: `1px solid ${mode===key ? (key==="cepat"?C.green:C.purple) : C.border}44`,
              borderRadius:8, padding:"6px 12px", cursor:"pointer", fontSize:11, fontWeight:700, textAlign:"left",
            }}>
              <div>{label}</div>
              <div style={{ fontSize:9, opacity:0.7, fontWeight:400 }}>{desc}</div>
            </button>
          ))}
        </div>

        {/* cluster tabs */}
        <div style={{ display:"flex", gap:6, flexWrap:"wrap", alignItems:"center" }}>
          {clusters.map((c,ci) => (
            <div key={c.id} style={{ display:"flex" }}>
              <button onClick={() => setActiveClusterId(c.id)} style={{ background: activeClusterId===c.id ? LOC_COLORS[ci%LOC_COLORS.length]+"33":C.card, color: activeClusterId===c.id?LOC_COLORS[ci%LOC_COLORS.length]:C.textSub, border:`1px solid ${activeClusterId===c.id?LOC_COLORS[ci%LOC_COLORS.length]:C.border}`, borderRadius:"7px 0 0 7px", padding:"6px 12px", cursor:"pointer", fontSize:11, fontWeight:700 }}>📦 {c.name}</button>
              <button onClick={() => deleteCluster(c.id)} style={{ background:C.redDim, color:C.red, border:`1px solid ${C.red}44`, borderRadius:"0 7px 7px 0", padding:"6px 7px", cursor:"pointer", fontSize:10, borderLeft:"none" }}>×</button>
            </div>
          ))}
          {showAddCluster ? (
            <div style={{ display:"flex", gap:6, alignItems:"center" }}>
              <Input value={newClusterName} onChange={e=>setNewClusterName(e.target.value)} placeholder="Nama cluster" style={{ width:130, padding:"6px 10px", fontSize:11 }} />
              <Btn onClick={addCluster} style={{ padding:"6px 12px", fontSize:11 }}>✓</Btn>
              <Btn onClick={() => setShowAddCluster(false)} color={C.card} textColor={C.textSub} style={{ padding:"6px 8px", fontSize:11 }}>✕</Btn>
            </div>
          ) : (
            <button onClick={() => setShowAddCluster(true)} style={{ background:C.card, color:C.accent, border:`1px dashed ${C.accent}`, borderRadius:7, padding:"6px 12px", cursor:"pointer", fontSize:11, fontWeight:700 }}>+ Cluster</button>
          )}
        </div>
      </div>

      {/* ── MAIN TABS ── */}
      <div style={{ display:"flex", borderBottom:`1px solid ${C.border}`, background:C.surface, overflowX:"auto" }}>
        {[["upload","📤 Upload"],["produksi","🏭 Produksi"],["summary","📊 Summary"],["cari","🔍 Cari"]].map(([key,label]) => (
          <button key={key} onClick={() => setTab(key)} style={{ background:tab===key?C.accentDim:"transparent", border:"none", borderBottom:tab===key?`2px solid ${C.accent}`:"2px solid transparent", color:tab===key?C.accent:C.textSub, padding:"12px 16px", cursor:"pointer", fontSize:11, fontWeight:700, letterSpacing:1, whiteSpace:"nowrap" }}>{label}</button>
        ))}
      </div>

      {/* ── LOC TABS ── */}
      {["upload","summary"].includes(tab) && activeCluster && (
        <div style={{ display:"flex", background:C.bg, borderBottom:`1px solid ${C.border}`, paddingLeft:8, overflowX:"auto" }}>
          {allLocs.map(loc => (
            <button key={loc.id} onClick={() => { setActiveLocId(loc.id); setActiveLocType(loc.type); }} style={{ background:"transparent", border:"none", borderBottom:activeLocId===loc.id?`2px solid ${loc.color}`:"2px solid transparent", color:activeLocId===loc.id?loc.color:C.muted, padding:"10px 14px", cursor:"pointer", fontSize:11, fontWeight:700, whiteSpace:"nowrap" }}>
              {loc.type==="gudang"?"🏭":"🏪"} {loc.name}
            </button>
          ))}
          {tab==="upload" && (
            showAddToko ? (
              <div style={{ display:"flex", gap:6, alignItems:"center", padding:"6px 8px" }}>
                <Input value={newTokoName} onChange={e=>setNewTokoName(e.target.value)} placeholder="Nama toko" style={{ width:120, padding:"5px 8px", fontSize:11 }} />
                <Btn onClick={addToko} style={{ padding:"5px 10px", fontSize:11 }}>✓</Btn>
                <Btn onClick={() => setShowAddToko(false)} color={C.card} textColor={C.textSub} style={{ padding:"5px 8px", fontSize:11 }}>✕</Btn>
              </div>
            ) : <button onClick={() => setShowAddToko(true)} style={{ background:"transparent", color:C.accent, border:"none", padding:"10px 14px", cursor:"pointer", fontSize:11, fontWeight:700, whiteSpace:"nowrap" }}>+ Toko</button>
          )}
          {tab==="upload" && activeLoc?.type==="toko" && (
            <button onClick={() => deleteToko(activeLoc.id)} style={{ background:"transparent", color:C.red, border:"none", padding:"10px 10px", cursor:"pointer", fontSize:11 }}>🗑</button>
          )}
        </div>
      )}

      <div style={{ maxWidth:720, margin:"0 auto", padding:"18px 14px" }}>

        {/* ── UPLOAD ── */}
        {tab==="upload" && activeLoc && (
          <div>
            <div style={{ fontSize:11, color:C.textSub, marginBottom:14, lineHeight:1.9 }}>
              Upload untuk <span style={{ color:activeLoc.color, fontWeight:700 }}>{activeLoc.name}</span>
              {mode==="cepat" && <span style={{ color:C.green }}> — Mode Cepat: cukup 1 file opname ⚡</span>}
              {mode==="investigasi" && <span style={{ color:C.purple }}> — Mode Investigasi: upload semua data 🔬</span>}
            </div>

            {/* OPNAME — always required */}
            <div style={{ marginBottom:14 }}>
              <div style={{ fontSize:10, color:C.accent, letterSpacing:2, fontWeight:700, marginBottom:8 }}>
                ⚡ WAJIB — STOCK OPNAME WORKSHEET
              </div>
              <UploadCard label="Stock Opname Worksheet (.xlsx/.csv)" icon="📋"
                loaded={!!(getLD(activeLoc.id).opname?.length)} count={getLD(activeLoc.id).opname?.length||0}
                onFile={handleFile(activeLoc.id,"opname")} accent={C.accent} />
            </div>

            {/* INVESTIGASI files */}
            {mode==="investigasi" && (
              <div>
                <div style={{ fontSize:10, color:C.purple, letterSpacing:2, fontWeight:700, marginBottom:8 }}>
                  🔬 INVESTIGASI — OPSIONAL
                </div>
                <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
                  {activeLoc.type==="gudang" ? <>
                    <UploadCard label="Pembelian" icon="🚚" loaded={!!(getLD(activeLoc.id).pembelian?.length)} count={getLD(activeLoc.id).pembelian?.length||0} onFile={handleFile(activeLoc.id,"pembelian")} accent={C.purple} />
                    <UploadCard label="Mutasi Keluar" icon="📤" loaded={!!(getLD(activeLoc.id).mutasiKeluar?.length)} count={getLD(activeLoc.id).mutasiKeluar?.length||0} onFile={handleFile(activeLoc.id,"mutasiKeluar")} accent={C.purple} />
                    <UploadCard label="Waste Goods" icon="🗑️" loaded={!!(getLD(activeLoc.id).waste?.length)} count={getLD(activeLoc.id).waste?.length||0} onFile={handleFile(activeLoc.id,"waste")} accent={C.purple} />
                  </> : <>
                    <UploadCard label="Penjualan" icon="💰" loaded={!!(getLD(activeLoc.id).penjualan?.length)} count={getLD(activeLoc.id).penjualan?.length||0} onFile={handleFile(activeLoc.id,"penjualan")} accent={C.purple} />
                    <UploadCard label="Mutasi Masuk" icon="📥" loaded={!!(getLD(activeLoc.id).mutasiMasuk?.length)} count={getLD(activeLoc.id).mutasiMasuk?.length||0} onFile={handleFile(activeLoc.id,"mutasiMasuk")} accent={C.purple} />
                    <UploadCard label="Waste Goods" icon="🗑️" loaded={!!(getLD(activeLoc.id).waste?.length)} count={getLD(activeLoc.id).waste?.length||0} onFile={handleFile(activeLoc.id,"waste")} accent={C.purple} />
                  </>}
                </div>
              </div>
            )}
          </div>
        )}

        {/* ── PRODUKSI ── */}
        {tab==="produksi" && (
          <div>
            <div style={{ fontSize:11, color:C.textSub, marginBottom:12, lineHeight:1.8 }}>
              Input produksi untuk cluster <span style={{ color:C.accent, fontWeight:700 }}>{activeCluster?.name}</span> (pecah karung).
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
              {[["Nama Bahan (Beauty 20KG)","bahan","text"],["Hasil (Beauty 400gr)","hasil","text"],["Qty Hasil","qty","number"],["Tanggal","tgl","date"]].map(([ph,key,type]) => (
                <Input key={key} placeholder={ph} value={pForm[key]} type={type} onChange={e => setPForm(p => ({ ...p, [key]:e.target.value }))} />
              ))}
              <Btn onClick={addProduksi} style={{ gridColumn:"span 2" }}>+ TAMBAH PRODUKSI</Btn>
            </div>
            {clusterProd.length>0 && (
              <div style={{ marginTop:16 }}>
                <div style={{ fontSize:10, color:C.muted, letterSpacing:2, marginBottom:8 }}>RIWAYAT ({clusterProd.length})</div>
                {clusterProd.map((p,i) => (
                  <div key={i} style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 12px", marginBottom:6, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                    <div>
                      <div style={{ fontSize:12, fontWeight:700, color:C.text }}>{p.bahan} → {p.hasil}</div>
                      <div style={{ fontSize:10, color:C.muted }}>Qty: {p.qty} {p.tgl?`| ${p.tgl}`:""}</div>
                    </div>
                    <button onClick={() => removeProduksi(produksiManual.indexOf(p))} style={{ background:C.redDim, color:C.red, border:"none", borderRadius:6, padding:"3px 9px", cursor:"pointer", fontSize:11 }}>Hapus</button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* ── SUMMARY ── */}
        {tab==="summary" && (
          <div>
            {!activeLoc || !getLD(activeLoc.id).opname?.length ? (
              <div style={{ textAlign:"center", color:C.muted, marginTop:40 }}>
                <div style={{ fontSize:32, marginBottom:8 }}>📋</div>
                <div style={{ fontSize:12 }}>Upload Stock Opname Worksheet {activeLoc?.name} dulu</div>
              </div>
            ) : (
              <>
                <div style={{ fontSize:11, color:mode==="cepat"?C.green:C.purple, marginBottom:12, fontWeight:700 }}>
                  {mode==="cepat"?"⚡ Mode Cepat — selisih dari opname":"🔬 Mode Investigasi — selisih + penyebab"}
                </div>
                <StatBar items={buildItems(activeLoc.id, activeLoc.type, locData, clusterProd, mode)} />
                <ItemTable items={buildItems(activeLoc.id, activeLoc.type, locData, clusterProd, mode)} mode={mode} />
              </>
            )}
          </div>
        )}

        {/* ── CARI ── */}
        {tab==="cari" && (
          <div>
            <div style={{ fontSize:11, color:C.textSub, marginBottom:12 }}>
              Cari produk di semua lokasi cluster <span style={{ color:C.accent, fontWeight:700 }}>{activeCluster?.name}</span>
            </div>
            <div style={{ display:"flex", gap:8, marginBottom:18 }}>
              <input value={query} onChange={e => setQuery(e.target.value)} onKeyDown={e => e.key==="Enter"&&cari()}
                placeholder="cth: meo kitten, beauty chick, bolt ikan..."
                style={{ flex:1, background:C.card, border:`1.5px solid ${C.accent}`, borderRadius:10, color:C.text, padding:"11px 14px", fontSize:12, outline:"none", fontFamily:"monospace" }} />
              <Btn onClick={cari}>CARI</Btn>
            </div>
            {results!==null && results.length===0 && <div style={{ textAlign:"center", color:C.muted, fontSize:12 }}>Tidak ditemukan di cluster {activeCluster?.name}</div>}
            {results===null && (
              <div style={{ textAlign:"center", color:C.muted, marginTop:40 }}>
                <div style={{ fontSize:32, marginBottom:8 }}>🐾</div>
                <div style={{ fontSize:12 }}>Ketik nama produk di atas</div>
              </div>
            )}
            {results && results.map((item,i) => (
              <DetailCard key={i} item={item} locLabel={item.loc.name} locColor={item.loc.color} mode={mode} />
            ))}
          </div>
        )}

      </div>
    </div>
  );
}
