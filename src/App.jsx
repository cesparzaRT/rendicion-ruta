import { useState, useRef, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { createClient } from '@supabase/supabase-js';

// ── SUPABASE ──────────────────────────────────────────────
const SUPA_URL = "https://wbwtnedkumvqofolyujk.supabase.co";
const SUPA_KEY = "sb_publishable_-EEGytuewO-rqrvpBffiLA_URAjWLS2";
const supabase = createClient(SUPA_URL, SUPA_KEY);

// ── HELPERS ───────────────────────────────────────────────
const fmt = (n) => {
  const num = parseFloat(n);
  if (isNaN(num) || num === 0) return "$0";
  return "$" + Math.round(num).toLocaleString("es-CL");
};

const TIPOS_PAGO = [
  { id: "efectivo",      label: "Efectivo",      icon: "💵" },
  { id: "transferencia", label: "Transferencia", icon: "📲" },
  { id: "cheque",        label: "Cheque",        icon: "📄" },
  { id: "rechazado",     label: "Rechazado",     icon: "🚫" },
];

const DOT   = { pendiente: "#475569", completo: "#22c55e", rechazado: "#ef4444" };
const TCOLOR = { efectivo: "#166534", transferencia: "#1e3a8a", cheque: "#44337a", rechazado: "#7f1d1d" };

function TipoBadge({ tipo }) {
  const t = TIPOS_PAGO.find((x) => x.id === tipo);
  if (!t) return null;
  return <span style={{ background: TCOLOR[tipo], color: "#fff", fontSize: 10, fontWeight: 700, borderRadius: 6, padding: "2px 7px" }}>{t.icon} {t.label}</span>;
}

function Spinner() {
  return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", minHeight: "100vh", background: "#0f172a" }}>
      <div style={{ width: 36, height: 36, border: "3px solid #1e293b", borderTop: "3px solid #f97316", borderRadius: "50%", animation: "spin 0.8s linear infinite" }} />
      <style>{`@keyframes spin { to { transform: rotate(360deg); } }`}</style>
    </div>
  );
}

// ── PDF ───────────────────────────────────────────────────
async function generarPDF(patente, facturas, registros, soloOrden = null) {
  const { jsPDF } = await import('jspdf');
  const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const W = 210, M = 14;
  const fecha = new Date().toLocaleDateString("es-CL", { day: "2-digit", month: "2-digit", year: "numeric" });
  const lista = soloOrden ? facturas.filter((f) => f.orden === soloOrden) : facturas;
  let primera = true;

  for (const f of lista) {
    const r = registros[f.orden];
    if (!r) continue;
    if (!primera) doc.addPage();
    primera = false;
    let y = M;

    doc.setFillColor(249, 115, 22);
    doc.rect(0, 0, W, 22, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(11); doc.setFont("helvetica", "bold");
    doc.text("ROCKTRUCK · RENDICION DE RUTA", M, 10);
    doc.setFontSize(8); doc.setFont("helvetica", "normal");
    doc.text(`PepsiCo · ${fecha}`, M, 16);
    doc.text(`Patente: ${patente}`, W - M, 10, { align: "right" });
    doc.text(new Date().toLocaleTimeString("es-CL", { hour: "2-digit", minute: "2-digit" }), W - M, 16, { align: "right" });

    y = 30;
    doc.setTextColor(249, 115, 22); doc.setFontSize(16); doc.setFont("helvetica", "bold");
    doc.text(f.orden, M, y); y += 6;
    doc.setTextColor(100, 116, 139); doc.setFontSize(9); doc.setFont("helvetica", "normal");
    doc.text(f.cliente || "—", M, y); y += 8;
    doc.setDrawColor(30, 41, 59); doc.setLineWidth(0.5); doc.line(M, y, W - M, y); y += 6;

    const filas = [
      ["Monto factura", fmt(f.monto)],
      ["Tipo de pago", TIPOS_PAGO.find((t) => t.id === r.tipo)?.label || "—"],
      ["Monto cobrado", r.tipo !== "rechazado" ? fmt(r.monto_cobrado) : "—"],
      ["Monto rechazado", r.monto_rechazado ? fmt(r.monto_rechazado) : "—"],
    ];
    if (r.observacion) filas.push(["Observacion", r.observacion]);

    for (const [k, v] of filas) {
      doc.setTextColor(100, 116, 139); doc.setFontSize(8); doc.setFont("helvetica", "normal");
      doc.text(k.toUpperCase(), M, y);
      doc.setTextColor(241, 245, 249); doc.setFontSize(10); doc.setFont("helvetica", "bold");
      doc.text(String(v), M + 50, y); y += 7;
    }

    y += 4; doc.setDrawColor(30, 41, 59); doc.line(M, y, W - M, y); y += 8;

    if (r.foto_url) {
      doc.setTextColor(100, 116, 139); doc.setFontSize(8); doc.setFont("helvetica", "bold");
      doc.text("EVIDENCIA FOTOGRAFICA", M, y); y += 4;
      try {
        const resp = await fetch(r.foto_url);
        const blob = await resp.blob();
        const b64 = await new Promise((res) => { const rd = new FileReader(); rd.onload = () => res(rd.result); rd.readAsDataURL(blob); });
        const img = new Image();
        await new Promise((res) => { img.onload = res; img.src = b64; });
        const ratio = Math.min((W - M * 2) / img.naturalWidth, 100 / img.naturalHeight);
        doc.addImage(b64, "JPEG", M, y, img.naturalWidth * ratio, img.naturalHeight * ratio);
        y += img.naturalHeight * ratio + 6;
      } catch (_) {
        doc.setTextColor(239, 68, 68); doc.setFontSize(8); doc.text("(imagen no disponible)", M, y); y += 8;
      }
    } else {
      doc.setTextColor(100, 116, 139); doc.setFontSize(8); doc.text("Sin evidencia fotografica", M, y);
    }

    doc.setTextColor(71, 85, 105); doc.setFontSize(7); doc.setFont("helvetica", "normal");
    doc.text("Rocktruck SpA · Sistema de Rendicion PepsiCo", M, 290);
    doc.text(`Pag ${doc.getCurrentPageInfo().pageNumber}`, W - M, 290, { align: "right" });
  }

  const nombre = soloOrden
    ? `Rendicion_${patente}_${soloOrden}_${fecha.replace(/\//g, "-")}.pdf`
    : `Rendicion_${patente}_${fecha.replace(/\//g, "-")}.pdf`;
  doc.save(nombre);
}

// ── MODAL FACTURA (conductor) ─────────────────────────────
function ModalFactura({ factura, registro, onGuardar, onCerrar }) {
  const [form, setForm] = useState(registro || { tipo: "", monto_cobrado: "", monto_rechazado: "", fotoFile: null, fotoPreview: null, observacion: "" });
  const [guardando, setGuardando] = useState(false);
  const fileRef = useRef();
  const needsFoto = form.tipo === "transferencia" || form.tipo === "cheque";
  const canSave = form.tipo && (form.tipo === "rechazado" || form.monto_cobrado) && (!needsFoto || form.fotoPreview);

  return (
    <div style={S.overlay} onClick={onCerrar}>
      <div style={S.modal} onClick={(e) => e.stopPropagation()}>
        <div style={S.handle} />
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20, paddingBottom: 16, borderBottom: "1px solid #334155" }}>
          <div>
            <div style={{ fontSize: 10, color: "#64748b", letterSpacing: "0.1em", marginBottom: 4 }}>{factura.orden}</div>
            <div style={{ fontSize: 15, fontWeight: 700, color: "#f1f5f9" }}>{factura.cliente || "—"}</div>
          </div>
          <div style={{ fontSize: 20, fontWeight: 800, color: "#f97316" }}>{fmt(factura.monto)}</div>
        </div>

        <div style={S.label}>Tipo de pago</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {TIPOS_PAGO.map((t) => {
            const active = form.tipo === t.id;
            return (
              <button key={t.id} style={{ ...S.tipoBtn, background: active ? (t.id === "rechazado" ? "#7f1d1d" : "#1d4ed8") : "#0f172a", borderColor: active ? (t.id === "rechazado" ? "#ef4444" : "#3b82f6") : "#334155" }}
                onClick={() => setForm((p) => ({ ...p, tipo: t.id }))}>
                <span style={{ fontSize: 24 }}>{t.icon}</span>
                <span style={{ fontSize: 11, fontWeight: 600, color: active ? "#fff" : "#94a3b8" }}>{t.label}</span>
              </button>
            );
          })}
        </div>

        {form.tipo && form.tipo !== "rechazado" && (<>
          <div style={S.label}>Monto cobrado</div>
          <div style={S.inputRow}><span style={{ color: "#64748b", fontSize: 16, marginRight: 6 }}>$</span>
            <input style={S.input} type="number" inputMode="numeric" placeholder="0" value={form.monto_cobrado}
              onChange={(e) => setForm((p) => ({ ...p, monto_cobrado: e.target.value }))} />
          </div>
          <div style={S.label}>Monto rechazado <span style={{ color: "#475569", fontWeight: 400, textTransform: "none" }}>(opcional)</span></div>
          <div style={S.inputRow}><span style={{ color: "#64748b", fontSize: 16, marginRight: 6 }}>$</span>
            <input style={S.input} type="number" inputMode="numeric" placeholder="0" value={form.monto_rechazado}
              onChange={(e) => setForm((p) => ({ ...p, monto_rechazado: e.target.value }))} />
          </div>
        </>)}

        {form.tipo === "rechazado" && (<>
          <div style={S.label}>Motivo</div>
          <textarea style={S.textarea} placeholder="Describe el motivo..." value={form.observacion}
            onChange={(e) => setForm((p) => ({ ...p, observacion: e.target.value }))} />
        </>)}

        {form.tipo && form.tipo !== "efectivo" && (<>
          <div style={S.label}>Evidencia {needsFoto && <span style={{ color: "#f97316", fontWeight: 400, textTransform: "none" }}>*requerida</span>}</div>
          <input ref={fileRef} type="file" accept="image/*" capture="environment" style={{ display: "none" }}
            onChange={(e) => {
              const f = e.target.files[0];
              if (f) setForm((p) => ({ ...p, fotoFile: f, fotoPreview: URL.createObjectURL(f) }));
            }} />
          {form.fotoPreview
            ? <div style={{ position: "relative", borderRadius: 12, overflow: "hidden" }}>
                <img src={form.fotoPreview} alt="ev" style={{ width: "100%", maxHeight: 180, objectFit: "cover", display: "block" }} />
                <button style={S.fotoChange} onClick={() => fileRef.current.click()}>Cambiar</button>
              </div>
            : <button style={S.fotoBtn} onClick={() => fileRef.current.click()}>
                <span style={{ fontSize: 32 }}>📷</span>
                <span style={{ fontSize: 13, color: "#64748b" }}>Tomar foto de evidencia</span>
              </button>
          }
        </>)}

        <button style={{ ...S.guardarBtn, opacity: canSave && !guardando ? 1 : 0.3 }} disabled={!canSave || guardando}
          onClick={async () => { setGuardando(true); await onGuardar(form); setGuardando(false); }}>
          {guardando ? "Guardando..." : "Guardar factura"}
        </button>
      </div>
    </div>
  );
}

// ── ADMIN: DETALLE PATENTE ────────────────────────────────
function AdminDetallePatente({ patente, facturas, onVolver }) {
  const [registros, setRegistros] = useState({});
  const [generando, setGenerando] = useState(null);
  const [loading, setLoading] = useState(true);

  const cargarRegistros = useCallback(async () => {
    const { data } = await supabase.from("rendiciones").select("*").eq("patente", patente);
    const map = {};
    (data || []).forEach((r) => { map[r.orden] = r; });
    setRegistros(map);
    setLoading(false);
  }, [patente]);

  useEffect(() => {
    cargarRegistros();
    const sub = supabase.channel("rendiciones-" + patente)
      .on("postgres_changes", { event: "*", schema: "public", table: "rendiciones", filter: `patente=eq.${patente}` },
        () => cargarRegistros())
      .subscribe();
    return () => supabase.removeChannel(sub);
  }, [patente, cargarRegistros]);

  const mis = facturas.filter((f) => f.patente === patente);
  const completadas = mis.filter((f) => registros[f.orden]);
  const totalCobrado = completadas.reduce((acc, f) => {
    const r = registros[f.orden];
    return r?.tipo !== "rechazado" ? acc + (parseFloat(r?.monto_cobrado) || 0) : acc;
  }, 0);

  const descargar = async (soloOrden = null) => {
    const key = soloOrden || "consolidado";
    setGenerando(key);
    try { await generarPDF(patente, mis, registros, soloOrden); }
    catch (e) { alert("Error PDF: " + e.message); }
    setGenerando(null);
  };

  if (loading) return <Spinner />;

  return (
    <div style={S.root}>
      <div style={S.header}>
        <button style={S.backBtn} onClick={onVolver}>‹ Volver</button>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginTop: 4 }}>
          <div>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#f97316", letterSpacing: "0.12em", marginBottom: 2 }}>PANEL ADMIN</div>
            <div style={{ fontSize: 20, fontWeight: 800, color: "#f1f5f9", letterSpacing: "0.08em" }}>{patente}</div>
          </div>
          <div style={{ textAlign: "right" }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: "#22c55e" }}>{fmt(totalCobrado)}</div>
            <div style={{ fontSize: 10, color: "#64748b" }}>cobrado</div>
          </div>
        </div>
        <div style={{ ...S.statsRow, marginTop: 12 }}>
          <div style={S.stat}><span style={S.statVal}>{completadas.length}/{mis.length}</span><span style={S.statLbl}>completadas</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{mis.filter((f) => registros[f.orden]?.tipo === "rechazado").length}</span><span style={S.statLbl}>rechazadas</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{mis.filter((f) => !registros[f.orden]).length}</span><span style={S.statLbl}>pendientes</span></div>
        </div>
      </div>

      {completadas.length > 0 && (
        <div style={{ padding: "14px 16px 0" }}>
          <button style={{ ...S.guardarBtn, background: "#1d4ed8", display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}
            onClick={() => descargar(null)} disabled={generando === "consolidado"}>
            {generando === "consolidado" ? "Generando..." : "⬇ Descargar consolidado completo"}
          </button>
        </div>
      )}

      <div style={{ padding: "12px 16px", display: "flex", flexDirection: "column", gap: 8 }}>
        {mis.map((f) => {
          const r = registros[f.orden];
          const st = !r ? "pendiente" : r.tipo === "rechazado" ? "rechazado" : "completo";
          return (
            <div key={f.orden} style={{ ...S.card, flexDirection: "column", alignItems: "stretch", gap: 10 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                <div style={{ width: 10, height: 10, borderRadius: "50%", background: DOT[st], flexShrink: 0 }} />
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 11, color: "#64748b", letterSpacing: "0.08em" }}>{f.orden}</div>
                  {f.cliente && <div style={{ fontSize: 13, fontWeight: 600, color: "#f1f5f9", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{f.cliente}</div>}
                </div>
                <div style={{ textAlign: "right", flexShrink: 0 }}>
                  <div style={{ fontSize: 13, fontWeight: 700, color: "#f97316" }}>{fmt(f.monto)}</div>
                  {r && <div style={{ marginTop: 3 }}><TipoBadge tipo={r.tipo} /></div>}
                </div>
              </div>
              {r && (<>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  {r.tipo !== "rechazado" && <div style={S.miniStat}><span style={{ fontSize: 9, color: "#64748b" }}>COBRADO</span><span style={{ fontSize: 12, fontWeight: 700, color: "#22c55e" }}>{fmt(r.monto_cobrado)}</span></div>}
                  {r.monto_rechazado > 0 && <div style={S.miniStat}><span style={{ fontSize: 9, color: "#64748b" }}>RECHAZADO</span><span style={{ fontSize: 12, fontWeight: 700, color: "#ef4444" }}>{fmt(r.monto_rechazado)}</span></div>}
                  {r.foto_url && <img src={r.foto_url} alt="ev" style={{ width: 56, height: 42, objectFit: "cover", borderRadius: 8 }} />}
                </div>
                {r.observacion && <div style={{ fontSize: 11, color: "#94a3b8", fontStyle: "italic" }}>"{r.observacion}"</div>}
                <button style={{ background: "#0f172a", border: "1px solid #334155", color: "#94a3b8", borderRadius: 8, padding: "8px 12px", fontSize: 11, cursor: "pointer", fontFamily: "inherit", width: "100%" }}
                  onClick={() => descargar(f.orden)} disabled={generando === f.orden}>
                  {generando === f.orden ? "Generando..." : "⬇ PDF esta factura"}
                </button>
              </>)}
              {!r && <div style={{ fontSize: 11, color: "#475569", fontStyle: "italic" }}>El conductor aún no ha completado esta factura</div>}
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ── ADMIN: VISTA GENERAL ──────────────────────────────────
function VistaAdmin({ onSalir }) {
  const [facturas, setFacturas] = useState([]);
  const [rendicionesMap, setRendicionesMap] = useState({});
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState("");
  const [cargando, setCargando] = useState(false);
  const [detallePatente, setDetallePatente] = useState(null);
  const [loading, setLoading] = useState(true);
  const fileRef = useRef();

  const cargarDatos = useCallback(async () => {
    const hoy = new Date().toISOString().slice(0, 10);
    const { data: fs } = await supabase.from("facturas").select("*").eq("fecha", hoy);
    const { data: rs } = await supabase.from("rendiciones").select("*");
    setFacturas(fs || []);
    const map = {};
    (rs || []).forEach((r) => {
      if (!map[r.patente]) map[r.patente] = {};
      map[r.patente][r.orden] = r;
    });
    setRendicionesMap(map);
    setLoading(false);
  }, []);

  useEffect(() => {
    cargarDatos();
    const sub = supabase.channel("admin-global")
      .on("postgres_changes", { event: "*", schema: "public", table: "rendiciones" }, () => cargarDatos())
      .subscribe();
    return () => supabase.removeChannel(sub);
  }, [cargarDatos]);

  const procesar = (file) => {
    setError("");
    if (!file.name.match(/\.(xlsx|xlsm|xls)$/i)) { setError("Debe ser .xlsx / .xlsm / .xls"); return; }
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const sheet = wb.Sheets["PdE"];
        if (!sheet) { setError("No se encontró la hoja 'PdE'."); return; }
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        const agrupado = {};
        for (const r of rows) {
          const orden   = String(r["Código de Orden"] || "").trim();
          const patente = String(r["Código del Vehículo"] || "").trim().toUpperCase();
          if (!orden || !patente) continue;
          if (!agrupado[orden]) {
            agrupado[orden] = { orden, patente, cliente: String(r["Nombre Cliente"] || r["Conductor"] || "").trim(), monto: 0, fecha: new Date().toISOString().slice(0, 10) };
          }
          agrupado[orden].monto += parseFloat(r["Unidades 3"]) || 0;
        }
        const parsed = Object.values(agrupado);
        if (!parsed.length) { setError("No se encontraron filas válidas en PdE."); return; }

        setCargando(true);
        // Upsert en Supabase (reemplaza si ya existe la orden)
        const { error: err } = await supabase.from("facturas").upsert(parsed, { onConflict: "orden" });
        if (err) { setError("Error al guardar: " + err.message); setCargando(false); return; }
        await cargarDatos();
        setCargando(false);
      } catch (err) { setError("Error: " + err.message); }
    };
    reader.readAsArrayBuffer(file);
  };

  if (loading) return <Spinner />;

  if (detallePatente) {
    const facturasPatente = facturas.filter((f) => f.patente === detallePatente);
    return (
      <AdminDetallePatente
        patente={detallePatente}
        facturas={facturasPatente}
        onVolver={() => setDetallePatente(null)}
      />
    );
  }

  const patentes = [...new Set(facturas.map((f) => f.patente))].sort();

  return (
    <div style={S.root}>
      <div style={S.header}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#f97316", letterSpacing: "0.12em", marginBottom: 2 }}>PANEL ADMIN</div>
            <div style={{ fontSize: 18, fontWeight: 800, color: "#f1f5f9" }}>{patentes.length > 0 ? "Gestión de Rutas" : "Carga de Preliquidación"}</div>
          </div>
          <button style={S.salirBtn} onClick={onSalir}>‹ Inicio</button>
        </div>
      </div>

      <div style={{ padding: "16px 16px", display: "flex", flexDirection: "column", gap: 12 }}>
        {/* Dropzone — siempre visible pero compacto si ya hay datos */}
        {patentes.length === 0
          ? <div style={{ ...S.dropzone, ...(dragging ? S.dropzoneActive : {}) }}
              onClick={() => fileRef.current.click()}
              onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
              onDragLeave={() => setDragging(false)}
              onDrop={(e) => { e.preventDefault(); setDragging(false); procesar(e.dataTransfer.files[0]); }}>
              <span style={{ fontSize: 32 }}>📊</span>
              <div style={{ fontSize: 14, fontWeight: 700, color: "#f1f5f9" }}>Subir preliquidación</div>
              <div style={{ fontSize: 12, color: "#475569" }}>Hoja: PdE · .xlsx / .xlsm</div>
              <input ref={fileRef} type="file" accept=".xlsx,.xlsm,.xls" style={{ display: "none" }} onChange={(e) => procesar(e.target.files[0])} />
            </div>
          : <button style={{ ...S.salirBtn, display: "flex", alignItems: "center", gap: 6 }} onClick={() => fileRef.current.click()} disabled={cargando}>
              <input ref={fileRef} type="file" accept=".xlsx,.xlsm,.xls" style={{ display: "none" }} onChange={(e) => procesar(e.target.files[0])} />
              {cargando ? "⏳ Cargando..." : "🔄 Reemplazar Excel"}
            </button>
        }

        {error && <div style={S.errorBox}>{error}</div>}
        {cargando && <div style={{ background: "#1e293b", borderRadius: 10, padding: "10px 14px", fontSize: 13, color: "#94a3b8" }}>⏳ Subiendo facturas a Supabase...</div>}

        {patentes.length > 0 && (<>
          <div style={{ fontSize: 11, fontWeight: 700, color: "#64748b", letterSpacing: "0.08em", textTransform: "uppercase" }}>
            Vehículos en ruta · {new Date().toLocaleDateString("es-CL", { day: "2-digit", month: "short" })}
          </div>
          {patentes.map((p) => {
            const fs = facturas.filter((f) => f.patente === p);
            const regs = rendicionesMap[p] || {};
            const completadas = fs.filter((f) => regs[f.orden]).length;
            const enviado = Object.values(regs).some((r) => r.enviado);
            return (
              <button key={p} style={{ ...S.card, justifyContent: "space-between" }} onClick={() => setDetallePatente(p)}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <div style={{ width: 10, height: 10, borderRadius: "50%", flexShrink: 0, background: enviado ? "#22c55e" : completadas > 0 ? "#f97316" : "#475569" }} />
                  <div>
                    <div style={{ fontSize: 16, fontWeight: 800, color: "#f1f5f9", letterSpacing: "0.08em" }}>{p}</div>
                    <div style={{ fontSize: 11, color: "#64748b", marginTop: 1 }}>
                      {enviado ? "✓ Rendición enviada" : completadas > 0 ? `${completadas}/${fs.length} completadas` : "Sin completar"}
                    </div>
                  </div>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <div style={{ textAlign: "right" }}>
                    <div style={{ fontSize: 12, fontWeight: 700, color: "#f97316" }}>{fmt(fs.reduce((a, f) => a + f.monto, 0))}</div>
                    <div style={{ fontSize: 10, color: "#64748b" }}>{fs.length} facturas</div>
                  </div>
                  <span style={{ fontSize: 18, color: "#475569" }}>›</span>
                </div>
              </button>
            );
          })}
        </>)}
      </div>
    </div>
  );
}

// ── CONDUCTOR: SELECCIÓN PATENTE ──────────────────────────
function VistaPatente({ onSelect, onIrHome }) {
  const [patentes, setPatentes] = useState([]);
  const [search, setSearch]     = useState("");
  const [loading, setLoading]   = useState(true);

  useEffect(() => {
    const hoy = new Date().toISOString().slice(0, 10);
    supabase.from("facturas").select("patente").eq("fecha", hoy).then(({ data }) => {
      setPatentes([...new Set((data || []).map((r) => r.patente))].sort());
      setLoading(false);
    });
  }, []);

  const filtradas = patentes.filter((p) => p.includes(search.toUpperCase()));

  if (loading) return <Spinner />;

  return (
    <div style={S.root}>
      <div style={S.header}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
          <div style={{ fontSize: 10, fontWeight: 700, color: "#f97316", letterSpacing: "0.12em" }}>RENDICION DE RUTA</div>
          <button style={S.salirBtn} onClick={onIrHome}>‹ Inicio</button>
        </div>
        <div style={{ fontSize: 22, fontWeight: 800, color: "#f1f5f9" }}>¿Cuál es tu patente?</div>
        <div style={{ fontSize: 13, color: "#64748b", marginTop: 2 }}>Selecciona tu vehículo</div>
      </div>
      {patentes.length === 0
        ? <div style={{ padding: 32, textAlign: "center" }}>
            <div style={{ fontSize: 40, marginBottom: 12 }}>📭</div>
            <div style={{ fontSize: 16, fontWeight: 700, color: "#f1f5f9" }}>Sin rutas cargadas</div>
            <div style={{ fontSize: 13, color: "#64748b", marginTop: 6 }}>El administrador aún no ha cargado el archivo de hoy.</div>
          </div>
        : <>
            <div style={{ padding: "12px 16px 0" }}>
              <div style={S.searchWrap}>
                <span style={{ fontSize: 15 }}>🔍</span>
                <input style={S.searchInput} placeholder="Buscar patente..." value={search} onChange={(e) => setSearch(e.target.value)} />
              </div>
            </div>
            <div style={{ padding: "8px 16px", display: "flex", flexDirection: "column", gap: 8 }}>
              {filtradas.map((p) => (
                <button key={p} style={S.patenteBtn} onClick={() => onSelect(p)}>
                  <div style={{ fontSize: 20, fontWeight: 900, color: "#f1f5f9", letterSpacing: "0.1em" }}>{p}</div>
                  <span style={{ fontSize: 22, color: "#475569" }}>›</span>
                </button>
              ))}
              {!filtradas.length && <div style={{ textAlign: "center", color: "#475569", fontSize: 14, padding: 24 }}>No se encontró</div>}
            </div>
          </>
      }
    </div>
  );
}

// ── CONDUCTOR: FACTURAS ───────────────────────────────────
function VistaFacturas({ patente, onVolver, onIrHome }) {
  const [facturas, setFacturas]   = useState([]);
  const [registros, setRegistros] = useState({});
  const [activa, setActiva]       = useState(null);
  const [enviado, setEnviado]     = useState(false);
  const [loading, setLoading]     = useState(true);

  useEffect(() => {
    const hoy = new Date().toISOString().slice(0, 10);
    Promise.all([
      supabase.from("facturas").select("*").eq("patente", patente).eq("fecha", hoy),
      supabase.from("rendiciones").select("*").eq("patente", patente),
    ]).then(([{ data: fs }, { data: rs }]) => {
      setFacturas(fs || []);
      const map = {};
      (rs || []).forEach((r) => { map[r.orden] = r; });
      setRegistros(map);
      setLoading(false);
    });
  }, [patente]);

  const guardarFactura = async (form) => {
    let foto_url = registros[activa.orden]?.foto_url || null;

    // Subir foto si hay una nueva
    if (form.fotoFile) {
      const ext = form.fotoFile.name.split(".").pop();
      const path = `${patente}/${activa.orden}_${Date.now()}.${ext}`;
      const { data: upData, error: upErr } = await supabase.storage.from("evidencias").upload(path, form.fotoFile, { upsert: true });
      if (!upErr) {
        const { data: urlData } = supabase.storage.from("evidencias").getPublicUrl(upData.path);
        foto_url = urlData.publicUrl;
      }
    }

    const payload = {
      orden: activa.orden,
      patente,
      tipo: form.tipo,
      monto_cobrado: parseFloat(form.monto_cobrado) || 0,
      monto_rechazado: parseFloat(form.monto_rechazado) || 0,
      observacion: form.observacion || "",
      foto_url,
      enviado: false,
    };

    await supabase.from("rendiciones").upsert(payload, { onConflict: "orden" });
    setRegistros((p) => ({ ...p, [activa.orden]: payload }));
    setActiva(null);
  };

  const handleEnviar = async () => {
    await supabase.from("rendiciones").update({ enviado: true }).eq("patente", patente);
    setEnviado(true);
  };

  const getStatus = (id) => {
    const r = registros[id];
    if (!r) return "pendiente";
    return r.tipo === "rechazado" ? "rechazado" : "completo";
  };

  const completadas = Object.keys(registros).length;
  const total = facturas.length;
  const progreso = total ? Math.round((completadas / total) * 100) : 0;
  const totalCobrado = Object.values(registros).reduce((acc, r) => r.tipo !== "rechazado" ? acc + (parseFloat(r.monto_cobrado) || 0) : acc, 0);
  const totalRuta = facturas.reduce((a, f) => a + f.monto, 0);

  if (loading) return <Spinner />;

  if (enviado) return (
    <div style={{ background: "#0f172a", minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 24, fontFamily: "'DM Sans','Helvetica Neue',sans-serif" }}>
      <div style={{ textAlign: "center", width: "100%", maxWidth: 340 }}>
        <div style={{ width: 80, height: 80, background: "#22c55e", borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 36, margin: "0 auto 24px", color: "#fff" }}>✓</div>
        <div style={{ fontSize: 24, fontWeight: 800, color: "#f1f5f9", marginBottom: 8 }}>Rendición enviada</div>
        <div style={{ fontSize: 14, color: "#64748b", lineHeight: 1.6, marginBottom: 32 }}>El liquidador ya tiene tu información. Puedes acercarte a bodega.</div>
        <div style={{ display: "flex", background: "#1e293b", borderRadius: 16, padding: "16px 0" }}>
          <div style={S.stat}><span style={S.statVal}>{patente}</span><span style={S.statLbl}>patente</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{completadas}/{total}</span><span style={S.statLbl}>facturas</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{fmt(totalCobrado)}</span><span style={S.statLbl}>cobrado</span></div>
        </div>
      </div>
    </div>
  );

  return (
    <div style={S.root}>
      <div style={S.header}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
          <div>
            <div style={{ display: "flex", gap: 12, marginBottom: 4 }}>
              <button style={S.backBtn} onClick={onVolver}>‹ Cambiar patente</button>
              <button style={S.backBtn} onClick={onIrHome}>Inicio</button>
            </div>
            <div style={{ fontSize: 22, fontWeight: 800, color: "#f1f5f9", letterSpacing: "0.06em" }}>{patente}</div>
            <div style={{ fontSize: 12, color: "#475569", marginTop: 2 }}>{new Date().toLocaleDateString("es-CL", { day: "2-digit", month: "short", year: "numeric" })}</div>
          </div>
          <div style={{ position: "relative", width: 56, height: 56 }}>
            <svg width="56" height="56" viewBox="0 0 56 56">
              <circle cx="28" cy="28" r="23" fill="none" stroke="#1e293b" strokeWidth="4" />
              <circle cx="28" cy="28" r="23" fill="none" stroke={progreso === 100 ? "#22c55e" : "#f97316"} strokeWidth="4"
                strokeDasharray={`${2 * Math.PI * 23}`} strokeDashoffset={`${2 * Math.PI * 23 * (1 - progreso / 100)}`}
                strokeLinecap="round" transform="rotate(-90 28 28)" style={{ transition: "stroke-dashoffset 0.4s" }} />
            </svg>
            <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700, color: "#f1f5f9" }}>{progreso}%</div>
          </div>
        </div>
        <div style={{ ...S.statsRow, marginTop: 12 }}>
          <div style={S.stat}><span style={S.statVal}>{completadas}/{total}</span><span style={S.statLbl}>facturas</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{fmt(totalCobrado)}</span><span style={S.statLbl}>cobrado</span></div>
          <div style={S.statDiv} />
          <div style={S.stat}><span style={S.statVal}>{fmt(totalRuta - totalCobrado)}</span><span style={S.statLbl}>pendiente</span></div>
        </div>
      </div>

      <div style={{ padding: "12px 16px", display: "flex", flexDirection: "column", gap: 8 }}>
        {facturas.map((f) => {
          const st = getStatus(f.orden);
          const r  = registros[f.orden];
          return (
            <button key={f.orden} style={S.card} onClick={() => setActiva(f)}>
              <div style={{ width: 10, height: 10, borderRadius: "50%", background: DOT[st], flexShrink: 0 }} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 11, color: "#64748b", letterSpacing: "0.08em", marginBottom: 2 }}>{f.orden}</div>
                {f.cliente && <div style={{ fontSize: 13, fontWeight: 600, color: "#f1f5f9", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{f.cliente}</div>}
                {r && <div style={{ marginTop: 3 }}><TipoBadge tipo={r.tipo} /></div>}
              </div>
              <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 4, flexShrink: 0 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: "#f97316" }}>{fmt(f.monto)}</div>
                <div style={{ fontSize: 18, color: "#475569" }}>›</div>
              </div>
            </button>
          );
        })}
      </div>

      {completadas === total && total > 0 && (
        <div style={{ position: "fixed", bottom: 0, left: 0, right: 0, padding: "16px 20px", background: "linear-gradient(to top, #0f172a 80%, transparent)" }}>
          <button style={S.guardarBtn} onClick={handleEnviar}>Enviar rendición al liquidador ✓</button>
        </div>
      )}

      {activa && (
        <ModalFactura factura={activa} registro={registros[activa.orden]}
          onGuardar={guardarFactura} onCerrar={() => setActiva(null)} />
      )}
    </div>
  );
}

// ── ROOT ──────────────────────────────────────────────────
export default function App() {
  const [mode, setMode]                   = useState("home");
  const [patente, setPatente]             = useState(null);
  const [conductorStep, setConductorStep] = useState("patente");
  const [adminTaps, setAdminTaps]         = useState(0);

  if (mode === "admin") return <VistaAdmin onSalir={() => setMode("home")} />;

  if (mode === "conductor") {
    if (conductorStep === "patente") return (
      <VistaPatente onSelect={(p) => { setPatente(p); setConductorStep("facturas"); }} onIrHome={() => setMode("home")} />
    );
    return (
      <VistaFacturas patente={patente} onVolver={() => setConductorStep("patente")} onIrHome={() => setMode("home")} />
    );
  }

  return (
    <div style={{ background: "#0f172a", minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 24, fontFamily: "'DM Sans','Helvetica Neue',sans-serif" }}>
      <div style={{ textAlign: "center", width: "100%", maxWidth: 320 }}>
        <div style={{ marginBottom: 32 }} onClick={() => { const n = adminTaps + 1; setAdminTaps(n); if (n >= 5) { setAdminTaps(0); setMode("admin"); } }}>
          <div style={S.homeLogo}>RT</div>
        </div>
        <div style={{ fontSize: 26, fontWeight: 900, color: "#f1f5f9", marginBottom: 6 }}>Rendición de Ruta</div>
        <div style={{ fontSize: 13, color: "#64748b", marginBottom: 48, lineHeight: 1.6 }}>
          PepsiCo · Rocktruck{"\n"}
          {new Date().toLocaleDateString("es-CL", { weekday: "long", day: "numeric", month: "long" })}
        </div>
        <button style={S.homeConductorBtn} onClick={() => { setConductorStep("patente"); setMode("conductor"); }}>
          <span style={{ fontSize: 28 }}>🚛</span>
          <div style={{ textAlign: "left" }}>
            <div style={{ fontSize: 16, fontWeight: 800 }}>Soy conductor</div>
            <div style={{ fontSize: 12, color: "rgba(255,255,255,0.6)", marginTop: 2 }}>Ingresar mi rendición</div>
          </div>
        </button>
        <div style={{ marginTop: 32, fontSize: 11, color: "#334155" }}>Admin: toca el logo 5 veces</div>
      </div>
    </div>
  );
}

// ── ESTILOS ───────────────────────────────────────────────
const S = {
  root:        { background: "#0f172a", minHeight: "100vh", fontFamily: "'DM Sans','Helvetica Neue',sans-serif", color: "#f1f5f9", paddingBottom: 120 },
  header:      { background: "#0f172a", borderBottom: "1px solid #1e293b", padding: "20px 20px 16px", position: "sticky", top: 0, zIndex: 10 },
  homeLogo:    { width: 80, height: 80, background: "#f97316", borderRadius: 20, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28, fontWeight: 900, color: "#fff", margin: "0 auto", letterSpacing: "0.05em", cursor: "pointer", userSelect: "none" },
  homeConductorBtn: { width: "100%", background: "#f97316", border: "none", borderRadius: 16, padding: "20px 24px", display: "flex", alignItems: "center", gap: 16, cursor: "pointer", color: "#fff", fontFamily: "inherit" },
  salirBtn:    { background: "#1e293b", border: "1px solid #334155", color: "#94a3b8", borderRadius: 8, padding: "6px 14px", fontSize: 12, cursor: "pointer", fontFamily: "inherit" },
  backBtn:     { background: "none", border: "none", color: "#64748b", fontSize: 12, cursor: "pointer", padding: 0, fontFamily: "inherit" },
  dropzone:    { border: "2px dashed #334155", borderRadius: 16, padding: "28px 24px", cursor: "pointer", transition: "all 0.2s", display: "flex", flexDirection: "column", alignItems: "center", gap: 8, textAlign: "center" },
  dropzoneActive: { borderColor: "#f97316", background: "#1e293b" },
  errorBox:    { background: "#7f1d1d", borderRadius: 10, padding: "10px 14px", fontSize: 13, color: "#fca5a5" },
  searchWrap:  { display: "flex", alignItems: "center", gap: 10, background: "#1e293b", borderRadius: 12, padding: "0 14px", marginBottom: 4 },
  searchInput: { flex: 1, background: "transparent", border: "none", outline: "none", color: "#f1f5f9", fontSize: 15, padding: "13px 0", fontFamily: "inherit" },
  patenteBtn:  { background: "#1e293b", border: "1px solid #334155", borderRadius: 14, padding: "16px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", cursor: "pointer", width: "100%", textAlign: "left" },
  statsRow:    { display: "flex" },
  stat:        { flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 2, background: "#1e293b", padding: "10px 0", borderRadius: 12 },
  statDiv:     { width: 1, background: "#334155", alignSelf: "stretch" },
  statVal:     { fontSize: 13, fontWeight: 700, color: "#f1f5f9" },
  statLbl:     { fontSize: 10, color: "#64748b", letterSpacing: "0.05em" },
  card:        { background: "#1e293b", border: "1px solid #334155", borderRadius: 14, padding: 14, display: "flex", alignItems: "center", gap: 12, cursor: "pointer", textAlign: "left", width: "100%" },
  miniStat:    { background: "#0f172a", borderRadius: 8, padding: "6px 10px", display: "flex", flexDirection: "column", gap: 2 },
  guardarBtn:  { width: "100%", background: "#f97316", color: "#fff", border: "none", borderRadius: 14, padding: 16, fontSize: 15, fontWeight: 700, cursor: "pointer", fontFamily: "inherit", transition: "opacity 0.2s" },
  overlay:     { position: "fixed", inset: 0, background: "rgba(0,0,0,0.75)", zIndex: 100, display: "flex", alignItems: "flex-end" },
  modal:       { background: "#1e293b", borderRadius: "20px 20px 0 0", padding: "12px 20px 40px", width: "100%", maxHeight: "90vh", overflowY: "auto" },
  handle:      { width: 40, height: 4, background: "#334155", borderRadius: 2, margin: "0 auto 20px" },
  label:       { fontSize: 11, fontWeight: 700, letterSpacing: "0.08em", color: "#64748b", marginBottom: 8, marginTop: 16, textTransform: "uppercase" },
  tipoBtn:     { border: "1.5px solid", borderRadius: 12, padding: "12px 10px", display: "flex", flexDirection: "column", alignItems: "center", gap: 4, cursor: "pointer", fontFamily: "inherit" },
  inputRow:    { display: "flex", alignItems: "center", background: "#0f172a", border: "1.5px solid #334155", borderRadius: 12, padding: "0 14px" },
  input:       { flex: 1, background: "transparent", border: "none", outline: "none", color: "#f1f5f9", fontSize: 18, fontWeight: 700, padding: "14px 0", fontFamily: "inherit" },
  textarea:    { width: "100%", background: "#0f172a", border: "1.5px solid #334155", borderRadius: 12, padding: 14, color: "#f1f5f9", fontSize: 14, fontFamily: "inherit", resize: "none", minHeight: 80, outline: "none", boxSizing: "border-box" },
  fotoBtn:     { width: "100%", background: "#0f172a", border: "1.5px dashed #334155", borderRadius: 12, padding: 20, display: "flex", flexDirection: "column", alignItems: "center", gap: 8, cursor: "pointer", fontFamily: "inherit" },
  fotoChange:  { position: "absolute", bottom: 8, right: 8, background: "rgba(0,0,0,0.7)", color: "#fff", border: "none", borderRadius: 8, padding: "6px 12px", fontSize: 12, cursor: "pointer", fontFamily: "inherit" },
};
