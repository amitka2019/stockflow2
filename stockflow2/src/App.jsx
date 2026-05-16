import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";

const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);
const fmtDate = (d) => d ? new Date(d).toLocaleDateString("en-IN", { day: "2-digit", month: "short", year: "numeric" }) : "—";
const UNITS = ["Kg", "Grams", "Liters", "Ml", "Pieces", "Packets", "Boxes", "Bundles", "Dozens"];

const SAMPLE_INV = [
  { id: uid(), name: "Amla Powder", unit: "Kg", currentStock: 45, reorderLevel: 20 },
  { id: uid(), name: "Reetha Powder", unit: "Kg", currentStock: 8, reorderLevel: 15 },
  { id: uid(), name: "Shikakai Powder", unit: "Kg", currentStock: 30, reorderLevel: 10 },
  { id: uid(), name: "Neem Powder", unit: "Kg", currentStock: 5, reorderLevel: 10 },
  { id: uid(), name: "Henna Powder", unit: "Kg", currentStock: 60, reorderLevel: 25 },
  { id: uid(), name: "Tulsi Powder", unit: "Kg", currentStock: 12, reorderLevel: 12 },
  { id: uid(), name: "Triphala Powder", unit: "Kg", currentStock: 20, reorderLevel: 10 },
  { id: uid(), name: "Multani Mitti", unit: "Kg", currentStock: 3, reorderLevel: 15 },
];
const SAMPLE_VEN = [
  { id: uid(), name: "Nature Herbs Co.", phone: "919876543210" },
  { id: uid(), name: "Green Earth Suppliers", phone: "919988776655" },
];

// ── Primitives ─────────────────────────────────────────────────────────────
const S = {
  card: { background: "#fff", borderRadius: "12px", border: "1px solid #e8e3db", padding: "20px" },
  input: { width: "100%", padding: "9px 12px", border: "1px solid #e0dbd3", borderRadius: "8px", fontSize: "14px", outline: "none", boxSizing: "border-box", background: "#fff", color: "#1a1a1a", fontFamily: "inherit" },
  label: { display: "block", fontSize: "12px", fontWeight: "600", color: "#6b6155", marginBottom: "6px", textTransform: "uppercase", letterSpacing: "0.04em" },
};

function btn(v = "primary", sm = false) {
  const base = { padding: sm ? "6px 13px" : "9px 18px", borderRadius: "8px", fontSize: sm ? "13px" : "14px", fontWeight: "500", cursor: "pointer", border: "none", fontFamily: "inherit", transition: "opacity .15s" };
  const vars = {
    primary: { background: "#c17c2a", color: "#fff" },
    secondary: { background: "#f5f0e8", color: "#6b3a1f", border: "1px solid #e0d5c5" },
    ghost: { background: "transparent", color: "#6b6155", border: "1px solid #e0dbd3" },
    danger: { background: "#fef2f2", color: "#dc2626", border: "1px solid #fecaca" },
    wa: { background: "#25d366", color: "#fff" },
    blue: { background: "#eff6ff", color: "#1d4ed8", border: "1px solid #bfdbfe" },
  };
  return { ...base, ...(vars[v] || vars.primary) };
}

// ── Status helpers ──────────────────────────────────────────────────────────
const ORDER_STATUS = {
  ORDERED:    { bg: "#fef9ec", color: "#92400e", dot: "#d97706", label: "Ordered" },
  DISPATCHED: { bg: "#eff6ff", color: "#1e3a8a", dot: "#3b82f6", label: "Dispatched" },
  DELIVERED:  { bg: "#f0fdf4", color: "#14532d", dot: "#16a34a", label: "Delivered" },
};

function StatusBadge({ status }) {
  const c = ORDER_STATUS[status] || {};
  return (
    <span style={{ display: "inline-flex", alignItems: "center", gap: "5px", padding: "3px 10px", borderRadius: "999px", fontSize: "12px", fontWeight: "500", background: c.bg, color: c.color }}>
      <span style={{ width: 6, height: 6, borderRadius: "50%", background: c.dot, flexShrink: 0 }} />
      {c.label}
    </span>
  );
}

function StockStatus({ current, reorder }) {
  const r = reorder > 0 ? current / reorder : 1;
  if (current <= 0)  return <span style={{ color: "#dc2626", fontSize: "12px", fontWeight: "600" }}>⊘ Out of Stock</span>;
  if (r < 0.5)       return <span style={{ color: "#dc2626", fontSize: "12px", fontWeight: "500" }}>● Critical</span>;
  if (r <= 1)        return <span style={{ color: "#c17c2a", fontSize: "12px", fontWeight: "500" }}>● Low Stock</span>;
  return               <span style={{ color: "#16a34a", fontSize: "12px", fontWeight: "500" }}>● In Stock</span>;
}

// ── Shared UI ───────────────────────────────────────────────────────────────
function Modal({ title, onClose, children, wide = false }) {
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(26,18,8,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: "20px" }}
      onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "#fff", borderRadius: "16px", width: "100%", maxWidth: wide ? 700 : 480, maxHeight: "92vh", overflowY: "auto", boxShadow: "0 32px 80px rgba(0,0,0,.22)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "22px 24px 0" }}>
          <h2 style={{ margin: 0, fontSize: "17px", fontWeight: "600", color: "#1a1208" }}>{title}</h2>
          <button onClick={onClose} style={{ background: "#f5f0e8", border: "none", width: 30, height: 30, borderRadius: "50%", cursor: "pointer", fontSize: "16px", color: "#7a6a5a", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
        </div>
        <div style={{ padding: "20px 24px 24px" }}>{children}</div>
      </div>
    </div>
  );
}

function Stat({ label: l, value, icon, accent = "#c17c2a" }) {
  return (
    <div style={{ ...S.card, display: "flex", alignItems: "center", gap: 14 }}>
      <div style={{ width: 44, height: 44, borderRadius: 10, background: accent + "18", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, flexShrink: 0 }}>{icon}</div>
      <div>
        <div style={{ fontSize: 26, fontWeight: "700", color: "#1a1208", lineHeight: 1.1 }}>{value}</div>
        <div style={{ fontSize: 12, color: "#9a8a7a", marginTop: 3 }}>{l}</div>
      </div>
    </div>
  );
}

function Toast({ msg, type }) {
  const bg = type === "error" ? "#dc2626" : type === "warn" ? "#d97706" : "#16a34a";
  return (
    <div style={{ position: "fixed", bottom: 24, right: 24, background: bg, color: "#fff", padding: "12px 20px", borderRadius: 10, fontSize: "14px", fontWeight: "500", zIndex: 2000, boxShadow: "0 8px 32px rgba(0,0,0,.2)" }}>
      {type === "error" ? "✕ " : "✓ "}{msg}
    </div>
  );
}

// ── SKU Modal ───────────────────────────────────────────────────────────────
function SKUModal({ sku, onClose, onSave, onDelete }) {
  const [f, setF] = useState(sku ? { ...sku } : { name: "", unit: "Kg", currentStock: "", reorderLevel: "" });
  const set = k => e => setF(p => ({ ...p, [k]: e.target.value }));
  const save = () => {
    if (!f.name.trim()) return alert("SKU name is required.");
    onSave({ ...f, currentStock: Number(f.currentStock) || 0, reorderLevel: Number(f.reorderLevel) || 0 });
  };
  return (
    <Modal title={sku ? "Edit SKU" : "Add New SKU"} onClose={onClose}>
      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        <div><span style={S.label}>SKU Name</span><input style={S.input} value={f.name} onChange={set("name")} placeholder="e.g. Amla Powder" /></div>
        <div>
          <span style={S.label}>Unit</span>
          <select style={S.input} value={f.unit} onChange={set("unit")}>{UNITS.map(u => <option key={u}>{u}</option>)}</select>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          <div><span style={S.label}>Current Stock</span><input style={S.input} type="number" value={f.currentStock} onChange={set("currentStock")} placeholder="0" /></div>
          <div><span style={S.label}>Reorder Level</span><input style={S.input} type="number" value={f.reorderLevel} onChange={set("reorderLevel")} placeholder="0" /></div>
        </div>
        <div style={{ display: "flex", gap: 8, marginTop: 6 }}>
          {onDelete && <button style={{ ...btn("danger"), marginRight: "auto" }} onClick={() => { if (confirm("Delete this SKU?")) onDelete(sku.id); }}>Delete</button>}
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          <button style={btn("primary")} onClick={save}>{sku ? "Save Changes" : "Add SKU"}</button>
        </div>
      </div>
    </Modal>
  );
}

// ── Vendor Modal ─────────────────────────────────────────────────────────────
function VendorModal({ vendor, onClose, onSave, onDelete }) {
  const [f, setF] = useState(vendor ? { ...vendor } : { name: "", phone: "" });
  const set = k => e => setF(p => ({ ...p, [k]: e.target.value }));
  const save = () => {
    if (!f.name.trim()) return alert("Vendor name is required.");
    if (!f.phone.trim()) return alert("Phone number is required.");
    onSave(f);
  };
  return (
    <Modal title={vendor ? "Edit Vendor" : "Add Vendor"} onClose={onClose}>
      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        <div><span style={S.label}>Vendor / Company Name</span><input style={S.input} value={f.name} onChange={set("name")} placeholder="e.g. Nature Herbs Co." /></div>
        <div>
          <span style={S.label}>Phone Number (with country code, no +)</span>
          <input style={S.input} value={f.phone} onChange={set("phone")} placeholder="e.g. 919876543210" />
          <div style={{ fontSize: 12, color: "#9a8a7a", marginTop: 5 }}>Include country code without + (India: 91, US: 1)</div>
        </div>
        <div style={{ display: "flex", gap: 8, marginTop: 6 }}>
          {onDelete && <button style={{ ...btn("danger"), marginRight: "auto" }} onClick={() => { if (confirm("Delete this vendor?")) onDelete(vendor.id); }}>Delete</button>}
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          <button style={btn("primary")} onClick={save}>{vendor ? "Save Changes" : "Add Vendor"}</button>
        </div>
      </div>
    </Modal>
  );
}

// ── New Order Modal ─────────────────────────────────────────────────────────
function NewOrderModal({ vendors, inventory, onClose, onSave }) {
  const [vendorId, setVendorId] = useState(vendors[0]?.id || "");
  const [items, setItems] = useState([{ skuId: "", quantity: "" }]);
  const [notes, setNotes] = useState("");
  const getSKU = id => inventory.find(s => s.id === id);

  const updateItem = (i, k, v) => {
    const next = items.map((it, idx) => idx === i ? { ...it, [k]: v } : it);
    setItems(next);
  };

  const save = () => {
    if (!vendorId) return alert("Please select a vendor.");
    const valid = items.filter(it => it.skuId && Number(it.quantity) > 0);
    if (!valid.length) return alert("Add at least one item with a quantity.");
    const vendor = vendors.find(v => v.id === vendorId);
    onSave({
      vendorId, vendorName: vendor?.name || "",
      items: valid.map(it => { const s = getSKU(it.skuId); return { skuId: it.skuId, skuName: s?.name || "", unit: s?.unit || "", quantity: Number(it.quantity) }; }),
      notes,
    });
  };

  const waPreview = () => {
    const vendor = vendors.find(v => v.id === vendorId);
    if (!vendor?.phone) return null;
    const valid = items.filter(it => it.skuId && Number(it.quantity) > 0);
    if (!valid.length) return null;
    const lines = valid.map(it => { const s = getSKU(it.skuId); return `• ${s?.name || "?"}: ${it.quantity} ${s?.unit || ""}`; }).join("\n");
    const msg = `Hello ${vendor.name},\n\nWe would like to place an order:\n\n${lines}\n\nKindly confirm availability and pricing. Thank you!`;
    return `https://wa.me/${vendor.phone.replace(/\D/g, "")}?text=${encodeURIComponent(msg)}`;
  };

  return (
    <Modal title="Punch New Order" onClose={onClose} wide>
      <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
        <div>
          <span style={S.label}>Vendor</span>
          <select style={S.input} value={vendorId} onChange={e => setVendorId(e.target.value)}>
            <option value="">— Select Vendor —</option>
            {vendors.map(v => <option key={v.id} value={v.id}>{v.name} · +{v.phone}</option>)}
          </select>
        </div>

        <div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <span style={S.label}>Order Items</span>
            <button style={btn("ghost", true)} onClick={() => setItems([...items, { skuId: "", quantity: "" }])}>+ Add Item</button>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {items.map((it, i) => {
              const sku = getSKU(it.skuId);
              return (
                <div key={i} style={{ display: "grid", gridTemplateColumns: "1fr 110px 36px", gap: 8, alignItems: "center" }}>
                  <select style={S.input} value={it.skuId} onChange={e => updateItem(i, "skuId", e.target.value)}>
                    <option value="">— Select SKU —</option>
                    {inventory.map(s => <option key={s.id} value={s.id}>{s.name} ({s.unit}) · Stock: {s.currentStock}</option>)}
                  </select>
                  <input style={{ ...S.input, textAlign: "center" }} type="number" min="0" placeholder={sku ? sku.unit : "Qty"} value={it.quantity}
                    onChange={e => updateItem(i, "quantity", e.target.value)} />
                  <button onClick={() => setItems(items.filter((_, idx) => idx !== i))}
                    style={{ background: "#fee2e2", border: "none", borderRadius: 6, height: 36, cursor: "pointer", color: "#dc2626", fontSize: 16, display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
                </div>
              );
            })}
          </div>
        </div>

        <div>
          <span style={S.label}>Notes (optional)</span>
          <textarea style={{ ...S.input, height: 64, resize: "none" }} value={notes} onChange={e => setNotes(e.target.value)} placeholder="Special instructions, packaging notes…" />
        </div>

        <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", flexWrap: "wrap" }}>
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          {waPreview() && (
            <a href={waPreview()} target="_blank" rel="noopener noreferrer"
              style={{ ...btn("wa"), textDecoration: "none", display: "inline-flex", alignItems: "center", gap: 6 }}>
              <svg width="14" height="14" viewBox="0 0 24 24" fill="white"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"/></svg>
              Preview on WhatsApp
            </a>
          )}
          <button style={btn("primary")} onClick={save}>🗒 Punch Order</button>
        </div>
      </div>
    </Modal>
  );
}

// ── Update Order Modal ──────────────────────────────────────────────────────
function UpdateOrderModal({ order, onClose, onSave }) {
  const [status, setStatus] = useState(order.status);
  const [tracking, setTracking] = useState(order.trackingNumber || "");
  const [courier, setCourier] = useState(order.courier || "");
  const [dispDate, setDispDate] = useState(order.dispatchedAt ? order.dispatchedAt.slice(0, 10) : "");
  const [expDate, setExpDate] = useState(order.expectedDelivery ? order.expectedDelivery.slice(0, 10) : "");
  const [delDate, setDelDate] = useState(order.deliveredAt ? order.deliveredAt.slice(0, 10) : "");

  const save = () => onSave({
    ...order, status, trackingNumber: tracking, courier,
    dispatchedAt: dispDate ? new Date(dispDate).toISOString() : order.dispatchedAt || null,
    expectedDelivery: expDate ? new Date(expDate).toISOString() : order.expectedDelivery || null,
    deliveredAt: delDate ? new Date(delDate).toISOString() : order.deliveredAt || null,
  });

  return (
    <Modal title={`Update Order #${order.id.slice(-6).toUpperCase()}`} onClose={onClose}>
      <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
        <div>
          <span style={S.label}>Order Status</span>
          <div style={{ display: "flex", gap: 8 }}>
            {["ORDERED", "DISPATCHED", "DELIVERED"].map(s => (
              <button key={s} onClick={() => setStatus(s)} style={{
                flex: 1, padding: "9px 4px", borderRadius: 8, border: `1.5px solid ${status === s ? "#c17c2a" : "#e0dbd3"}`,
                background: status === s ? "#fdf0e0" : "#fff", color: status === s ? "#7a3e0a" : "#8a7a6a",
                cursor: "pointer", fontSize: "13px", fontWeight: "500", fontFamily: "inherit",
              }}>
                {s === "ORDERED" ? "⏳ " : s === "DISPATCHED" ? "🚚 " : "✅ "}
                {s.charAt(0) + s.slice(1).toLowerCase()}
              </button>
            ))}
          </div>
        </div>

        {(status === "DISPATCHED" || status === "DELIVERED") && (
          <>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div><span style={S.label}>Courier Partner</span><input style={S.input} value={courier} onChange={e => setCourier(e.target.value)} placeholder="e.g. Delhivery, DTDC" /></div>
              <div><span style={S.label}>Tracking / AWB No.</span><input style={S.input} value={tracking} onChange={e => setTracking(e.target.value)} placeholder="Tracking ID" /></div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div><span style={S.label}>Dispatch Date</span><input style={S.input} type="date" value={dispDate} onChange={e => setDispDate(e.target.value)} /></div>
              <div><span style={S.label}>Expected Delivery</span><input style={S.input} type="date" value={expDate} onChange={e => setExpDate(e.target.value)} /></div>
            </div>
          </>
        )}
        {status === "DELIVERED" && (
          <div><span style={S.label}>Actual Delivery Date</span><input style={S.input} type="date" value={delDate} onChange={e => setDelDate(e.target.value)} /></div>
        )}

        <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", marginTop: 4 }}>
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          <button style={btn("primary")} onClick={save}>Save Changes</button>
        </div>
      </div>
    </Modal>
  );
}

// ── Upload Modal ─────────────────────────────────────────────────────────────
function UploadModal({ onClose, onUpload, existingInventory }) {
  const fileRef = useRef();
  const [preview, setPreview] = useState(null);
  const [error, setError] = useState("");
  const [mode, setMode] = useState("merge");

  const parse = rows => rows.map(r => ({
    id: uid(),
    name: String(r["Name"] || r["SKU Name"] || r["name"] || r["sku"] || "").trim(),
    unit: String(r["Unit"] || r["unit"] || "Kg").trim(),
    currentStock: Number(r["Current Stock"] || r["currentStock"] || r["stock"] || r["Stock"] || 0),
    reorderLevel: Number(r["Reorder Level"] || r["reorderLevel"] || r["reorder"] || r["Reorder"] || 0),
  })).filter(r => r.name);

  const handleFile = e => {
    const file = e.target.files[0];
    if (!file) return;
    setError("");
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv") {
      Papa.parse(file, { header: true, skipEmptyLines: true, complete: res => { try { setPreview(parse(res.data)); } catch { setError("Invalid CSV format."); } } });
    } else if (["xlsx", "xls"].includes(ext)) {
      const r = new FileReader();
      r.onload = ev => { try { const wb = XLSX.read(ev.target.result, { type: "binary" }); setPreview(parse(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]))); } catch { setError("Invalid Excel file."); } };
      r.readAsBinaryString(file);
    } else { setError("Upload a .csv or .xlsx file."); }
  };

  const downloadTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([
      { "Name": "Amla Powder", "Unit": "Kg", "Current Stock": 50, "Reorder Level": 20 },
      { "Name": "Reetha Powder", "Unit": "Kg", "Current Stock": 30, "Reorder Level": 15 },
      { "Name": "Sample Pieces SKU", "Unit": "Pieces", "Current Stock": 100, "Reorder Level": 25 },
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Inventory");
    XLSX.writeFile(wb, "stockflow_inventory_template.xlsx");
  };

  const doImport = () => {
    if (!preview) return;
    if (mode === "merge") {
      const merged = [...existingInventory];
      preview.forEach(ni => {
        const idx = merged.findIndex(e => e.name.toLowerCase() === ni.name.toLowerCase());
        if (idx >= 0) merged[idx] = { ...merged[idx], ...ni, id: merged[idx].id };
        else merged.push(ni);
      });
      onUpload(merged);
    } else { onUpload(preview); }
  };

  return (
    <Modal title="Upload Inventory Data" onClose={onClose} wide>
      <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
        <div style={{ background: "#fdf8f0", border: "1.5px dashed #d4b896", borderRadius: 10, padding: "24px 20px", textAlign: "center" }}>
          <div style={{ fontSize: 36, marginBottom: 8 }}>📤</div>
          <div style={{ fontSize: 15, fontWeight: "600", color: "#4a3520", marginBottom: 5 }}>Upload Excel / CSV</div>
          <div style={{ fontSize: 13, color: "#9a7a5a", marginBottom: 14 }}>Required columns: <b>Name, Unit, Current Stock, Reorder Level</b></div>
          <div style={{ display: "flex", gap: 8, justifyContent: "center" }}>
            <button style={btn("primary")} onClick={() => fileRef.current.click()}>Choose File</button>
            <button style={btn("ghost")} onClick={downloadTemplate}>⬇ Download Template</button>
          </div>
          <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }} onChange={handleFile} />
        </div>

        {error && <div style={{ color: "#dc2626", fontSize: 13, textAlign: "center", padding: "8px", background: "#fef2f2", borderRadius: 8 }}>{error}</div>}

        {preview && (
          <>
            <div style={{ display: "flex", gap: 8 }}>
              {[["merge", "🔀 Merge with existing"], ["replace", "🔄 Replace all"]].map(([m, lbl]) => (
                <button key={m} onClick={() => setMode(m)} style={{
                  flex: 1, padding: "9px 8px", borderRadius: 8, border: `1.5px solid ${mode === m ? "#c17c2a" : "#e0dbd3"}`,
                  background: mode === m ? "#fdf0e0" : "#fff", color: mode === m ? "#7a3e0a" : "#8a7a6a",
                  cursor: "pointer", fontSize: "13px", fontWeight: "500", fontFamily: "inherit"
                }}>{lbl}</button>
              ))}
            </div>
            <div style={{ border: "1px solid #e8e3db", borderRadius: 10, overflow: "hidden" }}>
              <div style={{ background: "#f9f6f0", padding: "10px 14px", fontSize: "12px", fontWeight: "600", color: "#6b6155", borderBottom: "1px solid #e8e3db" }}>
                Preview — {preview.length} SKUs found
              </div>
              <div style={{ maxHeight: 200, overflowY: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                  <thead><tr style={{ background: "#f9f6f0" }}>{["Name", "Unit", "Stock", "Reorder"].map(h => <th key={h} style={{ padding: "7px 12px", textAlign: "left", fontSize: 11, color: "#9a8a7a", fontWeight: "600", textTransform: "uppercase" }}>{h}</th>)}</tr></thead>
                  <tbody>{preview.map((s, i) => (
                    <tr key={i} style={{ borderTop: "1px solid #f0ebe3" }}>
                      <td style={{ padding: "7px 12px", fontWeight: "500" }}>{s.name}</td>
                      <td style={{ padding: "7px 12px", color: "#6b6155" }}>{s.unit}</td>
                      <td style={{ padding: "7px 12px" }}>{s.currentStock}</td>
                      <td style={{ padding: "7px 12px" }}>{s.reorderLevel}</td>
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
          </>
        )}

        <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          {preview && <button style={btn("primary")} onClick={doImport}>Import {preview.length} SKUs</button>}
        </div>
      </div>
    </Modal>
  );
}

// ── Inventory Tab ─────────────────────────────────────────────────────────────
function InventoryTab({ inventory, onAdd, onEdit, onUpload }) {
  const [search, setSearch] = useState("");
  const [stockFilter, setStockFilter] = useState("ALL");
  const filtered = inventory.filter(s => {
    const matchSearch = s.name.toLowerCase().includes(search.toLowerCase());
    if (!matchSearch) return false;
    if (stockFilter === "LOW") return s.currentStock > 0 && s.currentStock <= s.reorderLevel;
    if (stockFilter === "CRITICAL") return s.currentStock <= 0 || (s.reorderLevel > 0 && s.currentStock / s.reorderLevel < 0.5);
    if (stockFilter === "OK") return s.currentStock > s.reorderLevel;
    return true;
  });
  const low = inventory.filter(s => s.currentStock > 0 && s.reorderLevel > 0 && s.currentStock <= s.reorderLevel);
  const critical = inventory.filter(s => s.currentStock <= 0 || (s.reorderLevel > 0 && s.currentStock / s.reorderLevel < 0.5));

  return (
    <div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 12, marginBottom: 24 }}>
        <Stat label="Total SKUs" value={inventory.length} icon="📦" accent="#c17c2a" />
        <Stat label="Low Stock" value={low.length} icon="⚠️" accent="#d97706" />
        <Stat label="Critical / Out" value={critical.length} icon="🚨" accent="#dc2626" />
        <Stat label="Healthy" value={inventory.length - low.length - critical.length + low.filter(s => critical.includes(s)).length} icon="✅" accent="#16a34a" />
      </div>

      <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
        <input type="text" placeholder="🔍  Search SKUs…" value={search} onChange={e => setSearch(e.target.value)}
          style={{ ...S.input, maxWidth: 260, flex: 1 }} />
        <div style={{ display: "flex", gap: 6 }}>
          {[["ALL", "All"], ["OK", "In Stock"], ["LOW", "Low"], ["CRITICAL", "Critical"]].map(([f, l]) => (
            <button key={f} onClick={() => setStockFilter(f)} style={{ ...btn(stockFilter === f ? "secondary" : "ghost", true), fontWeight: stockFilter === f ? "600" : "400" }}>{l}</button>
          ))}
        </div>
        <div style={{ display: "flex", gap: 8, marginLeft: "auto" }}>
          <button style={btn("ghost")} onClick={onUpload}>📤 Upload Excel / CSV</button>
          <button style={btn("primary")} onClick={onAdd}>+ Add SKU</button>
        </div>
      </div>

      <div style={{ ...S.card, padding: 0, overflow: "hidden" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
          <thead>
            <tr style={{ background: "#f9f6f0", borderBottom: "1px solid #e8e3db" }}>
              {["SKU Name", "Unit", "Current Stock", "Reorder Level", "Status", ""].map((h, i) => (
                <th key={i} style={{ padding: "11px 16px", textAlign: "left", fontSize: 11, fontWeight: "700", color: "#9a8a7a", textTransform: "uppercase", letterSpacing: "0.06em" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filtered.length === 0
              ? <tr><td colSpan={6} style={{ padding: "48px", textAlign: "center", color: "#b0a090" }}>No SKUs match your filter.</td></tr>
              : filtered.map((sku, i) => {
                const ratio = sku.reorderLevel > 0 ? sku.currentStock / sku.reorderLevel : 1;
                const rowBg = sku.currentStock <= 0 ? "#fff8f8" : ratio < 0.5 ? "#fff8f8" : ratio <= 1 ? "#fffdf5" : i % 2 === 0 ? "#fff" : "#fdfcfa";
                return (
                  <tr key={sku.id} style={{ borderBottom: "1px solid #f0ebe3", background: rowBg }}>
                    <td style={{ padding: "13px 16px", fontWeight: "600", color: "#1a1208" }}>{sku.name}</td>
                    <td style={{ padding: "13px 16px", color: "#9a8a7a", fontSize: 13 }}>{sku.unit}</td>
                    <td style={{ padding: "13px 16px" }}>
                      <span style={{ fontWeight: "700", color: sku.currentStock <= 0 ? "#dc2626" : ratio <= 1 ? "#c17c2a" : "#1a1208" }}>
                        {sku.currentStock} <span style={{ fontWeight: 400, color: "#b0a090", fontSize: 12 }}>{sku.unit}</span>
                      </span>
                    </td>
                    <td style={{ padding: "13px 16px", color: "#9a8a7a" }}>{sku.reorderLevel} {sku.unit}</td>
                    <td style={{ padding: "13px 16px" }}><StockStatus current={sku.currentStock} reorder={sku.reorderLevel} /></td>
                    <td style={{ padding: "13px 16px" }}><button style={btn("ghost", true)} onClick={() => onEdit(sku)}>Edit</button></td>
                  </tr>
                );
              })
            }
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ── Orders Tab ────────────────────────────────────────────────────────────────
function OrdersTab({ orders, vendors, inventory, onNewOrder, onUpdateOrder }) {
  const [filter, setFilter] = useState("ALL");
  const [search, setSearch] = useState("");
  const shown = orders.filter(o => {
    if (filter !== "ALL" && o.status !== filter) return false;
    if (search && !o.vendorName?.toLowerCase().includes(search.toLowerCase()) && !o.id.includes(search.toLowerCase())) return false;
    return true;
  });
  const getVendor = id => vendors.find(v => v.id === id) || {};

  const waUrl = (phone, items) => {
    const msg = `Hello,\n\nWe'd like to place the following order:\n\n${items.map(it => `• ${it.skuName}: ${it.quantity} ${it.unit}`).join("\n")}\n\nPlease confirm. Thank you!`;
    return `https://wa.me/${phone.replace(/\D/g, "")}?text=${encodeURIComponent(msg)}`;
  };

  return (
    <div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 12, marginBottom: 24 }}>
        <Stat label="Total Orders" value={orders.length} icon="📋" accent="#7c3aed" />
        <Stat label="Pending" value={orders.filter(o => o.status === "ORDERED").length} icon="⏳" accent="#d97706" />
        <Stat label="Dispatched" value={orders.filter(o => o.status === "DISPATCHED").length} icon="🚚" accent="#3b82f6" />
        <Stat label="Delivered" value={orders.filter(o => o.status === "DELIVERED").length} icon="✅" accent="#16a34a" />
      </div>

      <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
        <input type="text" placeholder="🔍  Search by vendor or order ID…" value={search} onChange={e => setSearch(e.target.value)}
          style={{ ...S.input, maxWidth: 280, flex: 1 }} />
        <div style={{ display: "flex", gap: 6 }}>
          {["ALL", "ORDERED", "DISPATCHED", "DELIVERED"].map(f => (
            <button key={f} onClick={() => setFilter(f)} style={{ ...btn(filter === f ? "secondary" : "ghost", true), fontWeight: filter === f ? "600" : "400" }}>
              {f === "ALL" ? "All" : f.charAt(0) + f.slice(1).toLowerCase()}
            </button>
          ))}
        </div>
        <button style={{ ...btn("primary"), marginLeft: "auto" }} onClick={onNewOrder}>+ New Order</button>
      </div>

      {shown.length === 0
        ? <div style={{ ...S.card, textAlign: "center", padding: "60px 40px", color: "#b0a090" }}>No orders found. Punch a new order to get started.</div>
        : <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            {shown.map(order => {
              const vendor = getVendor(order.vendorId);
              return (
                <div key={order.id} style={S.card}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
                    <div>
                      <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                        <span style={{ fontSize: 15, fontWeight: "600", color: "#1a1208" }}>{vendor.name || order.vendorName || "Unknown Vendor"}</span>
                        <StatusBadge status={order.status} />
                      </div>
                      <div style={{ fontSize: 12, color: "#b0a090", marginTop: 4 }}>
                        Order #{order.id.slice(-6).toUpperCase()} · Placed {fmtDate(order.orderedAt)}
                      </div>
                    </div>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      {vendor.phone && order.status === "ORDERED" && (
                        <a href={waUrl(vendor.phone, order.items)} target="_blank" rel="noopener noreferrer"
                          style={{ ...btn("wa", true), textDecoration: "none", display: "inline-flex", alignItems: "center", gap: 5 }}>
                          <svg width="13" height="13" viewBox="0 0 24 24" fill="white"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"/></svg>
                          WhatsApp
                        </a>
                      )}
                      <button style={btn("ghost", true)} onClick={() => onUpdateOrder(order)}>Update Status</button>
                    </div>
                  </div>

                  <div style={{ background: "#f9f6f0", borderRadius: 8, padding: "10px 14px", marginBottom: (order.trackingNumber || order.courier || order.dispatchedAt || order.notes) ? 10 : 0 }}>
                    <div style={{ fontSize: 11, fontWeight: "700", color: "#9a8a7a", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 8 }}>Items</div>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      {order.items.map((it, i) => (
                        <span key={i} style={{ background: "#fff", border: "1px solid #e8e3db", borderRadius: 6, padding: "4px 10px", fontSize: 13, color: "#4a3a2a" }}>
                          <b>{it.skuName}</b> · {it.quantity} {it.unit}
                        </span>
                      ))}
                    </div>
                  </div>

                  {(order.courier || order.trackingNumber || order.dispatchedAt || order.expectedDelivery || order.deliveredAt) && (
                    <div style={{ display: "flex", gap: 16, flexWrap: "wrap", paddingTop: 8, borderTop: "1px solid #f0ebe3", marginTop: 8 }}>
                      {order.courier && <span style={{ fontSize: 13, color: "#6b6155" }}>🚚 {order.courier}</span>}
                      {order.trackingNumber && <span style={{ fontSize: 13, color: "#6b6155" }}>📦 {order.trackingNumber}</span>}
                      {order.dispatchedAt && <span style={{ fontSize: 13, color: "#6b6155" }}>📅 Dispatched {fmtDate(order.dispatchedAt)}</span>}
                      {order.expectedDelivery && <span style={{ fontSize: 13, color: "#6b6155" }}>🎯 ETA {fmtDate(order.expectedDelivery)}</span>}
                      {order.deliveredAt && <span style={{ fontSize: 13, color: "#16a34a", fontWeight: "600" }}>✅ Delivered {fmtDate(order.deliveredAt)}</span>}
                    </div>
                  )}
                  {order.notes && <div style={{ fontSize: 13, color: "#9a8a7a", marginTop: 8, fontStyle: "italic" }}>📝 {order.notes}</div>}
                </div>
              );
            })}
          </div>
      }
    </div>
  );
}

// ── Vendors Tab ───────────────────────────────────────────────────────────────
function VendorsTab({ vendors, onAdd, updateVendors, showToast }) {
  const [editV, setEditV] = useState(null);
  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 18, fontWeight: "700", color: "#1a1208" }}>Vendors</h2>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#b0a090" }}>{vendors.length} vendor{vendors.length !== 1 ? "s" : ""} registered</p>
        </div>
        <button style={btn("primary")} onClick={onAdd}>+ Add Vendor</button>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: 12 }}>
        {vendors.length === 0 && (
          <div style={{ ...S.card, gridColumn: "1/-1", textAlign: "center", padding: "60px 40px", color: "#b0a090" }}>No vendors yet. Add your first vendor.</div>
        )}
        {vendors.map(v => (
          <div key={v.id} style={S.card}>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16 }}>
              <div style={{ width: 44, height: 44, borderRadius: "50%", background: "#fdf0e0", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, fontWeight: "700", color: "#c17c2a", flexShrink: 0 }}>
                {v.name.charAt(0).toUpperCase()}
              </div>
              <div style={{ minWidth: 0 }}>
                <div style={{ fontWeight: "600", color: "#1a1208", fontSize: 15 }}>{v.name}</div>
                <div style={{ fontSize: 13, color: "#9a8a7a", marginTop: 2 }}>+{v.phone}</div>
              </div>
            </div>
            <div style={{ display: "flex", gap: 8 }}>
              <a href={`https://wa.me/${v.phone.replace(/\D/g, "")}`} target="_blank" rel="noopener noreferrer"
                style={{ ...btn("wa", true), textDecoration: "none", flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 5 }}>
                <svg width="13" height="13" viewBox="0 0 24 24" fill="white"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"/></svg>
                Chat on WhatsApp
              </a>
              <button style={btn("ghost", true)} onClick={() => setEditV(v)}>Edit</button>
            </div>
          </div>
        ))}
      </div>

      {editV && (
        <VendorModal vendor={editV} onClose={() => setEditV(null)}
          onSave={v => { updateVendors(vendors.map(vv => vv.id === v.id ? v : vv)); setEditV(null); showToast("Vendor updated!"); }}
          onDelete={id => { updateVendors(vendors.filter(v => v.id !== id)); setEditV(null); showToast("Vendor deleted", "error"); }} />
      )}
    </div>
  );
}

// ── Root App ──────────────────────────────────────────────────────────────────
export default function App() {
  const [tab, setTab] = useState("inventory");
  const [inventory, setInventory] = useState([]);
  const [vendors, setVendors] = useState([]);
  const [orders, setOrders] = useState([]);
  const [loading, setLoading] = useState(true);
  const [toast, setToast] = useState(null);

  // Modals
  const [skuModal, setSkuModal] = useState(null);   // null | "add" | sku-object
  const [vendorModal, setVendorModal] = useState(false);
  const [orderModal, setOrderModal] = useState(false);
  const [updateOrderModal, setUpdateOrderModal] = useState(null);
  const [uploadModal, setUploadModal] = useState(false);

  const showToast = (msg, type = "success") => { setToast({ msg, type }); setTimeout(() => setToast(null), 3000); };

  // Storage helpers
  const saveKey = (key, data) => { try { localStorage.setItem(key, JSON.stringify(data)); } catch { } };

  const updateInventory = d => { setInventory(d); saveKey("sf_inv", d); };
  const updateVendors   = d => { setVendors(d);   saveKey("sf_ven", d); };
  const updateOrders    = d => { setOrders(d);    saveKey("sf_ord", d); };

  useEffect(() => {
    (() => {
      const tryGet = key => { try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : null; } catch { return null; } };
      const [inv, ven, ord] = [tryGet("sf_inv"), tryGet("sf_ven"), tryGet("sf_ord")];
      setInventory(inv ?? SAMPLE_INV);
      setVendors(ven ?? SAMPLE_VEN);
      setOrders(ord ?? []);
      setLoading(false);
    })();
  }, []);

  if (loading) return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", minHeight: "60vh", fontFamily: "system-ui", color: "#9a8a7a", flexDirection: "column", gap: 12 }}>
      <div style={{ fontSize: 36 }}>🌿</div>
      <div style={{ fontSize: 15 }}>Loading StockFlow…</div>
    </div>
  );

  const TABS = [
    { id: "inventory", label: "📦  Inventory" },
    { id: "orders",    label: "📋  Orders" },
    { id: "vendors",   label: "🏪  Vendors" },
  ];

  return (
    <div style={{ fontFamily: "'DM Sans', system-ui, sans-serif", minHeight: "100vh", background: "#f7f3ec" }}>


      {/* Topbar */}
      <div style={{ background: "#fff", borderBottom: "1px solid #e8e3db" }}>
        <div style={{ padding: "14px 24px 0", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <div style={{ fontSize: 28 }}>🌿</div>
            <div>
              <div style={{ fontSize: 17, fontWeight: "700", color: "#1a1208", letterSpacing: "-0.02em" }}>StockFlow</div>
              <div style={{ fontSize: 11, color: "#b0a090", marginTop: -1 }}>Inventory & Order Management</div>
            </div>
          </div>
          <div style={{ display: "flex", gap: 16, fontSize: 13, color: "#9a8a7a" }}>
            <span>{inventory.length} SKUs</span>
            <span>{vendors.length} Vendors</span>
            <span>{orders.length} Orders</span>
          </div>
        </div>
        <div style={{ display: "flex", gap: 0, paddingLeft: 24, marginTop: 14 }}>
          {TABS.map(t => (
            <button key={t.id} onClick={() => setTab(t.id)} style={{
              background: "none", border: "none", padding: "10px 18px",
              fontSize: 14, fontWeight: tab === t.id ? "600" : "400",
              cursor: "pointer", color: tab === t.id ? "#c17c2a" : "#9a8a7a",
              borderBottom: tab === t.id ? "2.5px solid #c17c2a" : "2.5px solid transparent",
              fontFamily: "inherit", transition: "all .15s"
            }}>{t.label}</button>
          ))}
        </div>
      </div>

      {/* Page content */}
      <div style={{ padding: "24px" }}>
        {tab === "inventory" && (
          <InventoryTab
            inventory={inventory}
            onAdd={() => setSkuModal("add")}
            onEdit={sku => setSkuModal(sku)}
            onUpload={() => setUploadModal(true)}
          />
        )}
        {tab === "orders" && (
          <OrdersTab
            orders={orders}
            vendors={vendors}
            inventory={inventory}
            onNewOrder={() => setOrderModal(true)}
            onUpdateOrder={order => setUpdateOrderModal(order)}
          />
        )}
        {tab === "vendors" && (
          <VendorsTab
            vendors={vendors}
            onAdd={() => setVendorModal(true)}
            updateVendors={updateVendors}
            showToast={showToast}
          />
        )}
      </div>

      {/* Modals */}
      {skuModal && (
        <SKUModal
          sku={skuModal === "add" ? null : skuModal}
          onClose={() => setSkuModal(null)}
          onSave={sku => {
            if (skuModal === "add") updateInventory([...inventory, { ...sku, id: uid() }]);
            else updateInventory(inventory.map(i => i.id === sku.id ? sku : i));
            setSkuModal(null);
            showToast(skuModal === "add" ? "SKU added!" : "SKU updated!");
          }}
          onDelete={skuModal !== "add" ? id => { updateInventory(inventory.filter(i => i.id !== id)); setSkuModal(null); showToast("SKU deleted", "error"); } : null}
        />
      )}
      {vendorModal && (
        <VendorModal
          onClose={() => setVendorModal(false)}
          onSave={v => { updateVendors([...vendors, { ...v, id: uid() }]); setVendorModal(false); showToast("Vendor added!"); }}
        />
      )}
      {orderModal && vendors.length === 0 && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(26,18,8,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000 }}
          onClick={() => setOrderModal(false)}>
          <div style={{ background: "#fff", borderRadius: 16, padding: "32px", maxWidth: 400, textAlign: "center" }}>
            <div style={{ fontSize: 40, marginBottom: 12 }}>🏪</div>
            <h2 style={{ margin: "0 0 8px", fontSize: 18, color: "#1a1208" }}>No Vendors Yet</h2>
            <p style={{ color: "#9a8a7a", margin: "0 0 20px" }}>Add a vendor first before punching an order.</p>
            <button style={btn("primary")} onClick={() => { setOrderModal(false); setVendorModal(true); }}>Add Vendor</button>
          </div>
        </div>
      )}
      {orderModal && vendors.length > 0 && (
        <NewOrderModal
          vendors={vendors} inventory={inventory}
          onClose={() => setOrderModal(false)}
          onSave={order => {
            const newOrder = { ...order, id: uid(), status: "ORDERED", orderedAt: new Date().toISOString(), trackingNumber: null, courier: null, dispatchedAt: null, expectedDelivery: null, deliveredAt: null };
            updateOrders([newOrder, ...orders]);
            setOrderModal(false);
            showToast("Order punched successfully!");
          }}
        />
      )}
      {updateOrderModal && (
        <UpdateOrderModal
          order={updateOrderModal}
          onClose={() => setUpdateOrderModal(null)}
          onSave={updated => { updateOrders(orders.map(o => o.id === updated.id ? updated : o)); setUpdateOrderModal(null); showToast("Order updated!"); }}
        />
      )}
      {uploadModal && (
        <UploadModal
          existingInventory={inventory}
          onClose={() => setUploadModal(false)}
          onUpload={data => { updateInventory(data); setUploadModal(false); showToast(`Imported ${data.length} SKUs!`); }}
        />
      )}

      {toast && <Toast msg={toast.msg} type={toast.type} />}
    </div>
  );
}
