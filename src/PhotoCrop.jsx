// PhotoCrop — crop / rotate a photo before it is saved.
// Kept in its own file and loaded only when a photo is chosen, so a problem here can never stop the rest of
// the app: if this file cannot load, App.jsx simply saves the photo as it was picked.
import { useState, useEffect, useRef } from "react";

const RATIOS = [["Free", 0], ["Square", 1], ["4 : 3", 4 / 3], ["3 : 4", 3 / 4], ["ID card", 1.586]];
const MAX_WORK = 2000;     // the editing copy is never bigger than this (keeps big camera photos smooth on phones)
const MAX_OUT = 1600;      // the cropped result is never bigger than this; App.jsx then compresses it for storage
const MIN = 40;            // smallest crop box, in photo pixels
const clamp = (v, a, b) => Math.min(Math.max(v, a), b);

// Biggest box of the wanted shape that fits inside W × H, centred on (cx, cy) and kept inside the photo.
function fitRatio(W, H, ratio, cx, cy, maxW) {
  let w = Math.min(maxW, W), h = ratio ? w / ratio : Math.min(maxW, H);
  if (ratio && h > H) { h = H; w = h * ratio; }
  w = Math.max(MIN, w); h = Math.max(MIN, h);
  return { x: clamp(cx - w / 2, 0, W - w), y: clamp(cy - h / 2, 0, H - h), w, h };
}

export default function PhotoCropDialog({ file, aspect = 0, title = "Crop photo", onDone, onCancel }) {
  const [base, setBase] = useState(null);           // the loaded picture
  const [failed, setFailed] = useState(false);
  const [rot, setRot] = useState(0);                // quarter turns clockwise
  const [ratio, setRatio] = useState(aspect || 0);
  const [rect, setRect] = useState(null);           // crop box in editing-copy pixels
  const [busy, setBusy] = useState(false);
  const work = useRef(null);                        // the rotated editing copy (canvas)
  const view = useRef(null);                        // the visible canvas
  const drag = useRef(null);
  const boxRef = useRef(null);
  const [size, setSize] = useState({ W: 0, H: 0 });

  // 1) open the picture
  useEffect(() => {
    let dead = false; const url = URL.createObjectURL(file); const img = new Image();
    img.onload = () => { if (!dead) setBase(img); };
    img.onerror = () => { if (!dead) setFailed(true); };
    img.src = url;
    return () => { dead = true; URL.revokeObjectURL(url); };
  }, [file]);

  // 2) (re)build the editing copy whenever the picture or the turn changes
  useEffect(() => {
    if (!base) return;
    const sw = base.naturalWidth || base.width, sh = base.naturalHeight || base.height;
    const k = Math.min(1, MAX_WORK / Math.max(sw, sh));
    const odd = rot % 2 === 1;
    const W = Math.round((odd ? sh : sw) * k), H = Math.round((odd ? sw : sh) * k);
    const c = document.createElement("canvas"); c.width = W; c.height = H;
    const g = c.getContext("2d"); g.translate(W / 2, H / 2); g.rotate((rot * Math.PI) / 2);
    g.drawImage(base, -(sw * k) / 2, -(sh * k) / 2, sw * k, sh * k);
    work.current = c; setSize({ W, H });
    setRect(fitRatio(W, H, ratio, W / 2, H / 2, W * 0.92));
  }, [base, rot]);

  useEffect(() => {
    if (!size.W || !view.current || !work.current) return;
    view.current.width = size.W; view.current.height = size.H;
    view.current.getContext("2d").drawImage(work.current, 0, 0);
  }, [size, rot]);

  // 3) changing the shape keeps the box where it is, only reshaped
  const pickRatio = (r) => {
    setRatio(r);
    if (rect && size.W) setRect(fitRatio(size.W, size.H, r, rect.x + rect.w / 2, rect.y + rect.h / 2, rect.w));
  };

  // 4) dragging the box or one of its handles
  const scale = () => { const b = view.current && view.current.getBoundingClientRect(); return b && b.width ? b.width / size.W : 1; };
  const startDrag = (mode) => (e) => {
    e.preventDefault(); e.stopPropagation();
    try { e.currentTarget.setPointerCapture(e.pointerId); } catch (x) { /* not supported: still works while the pointer stays over the box */ }
    drag.current = { mode, sx: e.clientX, sy: e.clientY, r: { ...rect }, k: scale() };
  };
  const onMove = (e) => {
    const d = drag.current; if (!d) return;
    const dx = (e.clientX - d.sx) / d.k, dy = (e.clientY - d.sy) / d.k, { W, H } = size, o = d.r;
    if (d.mode === "move") return setRect({ ...o, x: clamp(o.x + dx, 0, W - o.w), y: clamp(o.y + dy, 0, H - o.h) });
    let l = o.x, t = o.y, r = o.x + o.w, b = o.y + o.h;
    const m = d.mode;
    if (m.includes("w")) l = clamp(o.x + dx, 0, r - MIN);
    if (m.includes("e")) r = clamp(o.x + o.w + dx, l + MIN, W);
    if (m.includes("n")) t = clamp(o.y + dy, 0, b - MIN);
    if (m.includes("s")) b = clamp(o.y + o.h + dy, t + MIN, H);
    if (ratio && m.length === 2) {
      // a corner with a fixed shape: the opposite corner stays put, the box keeps its shape
      const ax = m.includes("w") ? o.x + o.w : o.x, ay = m.includes("n") ? o.y + o.h : o.y;
      let w = Math.abs((m.includes("w") ? l : r) - ax), h = w / ratio;
      const maxW = m.includes("w") ? ax : W - ax, maxH = m.includes("n") ? ay : H - ay;
      if (w > maxW) { w = maxW; h = w / ratio; } if (h > maxH) { h = maxH; w = h * ratio; }
      w = Math.max(MIN, w); h = Math.max(MIN / ratio, h); if (h * ratio > w) w = h * ratio;
      l = m.includes("w") ? ax - w : ax; r = l + w; t = m.includes("n") ? ay - h : ay; b = t + h;
    }
    setRect({ x: l, y: t, w: r - l, h: b - t });
  };
  const endDrag = () => { drag.current = null; };
  const onKey = (e) => {
    if (!rect) return;
    const step = Math.max(2, Math.round(size.W / 100));
    const mv = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] }[e.key];
    if (mv) { e.preventDefault(); setRect({ ...rect, x: clamp(rect.x + mv[0], 0, size.W - rect.w), y: clamp(rect.y + mv[1], 0, size.H - rect.h) }); }
    if (e.key === "+" || e.key === "=" || e.key === "-") {
      e.preventDefault();
      const f = e.key === "-" ? 0.92 : 1.08, cx = rect.x + rect.w / 2, cy = rect.y + rect.h / 2;
      setRect(fitRatio(size.W, size.H, ratio || rect.w / rect.h, cx, cy, Math.min(size.W, Math.max(MIN, rect.w * f))));
    }
  };

  // 5) make the cropped photo
  const finish = (whole) => {
    if (!work.current) return;
    setBusy(true);
    const r = whole ? { x: 0, y: 0, w: size.W, h: size.H } : rect;
    const k = Math.min(1, MAX_OUT / Math.max(r.w, r.h));
    const out = document.createElement("canvas"); out.width = Math.max(1, Math.round(r.w * k)); out.height = Math.max(1, Math.round(r.h * k));
    out.getContext("2d").drawImage(work.current, r.x, r.y, r.w, r.h, 0, 0, out.width, out.height);
    out.toBlob((blob) => {
      if (!blob) { setBusy(false); return onDone(file); }
      onDone(new File([blob], (file.name || "photo").replace(/\.\w+$/, "") + "-cropped.jpg", { type: "image/jpeg" }));
    }, "image/jpeg", 0.92);
  };

  const pct = (v, T) => (T ? (v / T) * 100 : 0) + "%";
  const handles = !rect ? [] : (ratio ? ["nw", "ne", "sw", "se"] : ["nw", "n", "ne", "e", "se", "s", "sw", "w"]);
  const pos = { nw: [0, 0], n: [50, 0], ne: [100, 0], e: [100, 50], se: [100, 100], s: [50, 100], sw: [0, 100], w: [0, 50] };
  const cur = { nw: "nwse-resize", se: "nwse-resize", ne: "nesw-resize", sw: "nesw-resize", n: "ns-resize", s: "ns-resize", e: "ew-resize", w: "ew-resize" };
  const btn = { background: "#e3f2fd", color: "#0d47a1", border: "1px solid #90caf9", borderRadius: 8, padding: "8px 12px", cursor: "pointer", fontSize: 13, fontFamily: "inherit", minHeight: 38 };
  const btnOn = { ...btn, background: "#1565C0", color: "white", border: "1px solid #1565C0" };

  return (
    <div role="dialog" aria-modal="true" aria-label={title} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.6)", zIndex: 10000, display: "flex", alignItems: "center", justifyContent: "center", padding: 10 }}>
      <div style={{ background: "white", borderRadius: 14, width: "100%", maxWidth: 600, maxHeight: "96vh", display: "flex", flexDirection: "column", boxShadow: "0 8px 32px rgba(0,0,0,0.35)", overflow: "hidden" }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid #e3eaf3", fontWeight: 700, color: "#0d47a1" }}>✂️ {title}</div>
        <div style={{ padding: 12, overflow: "auto", flex: 1 }}>
          {failed && <div style={{ padding: 20, textAlign: "center", color: "#c62828" }}>This photo cannot be opened for cropping. You can still use it as it is.</div>}
          {!failed && !base && <div style={{ padding: 30, textAlign: "center", color: "#78909c" }}>Opening photo…</div>}
          {base && size.W > 0 && (
            <div style={{ background: "#263238", borderRadius: 8, padding: 16, display: "flex", justifyContent: "center", overflow: "hidden" }}>
              <div ref={boxRef} style={{ position: "relative", lineHeight: 0, maxWidth: "100%", userSelect: "none", touchAction: "none" }}>
                <canvas ref={view} aria-label="Photo being cropped" style={{ display: "block", maxWidth: "100%", maxHeight: "52vh", width: "auto", height: "auto" }} />
                {rect && (
                  <div
                    tabIndex={0} role="group" aria-label="Crop area. Use the arrow keys to move it, and plus or minus to make it bigger or smaller."
                    onPointerDown={startDrag("move")} onPointerMove={onMove} onPointerUp={endDrag} onPointerCancel={endDrag} onKeyDown={onKey}
                    style={{ position: "absolute", left: pct(rect.x, size.W), top: pct(rect.y, size.H), width: pct(rect.w, size.W), height: pct(rect.h, size.H), boxShadow: "0 0 0 9999px rgba(0,0,0,0.55)", outline: "2px solid #fff", cursor: "move", touchAction: "none", boxSizing: "border-box",
                      backgroundImage: "linear-gradient(rgba(255,255,255,.35) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,.35) 1px,transparent 1px)", backgroundSize: "33.33% 33.33%" }}>
                    {handles.map((h) => (
                      <div key={h} data-handle={h} onPointerDown={startDrag(h)} onPointerMove={onMove} onPointerUp={endDrag} onPointerCancel={endDrag}
                        style={{ position: "absolute", left: pos[h][0] + "%", top: pos[h][1] + "%", width: 30, height: 30, marginLeft: -15, marginTop: -15, cursor: cur[h], touchAction: "none", display: "flex", alignItems: "center", justifyContent: "center" }}>
                        <div style={{ width: 14, height: 14, background: "#fff", border: "2px solid #1565C0", borderRadius: 3 }} />
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          )}
          {base && rect && (
            <>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 10, alignItems: "center" }} role="group" aria-label="Shape of the crop">
                {RATIOS.map(([l, r]) => <button key={l} type="button" style={ratio === r ? btnOn : btn} aria-pressed={ratio === r} onClick={() => pickRatio(r)}>{l}</button>)}
              </div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 8, alignItems: "center" }}>
                <button type="button" style={btn} onClick={() => setRot((rot + 3) % 4)} aria-label="Turn the photo left">⟲ Turn left</button>
                <button type="button" style={btn} onClick={() => setRot((rot + 1) % 4)} aria-label="Turn the photo right">⟳ Turn right</button>
                <span style={{ fontSize: 12, color: "#78909c", marginLeft: "auto" }}>Result: {Math.round(Math.min(1, MAX_OUT / Math.max(rect.w, rect.h)) * rect.w)} × {Math.round(Math.min(1, MAX_OUT / Math.max(rect.w, rect.h)) * rect.h)} px</span>
              </div>
              <div style={{ fontSize: 12, color: "#78909c", marginTop: 6 }}>Drag the box to move it and the squares to resize it.</div>
            </>
          )}
        </div>
        <div style={{ padding: "10px 16px", borderTop: "1px solid #e3eaf3", display: "flex", gap: 8, flexWrap: "wrap", justifyContent: "flex-end" }}>
          <button type="button" style={btn} onClick={onCancel} disabled={busy}>Cancel</button>
          <button type="button" style={btn} onClick={() => (failed || rot === 0 ? onDone(file) : finish(true))} disabled={busy}>Use whole photo</button>
          <button type="button" style={{ ...btnOn, opacity: rect && !failed ? 1 : 0.5 }} onClick={() => finish(false)} disabled={busy || !rect || failed}>{busy ? "Working…" : "✔ Crop & use"}</button>
        </div>
      </div>
    </div>
  );
}
