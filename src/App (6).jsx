import { useState, useEffect, useRef, createContext, useContext, Component, Fragment, lazy, Suspense } from "react";
import { initializeApp, getApps, getApp } from "firebase/app";
import { getFirestore, collection, onSnapshot, addDoc, updateDoc, deleteDoc, doc, getDoc, setDoc, writeBatch, getDocs, query, where, runTransaction, deleteField } from "firebase/firestore";
import { getAuth, createUserWithEmailAndPassword, signInWithEmailAndPassword, signOut, onAuthStateChanged, sendPasswordResetEmail, EmailAuthProvider, reauthenticateWithCredential, updatePassword, setPersistence, browserLocalPersistence, browserSessionPersistence } from "firebase/auth";
import * as XLSX from "xlsx";
import { EDU_DEPTS, EDU_COLS, EDU_BACKUP, deptOfUser, EV_TYPES, dueEvents, stitchTotal, stitchPaid } from "./edu-core.js";
// NOTE: the Excel Import / Demo Template feature below uses the "xlsx" (SheetJS)
// package. If your project doesn't have it yet, run:  npm install xlsx

// ── Firebase config ───────────────────────────────────────────────────────────
const firebaseConfig = {
  apiKey: "AIzaSyDBac2ULsigtWE9aREVV9PLKeBOnHgPHiA",
  authDomain: "ray-of-hope-9c785.firebaseapp.com",
  databaseURL: "https://ray-of-hope-9c785-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "ray-of-hope-9c785",
  storageBucket: "ray-of-hope-9c785.firebasestorage.app",
  messagingSenderId: "937999094378",
  appId: "1:937999094378:web:0ba003e949cacd23453013"
};

const firebaseApp = initializeApp(firebaseConfig);
const db = getFirestore(firebaseApp);
const auth = getAuth(firebaseApp);
// A second, separate Firebase connection used ONLY to create logins for new staff, so the
// admin who is adding them stays signed in.
const adminApp = getApps().find((a) => a.name === "roh-admin") || initializeApp(firebaseConfig, "roh-admin");
const adminAuth = getAuth(adminApp);

// ── Firestore helpers ─────────────────────────────────────────────────────────
// Subscribe to a collection, returns unsub function
const subscribe = (col, setter) =>
  onSnapshot(collection(db, col), snap => {
    setter(snap.docs.map(d => ({ id: d.id, ...d.data() })));
  }, (err) => { console.warn("Could not read " + col + ": " + (err && err.message)); });

// a listener that only asks for one department's records (the security rules allow nothing wider for a department login)
const subscribeWhere = (col, field, vals, setter) =>
  onSnapshot(query(collection(db, col), vals.length === 1 ? where(field, "==", vals[0]) : where(field, "in", vals)), snap => {
    setter(snap.docs.map(d => ({ id: d.id, ...d.data() })));
  }, (err) => { console.warn("Could not read " + col + ": " + (err && err.message)); });

// ── Global confirm dialog context ─────────────────────────────────────────────
const ConfirmCtx = createContext(null);
function useConfirm() { return useContext(ConfirmCtx); }

// ── Photo crop: a small editor that opens when a photo is chosen ─────────────
// It is its own file (PhotoCrop.jsx), loaded only when needed. If that file is missing or fails, the photo
// is simply used as it was picked, so photo upload can never break.
const CropCtx = createContext(null);
const useCrop = () => useContext(CropCtx) || ((file) => Promise.resolve(file));
const PhotoCropDialog = lazy(() => import("./PhotoCrop.jsx"));
class CropBoundary extends Component {
  state = { bad: false };
  static getDerivedStateFromError() { return { bad: true }; }
  componentDidCatch() { this.props.onFail(); }
  render() { return this.state.bad ? null : this.props.children; }
}
function CropProvider({ children }) {
  const [job, setJob] = useState(null);
  const ask = (file, opts = {}) => new Promise((resolve) => setJob({ file, opts, resolve }));
  const finish = (v) => { const j = job; setJob(null); if (j) j.resolve(v); };
  return (
    <CropCtx.Provider value={ask}>
      {children}
      {job && (
        <CropBoundary key={job.file.name + job.file.size} onFail={() => finish(job.file)}>
          <Suspense fallback={<div role="status" style={{ position: "fixed", inset: 0, zIndex: 10000, background: "rgba(0,0,0,0.45)", color: "white", display: "flex", alignItems: "center", justifyContent: "center", fontFamily: FONT }}>Opening photo editor…</div>}>
            <PhotoCropDialog file={job.file} aspect={job.opts.aspect || 0} title={job.opts.title || "Crop photo"} onDone={(f) => finish(f)} onCancel={() => finish(null)} />
          </Suspense>
        </CropBoundary>
      )}
    </CropCtx.Provider>
  );
}
// shrinks a photo to a size that is safe to keep in the database
const compressImageFile = (file, max = 1200, q = 0.75) => new Promise((resolve, reject) => {
  const img = new Image(); const url = URL.createObjectURL(file);
  img.onload = () => {
    let { width, height } = img;
    const k = Math.min(1, max / Math.max(width, height)); width = Math.round(width * k); height = Math.round(height * k);
    const canvas = document.createElement("canvas"); canvas.width = width; canvas.height = height;
    canvas.getContext("2d").drawImage(img, 0, 0, width, height);
    URL.revokeObjectURL(url); resolve(canvas.toDataURL("image/jpeg", q));
  };
  img.onerror = () => { URL.revokeObjectURL(url); reject(new Error("image")); };
  img.src = url;
});
// a short, collapsible "how to use this page" note; remembers if it was closed
function HowTo({ id, title = "How to use this page", lines = [] }) {
  const key = "roh_howto_" + id;
  const [open, setOpen] = useState(() => { try { return localStorage.getItem(key) !== "0"; } catch (e) { return true; } });
  const toggle = () => { const v = !open; setOpen(v); try { localStorage.setItem(key, v ? "1" : "0"); } catch (e) { /* not remembered */ } };
  return (
    <div style={{ background: "#f1f8ff", border: "1px solid #bbdefb", borderRadius: 10, padding: "8px 12px", marginBottom: 14, fontSize: 13, color: "#37474f" }}>
      <button type="button" onClick={toggle} aria-expanded={open} style={{ background: "none", border: "none", color: "#0d47a1", fontWeight: 600, cursor: "pointer", padding: 0, fontFamily: "inherit", fontSize: 13 }}>ℹ️ {title} {open ? "▲" : "▼"}</button>
      {open && <ul style={{ margin: "6px 0 0", paddingLeft: 20, lineHeight: 1.65 }}>{lines.map((l, i) => <li key={i}>{l}</li>)}</ul>}
    </div>
  );
}
const APP_VERSION = "2026.12.28";
// tells people when a newer version of the app has been uploaded (phones often keep the old one open)
function UpdateBar() {
  const [stale, setStale] = useState(false);
  useEffect(() => {
    const cur = () => { const el = document.querySelector('script[type="module"][src*="/assets/"]'); return el ? el.getAttribute("src") : ""; };
    const check = async () => {
      try {
        const mine = cur(); if (!mine) return;
        const r = await fetch("/index.html?_=" + Date.now(), { cache: "no-store" }); if (!r.ok) return;
        const m = (await r.text()).match(/<script[^>]+type="module"[^>]+src="([^"]*\/assets\/[^"]+)"/);
        if (m && m[1] !== mine) setStale(true);
      } catch (e) { /* offline: try again later */ }
    };
    const first = setTimeout(check, 20000), id = setInterval(check, 5 * 60 * 1000);
    const onVis = () => { if (document.visibilityState === "visible") check(); };
    document.addEventListener("visibilitychange", onVis);
    return () => { clearTimeout(first); clearInterval(id); document.removeEventListener("visibilitychange", onVis); };
  }, []);
  if (!stale) return null;
  const reload = () => { try { if (navigator.serviceWorker) navigator.serviceWorker.getRegistrations().then((rs) => rs.forEach((r) => r.update())); } catch (e) { /* ignore */ } window.location.reload(); };
  return (
    <div role="status" style={{ position: "fixed", left: 12, right: 12, bottom: 12, zIndex: 9998, background: "#0d47a1", color: "white", borderRadius: 12, padding: "10px 14px", display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap", boxShadow: "0 4px 16px rgba(0,0,0,0.3)", fontSize: 13 }}>
      🔄 <span style={{ flex: 1 }}>A new version of the app is ready.</span>
      <button onClick={reload} style={{ background: "white", color: "#0d47a1", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer" }}>Update now</button>
    </div>
  );
}
// signs the person out after 30 minutes without use (a lost or shared phone does not stay open), with a one-minute warning
const IDLE_MS = 30 * 60 * 1000, IDLE_WARN_MS = 60 * 1000;
function IdleGuard({ onSignOut }) {
  const last = useRef(Date.now());
  const [warn, setWarn] = useState(false);
  useEffect(() => {
    const bump = () => { last.current = Date.now(); setWarn((w) => (w ? false : w)); };
    const evs = ["pointerdown", "keydown", "scroll", "touchstart"];
    evs.forEach((e) => window.addEventListener(e, bump, { passive: true }));
    const id = setInterval(() => {
      const idle = Date.now() - last.current;
      if (idle >= IDLE_MS) { try { sessionStorage.setItem("roh_msg", "You were signed out because the app was not used for 30 minutes."); } catch (e) { /* ignore */ } onSignOut(); }
      else if (idle >= IDLE_MS - IDLE_WARN_MS) setWarn(true);
    }, 5000);
    return () => { evs.forEach((e) => window.removeEventListener(e, bump)); clearInterval(id); };
  }, []);
  if (!warn) return null;
  return (
    <div role="alertdialog" aria-label="Signing out soon" style={{ position: "fixed", left: 12, right: 12, top: 12, zIndex: 9998, background: "#e65100", color: "white", borderRadius: 12, padding: "10px 14px", display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap", boxShadow: "0 4px 16px rgba(0,0,0,0.3)", fontSize: 13 }}>
      ⏳ <span style={{ flex: 1 }}>You will be signed out in a minute because the app is not being used.</span>
      <button onClick={() => { last.current = Date.now(); setWarn(false); }} style={{ background: "white", color: "#e65100", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer" }}>Stay signed in</button>
    </div>
  );
}
// lets a person change their own password (asks for the current one first)
function ChangePasswordDialog({ onClose }) {
  const [cur, setCur] = useState(""), [nw, setNw] = useState(""), [nw2, setNw2] = useState("");
  const [show, setShow] = useState(false), [busy, setBusy] = useState(false), [err, setErr] = useState(""), [done, setDone] = useState(false);
  const submit = async () => {
    setErr("");
    if (!cur) return setErr("Type your current password.");
    if (nw.length < 8) return setErr("The new password must be at least 8 characters.");
    if (nw !== nw2) return setErr("The two new passwords are not the same.");
    if (nw === cur) return setErr("The new password must be different from the current one.");
    setBusy(true);
    try {
      const u = auth.currentUser;
      await reauthenticateWithCredential(u, EmailAuthProvider.credential(u.email, cur));
      await updatePassword(u, nw);
      setDone(true);
    } catch (e) {
      const c = (e && e.code) || "";
      setErr(/wrong-password|invalid-credential|invalid-login/.test(c) ? "The current password is wrong." : /weak-password/.test(c) ? "That password is too weak. Use at least 8 characters with letters and numbers." : /too-many/.test(c) ? "Too many tries. Wait a few minutes and try again." : "Could not change the password: " + ((e && e.message) || e));
    } finally { setBusy(false); }
  };
  const field = { ...inp, marginBottom: 10 };
  return (
    <div role="dialog" aria-modal="true" aria-label="Change password" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", zIndex: 9999, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: "white", borderRadius: 14, padding: 24, width: "100%", maxWidth: 380, boxShadow: "0 8px 32px rgba(0,0,0,0.3)", color: "#333", fontFamily: FONT }}>
        <div style={{ fontWeight: 700, fontSize: 16, color: "#0d47a1", marginBottom: 12 }}>🔑 Change password</div>
        {done ? (
          <>
            <div style={{ color: "#2e7d32", marginBottom: 14 }}>✅ Your password was changed. Use the new one next time you sign in.</div>
            <button style={btnPrimary} onClick={onClose}>Close</button>
          </>
        ) : (
          <>
            <label style={lbl} htmlFor="pw-cur">Current password</label>
            <input id="pw-cur" type={show ? "text" : "password"} autoComplete="current-password" style={field} value={cur} onChange={(e) => setCur(e.target.value)} />
            <label style={lbl} htmlFor="pw-new">New password</label>
            <input id="pw-new" type={show ? "text" : "password"} autoComplete="new-password" style={field} value={nw} onChange={(e) => setNw(e.target.value)} />
            <label style={lbl} htmlFor="pw-new2">Repeat new password</label>
            <input id="pw-new2" type={show ? "text" : "password"} autoComplete="new-password" style={field} value={nw2} onChange={(e) => setNw2(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") submit(); }} />
            <label style={{ fontSize: 12.5, display: "flex", gap: 6, alignItems: "center", marginBottom: 10 }}><input type="checkbox" checked={show} onChange={(e) => setShow(e.target.checked)} /> Show passwords</label>
            {err && <div role="alert" style={{ color: "#c62828", fontSize: 13, marginBottom: 10 }}>{err}</div>}
            <div style={{ display: "flex", gap: 8 }}>
              <button style={btnPrimary} onClick={submit} disabled={busy}>{busy ? "Saving…" : "Change password"}</button>
              <button style={btnSec} onClick={onClose} disabled={busy}>Cancel</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
// shown to a login that has no profile yet (the security rules need every person to have one)
function NoProfileBar({ authUser, users }) {
  const [busy, setBusy] = useState(false);
  const hasAdmin = users.some((u) => String(u.role || "").toLowerCase() === "admin" && u.active !== false);
  const create = async () => {
    setBusy(true);
    try {
      const name = String(authUser.email || "").split("@")[0];
      await setDoc(doc(db, "users", authUser.uid), { uid: authUser.uid, username: name, displayName: name, email: authUser.email, role: "Admin", department: "", active: true, createdBy: "self (first Admin)", createdAt: new Date().toISOString() });
      toast("Your Admin profile was created");
    } catch (e) { toast("Could not create the profile: " + ((e && e.message) || e), "err"); }
    finally { setBusy(false); }
  };
  return (
    <div role="alert" style={{ background: "#fff3e0", border: "1px solid #ffcc80", color: "#e65100", borderRadius: 12, padding: "10px 14px", marginBottom: 16, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap", fontSize: 13 }}>
      ⚠️ <span style={{ flex: 1 }}>Your login does not have a profile yet. {hasAdmin ? "Ask the Admin to add you on the Users page." : "Create it now. The Firebase security rules need it to recognise you as the Admin."}</span>
      {!hasAdmin && <button onClick={create} disabled={busy} style={{ ...btnPrimary, margin: 0 }}>{busy ? "Creating…" : "Create my Admin profile"}</button>}
    </div>
  );
}
function ConfirmProvider({ children }) {
  const [state, setState] = useState(null);
  const ask = (msg, onOk, destructive = false, onCancel = null) => setState({ msg, onOk, destructive, onCancel });
  const close = () => setState(null);
  return (
    <ConfirmCtx.Provider value={ask}>
      {children}
      {state && (
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.45)", display:"flex", alignItems:"center", justifyContent:"center", zIndex:9999, padding:16 }}>
          <div style={{ background:"white", borderRadius:14, padding:"28px 32px", minWidth:300, maxWidth:480, maxHeight:"80vh", overflowY:"auto", boxShadow:"0 8px 32px rgba(0,0,0,0.25)", textAlign:"center" }}>
            <div style={{ fontSize:36, marginBottom:12 }}>{state.onOk ? (state.destructive ? "⚠️" : "❓") : "ℹ️"}</div>
            <div style={{ fontSize:15, fontFamily: FONT, color:"#333", marginBottom:22, lineHeight:1.5, whiteSpace:"pre-line", textAlign:"left" }}>{state.msg}</div>
            <div style={{ display:"flex", gap:10, justifyContent:"center" }}>
              {state.onOk && <button onClick={() => { close(); state.onOk(); }} style={{ background: state.destructive ? "#D32F2F" : "#1565C0", color:"white", border:"none", padding:"9px 22px", borderRadius:8, cursor:"pointer", fontFamily: FONT, fontWeight:"bold", fontSize:14 }}>
                {state.destructive ? "Delete" : "Yes"}
              </button>}
              <button onClick={() => { close(); if (state.onCancel) state.onCancel(); }} style={{ background:"#e3f2fd", color:"#1565C0", border:"1px solid #90caf9", padding:"9px 22px", borderRadius:8, cursor:"pointer", fontFamily: FONT, fontSize:14 }}>
                {state.onOk ? (state.destructive ? "Cancel" : "No") : "OK"}
              </button>
            </div>
          </div>
        </div>
      )}
    </ConfirmCtx.Provider>
  );
}


// ── Canonical key normalization ────────────────────────────────────────────
// Two values that are "the same thing" often get typed differently: "26/01"
// vs "26/1", "By Hand / Cash" vs "By Hand/Cash" vs "BY HAND/CASH", "SP01" vs
// "SP 1", "MISS" vs "Miscellaneous". Comparing raw strings with === treats
// all of these as different, which silently splits one real case/method
// into multiple rows in summaries and duplicate checks. canonicalKey() gives
// every such variant the same normalized form so matching, grouping, and
// duplicate-detection all see them as identical — the actual stored text a
// person typed is never changed, this is only used for comparisons.
const CODE_ALIASES = { "miss": "miscellaneous", "misc": "miscellaneous" };
function canonicalKey(raw) {
  if (raw === null || raw === undefined) return "";
  let s = String(raw).trim().toLowerCase().replace(/\s+/g, "");
  if (!s) return "";
  if (CODE_ALIASES[s]) s = CODE_ALIASES[s];
  // Strip leading zeros from any numeric run, per "/"-segment, so "26/01"
  // and "sp01" match "26/1" and "sp1" respectively.
  s = s.split("/").map(seg => seg.replace(/^([a-z]*)0+(\d)/i, "$1$2")).join("/");
  return s;
}

// Given a canonical key's variants, pick the "prettiest" one to display —
// prefers a known enum's proper casing/spacing, else the most common raw
// form actually seen, else whatever came first.
function prettiestVariant(variants, knownOptions = []) {
  for (const opt of knownOptions) {
    if (canonicalKey(opt) === canonicalKey(variants[0])) return opt;
  }
  const counts = {};
  variants.forEach(v => { counts[v] = (counts[v]||0) + 1; });
  return Object.entries(counts).sort((a,b) => b[1]-a[1])[0][0];
}

// Groups a list by canonical key and sums an amount per group, returning a
// plain {label: total} object — same shape as naive grouping, so it drops
// into existing rendering code unchanged. This is what merges "By Hand /
// Cash" and "By Hand/Cash" into one total instead of splitting one payment
// method across two summary lines.
function groupByCanonicalSum(items, getLabel, getAmount, knownOptions = []) {
  const buckets = {};
  items.forEach(item => {
    const raw = getLabel(item) || "Other";
    const key = canonicalKey(raw);
    if (!buckets[key]) buckets[key] = { rawLabels: [], total: 0 };
    buckets[key].rawLabels.push(raw);
    buckets[key].total += Number(getAmount(item) || 0);
  });
  const result = {};
  Object.values(buckets).forEach(b => {
    const label = prettiestVariant(b.rawLabels, knownOptions);
    result[label] = (result[label] || 0) + b.total;
  });
  return result;
}

// Same idea as groupByCanonicalSum, but keeps count and the original entries
// per group too — for summaries that list records within each group, not
// just a total (e.g. Donations by Purpose).
function groupByCanonicalFull(items, getLabel, getAmount, knownOptions = []) {
  const buckets = {};
  items.forEach(item => {
    const raw = getLabel(item) || "Other";
    const key = canonicalKey(raw);
    if (!buckets[key]) buckets[key] = { rawLabels: [], total: 0, count: 0, entries: [] };
    buckets[key].rawLabels.push(raw);
    buckets[key].total += Number(getAmount(item) || 0);
    buckets[key].count++;
    buckets[key].entries.push(item);
  });
  const result = {};
  Object.values(buckets).forEach(b => {
    const label = prettiestVariant(b.rawLabels, knownOptions);
    if (!result[label]) result[label] = { total: 0, count: 0, entries: [] };
    result[label].total += b.total;
    result[label].count += b.count;
    result[label].entries.push(...b.entries);
  });
  return result;
}


// Robust number parser for anything that came from typing, Excel import, or
// older data — strips currency symbols, commas, and stray whitespace before
// parsing, and ALWAYS returns a valid number (0 if truly unparseable). Plain
// Number("12,000") returns NaN, and NaN silently poisons every sum it's
// added into — this is what was making whole summary totals show "NaN"
// from just one messily-formatted amount. Use this everywhere an amount
// gets summed instead of raw Number(x.amount||0).
function toNum(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? 0 : n;
}
const fmt = (n) => "Rs. " + toNum(n).toLocaleString("en-PK", { minimumFractionDigits: 2 });
// Local calendar date as YYYY-MM-DD. (toISOString() uses UTC, which gave the
// wrong day — and at month ends the wrong MONTH — for anyone ahead of / behind UTC.)
const localISO = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const today = () => localISO(new Date());

// ── Loan instalments & payments ──────────────────────────────────────────────
// An instalment can now receive any number of payments (e.g. 1,500 of a 2,000
// instalment, then the other 500 later). Each payment is {id, payId, date, amount}.
// `paidAmount`, `paid` and `paidDate` are still kept up to date on the instalment
// so every older screen / print / export keeps working.
const r2 = (n) => Math.round(n * 100) / 100;
const instReceived = (i) => r2(toNum(i.paidAmount || (i.paid ? i.amount : 0)));
const instRemaining = (i) => Math.max(0, r2(toNum(i.amount) - instReceived(i)));
const byDue = (a, b) => (a.dueDate || "").localeCompare(b.dueDate || "");
// Older loans (before payments existed) become one "legacy" payment so nothing is lost.
const instPayments = (i) => Array.isArray(i.payments)
  ? i.payments
  : (instReceived(i) > 0 ? [{ id: "legacy-" + i.id, payId: "legacy-" + i.id, date: i.paidDate || i.dueDate || "", amount: instReceived(i), legacy: true }] : []);

function settleInstallment(i) {
  const payments = i.payments || [];
  const sum = r2(payments.reduce((a, p) => a + toNum(p.amount), 0));
  const need = toNum(i.amount);
  const last = payments.reduce((m, p) => (p.date && p.date > m ? p.date : m), "");
  return { ...i, payments, paidAmount: sum > 0 ? sum : "", paid: need > 0 && sum + 0.005 >= need, paidDate: last };
}

// Which instalment does a payment made on `date` belong to? The one due in that
// month if it still owes money, otherwise the oldest instalment that still owes.
function autoTargetId(installments, date) {
  const ym = String(date || "").slice(0, 7);
  const open = installments.filter((i) => instRemaining(i) > 0).sort(byDue);
  return (open.find((i) => (i.dueDate || "").slice(0, 7) === ym) || open[0] || {}).id || "";
}

// Spread one payment over the instalments: target first, then the oldest unpaid ones.
// meta = { receivedBy, recordedBy, manual, payId } — stored on every slice of the payment.
function applyLoanPayment(installments, amount, date, targetId, meta = {}) {
  let left = r2(toNum(amount));
  const payId = meta.payId || uid();
  const open = installments.filter((i) => instRemaining(i) > 0).sort(byDue);
  const first = open.find((i) => i.id === targetId);
  const order = first ? [first, ...open.filter((i) => i.id !== first.id)] : open;
  const parts = [];
  const take = {};
  for (const i of order) {
    if (left <= 0.004) break;
    const t = Math.min(left, instRemaining(i));
    take[i.id] = t;
    left = r2(left - t);
    parts.push({ instId: i.id, dueDate: i.dueDate, amount: t, after: r2(instRemaining(i) - t) });
  }
  const mk = (amt) => ({ id: uid(), payId, date, amount: amt, receivedBy: meta.receivedBy || "", recordedBy: meta.recordedBy || "", ...(meta.manual ? { manual: true } : {}) });
  const next = installments.map((i) => take[i.id]
    ? settleInstallment({ ...i, payments: [...instPayments(i), mk(take[i.id])] })
    : i);
  return { installments: next, parts, leftover: left, payId };
}

function dropLoanPayment(installments, payId) {
  return installments.map((i) => {
    const ps = instPayments(i);
    if (!ps.some((p) => (p.payId || p.id) === payId)) return i;
    return settleInstallment({ ...i, payments: ps.filter((p) => (p.payId || p.id) !== payId) });
  });
}

// One line per payment (a payment that was spread over two months is still one line).
function loanPaymentRecords(installments) {
  const map = {};
  installments.forEach((i) => instPayments(i).forEach((p) => {
    const k = p.payId || p.id;
    const r = map[k] || (map[k] = { payId: k, date: p.date || "", amount: 0, receivedBy: p.receivedBy || "", recordedBy: p.recordedBy || "", legacy: !!p.legacy, parts: [] });
    r.amount = r2(r.amount + toNum(p.amount));
    r.parts.push({ instId: i.id, dueDate: i.dueDate, amount: toNum(p.amount) });
    if (!r.receivedBy && p.receivedBy) r.receivedBy = p.receivedBy;
  }));
  return Object.values(map).sort((a, b) => (b.date || "").localeCompare(a.date || ""));
}

// An instalment that holds more money than it was ever due (e.g. 25,000 typed into a
// 4,166 instalment) — the sign that old payments were filed under the wrong months.
const isOverfilled = (installments) => installments.some((i) => instReceived(i) > toNum(i.amount) + 0.01);

// Take every payment, oldest first, and file it again by the month of its date
// (extra money rolls on to the oldest unpaid instalments). Totals never change.
// Payments that someone filed by hand to a chosen month stay where they are.
function rebuildLoanPayments(installments) {
  const free = {};
  let cur = installments.map((i) => {
    const keep = [];
    instPayments(i).forEach((p) => {
      if (p.manual) { keep.push(p); return; }
      const k = p.payId || p.id;
      const f = free[k] || (free[k] = { payId: k, date: p.date || "", amount: 0, receivedBy: p.receivedBy || "", recordedBy: p.recordedBy || "", legacy: !!p.legacy, order: Object.keys(free).length });
      f.amount = r2(f.amount + toNum(p.amount));
      if (!f.receivedBy && p.receivedBy) f.receivedBy = p.receivedBy;
    });
    return settleInstallment({ ...i, payments: keep });
  });
  Object.values(free).sort((a, b) => (a.date || "").localeCompare(b.date || "") || a.order - b.order).forEach((f) => {
    const meta = { payId: f.payId, receivedBy: f.receivedBy, recordedBy: f.recordedBy };
    const out = applyLoanPayment(cur, f.amount, f.date, autoTargetId(cur, f.date), meta);
    cur = out.installments;
    if (out.leftover > 0.004) {
      // More money than the loan — keep the surplus on the last instalment so nothing disappears.
      const last = cur.length - 1;
      cur = cur.map((i, idx) => idx === last
        ? settleInstallment({ ...i, payments: [...(i.payments || []), { id: uid(), payId: f.payId, date: f.date, amount: out.leftover, receivedBy: f.receivedBy, recordedBy: f.recordedBy }] })
        : i);
    }
  });
  return cur;
}

// All instalments cleared -> "Completed". Undo a payment -> back to "Active".
function nextLoanStatus(status, installments) {
  // 100% received = Completed (checked on the money itself, not only on the instalment ticks).
  const due = r2(installments.reduce((a, i) => a + toNum(i.amount), 0));
  const got = r2(installments.reduce((a, i) => a + instReceived(i), 0));
  if (installments.length > 0 && due > 0 && got + 0.01 >= due) return "Completed";
  return status === "Completed" ? "Active" : (status || "Active");
}

// ── Month ledger ─────────────────────────────────────────────────────────────
// Every payment belongs to the month of the DATE the user typed — never to the
// month of whatever instalment it happened to be filed against. For each month:
//   due      = instalments scheduled in that month
//   received = payments dated in that month
//   balance  = everything due up to and including that month − everything received up to it
//              (so a month someone skipped stays "still to pay" until it is made good)
const ymOf = (d) => String(d || "").slice(0, 7);
function loanLedger(loan) {
  const ims = loan.installments || [];
  const due = {}, recd = {}, pays = {}, dueDates = {};
  ims.forEach((i) => {
    const m = ymOf(i.dueDate); if (!m) return;
    due[m] = r2((due[m] || 0) + toNum(i.amount));
    if (!dueDates[m] || i.dueDate < dueDates[m]) dueDates[m] = i.dueDate;
  });
  loanPaymentRecords(ims).forEach((r) => {
    const m = ymOf(r.date) || ymOf((r.parts[0] || {}).dueDate);
    if (!m) return;
    recd[m] = r2((recd[m] || 0) + r.amount);
    (pays[m] = pays[m] || []).push(r);
  });
  const months = Array.from(new Set([...Object.keys(due), ...Object.keys(recd)])).sort();
  let cd = 0, cr = 0;
  return months.map((ym) => {
    const arrears = Math.max(0, r2(cd - cr));
    cd = r2(cd + (due[ym] || 0)); cr = r2(cr + (recd[ym] || 0));
    return { ym, due: due[ym] || 0, dueDate: dueDates[ym] || "", received: recd[ym] || 0, payments: pays[ym] || [], arrears, balance: r2(cd - cr) };
  });
}
// The ledger line of one month. A month with no instalment and no payment still shows up
// (as pure arrears) while the borrower still owes money from earlier months.
function ledgerAt(loan, ym, limitYM) {
  const rows = loanLedger(loan);
  const row = rows.find((r) => r.ym === ym);
  if (row) return row;
  if (ym > limitYM) return null;
  const before = rows.filter((r) => r.ym < ym);
  const last = before[before.length - 1];
  if (!last || last.balance <= 0.004) return null;
  return { ym, due: 0, dueDate: "", received: 0, payments: [], arrears: last.balance, balance: last.balance };
}
// A ledger line shaped like an instalment, so the existing tables / chips can show it.
const monthInst = (loan, row) => ({
  id: loan.id + "|" + row.ym, ym: row.ym, dueDate: row.dueDate, amount: String(row.due), paidAmount: row.received || "",
  paid: row.balance <= 0.004, due: row.due, received: row.received, arrears: row.arrears, balance: row.balance,
  paidDate: row.payments.reduce((m, p) => ((p.date || "") > m ? p.date : m), ""),
  payments: row.payments.map((r) => ({ id: r.payId, payId: r.payId, date: r.date, amount: r.amount, receivedBy: r.receivedBy })),
});
const owedOf = (m) => (m.balance !== undefined ? Math.max(0, m.balance) : instRemaining(m));
// How much is "this month's" part of what is owed (the rest is older arrears).
const thisMonthPart = (m) => Math.min(owedOf(m), Math.max(0, r2(m.due - m.received)));

// One record per borrower's loan. When the borrower takes MORE money it is added to the
// same record as another "advance" (its own date, amount and months). Older records that
// never had one are treated as a single advance made on the loan's date.
function advancesOf(loan) {
  return Array.isArray(loan.advances) && loan.advances.length
    ? loan.advances
    : [{ id: "base", date: loan.date || "", amount: toNum(loan.amount), months: Number(loan.months) || (loan.installments || []).length || 0, purpose: loan.purpose || "" }];
}


// ── Date display: "02 Oct 2026" ──────────────────────────────────────────────
// Stored values stay as YYYY-MM-DD (so sorting, filtering and imports keep
// working exactly as before). These helpers are used only when a date is
// SHOWN to a person — on screen, in print previews, and in CSV exports.
const DATE_MONS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
function fmtDate(v) {
  if (!v) return "";
  let y, m, d;
  if (v instanceof Date) {
    if (isNaN(v)) return "";
    y = v.getFullYear(); m = v.getMonth() + 1; d = v.getDate();
  } else {
    const mt = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (!mt) return String(v); // not a recognised date — show as typed
    y = +mt[1]; m = +mt[2]; d = +mt[3];
  }
  if (m < 1 || m > 12) return String(v);
  return `${String(d).padStart(2, "0")} ${DATE_MONS[m - 1]} ${y}`;
}
// "2026-10" -> "Oct 2026"
function fmtMonth(ym) {
  const mt = String(ym || "").match(/^(\d{4})-(\d{2})$/);
  return mt && +mt[2] >= 1 && +mt[2] <= 12 ? `${DATE_MONS[+mt[2] - 1]} ${mt[1]}` : (ym || "");
}
// ISO timestamp -> "17 Oct 2026, 10:40 PM"
function fmtDateTime(iso) {
  if (!iso) return "";
  const d = new Date(iso);
  if (isNaN(d)) return String(iso);
  return `${fmtDate(d)}, ${d.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" })}`;
}


// ── Mobile layout ────────────────────────────────────────────────────────────
// Everything below 768px wide (phones). Desktop is untouched.
//  • Sidebar becomes a slide-out menu + a top bar + a bottom tab bar
//  • Two-column "form | list" screens stack into one column
//  • Tables turn into one card per row (label on the left, value on the right)
//  • Fields use 16px text so phones don't zoom in when you tap them
// ── Look & feel ──────────────────────────────────────────────────────────────
// Latin text uses Inter (or the phone's own UI font); Urdu falls through to Jameel Noori Nastaleeq.
// Urdu letters use Jameel Noori Nastaleeq (installed on the device, or the file /fonts/JameelNooriNastaleeq.ttf if you add it),
// then Noto Nastaliq Urdu (same Nastaleeq style, loaded from Google Fonts). Latin letters always stay Inter.
const FONT = "Inter,'ROH Jameel','Noto Nastaliq Urdu','Segoe UI',Roboto,system-ui,-apple-system,'Helvetica Neue',Arial,sans-serif";
const APP_CSS = `
@font-face{font-family:"ROH Jameel";src:local("Jameel Noori Nastaleeq"),local("JameelNooriNastaleeq"),local("Jameel Noori Nastaleeq Regular"),url("/fonts/JameelNooriNastaleeq.ttf") format("truetype");unicode-range:U+0600-06FF,U+0750-077F,U+FB50-FDFF,U+FE70-FEFF;font-display:swap}
html,body{margin:0;background:#f3f6fb;-webkit-font-smoothing:antialiased;text-rendering:optimizeLegibility}
#roh-main{font-size:14px;color:#263238}
#roh-main h1,#roh-main h2,#roh-main h3{letter-spacing:-.01em}
#roh-main input:focus,#roh-main select:focus,#roh-main textarea:focus{border-color:#1565C0!important;box-shadow:0 0 0 3px rgba(21,101,192,.16)}
#roh-main button{transition:filter .15s,transform .06s,box-shadow .15s}
#roh-main button:hover:not(:disabled){filter:brightness(.95)}
#roh-main button:active:not(:disabled){transform:translateY(1px)}
#roh-main button:disabled{opacity:.5;cursor:not-allowed}
#roh-main table{font-variant-numeric:tabular-nums}
#roh-main th{letter-spacing:.01em}
@media (min-width:769px){
#roh-main table.roh-list thead tr{background:#0d47a1!important}
#roh-main table.roh-list thead th{color:#fff!important;font-weight:600;padding:10px!important;white-space:nowrap;border:none!important}
#roh-main table.roh-list tbody tr{border-bottom:1px solid #e3e8ef!important}
#roh-main table.roh-list tbody tr:nth-child(even){background:#f7faff}
#roh-main table.roh-list tbody tr:hover{background:#eaf3fe}
#roh-main table.roh-list td{padding-top:8px;padding-bottom:8px}
#roh-main table.roh-list tfoot tr{background:#e3f2fd;font-weight:700;border-top:2px solid #0d47a1}
}
.roh-glass{background:rgba(255,255,255,.62)!important;-webkit-backdrop-filter:blur(14px) saturate(160%);backdrop-filter:blur(14px) saturate(160%);border:1px solid rgba(255,255,255,.78)}
@supports not ((backdrop-filter:blur(1px)) or (-webkit-backdrop-filter:blur(1px))){.roh-glass{background:#fff!important}}
@media (prefers-reduced-transparency:reduce){.roh-glass{background:#fff!important;-webkit-backdrop-filter:none;backdrop-filter:none}}
.roh-dash{position:relative;isolation:isolate}
.roh-dash::before{content:"";position:absolute;z-index:-1;left:-24px;right:-24px;top:-24px;height:760px;pointer-events:none;background:radial-gradient(460px 300px at 8% 12%,rgba(21,101,192,.38),transparent 70%),radial-gradient(400px 280px at 66% 4%,rgba(194,24,91,.24),transparent 70%),radial-gradient(460px 320px at 96% 34%,rgba(0,150,136,.30),transparent 70%),radial-gradient(420px 300px at 22% 62%,rgba(255,152,0,.24),transparent 70%),radial-gradient(420px 300px at 70% 70%,rgba(103,58,183,.22),transparent 70%)}
:focus-visible{outline:3px solid #ffb300!important;outline-offset:2px}
.roh-skip{position:absolute;left:-999px;top:8px;background:#fff;color:#0d47a1;padding:8px 14px;border-radius:8px;z-index:10000;font-weight:700;text-decoration:none;box-shadow:0 2px 10px rgba(0,0,0,.3)}
.roh-skip:focus{left:8px}
#roh-main[data-zoom="115"]{zoom:1.15}
#roh-main[data-zoom="130"]{zoom:1.3}
#roh-main[data-zoom="150"]{zoom:1.5}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important;scroll-behavior:auto!important}}
@media (max-width:768px){#roh-main button,#roh-main select,#roh-main input:not([type=checkbox]):not([type=radio]){min-height:38px}}
body.roh-ur #roh-main,body.roh-ur .roh-side,body.roh-ur .roh-top,body.roh-ur .roh-bottom{line-height:2.05}
body.roh-ur button,body.roh-ur th,body.roh-ur td,body.roh-ur label{line-height:1.9}
html.roh-dark{filter:invert(1) hue-rotate(180deg);color-scheme:dark;background:#fff}
html.roh-dark body{background:#e9eef4}
html.roh-dark img,html.roh-dark video,html.roh-dark canvas,html.roh-dark iframe{filter:invert(1) hue-rotate(180deg)}
body.roh-hc #roh-main{color:#000}
body.roh-hc .roh-glass{background:#fff!important;-webkit-backdrop-filter:none;backdrop-filter:none;border:2px solid #263238}
body.roh-hc .roh-dash::before{display:none}
body.roh-hc #roh-main input,body.roh-hc #roh-main select,body.roh-hc #roh-main textarea{border:2px solid #263238!important;color:#000}
body.roh-hc #roh-main button{border:2px solid currentColor!important}
body.roh-hc #roh-main table.roh-list thead tr{background:#000!important}
body.roh-hc #roh-main a{text-decoration:underline}
body.roh-hc #roh-main [style*="rgb(102, 116, 128)"],body.roh-hc #roh-main [style*="rgb(120, 144, 156)"],body.roh-hc #roh-main [style*="rgb(84, 110, 122)"],body.roh-hc #roh-main [style*="color: rgb(136, 136, 136)"],body.roh-hc #roh-main [style*="color: rgb(102, 102, 102)"],body.roh-hc #roh-main [style*="color: rgb(119, 119, 119)"]{color:#111!important}
.roh-page{animation:rohIn .25s ease both}
@keyframes rohIn{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
.roh-stats>div{transition:transform .15s,box-shadow .15s}
.roh-stats>div:hover{transform:translateY(-2px);box-shadow:0 8px 20px rgba(13,71,161,.14)!important}
.roh-navgroup{font-size:10px;letter-spacing:.12em;text-transform:uppercase;opacity:.55;padding:14px 12px 4px;font-weight:600}
.roh-navbtn{transition:background .15s}
.roh-navbtn:hover{background:rgba(255,255,255,.1)!important}
*::-webkit-scrollbar{width:8px;height:8px}
*::-webkit-scrollbar-thumb{background:#c5d0dc;border-radius:8px}
*::-webkit-scrollbar-thumb:hover{background:#a9b8c8}
.roh-toasts{position:fixed;left:50%;transform:translateX(-50%);bottom:24px;z-index:9999;display:flex;flex-direction:column;gap:8px;align-items:center;pointer-events:none;width:calc(100% - 24px);max-width:420px}
.roh-toast{pointer-events:auto;display:flex;align-items:center;gap:10px;background:#263238;color:#fff;padding:10px 16px;border-radius:10px;font-size:13px;font-weight:500;box-shadow:0 8px 24px rgba(0,0,0,.28);animation:rohIn .2s ease both;max-width:100%}
.roh-toast.err{background:#b71c1c}
.roh-toast.ok::before{content:"✓";display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;background:#43a047;font-size:12px;flex:none}
.roh-toast.err::before{content:"!";display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;background:rgba(255,255,255,.25);font-weight:700;font-size:12px;flex:none}
.roh-offline{position:fixed;top:0;left:0;right:0;z-index:9998;background:#ef6c00;color:#fff;text-align:center;font-size:12.5px;font-weight:600;padding:6px 10px;box-shadow:0 2px 8px rgba(0,0,0,.25)}
@media (max-width:768px){.roh-toasts{bottom:78px}.roh-offline{top:52px}}
@media print{.roh-toasts,.roh-offline{display:none}}
`;

// Name of the person printing, added to printed footers ("Prepared by").
let PRINT_USER = "";
const prepLine = () => (PRINT_USER ? " — Prepared by: " + String(PRINT_USER).replace(/&/g, "&amp;").replace(/</g, "&lt;") : "");

// Friendly "nothing here yet" block used inside empty tables and lists.
function Empty({ text = "No records yet", hint, icon = "📭" }) {
  return (
    <div style={{ padding: "26px 12px", textAlign: "center", color: "#90a4ae" }}>
      <div style={{ fontSize: 30, marginBottom: 4 }}>{icon}</div>
      <div style={{ fontSize: 13.5, fontWeight: 600, color: "#607d8b" }}>{text}</div>
      {hint && <div style={{ fontSize: 12, marginTop: 3 }}>{hint}</div>}
    </div>
  );
}

// English → Urdu. Matched on the exact visible text (emoji / "*" / ":" around it are kept).
const UR = {
  // menu & groups
  "Dashboard":"ڈیش بورڈ","Ledgers":"کھاتے","Cash ledger":"کیش کھاتہ","Customer ledger":"گاہکوں کا کھاتہ","Monthly summary":"ماہانہ خلاصہ","Spent":"خرچ","Calendar":"کیلنڈر","Production & Sales":"تیاری اور فروخت","Rate list":"ریٹ لسٹ","Orders & sales":"آرڈر اور فروخت","Customer":"گاہک","Delivery date":"ڈلیوری کی تاریخ","Paid":"ادا شدہ","Upcoming events":"آنے والے پروگرام","Students":"طلبہ","Attendance":"حاضری","Present":"حاضر","Absent":"غیر حاضر","Leave":"رخصت","School":"اسکول","Stitching Centre":"سلائی سینٹر","IT Centre":"آئی ٹی سینٹر","Class":"جماعت","Father name":"والد کا نام","Male":"مرد","Female":"خاتون","Reg No":"رجسٹریشن نمبر","Left":"چھوڑ گئے","Not marked":"نشان نہیں لگا","Mark all present":"سب حاضر","Admission date":"داخلے کی تاریخ","Search":"تلاش","Receivings":"وصولیاں","Expenses":"اخراجات","Summary":"خلاصہ","Cases":"کیسز","Loans":"قرضے","Donations":"عطیات",
  "Requests":"درخواستیں","Department requests":"شعبوں کی درخواستیں","New request":"نئی درخواست","Send request":"درخواست بھیجیں","Needed by":"درکار تاریخ","Approve":"منظور کریں","Reject":"مسترد کریں","In progress":"جاری","Needs decision":"فیصلہ درکار",
  "Work Plan":"ورک پلان","Change password":"پاس ورڈ تبدیل کریں","Current password":"موجودہ پاس ورڈ","New password":"نیا پاس ورڈ","Repeat new password":"نیا پاس ورڈ دوبارہ لکھیں","Show passwords":"پاس ورڈ دکھائیں","Update now":"ابھی اپڈیٹ کریں","Stay signed in":"سائن ان رہیں","Version":"ورژن","Guardian CNIC":"سرپرست کا شناختی کارڈ","Add photo":"تصویر لگائیں","Change photo":"تصویر بدلیں","Crop & use":"کاٹیں اور استعمال کریں","Use whole photo":"پوری تصویر استعمال کریں","Turn left":"بائیں گھمائیں","Turn right":"دائیں گھمائیں","Square":"چوکور","Free":"آزاد","ID card":"شناختی کارڈ",
  "How to use this page":"اس صفحے کو کیسے استعمال کریں",
  "Students: add each student once (name, class or course, phone). Their registration number is made for you. A photo can be added and cropped.":"طلبہ: ہر طالب علم ایک بار درج کریں (نام، کلاس یا کورس، فون)۔ رجسٹریشن نمبر خود بن جاتا ہے۔ تصویر لگا کر کاٹی بھی جا سکتی ہے۔",
  "Attendance: pick the date, tap Present, Absent or Leave for each student, then press Save attendance. Mark all present does the rest in one tap.":"حاضری: تاریخ چنیں، ہر طالب علم کے لیے حاضر، غیر حاضر یا رخصت دبائیں، پھر حاضری محفوظ کریں دبائیں۔ سب حاضر کا بٹن باقی سب کو ایک ہی بار میں حاضر کر دیتا ہے۔",
  "Monthly report: every student's attendance for a month. Print it or save it as CSV.":"ماہانہ رپورٹ: ایک مہینے کی ہر طالب علم کی حاضری۔ اسے پرنٹ کریں یا CSV میں محفوظ کریں۔",
  "Ledgers: write the department's expenses and income. The balance is worked out for you.":"کھاتے: شعبے کے اخراجات اور آمدن لکھیں۔ بقایا رقم خود نکل آتی ہے۔",
  "Production & Sales: record each order or sale with its garments, take an advance and later payments, and move it from Received to Delivered.":"پروڈکشن اور سیلز: ہر آرڈر یا فروخت کو کپڑوں سمیت لکھیں، پیشگی اور بعد کی ادائیگیاں درج کریں، اور اسے وصول شدہ سے ڈیلیور شدہ تک لے جائیں۔",
  "Calendar: events added here also appear in the Admin's Daily Tasks and on the Dashboard.":"کیلنڈر: یہاں لکھے گئے پروگرام ایڈمن کے روزانہ کام اور ڈیش بورڈ پر بھی آ جاتے ہیں۔",
  "Need repairs, supplies or something by a date? Send it to the Admin from the Requests page.":"مرمت، سامان یا کسی تاریخ تک کوئی چیز چاہیے؟ درخواستیں کے صفحے سے ایڈمن کو بھیجیں۔",
  "Type the task, choose the department and in-charge, then press Add task. Details are optional.":"کام لکھیں، شعبہ اور انچارج چنیں، پھر کام شامل کریں دبائیں۔ تفصیل لکھنا ضروری نہیں۔",
  "On each task tap Pending, In Progress or Done. Everyone can do this.":"ہر کام پر زیر التوا، جاری یا مکمل دبائیں۔ یہ ہر کوئی کر سکتا ہے۔",
  "Tasks that were not finished show a banner so you can bring them to today, or send one to tomorrow.":"جو کام مکمل نہ ہوئے ہوں ان کا بینر آتا ہے تاکہ آپ انہیں آج پر لا سکیں یا کل پر بھیج دیں۔",
  "Approved requests and School calendar events are added here by themselves.":"منظور شدہ درخواستیں اور اسکول کیلنڈر کے پروگرام یہاں خود شامل ہو جاتے ہیں۔",
  "Press New request, write what is needed and the date you need it by.":"نئی درخواست دبائیں، لکھیں کیا چاہیے اور کس تاریخ تک چاہیے۔",
  "Choose Urgent only when it cannot wait.":"فوری صرف تب چنیں جب انتظار نہ ہو سکے۔",
  "The Admin will approve or reject it. You will see the answer here, and a red number on the menu.":"ایڈمن اسے منظور یا مسترد کرے گا۔ جواب یہاں نظر آئے گا اور مینو پر سرخ نمبر بھی آئے گا۔",
  "Approve, reject or complete each request. Approved ones are added to Daily Tasks for the date they are needed.":"ہر درخواست کو منظور، مسترد یا مکمل کریں۔ منظور شدہ درخواست ضرورت کی تاریخ پر روزانہ کام میں شامل ہو جاتی ہے۔",
  "When you complete a request you can record its real cost in that department's ledger.":"درخواست مکمل کرتے وقت اس کا اصل خرچ اس شعبے کے کھاتے میں درج کیا جا سکتا ہے۔",
  "Tap a day to see its events, and press New event to add one.":"کسی دن پر دبا کر اس کے پروگرام دیکھیں، اور نیا پروگرام شامل کرنے کے لیے نیا پروگرام دبائیں۔",
  "Choose when to be reminded: on the day, or up to 2 weeks before. Reminders show on the Dashboard.":"یاد دہانی کا وقت چنیں: اسی دن یا دو ہفتے پہلے تک۔ یاد دہانی ڈیش بورڈ پر نظر آتی ہے۔",
  "Yearly events (like a founders day) repeat by themselves every year.":"سالانہ پروگرام (جیسے یوم تاسیس) ہر سال خود دہرائے جاتے ہیں۔",
  "School events are also added to Daily Tasks for that date.":"اسکول کے پروگرام اس تاریخ کے لیے روزانہ کام میں بھی شامل ہو جاتے ہیں۔",
"Daily Tasks":"روزانہ کام","Serial Numbers":"سیریل نمبرز","Users":"صارفین","Backup":"بیک اپ","Overview":"جائزہ","Finance":"مالیات",
  "Welfare":"فلاح و بہبود","Work":"کام","Admin":"منتظم","Manager":"مینیجر","Viewer":"صرف دیکھنے والا","Home":"ہوم","Receipts":"رسیدیں","More":"مزید","Menu":"مینو",
  "NGO Management":"این جی او مینجمنٹ","NGO Management System":"این جی او مینجمنٹ سسٹم","Ray of Hope NGO Management System":"رے آف ہوپ این جی او مینجمنٹ سسٹم",
  "Logged in as":"لاگ ان بطور","Logout":"لاگ آؤٹ","Text size":"تحریر کا سائز","High contrast":"زیادہ کنٹراسٹ","Dark mode":"ڈارک موڈ","Dark mode: ON":"ڈارک موڈ: چالو","High contrast: ON":"زیادہ کنٹراسٹ: چالو","Skip to main content":"مرکزی صفحے پر جائیں",
  // common words / buttons
  "Cancel":"منسوخ","Edit":"ترمیم","Del":"حذف","Delete":"حذف کریں","Remove":"ہٹائیں","Close":"بند کریں","Save":"محفوظ کریں","Add":"شامل کریں","Update":"اپڈیٹ کریں","Clear":"صاف کریں",
  "Yes":"ہاں","No":"نہیں","OK":"ٹھیک ہے","Print":"پرنٹ","Reload app":"ایپ دوبارہ کھولیں","Try again":"دوبارہ کوشش کریں","Show less":"کم دکھائیں","Generate":"بنائیں",
  "Print Preview":"پرنٹ پیش منظر","Download":"ڈاؤن لوڈ","Open Loans":"قرضے کھولیں","Open Donations":"عطیات کھولیں","Open Cases":"کیسز کھولیں","Open Expenses":"اخراجات کھولیں","Open Receivings":"وصولیاں کھولیں","Open Work Plan":"ورک پلان کھولیں","Open Tasks":"کام کھولیں",
  "History":"تاریخچہ","Back to search":"تلاش پر واپس","Search...":"تلاش...","Reset password":"پاس ورڈ ری سیٹ","Activate":"فعال کریں","Deactivate":"غیر فعال کریں","Add user":"صارف شامل کریں","Add a new user":"نیا صارف شامل کریں","Edit user":"صارف میں ترمیم",
  "Back up now":"ابھی بیک اپ لیں","Take a backup now":"ابھی بیک اپ لیں","Backup is due.":"بیک اپ کا وقت ہو گیا ہے۔","Forgot password?":"پاس ورڈ بھول گئے؟","Remember me":"مجھے یاد رکھیں","Login":"لاگ ان","Sign in":"لاگ ان",
  // fields
  "Date":"تاریخ","Description":"تفصیل","Category":"زمرہ","Notes":"نوٹس","Note":"نوٹ","Address":"پتہ","Mobile":"موبائل","Mobile No":"موبائل نمبر","Mobile No.":"موبائل نمبر","Phone":"فون","Case No":"کیس نمبر","Case No.":"کیس نمبر",
  "Status":"حالت","Amount":"رقم","Name":"نام","Full name":"پورا نام","Purpose":"مقصد","Received By":"وصول کنندہ","Received by":"وصول کنندہ","Paid To":"ادا کردہ بنام","TOTAL":"کل","Total":"کل","Grand Total":"کل میزان",
  "District":"ضلع","Tehsil":"تحصیل","Tehsil / District":"تحصیل / ضلع","Reference":"حوالہ","Serial No":"سیریل نمبر","Serial No.":"سیریل نمبر","Sr. No.":"نمبر شمار","CNIC":"شناختی کارڈ","CNIC No":"شناختی کارڈ نمبر","CNIC No.":"شناختی کارڈ نمبر",
  "Focal Person":"فوکل پرسن","Loan":"قرض","Method":"طریقہ","Month":"مہینہ","Year":"سال","Remaining":"باقی","Role":"کردار","Email":"ای میل","Password":"پاس ورڈ","Type":"قسم","Title":"عنوان","Details":"تفصیلات","Priority":"ترجیح",
  "Normal":"عام","Urgent":"فوری","Today":"آج","Department":"شعبہ","In-charge":"انچارج","Task":"کام","Assigned To":"مقرر کردہ","Source":"ذریعہ","Donor":"عطیہ دہندہ","Donor Name":"عطیہ دہندہ کا نام","Donor Phone":"عطیہ دہندہ کا فون",
  "Borrower":"قرض دار","Borrower Name":"قرض دار کا نام","Loan Amount":"قرض کی رقم","Loan Amount (Rs.)":"قرض کی رقم (روپے)","Amount (Rs.)":"رقم (روپے)","Instalment":"قسط","Due Date":"واجب الادا تاریخ","Due date":"واجب الادا تاریخ",
  "Sponsored By":"کفالت کنندہ","Sponsored Amount":"کفالت کی رقم","Verified By":"تصدیق کنندہ","Approved By":"منظور کنندہ","Title of the Case":"کیس کا عنوان","What Has Been Done?":"کیا کیا گیا؟","Date of Completion":"تکمیل کی تاریخ",
  "Total Amount":"کل رقم","Total Amount Used":"کل استعمال شدہ رقم","Case Detail":"کیس کی تفصیل","Initial Form":"ابتدائی فارم","Important Facts":"اہم حقائق","Important Facts:":"اہم حقائق:","Facebook Link":"فیس بک لنک","Posted":"پوسٹ ہو چکا",
  "Verification":"تصدیق","Active":"فعال","Completed":"مکمل","Pending":"زیر التواء","Rejected":"مسترد","Closed":"بند","Overdue":"تاخیر شدہ","OVERDUE":"تاخیر شدہ","Defaulted":"نادہندہ","Done":"مکمل","In Progress":"جاری","in progress":"جاری","pending":"زیر التواء","done":"مکمل","stopped":"بند",
  "Anonymous":"گمنام","Anonymous Donor":"گمنام عطیہ دہندہ","Campaign":"مہم","Campaigns":"مہمات","Monthly Donors":"ماہانہ عطیہ دہندگان","Special Donation Campaigns":"خصوصی عطیاتی مہمات","All Donations":"تمام عطیات","Target":"ہدف","Arranged":"جمع شدہ",
  "Cash / By Hand":"نقد / ہاتھ سے","Bank Transfer":"بینک ٹرانسفر","Cheque":"چیک","EasyPaisa":"ایزی پیسہ","JazzCash":"جاز کیش","Sadapay":"سادہ پے",
  "Zakat":"زکوٰۃ","Sadqa":"صدقہ","Fitrana":"فطرانہ","Other":"دیگر","Food":"خوراک","Medical":"طبی","Education":"تعلیم",
  // dashboard
  "Needs attention today":"آج توجہ طلب امور","Overdue loan instalments":"تاخیر شدہ قرض کی اقساط","Monthly donors yet to give":"ماہانہ عطیہ دہندگان جن کا عطیہ باقی ہے","Late daily tasks":"تاخیر شدہ روزانہ کام",
  "Nobody is behind.":"کوئی تاخیر کا شکار نہیں۔","Everyone has given this month.":"اس ماہ سب نے عطیہ دے دیا ہے۔","No late tasks.":"کوئی تاخیر شدہ کام نہیں۔","All time":"تمام وقت",
  "General Ledger":"جنرل لیجر","Loan Ledger":"قرض لیجر","Receivings by category":"زمرہ وار وصولیاں","Expenses by category":"زمرہ وار اخراجات","Donations by purpose":"مقصد کے لحاظ سے عطیات",
  "Recent Receivings":"حالیہ وصولیاں","Recent Expenses":"حالیہ اخراجات","Net (Rec − Exp)":"خالص (وصولی − اخراجات)","Running balance":"جاری بیلنس","Loans given":"دیے گئے قرضے","Loan recovered":"قرض کی وصولی",
  "Opening balance":"ابتدائی بیلنس","Closing balance":"اختتامی بیلنس","Loan given":"دیا گیا قرض","Recovered":"وصول شدہ","Entries":"اندراجات","Share":"حصہ","Borrower / Serial":"قرض دار / سیریل","Loan no.":"قرض نمبر",
  "Total Receivings":"کل وصولیاں","Total Expenses":"کل اخراجات","Balance":"بیلنس","Active Cases":"فعال کیسز","Total Donations":"کل عطیات","Total Loans":"کل قرضے","Loan Recovered":"وصول شدہ قرض","Loan Outstanding":"بقایا قرض","Total Records":"کل ریکارڈ","Pending Only":"صرف زیر التواء",
  // search & history
  "Start typing to search everything at once":"سب کچھ ایک ساتھ تلاش کرنے کے لیے لکھنا شروع کریں","Full history (oldest first)":"مکمل تاریخچہ (پرانا پہلے)","Cases registered":"رجسٹرڈ کیسز","Still owes":"ابھی واجب الادا","Donated":"عطیہ دیا",
  "Instalment received":"وصول شدہ قسط","Spent on case":"کیس پر خرچ","Donation":"عطیہ","What":"کیا","No.":"نمبر",
  // loans
  "Loans — Monthly Tracker":"قرضے — ماہانہ ٹریکر","Total to Collect":"کل وصولی","Total Paid":"کل ادا شدہ","Total Loan":"کل قرض","Still to pay":"ابھی ادا کرنا ہے","Received":"وصول شدہ","Received on":"وصولی کی تاریخ","Borrower Signature":"قرض دار کے دستخط",
  "Guarantor":"ضامن","Authorized Signatory":"مجاز دستخط کنندہ","Collected":"جمع شدہ","Amount Collected":"جمع شدہ رقم","Amount Received":"وصول شدہ رقم","Recovery Progress":"وصولی کی پیش رفت","Repayment Progress":"ادائیگی کی پیش رفت",
  "Ray of Hope":"رے آف ہوپ","RAY OF HOPE":"رے آف ہوپ","Ray of Hope Foundation":"رے آف ہوپ فاؤنڈیشن","Ray Of Hope Foundation":"رے آف ہوپ فاؤنڈیشن","RAY OF HOPE FOUNDATION":"رے آف ہوپ فاؤنڈیشن","Ray of Hope Initial Form":"رے آف ہوپ ابتدائی فارم","Ray Of Hope Initial Form":"رے آف ہوپ ابتدائی فارم",
  "Ray of Hope — Loan Collection Sheet":"رے آف ہوپ — قرض وصولی شیٹ",
  // tasks / work plan
  "Add task":"کام شامل کریں","Pending / In Progress / Done":"زیر التواء / جاری / مکمل","Move to tomorrow":"کل پر منتقل کریں","All departments":"تمام شعبے","All in-charges":"تمام انچارج",
  // users / backup / generic messages
  "No records":"کوئی ریکارڈ نہیں","No records found":"کوئی ریکارڈ نہیں ملا","No records yet":"ابھی کوئی ریکارڈ نہیں","No cases found":"کوئی کیس نہیں ملا","No serials found":"کوئی سیریل نہیں ملا","No users yet":"ابھی کوئی صارف نہیں","No donation records found":"کوئی عطیہ نہیں ملا",
  "Saved":"محفوظ ہو گیا","Changes saved":"تبدیلیاں محفوظ ہو گئیں","Deleted":"حذف ہو گیا","Copied":"کاپی ہو گیا","Something went wrong on this screen":"اس صفحے پر کچھ خرابی ہو گئی","Loading Ray of Hope...":"رے آف ہوپ کھل رہا ہے...",
  "Only an Admin can delete records.":"صرف منتظم ریکارڈ حذف کر سکتا ہے۔","All clear":"سب ٹھیک ہے","Full backup":"مکمل بیک اپ","Backup & Restore":"بیک اپ اور بحالی","Restore from a backup file (Admin only)":"بیک اپ فائل سے بحال کریں (صرف منتظم)",
  "Nothing found":"کچھ نہیں ملا","Cases, Loans, Donations":"کیسز، قرضے، عطیات","Prepared by":"تیار کنندہ","Printed":"پرنٹ کی تاریخ","Generated":"تیار کردہ",
};
const UR_PAT = [
  [/^Receivings — (.+)$/, "وصولیاں — $1"], [/^Expenses — (.+)$/, "اخراجات — $1"], [/^Donations — (.+)$/, "عطیات — $1"], [/^Loans given — (.+)$/, "دیے گئے قرضے — $1"], [/^Loan recovered — (.+)$/, "وصول شدہ قرض — $1"],
  [/^Cases registered — (.+)$/, "رجسٹرڈ کیسز — $1"], [/^Daily tasks done — (.+)$/, "مکمل روزانہ کام — $1"], [/^Records — (.+)$/, "ریکارڈ — $1"], [/^Closing balance (.+)$/, "اختتامی بیلنس $1"],
  [/^Loan outstanding at end of (.+)$/, "$1 کے اختتام پر بقایا قرض"], [/^Brought forward (.+)$/, "گزشتہ سے منتقل $1"], [/^(\d+) entr(?:y|ies)$/, "$1 اندراجات"], [/^(\d+) donations?$/, "$1 عطیات"], [/^(\d+) payments?$/, "$1 ادائیگیاں"], [/^(\d+) loans?$/, "$1 قرضے"],
  [/^Ray of Hope NGO — figures for (.+)$/, "رے آف ہوپ این جی او — $1 کے اعداد و شمار"], [/^Show all (\d+)$/, "تمام $1 دکھائیں"], 
  [/^overdue (\d+) days? \(since (.+)\)$/, "$1 دن سے تاخیر ($2 سے)"], [/^(\d+) days? late$/, "$1 دن تاخیر"], [/^(.+) to collect$/, "وصول کرنا ہے: $1"], [/^Text size (\d+)%$/, "تحریر کا سائز $1%"], [/^Case (.+)$/, "کیس $1"], [/^Loan no\. (.+)$/, "قرض نمبر $1"], [/^Donation no\. (.+)$/, "عطیہ نمبر $1"],
];

// ── Urdu mode ────────────────────────────────────────────────────────────────
let LANG = "en";
const urText = (raw) => {
  const core = String(raw).trim(); if (!core || !/[A-Za-z]/.test(core)) return null;
  const lead = (core.match(/^[^A-Za-z0-9]*/) || [""])[0];
  let rest = core.slice(lead.length), tail = "";
  const t = rest.match(/(\s*[*:…]+|\s*\.\.\.)$/); if (t) { tail = t[0]; rest = rest.slice(0, rest.length - tail.length); }
  let out = UR[rest];
  if (!out) for (const [re, to] of UR_PAT) if (re.test(rest)) { out = rest.replace(re, to); break; }
  return out ? String(raw).replace(core, lead + out + tail) : null;
};
// Printed pages: translate the text between tags
const URDU_PRINT_CSS = '<style>@font-face{font-family:"ROH Jameel";src:local("Jameel Noori Nastaleeq"),local("JameelNooriNastaleeq"),local("Jameel Noori Nastaleeq Regular"),url("/fonts/JameelNooriNastaleeq.ttf") format("truetype");unicode-range:U+0600-06FF,U+0750-077F,U+FB50-FDFF,U+FE70-FEFF}body,td,th,div,span,p,h1,h2,h3{font-family:"ROH Jameel","Noto Nastaliq Urdu",Inter,"Segoe UI",Arial,sans-serif}td,th,p,div{line-height:1.9}</style>';
const urHTML = (html) => {
  if (LANG !== "ur") return html;
  const out = String(html).replace(/>([^<>]+)</g, (m, t) => { const r = urText(t); return r ? ">" + r + "<" : m; });
  return /<\/head>/i.test(out) ? out.replace(/<\/head>/i, URDU_PRINT_CSS + "</head>") : URDU_PRINT_CSS + out;
};
function useUrduMode(lang) {
  useEffect(() => {
    LANG = lang;
    document.documentElement.lang = lang === "ur" ? "ur" : "en";
    document.body.classList.toggle("roh-ur", lang === "ur");
    const seen = new WeakMap(); // text node -> { en, ur }
    const attrs = ["placeholder", "title", "aria-label"];
    const origAttr = new WeakMap();
    const doText = (n) => {
      const cur = n.nodeValue, rec = seen.get(n);
      if (rec && rec.ur === cur) return; // our own write
      const tr = urText(cur);
      if (tr && tr !== cur) { seen.set(n, { en: cur, ur: tr }); n.nodeValue = tr; } else if (rec) seen.delete(n);
    };
    const doAttr = (el) => attrs.forEach((a) => {
      const v = el.getAttribute && el.getAttribute(a); if (!v) return;
      const rec = origAttr.get(el) || {}; if (rec[a] && rec[a].ur === v) return;
      const tr = urText(v); if (tr && tr !== v) { rec[a] = { en: v, ur: tr }; origAttr.set(el, rec); el.setAttribute(a, tr); }
    });
    const walk = (root) => {
      if (root.nodeType === 3) { doText(root); return; }
      if (root.nodeType !== 1 || /^(SCRIPT|STYLE|TEXTAREA)$/.test(root.tagName)) return;
      doAttr(root);
      const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (x) => (x.nodeType === 1 && /^(SCRIPT|STYLE|TEXTAREA)$/.test(x.tagName) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
      let x; while ((x = tw.nextNode())) { if (x.nodeType === 3) doText(x); else doAttr(x); }
    };
    let mo = null;
    if (lang === "ur") {
      if (!document.getElementById("roh-urdu-font")) { const l = document.createElement("link"); l.id = "roh-urdu-font"; l.rel = "stylesheet"; l.href = "https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;500;600;700&display=swap"; document.head.appendChild(l); }
      walk(document.body);
      mo = new MutationObserver((muts) => muts.forEach((m) => {
        if (m.type === "characterData") doText(m.target);
        else if (m.type === "attributes") doAttr(m.target);
        else m.addedNodes.forEach((n) => walk(n));
      }));
      mo.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: attrs });
    }
    return () => {
      if (mo) mo.disconnect();
      // back to English: restore what we replaced
      const tw = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT); let x;
      while ((x = tw.nextNode())) { const r = seen.get(x); if (r && x.nodeValue === r.ur) x.nodeValue = r.en; }
      document.querySelectorAll("[placeholder],[title],[aria-label]").forEach((el) => { const r = origAttr.get(el); if (r) attrs.forEach((a) => { if (r[a] && el.getAttribute(a) === r[a].ur) el.setAttribute(a, r[a].en); }); });
    };
  }, [lang]);
}

// ── Toast messages ("Saved", "Could not save…") ──
const _toastSubs = new Set();
let _lastTouch = 0;
if (typeof document !== "undefined") ["click", "keydown", "touchstart"].forEach((ev) => document.addEventListener(ev, () => { _lastTouch = Date.now(); }, true));
function toast(msg, type = "ok") { _toastSubs.forEach((f) => f({ id: Date.now() + Math.random(), msg, type })); }
// Success is shown only for something the person just did (not background tidy-ups); errors always show.
function notifyResult(col, okMsg, p) {
  if (col === "audit_log") return p;
  return Promise.resolve(p).then(
    (r) => { if (Date.now() - _lastTouch < 4000) toast(okMsg); return r; },
    (e) => { if (e && e.code === "roh/forbidden") throw e; toast("Could not save — " + (typeof navigator !== "undefined" && navigator.onLine === false ? "no internet connection." : ((e && e.message) || "please try again.")), "err"); throw e; }
  );
}
function ToastHost() {
  const [items, setItems] = useState([]);
  useEffect(() => {
    const f = (t) => {
      setItems((a) => (a.some((x) => x.msg === t.msg && x.type === t.type) ? a : [...a, t].slice(-3)));
      setTimeout(() => setItems((a) => a.filter((x) => x.id !== t.id)), t.type === "err" ? 6000 : 2200);
    };
    _toastSubs.add(f); return () => { _toastSubs.delete(f); };
  }, []);
  return <div className="roh-toasts" role="status" aria-live="polite">{items.map((t) => <div key={t.id} className={"roh-toast " + t.type}>{t.msg}</div>)}</div>;
}
function OfflineBar() {
  const [on, setOn] = useState(typeof navigator === "undefined" ? true : navigator.onLine !== false);
  useEffect(() => {
    const u = () => setOn(true), d = () => setOn(false);
    window.addEventListener("online", u); window.addEventListener("offline", d);
    return () => { window.removeEventListener("online", u); window.removeEventListener("offline", d); };
  }, []);
  return on ? null : <div className="roh-offline" role="alert">📡 You are offline — changes will not be saved until the connection returns.</div>;
}
// A crash on one screen shows a friendly message instead of a blank app.
// ── Optional sections live in their own files and load only when opened ──────
// If one of them fails to load or crashes, only that section shows a message.
const _modCache = {};
const moduleUI = () => ({ Section, PageHeader, useCrop, compressImage: compressImageFile, HowTo, phoneKey, cnicKey, useConfirm, usePrint, canEditData, isAdminRole, btnSec, btnPrimary, btnSm, inp, lbl, th, td, badge, Empty, PickerInput, today, fmtDate, fmtMonth, fmtDateTime, fmt, toNum, r2, tableHTML, downloadCSV, formatCnic, shiftISO, dayDiff, canonicalKey, EXP_CATS });
const lazySection = (key, loader, pick) => lazy(() => loader().then((m) => { _modCache[key] = _modCache[key] || m.default(moduleUI()); return { default: _modCache[key][pick] }; }));
const SchoolPage = lazySection("school", () => import("./School.jsx"), "DeptPage");
const StitchingPage = lazySection("stitching", () => import("./StitchingCentre.jsx"), "DeptPage");
const ITPage = lazySection("it", () => import("./ITCentre.jsx"), "DeptPage");
const DEPT_PAGES = { school: SchoolPage, stitching: StitchingPage, it: ITPage };
const CalendarPage = lazySection("cal", () => import("./Calendar.jsx"), "CalendarPage");
const RequestsPage = lazySection("req", () => import("./Requests.jsx"), "RequestsPage");
const DayLedgerPage = lazySection("day", () => import("./DayLedger.jsx"), "DayLedgerPage");
const BulkExpenses = lazySection("day", () => import("./DayLedger.jsx"), "BulkExpenses");
function Section({ name, children }) {
  return (
    <ErrorBoundary title={`The ${name} section had a problem`} note="The rest of the app is not affected, and your saved data is safe.">
      <Suspense fallback={<Spinner />}>{children}</Suspense>
    </ErrorBoundary>
  );
}

class ErrorBoundary extends Component {
  constructor(p) { super(p); this.state = { err: null }; }
  static getDerivedStateFromError(err) { return { err }; }
  componentDidUpdate(prev) { if (prev.resetKey !== this.props.resetKey && this.state.err) this.setState({ err: null }); }
  render() {
    if (!this.state.err) return this.props.children;
    if (this.props.quiet) return null;
    return (
      <div style={{ background: "white", borderRadius: 14, padding: "36px 24px", textAlign: "center", boxShadow: "0 2px 10px rgba(0,0,0,.08)", maxWidth: 460, margin: "40px auto" }}>
        <div style={{ fontSize: 40 }}>🛠️</div>
        <h2 style={{ margin: "8px 0 6px", color: "#0d47a1" }}>{this.props.title || "Something went wrong on this screen"}</h2>
        <p style={{ color: "#666", fontSize: 13, lineHeight: 1.6, margin: "0 0 16px" }}>{this.props.note || "Your saved data is safe. Try again, or open another page from the menu."}</p>
        <button onClick={() => this.setState({ err: null })} style={{ ...btnPrimary, marginRight: 8 }}>Try again</button>
        <button onClick={() => window.location.reload()} style={btnSec}>Reload app</button>
        <div style={{ marginTop: 14, fontSize: 10.5, color: "#667480", wordBreak: "break-word" }}>{String((this.state.err && this.state.err.message) || this.state.err)}</div>
      </div>
    );
  }
}

const MOBILE_CSS = `
.roh-top,.roh-bottom,.roh-jump,.roh-backdrop{display:none}
@media (max-width:768px){
  html,body{overflow-x:hidden}
  .roh-top{display:flex;position:fixed;top:0;left:0;right:0;height:52px;background:linear-gradient(90deg,rgba(13,71,161,.9),rgba(21,101,192,.9));-webkit-backdrop-filter:blur(12px) saturate(150%);backdrop-filter:blur(12px) saturate(150%);color:#fff;align-items:center;gap:10px;padding:0 10px;z-index:90;box-shadow:0 2px 6px rgba(0,0,0,.25)}
  .roh-top .t{font-weight:bold;font-size:16px;flex:1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .roh-top button{background:rgba(255,255,255,.18);border:none;color:#fff;border-radius:8px;width:40px;height:40px;font-size:20px;cursor:pointer}
  .roh-side{transform:translateX(-105%);transition:transform .22s ease;width:270px!important;z-index:200!important;box-shadow:4px 0 18px rgba(0,0,0,.35)}
  .roh-side.open{transform:none}
  .roh-backdrop.open{display:block;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:150}
  .roh-content{margin-left:0!important;padding:64px 10px 150px!important;width:100%;box-sizing:border-box}
  .roh-bottom{display:flex;position:fixed;left:0;right:0;bottom:0;height:60px;background:#fff;border-top:1px solid #cfd8dc;z-index:90;box-shadow:0 -2px 8px rgba(0,0,0,.1);padding-bottom:env(safe-area-inset-bottom,0)}
  .roh-bottom button{flex:1;background:none;border:none;font-size:10px;color:#607d8b;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;font-family:inherit;cursor:pointer}
  .roh-bottom button span{font-size:20px;line-height:1}
  .roh-bottom button.on{color:#1565C0;font-weight:bold;background:#e3f2fd}
  .roh-jump{display:block;position:fixed;right:12px;bottom:74px;z-index:95;background:#D32F2F;color:#fff;border:none;border-radius:22px;padding:10px 16px;font-size:13px;font-weight:bold;box-shadow:0 3px 10px rgba(0,0,0,.3);cursor:pointer}

  /* grids */
  .roh-split,.roh-stack{grid-template-columns:1fr!important}
  .roh-split>*{min-width:0;max-height:none!important;overflow:visible!important}
  .roh-stats{grid-template-columns:repeat(2,1fr)!important;gap:10px!important}
  .roh-stats>div{padding:12px 10px!important}
  .roh-stats>div>div{word-break:break-word}
  .roh-stats3{grid-template-columns:repeat(3,1fr)!important;gap:6px!important}
  .roh-stats3>div{padding:10px 4px!important}
  .roh-stats3>div>div:first-child{font-size:11px!important;word-break:break-word}

  /* fields: 16px stops the phone zooming in on tap */
  .roh-content select,.roh-content textarea,.roh-content input:not([type=checkbox]):not([type=radio]):not([type=file]){font-size:16px!important}
  .roh-content select,.roh-content input:not([type=checkbox]):not([type=radio]):not([type=file]){min-height:40px}

  /* wide tables that can't become cards (Work Plan grid, rowspan summaries) scroll sideways */
  table.roh-scroll{display:block;overflow-x:auto;max-width:100%;-webkit-overflow-scrolling:touch}

  /* tables -> cards */
  table.roh-card,table.roh-card tbody,table.roh-card tfoot,table.roh-card tr,table.roh-card td{display:block;width:100%!important;box-sizing:border-box}
  table.roh-card{min-width:0!important}
  table.roh-card thead{display:none}
  table.roh-card tr{border:1px solid #cfdbe6;border-radius:12px;margin:0 0 10px;padding:4px 12px;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.08)}
  table.roh-card td{display:flex!important;justify-content:space-between;align-items:center;gap:12px;padding:7px 0!important;border:none!important;border-bottom:1px dashed #e3e8ee!important;text-align:right!important;white-space:normal!important;max-width:none!important;overflow:visible!important;text-overflow:clip!important;word-break:break-word;min-height:30px}
  table.roh-card td:last-child{border-bottom:none!important}
  table.roh-card td::before{content:attr(data-label);font-size:11px;font-weight:bold;color:#78909c;text-align:left;flex:0 0 38%;text-transform:capitalize}
  table.roh-card td[data-label=""]::before{content:none}
  table.roh-card td[colspan]{justify-content:center;text-align:center!important}
  table.roh-card td input{max-width:60%}
  table.roh-card td:last-child button{padding:9px 14px!important;font-size:13px!important;margin:2px 0 2px 6px!important}
  table.roh-card td:last-child{flex-wrap:wrap;justify-content:flex-end}
  table.roh-card tfoot tr{background:#e3f2fd}

  /* print preview fills the screen */
  .roh-pv{width:100%!important;max-width:none!important;flex-wrap:wrap}
}
`;

// Drop-in replacement for <input type="date"> / <input type="month">.
// The browser's own date field always shows its own format (10-02-2026) and
// can't be changed, so this shows the chosen date as "02 Oct 2026" and keeps
// the real (invisible) browser picker on top of it — tapping/clicking still
// opens the normal calendar. Value and onChange work exactly like a normal input.
function PickerInput({ type = "date", value, onChange, style, disabled }) {
  const ref = useRef(null);
  const box = { ...inp, ...style };
  const supported = (() => {
    try { const t = document.createElement("input"); t.setAttribute("type", type); return t.type === type; }
    catch (e) { return true; }
  })();
  // Browsers without a native picker for this type fall back to a plain input.
  if (!supported) return <input type={type} style={box} value={value || ""} onChange={onChange} disabled={disabled} />;
  const text = value ? (type === "month" ? fmtMonth(value) : fmtDate(value)) : (type === "month" ? "Select month" : "Select date");
  return (
    <div style={{ position: "relative", display: "block", width: box.width, flexShrink: 0, marginBottom: box.margin === 0 ? 0 : (box.marginBottom ?? 0) }}>
      <div style={{ ...box, width: "100%", margin: 0, display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6, whiteSpace: "nowrap",
        cursor: disabled ? "not-allowed" : "pointer", color: value ? "#222" : "#999", background: disabled ? "#f5f5f5" : (box.background || "white") }}>
        <span>{text}</span><span style={{ fontSize: "0.9em" }}>📅</span>
      </div>
      <input ref={ref} type={type} value={value || ""} onChange={onChange} disabled={disabled}
        onClick={() => { try { ref.current?.showPicker?.(); } catch (e) { /* older browsers: native click handles it */ } }}
        style={{ position: "absolute", inset: 0, width: "100%", height: "100%", opacity: 0, margin: 0, padding: 0, border: "none", boxSizing: "border-box", cursor: disabled ? "not-allowed" : "pointer" }} />
    </div>
  );
}
const uid = () => Math.random().toString(36).slice(2, 9);
// ── Shared Serial/Case No registry ────────────────────────────────────────────
// Serial Numbers, Cases, and Work Plan entries all key off the SAME code
// (e.g. "26/1", "Um01"). This helper looks the code up across all three so
// each page can warn about duplicates and auto-fill the title from wherever
// it was first registered. Expenses intentionally has its own separate
// serialNo field and is not part of this registry.
// ── Two-way sync between a Work Plan entry and its Case (matched by Case No) ──
// [Work Plan field, Case field]
const WP_CASE_FIELDS = [["name","name"],["mobile","mobile"],["address","address"],["cnic","cnic"],["tehsil","tehsil"],["district","district"],["fbLink","fbLink"],["reference","focalPersonName"],["cnicDone","cnicCopy"],["purchasing","purchasing"],["photosVideos","videosPics"]];
// What must be written to `target` after `from` was saved.
// • a field the user just CHANGED (or cleared) on `from` overwrites the other side;
// • a field that did not change only fills a blank on the other side (never overwrites).
function syncPatch(from, prev, target, fromIsWP) {
  const patch = {};
  for (const [w, c] of WP_CASE_FIELDS) {
    const fk = fromIsWP ? w : c, tk = fromIsWP ? c : w;
    if (fk === "fbLink" && (from.fbLink_na || target.fbLink_na)) continue;
    const fv = from[fk] ?? (typeof target[tk] === "boolean" ? false : "");
    const changed = !!prev && (prev[fk] ?? (typeof fv === "boolean" ? false : "")) !== fv;
    const tv = target[tk];
    const blank = tv === undefined || tv === null || tv === "" || tv === false;
    if (changed ? fv !== tv : (!!fv && blank)) patch[tk] = fv;
  }
  const link = patch.fbLink ?? target.fbLink;
  if (fromIsWP && /https?:\/\//i.test(link || "") && !target.posted) patch.posted = true;
  return patch;
}

function findCodeOwners(code, { serials = [], cases = [], workPlanEntries = [] } = {}) {
  if (!code) return [];
  const key = canonicalKey(code);
  const hits = [];
  serials.forEach(s => { if (canonicalKey(s.code) === key) hits.push({ source: "Serial Numbers", title: s.title }); });
  cases.forEach(c => { if (canonicalKey(c.caseNo) === key) hits.push({ source: "Cases", title: c.titleOfCase || c.name }); });
  workPlanEntries.forEach(e => { if (canonicalKey(e.caseNo) === key) hits.push({ source: "Work Plan", title: e.description || e.name }); });
  return hits;
}

const CATS = ["Education", "Medical", "Food", "Shelter", "Clothing", "Emergency", "Other"];
const EXP_CATS = ["Salaries", "Utilities", "Transport", "Stationery", "Medical Aid", "Food Aid", "Other"];

// ── Logo (the organization's real logo, embedded so it also works offline and in printouts) ──
const LOGO_URI = "data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAQDAwMDAgQDAwMEBAQFBgoGBgUFBgwICQcKDgwPDg4MDQ0PERYTDxAVEQ0NExoTFRcYGRkZDxIbHRsYHRYYGRj/2wBDAQQEBAYFBgsGBgsYEA0QGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBj/wAARCAFBAWgDASIAAhEBAxEB/8QAHQABAAEEAwEAAAAAAAAAAAAAAAgBAgYHAwUJBP/EAFUQAAEDAwIEAwUEAwkLCwQDAAEAAgMEBREGBwgSITETQVEUImFxgTKRobFCUtEVFhcYIyQzYnQ2U1Ryc4KSorLB8CUnNDdDVmR1g5OUJkRjZYTC0v/EABwBAQACAwEBAQAAAAAAAAAAAAAFBgEDBAIHCP/EADwRAAEEAgAEAwUECAUFAAAAAAEAAgMEBREGEiExE0FRBxQiMmEVcYGRFiM0QlJUobEXJCY1wTM2Q2LR/9oADAMBAAIRAxEAPwCfyIiIiIiIiIiIiIiIiIiIiIiIiIiIiIqOOPPCIqp5KzxGg4Lxldddr7arLbpKy63Gmo4GN5nSTPDQB9SstaXHTRsry5waNuOguxDiRlHEhq0Xqbig29sjCy0S1N9m7NbSN5WZ+L3YC1heuLjU1S2Rlj09baNhHR9RI6Vw+gwFMVuHr9jqyPQ+qiZ87Th+Z6mAZAO5AVfEGO4XnzcN/d169znP1VLTMPlTxNYB8M4yseqd0dwKp3PJrK7de/LVEA/cpmPgm0fne0KMdxZBv4Gkhekxl69wnij9YLzQGv8AWuecaxvXN/anftX1026W4NK7mj1peD/jVBcFsPBE/wC7K1YPFcY/cK9JRICOyrzfBeftv4gN17bIx41M6pjByG1MTXB3wJxlbDs/F5qGDlbfNL0NUwD3n0spjcfochcFjhDIRdWt5h9F0QcT1JB8R0pgc3wKuGfNaR0xxM7cX1rGV9bPZah2Mx1zCAD6Bw6Lb9vu9vudKyqt9bBVQvbzNfC8OBCgJ6c9c8srCFNV7kM//TcCuwRWNka5mebKua7K5thdSqiIsoiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiZVD0C4ppxExznEBoGSSegWPPQWCQBsq97mgElwGPVY9qfV+n9I2p9zv8Ac4KKBgPWVwBd8APMrUO7XEbadJTS2LS4iul6GRI/m/kqb5n9I/BRE1HqjUGr7sa/UFyqK+pLiW82S1nXs1vZWnEcMTXW+LMeRn1VbyfEMdc+HD8Tlv8A13xW3Gva+i0JbvY4iSPba1oL3fFrPL6qP141FqHUtzdPe7lV3ComdkB8hf19GtWy9ueHnV2tXR3G5sfZLQ/BbUzDMko9Gs9PipT6H2S0JommhNHao6ytZ3rqoCSQn1Gejfopx+SxWHHh12c7woZlLI5M88ruVvoofaR2P3F1hh9JZJKCBw/6TXgxMx8AepW4NO8IQBY/VGqC/wDWhoIywH/OcpTxxMazAaFeGDmB81X7fFd6c6aeUfRTVXhmpF1f8RWnbXwy7VW8sfLaKiukb15qmoLvwGAsvpNqdvaOIRU+j7QwDt/N2n81mwGEwFCyX7Mh26Qn8VLsx1Zg01gWKjbrRXLg6VtGPT2Zv7F8VbtPt3XxGOr0hant+FOG/iFm+AnKFrFqcdnn81s9yg/gH5LS1z4Ytra8O9mttXQOP+C1BaG/Q5WtdR8ItR4jpNMapZgdoq+I5P8AnN/YpaK1zQXfFSFfO3q52yQ/iuKfCU5hpzNLzo1fs1uDo3mfdbDLUUrepqaPMrD93ULH9P6v1PpS4Nq7BdqugkjPVsch5D8HNJwvTOWnZI3DxkefTutW632E0BrGGaT9zG2y4SZd7ZQjkcXepHYqx1eL2y/q8hGC31UDY4ZfEeeo/RC1LoPitkjbFQ68tvXo32+iaAMZ7uZ+xSV09qayamtbLlZLlT1tK8Atkhdzff6H4KDO4uxWsdvppa1sDrraG/ZrYG4LR/Xb5LDdJa11Rom8C46buktI8uBfFkmKT4Ob2W61w5TyDfHxzhv0XPXzlug/w7rSR6r0zBAaFdlaQ2n4g7Frnw7PdGstd7xgQvd7k+PNjj2+RW62SFw8voqRaqS1HmOZuiFc6tuOyzxIjsLkRUHZVXMulERFlEREREREREREREREREREREREREREREREREREREREREVpdgnors9F808zImOleQ1rRkknGE6nsvBdpUqqyGkpnzzyNZHGOZznnAaPUnyCiDvVxDT32Wo0tomofT0ILoqi4NOHy46FrPQfFfLv7vfLqO4VGkNK1kkdrhcWVlQwke0uHdoI/RWm9G6OvettVwWGw0xmqHkGR5+zCz9Z3wwr5gsCyvF79e7DqAqXmMy+d/utXz818djsV51Leo7RY6KaurJnZ5GjJHq5x9Piph7S8O9p0kyC86mbFc7wG8zWluYafPoD3d8VnG2O09h23sEcNFE2e4SN/nNa9vvyH4HyHwWxWtwFG5viSS0fBr/DGF3Ynh9kI8Wx1cuGOIMYGtYA0dAMYwufAHkEAVVVAPMq0AAdkwPRMDPZEWVlEREREREREwERETHRW8o69FciIvmqII5oXRvY1zXAhzXNBB+Y81HbdrhuotQvmveiRDQXN2XyUjhiKbp5fqn4qSJGQrHMHKuulfnpP8SF2j/RclyjDbZySheXtfbrnYr3LQ3GmqaKupncrmyZa9hHTIPp6FSV2P4h5GOpdJ64qC/JEVLc3kdB2DZM/mtsbu7N2XcizSTMjjpL3E3+b1rWgE/1X+rVBjUenbxpbU1RYr5SOpK2Ahr2O6gjyLT5tOF9CrWKnEUHhTDUmlRpobOGl8SI7YvTmGZksYex7XNcMtIOQR8FzAg+aiLw/b5T0lVT6J1hWOdC/DaGuldktPYRuP5KWkMgcBhUDI46WhMYpFdMfkI7kXOxc6KmVVcKkERERERERERERERERERERERERERERERERERERERE8lglFY52B3UYeJTd+S3wSaC05UhlXJj2+ojOTHGf+zB9T+C27u5uDS7ebeVl2JZJWvHhUlOXYc+Q9Pw7rz5rq+uul1nrrhLJU1dRIZJHEl7nOJVv4Vw/vL/eJh8Df6qq8RZQwN93hPxuX06fsVy1LqClsNmp3zVlS4Nja3sPifgO5Kn1tPtfZ9udHxUdMxstfK0PqqojJe89xn0Cwjh02lj0hpdmpbxTN/dq4xh4D2+9TRHsz5rfTGAMAzleeJ82bcpghP6tv9VnAYgV2+LMNuKvAGAVVPJFU1aURERERERERERERERERERERERERMoiKwsaTnHVao3n2it+4mlXy08bIb1Tt/mlTjHX9Vx8we3wW2lZI0PbykZGVtr2H1pBLGdELnsVmTsLHjuvLm4UFfZr1NbLhTyU1bSSmOSM5DmOaf8AjBUw+HTeE6rtDNJ6gnzeaNg8KZ7v+lR+WP6wXwcSm0br1apNcWCmzcaRuKuJgwZYgc83zaopWG+XHTepqO+WiRzKykkEjD2z6g/A9ivpj/B4joc3/kb/AHVBYZMJb075CvUDIz0PRXDssM251xb9f6Gor/b3tzK3lmiz1ikH2m/QrMm/ZC+YyRujeY3jRC+hQytlYHt7FVREXhbERERERERERERERERERERERERERERERERFa4kdlxveGjLj5Lkf2C1tvTrJuitpbpcWSclZMw01Ljv4j+g+4ZK9wxGaVsTe7jpaLEwhjdI7yUUuIXX7tYbqzUNNLm3WkupoQ3qHvz7zvv6L7eHbbb9+Gvhe7nTF1qtREgJHSSbu1ufh3Wm44KmsuDYYgZqieUNbnJL3ud+0r0Q2r0RTaD21t1jgH8s1ni1Enm+RwBJP5L6Tm7LcPjm04fmKoWKgdkrrrD+wKziFjWsAaMAeQXMBgK0M6YKv7L5kBpfRNa6BERFlERERERERERERERERERERERERFQ9lxuI9Vc/tlag331xX6BsFk1DRvd4cdyiFRE09JIiCHAry5waNldFSs+1KIWdz2W4GnLBgqpHTC6XTl8pNQaYobzQuLqarhbMw+gI7LuSQemU2HDYWl7HMcWO7hcFVBHUwvhkY17HtLXNI6EHoQoB75bcv2/3NnbSwGOzV7vGoz5NJ+2z6HqvQPl6LVu+Wg4tc7WV8LKZktwo2mopHEdQ4dwPmMhT3DuTNG23fyu6FQWcxwt13cvzBRz4Ztwf3sa/OmLhUNjt90zyOkP2Z/wBEfUKbjHAgFeWsE9TQXCKpjEkdTTSNeB2c17Dn6dQvRvbbVcWtNtLTf4zh08LRK3OeV46OH3gqX4wx4ilbbZ8rlGcMXnOYa7+7VmaKgVVTFbkRERERERERERERERERERERERERERERERFa7t1UPeLbVYrNV2vSMGSyiZ7ZMQenM/o0fgVL+dwZHzE4A7rzf3W1C7VG8V/u5J5TUuhjHf3Yzyj/AHq1cIUxPe53dmjarPFFnwq3hg9XLOOGfRb9T7ti8zxsdRWdomeHjOZXdGD8z9FOeOMNYAtH8L2lW2LaCO6vGZrs81JJHZgJawfgT9VvVvZcXEd427zzvoOgXVgKgr1WnXUqqIiglOIiIiIiIiIiIiIiIiIiIiIiIiIiIiKyTo0qOnF2M7R0BHYV8f5FSLf2UdeLvptJRNH+Hx/kVw5D9ncrLwa3ebrj/wBgtF7WcQWpNvqOms1YxlwssRIMbukrGH9U+gU59O3uj1DYKK82+USU1VCJmHPkQodcKGnLPftZXt10t1NWeDTs5Gzxh4GSc91M+12ujtNDFQ0FLFTU8TeVkUTeVrR3wAuTC+I6EPe7YVj9prKMWUdDWj5XDuR576r7wcrilYHMcCuUdlbIOnr8PVTB6dV821saK8+9+dGjRm8NwZA3loq8Csp+nbm+036HP3rbfCHqaQ0970lUS8zIXNq6dpPZrujgPqF3PFlpVldoW36pjYPHt03hPcP72/1+uFojYTUDrBv1Y3ulLIax7qSQY6EPBx9zgvpAkGUwXxdXMH9l89cDQyw5flJXoS3sqrjicC0AdsLkXzcDS+hA7G0REWVlERERERERERERERERERERERERERFgoul1VXMtuj7lXyO5GU9LJIXemGleZkcdRd7wIWZM1bMGtJ83SO6fiV6Cb8VbqLh/1NM13KTSFmR8SAoT7R25l33y01RPYXM9tbI5o65DMu+5XzhT9TUsTqlcSbltQwhegekrLHp/RVqskIDY6SmZFgeoAz+OV3rRgLjjwIwADgBcg7KjPcXOLj5q4xN5Who8gqoThFa5eVsXVXK/2+01dJDcKhsBrJfBhLj0c/GeX5rso5g8dAe2VH7ivdVU21dvuNE98ctNc4pGvaSC09QDld5sfvDQ6/0jDR10zIr1SMDKmEnHNjpzN9QVy+9M8bwT3U79gzvxrcjENt2Qfot0h2Wg4VVwxkFmQei5sj1XUoEFEREWURFTJRFRzg3GQeqc/oM/VcFXM2GDxZHhrG5JcfJY/pDV9s1jbai5Wsl9PDUvp+cj7ZYeUkfX8lgOG9FehG4tLwOgWUoiLK8oqZQ4x1XG9xaDyosE6VziCFHTi767TUR9a+P8it8yXagiuMVvlq4WVcwLo4XPAc8DvgeeFoXi5JO0NC7/AMfH+RXDkf2dytHBjXfbVYkfvBYLwbf3Yai/s8f5lTHChvwb/wB2Gof7PH+ZUyWrnwv7K1S/tMH+oJvw/sFVUcMqqKWKoKw/cuwU+o9q75aZ4myCWkkLQR2cBkH7wvOyx18lo1RbbjnL6Oqjlx6lrhkfmvTuribLSSRuxhzSDleZ+trS+wbhXu0HGaWslY3HpnI/NXjg+UObNXPYhUrimLkfFMPVelNpqBV2mmq2jDZo2yNHoCAV96xbbuq9t2u0/Vu6ukt8Lif8wLKVSphyyOb6FW+u7miafoiIi8LciIiIiIiIiIiIiIiIiIiIiIiIiIiItS8R0hbw8X0jpkRj/XCjZwv0UdXv5DM9gcKejnf1HY9ACPxUmuIenE3DxqAY7RNd9zwo/cJEHPu1d5XD+jt+Afm8fsV0xT+XC2Nd1UMmzmysO1NJuAwK5UHVoVVS1bgETzVCcBfJUXGmpaiKKonjiMzuSMOOC92M4HqehQnS9AE9lje4miqHXWg6/Tla7kZUs6Pz9hw+yR8ivPy52zWG024ngvlno7lQyZhqWNPJMPIjyIPmF6WAtkAPXJWJ62260zruyyW+/wBsimyD4cw+3GfUFRl+j7xp8Z04K58I8WjDl1eyzngf3H/K0vt5xV2K4UUNv1vGbXV461TRzRPPr6hbfpt2Nvq2mbNT6wtTmu6jMwB/FRd1jwo6wt9Y6TSdTT3SkIJDJ3+FI34ehWBS7CbrxP5ZNJzAD9SRpC4xcuwfC6Pat8vDHC2TPj1rnhA/u+n5qeNJr/SFc4R0mpbZK4nADahv7V39PUwysDo5mvB7OacheZ972+11pZgluunbhSx9/GY0uDR8S3ssz2p3y1Loe+09PdLjLcbJI4NlhqCXOhB/Safh6FeosyfEDJmcq48j7Mh7u6zi7IlDeul6DDJb3Xx19dDbqGWqq5mRQxNLnvecAAdzlcdpuUF2s9NcqSQSQVEbZGOHmCMrqtaaZh1jo+s09VVM9NDVs5JJYHYcBnqAfLPqpsnY21fLGsb4gZL0G+v0Ubd5OJW23LT1w0vot9Q+eU+A+u5fcLSfe5T5+mVsLhVBOw0HfHtUw6n+sFGLfDbi27Za3pLPaaqeemqKfxx4xyW+9jGVJ3hULv4AoOv/AN1Mf9ZQFOeWS65svTQX1viXF46pwvDNjx0e4Ek91vbGFa9/KcnouKWQsaXEkAeijlvnxCDSk8ml9JvjqLt1bPOfs04I6Y9SpmxYjgZzydl8zxOJs5WwK1ZuyfyC3fqHW2mNM0rp77fKOhaP768Z+7utJ6u4stJ2uR9Npyiq7rOB7s4byRE/MqNNj0huLu1fJKqCKqucuQX1tY8iNvwB7E/JbP1BwwyaV2suOp73f3S1lHTun8CFgDAQPj3UM+/asNLoGab6lfTa/CWAxcrIsnY55SQOUdt/XS4tq9wb9uHxbWe93uRoPhTsip4z7kTeTsPU/FbP4uh/zQ0R9bhH+RWg+Gg54jLLjt4cxH+gt/cXQH8EdH/5hH+RXivM+ShI6Q7K6sxSr0eLqkNZvKwBvRYHwcf3X38/+Hj/ADKmQ1Q34N/7rtQf2eL8ypkDuu/C/srVU/aZ/v8AN+H9gqoiKVVBVkgyzBGQvPbf+k9i4hNR8rQ3xHslA+BjHX8F6EydY3fJQN4mo2Q8Qlwe4dJKSF3+phWvg52rpb6gqrcVDdYH6hS92ic52ymly49Tbos/cs4WG7URiLZfTLAO1uhP3tBWZKtWh+vf95VhqDULPuCIiLSuhERERERERERERERERERERERERERD2RFhG7VskvezWorfGMufRvLR6kDP+5Rk4RpCN0Lu093W8fg8ZUw7nTCqtc9M4ZbLG6M/5wIUNuGxsln4k7pZ5QWuEFTCWHp1ZIrNipd46zD9xVayjOW/BJ69FNgdkVB9kKqrKsqo7q1Ry4przdNOW/Sd+tr3M9hugmyDgFwacA/PqpGnssC3W0DS7h7eVdhnPLM7+Up5P1JB2K5rbXuiPJ3UvgbMFe/FJZG2b6/ceiptruLZ9wNIUtzt1TGZeQePBzDmhf5tKzoEEdV5tVdJuHs3q90DZqy0VbHe7IzrDO0dM47Oz8ey2dY+LrWlvoWU90stvuDmj+la50RPzHVRtfLMa3knGirzk/ZxZmeZ8Q4Sxu6jRGwprco5+qtMbCMY8lENvGVd8ddG0uf7U79ir/HKu/8A3OpP/ku/Yun7Wq/xKH/w24g/l/6j/wCqWNdRU1ZTOhngZLG4cpY5oIKgFxA6FpdD7uysoIRHQXCH2mNjR0YckOAPzWy/45F2PfRtIf8A+S79i1Pu3uzU7rXO3VlRZ4be+jjexojkMgdkg+ii8rdqzwaYfiCu/AXDGew+SD7EWoiCHdVLDhn1G/UGxtFHUOJkonupiSc/Z7fgQtzO95vT0UBdqd+a3a7Sk9lpbDDXtkndP4j5SzHNjpjHwWfHjIu/Lj95tL37+0u//wArsqZWu2FnO7qq9nvZ9mJcjNJVg2xztjqF0fF7j+Fez9c/zA/7a3Rwqf8AUDB/apv9pRP3W3Mn3R1JR3eptbKB1PCYeVkvOD72fRZhtlxD1+22ho9OUun4K6NkjpfEkmLc8xz2wo6C9C28+Uu6EK55fhXJz8L1qEce5WHqN/epibkajj0ltrdr/LIGmnp3cmf1j0H4rz/0Jpys3J3YpLRVve91bO6arlHfkzlxz9wW3db753Dc/Y3UdHUWWO2iB1O0eHLz8/M/5LCdkdSHRE+ptai3MrZLfRMayMu5fefJ6/Re787LFiMc3w91w8K4i1hcPclLNWNho+m1ObTOm7Tpmw0tms9EyCmgYGgN8/ifUrHN7MfwCanyO1C/otB/xxroHcw0ZS//ACXfsXRay4o6/V2iLhp2fS0FO2thdF4jagnGR6ELvlydXw3MDvJVOhwHnzdiszxH5gSdj16rFeGnpxG2T/JS/wCwt/cXXTaSkH/7CP8AIrQPDUCOI6ytIwBFN+DFv3i7/wCqOj/8wj/Irgp9ce9W7iX/AL0qj6NWCcG/91+of7PF+ZUyB3UN+Df+6/UH9ni/MqZDVJ4X9laqR7TP9/m/D+wVURD2UqqCrXfZKgbxNkT8QlZCwZd7NAzHrkFTwf8A0bvkoR7j0n75uN6K1tYHj90KWBzT1y1rAT+CsfDD+Sw+Q+TSq9xE3mia0eZCmFoyl9h0HZ6IN5RFRQsx8mBd8vnpA1tMwNbgAYA9AvoVee7ncXeqnYm8rAEREXlbERERERERERERERERERERERERERERFxyDq0+mcKJF0pH6L496CaAeDT3SQPAxhpEjSHf6wUuX9go+cS1mlpaLTmv6OImSx3CN872jqIiR1PyP5qVxFgRyujd2cCFF5SLmY2Qd2nakExwLB18lcOy6+0V8NystJcIHc0VRC2VpHYggHP4rsG9lFkaJBUixwc0FVVhaObPKFeiwva6C/wClLDqahkor3bKeshf0LZWA/cVqyt4Wdq6uR8kdurKbmOeWCoc0fdnot4cp5s5VeX44WiSrFIdubtSVLMXqQ1Xmc0fQqPn8Ujbc9RLdm/D2glP4o+3P+EXT/wCQVIINI/SVcLV9n1/4ApL9L8z/ADLvzUfRwkbc461F0/8AfKHhH24x0nuYP+XKkDg/BOVY+zq3fkCfphmf5l35qPB4Sduw48091x/l1T+KZtuMZq7ng9v5wVICoBjgke0FxDT09V5+bl7r7gVm6F1EN+uNripal0MVNTuLQxrXEAkeee64rkdSq0OdGrJwzc4hz0zoYbZbob6lSEPCbtqCf51dAR35p0HCZtw77NVczjrgTlaa1xvPr+t2x0xHHV1NudVQSGoqoCWvmLXcoIPoQMrPuFjcHVd+vV2sN7uVRc6aCJk7JZ3c7oyTgjP4rVGab5hG2PupO5U4mqY5999w8rTrW/rpdXvRtNpna7ZWtfYpKguuFbA2Txn8xOM9vwXX8O+1VPrjQuoxfhPFba6WJkToXkGQxkk/TK2TvbpLUW5+ubNoy2sdFbaXFVcKlw6Nz0aB6uIz0W59HaVtmkNI0ths0IhpqdgAAGOY+ZK3MoMfZ5uX4QoybiyWHBiv4pdPI7mJ9AOy09/FJ26x1nuef8sg4SNu89Ki6D/1ypBCPzyq8vxXYMfX/gCrX6X5n+Zd+a07orh60XoTWUGpLU+tfWQNc1niSktw4YOVivF2P+aKib617PyKkS8dFGrjAq2s26tFMXEGWu6fRhWm3EyGq8MGgpDhi/Zv5+tLZeXO2Op+ixDg4B/fbqJ2DgQRDP1KmOFE3g0onAaluLgOUuiiB+IGT+alkzsVjDDVRu1s9o0olz85H0/sqjsh7Ko6KjvVSipC4pnBkRcTgAdSol7V0DNacY+pdWAl1Pb55HtOOnMf5No/AlSc1fc47Roa7XN5wKakll+WGlaj4YNLSWrbSXUlYOWrvk5qSXD9AE8v35ypWlL7vWmeO56BRF2Mz2I4/IdVveMYaBhXq1quUS0aGlLBERFlZREREREREREREREREREREREREREREVrxnC6DVen6TU2krjYaxmYa2B0Ls9cE9j9DgrIVa5oOSjXFrgQvD2BwIPmtd7QVE8W3sWnayTNbY5HWyoB75jOGn6twVsRv2VjdNZv3P1zVXOkp/wCSuMbfai04AkZ0a4/EtOPoskZ9jvlepHczi71XmFvK0NVyKmVXIXja2oiIsoiIiIiHsiIi43N5u61nqnYjbjV2oze7tZS6seQZHRvLRJj9YDutoIvD42v+YbXRVtz1XF8Dy0/RYDftodB6j0rTaeuNkj9ipWhtP4XuOix+qfJfTojbDSW31JNBpq3ezGXHPI5xe92OvUlZqi8+DGHcwaNrY7IWnxGF0hLT5b6L5o6WON5eMhzu5XOxgbnHmrkW0Li11RERFlcMpOOhHooi8YNzElZp6yRkuewyTua3qckcoGPqpY3KqjordPVy55Imue7AJOAM9gozab2+u27W9825GqqCeksUL/8Ak+jqG4fOGHAc5p+yM9cLgvtdJGImjurTwjPDRuHITnpGDr6nyWweHfQsmjdp6V1VzNq68+1yhzeUtLgMNx8Bhbkb9o47LiihbFGI2AAAYGOy5m49MLrijETAweSgsjekv2pLUvdx2rla4+WcK5WSD3CQva41q/eVtbedN0Gi7U7FVfaxkDsH7MDfflcfhyjH1WwbTb6e22amt9HGIoII2xxsb0DWgYC66OyR1Gu3agqYz4sEPs1JnqGsd1eQPUnAz6BZC1nKB6+a2vdtgjHZc0cXxmQowYCuRFrXQBpEREWUREREREREREREREREREREREREREREQ9kQ9kRWcox1XBJUxROAfI1megycZPoFzuBwod8VtXqOj3FtJ9tqoLWaQmDwpCxolDvePTzXdjKHv04hDtLgyF33OIykb0phB/TIQyZ8lETZ7iRqbc+n09r6YSUYDYoLn+k3yHi+vzUiNeXm4jZ683fScraisFG6WlkhPNzdO7ceeF6u4iepMIZBrZ0D5LXTykVqEys/JZmHjPQq9rs+a899Hb57h6TvoqpLxPdqd7szUte8vBGevL5tKmtt9uFZNf6UhvFnkHX3JoHHD4X+bXBdGSwdnHgPf1afMLxRzMFtxjb0IWaIuqu17t9istRdbrUspqWnaXySyHAaFi+mN4NAaty2z6jpHSh3L4UzvCd9A5RccMkjS9jSQF3vnjY4McdFZ6i4I6hr+rXBwPXI81e1/McrVtbgQey5EVvMfRXeSysoiJ2RERWc4VHSYPVpPyWCUXIgXzy1LImOc97GgDOXHGFgepd6NvNKzx0931HSeM93L4dMfGc0/HlzhbYopJTpjSfwWmSxHH8ztLP5Y2yMIPr5qxkfh9Ae64aO4wXCghraORs0E7BJHI09HtIyCFhe526Vk2200a+4vE1ZICKWja7D5nfsHqsRwvleI2DZKxLYZGzxHnQWec7QST29Vfzrz01DvTuXqnU8dfDfaqhkDwKeioncsZJPRpHdynFar5PbduaG76umgo52UjJax7jytY7lyVJ5LCTUAwynZd5BR9HLxW+Ys6ALKHyhndcUVTHP1ilbIM4JaQQoabvcRlfqU1Gn9FzSUdqPuy1oy2Wbr2af0W/msm4Rau9VVfqMVNVUS21ojDBM8uHi9ckZ+C3S8Ozw0zclOh6LRFnYprXu0Y39VKtoA7BX+StGVcoIKdCIiLKyiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIqHutWb5bcjcDbeenpxy3OkJqKNwHUuA6t+oW1FxTM524PUZ7LbWmdXlErD1BWmeBs8Zjd2K8tKinnpaiajqYXRzQu5JGOGC13mCtlbXb1ai27qI6KUyXOxnpJQSuzy57lhPb5dltHiP2ddDNPr/TdLzBx5rhTxjuf76APM+ai6SAC5pJ+a+xU5qudqgyAE+fqF8tsxz4qyeQ6HkpGar2+0Vu2ybU+1d1gpr1K3x6uzSnkMhPfA/RPy6LXGjtRar2W3MY6voaqjb0ZXUMox48WepbnoT8VgdDX1lBWMq6KpmpqhnVssMhjc35ELadv3tqrtamWTcPT1FqejA5PaXDkqmN/qv9QuKbHWa7DX14kXoe4W9l6KZ4kPwv/oVLDU9uoN3ti6mkslxa2C7U4fDOOoaQcgH6jBUDNSadvek9Sz2e9UT6aup3EkZxzDyc0juFLHZ/dPZzT2nDpy03mutrXSumEV4J9wu7tDu2BhZtrOybW7pWDwrjc7TO8N/kq2CpZ4kfxDs/gVVMXelxUzonxExk+isWQqx5CIStk+MD1UNdMbs7gaTDW2fUtX4WekFS7xY/uct46P4uHMZFS61sJJ+ya2hdkfMxnr9y0puXttLoG7sYy+Ul2oqhx8GeF4L/AJPA7fNYH1B+SukmHxuUiEobrfmOiq8eVuUJCzm3pejuld1tDaz5G2G/0s8x6+A48kn+ieqzYSczcheWNPUTUtS2pppJIpWHLXxuLHA/AjqpPbHcQdfPdqXSGt6kSiTEVHcXfaLv1X5/NU3M8JS1GmaA8zQrTi+Jm2CI5uhUsebKtdLgH0HmuB0zGROkeWhgbkuJ6BRB3p4g7pcbnVaX0VVOpbdETFU18fSSdw6FrD5NHXr5qu47FzZCXw4h9/0U7fyMdKPxJCpDap3j0BpB74rxqCnFQwHNPCfEkz6YC0RrDi2rahktPoyxezdcNrK4hxI9QwKMssj5p3zSOe+R5y573FxcfiVZnJyvotDg2rC0On24qiXeJ7MuxH0Cy/Uu5uvdXSf8u6krJWd/AY7wo/8ARavk0Xoy/a41PHZbFSmaWQgSykdImHu557rJ9rNpxr6odV3LUFJaLTFJyvdJI3xnuA7Naew+Kl9pWm2u2z062it13tFIwN/lKiWoYZJfi49ysZbLQY5jq1OPb+3Qdl7x1CS44S2H/D96+yW4WjaXZylN3rQ6ntVIynDyOsrw3AaPiSoVXep1tvTuLU3Clt9RX1coHhwQdGUzPIEnoPiVv3ePc/ZXVFup7VdLjcbyKOf2hsVqcWse7GMOf2wtNXTfC9Q2R1j0TZqLSttILf5o3M72/F/fKh+H6tiMOmZFuQ+buw+5SGatQuIhc/4B6LO9NaW272Phj1Drq5U931PG3xKa2U/vCB2OwH639YrWO5O7mpdx7o/2yf2S1MeTT2+F3utHq8j7RWBT1VRVVT6mrnlnnkOXyyO5nOPxJXEAHDmOepx0HVW+rhWxye9Wzzv9T2H3KuWMm5zfAgGm/TuvroKGru10pbZb6Z1RU1MgijjH6Tj2H+9ehe1OgoNv9t6CxsLZKlo8SolAwXyHv9B2WouG/ZyS00sWu9SU/LXzMPsVNIM+Aw/p48nOH3KTDGloAyVQuKs173J7tEfgarjw3ivd2eNKPiKvHZVRFUQrWiIiyiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiKhCqiIvmqaWKqgdDMxr4ngtcxwyHA9MFQx322JqdLXOfVGlKWWazSEvnpohzupvMuH9VTWPZfNVUsVXTvhniZJE8Fr2uGQ4H19VI4vJyY+YSR9vMKNyWOZdiLHd15ZgA4LC0t9WnI+iZLex6qTW9HDpU0UtVqnQkLpoiTLUWsDq31MXw+CjPJHIyZ7JI3xyNOHMcCC0+hB7FfYsZl6+RjD43dfMFfL8hjpqb+WQdPVWF7nN5XHI+9UHKBgNAHoCQmD6opNzGnoQuIPc3sVfz5GCM/PqrERegA0aAWskk7KLkjfI0gskLHggtcDjlI7HK41c1wHcLy5od0PZZa4tOx3Un71vRUz8ItM+nrXR3uof+5crnfaPKPfd/okKMRcDgtJA9CcrmNZM62RW98maeOV0rW+jiACfuAXzE5cSovGYqOhzhg6uO/wUhfyDrfLzeQVERFLaUcFXPXPY/Doji1zhzN5vgSSqJjB6lefCZveuq2eK/ts6V3NgYA6dkDnefVWj3s/Bc9PS1NTVx01LBJPNIcMijblzz6BHSNYNvOgFhrS86HUrjAyc9foMqSuwGws1wr6bWusqUsp2HxKOhmZguPlI4f7l3my/DiyilptV65ibJVACWmtx6sj6ZzID3d+Sk5FGIWhjGhrQMADsF824l4oEv8AlqnbzKvWC4fLCLFj8ldFA2JgDAGgdAAMALm8lRvZVVCV21pERERERERERERERERERERERERERERERERERERERERERERERERERERcUkYc08wz81pzdDYDTevBNc6BzbTezgirjZlr8frsHf591ucjIKt5Pit9e1NWeJIXaK5rNSKw3lkbtebeudtNW6BuUsV/tkkdLzkRVsQ5oXjyOfLPoVhwAdj5L1Jr7TRXKjkpK+kgqYHjDo5mBzT9CFo/WvC3o6/yzV9gmmsdY8Z5YffhLv8AFPb6K/YzjRvRlsfiqVkeFXN2+sfwUJsAduyLb2qOG7cvT0ctRT2+nu8DOuaF+XuH+IeoWs63T99tjnMuVmuFG4eU9O5v+5XOrlqllu45AqvPj7ER09hXWoqkNbkFwyO4zhBg9iF3B7SNghchY4HRCp0x0RXObgA5HX4hW/UD6hOdvqscp9ERVAJPbPy6rtbfpnUN2lbHbLFcqtx/vVO4/jha32YmfM4D8VsZBI8/C0ldUO6H6fPK3Npjhk3Ivgimr6ejtVLIASaqTMgH+KPNb90Rwy6K0xLHXXfxb9WtHQ1ZxGD8GDp96ruQ4rp1dhh5j9FNU+HrVgjY0FFjb/aTWO4NdELZQPp7e4kPuFS3EbPkO7j/AMZUwdsdjdMbewx1QY24XrlxJXytwc/1B15QtnUlvp6OmZDTQxwxtADY42hrWj0AHRfUG48189yvEVm+eXfK30V2xuAgqfERtytjYGRgAduy5EwigAp5ERFlEREREREREREREREREREREREREREREREREREREREREREREREREREREREREVuOhVyIi4C056Dp8FxVFDSVUfLU0sMw8xIwO/ML7MD0TosDYOwV5c0O79ViNftvoW5yB9dpO0TPxjLqZv7F1w2a2x5snRFmz3/oAs+6J0XQLUwGg8/muc04Sdlg/JYV/BNtz4fh/vLsvL6eytXzHZra/nydD2fP+QCz7onRZ96m/jP5rHuUP8A/JYrb9u9EWs5oNKWiA+raZn7F38VFT07eWCnjjaOwY0NH4L7EWqSV7/mcT+K2tgjZ8rQuDk/Vac+uVy46K5FrAW76IOyIiyiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIn0VM+oRFVFTmCcyIqoqA5CZRFVEVvN8ETauRUDskjHZVRERUDgUym0VUVvOEDwU2sbCuRUBBQHKLKqiKmeiIqoqcyA5OETaqiHoreb4IiuRW8wVeYIiqiplVRERUynMERVRUynN1wiKqKmVVERFQnqnMERVRUDs+SA5RNqqKmeqZRFVFQuwqc4RY2FcioHAplFlVRW8wVQc+SIqoiIisccMJz0HVYnedx9F6fuPsN51LQUdRy83hSyAOx8llT/skny6qDfE3ttDpXVcOqqeqlkjvEz/EjmcXuY4DPunyHwXHfsurx+I0bVj4Ww1fL3hUsPLObtob6qVn8L+2xZz/AL87Xy/5cL5v4bNrWziM60tocT5yLzxstrffdS0Fop+VstXO2AHlzgkrO93tpqva66W9j6r2qjrYy5r3gZDh3B+HVRDMzM+IyhnQL6TY9meMrW2UZbR8R+9DQ8l6BWnUFnvlKKi03GCshcMh8Tw4fJdo05IwvNXbHXd60TuBbau31kzaV07Ip6XmPI9jnBp931GRgr0ipJvGhY/lI5mB3b1ClKF4W2cwGlQOL+FJOHbTYi7ma7sV9awvV+52i9E1EcGo77T0M0gJbG8+8R64WXOeGdzgDuvO3f66i6cQGoHNqHVEcL2wNw7IaGtzj71jI3TVj5gs8GcNs4gvGtI4taASSFPbTGsNP6ttQuOn7rBXQHpzRHOD6ELvw7LDnuvN7aLciu2719T1/tLxbZXBlXA0nlIPTmx6heiNsuFPcLTDW0sgkhmjEjXA9wRlZx99ttm/NZ4w4Ul4etCMnmjd2K6XUG4ejdKyeHqDUlDQyEdI5ZAHLG2b97Tf99KHv5uP7FqffLh5rr7drlrTTde+etl5pJaOoOQ4AdeT06eSiPNHPDO6CeN8T43crmvGCCO46rgyGUnqv5eTorXwnwHi89X8Rlk847jp0Xp1p7XOlNWRSP07faSv8P7YheCW/NdVe92tvtO3B9vvGqqCGqj+3EXjLfnhRS4Xbtpe068uk17rvY6t9IWU75H+HG5vd2fVy1pqyhpbzu/c6TSYqLhHV1rhDzEvc5xPU5/VT7Wd4LXtAJK1xezyEZWenPK5scYB5td/xU+tP7saB1PdmW2y6moaqqf9mFrxzOx3wFmzHBw5g7IUbNouGqPTN1teqtRV88l0pz4zYITyxscR9k+uPxUkWAhmSMeWFLVXyvZzSjRVAzdalWsmOhIXt9Sql7hJjmAC6+6Xu12WifVXKvgpYmDJdM8NGPmVjO6GvaLbvQ9TfqsGRzRyRQjH8o89goA6r1vqrcPVD6i611RO+pkEcVGx7vDbk4DWtC5b2SbV03W3FT3CnBdjPc0pPJE3u4qdEu/m1MU/gu1fRl2cHlyR96y6wa20zqemFRYr1SVrP/xPBI+agVqLYncDTOjBqOutsUlM1gklZC4l8YPmR8lgtmv9405c4a+yV81FURkPaYnlrSf6w7EKPdmpInDxmaBV0j9mOPyMDnYu3zub93depviZbnmBCwq4bt7d2u8yWyv1bboKqMlr4nSjofRYjsjurBubo2WG4csd1pgI6ljT1d5cw+CjVxE7ZW/b/WVLVWuWd9LdfElcyU8xY8HJ6+nVd9m+WQePENhUvB8KMtZV2JvvLH+WgphDd3bh7vd1jasDv/LtVx3b23Ywk6ytX/vtXnHYrO+/6moLLCGNfWVDYQ4szy581IW68JjqCGBsetKFlRN7kUVTEGeI/wBAc9VxQZSzO3njj6Kz5jgLD4iZsFu2Q53UdFKHT25Gi9T3R9usWoqKtqmN5jFE8FwHqsra/IJB6Lzv0jZdX7bcRVptstHMyuirGxHw2uLJondC4eox6r0JhJdFlww7HVSVGy+Zp5xohUjinBQ4iVgrS88bxsFfLdL1brRRuqrnXQUkDe8krg0fisHm312tgmMb9ZUGc4912QsB4nNvLlqTRv75KC6TRstcTny0ZP8AJSjuSQP0h5KEuR05PdGP+AuHI5R9WQNDVbODOA6mfqOsPnII6EDyXqBYdZab1RRGssF6pq2Fh950Tw7l+Y8l0dz3l23s1e+kuGq7eyZhw5olDsH6LS3DvtS+Hbyu1FU3WZj79SOgZHE4hscfYHH63xUa9eaVqNEbh3LTVRUCofTPGJsYLw7qCfivVjJSwwNlLO604TgjH5PKTY9tj5O319fyXoHZN3NvdQXCOhteqrfUVMh9yLnw53y9VmpnaMDmHXovOHZ7Q8u4G6lJaG1j6RsDDVmWMe9hrh0B8lK7e7d0bX6RgtVpcJL3Ux+HAZTnwwBjxHD1W2pkvEhM0g0AuPiHgsU8ozF0HmR7vL0W1b/rPTWmafx77e6ShZ2BmkDcrEWb97VSVAhZrGh5846kgfeoI0dPq7czW0NAJ6m6XKqeXAzSEgepx5NXaa+2l1lt4yCe/wBI11PN0bPTuLmNP6rs9lwOzMrgXxs+Eeas0Ps1x0Ujal63yzO/dGl6KWu92u80Mdba66GqgeMtfE8OB+5fXPUxUsLpppGxxsHM57zgAfNeaOhtxNSaAv8AT3Cy10oia4eJSlxMcjfMY9VOegrrNvbsZKYamaGnuMJim8F+HxOz1GR55UlRyTLbTy/MFUuKeCJ+H5mmV24nH5vT71k43A0a57m/vltjS04OZ2/d3XyVm6e39CB7Vq61xnGf6ZpUANz9EP283GqtOOqvaWxtbJHIW4dyu9fU/FdltDtq3dDVVVZ3V5oxBB4pc1gJPXC4PtiYy+C1nVWr/DjHsoDJy2iItb7Kdds3W2/vVW2jt2qrdPM44a1sgBJ+qyeStp4qZ9TLOxkLG8zpC4coHrlea+4Gh7rtvruWxVs4kkY0Sxzw5bluenyK3dw/6xuGubReNrNTV9RPSVFITTzc58Rrexbzf8d1ugy/NJ4MjdOUZmfZ8ytQbk6U3PD3PTrr1Uj3bt7dRyOY/WFqBacEGduQqfwv7a4/u0tI/wDWCgTuloV23m5dbpvnM0LA2SCR+C50ZHTJ8yu12b2vh3P1bUWyor30cFNEJHuiYHOOTjz6LSMvOZvBazZUo/2c41mNGVfaPhkA9lNiq3o2xpozJJrK2EDr7soP4LvtKa50zrS2yV2mbtDXwsdyOcz9E/JRZ1Dwu2iCGqo9L60iqbtAzxfYZ2t5yPp1BXZcJdq1DadV6nprpQ1dLEGRtcJmFrfEDjnGe664bdgzBkjNA+arN3h3EDHSW6Vkue3XQjXQqXOSiNzyhFLKhK1w90qLvGS3/wCl9N4/wuQ/6ilE9wDHHOOiizxjzMdp7TUYeC4VEjvn7i4Mof8AKv2rbwJ/vtbXr/wou6Wu0enta2y+SRmVlFUtnMbehPKfL7ws33i3cn3Rulvd+5zqGjo4yGRPIJc49ysD05TUldrC10lfg001XHHK0+bS4ZC3VxF7UWXRcdpv+m6ZkFHVkwzMYSRz4yD8OyqVdspqOLT8Pmv0RlpsdHn6rZ2nxSCGnyCxnYrbmPXW4NLUV1ZDHQUMzZZIS735iOoaB6Zx9y9A4WshDY2O7ABeWVpvFzsN3iudpqpqaqgd4jXscW5I8j6heke3upG6p24td88VsklRTsdJjzfjr+KmsDLG6MsA6r5Z7XcbbjtMtyu3Geg+iruLq2m0ZoG5X6peA2CM8oJ7u7AD6lQr2y2tuG8Fz1DeKqaSFrS+USj9Od5yQfgBhbB4sdfPqbnSaIoqphiZ/L1gb16/ot+9ak0pd93NLWh8WlIL1TUkzuc+BSF4dnpnqF4vWGz2ORzeZg9F18IYSzRwzrcEjY5pSNFx10WE3W2VdnvVXarhEYqilldDI0+oPkpicK+4Lr7o6XSNfUOfWWzBYX9S+I9vnhRE1G/UFTe5rlqaCrZWVLuZ8lVCYy8jpnsFkW02tJ9DbpWy8iVzKd0ggqgOxiceufkeqi8dY92s9tAq+8XYU5zA7OnStAOx1BPnpekT4myxlpHQjGAoicUu1lFauTX1oiZTtkkEVbDG3HMT2eB6+qlpQ11PXW2GsglD4pGBzHtOeYHsVpPiskjGwkvvDmdVxNAPn1VqyUTZa7nH0XwDgy5YpZmFsZ1t2ioMN6HIOD6hTE4XNtKCk0jHruugbLW12RDzNz4MYOOnxPdQ7Djn8+i9DOH+shqdgdPyMc0NbCWkehBVbwEbXzHm8uy+1e1y3LWxkYiOg86P3aW0428rA3t5K9wGFSPtn1VxVzX5pUP+Ma71Lr7p+yte4QtjkqS0HoT26qO2jKhlFuLY6uYAxx10Rdn05gFKHjA0tU1dqtWq6aJzoaIuhqOXuA7sfllREBIcHNdgg9Heh9VScqSy5zFfp72eMht8NGCI9TzA/ivUmampLpYXwSsbJBNHhwIyHAhecG5Om26S3RvFibnkhnLmdMe47qApobF7mW/Vu11HDU1sQuVHGIKiKRwDiWjHOPgeiivxDXGhum/d2nt0zJo2xxMe+MgguDeqkcu9k9VsoVM9mMNrHZ2ak9p1o79Povr4bbxPbN/bXTxyubHXRvppBn7WBzBbL4xyPatM9OuJv/6rBeGDStTd95IL34DzSWyNz3S46c7hgBZjxjTc180zA1wy2KVzh5491aYwRi3cyl8k+KTjmEwnqB1166UdtMX2bTOrqC/wQRzvo5RKIpDgOx8VmG428GoNwtR226SMdbm0B5qeKGTPK/OeYldJtnTUlZu3p+lr2RvppKxjXtkGQVJPdXh0n1Jry01+j6KkpaKVwjr3MIb4bQQQ4N9SFyY+Kd8BMbum+ysHF2UxVLKMbfj24sOnHsFvnTFLTXLTlqvNTSwSVr6WN5ndGC/JaCcErJmjGcdBgdl8looW2+z01BGD4cETI257+6ML63DHQdM+aujAQAF+YrEhkkc4Hps6WF7uAO2V1I0gdaGX/ZXmqMkAHrkL0g3lroaPYvUk07wB7G9uR6kY/wB68384x16gfeqpxAR4jF989jQ1Tskjpsf2W8NE8SmotGaKotN0tioauGlZ4bZZZC0kZ+C1lrjV9XrrXNbqeup4qeapDR4URyGgDHdTC2W280LcNlrNca3Ttvq6qop+eSWWMOcXZ65Ki/vfb7Za98r3Q2mnhgponMAZC0BrTygkLRkIZ21mOkfseikeEsnip89PHVrckg5tu336rOeEmEv3qrJhnDLe4Z+bgsW4i7pUXLiDvLJpHOZS8kDAT0ADcrL+EiWNm7lxjLwHvoCWt8zhwyup4n9LVNn3jnvYiPsVzY17JPLxGjDh8+y9lhOMBZ6rzDLEOOXiXoS3ovl4ZbhS0W/dFHUkD2mF8MZPk7ofyCmNuRpWl1dtpd7PJE15kp3GM4yQ8dQfwXnTpy81OndVW++Uji2ajnbK3HToD1/DK9FrBrrT2odv4dQUt1pzTyU/iSFzgOTp1BHkuvCTtfXdE5Vv2p4+xVy8OQgBO9Dp5EFebVTC+mq5aWf+khcYnfNpwVKPg8vFT7RqGxmRxp2+HUMaewJyCo2anmgqdbXeelc0wyVcjmEHoQXHqpR8IWl6uktF41TVwujhquWGAnpzNb3Py6rhxIcLnwduquXtCtRP4aBn+chuvvWruKLrxC1mf8Eh7/Ir4+H/AF5p/b7X1bdNQ1Bgp6il8FrmtLjnOfJfTxPvDuIGrc05HskPX6FdfsXtzZdzdY1tovdTU08UNOJGGnfyuLsrB5zkT4ffaQir+hkbbpPh8g3ruvi3r1/QbibmyXe1RPZRQxCCJzxgvwerj6LYvCZpWvqNwqvVj4JGUVLTmFkhHR7nHqAfPsFtO2cJ23NHViapqLnWgOBMc03uux64W67RYrVYLTHbrRSR01NE3DY4xgAKWq4uT3gzznqvn2e47ofY4w+LaeXWtuUKeK9gG+7SO7qCPr/nFYntDueNrNRVtz/c41oq4RC5oeGluDnIWTcU1TFNvu5scjS6KhiaceuT0XLwv2ax3vc6vp71Rw1TW0fNG2VocA7m8s/BRby/7QPhnRKvteSvHwZG+4wuYGjoOhPVWbTarq9T8XNPqGRrojdZpQYubm5WcvQZ+inLHBGwc8bGt5jk4Hf5qP2kdiKnTHEfVa0gdSxWKLnlpYmuw9r3jqMegXbjiBpZeIOHbyht7KmkfIaZ1W13/a4z08iOh+qnqfNXZqc9Sei+R8TiPM2GvxLf1bIxsemlvZueXoiRn3G9e4yilendUHqOyo8ZaRnoe6hHvtozd7UG5lTNUWStuFqid/MfYo+djGft+am+WtLewXEGgnquS3UFlvI46U7w/nZMJZ96iYHH6rzSp9sdxva43Uujry2WN4c1zqcjBB7qWd10Lq/cThaismqqYwakiHjRNGAeZv2QfmFvrw2g+6MfJX8g8PGOq5q2Kjga5gJIKsGd9oFzLSRTPja10Z2CO68vbtorVtguHsl20/cIJ2k5Hguc0n4EeS3btxWb9ae2yrqaxWGpdRxNAo454eWQEnqWjucBTJfRwTOa6VjXkdiWr6GQNb2IAxgAeS1V8O2F5c15G1IZb2lTZSBkNiu12jvqvN656D3UveoKi53TSt8qa6d/PJM+ld1P5KaWyTdZS7XxR64tjKOsjdyQM5A1xjA6FwHYraPIexLcfJX8gDRgLoq45td5e1xO1DcQcZzZmsyq+JrAztryULeIbTG6WptxJKePS1RUWelOaKWiiDucEDJce+ei02zbHcJ3uDRl669CPZnDP1XpoY8Hm7FOQOGCW9fIBc0+FjmeXucdqXxPtNuYyo2nFC3QGloPhyg3Po9P1Vv1xRzU9ugjjZQMqGhsjcd8/gtfcQ2kt39T6yqI6S3VVx041zX0sFJghhA6lw7k5Uv/AA2huAFQx5aux1EOhEPMdKuVeKJK2TOTjibzHy8gvMtu1u4ZkDToy8n5UxUmOGjTu6en6uopNSUdTRadEJMUFSAHeITnLR5BSaEZB+0FeGADoFzVMRHWkEjCVOcQ+0W5m6pqzxNAKRg8uSMK4+SqOyKXXzxdLqGxW/UVlqrRdKVtTSVDOSSNwyCFDHcXhj1dY73NUaRp3Xe2Py5sYOJY/h17qdGArXNDhhcdujFaGnhWPh7ii9gZC+o7oe4PZeZtPoHcu3Vhjp9M6gpZccpMULmkj4kd1mOjuHTcbVV3iN0tctnoi7MlRVkc5HnhvfJ+Kn26NofnlBdjoSuVjQPQ5+C4GYKEd3HXorba9qmRlafCiaxx7uA6rBdEbf2vbvQ5tFipQZGx8zpXD3pZMdSVDLcfTG9GqNaVNdqTTl2rZGOdHC6CAmNrOboG4XoSWtxjC4hGGt5Rg/Arts0GTxiPegPRVnBcW2cTcde5RJI7zcvNe3bb7m01xhqqHSF7jqYXiSJ/s5byuB6HqpxbMya7n2+bJuFT+FdBMWsHKA7wvLmx0yti8gPcNC5Gt6d/uWuljm1CeRx0ujifjWxxAxrbETQR5jursLjkacZHXC5VQ91JKmEbGlGviVsu6N+pqa36WopquxSRH2yCAZkc7PQY8wovHa/cEyeH+8298+cf9Fd+a9MywYKsEY5fLPxUTZxMdmTne4r6Dw97QreEqirBE0j18yo07FWHduwbd32iudO+lh9mcLXTVX9IyXBx8m5x0KjtqHbvdis1DU1t60peKitmeXSyCEvDj2yCPJej3IGu8jkKvhtOc/Ne5sUyWNsbnHQWrGcf2cfdmuxRN5pO6gFtboXd+zbh0Nysenrhb3tkDJpqmLkj8MuHMDn4BTG19t1Z9xNESWW8whsh9+KZo96KTH2h9VmvhNJwAuYsBwttWiyCMxb2FG5zi21lrjb3KGSN82rz21fw87jaZuMoo7PLdaQOPhT0vUlv9ZvqsYpdB7mCKSgo9N6gZHMcOhbC9jHH5dl6XPjY77TQR8VxiCMHo1v3LhOCi5ttJCtMXtXyPhCOxE15HmQoS7b8L+p73c4azWkLrVbmFr3U4IdLLg9WnHYFS5daH6c2/mt2laGGKanpnNpISMM5se7n64WShoHorsDAwFIVqMVdumfmqfneKb2bmEls/COzR2XnPrPQ+8F71bU3TUmlbrVV0hw+SCDmYQM4DeXywux240XvRp/WdNX6X03cqOdzg2U1UfhxuZnJDuZegbmdegA8+oTwyXAkgn1XG3DRtl8UOO1Z5PaZbko/Z5hbya0vit7as26E1jA2cxtL2t7B2Oq+XUdRdaPS1wqLNRe13BkDnQQF3KJHY6DK7wNAOVa4ZKlzvWgvnAd8YeR570vPDVegd4tW6tq79etF3R1XO7q1kYLWAdmjr1A9Vbp3QO9ulLy27ae0zeaKqDeXnbGMEehGeq9EPCZjHKPuVfCYOwCh34WNz/E5jzL6S32m2xVFPwGFgGtEKDF1rOJ+50ElPXUuoPCc0hzYYWsJHpkLtuHjabU7N1G6l1Naqqgit4Lme1REOlkdkZGfh5/FTR8Jn6oVoja3u1oW1uMaHiRziSFGzcczOqSVIIGRh40S0aQdEV5A9EUqqOPqrlxt7lEWF5KuHdXIiLC4nd1cO6Ii9+Sqrh2REWFQqg7oiLyVciIiyVaqj7IREQKqIiLKIiIisd9pXDuiIiqrT3REWCqFXN+yiIgVUREWUPZWoiIrXd1Vv2URZ8lrHdG/bKvRFhewqO7Kg7IiLBRXDsiIioeyp5hERFcqHuiIvSqOyIiIitf5fNERFciIiL//2Q==";
// size = height in px. White rounded plate so it also reads well on the blue menu bar.
function Logo({ size = 48 }) {
  return <img src={LOGO_URI} alt="Ray of Hope" height={size} style={{ height: size, width: "auto", maxWidth: size * 1.4, borderRadius: Math.max(6, size / 6), background: "white", padding: Math.max(2, size / 16), boxSizing: "content-box", objectFit: "contain", flexShrink: 0 }} />;
}

// ── Loading spinner ───────────────────────────────────────────────────────────
function Spinner() {
  return (
    <div style={{ minHeight:"100vh", display:"flex", alignItems:"center", justifyContent:"center", background:"linear-gradient(135deg,#1565C0,#0d47a1)" }}>
      <div style={{ textAlign:"center", color:"white" }}>
        <Logo size={72} />
        <div style={{ marginTop:20, fontSize:16, fontFamily: FONT }}>Loading Ray of Hope...</div>
        <div style={{ marginTop:12, width:48, height:48, border:"4px solid rgba(255,255,255,0.3)", borderTop:"4px solid white", borderRadius:"50%", animation:"spin 1s linear infinite", margin:"12px auto 0" }} />
        <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
export default function App() {
  const [pageRaw, setPage] = useState("dashboard");
  const [searchSeed, setSearchSeed] = useState({ q: "", n: 0 });
  const didNav = useRef(false);
  const [lang, setLangState] = useState(() => { try { return localStorage.getItem("roh_lang") === "ur" ? "ur" : "en"; } catch (e) { return "en"; } });
  const setLang = (l) => { setLangState(l); try { localStorage.setItem("roh_lang", l); } catch (e) { /* ignore */ } };
  useUrduMode(lang);
  const [hc, setHcState] = useState(() => { try { return localStorage.getItem("roh_hc") === "1"; } catch (e) { return false; } });
  const setHc = (v) => { setHcState(v); try { localStorage.setItem("roh_hc", v ? "1" : "0"); } catch (e) { /* ignore */ } };
  useEffect(() => { document.body.classList.toggle("roh-hc", hc); }, [hc]);
  const [dark, setDarkState] = useState(() => { try { return localStorage.getItem("roh_dark") === "1"; } catch (e) { return false; } });
  const setDark = (v) => { setDarkState(v); try { localStorage.setItem("roh_dark", v ? "1" : "0"); } catch (e) { /* ignore */ } };
  useEffect(() => { document.documentElement.classList.toggle("roh-dark", dark); return () => document.documentElement.classList.remove("roh-dark"); }, [dark]);
  // Keyboard & screen-reader support for dialogs and clickable cards (generic, works on every screen)
  useEffect(() => {
    let raf = 0, lastFocus = null, openDlg = null;
    const FOC = 'button:not([disabled]),a[href],input:not([disabled]):not([type=hidden]),select:not([disabled]),textarea:not([disabled]),[tabindex]:not([tabindex="-1"])';
    const overlays = () => Array.from(document.querySelectorAll('div[style*="position: fixed"][style*="inset: 0"],div[style*="position: fixed"][style*="top: 0px"][style*="right: 0px"][style*="bottom: 0px"][style*="left: 0px"]')).filter((el) => el.children.length && !el.closest(".roh-toasts"));
    const run = () => {
      raf = 0;
      const ov = overlays();
      ov.forEach((o) => {
        const box = o.firstElementChild; if (!box || box.getAttribute("role") === "dialog") return;
        box.setAttribute("role", "dialog"); box.setAttribute("aria-modal", "true");
        const t = box.querySelector("h1,h2,h3,h4") || box; box.setAttribute("aria-label", (t.textContent || "Dialog").trim().slice(0, 80) || "Dialog");
      });
      const top = ov.length ? ov[ov.length - 1] : null;
      if (top && top !== openDlg) { lastFocus = document.activeElement; const f = top.querySelectorAll(FOC); const pick = Array.from(f).find((e) => /^(cancel|no|close|ok)$/i.test((e.textContent || "").trim()) || e.tagName === "INPUT") || f[0]; if (pick) pick.focus(); }
      if (!top && openDlg && lastFocus && document.body.contains(lastFocus)) { try { lastFocus.focus(); } catch (e) { /* ignore */ } }
      openDlg = top;
      document.querySelectorAll('div[style*="cursor: pointer"]:not([role]),span[style*="cursor: pointer"]:not([role]),tr[style*="cursor: pointer"]:not([role]),li[style*="cursor: pointer"]:not([role])').forEach((el) => { if (!el.closest("button,a")) { el.setAttribute("role", "button"); el.setAttribute("tabindex", "0"); } });
      document.querySelectorAll("th:not([scope])").forEach((th) => th.setAttribute("scope", th.closest("thead") ? "col" : "row"));
    };
    const onKey = (e) => {
      const ov = overlays(); const top = ov.length ? ov[ov.length - 1] : null;
      if (top && e.key === "Escape") {
        const b = Array.from(top.querySelectorAll("button")).find((x) => /^(cancel|no|close|ok|✕|منسوخ|نہیں|بند کریں|ٹھیک ہے)$/i.test((x.textContent || "").trim()));
        if (b) { e.preventDefault(); b.click(); }
        return;
      }
      if (top && e.key === "Tab") {
        const f = Array.from(top.querySelectorAll(FOC)).filter((x) => x.offsetParent !== null || x === document.activeElement); if (!f.length) return;
        const first = f[0], last = f[f.length - 1];
        if (e.shiftKey && document.activeElement === first) { e.preventDefault(); last.focus(); }
        else if (!e.shiftKey && document.activeElement === last) { e.preventDefault(); first.focus(); }
        else if (!top.contains(document.activeElement)) { e.preventDefault(); first.focus(); }
        return;
      }
      if ((e.key === "Enter" || e.key === " ") && e.target && e.target.getAttribute && e.target.getAttribute("role") === "button" && !/^(BUTTON|A|INPUT|SELECT|TEXTAREA)$/.test(e.target.tagName)) { e.preventDefault(); e.target.click(); }
    };
    const mo = new MutationObserver(() => { if (!raf) raf = requestAnimationFrame(run); });
    mo.observe(document.body, { childList: true, subtree: true });
    document.addEventListener("keydown", onKey);
    run();
    return () => { mo.disconnect(); document.removeEventListener("keydown", onKey); if (raf) cancelAnimationFrame(raf); };
  }, []);
  // Text size (100 / 115 / 130 / 150 %), remembered on this device
  const [zoom, setZoomState] = useState(() => { try { const z = Number(localStorage.getItem("roh_zoom")); return [100, 115, 130, 150].includes(z) ? z : 100; } catch (e) { return 100; } });
  const setZoom = (z) => { setZoomState(z); try { localStorage.setItem("roh_zoom", String(z)); } catch (e) { /* ignore */ } };
  // Accessibility helper: gives icon-only buttons names and connects form labels to their fields.
  useEffect(() => {
    let raf = 0, n = 0;
    const ICON = { "✕": "Close", "✖": "Close", "×": "Close", "‹": "Previous", "›": "Next", "👁": "Show or hide password", "🙈": "Show or hide password", "🗑": "Delete", "✏️": "Edit", "🖨": "Print", "📞": "Call", "💬": "Send WhatsApp message", "⬇": "Download", "☰": "Menu" };
    const run = () => {
      raf = 0;
      const root = document.getElementById("roh-main"); if (!root) return;
      root.querySelectorAll("button[title]:not([aria-label]),a[title]:not([aria-label])").forEach((b) => b.setAttribute("aria-label", b.getAttribute("title")));
      root.querySelectorAll("button:not([aria-label]),a:not([aria-label])").forEach((b) => { const t = (b.textContent || "").trim(); if (t && t.length <= 3 && ICON[t]) b.setAttribute("aria-label", ICON[t]); });
      root.querySelectorAll("label:not([for])").forEach((l) => {
        if (l.querySelector("input,select,textarea")) return;
        let el = l.nextElementSibling;
        if (el && !/^(INPUT|SELECT|TEXTAREA)$/.test(el.tagName)) el = el.children.length === 1 && /^(INPUT|SELECT|TEXTAREA)$/.test(el.children[0].tagName) ? el.children[0] : null;
        if (!el) return;
        if (!el.id) el.id = "roh-f-" + (++n);
        l.htmlFor = el.id;
      });
      root.querySelectorAll("input[placeholder]:not([aria-label]):not([id]),textarea[placeholder]:not([aria-label]):not([id])").forEach((i) => { if (!i.labels || !i.labels.length) i.setAttribute("aria-label", i.getAttribute("placeholder")); });
    };
    const mo = new MutationObserver(() => { if (!raf) raf = requestAnimationFrame(run); });
    const root = document.getElementById("roh-main");
    if (root) mo.observe(root, { childList: true, subtree: true });
    run();
    return () => { mo.disconnect(); if (raf) cancelAnimationFrame(raf); };
  }, []);
  const [globalYear, setGlobalYear] = useState(new Date().getFullYear().toString());
  const [authUser, setAuthUser] = useState(null);   // Firebase auth user
  const [authLoading, setAuthLoading] = useState(true);
  const [userProfile, setUserProfile] = useState(null); // { role, displayName }
  // A login that belongs to a department sees ONLY that department (plus Calendar and Daily Tasks).
  const myDept = userProfile && !isAdminRole(userProfile) ? deptOfUser(userProfile) : null;
  const scopeKey = !userProfile ? "" : isAdminRole(userProfile) ? "admin" : myDept ? "dept:" + myDept.name : "staff";
  const deptOnly = ["calendar", "dailytasks", "requests"];
  const page = myDept ? (pageRaw === myDept.page || deptOnly.includes(pageRaw) ? pageRaw : myDept.page)
    : (!isAdminRole(userProfile) && DEPT_PAGES[pageRaw] ? "dashboard" : pageRaw);

  // live Firestore data
  const [serials,          setSerials]          = useState([]);
  const [receivings,       setReceivings]       = useState([]);
  const [expenses,         setExpenses]         = useState([]);
  const [cases,            setCases]            = useState([]);
  const [loans,            setLoans]            = useState([]);
  const [donations,        setDonations]        = useState([]);
  const [workPlanEntries,  setWorkPlanEntries]  = useState([]);
  const [users,            setUsers]            = useState([]);
  const [auditLog,         setAuditLog]         = useState([]);
  const [dailyTasks,       setDailyTasks]       = useState([]);
  const [campaigns,        setCampaigns]        = useState([]);
  const [pledges,          setPledges]          = useState([]);
  const [monthlyDonors,    setMonthlyDonors]    = useState([]);
  const [eduData,          setEduData]          = useState({});
  const [events,           setEvents]           = useState([]);
  const [dayCounts,        setDayCounts]        = useState([]);
  const [requests,         setRequests]         = useState([]);
  const [syncing,          setSyncing]          = useState(false);
  const serialCounter = useRef({ loans: 0, donations: 0 }); // last running number handed out (so several saves in a row never repeat one)

  const [menuOpen, setMenuOpen] = useState(false);

  // ── Mobile support ────────────────────────────────────────────────────────
  // Phones need a "device width" viewport, otherwise they show a shrunken desktop page.
  useEffect(() => {
    if (!document.querySelector('meta[name="viewport"]')) {
      const m = document.createElement("meta");
      m.name = "viewport"; m.content = "width=device-width, initial-scale=1";
      document.head.appendChild(m);
    }
  }, []);

  // On phones every table becomes a list of cards. Each cell gets a data-label
  // (its column heading) so the card can print "Amount  ·  Rs. 5,000". Done here
  // once, for every page, by watching the content area as pages re-render.
  useEffect(() => {
    if (!authUser) return;
    const root = document.getElementById("roh-main");
    if (!root) return;
    const enhance = () => {
      root.querySelectorAll("table").forEach((t) => {
        // very wide / merged-cell tables stay as tables and scroll sideways
        if (t.classList.contains("roh-ledger") || t.querySelector("[rowspan]") || t.querySelector("th[colspan]")) { t.classList.add("roh-scroll"); return; }
        t.classList.add("roh-card");
        // professional list look (dark header, zebra rows, right-aligned figures) for ordinary data tables
        const isList = !t.querySelector("thead th[style*='background']");
        if (isList) t.classList.add("roh-list");
        const heads = Array.from(t.querySelectorAll("thead th")).map((h) => h.textContent.trim());
        t.querySelectorAll("tr").forEach((tr) => {
          if (tr.parentElement && tr.parentElement.tagName === "THEAD") return;
          let col = 0;
          Array.from(tr.children).forEach((td) => {
            const span = td.colSpan || 1;
            const label = span === 1 ? (heads[col] || "") : "";
            if (td.getAttribute("data-label") !== label) td.setAttribute("data-label", label);
            col += span;
          });
        });
        if (isList) {
          const numRe = /^(Rs\.?\s*)?-?\d[\d,]*(\.\d+)?%?$/;
          const hasFmt = (x) => /Rs|,|\.|%/.test(x);
          const colNum = {};
          t.querySelectorAll("tbody tr").forEach((tr) => {
            let col = 0;
            Array.from(tr.children).forEach((td) => {
              const span = td.colSpan || 1;
              const txt = td.textContent.trim();
              const num = span === 1 && td.children.length === 0 && numRe.test(txt) && hasFmt(txt);
              if (num) { colNum[col] = true; if (td.style.textAlign !== "right") { td.style.textAlign = "right"; td.dataset.num = "1"; } }
              else if (td.dataset.num) { td.style.textAlign = ""; delete td.dataset.num; }
              col += span;
            });
          });
          Array.from(t.querySelectorAll("thead th")).forEach((th, i) => {
            if (colNum[i]) { if (th.style.textAlign !== "right") { th.style.textAlign = "right"; th.dataset.num = "1"; } }
            else if (th.dataset.num) { th.style.textAlign = ""; delete th.dataset.num; }
          });
        }
      });
    };
    let raf = 0;
    enhance();
    const obs = new MutationObserver(() => { cancelAnimationFrame(raf); raf = requestAnimationFrame(enhance); });
    obs.observe(root, { childList: true, subtree: true });
    // On phones the form sits above the list, so tapping "Edit" scrolls back up to the form.
    const onClick = (e) => {
      const b = e.target.closest && e.target.closest("button");
      if (b && /^Edit\b/.test(b.textContent.trim()) && window.innerWidth <= 768) {
        setTimeout(() => window.scrollTo({ top: 0, behavior: "smooth" }), 60);
      }
    };
    root.addEventListener("click", onClick);
    return () => { obs.disconnect(); cancelAnimationFrame(raf); root.removeEventListener("click", onClick); };
  }, [authUser, authLoading]);

  // ── Auth listener ─────────────────────────────────────────────────────────
  useEffect(() => {
    return onAuthStateChanged(auth, async (u) => {
      setAuthUser(u);
      if (u) {
        // load user profile from Firestore users collection
        const unsub = onSnapshot(doc(db, "users", u.uid), snap => {
          if (snap.exists() && snap.data().active === false) {
            try { sessionStorage.setItem("roh_msg", "This account has been deactivated. Please contact the administrator."); } catch (e) { /* ignore */ }
            signOut(auth); return;
          }
          if (snap.exists()) setUserProfile(snap.data());
          else setUserProfile({ displayName: u.email, role: "Viewer", noProfile: true });
        });
        setAuthLoading(false);
        return unsub;
      } else {
        setUserProfile(null);
        setAuthLoading(false);
      }
    });
  }, []);

  // ── Firestore listeners (only when logged in, and only for what this login may see) ──
  useEffect(() => {
    if (!authUser || !scopeKey) return;
    const feeds = [];
    const add = (col, setter) => feeds.push(subscribe(col, setter));
    // needed by everyone
    add("users", setUsers);
    if (scopeKey.startsWith("dept:")) {
      const dn = scopeKey.slice(5);
      feeds.push(subscribeWhere("dailytasks", "dept", [dn], setDailyTasks));
      feeds.push(subscribeWhere("events", "dept", [dn, ""], setEvents));
      feeds.push(subscribeWhere("requests", "dept", [dn], setRequests));
    } else { add("dailytasks", setDailyTasks); add("events", setEvents); add("requests", setRequests); }
    // the main app: not for a department login
    if (!scopeKey.startsWith("dept:")) {
      add("serials", setSerials); add("receivings", setReceivings); add("expenses", setExpenses); add("cases", setCases);
      add("loans", setLoans); add("donations", setDonations); add("workplan", setWorkPlanEntries); add("audit_log", setAuditLog);
      add("campaigns", setCampaigns); add("pledges", setPledges); add("monthlydonors", setMonthlyDonors); add("daycounts", setDayCounts);
    }
    // department books: an Admin gets all three, a department login gets only its own
    EDU_DEPTS.filter((d) => scopeKey === "admin" || scopeKey === "dept:" + d.name).forEach((d) =>
      Object.values(d.cols).forEach((col) => add(col, (rows) => setEduData((x) => ({ ...x, [col]: rows })))));
    return () => feeds.forEach((u) => u());
  }, [authUser, scopeKey]);

  // ── CRUD wrappers passed to pages ─────────────────────────────────────────
  // Each collection gets: add, update, remove
  const actorLabel = userProfile?.displayName || authUser?.email || "Unknown";
  const logAudit = async (action, col, recordId, data) => {
    try {
      await addDoc(collection(db, "audit_log"), {
        action, collection: col, recordId,
        data: data || null,
        actor: actorLabel,
        timestamp: new Date().toISOString(),
      });
    } catch (e) { /* never let logging failure block the real action */ }
  };
  // sections whose adds and edits (not only deletes) are written to the audit log
  const AUDIT_EDITS = new Set(["requests", "events", "daycounts", ...EDU_COLS]);
  const clean = (v) => (typeof v === "string" && v.startsWith("data:image") ? "[photo]" : v);
  const withEditLog = (col, saveRaw) => async (data) => {
    let before = null;
    if (data.id) { try { const sn = await getDoc(doc(db, col, data.id)); if (sn.exists()) before = sn.data(); } catch (e) { /* log without the old values */ } }
    const res = await saveRaw(data);
    try {
      const { id, ...rest } = data;
      if (before) {
        const ch = {};
        Object.keys(rest).forEach((k) => { if (JSON.stringify(before[k]) !== JSON.stringify(rest[k])) ch[k] = [clean(before[k]), clean(rest[k])]; });
        if (Object.keys(ch).length) await logAudit("edit", col, data.id, { changed: ch });
      } else await logAudit("create", col, data.id || (res && res.id) || "", Object.fromEntries(Object.entries(rest).map(([k, v]) => [k, clean(v)])));
    } catch (e) { /* the save itself already worked */ }
    return res;
  };
  const mkCRUDraw = (col) => ({
    add:    (data) => { const { id, ...rest } = data; return addDoc(collection(db, col), { ...rest, createdAt: new Date().toISOString() }); },
    update: (data) => { const { id, ...rest } = data; return updateDoc(doc(db, col, id), rest); },
    remove: async (id) => {
      // Fetch the record before it's gone so the audit log has something
      // useful to show, not just "something with this ID was deleted".
      // Logging failure never blocks the actual delete — it's a record of
      // what happened, not a gatekeeper.
      if (col !== "audit_log") {
        try {
          const snap = await getDoc(doc(db, col, id));
          if (snap.exists()) await logAudit("delete", col, id, snap.data());
        } catch (e) { /* proceed with delete regardless */ }
      }
      return deleteDoc(doc(db, col, id));
    },
    save:   (data) => {
      // setDoc(..., {merge:true}) creates the doc if it doesn't exist yet, or
      // merges into it if it does — unlike updateDoc, which throws when the
      // document isn't there. This matters whenever a specific ID is passed
      // in (e.g. auto-synced Serial Numbers using a deterministic ID), since
      // that document may not exist in Firestore yet on first save.
      const raw = (d) => {
        if (d.id) { const { id, ...rest } = d; return setDoc(doc(db, col, id), rest, { merge: true }); }
        const { id, ...rest } = d; return addDoc(collection(db, col), { ...rest, createdAt: new Date().toISOString() });
      };
      return AUDIT_EDITS.has(col) ? withEditLog(col, raw)(data) : raw(data);
    },
  });
  // Same operations, plus a "Saved" / "Could not save" message after each one.
  const mkCRUD = (col) => {
    const r = mkCRUDraw(col);
    return {
      add:    (d)  => notifyResult(col, "Saved", r.add(d)),
      update: (d)  => notifyResult(col, "Changes saved", r.update(d)),
      remove: (id) => {
        // Deleting is for Admins only (daily tasks stay open to every editor).
        if (col !== "dailytasks" && !isAdminRole(userProfile)) {
          const err = new Error("Only an Admin can delete records."); err.code = "roh/forbidden";
          toast(err.message, "err"); return Promise.reject(err);
        }
        return notifyResult(col, "Deleted", r.remove(id));
      },
      save:   (d)  => notifyResult(col, d && d.id ? "Changes saved" : "Saved", r.save(d)),
    };
  };

  // A NEW loan / donation saved without a serial number gets the next running number automatically.
  const withRunningSerial = (base, key, getList) => {
    const stamp = (data) => {
      if (data.id || String(data.serialNo || "").trim()) return data;
      serialCounter.current[key] = Math.max(serialCounter.current[key], highestNo(getList())) + 1;
      return { ...data, serialNo: String(serialCounter.current[key]) };
    };
    return { ...base, save: (data) => base.save(stamp(data)), add: (data) => base.add(stamp(data)) };
  };
  const crud = {
    serials:    mkCRUD("serials"),
    receivings: mkCRUD("receivings"),
    expenses:   mkCRUD("expenses"),
    cases:      mkCRUD("cases"),
    loans:      withRunningSerial(mkCRUD("loans"), "loans", () => loans),
    donations:  withRunningSerial(mkCRUD("donations"), "donations", () => donations),
    workplan:   mkCRUD("workplan"),
    users:      mkCRUD("users"),
    dailytasks: mkCRUD("dailytasks"),
    campaigns:  mkCRUD("campaigns"),
    pledges:    mkCRUD("pledges"),
    monthlydonors: mkCRUD("monthlydonors"),
    events:     mkCRUD("events"),
    requests:   mkCRUD("requests"),
    daycounts:  mkCRUD("daycounts"),
  };
  EDU_COLS.forEach((c) => { crud[c] = mkCRUD(c); });

  // (hooks must stay above the early returns below)
  useEffect(() => {
    const NAMES = { dashboard: "Dashboard", search: "Search", receivings: "Receivings", expenses: "Expenses", summary: "Summary", cases: "Cases", loans: "Loans", donations: "Donations", workplan: "Work Plan", dailytasks: "Daily Tasks", school: "School", stitching: "Stitching Centre", it: "IT Centre", calendar: "Calendar", requests: "Requests", serials: "Serial Numbers", users: "Users", backup: "Backup" };
    document.title = (NAMES[page] || "Ray of Hope") + " — Ray of Hope";
    if (didNav.current) { const m = document.getElementById("roh-main"); if (m) m.focus({ preventScroll: true }); }
    didNav.current = true;
  }, [page]);
  // red number on Requests: the Admin sees how many wait for a decision; a department sees how many were answered since it last looked
  const reqSeenKey = authUser ? "roh_req_seen_" + authUser.uid : "";
  const [reqSeen, setReqSeen] = useState("");
  const [pwOpen, setPwOpen] = useState(false);
  useEffect(() => { try { setReqSeen(reqSeenKey ? localStorage.getItem(reqSeenKey) || "" : ""); } catch (e) { setReqSeen(""); } }, [reqSeenKey]);
  useEffect(() => {
    if (page === "requests" && reqSeenKey) { const v = new Date().toISOString(); setReqSeen(v); try { localStorage.setItem(reqSeenKey, v); } catch (e) { /* not remembered */ } }
  }, [page, reqSeenKey]);
  if (authLoading) return <Spinner />;
  if (!authUser)   return <ConfirmProvider><PrintProvider><LoginPage /></PrintProvider></ConfirmProvider>;

  const reqBadge = myDept
    ? requests.filter((r) => r.dept === myDept.name && r.decidedAt && r.decidedAt > reqSeen).length
    : (canEditData(userProfile) ? requests.filter((r) => (r.status || "Pending") === "Pending").length : 0);
  const navAll = [
    { id: "dashboard",  label: "Dashboard",      icon: "🏠", group: "Overview" },
    { id: "search",     label: "Search",         icon: "🔍", group: "Overview" },
    { id: "receivings", label: "Receivings",     icon: "📥", group: "Finance" },
    { id: "expenses",   label: "Expenses",       icon: "📤", group: "Finance" },
    { id: "daybook",    label: "Day Ledger",     icon: "📒", group: "Finance" },
    { id: "summary",    label: "Summary",        icon: "📊", group: "Finance" },
    { id: "cases",      label: "Cases",          icon: "📋", group: "Welfare" },
    { id: "loans",      label: "Loans",          icon: "🏦", group: "Welfare" },
    { id: "donations",  label: "Donations",      icon: "💝", group: "Welfare" },
    { id: "workplan",   label: "Work Plan",      icon: "📅", group: "Work" },
    { id: "calendar",   label: "Calendar",       icon: "📆", group: "Work" },
    { id: "requests",   label: "Requests",       icon: "🙏", group: "Work", badge: reqBadge },
    { id: "dailytasks", label: "Daily Tasks",    icon: "📝", group: "Work" },
    { id: "serials",    label: "Serial Numbers", icon: "🔢", group: "Work" },
    { id: "users",      label: "Users",          icon: "👥", group: "Admin" },
    ...(canEditData(userProfile) ? [{ id: "backup", label: "Backup", icon: "💾", group: "Admin" }] : []),
  ];

  const deptItem = (d) => ({ id: d.page, label: d.name, icon: d.icon, group: "Departments" });
  const nav = myDept
    ? [deptItem(myDept), { id: "calendar", label: "Calendar", icon: "📆", group: "Work" }, { id: "requests", label: "Requests", icon: "🙏", group: "Work", badge: reqBadge }, { id: "dailytasks", label: "Daily Tasks", icon: "📝", group: "Work" }]
    : [...navAll.slice(0, navAll.findIndex((n) => n.id === "workplan")), ...(isAdminRole(userProfile) ? EDU_DEPTS.map(deptItem) : []), ...navAll.slice(navAll.findIndex((n) => n.id === "workplan"))];

  const props = { serials, receivings, expenses, cases, loans, donations, workPlanEntries, users, auditLog, dailyTasks: myDept ? dailyTasks.filter((t) => t.dept === myDept.name) : dailyTasks, campaigns, pledges, monthlyDonors, dayCounts, eduData, events, requests: myDept ? requests.filter((r) => r.dept === myDept.name) : requests, stitchOrders: eduData.stitchorders || [], crud, user: { ...userProfile, email: authUser.email, uid: authUser.uid }, globalYear, setGlobalYear };

  PRINT_USER = (userProfile && userProfile.displayName) || (authUser && authUser.email) || "";
  const goTo = (id, q) => { if (id === "search") setSearchSeed({ q: q || "", n: Date.now() }); setPage(id); setMenuOpen(false); window.scrollTo(0, 0); };
  const handleLogout = () => signOut(auth);

  return (
    <ConfirmProvider>
    <CropProvider>
    <PrintProvider>
    <style>{`@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}`}</style>
    <style>{"@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');"}</style>
    <style>{APP_CSS}</style>
    <style>{MOBILE_CSS}</style>
    <a className="roh-skip" href="#roh-main">Skip to main content</a>
    <ToastHost />
    <UpdateBar />
    <IdleGuard onSignOut={handleLogout} />
    {pwOpen && <ChangePasswordDialog onClose={() => setPwOpen(false)} />}
    <OfflineBar />
    <div style={{ display:"flex", minHeight:"100vh", fontFamily: FONT, background:"#f3f6fb" }}>
      {/* Phone top bar + slide-out menu backdrop (hidden on desktop) */}
      <div className="roh-top">
        <button onClick={() => setMenuOpen(true)} aria-label="Menu">☰</button>
        <Logo size={30} />
        <div className="t">{(nav.find((n) => n.id === page) || {}).label || "Ray of Hope"}</div>
      </div>
      <div className={"roh-backdrop" + (menuOpen ? " open" : "")} onClick={() => setMenuOpen(false)} />
      {/* Sidebar */}
      <div className={"roh-side" + (menuOpen ? " open" : "")} style={{ width:220, background:"linear-gradient(180deg,#0d47a1 0%,#1565C0 100%)", color:"white", display:"flex", flexDirection:"column", position:"fixed", top:0, left:0, height:"100vh", zIndex:100 }}>
        <div style={{ padding:"20px 16px", borderBottom:"1px solid rgba(255,255,255,0.2)", display:"flex", alignItems:"center", gap:10 }}>
          <Logo size={42} />
          <div>
            <div style={{ fontWeight:"bold", fontSize:13, lineHeight:1.2 }}>Ray of Hope</div>
            <div style={{ fontSize:11, opacity:0.7 }}>NGO Management</div>
          </div>
        </div>
        {/* Live sync indicator */}
        <div style={{ padding:"6px 16px", background:"rgba(0,255,0,0.1)", borderBottom:"1px solid rgba(255,255,255,0.1)", fontSize:10, display:"flex", alignItems:"center", gap:5 }}>
          <span style={{ width:7, height:7, borderRadius:"50%", background:"#4caf50", display:"inline-block", boxShadow:"0 0 6px #4caf50" }} />
          Live Sync Active
        </div>
        <nav style={{ flex:1, padding:"12px 8px", overflowY:"auto" }}>
          {nav.map((n, i) => (
            <Fragment key={n.id}>
              {(i === 0 || nav[i - 1].group !== n.group) && <div className="roh-navgroup">{n.group}</div>}
              <button className="roh-navbtn" onClick={() => { setPage(n.id); setMenuOpen(false); window.scrollTo(0, 0); }} style={{
                display:"flex", alignItems:"center", gap:10, width:"100%", padding:"9px 12px",
                background: page===n.id ? "rgba(255,255,255,0.18)" : "transparent",
                border:"none", borderRadius:8, color:"white", cursor:"pointer",
                fontSize:13, fontFamily: FONT, fontWeight: page===n.id ? 600 : 400, marginBottom:2, textAlign:"left",
                borderLeft: page===n.id ? "3px solid #ffffff" : "3px solid transparent",
              }}>
                <span style={{ width:20, textAlign:"center" }}>{n.icon}</span> {n.label}{n.badge > 0 && <span aria-label={`${n.badge} waiting`} style={{ marginLeft:"auto", background:"#ff5252", color:"white", borderRadius:999, fontSize:11, fontWeight:700, padding:"1px 7px" }}>{n.badge}</span>}
              </button>
            </Fragment>
          ))}
        </nav>
        <div style={{ padding:"12px 16px", borderTop:"1px solid rgba(255,255,255,0.2)", fontSize:12 }}>
          <div style={{ opacity:0.7, fontSize:10 }}>Logged in as</div>
          <div style={{ fontWeight:"bold", fontSize:12, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{userProfile?.displayName || authUser.email}</div>
          <div style={{ opacity:0.6, fontSize:10, marginBottom:6 }}>{userProfile?.role || "Viewer"}</div>
          <button onClick={() => setPwOpen(true)} style={{ background:"rgba(255,255,255,0.18)", border:"1px solid rgba(255,255,255,0.35)", color:"white", borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:13, fontFamily: FONT, fontWeight:600, width:"100%", marginBottom:8 }}>🔑 Change password</button>
          <button onClick={() => setLang(lang === "ur" ? "en" : "ur")} aria-label={lang === "ur" ? "Switch to English" : "اردو میں تبدیل کریں"} style={{ background:"rgba(255,255,255,0.18)", border:"1px solid rgba(255,255,255,0.35)", color:"white", borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:13, fontFamily: FONT, fontWeight:600, width:"100%", marginBottom:8 }}>{lang === "ur" ? "🌐 English" : "🌐 اردو"}</button>
          <button onClick={() => setDark(!dark)} aria-pressed={dark} style={{ background: dark ? "#ffffff" : "rgba(255,255,255,0.18)", color: dark ? "#0d47a1" : "white", border:"1px solid rgba(255,255,255,0.35)", borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:12, fontFamily: FONT, fontWeight:600, width:"100%", marginBottom:8 }}>{dark ? "☀ Dark mode: ON" : "🌙 Dark mode"}</button>
          <button onClick={() => setHc(!hc)} aria-pressed={hc} style={{ background: hc ? "#ffffff" : "rgba(255,255,255,0.18)", color: hc ? "#0d47a1" : "white", border:"1px solid rgba(255,255,255,0.35)", borderRadius:6, padding:"5px 10px", cursor:"pointer", fontSize:12, fontFamily: FONT, fontWeight:600, width:"100%", marginBottom:8 }}>{hc ? "◐ High contrast: ON" : "◐ High contrast"}</button>
          <div style={{ display:"flex", alignItems:"center", gap:6, marginBottom:8 }} role="group" aria-label="Text size">
            <span style={{ fontSize:10, opacity:0.75, flex:1 }}>Text size {zoom}%</span>
            <button onClick={() => setZoom([100, 115, 130, 150][Math.max(0, [100, 115, 130, 150].indexOf(zoom) - 1)])} disabled={zoom === 100} aria-label="Make text smaller" style={{ background:"rgba(255,255,255,0.18)", border:"none", color:"white", borderRadius:6, width:30, height:26, cursor:"pointer", fontSize:12, fontFamily: FONT, fontWeight:700, opacity: zoom === 100 ? 0.4 : 1 }}>A−</button>
            <button onClick={() => setZoom([100, 115, 130, 150][Math.min(3, [100, 115, 130, 150].indexOf(zoom) + 1)])} disabled={zoom === 150} aria-label="Make text larger" style={{ background:"rgba(255,255,255,0.18)", border:"none", color:"white", borderRadius:6, width:30, height:26, cursor:"pointer", fontSize:15, fontFamily: FONT, fontWeight:700, opacity: zoom === 150 ? 0.4 : 1 }}>A+</button>
          </div>
          <button onClick={handleLogout} style={{ background:"#D32F2F", border:"none", color:"white", padding:"6px 12px", borderRadius:6, cursor:"pointer", fontSize:12, fontFamily: FONT, width:"100%" }}>Logout</button>
          <div style={{ opacity:0.55, fontSize:10, marginTop:8, textAlign:"center" }}>Version {APP_VERSION}</div>
        </div>
      </div>
      {/* Main content */}
      <div id="roh-main" role="main" tabIndex={-1} data-zoom={zoom} className="roh-content" style={{ marginLeft:220, flex:1, padding:24, minWidth:0 }}>
        {userProfile && userProfile.noProfile && <NoProfileBar authUser={authUser} users={users} />}
        <div key={page} className="roh-page" style={{ maxWidth:1200, margin:"0 auto" }}>
          <ErrorBoundary resetKey={page}>
          {page==="dashboard"  && <Dashboard {...props} go={goTo} />}
          {page==="search"     && <SearchPage {...props} go={goTo} seed={searchSeed} />}
          {page==="workplan"   && <WorkPlanPage {...props} />}
          {page==="dailytasks" && <DailyTasksPage {...props} />}
          {DEPT_PAGES[page] && (() => { const DP = DEPT_PAGES[page]; return <Section name={(EDU_DEPTS.find((d) => d.page === page) || {}).name || "Department"}><DP {...props} go={goTo} /></Section>; })()}
          {page==="calendar" && <Section name="Calendar"><CalendarPage {...props} go={goTo} /></Section>}
          {page==="requests" && <Section name="Requests"><RequestsPage {...props} go={goTo} /></Section>}
          {page==="serials"    && <SerialsPage {...props} />}
          {page==="receivings" && <ReceivingsPage {...props} />}
          {page==="expenses"   && <ExpensesPage {...props} />}
          {page==="daybook"    && <Section name="Day Ledger"><DayLedgerPage {...props} go={goTo} /></Section>}
          {page==="cases"      && <CasesPage {...props} />}
          {page==="loans"      && <LoansPage {...props} />}
          {page==="donations"  && <DonationsHub {...props} />}
          {page==="summary"    && <SummaryPage {...props} />}
          {page==="users"      && <UsersPage {...props} />}
          {page==="backup"     && <BackupPage {...props} />}
          </ErrorBoundary>
        </div>
      </div>
      {/* Phone bottom tabs + "jump between form and list" button (hidden on desktop) */}
      {["serials","receivings","expenses","cases","loans","donations"].includes(page) && (
        <button className="roh-jump" onClick={() => {
          const sp = document.querySelector(".roh-split");
          if (!sp || !sp.children[1]) return;
          const listTop = sp.children[1].getBoundingClientRect().top + window.scrollY - 62;
          window.scrollTo({ top: window.scrollY < listTop - 40 ? listTop : 0, behavior: "smooth" });
        }}>⇅ Form / List</button>
      )}
      <div className="roh-bottom">
        {(myDept ? [[myDept.page, myDept.icon, myDept.name.split(" ")[0]], ["calendar", "📆", "Calendar"], ["requests", "🙏", "Requests", reqBadge], ["dailytasks", "📝", "Tasks"]] : [["dashboard","🏠","Home"],["receivings","📥","Receipts"],["expenses","📤","Expenses"],["cases","📋","Cases"]]).map(([id, ic, lb, bd]) => (
          <button key={id} className={page === id ? "on" : ""} onClick={() => { setPage(id); setMenuOpen(false); window.scrollTo(0, 0); }}><span>{ic}</span>{lb}{bd > 0 && <b style={{ background:"#ff5252", color:"white", borderRadius:999, fontSize:10, padding:"0 5px", marginLeft:3 }}>{bd}</b>}</button>
        ))}
        <button className={menuOpen ? "on" : ""} onClick={() => setMenuOpen((o) => !o)}><span>☰</span>More</button>
      </div>
    </div>
    </PrintProvider>
    </CropProvider>
    </ConfirmProvider>
  );
}

// ── Login Page (Firebase Auth) ────────────────────────────────────────────────
function LoginPage() {
  const [email, setEmail]     = useState("");
  const [pass,  setPass]      = useState("");
  const [err,   setErr]       = useState(() => { try { const m = sessionStorage.getItem("roh_msg"); if (m) sessionStorage.removeItem("roh_msg"); return m || ""; } catch (e) { return ""; } });
  const [info,  setInfo]      = useState("");
  const [loading, setLoading] = useState(false);
  const [showPass, setShowPass] = useState(false);
  const [rememberMe, setRememberMe] = useState(true);
  const [mode, setMode]       = useState("login"); // "login" | "reset"

  const handle = async () => {
    if (!email || !pass) return setErr("Please enter email and password");
    setLoading(true); setErr(""); setInfo("");
    try {
      await setPersistence(auth, rememberMe ? browserLocalPersistence : browserSessionPersistence);
      await signInWithEmailAndPassword(auth, email, pass);
    } catch (e) {
      setErr(e.code === "auth/invalid-credential" || e.code === "auth/wrong-password" || e.code === "auth/user-not-found"
        ? "Wrong email or password" : "Login failed: " + e.message);
    }
    setLoading(false);
  };

  const handleReset = async () => {
    if (!email) return setErr("Enter your email address first, then tap Reset.");
    setLoading(true); setErr(""); setInfo("");
    try {
      await sendPasswordResetEmail(auth, email);
      setInfo("Password reset link sent. Check your email inbox (and spam folder).");
    } catch (e) {
      setErr(e.code === "auth/user-not-found" ? "No account found with that email." : "Could not send reset email: " + e.message);
    }
    setLoading(false);
  };

  return (
    <div style={{ minHeight:"100vh", background:"linear-gradient(135deg,#1565C0 0%,#0d47a1 50%,#1a237e 100%)", display:"flex", alignItems:"center", justifyContent:"center", padding:16 }}>
      <div style={{ background:"white", borderRadius:16, padding:"32px 28px", width:"100%", maxWidth:380, boxShadow:"0 20px 60px rgba(0,0,0,0.3)" }}>
        <div style={{ textAlign:"center", marginBottom:24 }}>
          <Logo size={68} />
          <h2 style={{ margin:"10px 0 3px", color:"#1565C0", fontFamily: FONT, fontSize:22 }}>Ray of Hope</h2>
          <p style={{ color:"#888", margin:0, fontSize:13 }}>NGO Management System</p>
        </div>
        {err  && <div style={{ background:"#ffebee", color:"#c62828", padding:"9px 12px", borderRadius:8, marginBottom:14, fontSize:13, textAlign:"center" }}>{err}</div>}
        {info && <div style={{ background:"#e8f5e9", color:"#2e7d32", padding:"9px 12px", borderRadius:8, marginBottom:14, fontSize:13, textAlign:"center" }}>{info}</div>}

        <label style={{ fontSize:12, color:"#555", fontWeight:"bold", display:"block", marginBottom:4 }}>Email</label>
        <input placeholder="you@example.com" type="email" value={email} onChange={e=>setEmail(e.target.value)} style={{ ...inp, fontSize:15, padding:"11px 12px" }} />

        {mode === "login" && (<>
          <label style={{ fontSize:12, color:"#555", fontWeight:"bold", display:"block", marginBottom:4, marginTop:10 }}>Password</label>
          <div style={{ position:"relative" }}>
            <input placeholder="Enter password" type={showPass?"text":"password"} value={pass}
              onChange={e=>setPass(e.target.value)} onKeyDown={e=>e.key==="Enter"&&handle()}
              style={{ ...inp, fontSize:15, padding:"11px 40px 11px 12px", margin:0 }} />
            <button type="button" onClick={()=>setShowPass(s=>!s)}
              style={{ position:"absolute", right:10, top:"50%", transform:"translateY(-50%)", background:"none", border:"none", cursor:"pointer", fontSize:18, color:"#888", padding:2 }}>
              {showPass?"🙈":"👁"}
            </button>
          </div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginTop:12 }}>
            <label style={{ display:"flex", alignItems:"center", gap:6, fontSize:13, color:"#555", cursor:"pointer" }}>
              <input type="checkbox" checked={rememberMe} onChange={e=>setRememberMe(e.target.checked)} style={{ width:15, height:15, accentColor:"#1565C0" }} />
              Remember me
            </label>
            <button type="button" onClick={()=>{ setMode("reset"); setErr(""); setInfo(""); }}
              style={{ background:"none", border:"none", color:"#1565C0", fontSize:13, cursor:"pointer", textDecoration:"underline", padding:0 }}>
              Forgot password?
            </button>
          </div>
          <button onClick={handle} disabled={loading} style={{ width:"100%", marginTop:18, padding:"13px", background:loading?"#90caf9":"#1565C0", color:"white", border:"none", borderRadius:8, fontFamily: FONT, fontSize:16, fontWeight:"bold", cursor:loading?"not-allowed":"pointer" }}>
            {loading?"Signing in...":"Login"}
          </button>
          <p style={{ textAlign:"center", fontSize:11, color: "#667480", marginTop:16 }}>Contact your administrator for login credentials</p>
        </>)}

        {mode === "reset" && (<>
          <p style={{ fontSize:12, color:"#888", marginTop:10, marginBottom:14, lineHeight:1.5 }}>
            Enter the email address you log in with. We'll send a link to reset your password.
          </p>
          <button onClick={handleReset} disabled={loading} style={{ width:"100%", marginTop:4, padding:"13px", background:loading?"#90caf9":"#1565C0", color:"white", border:"none", borderRadius:8, fontFamily: FONT, fontSize:16, fontWeight:"bold", cursor:loading?"not-allowed":"pointer" }}>
            {loading?"Sending...":"Send reset link"}
          </button>
          <button type="button" onClick={()=>{ setMode("login"); setErr(""); setInfo(""); }}
            style={{ width:"100%", marginTop:10, background:"none", border:"none", color:"#1565C0", fontSize:13, cursor:"pointer", textDecoration:"underline", padding:6 }}>
            ← Back to login
          </button>
        </>)}
      </div>
    </div>
  );
}


// Orange bar for Admins when no backup has been taken from this device for 3+ days: one tap saves it.
function BackupDueBar({ user, live }) {
  const [last, setLast] = useState(getLastBackup());
  const [busy, setBusy] = useState(false);
  if (!isAdminRole(user)) return null;
  const days = last ? Math.floor((Date.now() - new Date(last).getTime()) / 86400000) : null;
  if (days !== null && days < 3) return null;
  const run = async () => {
    setBusy(true);
    try {
      const { data, notes } = await readAllCollections(live);
      const r = await saveBackupJSON(data, user && (user.email || user.displayName));
      setLast(r.stamp);
      toast(`Backup saved — ${r.total} records${notes.length ? " (some sections taken from the loaded copy)" : ""}`);
    } catch (e) { toast("Backup failed: " + ((e && e.message) || e), "err"); }
    finally { setBusy(false); }
  };
  return (
    <div style={{ background: "#fff3e0", border: "1px solid #ffcc80", borderRadius: 12, padding: "10px 14px", marginBottom: 16, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
      <span style={{ flex: 1, minWidth: 220, fontSize: 13 }}>💾 <b>Backup is due.</b> {days === null ? "No backup has been taken from this device yet." : `The last backup from this device was ${days} days ago.`}</span>
      <button onClick={run} disabled={busy} style={{ ...btnPrimary, background: "#e65100" }}>{busy ? "Saving…" : "Back up now"}</button>
    </div>
  );
}

// ── "Needs attention today" ───────────────────────────────────────────────────
const waPhone = (p) => { const d = String(p || "").replace(/\D/g, ""); if (!d) return ""; if (d.startsWith("92")) return d; if (d.startsWith("0")) return "92" + d.slice(1); return d; };
const waUrl = (phone, text) => "https://wa.me/" + waPhone(phone) + "?text=" + encodeURIComponent(text);
const dayDiff = (from, to) => { const a = String(from).split("-").map(Number), b = String(to).split("-").map(Number); return Math.round((Date.UTC(b[0], b[1] - 1, b[2]) - Date.UTC(a[0], a[1] - 1, a[2])) / 86400000); };
// How much of a loan's due instalments (dated BEFORE today) is still unpaid, and since when.
function loanOverdue(loan, todayStr) {
  if (loan.status === "Completed") return null;
  const ims = [...(loan.installments || [])].filter((i) => i.dueDate).sort((a, b) => a.dueDate.localeCompare(b.dueDate));
  const got = r2(loanPaymentRecords(loan.installments || []).reduce((a, r) => a + toNum(r.amount), 0));
  let cum = 0, since = "", dueTo = 0;
  ims.forEach((i) => { if (i.dueDate < todayStr) { cum = r2(cum + toNum(i.amount)); dueTo = cum; if (!since && cum > got + 0.004) since = i.dueDate; } });
  const over = r2(dueTo - got);
  if (over <= 0.5 || !since) return null;
  return { loan, amount: over, since, days: Math.max(1, dayDiff(since, todayStr)) };
}
function AttentionPanel({ loans, monthlyDonors = [], donations, dailyTasks, events = [], requests = [], stitchOrders = [], showStitch = false, go }) {
  const t = today(), curYM = t.slice(0, 7);
  const [all, setAll] = useState({});
  const toggle = (k) => setAll((a) => ({ ...a, [k]: !a[k] }));

  const overdueLoans = loans.map((l) => loanOverdue(l, t)).filter(Boolean).sort((a, b) => b.days - a.days);
  const overdueTotal = r2(overdueLoans.reduce((a, x) => a + x.amount, 0));
  const unpaidDonors = monthlyDonors.filter((d) => d.active !== false).filter((d) => !donations.some((x) => x.monthlyDonorId === d.id && x.forMonth === curYM && toNum(x.amount) > 0)).sort((a, b) => (a.name || "").localeCompare(b.name || ""));
  const unpaidTotal = r2(unpaidDonors.reduce((a, d) => a + toNum(d.amount), 0));
  const lateTasks = dailyTasks.filter((x) => x.status !== "Done" && x.date && x.date < t).sort((a, b) => a.date.localeCompare(b.date));

  const box = (color) => ({ background: "white", borderRadius: 12, padding: "14px 16px", boxShadow: "0 2px 8px rgba(0,0,0,0.08)", borderLeft: `4px solid ${color}`, minWidth: 0 });
  const head = (icon, title, count, sub, color, onOpen, openLabel) => (
    <div style={{ display: "flex", alignItems: "flex-start", gap: 8, marginBottom: 8 }}>
      <div style={{ flex: 1 }}>
        <div style={{ fontWeight: 700, color, fontSize: 14 }}>{icon} {title} <span style={{ ...badge, background: color + "1a", color, marginLeft: 4 }}>{count}</span></div>
        {sub && <div style={{ fontSize: 11.5, color: "#78909c", marginTop: 2 }}>{sub}</div>}
      </div>
      <button style={btnSm} onClick={onOpen}>{openLabel}</button>
    </div>
  );
  const row = (key, left, right, actions) => (
    <div key={key} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 0", borderTop: "1px solid #eef1f5", fontSize: 12.5 }}>
      <div style={{ flex: 1, minWidth: 0 }}>{left}</div>
      <div style={{ textAlign: "right", fontVariantNumeric: "tabular-nums", whiteSpace: "nowrap" }}>{right}</div>
      <div style={{ whiteSpace: "nowrap" }}>{actions}</div>
    </div>
  );
  const link = { ...btnSm, textDecoration: "none", display: "inline-block", marginRight: 3 };
  const show = (k, list) => (all[k] ? list : list.slice(0, 5));
  const more = (k, list) => list.length > 5 && <button style={{ ...btnSm, marginTop: 6 }} onClick={() => toggle(k)}>{all[k] ? "Show less" : `Show all ${list.length}`}</button>;
  let evDue = []; try { evDue = dueEvents(events, t).filter((x) => !dailyTasks.some((k) => k.eventId === x.ev.id && k.date === x.date && k.status === "Done")); } catch (e) { /* reminders must never break the Dashboard */ }
  // department requests: waiting for a decision, or approved and past their date
  const reqPending = requests.filter((r) => (r.status || "Pending") === "Pending").sort((a, b) => (a.priority === "Urgent" ? 0 : 1) - (b.priority === "Urgent" ? 0 : 1) || String(a.neededBy || "9999").localeCompare(String(b.neededBy || "9999")));
  const reqLate = requests.filter((r) => ["Approved", "In progress"].includes(r.status) && r.neededBy && r.neededBy < t);
  const reqList = [...reqPending, ...reqLate];
  const todayTasks = dailyTasks.filter((k) => k.date === t && k.status !== "Done").sort((a, b) => (a.priority === "Urgent" ? 0 : 1) - (b.priority === "Urgent" ? 0 : 1) || String(a.dept).localeCompare(String(b.dept)));
  const delDue = showStitch ? stitchOrders.filter((o) => o.deliveryDate && !["Delivered", "Cancelled"].includes(o.status) && dayDiff(t, o.deliveryDate) <= 1).sort((a, b) => a.deliveryDate.localeCompare(b.deliveryDate)) : [];
  const nothing = !overdueLoans.length && !unpaidDonors.length && !lateTasks.length && !evDue.length && !delDue.length && !todayTasks.length && !reqList.length;

  return (
    <div style={{ marginBottom: 22 }}>
      <h3 style={{ margin: "0 0 10px", fontSize: 15, color: "#0d47a1" }}>🔔 Needs attention today <span style={{ fontWeight: 400, color: "#78909c", fontSize: 12 }}>· {fmtDate(t)}</span></h3>
      {nothing ? (
        <div style={{ ...box("#2e7d32"), color: "#2e7d32", fontWeight: 600 }}>✅ All clear — no overdue instalments, no unpaid monthly donors, no late tasks and no events due.</div>
      ) : (
        <div className="roh-stack" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(310px,1fr))", gap: 16 }}>
          <div style={box("#c62828")}>
            {head("🏦", "Overdue loan instalments", overdueLoans.length, overdueLoans.length ? `${fmt(overdueTotal)} to collect` : "", "#c62828", () => go && go("loans"), "Open Loans")}
            {!overdueLoans.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ Nobody is behind.</div>}
            {show("l", overdueLoans).map((x) => row(x.loan.id,
              <><b>{x.loan.borrowerName}</b><div style={{ fontSize: 11, color: "#78909c" }}>{x.loan.serialNo ? `No. ${x.loan.serialNo} · ` : ""}overdue {x.days} day{x.days !== 1 ? "s" : ""} (since {fmtDate(x.since)})</div></>,
              <b style={{ color: "#c62828" }}>{fmt(x.amount)}</b>,
              <>{x.loan.phone && <a style={link} href={"tel:" + x.loan.phone} title="Call">📞</a>}
                {x.loan.phone && <a style={{ ...link, background: "#e8f5e9", color: "#2e7d32" }} target="_blank" rel="noreferrer" title="Send WhatsApp reminder"
                  href={waUrl(x.loan.phone, `Assalam o Alaikum ${x.loan.borrowerName}, this is a gentle reminder from Ray of Hope: ${fmt(x.amount)} of your loan instalment is pending (due since ${fmtDate(x.since)}). Kindly pay at your earliest convenience. Jazak Allah.`)}>💬</a>}</>))}
            {more("l", overdueLoans)}
          </div>
          <div style={box("#c2185b")}>
            {head("💝", "Monthly donors yet to give", unpaidDonors.length, unpaidDonors.length ? `For ${fmtMonth(curYM)} · usual total ${fmt(unpaidTotal)}` : `For ${fmtMonth(curYM)}`, "#c2185b", () => go && go("donations"), "Open Donations")}
            {!unpaidDonors.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ Everyone has given this month.</div>}
            {show("d", unpaidDonors).map((d) => row(d.id,
              <><b>{d.name}</b>{d.phone && <div style={{ fontSize: 11, color: "#78909c" }}>{d.phone}</div>}</>,
              <span>{fmt(toNum(d.amount))}</span>,
              <>{d.phone && <a style={link} href={"tel:" + d.phone} title="Call">📞</a>}
                {d.phone && <a style={{ ...link, background: "#e8f5e9", color: "#2e7d32" }} target="_blank" rel="noreferrer" title="Send WhatsApp reminder"
                  href={waUrl(d.phone, `Assalam o Alaikum ${d.name}, a gentle reminder from Ray of Hope: your monthly donation for ${fmtMonth(curYM)} (Rs. ${toNum(d.amount).toLocaleString("en-PK")}) is awaited. Jazak Allah khair for your continued support.`)}>💬</a>}</>))}
            {more("d", unpaidDonors)}
          </div>
          <div style={box("#e65100")}>
            {head("📝", "Late daily tasks", lateTasks.length, lateTasks.length ? "Not finished and dated before today" : "", "#e65100", () => go && go("dailytasks"), "Open Tasks")}
            {!lateTasks.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ No late tasks.</div>}
            {show("t", lateTasks).map((x) => row(x.id,
              <><b>{x.title}</b><div style={{ fontSize: 11, color: "#78909c" }}>{[x.dept, x.inCharge].filter(Boolean).join(" · ") || "Unassigned"}</div></>,
              <span style={{ color: "#e65100" }}>{dayDiff(x.date, t)} day{dayDiff(x.date, t) !== 1 ? "s" : ""} late</span>, null))}
            {more("t", lateTasks)}
          </div>
          <ErrorBoundary quiet><div style={box("#e65100")}>
            {head("🙏", "Department requests", reqList.length, reqList.length ? `${reqPending.length} waiting for your decision${reqLate.length ? `, ${reqLate.length} approved but late` : ""}` : "", "#e65100", () => go && go("requests"), "Open Requests")}
            {!reqList.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ No requests waiting.</div>}
            {show("r", reqList).map((r) => row(r.id,
              <><b>{r.priority === "Urgent" ? "🔴 " : ""}{r.title}</b><div style={{ fontSize: 11, color: "#78909c" }}>No. {r.reqNo} · {r.dept}{r.category ? " · " + r.category : ""}{r.requestedBy ? " · by " + r.requestedBy : ""}</div></>,
              <span style={{ color: r.neededBy && r.neededBy < t ? "#c62828" : "#e65100", fontWeight: 600 }}>{(r.status || "Pending") === "Pending" ? "Needs decision" : "Late"}{r.neededBy ? " · " + fmtDate(r.neededBy) : ""}</span>, null))}
            {more("r", reqList)}
          </div></ErrorBoundary>
          <ErrorBoundary quiet><div style={box("#00695c")}>
            {head("📝", "Today's work plan", todayTasks.length, todayTasks.length ? "Daily Tasks for today that are not done yet. School events are added here automatically." : "", "#00695c", () => go && go("dailytasks"), "Open Daily Tasks")}
            {!todayTasks.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ Nothing planned for today, or all done.</div>}
            {show("w", todayTasks).map((k) => row(k.id,
              <><b>{k.priority === "Urgent" ? "🔴 " : ""}{k.title}</b><div style={{ fontSize: 11, color: "#78909c" }}>{k.dept}{k.inCharge ? " · " + k.inCharge : ""}{k.source === "calendar" ? " · from calendar" : ""}</div></>,
              <span style={{ color: k.status === "In Progress" ? "#1565C0" : "#78909c", fontWeight: 600 }}>{k.status || "Pending"}</span>, null))}
            {more("w", todayTasks)}
          </div></ErrorBoundary>
          <ErrorBoundary quiet><div style={box("#6a1b9a")}>
            {head("📆", "Events & reminders", evDue.length, evDue.length ? "Today, coming up, or past and not done" : "", "#6a1b9a", () => go && go("calendar"), "Open Calendar")}
            {!evDue.length && <div style={{ fontSize: 12.5, color: "#2e7d32" }}>✅ Nothing to remind you of.</div>}
            {show("e", evDue).map((x) => row(x.ev.id + x.date,
              <><b>{(EV_TYPES[x.ev.type] || EV_TYPES.Other).icon} {x.ev.title}</b><div style={{ fontSize: 11, color: "#78909c" }}>{x.ev.dept ? x.ev.dept + " · " : ""}{fmtDate(x.date)}{x.ev.time ? " · " + x.ev.time : ""}</div></>,
              <span style={{ color: x.days < 0 ? "#c62828" : x.days === 0 ? "#e65100" : "#6a1b9a", fontWeight: 600 }}>{x.days < 0 ? `${-x.days} day${x.days !== -1 ? "s" : ""} ago` : x.days === 0 ? "Today" : x.days === 1 ? "Tomorrow" : `in ${x.days} days`}</span>, null))}
            {more("e", evDue)}
          </div></ErrorBoundary>
          {showStitch && delDue.length > 0 && (
            <ErrorBoundary quiet><div style={box("#ad1457")}>
              {head("🧵", "Stitching deliveries due", delDue.length, "Due tomorrow, today or overdue", "#ad1457", () => go && go("stitching"), "Open Stitching")}
              {show("s", delDue).map((o) => row(o.id,
                <><b>{o.customer}</b><div style={{ fontSize: 11, color: "#78909c" }}>Order {o.orderNo} · {o.status}</div></>,
                <span style={{ color: dayDiff(t, o.deliveryDate) < 0 ? "#c62828" : "#ad1457", fontWeight: 600 }}>{dayDiff(t, o.deliveryDate) < 0 ? `${-dayDiff(t, o.deliveryDate)} day(s) late` : dayDiff(t, o.deliveryDate) === 0 ? "Today" : "Tomorrow"}</span>, null))}
              {more("s", delDue)}
            </div></ErrorBoundary>
          )}
        </div>
      )}
    </div>
  );
}

// CNIC typed as 3520212345671 / 35202-1234567-1 / with spaces → always stored as 35202-1234567-1
const formatCnic = (v) => { const d = String(v || "").replace(/\D/g, "").slice(0, 13); return d.length > 12 ? `${d.slice(0, 5)}-${d.slice(5, 12)}-${d.slice(12)}` : d.length > 5 ? `${d.slice(0, 5)}-${d.slice(5)}` : d; };

// ── Search everything + a person's full history ──────────────────────────────
const digitsOf = (x) => String(x || "").replace(/\D/g, "");
const phoneKey = (x) => { const d = digitsOf(x); return d.length >= 10 ? d.slice(-10) : ""; };
const cnicKey = (x) => { const d = digitsOf(x); return d.length === 13 ? d : ""; };
const nameKey = (x) => String(x || "").toLowerCase().replace(/[^a-z0-9؀-ۿ ]/g, " ").replace(/\s+/g, " ").trim();
// serial codes: "26/1", "26-1" and "26 / 1" are the same code
const codeKey = (x) => String(x || "").trim().toLowerCase().replace(/\s+/g, "").replace(/[-_\\]/g, "/");
const serialHit = (serial, qCode) => { const c = codeKey(serial); return !!c && !!qCode && (c === qCode || (qCode.endsWith("/") && c.startsWith(qCode))); };

function searchAll(q, d) {
  const text = String(q || "").trim().toLowerCase(), qCode = codeKey(q), qDig = digitsOf(q);
  const out = { cases: [], loans: [], donations: [], donors: [], plan: [], expenses: [], receivings: [] };
  if (!text) return out;
  const inText = (...f) => f.some((v) => String(v || "").toLowerCase().includes(text));
  const qPk = phoneKey(q), qCk = cnicKey(q);
  const inDig = (...f) => (qPk || qCk || qDig.length >= 4) && f.some((v) => digitsOf(v).includes(qDig) || (qPk && phoneKey(v) === qPk) || (qCk && cnicKey(v) === qCk));
  out.cases = d.cases.filter((c) => serialHit(c.caseNo, qCode) || inText(c.name, c.titleOfCase, c.address, c.focalPersonName, c.tehsil, c.district) || inDig(c.mobile, c.focalPersonMobile, c.cnic));
  out.loans = d.loans.filter((l) => serialHit(l.serialNo, qCode) || inText(l.borrowerName, l.address, l.purpose) || inDig(l.cnic, l.phone));
  out.donations = d.donations.filter((x) => serialHit(x.serialNo, qCode) || inText(x.donorName, x.purpose, x.notes) || inDig(x.donorPhone));
  out.donors = d.monthlyDonors.filter((m) => inText(m.name) || inDig(m.phone));
  out.plan = d.workPlanEntries.filter((w) => serialHit(w.srNo, qCode) || inText(w.name, w.title, w.address) || inDig(w.mobile));
  // money tied to a case code (only when the search looks like a serial code, or the text matches the description)
  out.expenses = d.expenses.filter((e) => serialHit(e.serialNo, qCode) || (text.length >= 3 && inText(e.description, e.paidTo)));
  out.receivings = d.receivings.filter((r) => serialHit(r.serialNo, qCode) || (text.length >= 3 && inText(r.source, r.description)));
  const by = (a, b) => String(b.date || "").localeCompare(String(a.date || ""));
  out.cases.sort(by); out.donations.sort(by); out.expenses.sort(by); out.receivings.sort(by);
  out.loans.sort(bySerialThenDate);
  return out;
}

// Everything known about one person: matched on phone / CNIC (certain) and on name alone (only "possible").
function buildHistory(seed, d) {
  const pk = new Set(seed.phones.map(phoneKey).filter(Boolean)), ck = new Set(seed.cnics.map(cnicKey).filter(Boolean)), nk = nameKey(seed.name);
  const sure = (ids, id, phones, cnics) => (ids.has(id) || phones.some((p) => pk.has(phoneKey(p))) || cnics.some((c) => ck.has(cnicKey(c))));
  const ids = new Set(seed.ids || []);
  const cases = [], loans = [], donations = [], maybe = { cases: [], loans: [], donations: [] };
  d.cases.forEach((c) => { if (sure(ids, "case:" + c.id, [c.mobile], [c.cnic])) cases.push(c); else if (nk && nameKey(c.name) === nk) maybe.cases.push(c); });
  d.loans.forEach((l) => { if (sure(ids, "loan:" + l.id, [l.phone], [l.cnic])) loans.push(l); else if (nk && nameKey(l.borrowerName) === nk) maybe.loans.push(l); });
  d.donations.forEach((x) => { if (sure(ids, "don:" + x.id, [x.donorPhone], [])) donations.push(x); else if (nk && nameKey(x.donorName) === nk) maybe.donations.push(x); });
  const codes = new Set(cases.map((c) => codeKey(c.caseNo)).filter(Boolean));
  const spent = d.expenses.filter((e) => codes.has(codeKey(e.serialNo)));
  const rows = [];
  cases.forEach((c) => rows.push({ date: c.date, type: "Case", no: c.caseNo || "—", detail: [c.titleOfCase, c.status].filter(Boolean).join(" · "), amount: toNum(c.totalAmount), kind: "case" }));
  let given = 0, recovered = 0;
  loans.forEach((l) => {
    advancesOf(l).forEach((a) => { given = r2(given + toNum(a.amount)); rows.push({ date: a.date || l.date, type: "Loan given", no: l.serialNo || "—", detail: a.purpose || l.purpose || "", amount: toNum(a.amount), kind: "loan" }); });
    loanPaymentRecords(l.installments || []).forEach((r) => { recovered = r2(recovered + toNum(r.amount)); rows.push({ date: r.date || ((r.parts && r.parts[0]) || {}).dueDate, type: "Instalment received", no: l.serialNo || "—", detail: r.receivedBy ? "Received by " + r.receivedBy : "", amount: toNum(r.amount), kind: "pay" }); });
  });
  donations.forEach((x) => rows.push({ date: x.date, type: "Donation", no: x.serialNo || "—", detail: [x.purpose, x.method].filter(Boolean).join(" · "), amount: toNum(x.amount), kind: "don" }));
  spent.forEach((e) => rows.push({ date: e.date, type: "Spent on case", no: e.serialNo || "—", detail: e.description || e.paidTo || "", amount: toNum(e.amount), kind: "exp" }));
  rows.sort((a, b) => String(a.date || "").localeCompare(String(b.date || "")));
  return { cases, loans, donations, maybe, spent, rows, given, recovered, donated: r2(donations.reduce((a, x) => a + toNum(x.amount), 0)), spentTotal: r2(spent.reduce((a, e) => a + toNum(e.amount), 0)) };
}

function SearchPage({ cases, loans, donations, monthlyDonors = [], workPlanEntries = [], expenses, receivings, seed, go }) {
  const showPreview = usePrint();
  const [q, setQ] = useState((seed && seed.q) || "");
  const [person, setPerson] = useState(null); // { name, phones[], cnics[], ids[] }
  const [more, setMore] = useState({});
  useEffect(() => { if (seed && seed.n) { setQ(seed.q || ""); setPerson(null); } }, [seed && seed.n]);
  const data = { cases, loans, donations, monthlyDonors, workPlanEntries, expenses, receivings };
  const res = searchAll(q, data);
  const total = Object.values(res).reduce((a, x) => a + x.length, 0);
  const lim = (k, list) => (more[k] ? list : list.slice(0, 8));
  const card = { background: "white", borderRadius: 12, padding: "14px 16px", boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
  const chip = (t, c = "#1565C0") => <span style={{ ...badge, background: c + "18", color: c, marginRight: 4 }}>{t}</span>;
  const openPerson = (name, phones, cnics, id) => setPerson({ name, phones: phones.filter(Boolean), cnics: cnics.filter(Boolean), ids: [id] });
  const group = (key, title, icon, list, render) => list.length > 0 && (
    <div style={card} key={key}>
      <div style={{ fontWeight: 700, color: "#0d47a1", fontSize: 14, marginBottom: 6 }}>{icon} {title} <span style={{ ...badge, background: "#e3f2fd", color: "#1565C0" }}>{list.length}</span></div>
      {lim(key, list).map(render)}
      {list.length > 8 && <button style={{ ...btnSm, marginTop: 8 }} onClick={() => setMore((m) => ({ ...m, [key]: !m[key] }))}>{more[key] ? "Show less" : `Show all ${list.length}`}</button>}
    </div>
  );
  const line = (key, left, right, actions) => (
    <div key={key} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderTop: "1px solid #eef1f5", fontSize: 13 }}>
      <div style={{ flex: 1, minWidth: 0 }}>{left}</div>
      {right != null && <div style={{ textAlign: "right", fontVariantNumeric: "tabular-nums", whiteSpace: "nowrap" }}>{right}</div>}
      <div style={{ whiteSpace: "nowrap" }}>{actions}</div>
    </div>
  );
  const sub = { fontSize: 11.5, color: "#78909c" };

  if (person) return <PersonHistory person={person} data={data} onBack={() => setPerson(null)} showPreview={showPreview} go={go} />;

  return (
    <div>
      <PageHeader title="Search" sub="Find anyone or any record: name, phone, CNIC, or a serial number such as 26/1 (case) or a loan / donation number" />
      <div style={{ ...card, display: "flex", gap: 8 }}>
        <input autoFocus style={{ ...inp, marginBottom: 0, fontSize: 15, padding: "12px 14px" }} placeholder="Type a name, phone, CNIC or serial no. …" value={q} onChange={(e) => setQ(e.target.value)} />
        {q && <button style={btnSec} onClick={() => setQ("")}>Clear</button>}
      </div>
      {!q.trim() && <div style={card}><Empty icon="🔍" text="Start typing to search everything at once" hint="Cases, Loans, Donations, Monthly Donors, Work Plan, and the Expenses / Receivings of a case code." /></div>}
      {q.trim() && total === 0 && <div style={card}><Empty icon="🤷" text={`Nothing found for “${q.trim()}”`} hint="Try fewer letters, the phone number, or the serial number." /></div>}

      {group("cases", "Cases", "📋", res.cases, (c) => line(c.id,
        <><b>{c.name || c.titleOfCase || "—"}</b> {chip("Case " + (c.caseNo || "—"), "#e65100")}{chip(c.status || "Active", c.status === "Closed" ? "#777" : "#2e7d32")}<div style={sub}>{[c.titleOfCase, c.mobile, c.cnic, [c.tehsil, c.district].filter(Boolean).join(", "), c.address].filter(Boolean).join(" · ")}</div></>,
        c.totalAmount ? fmt(toNum(c.totalAmount)) : null,
        <><button style={btnSm} onClick={() => openPerson(c.name, [c.mobile], [c.cnic], "case:" + c.id)}>📖 History</button><button style={btnSm} onClick={() => go("cases")}>Open Cases</button></>))}
      {group("loans", "Loans", "🏦", res.loans, (l) => { const rec = r2(loanPaymentRecords(l.installments || []).reduce((a, r) => a + toNum(r.amount), 0)), giv = r2(advancesOf(l).reduce((a, x) => a + toNum(x.amount), 0)); return line(l.id,
        <><b>{l.borrowerName}</b> {chip("Loan no. " + (l.serialNo || "—"), "#6a1b9a")}{chip(l.status || "Active", l.status === "Completed" ? "#2e7d32" : l.status === "Defaulted" ? "#c62828" : "#1565C0")}<div style={sub}>{[l.phone, l.cnic, l.address].filter(Boolean).join(" · ")}</div></>,
        <><div>{fmt(giv)}</div><div style={{ ...sub, color: giv - rec > 0.5 ? "#c62828" : "#2e7d32" }}>owes {fmt(Math.max(0, r2(giv - rec)))}</div></>,
        <><button style={btnSm} onClick={() => openPerson(l.borrowerName, [l.phone], [l.cnic], "loan:" + l.id)}>📖 History</button><button style={btnSm} onClick={() => go("loans")}>Open Loans</button></>); })}
      {group("donations", "Donations", "💝", res.donations, (x) => line(x.id,
        <><b>{x.anonymous ? "Anonymous" : x.donorName || "—"}</b> {chip("Donation no. " + (x.serialNo || "—"), "#c2185b")}<div style={sub}>{[fmtDate(x.date), x.purpose || x.category, x.donorPhone].filter(Boolean).join(" · ")}</div></>,
        fmt(toNum(x.amount)),
        <><button style={btnSm} onClick={() => openPerson(x.donorName, [x.donorPhone], [], "don:" + x.id)}>📖 History</button><button style={btnSm} onClick={() => go("donations")}>Open Donations</button></>))}
      {group("donors", "Monthly donors", "🔁", res.donors, (m) => line(m.id, <><b>{m.name}</b> {m.active === false && chip("Stopped", "#777")}<div style={sub}>{m.phone || ""}</div></>, fmt(toNum(m.amount)),
        <button style={btnSm} onClick={() => openPerson(m.name, [m.phone], [], "md:" + m.id)}>📖 History</button>))}
      {group("plan", "Work Plan", "📅", res.plan, (w) => line(w.id, <><b>{w.name || w.title || "—"}</b> {chip("Case " + (w.srNo || "—"), "#e65100")}<div style={sub}>{[w.title, w.mobile, w.year].filter(Boolean).join(" · ")}</div></>, null, <button style={btnSm} onClick={() => go("workplan")}>Open Work Plan</button>))}
      {group("expenses", "Expenses", "📤", res.expenses, (e) => line(e.id, <><b>{e.description || "—"}</b> {e.serialNo && chip("Case " + e.serialNo, "#e65100")}<div style={sub}>{[fmtDate(e.date), e.category, e.paidTo].filter(Boolean).join(" · ")}</div></>, fmt(toNum(e.amount)), <button style={btnSm} onClick={() => go("expenses")}>Open Expenses</button>))}
      {group("receivings", "Receivings", "📥", res.receivings, (r) => line(r.id, <><b>{r.source || "—"}</b> {r.serialNo && chip("Case " + r.serialNo, "#e65100")}<div style={sub}>{[fmtDate(r.date), r.category, r.description].filter(Boolean).join(" · ")}</div></>, fmt(toNum(r.amount)), <button style={btnSm} onClick={() => go("receivings")}>Open Receivings</button>))}
    </div>
  );
}

function PersonHistory({ person, data, onBack, showPreview, go }) {
  const h = buildHistory(person, data);
  const esc = (v) => String(v == null ? "" : v).replace(/&/g, "&amp;").replace(/</g, "&lt;");
  const head = ["Date", "What", "No.", "Details", "Amount (Rs.)"];
  const sign = (r) => (r.kind === "pay" || r.kind === "don" ? 1 : r.kind === "loan" || r.kind === "exp" ? -1 : 0);
  const n2 = (v) => toNum(v).toLocaleString("en-PK", { minimumFractionDigits: 2 });
  const body = h.rows.map((r) => [fmtDate(r.date) || "—", r.type, r.no, r.detail, r.amount ? n2(r.amount) : "—"]);
  const card = { background: "white", borderRadius: 12, padding: "14px 16px", boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
  const stat = (label, val, color, sub) => (
    <div style={{ ...card, marginBottom: 0, borderTop: `4px solid ${color}` }}>
      <div style={{ fontSize: 20, fontWeight: 700, color, fontVariantNumeric: "tabular-nums" }}>{val}</div>
      <div style={{ fontSize: 12, color: "#546e7a", marginTop: 3 }}>{label}</div>{sub && <div style={{ fontSize: 10.5, color: "#667480" }}>{sub}</div>}
    </div>
  );
  const owes = Math.max(0, r2(h.given - h.recovered));
  const maybeN = h.maybe.cases.length + h.maybe.loans.length + h.maybe.donations.length;
  const printIt = () => showPreview(tableHTML(`History — ${person.name || "Person"}`, head, body.map((r) => r.map(esc))));
  const csv = () => downloadCSV([head, ...body], `history_${String(person.name || "person").replace(/\s+/g, "_")}.csv`);
  return (
    <div>
      <button style={{ ...btnSec, marginBottom: 12 }} onClick={onBack}>← Back to search</button>
      <PageHeader title={person.name || "Person"} sub={[...new Set(person.phones)].join(" · ") + (person.cnics.length ? " · CNIC " + person.cnics[0] : "")} />
      <div className="roh-stats" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(200px,1fr))", gap: 14, marginBottom: 18 }}>
        {stat("Cases", h.cases.length, "#e65100", h.cases.map((c) => c.caseNo).filter(Boolean).join(", "))}
        {stat("Loans given", fmt(h.given), "#6a1b9a", h.loans.map((l) => "No. " + l.serialNo).join(", "))}
        {stat("Loan recovered", fmt(h.recovered), "#00695c")}
        {stat("Still owes", fmt(owes), owes > 0.5 ? "#c62828" : "#2e7d32")}
        {stat("Donated", fmt(h.donated), "#c2185b", `${h.donations.length} donation${h.donations.length !== 1 ? "s" : ""}`)}
        {stat("Spent on their case(s)", fmt(h.spentTotal), "#37474f", "Expenses with the same case no.")}
      </div>
      <LedgerTable title="Full history (oldest first)" note="Matched by phone number and CNIC. Cases are linked to Expenses by the case serial number."
        head={head} body={body} numFrom={4} empty="No records found for this person." onPrint={printIt} onCsv={csv} />
      {maybeN > 0 && (
        <div style={{ background: "#fff8e1", border: "1px solid #ffe082", borderRadius: 12, padding: "12px 16px", fontSize: 13 }}>
          <b>Same name, different phone / CNIC</b> — these may be a different person, so they are not counted above:
          <ul style={{ margin: "6px 0 0", paddingLeft: 18, lineHeight: 1.7 }}>
            {h.maybe.cases.map((c) => <li key={c.id}>Case {c.caseNo || "—"} · {c.name} · {c.mobile || "no phone"}</li>)}
            {h.maybe.loans.map((l) => <li key={l.id}>Loan no. {l.serialNo || "—"} · {l.borrowerName} · {l.phone || "no phone"}</li>)}
            {h.maybe.donations.map((x) => <li key={x.id}>Donation no. {x.serialNo || "—"} · {x.donorName} · {fmt(toNum(x.amount))}</li>)}
          </ul>
        </div>
      )}
    </div>
  );
}

function Dashboard({ dayCounts = [], eduData = {}, events = [], requests = [], stitchOrders = [], receivings, expenses, cases, loans, donations = [], serials, workPlanEntries = [], dailyTasks = [], monthlyDonors = [], campaigns = [], pledges = [], users = [], auditLog = [], user, go }) {
  const showPreview = usePrint();
  const curYear = Number(today().slice(0, 4));
  // null = follow the current year automatically (it rolls over by itself on 1 January).
  const [pick, setPick] = useState(null);
  const year = pick === null ? curYear : pick; // a number, or "all"
  const yearOf = (d) => (/^\d{4}/.test(String(d || "")) ? Number(String(d).slice(0, 4)) : null);
  const inYear = (d) => (year === "all" ? yearOf(d) !== null : yearOf(d) === year);
  const beforeYear = (d) => (year === "all" ? false : yearOf(d) !== null && yearOf(d) < year);
  const label = year === "all" ? "All time" : String(year);

  // ── Loan events: every amount given (by its date) and every instalment received (by the date typed) ──
  const given = [], paid = [];
  loans.forEach((l) => {
    advancesOf(l).forEach((a) => given.push({ date: a.date || l.date || "", amount: toNum(a.amount), loan: l }));
    loanPaymentRecords(l.installments || []).forEach((r) => paid.push({ date: r.date || ((r.parts && r.parts[0]) || {}).dueDate || "", amount: toNum(r.amount), loan: l }));
  });

  // years that have any data (plus the current one) → the year picker
  const years = Array.from(new Set([curYear, ...[...receivings, ...expenses, ...donations, ...cases, ...dailyTasks, ...given, ...paid].map((x) => yearOf(x.date)).filter((y) => y !== null)])).sort((a, b) => b - a);

  const sum = (arr) => r2(arr.reduce((a, b) => a + toNum(b.amount), 0));
  const recY = receivings.filter((x) => inYear(x.date)), expY = expenses.filter((x) => inYear(x.date)), donY = donations.filter((x) => inYear(x.date));
  const totalRec = sum(recY), totalExp = sum(expY), totalDon = sum(donY);
  const opening = r2(sum(receivings.filter((x) => beforeYear(x.date))) - sum(expenses.filter((x) => beforeYear(x.date))));
  const closing = r2(opening + totalRec - totalExp);
  const givenY = sum(given.filter((x) => inYear(x.date))), paidY = sum(paid.filter((x) => inYear(x.date)));
  const loanOpening = r2(sum(given.filter((x) => beforeYear(x.date))) - sum(paid.filter((x) => beforeYear(x.date))));
  const loanClosing = r2(loanOpening + givenY - paidY);
  const casesY = cases.filter((c) => inYear(c.date));
  const tasksY = dailyTasks.filter((t) => inYear(t.date));
  const undated = [...receivings, ...expenses, ...donations].filter((x) => yearOf(x.date) === null).length;
  const recordsY = recY.length + expY.length + donY.length + casesY.length + loans.filter((l) => inYear(l.date)).length + workPlanEntries.filter((e) => year === "all" || String(e.year) === String(year)).length + tasksY.length;

  const cards = [
    { label: `Receivings — ${label}`, val: fmt(totalRec), color: "#2e7d32", icon: "📥", sub: `${recY.length} entr${recY.length === 1 ? "y" : "ies"}` },
    { label: `Expenses — ${label}`, val: fmt(totalExp), color: "#c62828", icon: "📤", sub: `${expY.length} entr${expY.length === 1 ? "y" : "ies"}` },
    { label: year === "all" ? "Balance" : `Closing balance ${label}`, val: fmt(closing), color: closing >= 0 ? "#1565C0" : "#b71c1c", icon: "💰", sub: year === "all" ? "Receivings − Expenses" : `Brought forward ${fmt(opening)}` },
    { label: `Donations — ${label}`, val: fmt(totalDon), color: "#c2185b", icon: "💝", sub: `${donY.length} donation${donY.length === 1 ? "" : "s"}` },
    { label: `Loans given — ${label}`, val: fmt(givenY), color: "#6a1b9a", icon: "🏦", sub: `${given.filter((x) => inYear(x.date)).length} loans` },
    { label: `Loan recovered — ${label}`, val: fmt(paidY), color: "#00695c", icon: "✅", sub: `${paid.filter((x) => inYear(x.date)).length} payments` },
    { label: year === "all" ? "Loan outstanding" : `Loan outstanding at end of ${label}`, val: fmt(Math.max(0, loanClosing)), color: "#c62828", icon: "⏳", sub: year === "all" ? "" : `Brought forward ${fmt(Math.max(0, loanOpening))}` },
    { label: `Cases registered — ${label}`, val: casesY.length, color: "#e65100", icon: "📋", sub: `Active now (all years): ${cases.filter((c) => c.status !== "Closed" && c.status !== "Rejected").length}` },
    { label: `Daily tasks done — ${label}`, val: `${tasksY.filter((t) => t.status === "Done").length} / ${tasksY.length}`, color: "#37474f", icon: "📝", sub: `Serial numbers in total: ${serials.length}` },
    { label: `Records — ${label}`, val: recordsY, color: "#1565C0", icon: "📁", sub: "all modules" },
  ];

  // ── Ledger rows: one per month (one per year for "All time") ──
  const keyOf = (d) => (year === "all" ? String(d || "").slice(0, 4) : String(d || "").slice(0, 7));
  const periods = [];
  if (year === "all") { years.slice().reverse().forEach((y) => periods.push(String(y))); }
  else { const last = year === curYear ? Number(today().slice(5, 7)) : 12; for (let m = 1; m <= last; m++) periods.push(`${year}-${String(m).padStart(2, "0")}`); }
  const by = (arr) => { const o = {}; arr.forEach((x) => { const k = keyOf(x.date); o[k] = r2((o[k] || 0) + toNum(x.amount)); }); return o; };
  const R = by(recY), E = by(expY), D = by(donY), G = by(given.filter((x) => inYear(x.date))), P = by(paid.filter((x) => inYear(x.date)));
  let run = opening;
  const monthRows = periods.map((k) => {
    const rec = R[k] || 0, exp = E[k] || 0, net = r2(rec - exp); run = r2(run + net);
    return { k, rec, exp, net, run, don: D[k] || 0, given: G[k] || 0, paid: P[k] || 0 };
  });
  const periodName = (k) => (year === "all" ? k : fmtMonth(k));
  const n2 = (v) => (Math.abs(toNum(v)) < 0.005 ? "—" : toNum(v).toLocaleString("en-PK", { minimumFractionDigits: 2 }));
  const ledgerHead = [year === "all" ? "Year" : "Month", "Receivings", "Expenses", "Net (Rec − Exp)", "Running balance", "Donations", "Loans given", "Loan recovered"];
  const ledgerBody = monthRows.map((r) => [periodName(r.k), n2(r.rec), n2(r.exp), n2(r.net), n2(r.run), n2(r.don), n2(r.given), n2(r.paid)]);
  if (year !== "all") ledgerBody.unshift(["Opening balance (brought forward)", "", "", "", n2(opening), "", "", ""]);
  const ledgerTotal = ["TOTAL — " + label, n2(totalRec), n2(totalExp), n2(r2(totalRec - totalExp)), n2(closing), n2(totalDon), n2(givenY), n2(paidY)];

  // ── Loan ledger: opening → given → recovered → closing, per borrower ──
  const loanRows = [...loans].sort(bySerialThenDate).map((l) => {
    const g = given.filter((x) => x.loan === l), p = paid.filter((x) => x.loan === l);
    const op = r2(sum(g.filter((x) => beforeYear(x.date))) - sum(p.filter((x) => beforeYear(x.date))));
    const gy = sum(g.filter((x) => inYear(x.date))), py = sum(p.filter((x) => inYear(x.date)));
    return { l, op, gy, py, cl: r2(op + gy - py) };
  }).filter((r) => Math.abs(r.op) > 0.004 || r.gy > 0 || r.py > 0 || r.cl > 0.004);
  const loanHead = ["Loan no.", "Borrower", "Opening balance", "Loan given", "Recovered", "Closing balance", "Status"];
  const loanBody = loanRows.map((r) => [r.l.serialNo || "—", r.l.borrowerName || "", n2(r.op), n2(r.gy), n2(r.py), n2(r.cl), r.l.status || ""]);
  const loanTotal = ["", "TOTAL — " + label, n2(r2(loanRows.reduce((a, r) => a + r.op, 0))), n2(r2(loanRows.reduce((a, r) => a + r.gy, 0))), n2(r2(loanRows.reduce((a, r) => a + r.py, 0))), n2(r2(loanRows.reduce((a, r) => a + r.cl, 0))), ""];

  // ── By category ──
  const group = (arr, keyFn) => {
    const o = {}; arr.forEach((x) => { const k = (keyFn(x) || "Other").toString().trim() || "Other"; (o[k] = o[k] || { n: 0, amt: 0 }); o[k].n += 1; o[k].amt = r2(o[k].amt + toNum(x.amount)); });
    return Object.entries(o).sort((a, b) => b[1].amt - a[1].amt);
  };
  const catRows = (arr, keyFn) => { const g = group(arr, keyFn), tot = g.reduce((a, [, v]) => a + v.amt, 0) || 1; return g.map(([k, v]) => [k, String(v.n), n2(v.amt), `${((v.amt / tot) * 100).toFixed(1)}%`]); };
  const catHead = ["Category", "Entries", "Amount (Rs.)", "Share"];

  const byDate = (arr) => [...arr].sort((a, b) => (a.date || "").localeCompare(b.date || "") || (a.createdAt || "").localeCompare(b.createdAt || ""));

  const title = `Ray of Hope — Ledger ${label}`;
  const printTable = (t, head, body, total) => showPreview(tableHTML(`${t} — ${label}`, head, body.map((r) => r.map((c) => String(c).replace(/&/g, "&amp;").replace(/</g, "&lt;"))), total ? total.map((c) => String(c).replace(/&/g, "&amp;").replace(/</g, "&lt;")) : undefined));
  const csvTable = (name, head, body, total) => downloadCSV([head, ...body, ...(total ? [total] : [])], `${name}_${label.replace(/\s/g, "")}.csv`);

  return (
    <div className="roh-dash">
      <PageHeader title="Dashboard" sub={`Ray of Hope NGO — figures for ${label}`} />
      <BackupDueBar user={user} live={{ serials, receivings, expenses, cases, loans, donations, workplan: workPlanEntries, dailytasks: dailyTasks, events, requests, daycounts: dayCounts, ...eduData, campaigns, pledges, monthlydonors: monthlyDonors, users, audit_log: auditLog }} />
      <form onSubmit={(e) => { e.preventDefault(); const v = e.target.elements.q.value.trim(); if (v && go) go("search", v); }} style={{ display: "flex", gap: 8, marginBottom: 16 }}>
        <input name="q" style={{ ...inp, marginBottom: 0, background: "white", fontSize: 14, padding: "11px 14px" }} placeholder="🔍  Search a name, phone, CNIC or serial no. (e.g. 26/1)" />
        <button type="submit" style={btnPrimary}>Search</button>
      </form>
      <AttentionPanel loans={loans} monthlyDonors={monthlyDonors} donations={donations} dailyTasks={dailyTasks} events={events} requests={requests} stitchOrders={stitchOrders} showStitch={isAdminRole(user) || (user && user.department === "Stitching Centre")} go={go} />

      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", background: "white", borderRadius: 12, padding: "10px 14px", marginBottom: 18, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
        <span style={{ fontSize: 13, color: "#555", fontWeight: "bold" }}>📅 Year</span>
        <button onClick={() => { const i = years.indexOf(year); if (year !== "all" && i >= 0 && i < years.length - 1) setPick(years[i + 1]); }} disabled={year === "all" || years.indexOf(year) >= years.length - 1} style={{ ...btnSec, margin: 0, padding: "5px 12px" }} title="Previous year">‹</button>
        <select value={year === "all" ? "all" : String(year)} onChange={(e) => { const v = e.target.value; setPick(v === "all" ? "all" : Number(v) === curYear ? null : Number(v)); }} style={{ ...inp, margin: 0, width: 160, fontWeight: "bold" }}>
          {years.map((y) => <option key={y} value={y}>{y}{y === curYear ? " (current)" : ""}</option>)}
          <option value="all">All time</option>
        </select>
        <button onClick={() => { if (year !== "all" && year < curYear) { const i = years.indexOf(year); setPick(years[i - 1] === curYear ? null : years[i - 1]); } }} disabled={year === "all" || year >= curYear} style={{ ...btnSec, margin: 0, padding: "5px 12px" }} title="Next year">›</button>
        {pick !== null && <button onClick={() => setPick(null)} style={{ ...btnSec, margin: 0 }}>Back to {curYear}</button>}
        <span style={{ fontSize: 11, color: "#888", marginLeft: "auto" }}>{pick === null ? `Shows ${curYear} and moves to the new year by itself on 1 January.` : "Viewing a past period — new entries still go to today's date."}</span>
      </div>
      {undated > 0 && <div style={{ background: "#fff8e1", border: "1px solid #ffe082", borderRadius: 10, padding: "8px 12px", fontSize: 12, marginBottom: 14 }}>⚠ {undated} receiving / expense / donation record{undated !== 1 ? "s have" : " has"} no valid date, so {undated !== 1 ? "they are" : "it is"} counted only under <b>All time</b>.</div>}

      <div className="roh-stats" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))", gap: 16, marginBottom: 26 }}>
        {cards.map((c, i) => (
          <div key={i} className="roh-glass" style={{ borderRadius: 12, padding: "18px 16px", boxShadow: "0 4px 16px rgba(13,71,161,0.10)", borderTop: `4px solid ${c.color}` }}>
            <div style={{ width: 38, height: 38, borderRadius: "50%", background: c.color + "1a", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, marginBottom: 10 }}>{c.icon}</div>
            <div style={{ fontSize: 22, fontWeight: 700, color: c.color, fontVariantNumeric: "tabular-nums" }}>{c.val}</div>
            <div style={{ fontSize: 12, color: "#546e7a", marginTop: 4, fontWeight: 500 }}>{c.label}</div>
            {c.sub && <div style={{ fontSize: 10.5, color: "#667480", marginTop: 2 }}>{c.sub}</div>}
          </div>
        ))}
      </div>

      <LedgerTable title={`General Ledger — ${label}`} note="Net = Receivings − Expenses (the same Balance as the Summary). Donations and loans are shown beside it for reference, so nothing is counted twice."
        head={ledgerHead} body={ledgerBody} total={ledgerTotal} numFrom={1} strongRows={year !== "all" ? [0] : []}
        onPrint={() => printTable("General Ledger", ledgerHead, ledgerBody, ledgerTotal)} onCsv={() => csvTable("general_ledger", ledgerHead, ledgerBody, ledgerTotal)} />

      <LedgerTable title={`Loan Ledger — ${label}`} note="Opening balance + loans given − instalments received = closing balance. Each instalment counts in the month of the date it was received."
        head={loanHead} body={loanBody} total={loanTotal} numFrom={2} lastText empty="No loan activity in this period."
        onPrint={() => printTable("Loan Ledger", loanHead, loanBody, loanTotal)} onCsv={() => csvTable("loan_ledger", loanHead, loanBody, loanTotal)} />

      <div className="roh-stack" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 20 }}>
        <LedgerTable compact title="Receivings by category" head={catHead} body={catRows(recY, (x) => x.category)} total={["Total", String(recY.length), n2(totalRec), "100%"]} numFrom={1} empty="No receivings."
          onPrint={() => printTable("Receivings by category", catHead, catRows(recY, (x) => x.category), ["Total", String(recY.length), n2(totalRec), "100%"])} onCsv={() => csvTable("receivings_by_category", catHead, catRows(recY, (x) => x.category))} />
        <LedgerTable compact title="Expenses by category" head={catHead} body={catRows(expY, (x) => x.category)} total={["Total", String(expY.length), n2(totalExp), "100%"]} numFrom={1} empty="No expenses."
          onPrint={() => printTable("Expenses by category", catHead, catRows(expY, (x) => x.category), ["Total", String(expY.length), n2(totalExp), "100%"])} onCsv={() => csvTable("expenses_by_category", catHead, catRows(expY, (x) => x.category))} />
      </div>
      <LedgerTable compact title="Donations by purpose" head={["Purpose", "Entries", "Amount (Rs.)", "Share"]} body={catRows(donY, (x) => x.purpose || x.category)} total={["Total", String(donY.length), n2(totalDon), "100%"]} numFrom={1} empty="No donations."
        onPrint={() => printTable("Donations by purpose", ["Purpose", "Entries", "Amount (Rs.)", "Share"], catRows(donY, (x) => x.purpose || x.category), ["Total", String(donY.length), n2(totalDon), "100%"])} onCsv={() => csvTable("donations_by_purpose", ["Purpose", "Entries", "Amount (Rs.)", "Share"], catRows(donY, (x) => x.purpose || x.category))} />

      <div className="roh-stack" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginTop: 20 }}>
        <RecentTable title={`Recent Receivings — ${label}`} data={byDate(recY).slice(-5).reverse()} cols={["date", "serialNo", "source", "amount"]} fmt={{ amount: fmt, date: fmtDate }} />
        <RecentTable title={`Recent Expenses — ${label}`} data={byDate(expY).slice(-5).reverse()} cols={["date", "serialNo", "description", "amount"]} fmt={{ amount: fmt, date: fmtDate }} />
      </div>
    </div>
  );
}

// A professional ledger table: dark header, right-aligned figures, zebra rows, bold total line.
function LedgerTable({ title, note, head, body, total, numFrom = 1, lastText = false, strongRows = [], empty = "No records.", onPrint, onCsv, compact = false }) {
  const th = { padding: "8px 10px", background: "#0d47a1", color: "white", fontFamily: FONT, fontSize: 12, whiteSpace: "nowrap", fontWeight: "bold" };
  const isNum = (i) => i >= numFrom && !(lastText && i === head.length - 1);
  return (
    <div style={{ background: "white", borderRadius: 12, padding: compact ? 16 : 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: compact ? 0 : 20 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: note ? 4 : 10 }}>
        <h3 style={{ margin: 0, fontSize: 15, color: "#0d47a1", flex: 1 }}>{title}</h3>
        <button onClick={onCsv} style={{ ...btnSm }}>⬇ CSV</button>
        <button onClick={onPrint} style={{ ...btnSm }}>🖨 Print</button>
      </div>
      {note && <div style={{ fontSize: 11, color: "#888", marginBottom: 10, lineHeight: 1.5 }}>{note}</div>}
      <div style={{ overflowX: "auto" }}>
        <table className="roh-ledger" style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5, minWidth: compact ? 0 : 560 }}>
          <thead><tr>{head.map((h, i) => <th key={h} style={{ ...th, textAlign: isNum(i) ? "right" : "left" }}>{h}</th>)}</tr></thead>
          <tbody>
            {body.length ? body.map((r, ri) => (
              <tr key={ri} style={{ background: strongRows.includes(ri) ? "#e8eaf6" : ri % 2 ? "#f7faff" : "white", borderBottom: "1px solid #e3e8ef", fontWeight: strongRows.includes(ri) ? "bold" : "normal" }}>
                {r.map((c, ci) => <td key={ci} style={{ padding: "6px 10px", textAlign: isNum(ci) ? "right" : "left", fontVariantNumeric: "tabular-nums", color: isNum(ci) && String(c).trim().startsWith("-") ? "#c62828" : "#222", whiteSpace: isNum(ci) ? "nowrap" : "normal" }}>{c}</td>)}
              </tr>
            )) : <tr><td colSpan={head.length} style={{ padding: 14, textAlign: "center", color: "#667480" }}>{empty}</td></tr>}
          </tbody>
          {total && body.length > 0 && (
            <tfoot><tr style={{ background: "#e3f2fd", fontWeight: "bold", borderTop: "2px solid #0d47a1", borderBottom: "3px double #0d47a1" }}>
              {total.map((c, ci) => <td key={ci} style={{ padding: "8px 10px", textAlign: isNum(ci) ? "right" : "left", fontVariantNumeric: "tabular-nums", whiteSpace: isNum(ci) ? "nowrap" : "normal", color: isNum(ci) && String(c).trim().startsWith("-") ? "#c62828" : "#0d47a1" }}>{c}</td>)}
            </tr></tfoot>
          )}
        </table>
      </div>
    </div>
  );
}

function RecentTable({ title, data, cols, fmt: fmtMap = {} }) {
  return (
    <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
      <h3 style={{ margin: "0 0 14px", fontSize: 15, color: "#1565C0" }}>{title}</h3>
      <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
        <thead><tr style={{ background: "#e3f2fd" }}>
          {cols.map((c) => <th key={c} style={{ padding: "6px 8px", textAlign: "left", textTransform: "capitalize", fontFamily: FONT, color: "#1565C0" }}>{c.replace(/([A-Z])/g, " $1")}</th>)}
        </tr></thead>
        <tbody>{data.length ? data.map((row, i) => (
          <tr key={i} style={{ borderBottom: "1px solid #eee" }}>
            {cols.map((c) => <td key={c} style={{ padding: "6px 8px" }}>{fmtMap[c] ? fmtMap[c](row[c]) : row[c]}</td>)}
          </tr>
        )) : <tr><td colSpan={cols.length} style={{ padding: "12px 8px", textAlign: "center", color: "#667480" }}>No records</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

// ── Serials Page ──────────────────────────────────────────────────────────────
function SerialsPage({ serials, crud, cases, workPlanEntries }) {
  const [form, setForm] = useState({ id: "", code: "", title: "", description: "", category: "Other" });
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [search, setSearch] = useState("");
  const confirm = useConfirm();

  const cats = ["General", "Education", "Medical", "Food Aid", "Shelter", "Loan", "Emergency", "Other"];
  const save = async () => {
    if (saving) return;
    if (!form.code?.trim() || !form.title?.trim()) return confirm("Code and title are required.", null);
    const code = form.code.trim();
    // Block duplicate codes on both Add and Update (excluding the serial
    // being edited itself), so renaming a code to one already in use is
    // caught instead of silently saving.
    const dupSerial = serials.find((s) => canonicalKey(s.code) === canonicalKey(code) && s.id !== form.id);
    if (dupSerial) return confirm("This Serial No already exists in Serial Numbers.", null);
    if (!editing) {
      const otherOwners = findCodeOwners(code, { serials: [], cases, workPlanEntries });
      if (otherOwners.length) {
        confirm(`"${code}" is already used in ${otherOwners.map(o=>o.source).join(" and ")} (${otherOwners.map(o=>o.title||"untitled").join(", ")}). Each Case/Serial No should be used once.`, null);
        return;
      }
    }
    setSaving(true);
    try { await crud.serials.save({ ...form, code, title: form.title.trim() }); } finally { setSaving(false); }
    setForm({ id: "", code: "", title: "", description: "", category: "Other" });
    setEditing(null);
  };
  const del = (id) => { confirm("Delete this serial?", () => crud.serials.remove(id), true); };
  const edit = (s) => { setForm({ ...s }); setEditing(s.id); };

  // ── Natural sort for serial codes ──────────────────────────────────────
  // Pads every number inside a code to a fixed width before comparing as
  // plain text — the standard reliable trick for natural ordering. This
  // makes "26/1" sort before "26/2" before "26/10" (not 26/1, 26/10, 26/2
  // like plain alphabetical sorting would), and groups "Sp01", "Sp02"...
  // together in their own correct numeric sequence, separately from "Um01",
  // "Um02"... — exactly matching how these codes are meant to be read.
  const naturalKey = (code) => (code || "").toLowerCase().replace(/\d+/g, (m) => m.padStart(10, "0"));
  const naturalSort = (a, b) => naturalKey(a.code).localeCompare(naturalKey(b.code));

  const filtered = serials
    .filter((s) => (s.code || "").toLowerCase().includes(search.toLowerCase()) || (s.title || "").toLowerCase().includes(search.toLowerCase()) || (search && canonicalKey(s.code || "")===canonicalKey(search)))
    .sort(naturalSort);

  return (
    <div>
      <PageHeader title="Serial Numbers" sub="Manage custom serial numbers used across all modules" />
      <div className="roh-split" style={{ display: "grid", gridTemplateColumns: "340px 1fr", gap: 20 }}>
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <h3 style={{ margin: "0 0 16px", color: "#1565C0", fontSize: 15 }}>{editing ? "Edit Serial" : "Add New Serial"}</h3>
          <label style={lbl}>Serial Code (e.g. 26/1, Um01)</label>
          <input style={inp} value={form.code} onChange={(e) => setForm({ ...form, code: e.target.value })} placeholder="e.g. 26/1 or Um01" />
          <label style={lbl}>Title</label>
          <input style={inp} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="Case/Project title" />
          <label style={lbl}>Category</label>
          <select style={inp} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>
            {cats.map((c) => <option key={c}>{c}</option>)}
          </select>
          <label style={lbl}>Description</label>
          <textarea style={{ ...inp, height: 70, resize: "vertical" }} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} placeholder="Optional notes..." />
          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={save} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing ? "Update" : "Add Serial")}</button>
            {editing && <button onClick={() => { setForm({ id: "", code: "", title: "", description: "", category: "Other" }); setEditing(null); }} style={btnSec}>Cancel</button>}
          </div>
        </div>
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display: "flex", gap: 10, marginBottom: 14, flexWrap:"wrap" }}>
            <input style={{ ...inp, flex: 1, margin: 0 }} placeholder="Search serials..." value={search} onChange={(e) => setSearch(e.target.value)} />
            <ExcelImportButton
              moduleTitle="Serial Numbers"
              collectionName="serials"
              columns={[
                { key: "code", label: "Code", required: true, type: "text", note: "Unique serial/case code, e.g. 26/1 or Um01. Used to detect duplicates." },
                { key: "title", label: "Title", required: true, type: "text", note: "Case or project title" },
                { key: "category", label: "Category", required: false, type: "text", note: "One of: General, Education, Medical, Food Aid, Shelter, Loan, Emergency, Other. Leave blank for General." },
                { key: "description", label: "Description", required: false, type: "text", note: "Optional notes" },
              ]}
              uniqueKeys={["code"]}
              existingList={serials}
              buildRecord={(record) => ({ ...record, category: record.category || "Other" })}
              demoRows={[
                { code: "26/1", title: "Sample Family Support Case", category: "Education", description: "School fee assistance" },
                { code: "Um01", title: "Umbrella Project A", category: "Other", description: "" },
              ]}
            />
          </div>
          <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
            <thead><tr style={{ background: "#e3f2fd" }}>
              {["Code", "Title", "Category", "Used In", "Description", "Actions"].map((h) => <th key={h} style={th}>{h}</th>)}
            </tr></thead>
            <tbody>{filtered.map((s) => {
              const inCase = cases.some(c => canonicalKey(c.caseNo) === canonicalKey(s.code));
              const inWorkPlan = workPlanEntries.some(e => canonicalKey(e.caseNo) === canonicalKey(s.code));
              return (
              <tr key={s.id} style={{ borderBottom: "1px solid #eee" }}>
                <td style={{ ...td, fontWeight: "bold", color: "#1565C0" }}>{s.code}</td>
                <td style={td}>{s.title}</td>
                <td style={td}><span style={{ ...badge, background: "#e3f2fd", color: "#1565C0" }}>{s.category}</span></td>
                <td style={td}>
                  {inCase && <span style={{ ...badge, background:"#fff3e0", color:"#e65100", marginRight:4 }}>📋 Case</span>}
                  {inWorkPlan && <span style={{ ...badge, background:"#e8f5e9", color:"#2e7d32" }}>📅 Work Plan</span>}
                  {!inCase && !inWorkPlan && <span style={{ color: "#667480", fontSize:11 }}>Not used yet</span>}
                </td>
                <td style={td}>{s.description || "—"}</td>
                <td style={td}>
                  <button onClick={() => edit(s)} style={btnSm}>Edit</button>
                  <button onClick={() => del(s.id)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>Del</button>
                </td>
              </tr>
            );})}{!filtered.length && <tr><td colSpan={6} style={{ padding: 0 }}><Empty text="No serials found" hint="Add one with the form, or clear the search and filters." /></td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ── Receivings Page ───────────────────────────────────────────────────────────
const PAYMENT_METHODS = ["By Hand / Cash", "Easypaisa", "JazzCash", "Bank Transfer", "Sadapay", "Nayapay", "Cheque", "Other"];
const REC_CATS = ["General Fund", "Zakat", "Sadqah", "Grant", "Government Aid", "Corporate", "Individual", "Emergency Fund", "Other"];

function ReceivingsPage({ receivings, crud }) {
  const BLANK = { id: "", date: today(), source: "", method: "By Hand / Cash", accountRef: "", category: "General Fund", amount: "", receivedBy: "", description: "" };
  const [form, setForm] = useState(BLANK);
  const showPreview = usePrint();
  const confirm = useConfirm();
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [search, setSearch] = useState("");
  const [filterMethod, setFilterMethod] = useState("");
  const [filterCat, setFilterCat] = useState("");
  const [printMonth, setPrintMonth] = useState(today().slice(0,7));
  const [deleteMonth, setDeleteMonth] = useState(today().slice(0,7));
  const [bulkDeleteMsg, setBulkDeleteMsg] = useState("");
  const [deleteProgress, setDeleteProgress] = useState(null); // { done, total } while a bulk delete is running

  // ── Bulk delete by month ── shows exactly what will be removed before
  // anything is touched, and requires explicit confirmation since this
  // can't be undone. (Receivings has no Serial/Case No field, so unlike
  // Expenses, only month-wise bulk delete applies here.)
  const bulkDeleteByMonth = () => {
    const targets = receivings.filter(r => r.date?.startsWith(deleteMonth));
    if (!targets.length) return confirm(`No receivings found for ${deleteMonth}.`, null);
    const total = targets.reduce((a,b)=>a+toNum(b.amount),0);
    const [y,m] = deleteMonth.split("-");
    const label = `${MONTH_NAMES_FULL[Number(m)-1]} ${y}`;
    confirm(
      `Delete ${targets.length} receiving(s) from ${label}, totaling ${fmt(total)}?\n\nThis permanently removes them — it cannot be undone.`,
      async () => {
        setDeleteProgress({ done: 0, total: targets.length });
        for (const r of targets) {
          await crud.receivings.remove(r.id);
          setDeleteProgress(p => ({ ...p, done: p.done + 1 }));
        }
        setDeleteProgress(null);
        setBulkDeleteMsg(`✅ Deleted ${targets.length} receiving(s) from ${label} (${fmt(total)}).`);
        setTimeout(()=>setBulkDeleteMsg(""), 6000);
      },
      true
    );
  };

  const save = async () => {
    if (saving) return;
    if (!form.date || !form.amount || !form.source) return confirm("Date, source and amount are required.", null);
    setSaving(true);
    try { await crud.receivings.save(form); } finally { setSaving(false); }
    setForm(BLANK); setEditing(null);
  };
  const del = (id) => confirm("Delete this receiving entry?", () => crud.receivings.remove(id), true);
  const edit = (r) => { setForm({ ...BLANK, ...r }); setEditing(r.id); };

  const filtered = receivings.filter((r) => {
    const s = search.toLowerCase();
    const m = !s || r.source?.toLowerCase().includes(s) || r.description?.toLowerCase().includes(s) || r.accountRef?.toLowerCase().includes(s) || r.receivedBy?.toLowerCase().includes(s);
    const mm = !filterMethod || r.method === filterMethod;
    const mc = !filterCat || r.category === filterCat;
    return m && mm && mc;
  }).sort((a, b) => (a.date||"").localeCompare(b.date||"") || (a.createdAt||"").localeCompare(b.createdAt||""));
  const total = filtered.reduce((a, b) => a + toNum(b.amount), 0);

  // Method colour map — matched canonically so imported rows like "Easy
  // paisa" or "Jazz Cash" (typed slightly differently than the dropdown's
  // exact "Easypaisa"/"JazzCash") still get their real color instead of
  // silently falling back to gray.
  const methodColor = { "By Hand / Cash": "#2e7d32", "Easypaisa": "#00695c", "JazzCash": "#e65100", "Bank Transfer": "#1565C0", "Sadapay": "#6a1b9a", "Nayapay": "#0277bd", "Cheque": "#37474f", "Other": "#555" };
  const mc = (m) => {
    const match = Object.keys(methodColor).find(k => canonicalKey(k) === canonicalKey(m));
    return match ? methodColor[match] : "#555";
  };

  const printPerforma = (r) => {
    showPreview(performaHTML("Receiving Record", [
      ["Date", fmtDate(r.date)], ["Source / Donor", r.source], ["Payment Method", r.method], ["Category", r.category],
      ["Amount", fmt(r.amount)], ["Received By", r.receivedBy || "—"], ["Description", r.description || "—"],
    ]));
  };

  // Breakdown by method — merges formatting variants like "By Hand / Cash"
  // vs "By Hand/Cash" into a single total
  const byMethod = groupByCanonicalSum(filtered, r => r.method, r => r.amount, PAYMENT_METHODS);

  return (
    <div>
      <PageHeader title="Receivings" sub="Track all incoming funds by payment method" />

      {/* Method summary pills */}
      {Object.keys(byMethod).length > 0 && (
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 18 }}>
          {Object.entries(byMethod).map(([m, amt]) => (
            <div key={m} style={{ background: "white", borderRadius: 20, padding: "6px 14px", fontSize: 12, borderLeft: `4px solid ${mc(m)}`, boxShadow: "0 1px 4px rgba(0,0,0,0.08)", display: "flex", gap: 8, alignItems: "center" }}>
              <span style={{ fontWeight: "bold", color: mc(m) }}>{m}</span>
              <span style={{ color: "#2e7d32", fontWeight: "bold" }}>{fmt(amt)}</span>
            </div>
          ))}
          <div style={{ background: "#1565C0", borderRadius: 20, padding: "6px 16px", fontSize: 12, color: "white", fontWeight: "bold", marginLeft: "auto" }}>
            Total: {fmt(total)}
          </div>
        </div>
      )}

      <div className="roh-split" style={{ display: "grid", gridTemplateColumns: "340px 1fr", gap: 20 }}>
        {/* Form */}
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <h3 style={{ margin: "0 0 16px", color: "#1565C0", fontSize: 15 }}>{editing ? "Edit Entry" : "Add Receiving"}</h3>
          <label style={lbl}>Date *</label>
          <PickerInput type="date" style={inp} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          <label style={lbl}>Source / Donor Name *</label>
          <input style={inp} value={form.source} onChange={(e) => setForm({ ...form, source: e.target.value })} placeholder="Who sent the money?" />
          <label style={lbl}>Payment Method *</label>
          <select style={{ ...inp, borderLeft: `4px solid ${mc(form.method)}` }} value={form.method} onChange={(e) => setForm({ ...form, method: e.target.value })}>
            {PAYMENT_METHODS.map((m) => <option key={m}>{m}</option>)}
          </select>

          <label style={lbl}>Category</label>
          <select style={inp} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>
            {REC_CATS.map((c) => <option key={c}>{c}</option>)}
          </select>
          <label style={lbl}>Amount (Rs.) *</label>
          <input type="number" style={inp} value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} placeholder="0.00" />
          <label style={lbl}>Received By</label>
          <input style={inp} value={form.receivedBy} onChange={(e) => setForm({ ...form, receivedBy: e.target.value })} placeholder="Staff name" />
          <label style={lbl}>Description / Notes</label>
          <textarea style={{ ...inp, height: 55, resize: "vertical" }} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} />
          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={save} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing ? "Update" : "Add")}</button>
            {editing && <button onClick={() => { setForm(BLANK); setEditing(null); }} style={btnSec}>Cancel</button>}
          </div>
        </div>

        {/* Table */}
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
            <input style={{ ...inp, flex: 1, margin: 0, minWidth: 130 }} placeholder="Search donor, ref, notes..." value={search} onChange={(e) => setSearch(e.target.value)} />
            <ExcelImportButton
              moduleTitle="Receivings"
              collectionName="receivings"
              columns={[
                { key: "date", label: "Date", required: true, type: "date", note: "e.g. 02 Oct 2026 (YYYY-MM-DD and DD/MM/YYYY also work)" },
                { key: "source", label: "Source", required: true, type: "text", note: "Who sent the money — donor or source name" },
                { key: "method", label: "Method", required: true, type: "enum", enumValues: PAYMENT_METHODS, note: "Must match one of the allowed payment methods exactly" },
                { key: "accountRef", label: "Ref No", required: false, type: "text", note: "Optional bank/transaction reference number" },
                { key: "category", label: "Category", required: true, type: "enum", enumValues: REC_CATS, note: "Must match one of the allowed categories exactly" },
                { key: "amount", label: "Amount", required: true, type: "number", note: "Numeric value only, no currency symbols or commas" },
                { key: "receivedBy", label: "Received By", required: false, type: "text", note: "Staff name who received it" },
                { key: "description", label: "Description", required: false, type: "text", note: "Optional notes" },
              ]}
              uniqueKeys={["date", "source", "amount"]}
              existingList={receivings}
              buildRecord={(record) => ({ ...record })}
              demoRows={[
                { date: "2026-01-10", source: "Ahmed Khan", method: "Bank Transfer", accountRef: "TXN12345", category: "Zakat", amount: "10000", receivedBy: "Office Staff", description: "Monthly zakat donation" },
                { date: "2026-01-11", source: "Local Business Co.", method: "Cheque", accountRef: "CHQ00219", category: "Corporate", amount: "25000", receivedBy: "Ali Khan", description: "CSR contribution" },
              ]}
            />
            <select style={{ ...inp, margin: 0, minWidth: 130 }} value={filterMethod} onChange={(e) => setFilterMethod(e.target.value)}>
              <option value="">All Methods</option>
              {PAYMENT_METHODS.map((m) => <option key={m}>{m}</option>)}
            </select>
            <select style={{ ...inp, margin: 0, minWidth: 120 }} value={filterCat} onChange={(e) => setFilterCat(e.target.value)}>
              <option value="">All Categories</option>
              {REC_CATS.map((c) => <option key={c}>{c}</option>)}
            </select>
            <button onClick={() => downloadCSV([["Date","Source","Method","Ref No","Category","Amount","Received By","Description"],...filtered.map(r=>[fmtDate(r.date),r.source,r.method,r.accountRef||"",r.category,r.amount,r.receivedBy||"",r.description||""])], "receivings.csv")} style={{ ...btnSec, margin: 0 }}>📊 CSV</button>
            <PickerInput type="month" style={{ ...inp, margin:0, width:130 }} value={printMonth} onChange={e=>setPrintMonth(e.target.value)} />
            <select onChange={(ev)=>{
              const v=ev.target.value; ev.target.value="";
              if (v==="view") {
                showPreview(tableHTML("Receivings Report" + (search?` — matching "${search}"`:""), ["Date","Source","Method","Category","Amount","Received By"], filtered.map(r=>[fmtDate(r.date),r.source,r.method,r.category,fmt(r.amount),r.receivedBy||"—"]), ["","","","Total", fmt(total), ""]));
              } else if (v==="month") {
                const monthRecords = receivings.filter(r => r.date?.startsWith(printMonth)).sort((a,b)=>(a.date||"").localeCompare(b.date||""));
                const monthTotal = monthRecords.reduce((a,b)=>a+toNum(b.amount),0);
                const [y,m] = printMonth.split("-");
                const label = `${MONTH_NAMES_FULL[Number(m)-1]} ${y}`;
                showPreview(tableHTML(`Receivings — ${label}`, ["Date","Source","Method","Category","Amount","Received By"], monthRecords.map(r=>[fmtDate(r.date),r.source,r.method,r.category,fmt(r.amount),r.receivedBy||"—"]), ["","","","Total", fmt(monthTotal), ""]));
              }
            }} defaultValue="" style={{ ...inp, margin:0, width:150 }}>
              <option value="" disabled>🖨 Print...</option>
              <option value="view">Current View</option>
              <option value="month">Selected Month</option>
            </select>
          </div>

          <div style={{ background: "#e8f5e9", borderRadius: 8, padding: "7px 14px", marginBottom: 10, fontSize: 13 }}>
            {filtered.length} records — Total: <strong>{fmt(total)}</strong>
          </div>

          {/* Bulk delete — separated visually and functionally from everyday actions */}
          <div style={{ background:"#fff5f5", border:"1px dashed #ef9a9a", borderRadius:8, padding:10, marginBottom:14, display:"flex", flexDirection:"column", gap:8 }}>
            <div style={{ display:"flex", gap:8, flexWrap:"wrap", alignItems:"center" }}>
              <span style={{ fontSize:11, color:"#c62828" }}>🗑 Bulk delete:</span>
              <PickerInput type="month" style={{ ...inp, margin:0, width:130 }} value={deleteMonth} onChange={e=>setDeleteMonth(e.target.value)} disabled={!!deleteProgress} />
              <button onClick={bulkDeleteByMonth} disabled={!!deleteProgress} style={{ ...btnSec, margin:0, background:"#ffebee", color:"#c62828", border:"1px solid #ef9a9a", opacity: deleteProgress?0.6:1, cursor: deleteProgress?"not-allowed":"pointer" }}>Delete Whole Month</button>
              {bulkDeleteMsg && <span style={{ fontSize:11, color:"#c62828" }}>{bulkDeleteMsg}</span>}
            </div>
            {deleteProgress && (
              <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                <div style={{ flex:1, height:8, background:"#ffcdd2", borderRadius:5, overflow:"hidden" }}>
                  <div style={{ width: `${(deleteProgress.done/deleteProgress.total)*100}%`, height:"100%", background:"#c62828", transition:"width 0.15s" }} />
                </div>
                <span style={{ fontSize:11, color:"#c62828", whiteSpace:"nowrap" }}>Deleted {deleteProgress.done} of {deleteProgress.total} — {deleteProgress.total - deleteProgress.done} left</span>
              </div>
            )}
          </div>

          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
              <thead><tr style={{ background: "#e3f2fd" }}>
                {["Date","Source / Donor","Method","Category","Amount","Received By","Actions"].map((h) => <th key={h} style={th}>{h}</th>)}
              </tr></thead>
              <tbody>{filtered.map((r) => (
                <tr key={r.id} style={{ borderBottom: "1px solid #eee" }}>
                  <td style={td}>{fmtDate(r.date)}</td>
                  <td style={{ ...td, fontWeight: "bold" }}>{r.source}</td>
                  <td style={td}>
                    <span style={{ ...badge, background: mc(r.method) + "22", color: mc(r.method), border: `1px solid ${mc(r.method)}44` }}>{r.method}</span>
                  </td>
                  <td style={td}><span style={{ ...badge, background: "#e8f5e9", color: "#2e7d32" }}>{r.category}</span></td>
                  <td style={{ ...td, color: "#2e7d32", fontWeight: "bold" }}>{fmt(r.amount)}</td>
                  <td style={td}>{r.receivedBy || "—"}</td>
                  <td style={td}>
                    <button onClick={() => edit(r)} style={btnSm}>Edit</button>
                    <button onClick={() => printPerforma(r)} style={{ ...btnSm, background: "#e3f2fd", color: "#1565C0" }}>🖨</button>
                    <button onClick={() => del(r.id)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>Del</button>
                  </td>
                </tr>
              ))}{!filtered.length && <tr><td colSpan={8} style={{ padding: 0 }}><Empty text="No records found" hint="Add one with the form, or clear the search and filters." /></td></tr>}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── Expenses Page ─────────────────────────────────────────────────────────────
function ExpensesPage({ expenses, crud, receivings, serials, user }) {
  const [bulkOpen, setBulkOpen] = useState(false);
  const [form, setForm] = useState({ id: "", date: today(), serialNo: "", description: "", category: "Other", amount: "", paidTo: "", approvedBy: "", notes: "" });
  const showPreview = usePrint();
  const confirm = useConfirm();
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [search, setSearch] = useState("");
  const [filterSerial, setFilterSerial] = useState("");
  const [printMonth, setPrintMonth] = useState(today().slice(0,7));
  const [printCaseNo, setPrintCaseNo] = useState("");
  const [printCaseMonth, setPrintCaseMonth] = useState(today().slice(0,7));
  const [deleteMonth, setDeleteMonth] = useState(today().slice(0,7));
  const [deleteSerial, setDeleteSerial] = useState("");
  const [bulkDeleteMsg, setBulkDeleteMsg] = useState("");
  const [deleteProgress, setDeleteProgress] = useState(null); // { done, total } while a bulk delete is running

  // ── Bulk delete by month ── shows exactly what will be removed before
  // anything is touched, and requires explicit confirmation since this
  // can't be undone.
  const bulkDeleteByMonth = () => {
    const targets = expenses.filter(e => e.date?.startsWith(deleteMonth));
    if (!targets.length) return confirm(`No expenses found for ${deleteMonth}.`, null);
    const total = targets.reduce((a,b)=>a+toNum(b.amount),0);
    const [y,m] = deleteMonth.split("-");
    const label = `${MONTH_NAMES_FULL[Number(m)-1]} ${y}`;
    confirm(
      `Delete ${targets.length} expense(s) from ${label}, totaling ${fmt(total)}?\n\nThis permanently removes them — it cannot be undone.`,
      async () => {
        setDeleteProgress({ done: 0, total: targets.length });
        for (const e of targets) {
          await crud.expenses.remove(e.id);
          setDeleteProgress(p => ({ ...p, done: p.done + 1 }));
        }
        setDeleteProgress(null);
        setBulkDeleteMsg(`✅ Deleted ${targets.length} expense(s) from ${label} (${fmt(total)}).`);
        setTimeout(()=>setBulkDeleteMsg(""), 6000);
      },
      true
    );
  };

  // ── Bulk delete by Serial/Case No — uses canonical matching so "26/3" and
  // "26/03" are treated as the same code, consistent with the rest of the app.
  const bulkDeleteBySerial = () => {
    if (!deleteSerial.trim()) return confirm("Enter a Serial/Case No first.", null);
    const key = canonicalKey(deleteSerial);
    const targets = expenses.filter(e => canonicalKey(e.serialNo) === key);
    if (!targets.length) return confirm(`No expenses found matching "${deleteSerial}".`, null);
    const total = targets.reduce((a,b)=>a+toNum(b.amount),0);
    confirm(
      `Delete ${targets.length} expense(s) matching "${deleteSerial}", totaling ${fmt(total)}?\n\nThis permanently removes them — it cannot be undone.`,
      async () => {
        setDeleteProgress({ done: 0, total: targets.length });
        for (const e of targets) {
          await crud.expenses.remove(e.id);
          setDeleteProgress(p => ({ ...p, done: p.done + 1 }));
        }
        setDeleteProgress(null);
        setBulkDeleteMsg(`✅ Deleted ${targets.length} expense(s) matching "${deleteSerial}" (${fmt(total)}).`);
        setDeleteSerial("");
        setTimeout(()=>setBulkDeleteMsg(""), 6000);
      },
      true
    );
  };

  const totalRec = receivings.reduce((a, b) => a + toNum(b.amount), 0);
  const totalExp = expenses.reduce((a, b) => a + toNum(b.amount), 0);
  const balance = totalRec - totalExp;

  const save = async () => {
    if (saving) return;
    if (!form.date || !form.amount || !form.description) return confirm("Date, description and amount are required.", null);
    setSaving(true);
    try { await crud.expenses.save(form); } finally { setSaving(false); }
    setForm({ id: "", date: today(), serialNo: "", description: "", category: "Other", amount: "", paidTo: "", approvedBy: "", notes: "" });
    setEditing(null);
  };
  const del = (id) => { confirm("Delete this expense entry?", () => crud.expenses.remove(id), true); };
  const edit = (e) => { setForm({ id: "", date: today(), serialNo: "", description: "", category: "Other", amount: "", paidTo: "", approvedBy: "", notes: "", ...e }); setEditing(e.id); };

  const filtered = expenses.filter((e) => {
    const s = search.toLowerCase();
    const m = !s || e.description?.toLowerCase().includes(s) || e.serialNo?.toLowerCase().includes(s) || e.paidTo?.toLowerCase().includes(s) || (search && canonicalKey(e.serialNo) === canonicalKey(search));
    const ms = !filterSerial || canonicalKey(e.serialNo) === canonicalKey(filterSerial);
    return m && ms;
  }).sort((a, b) => (a.date||"").localeCompare(b.date||"") || (a.createdAt||"").localeCompare(b.createdAt||""));
  const filteredTotal = filtered.reduce((a,b)=>a+toNum(b.amount),0);

  const printPerforma = (e) => {
    showPreview(performaHTML("Expense Voucher", [
      ["Date", fmtDate(e.date)], ["Serial No", e.serialNo || "—"], ["Description", e.description],
      ["Category", e.category], ["Amount", fmt(e.amount)], ["Paid To", e.paidTo || "—"],
      ["Approved By", e.approvedBy || "—"], ["Notes", e.notes || "—"],
    ]));
  };

  return (
    <div>
      <PageHeader title="Expenses" sub="Track all expenditures and disbursements" />
      {canEditData(user) && (
        <div style={{ marginBottom: 14 }}>
          <button onClick={() => setBulkOpen((v) => !v)} aria-expanded={bulkOpen} style={{ ...btnPrimary, margin: 0 }}>{bulkOpen ? "✕ Close bulk entry" : "➕ Bulk entry — many expenses, one serial no."}</button>
        </div>
      )}
      {bulkOpen && <Section name="Bulk entry"><BulkExpenses expenses={expenses} serials={serials} crud={crud} onClose={() => setBulkOpen(false)} /></Section>}
      <div className="roh-stats3" style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 12, marginBottom: 20 }}>
        {[{ l: "Total Received", v: fmt(totalRec), c: "#2e7d32" }, { l: "Total Expenses", v: fmt(totalExp), c: "#c62828" }, { l: "Balance", v: fmt(balance), c: balance >= 0 ? "#1565C0" : "#b71c1c" }].map((x, i) => (
          <div key={i} style={{ background: "white", borderRadius: 10, padding: 16, textAlign: "center", borderTop: `3px solid ${x.c}` }}>
            <div style={{ fontSize: 20, fontWeight: "bold", color: x.c }}>{x.v}</div>
            <div style={{ fontSize: 12, color: "#666" }}>{x.l}</div>
          </div>
        ))}
      </div>
      <div className="roh-split" style={{ display: "grid", gridTemplateColumns: "340px 1fr", gap: 20 }}>
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <h3 style={{ margin: "0 0 16px", color: "#1565C0", fontSize: 15 }}>{editing ? "Edit Entry" : "Add Expense"}</h3>
          <label style={lbl}>Date</label>
          <PickerInput type="date" style={inp} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          <label style={lbl}>Serial No <span style={{ color: "#667480", fontWeight:"normal" }}>(type freely)</span></label>
          <input style={inp} value={form.serialNo}
            onChange={e => setForm({ ...form, serialNo: e.target.value })}
            placeholder="e.g. sp 56, 26/1..."
            list="exp-serial-suggestions"
          />
          <datalist id="exp-serial-suggestions">
            {serials.map(s => <option key={s.id} value={s.code}>{s.code} — {s.title}</option>)}
          </datalist>
          {form.serialNo && (() => {
            const match = serials.find(s => canonicalKey(s.code) === canonicalKey(form.serialNo));
            if (match) return <div style={{ fontSize:11, color:"#2e7d32", marginTop:-6, marginBottom:6 }}>✓ {match.title}</div>;
            return null;
          })()}
          <label style={lbl}>Description</label>
          <input style={inp} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} placeholder="What was this expense for?" />
          <label style={lbl}>Category</label>
          <select style={inp} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>
            {EXP_CATS.map((c) => <option key={c}>{c}</option>)}
          </select>
          <label style={lbl}>Amount (Rs.)</label>
          <input type="number" style={inp} value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} />
          <label style={lbl}>Paid To</label>
          <input style={inp} value={form.paidTo} onChange={(e) => setForm({ ...form, paidTo: e.target.value })} />
          <label style={lbl}>Approved By</label>
          <input style={inp} value={form.approvedBy} onChange={(e) => setForm({ ...form, approvedBy: e.target.value })} />
          <label style={lbl}>Notes</label>
          <textarea style={{ ...inp, height: 50, resize: "vertical" }} value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} />
          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={save} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing ? "Update" : "Add")}</button>
            {editing && <button onClick={() => { setForm({ id: "", date: today(), serialNo: "", description: "", category: "Other", amount: "", paidTo: "", approvedBy: "", notes: "" }); setEditing(null); }} style={btnSec}>Cancel</button>}
          </div>
        </div>
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
            <input style={{ ...inp, flex: 1, margin: 0, minWidth: 140 }} placeholder="Search..." value={search} onChange={(e) => setSearch(e.target.value)} />
            <input style={{ ...inp, margin:0, minWidth:140 }} placeholder="Filter by serial..." value={filterSerial}
              onChange={e => setFilterSerial(e.target.value)}
              list="exp-filter-serials"
            />
            <datalist id="exp-filter-serials">
              {serials.map(s => <option key={s.id} value={s.code}>{s.code}</option>)}
            </datalist>
            <button onClick={() => downloadCSV([["Date", "Serial", "Description", "Category", "Amount", "Paid To", "Approved By"], ...filtered.map((e) => [fmtDate(e.date), e.serialNo, e.description, e.category, e.amount, e.paidTo, e.approvedBy])], "expenses.csv")} style={{ ...btnSec, margin: 0 }}>📊 CSV</button>
            <PickerInput type="month" style={{ ...inp, margin:0, width:130 }} value={printMonth} onChange={e=>setPrintMonth(e.target.value)} />
            <select onChange={(ev)=>{
              const v=ev.target.value; ev.target.value="";
              if (v==="view") {
                showPreview(tableHTML("Expenses Report" + (search||filterSerial?` — filtered`:""), ["Date", "Serial", "Description", "Category", "Amount", "Paid To"], filtered.map((e) => [fmtDate(e.date), e.serialNo, e.description, e.category, fmt(e.amount), e.paidTo]), ["","","","Total", fmt(filteredTotal), ""]));
              } else if (v==="month") {
                const monthRecords = expenses.filter(e => e.date?.startsWith(printMonth)).sort((a,b)=>(a.date||"").localeCompare(b.date||""));
                const monthTotal = monthRecords.reduce((a,b)=>a+toNum(b.amount),0);
                const [y,m] = printMonth.split("-");
                const label = `${MONTH_NAMES_FULL[Number(m)-1]} ${y}`;
                showPreview(tableHTML(`Expenses — ${label}`, ["Date", "Serial", "Description", "Category", "Amount", "Paid To"], monthRecords.map((e) => [fmtDate(e.date), e.serialNo, e.description, e.category, fmt(e.amount), e.paidTo]), ["","","","Total", fmt(monthTotal), ""]));
              }
            }} defaultValue="" style={{ ...inp, margin:0, width:150 }}>
              <option value="" disabled>🖨 Print...</option>
              <option value="view">Current View</option>
              <option value="month">Selected Month</option>
            </select>
            <ExcelImportButton
              moduleTitle="Expenses"
              collectionName="expenses"
              columns={[
                { key: "date", label: "Date", required: true, type: "date", note: "e.g. 02 Oct 2026 (YYYY-MM-DD and DD/MM/YYYY also work)" },
                { key: "serialNo", label: "Serial", required: false, type: "text", note: "NOT used for duplicate detection — many expenses may legitimately share a serial number" },
                { key: "description", label: "Description", required: true, type: "text", note: "What the expense was for" },
                { key: "category", label: "Category", required: true, type: "enum", enumValues: EXP_CATS, note: "Must match one of the allowed categories exactly" },
                { key: "amount", label: "Amount", required: true, type: "number", note: "Numeric value only, no currency symbols or commas" },
                { key: "paidTo", label: "Paid To", required: false, type: "text", note: "Vendor / person paid" },
                { key: "approvedBy", label: "Approved By", required: false, type: "text", note: "Who approved this expense" },
              ]}
              uniqueKeys={["date", "description", "category"]}
              existingList={expenses}
              buildRecord={(record) => ({ ...record, notes: "" })}
              demoRows={[
                { date: "2026-01-15", serialNo: "26/1", description: "Purchase of medicine", category: "Medical Aid", amount: "5000", paidTo: "ABC Pharmacy", approvedBy: "Ali Khan" },
                { date: "2026-01-16", serialNo: "26/1", description: "Transport cost", category: "Transport", amount: "1200", paidTo: "Local Taxi", approvedBy: "Ali Khan" },
              ]}
            />
          </div>


          {/* Item 7: printable monthly report for one specific Case Number */}
          <div style={{ background:"#e3f2fd", border:"1px dashed #90caf9", borderRadius:8, padding:10, marginBottom:14, display:"flex", gap:8, flexWrap:"wrap", alignItems:"center" }}>
            <span style={{ fontSize:11, color:"#1565C0" }}>🖨 Monthly report for one case:</span>
            <input style={{ ...inp, margin:0, width:150 }} placeholder="Case/Serial No" value={printCaseNo} onChange={e=>setPrintCaseNo(e.target.value)} list="exp-print-case-serials" />
            <datalist id="exp-print-case-serials">
              {serials.map(s => <option key={s.id} value={s.code}>{s.code}</option>)}
            </datalist>
            <PickerInput type="month" style={{ ...inp, margin:0, width:130 }} value={printCaseMonth} onChange={e=>setPrintCaseMonth(e.target.value)} />
            <button onClick={() => {
              if (!printCaseNo.trim()) return confirm("Enter a Case/Serial No first.", null);
              const key = canonicalKey(printCaseNo);
              const rows = expenses
                .filter(e => canonicalKey(e.serialNo) === key && e.date?.startsWith(printCaseMonth))
                .sort((a,b) => (a.date||"").localeCompare(b.date||""));
              if (!rows.length) return confirm(`No expenses found for "${printCaseNo}" in this month.`, null);
              const total = rows.reduce((a,b)=>a+toNum(b.amount),0);
              const [y,m] = printCaseMonth.split("-");
              const label = `${MONTH_NAMES_FULL[Number(m)-1]} ${y}`;
              const matchingSerial = serials.find(s => canonicalKey(s.code) === key);
              const displayCode = matchingSerial?.code || printCaseNo;
              showPreview(tableHTML(`Expenses — Case ${displayCode} — ${label}`, ["Date", "Description", "Amount"], rows.map(e => [fmtDate(e.date), e.description, fmt(e.amount)]), ["", "Total Monthly Expense", fmt(total)]));
            }} style={{ ...btnSec, margin:0, background:"#1565C0", color:"white" }}>🖨 Generate Report</button>
          </div>
          <div style={{ background: "#ffebee", borderRadius: 8, padding: "7px 14px", marginBottom: 10, fontSize: 13 }}>
            {filtered.length} records — Total: <strong>{fmt(filteredTotal)}</strong>
          </div>

          {/* Bulk delete — separated visually and functionally from everyday actions */}
          <div style={{ background:"#fff5f5", border:"1px dashed #ef9a9a", borderRadius:8, padding:10, marginBottom:14, display:"flex", flexDirection:"column", gap:8 }}>
            <div style={{ display:"flex", gap:8, flexWrap:"wrap", alignItems:"center" }}>
              <span style={{ fontSize:11, color:"#c62828" }}>🗑 Bulk delete:</span>
              <PickerInput type="month" style={{ ...inp, margin:0, width:130 }} value={deleteMonth} onChange={e=>setDeleteMonth(e.target.value)} disabled={!!deleteProgress} />
              <button onClick={bulkDeleteByMonth} disabled={!!deleteProgress} style={{ ...btnSec, margin:0, background:"#ffebee", color:"#c62828", border:"1px solid #ef9a9a", opacity: deleteProgress?0.6:1, cursor: deleteProgress?"not-allowed":"pointer" }}>Delete Whole Month</button>
              <span style={{ color:"#ccc" }}>|</span>
              <input style={{ ...inp, margin:0, width:140 }} placeholder="Serial/Case No" value={deleteSerial} onChange={e=>setDeleteSerial(e.target.value)} disabled={!!deleteProgress} />
              <button onClick={bulkDeleteBySerial} disabled={!!deleteProgress} style={{ ...btnSec, margin:0, background:"#ffebee", color:"#c62828", border:"1px solid #ef9a9a", opacity: deleteProgress?0.6:1, cursor: deleteProgress?"not-allowed":"pointer" }}>Delete by Serial</button>
              {bulkDeleteMsg && <span style={{ fontSize:11, color:"#c62828" }}>{bulkDeleteMsg}</span>}
            </div>
            {deleteProgress && (
              <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                <div style={{ flex:1, height:8, background:"#ffcdd2", borderRadius:5, overflow:"hidden" }}>
                  <div style={{ width: `${(deleteProgress.done/deleteProgress.total)*100}%`, height:"100%", background:"#c62828", transition:"width 0.15s" }} />
                </div>
                <span style={{ fontSize:11, color:"#c62828", whiteSpace:"nowrap" }}>Deleted {deleteProgress.done} of {deleteProgress.total} — {deleteProgress.total - deleteProgress.done} left</span>
              </div>
            )}
          </div>

          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
              <thead><tr style={{ background: "#ffebee" }}>
                {["Date", "Serial", "Description", "Category", "Amount", "Paid To", "Actions"].map((h) => <th key={h} style={th}>{h}</th>)}
              </tr></thead>
              <tbody>{filtered.map((e) => (
                <tr key={e.id} style={{ borderBottom: "1px solid #eee" }}>
                  <td style={td}>{fmtDate(e.date)}</td>
                  <td style={{ ...td, color: "#1565C0", fontWeight: "bold" }}>{e.serialNo || "—"}</td>
                  <td style={td}>{e.description}</td>
                  <td style={td}><span style={{ ...badge, background: "#ffebee", color: "#c62828" }}>{e.category}</span></td>
                  <td style={{ ...td, color: "#c62828", fontWeight: "bold" }}>{fmt(e.amount)}</td>
                  <td style={td}>{e.paidTo || "—"}</td>
                  <td style={td}>
                    <button onClick={() => edit(e)} style={btnSm}>Edit</button>
                    <button onClick={() => printPerforma(e)} style={{ ...btnSm, background: "#e3f2fd", color: "#1565C0" }}>🖨</button>
                    <button onClick={() => del(e.id)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>Del</button>
                  </td>
                </tr>
              ))}{!filtered.length && <tr><td colSpan={7} style={{ padding: 0 }}><Empty text="No records" hint="Add one with the form, or clear the search and filters." /></td></tr>}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── Cases Page ────────────────────────────────────────────────────────────────
function CasesPage({ cases, crud, serials, workPlanEntries, expenses, loans }) {
  const BLANK = {
    id:"", date:today(), caseNo:"",
    titleOfCase:"", whatDone:"", category:"", name:"", mobile:"", address:"", cnic:"", tehsil:"", district:"",
    dateOfCompletion:"", loan:"N/A", sponsoredAmount:"N/A",
    focalPersonName:"", focalPersonMobile:"",
    verifiedBy:"", sponsoredBy:"",
    facts:["","","","","","","",""],
    totalAmount:"",
    cnicCopy:false, purchasing:false, videosPics:false, posted:false,
    status:"Active", assignedTo:"",
    photo:"", cnicFront:"", cnicBack:"", fbLink:""
  };
  const [form, setForm]       = useState(BLANK);
  const showPreview            = usePrint();
  const confirm                = useConfirm();
  const [editing, setEditing]  = useState(null);
  const [editingOrigCaseNo, setEditingOrigCaseNo] = useState(null);
  const [saving, setSaving]    = useState(false);
  const [search, setSearch]    = useState("");
  const [view, setView]        = useState(null);

  // ── Auto-calc total expenses for a given case number ──────────────
  const calcCaseTotal = (caseNo) => {
    if (!caseNo || !expenses) return "";
    const key = canonicalKey(caseNo);
    const total = expenses.filter(e => canonicalKey(e.serialNo) === key || canonicalKey(e.caseNo) === key).reduce((a,e)=>a+toNum(e.amount),0);
    return total > 0 ? String(total) : "";
  };

  // ── Auto-calc Date of Completion: the date of the latest expense entered
  // for this case. Computed live (not stored) so it's always correct and
  // never needs manual entry or syncing. ──
  const calcCaseCompletionDate = (caseNo) => {
    if (!caseNo || !expenses) return "";
    const key = canonicalKey(caseNo);
    const dates = expenses
      .filter(e => (canonicalKey(e.serialNo) === key || canonicalKey(e.caseNo) === key) && e.date)
      .map(e => e.date)
      .sort();
    return dates.length ? dates[dates.length - 1] : "";
  };

  // ── Sync button: recalc totalAmount for ALL cases from expenses ──
  const [syncMsg, setSyncMsg] = useState("");
  const syncExpenseTotals = () => {
    cases.forEach(c => { const _u = {};
      const t         = calcCaseTotal(c.caseNo);
      const hasPurch  = checkPurchasing(c.caseNo);
      const wpEntry   = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(c.caseNo));
      const hasCnic   = !!(c.cnicFront || c.cnicBack);
      const hasPosted = /https?:\/\//i.test(c.fbLink||"");
      const upd = {...c, ...(t?{totalAmount:t}:{}), ...(hasPurch?{purchasing:true}:{}), ...(wpEntry?.photosVideos?{videosPics:true}:{}), ...(hasCnic?{cnicCopy:true}:{}), ...(hasPosted?{posted:true}:{})};
      if (JSON.stringify(upd)!==JSON.stringify(c)) crud.cases.save(upd);
    });
    setSyncMsg("✅ All checkboxes and totals synced across all cases!");
    setTimeout(()=>setSyncMsg(""),4000);
  };

  // ── One-time backfill: create/update the Serial Number record for EVERY
  // existing case, not just ones you edit going forward. The normal save()
  // function only syncs the one case you're saving — this button is what
  // makes that sync apply retroactively to cases entered before the
  // auto-sync existed, without having to open and re-save each one by hand. ──
  const [resyncMsg, setResyncMsg] = useState("");
  const resyncAllSerials = async () => {
    let count = 0;
    for (const c of cases) {
      if (!c.caseNo) continue;
      const safeId = "case_" + c.caseNo.replace(/[^a-zA-Z0-9_-]/g, "_");
      const existing = serials.find(s => canonicalKey(s.code) === canonicalKey(c.caseNo));
      await crud.serials.save({
        id: existing?.id || safeId,
        code: c.caseNo,
        title: c.titleOfCase || existing?.title || c.name || c.caseNo,
        description: existing?.description || ("Auto from Case: " + (c.name||"")),
        category: c.category || existing?.category || "Other",
      });
      count++;
    }
    setResyncMsg(`✅ Synced ${count} case(s) into Serial Numbers.`);
    setTimeout(()=>setResyncMsg(""),4000);
  };

  // ── Merge duplicate cases (e.g. "26/03" and "26/3") ─────────────────
  // This DELETES records, so it's built to be maximally cautious:
  // 1. Nothing is written until the plan is shown and explicitly confirmed.
  // 2. The "keeper" is whichever record in the group has the most filled-in
  //    fields — never picked arbitrarily.
  // 3. Merging only fills BLANK fields on the keeper from the duplicate(s);
  //    it never overwrites a value the keeper already has.
  // 4. Every Expense, Loan, and Work Plan entry pointing at a removed case
  //    number is repointed to the keeper's case number BEFORE that case
  //    and its duplicate Serial Number record are deleted, so nothing goes
  //    orphaned or loses its link.
  const [mergeMsg, setMergeMsg] = useState("");
  const fieldScore = (c) => Object.values(c).filter(v => v !== "" && v !== null && v !== undefined && v !== false).length;
  const findDuplicateCaseGroups = () => {
    const buckets = {};
    cases.forEach(c => {
      if (!c.caseNo) return;
      const key = canonicalKey(c.caseNo);
      if (!buckets[key]) buckets[key] = [];
      buckets[key].push(c);
    });
    return Object.values(buckets).filter(group => group.length > 1);
  };

  const mergeDuplicateCases = () => {
    const groups = findDuplicateCaseGroups();
    if (!groups.length) { confirm("No duplicate case numbers found — nothing to merge.", null); return; }

    const plan = groups.map(group => {
      const sorted = [...group].sort((a,b) => fieldScore(b) - fieldScore(a));
      return { keeper: sorted[0], losers: sorted.slice(1) };
    });

    const linkedCount = (caseNo) =>
      (expenses?.filter(e => canonicalKey(e.serialNo)===canonicalKey(caseNo) || canonicalKey(e.caseNo)===canonicalKey(caseNo)).length||0) +
      (loans?.filter(l => canonicalKey(l.serialNo)===canonicalKey(caseNo)).length||0) +
      (workPlanEntries?.filter(w => canonicalKey(w.caseNo)===canonicalKey(caseNo)).length||0);

    const planText = plan.map(p =>
      `• Keep "${p.keeper.caseNo}" (${p.keeper.titleOfCase||p.keeper.name||"untitled"})\n   Remove: ${p.losers.map(l=>`"${l.caseNo}" (${linkedCount(l.caseNo)} linked record(s) will be repointed)`).join(", ")}`
    ).join("\n");

    confirm(
      `Found ${plan.length} duplicate case number group(s):\n\n${planText}\n\n` +
      `For each group: blank fields on the kept case will be filled in from the duplicate — nothing that's already filled in gets overwritten. ` +
      `Every Expense, Loan, and Work Plan entry pointing at a removed case number gets repointed to the kept one first. ` +
      `Then the duplicate case and its duplicate Serial Number record are permanently deleted.\n\nThis cannot be undone. Continue?`,
      () => executeMergeCases(plan),
      true
    );
  };

  const executeMergeCases = async (plan) => {
    let mergedCount = 0, repointedCount = 0;
    for (const { keeper, losers } of plan) {
      const merged = { ...keeper };
      losers.forEach(loser => {
        Object.keys(loser).forEach(k => {
          if (k === "id") return;
          const kv = merged[k];
          const isBlank = kv === "" || kv === null || kv === undefined || (Array.isArray(kv) && kv.every(x=>!x));
          if (isBlank && loser[k]) merged[k] = loser[k];
        });
      });
      await crud.cases.save(merged);

      for (const loser of losers) {
        for (const e of (expenses||[]).filter(e => canonicalKey(e.serialNo)===canonicalKey(loser.caseNo) || canonicalKey(e.caseNo)===canonicalKey(loser.caseNo))) {
          await crud.expenses.save({ ...e, serialNo: keeper.caseNo });
          repointedCount++;
        }
        for (const l of (loans||[]).filter(l => canonicalKey(l.serialNo)===canonicalKey(loser.caseNo))) {
          await crud.loans.save({ ...l, serialNo: keeper.caseNo });
          repointedCount++;
        }
        for (const w of (workPlanEntries||[]).filter(w => canonicalKey(w.caseNo)===canonicalKey(loser.caseNo))) {
          await crud.workplan.save({ ...w, caseNo: keeper.caseNo });
          repointedCount++;
        }
        await crud.cases.remove(loser.id);
        const loserSerial = serials.find(s => canonicalKey(s.code)===canonicalKey(loser.caseNo));
        if (loserSerial) await crud.serials.remove(loserSerial.id);
        mergedCount++;
      }
    }
    setMergeMsg(`✅ Merged ${mergedCount} duplicate case(s) and repointed ${repointedCount} linked record(s).`);
    setTimeout(()=>setMergeMsg(""),8000);
  };


  // ── Compress image to target size using canvas ────────────────────────────
  // Works for both camera captures and gallery picks on all devices.
  const compressImage = (file) => new Promise((resolve, reject) => {
    const img = new Image();
    const url = URL.createObjectURL(file);
    img.onload = () => {
      const MAX = 1200;
      let { width, height } = img;
      if (width > MAX) { height = Math.round(height * MAX / width); width = MAX; }
      if (height > MAX) { width = Math.round(width * MAX / height); height = MAX; }
      const canvas = document.createElement("canvas");
      canvas.width = width; canvas.height = height;
      canvas.getContext("2d").drawImage(img, 0, 0, width, height);
      URL.revokeObjectURL(url);
      resolve(canvas.toDataURL("image/jpeg", 0.75));
    };
    img.onerror = reject;
    img.src = url;
  });

  const applyImgAutoChecks = (f, field, b64) => {
    const updated = {...f, [field]: b64};
    if (field === "cnicFront" || field === "cnicBack") updated.cnicCopy = true;
    if (field === "photo" || field === "cnicFront" || field === "cnicBack") updated.videosPics = true;
    return updated;
  };

  const crop = useCrop();
  const handleImg = async (field, fileIn) => {
    if (!fileIn) return;
    // crop / turn first (the person can also keep the whole photo or cancel)
    const file = await crop(fileIn, { aspect: field === "photo" ? 0 : 1.586, title: field === "photo" ? "Crop the person's photo" : field === "cnicFront" ? "Crop the CNIC — front" : "Crop the CNIC — back" });
    if (!file) return;
    try {
      let out = await compressImage(file);
      if (Math.round(out.length * 0.75 / 1024) > 800) {
        const img = new Image();
        img.src = out;
        await new Promise(r => { img.onload = r; });
        const canvas = document.createElement("canvas");
        canvas.width = img.width; canvas.height = img.height;
        canvas.getContext("2d").drawImage(img, 0, 0);
        out = canvas.toDataURL("image/jpeg", 0.5);
      }
      setForm(f => applyImgAutoChecks(f, field, out));
      toast(`Photo added — ${Math.round(fileIn.size / 1024).toLocaleString()} KB reduced to ${Math.round(out.length * 0.75 / 1024)} KB`);
    } catch (e) {
      confirm("Could not process this image. Please try a different photo.", null);
    }
  };

  // ── Rotate a stored photo/ID image 90° clockwise, in place ──────────
  // Lets staff fix sideways/upside-down camera shots without re-uploading.
  const rotateImg = async (field) => {
    const src = form[field];
    if (!src) return;
    const img = new Image();
    img.src = src;
    await new Promise((res, rej) => { img.onload = res; img.onerror = rej; });
    const canvas = document.createElement("canvas");
    // Swap width/height since a 90° turn flips the aspect ratio
    canvas.width = img.height; canvas.height = img.width;
    const ctx = canvas.getContext("2d");
    ctx.translate(canvas.width / 2, canvas.height / 2);
    ctx.rotate(Math.PI / 2);
    ctx.drawImage(img, -img.width / 2, -img.height / 2);
    setForm(f => ({ ...f, [field]: canvas.toDataURL("image/jpeg", 0.85) }));
  };

  // ── Auto-check Purchasing when Case No has expense records ────────
  const checkPurchasing = (caseNo) => {
    if (!caseNo || !expenses) return false;
    const key = canonicalKey(caseNo);
    return expenses.some(e => canonicalKey(e.serialNo) === key || canonicalKey(e.caseNo) === key);
  };

  // ── Auto-check Posted when a Facebook/social link is pasted ──────
  const handleFbLinkChange = (val) => {
    const isLink = /https?:\/\//i.test(val);
    setForm(f => ({...f, fbLink: val, posted: isLink ? true : f.posted}));
  };
  const setFact = (i, val) => setForm(f=>{ const facts=[...f.facts]; facts[i]=val; return {...f,facts}; });

  // ── Reactive auto-check: runs whenever caseNo changes (typing, edit, sync) ──
  // This covers all scenarios: new entry, editing existing, or case loaded from WP
  useEffect(() => {
    if (!form.caseNo) return;
    const hasPurchase = checkPurchasing(form.caseNo);
    const wpEntry = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(form.caseNo));
    setForm(f => ({
      ...f,
      purchasing: hasPurchase ? true : f.purchasing,
      videosPics: wpEntry?.photosVideos ? true : f.videosPics,
      totalAmount: f.totalAmount || calcCaseTotal(form.caseNo) || f.totalAmount,
    }));
  }, [form.caseNo, expenses, workPlanEntries]); // eslint-disable-line

  // When a Case No is typed that already exists as a Serial, auto-fill the title
  // so staff don't have to retype something already registered.
  const handleCaseNoChange = (val) => {
    setForm(f => {
      const matchingSerial = serials.find(s => canonicalKey(s.code) === canonicalKey(val));
      const autoTotal = calcCaseTotal(val);
      const hasPurchase = checkPurchasing(val);
      // Also pull name/mobile/description from a matching Work Plan entry
      const wpEntry = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(val));
      return {
        ...f,
        caseNo: val,
        titleOfCase: (matchingSerial && !f.titleOfCase) ? matchingSerial.title : f.titleOfCase,
        category: (matchingSerial?.category && !f.category) ? matchingSerial.category : f.category,
        name: (wpEntry?.name && !f.name) ? wpEntry.name : f.name,
        mobile: (wpEntry?.mobile && !f.mobile) ? wpEntry.mobile : f.mobile,
        whatDone: (wpEntry?.description && !f.whatDone) ? wpEntry.description : f.whatDone,
        focalPersonName: (wpEntry?.reference && !f.focalPersonName) ? wpEntry.reference : f.focalPersonName,
        totalAmount: autoTotal || f.totalAmount,
        purchasing: hasPurchase || f.purchasing,
        videosPics: (wpEntry?.photosVideos) || f.videosPics,
      };
    });
  };

  const save = async () => {
    if (saving) return;
    if (!form.caseNo?.trim()) return confirm("Case No / Serial No is required.", null);
    if (form.caseNo !== form.caseNo.trim()) setForm(f => ({ ...f, caseNo: f.caseNo.trim() }));
    const caseNo = form.caseNo.trim();

    // Block duplicates — same Case No already used by a DIFFERENT case.
    // Runs on both Add and Update (excluding the case being edited itself),
    // so renaming a Case No to one that's already taken is caught too.
    const dup = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(caseNo) && c.id !== editing);
    if (dup) return confirm(`Case No "${caseNo}" is already used in Cases (${dup.titleOfCase||dup.name||"untitled"}). Each Case/Serial No should be used once. Edit that case instead, or choose a different number.`, null);

    // Informational warning about Work Plan status — does NOT block save
    if (!editing) {
      const wpOwner = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(caseNo));
      if (wpOwner && wpOwner.verification !== "Accepted") {
        confirm(`Note: "${caseNo}" exists in Work Plan but hasn't been marked Accepted yet (current: ${wpOwner.verification}). Saving here is fine — consider accepting it in Work Plan too so both stay in sync.`, null);
      }
    }

    setSaving(true);
    try {
      // Save the case — Category defaults to "Other" if left blank
      const formToSave = { ...form, caseNo, category: form.category?.trim() || "Other" };
      await crud.cases.save(formToSave);

      // ── Keep the matching Work Plan entry in step (FB link, name, mobile, address, ticks) ──
      const wpLinked = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(caseNo));
      if (wpLinked && crud?.workplan) {
        const prevCase = editing ? cases.find(c => c.id === editing) : null;
        const wpPatch = syncPatch(formToSave, prevCase, wpLinked, false);
        if (Object.keys(wpPatch).length) await crud.workplan.save({ ...wpLinked, ...wpPatch });
      }

      // ── Auto-sync Case No + Title into Serial Numbers ──────────────────
      // Uses a deterministic Firestore doc ID (sanitized caseNo) so saving
      // the same case repeatedly always writes to the same Serial document —
      // no duplicates, no race conditions with stale state.
      if (caseNo && crud?.serials) {
        const safeId = "case_" + caseNo.replace(/[^a-zA-Z0-9_-]/g, "_");

        // If the Case No was changed during an edit, reuse (rename) the OLD
        // auto-managed serial instead of leaving it orphaned and creating a
        // second one. We only touch it if it's clearly auto-managed (its doc
        // ID matches the deterministic pattern from the old Case No) — a
        // manually-created Serial Number that happens to share the old code
        // is left untouched.
        const caseNoChanged = editing && editingOrigCaseNo && editingOrigCaseNo !== caseNo;
        let existing = serials.find(s => canonicalKey(s.code) === canonicalKey(caseNo));
        if (caseNoChanged && !existing) {
          const oldSafeId = "case_" + editingOrigCaseNo.replace(/[^a-zA-Z0-9_-]/g, "_");
          const oldAutoSerial = serials.find(s => s.id === oldSafeId);
          if (oldAutoSerial) existing = oldAutoSerial;
        }

        const serialData = {
          id: existing?.id || safeId,
          code: caseNo,
          title: form.titleOfCase || (existing?.title) || form.name || caseNo,
          description: existing?.description || ("Auto from Case: " + (form.name||"")),
          category: form.category || existing?.category || "Other",
        };
        await crud.serials.save(serialData);
      }
    } finally {
      setSaving(false);
    }

    setForm(BLANK); setEditing(null); setEditingOrigCaseNo(null);
  };
  const del  = (id) => confirm("Delete this case?", ()=>crud.cases.remove(id), true);
  const edit = (c) => {
    const loaded = {...BLANK, ...c, caseNo: c.caseNo||c.serialNo||"", facts: c.facts||["","","","","","","",""]};
    // Run auto-checks immediately on load
    const hasPurchase = checkPurchasing(loaded.caseNo);
    const wpEntry = workPlanEntries?.find(e => canonicalKey(e.caseNo) === canonicalKey(loaded.caseNo));
    loaded.purchasing = loaded.purchasing || hasPurchase;
    loaded.videosPics = loaded.videosPics || !!wpEntry?.photosVideos;
    loaded.cnicCopy   = loaded.cnicCopy   || !!(loaded.cnicFront || loaded.cnicBack);
    loaded.posted     = loaded.posted     || /https?:\/\//i.test(loaded.fbLink||"");
    const autoTotal   = calcCaseTotal(loaded.caseNo);
    if (autoTotal && !loaded.totalAmount) loaded.totalAmount = autoTotal;
    setForm(loaded);
    setEditing(c.id);
    setEditingOrigCaseNo(loaded.caseNo);
    setView(null);
  };

  // ── Natural sort by Case No — same logic as Serial Numbers ──────────────
  // Pads numbers inside the code to a fixed width before comparing as text,
  // so "26/1" < "26/2" < "26/10" (not 26/1, 26/10, 26/2), and codes like
  // "Sp01", "Sp02"... / "Um01", "Um02"... each sort correctly within their
  // own group instead of mixing alphabetically.
  const naturalKey = (code) => (code || "").toLowerCase().replace(/\d+/g, (m) => m.padStart(10, "0"));
  const naturalSort = (a, b) => naturalKey(a.caseNo).localeCompare(naturalKey(b.caseNo));

  const filtered = cases.filter(c=>{
    const s=search.toLowerCase();
    return !s||c.caseNo?.toLowerCase().includes(s)||c.name?.toLowerCase().includes(s)||c.cnic?.toLowerCase().includes(s)||(s.replace(/\D/g,"").length>=4&&String(c.cnic||"").replace(/\D/g,"").includes(s.replace(/\D/g,"")))||c.tehsil?.toLowerCase().includes(s)||c.district?.toLowerCase().includes(s)||c.titleOfCase?.toLowerCase().includes(s)||c.focalPersonName?.toLowerCase().includes(s)||c.category?.toLowerCase().includes(s)||(search && canonicalKey(c.caseNo)===canonicalKey(search));
  }).sort(naturalSort);

  const printCase = (c) => showPreview(initialFormHTML({ ...c, dateOfCompletion: calcCaseCompletionDate(c.caseNo) }));

  // ── Print by Status (item 6) — Pending / Completed / Rejected each
  // generate their own report. "Pending" = anything not Closed or Rejected
  // (matches how Active Cases is counted on the Dashboard); "Completed"
  // maps to the existing "Closed" status so nothing in the data model
  // changes; "Rejected" is the new status added above. ──
  const printCasesByStatus = (statusFilter) => {
    const match = (c) => {
      if (statusFilter === "Completed") return c.status === "Closed";
      if (statusFilter === "Rejected") return c.status === "Rejected";
      return c.status !== "Closed" && c.status !== "Rejected"; // Pending
    };
    const rows = cases.filter(match).sort(naturalSort);
    if (!rows.length) return confirm(`No ${statusFilter.toLowerCase()} cases found.`, null);
    showPreview(tableHTML(
      `Cases — ${statusFilter}`,
      ["Case No", "Title", "Name", "Mobile", "Category", "Date of Completion", "Total Amount"],
      rows.map(c => [c.caseNo, c.titleOfCase, c.name||"—", c.mobile||"—", c.category||"—", fmtDate(calcCaseCompletionDate(c.caseNo))||"—", fmt(c.totalAmount||calcCaseTotal(c.caseNo)||0)]),
      ["", "", "", "", "", "Total", fmt(rows.reduce((a,c)=>a+toNum(c.totalAmount||calcCaseTotal(c.caseNo)),0))]
    ));
  };

  if (view) return <CaseDetail c={view} completionDate={calcCaseCompletionDate(view.caseNo)} onBack={()=>setView(null)} onEdit={()=>edit(view)} onPrint={printCase} />;

  const ImgUpload = ({ field, label, value }) => (
    <div style={{ marginBottom:8 }}>
      <label style={lbl}>{label}</label>
      {value
        ? <div style={{ position:"relative" }}>
            <img src={value} alt={form.caseNo ? photoFileName(form.caseNo, field) : label} title={form.caseNo ? photoFileName(form.caseNo, field) : label} style={{ width:"100%", maxHeight:110, objectFit:"cover", borderRadius:6, border:"1px solid #ddd" }} />
            {form.caseNo && <button onClick={()=>downloadDataUrl(value, photoFileName(form.caseNo, field))} title={"Download as " + photoFileName(form.caseNo, field)} style={{ position:"absolute",top:2,right:46,background:"rgba(0,0,0,0.5)",color:"white",border:"none",borderRadius:4,cursor:"pointer",fontSize:11,padding:"1px 6px" }}>⬇</button>}
            <div style={{ position:"absolute", bottom:2, right:28, background:"rgba(0,0,0,0.5)", color:"white", fontSize:9, borderRadius:4, padding:"1px 4px" }}>
              {Math.round(value.length * 0.75 / 1024)}KB
            </div>
            <button onClick={()=>setForm(f=>({...f,[field]:""}))} style={{ position:"absolute",top:2,right:2,background:"#D32F2F",color:"white",border:"none",borderRadius:4,cursor:"pointer",fontSize:10,padding:"1px 5px" }}>✕</button>
            <button onClick={()=>rotateImg(field)} title="Rotate 90°" style={{ position:"absolute",top:2,right:24,background:"rgba(0,0,0,0.5)",color:"white",border:"none",borderRadius:4,cursor:"pointer",fontSize:11,padding:"1px 6px" }}>↻</button>
            <label style={{ position:"absolute", bottom:2, left:2, background:"rgba(0,0,0,0.5)", color:"white", fontSize:9, borderRadius:4, padding:"2px 6px", cursor:"pointer" }}>
              📷 Replace
              <input type="file" accept="image/*" style={{ display:"none" }} onChange={e=>handleImg(field,e.target.files[0])} />
            </label>
          </div>
        : <label style={{ display:"block",border:"2px dashed #ccc",borderRadius:8,padding:"10px",textAlign:"center",cursor:"pointer",fontSize:12,color:"#888",background:"#fafafa" }}>
            <div style={{ fontSize:20, marginBottom:4 }}>📷</div>
            <div style={{ fontWeight:"bold", marginBottom:2 }}>{label}</div>
            <div style={{ fontSize:10, color: "#667480" }}>Tap to open Camera or Gallery</div>
            <input type="file" accept="image/*" style={{ display:"none" }} onChange={e=>handleImg(field,e.target.files[0])} />
          </label>
      }
    </div>
  );

  return (
    <div>
      <PageHeader title="Cases" sub="Ray of Hope Initial Form" />
      <div className="roh-split" style={{ display:"grid", gridTemplateColumns:"360px 1fr", gap:20 }}>

        {/* ── Form (matches your paper form) ── */}
        <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", maxHeight:"90vh", overflowY:"auto" }}>
          <h3 style={{ margin:"0 0 12px", color:"#1565C0", fontSize:14, borderBottom:"2px solid #1565C0", paddingBottom:8 }}>
            {editing?"Edit Case":"New Case — Initial Form"}
          </h3>

          {/* Case No — single field, user types freely e.g. 26/1, Um01, 25/109 */}
          <label style={lbl}>Case No / Serial No</label>
          <input style={inp} value={form.caseNo} onChange={e=>handleCaseNoChange(e.target.value)} placeholder="e.g. 26/1 or Um01 or 25/109" />
          {form.caseNo && (() => {
            const matchSerial = serials.find(s => canonicalKey(s.code) === canonicalKey(form.caseNo));
            const matchWP = workPlanEntries.find(e => canonicalKey(e.caseNo) === canonicalKey(form.caseNo));
            const matchCase = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(form.caseNo) && c.id !== editing);
            if (matchCase) return <div style={{ fontSize:11, color:"#c62828", marginTop:-4, marginBottom:8 }}>⚠ Already used in Cases — choose another number or edit that case</div>;
            if (!editing && matchSerial) return <div style={{ fontSize:11, color:"#2e7d32", marginTop:-4, marginBottom:8 }}>✓ Matches Serial "{matchSerial.title}" — title auto-filled</div>;
            if (!editing && matchWP) return <div style={{ fontSize:11, color:"#1565C0", marginTop:-4, marginBottom:8 }}>📅 Also exists in Work Plan ({matchWP.verification})</div>;
            return null;
          })()}

          {/* Checkboxes — several auto-check based on data entered */}
          <div style={{ display:"flex", gap:10, marginBottom:10, flexWrap:"wrap" }}>
            {[
              ["cnicCopy",  "CNIC Copy",    "Auto-checks when CNIC photos are added"],
              ["purchasing","Purchasing",    "Auto-checks when expenses exist for this Case No"],
              ["videosPics","Videos/Pics",   "Auto-checks when photos are uploaded / synced from Work Plan"],
              ["posted",    "Posted",        "Auto-checks when a social media link is pasted"],
            ].map(([k,l,hint])=>(
              <label key={k} style={{ display:"flex", alignItems:"center", gap:5, fontSize:12, cursor:"pointer" }} title={hint}>
                <input type="checkbox" checked={!!form[k]} onChange={e=>setForm({...form,[k]:e.target.checked})} />
                {l} {form[k] && <span style={{ fontSize:9, background:"#e8f5e9", color:"#2e7d32", borderRadius:8, padding:"1px 5px" }}>✓ auto</span>}
              </label>
            ))}
          </div>
          {/* Facebook / Social Media link — auto-checks Posted when a URL is entered */}
          <label style={lbl}>Facebook / Social Media Link <span style={{ color: "#667480", fontWeight:"normal" }}>(auto-checks Posted)</span></label>
          <input style={inp} value={form.fbLink||""} onChange={e=>handleFbLinkChange(e.target.value)} placeholder="https://facebook.com/..." />


          <label style={lbl}>Title of the Case</label>
          <input style={inp} value={form.titleOfCase} onChange={e=>setForm({...form,titleOfCase:e.target.value})} placeholder="Main title" />

          <label style={lbl}>What Has Been Done?</label>
          <textarea style={{ ...inp, height:55, resize:"vertical" }} value={form.whatDone} onChange={e=>setForm({...form,whatDone:e.target.value})} />

          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
            <div><label style={lbl}>Category</label><input style={inp} value={form.category} onChange={e=>setForm({...form,category:e.target.value})} /></div>
            <div><label style={lbl}>Name</label><input style={inp} value={form.name} onChange={e=>setForm({...form,name:e.target.value})} /></div>
            <div>
              <label style={lbl}>Date of Completion <span style={{ fontWeight:"normal", color: "#667480" }}>(auto — latest expense date)</span></label>
              <input style={{ ...inp, background:"#f5f5f5", color:"#666" }} value={fmtDate(calcCaseCompletionDate(form.caseNo)) || "— no expenses yet —"} readOnly disabled />
            </div>
            <div><label style={lbl}>Mobile No</label><input style={inp} value={form.mobile} onChange={e=>setForm({...form,mobile:e.target.value})} placeholder="03xx-xxxxxxx" /></div>
            <div><label style={lbl}>Address</label><input style={inp} value={form.address} onChange={e=>setForm({...form,address:e.target.value})} placeholder="Home/business address" /></div>
            <div>
              <label style={lbl}>CNIC No</label>
              <input style={inp} inputMode="numeric" value={form.cnic||""} onChange={e=>setForm({...form,cnic:formatCnic(e.target.value)})} placeholder="35202-1234567-1" />
              {(() => {
                const k = String(form.cnic||"").replace(/\D/g,"");
                if (!k) return null;
                if (k.length !== 13) return <div style={{ fontSize:11, color:"#e65100", marginTop:-4, marginBottom:6 }}>CNIC has 13 digits ({k.length} entered)</div>;
                const other = cases.find(x => x.id !== form.id && String(x.cnic||"").replace(/\D/g,"") === k);
                const loan = (loans||[]).find(l => String(l.cnic||"").replace(/\D/g,"") === k);
                return (other || loan) ? <div style={{ fontSize:11, color:"#c62828", marginTop:-4, marginBottom:6 }}>⚠ This CNIC is already on {other ? `case ${other.caseNo||"—"} (${other.name||"—"})` : ""}{other && loan ? " and " : ""}{loan ? `loan no. ${loan.serialNo||"—"} (${loan.borrowerName||"—"})` : ""}</div> : null;
              })()}
            </div>
            <div><label style={lbl}>Tehsil</label><input style={inp} value={form.tehsil||""} onChange={e=>setForm({...form,tehsil:e.target.value})} placeholder="e.g. Model Town" /></div>
            <div><label style={lbl}>District</label><input style={inp} value={form.district||""} onChange={e=>setForm({...form,district:e.target.value})} placeholder="e.g. Lahore" /></div>
            <div><label style={lbl}>Loan</label><input style={inp} value={form.loan} onChange={e=>setForm({...form,loan:e.target.value})} /></div>
            <div><label style={lbl}>Sponsored Amount</label><input style={inp} value={form.sponsoredAmount} onChange={e=>setForm({...form,sponsoredAmount:e.target.value})} /></div>
          </div>

          <div style={{ borderTop:"1px solid #eee", marginTop:4, paddingTop:8 }}>
            <div style={{ fontSize:11, fontWeight:"bold", color:"#555", marginBottom:6 }}>Focal Person</div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
              <div><label style={lbl}>Name</label><input style={inp} value={form.focalPersonName} onChange={e=>setForm({...form,focalPersonName:e.target.value})} /></div>
              <div><label style={lbl}>Mobile</label><input style={inp} value={form.focalPersonMobile} onChange={e=>setForm({...form,focalPersonMobile:e.target.value})} /></div>
            </div>
          </div>

          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8, marginTop:4 }}>
            <div><label style={lbl}>Verified By</label><input style={inp} value={form.verifiedBy} onChange={e=>setForm({...form,verifiedBy:e.target.value})} /></div>
            <div><label style={lbl}>Sponsored By</label><input style={inp} value={form.sponsoredBy} onChange={e=>setForm({...form,sponsoredBy:e.target.value})} /></div>
          </div>

          {/* Important Facts */}
          <div style={{ borderTop:"1px solid #eee", marginTop:8, paddingTop:8 }}>
            <div style={{ fontSize:11, fontWeight:"bold", color:"#555", marginBottom:6 }}>Important Facts</div>
            {form.facts.map((f,i)=>(
              <div key={i} style={{ display:"flex", alignItems:"center", gap:6, marginBottom:5 }}>
                <span style={{ fontSize:11, color:"#888", minWidth:14 }}>{i+1}.</span>
                <input style={{ ...inp, margin:0, flex:1 }} value={f} onChange={e=>setFact(i,e.target.value)} placeholder={`Fact ${i+1}`} />
              </div>
            ))}
          </div>

          <div style={{ marginTop:8 }}>
            <label style={lbl}>Total Amount Used (Rs.)
              {form.caseNo && calcCaseTotal(form.caseNo) && (
                <span style={{ marginLeft:8, fontSize:10, color:"#1565C0", fontWeight:"normal" }}>
                  (Auto from expenses: {fmt(calcCaseTotal(form.caseNo))})
                </span>
              )}
            </label>
            <input type="number" style={inp} value={form.totalAmount} onChange={e=>setForm({...form,totalAmount:e.target.value})} />
          </div>

          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
            <div><label style={lbl}>Status</label>
              <select style={inp} value={form.status} onChange={e=>setForm({...form,status:e.target.value})}>
                {["Active","In Progress","Closed","On Hold","Rejected"].map(s=><option key={s}>{s}</option>)}
              </select>
            </div>
            <div><label style={lbl}>Assigned To</label><input style={inp} value={form.assignedTo} onChange={e=>setForm({...form,assignedTo:e.target.value})} /></div>
          </div>

          {/* Photos */}
          <div style={{ borderTop:"1px solid #eee", marginTop:8, paddingTop:8 }}>
            <div style={{ fontSize:11, fontWeight:"bold", color:"#1565C0", marginBottom:6 }}>📸 Photos</div>
            <ImgUpload field="photo"     label="Person Photo"  value={form.photo} />
            <ImgUpload field="cnicFront" label="CNIC Front"    value={form.cnicFront} />
            <ImgUpload field="cnicBack"  label="CNIC Back"     value={form.cnicBack} />
          </div>

          <div style={{ display:"flex", gap:8, marginTop:10 }}>
            <button onClick={save} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing?"Update":"Save Case")}</button>
            {editing && <button onClick={()=>{setForm(BLANK);setEditing(null);setEditingOrigCaseNo(null);}} style={btnSec}>Cancel</button>}
          </div>
        </div>

        {/* ── Table ── */}
        <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display:"flex", gap:8, marginBottom:12, flexWrap:"wrap" }}>
            <input style={{ ...inp, flex:1, margin:0 }} placeholder="Search case no, name, title..." value={search} onChange={e=>setSearch(e.target.value)} />
            <select onChange={(ev)=>{
              const v=ev.target.value; ev.target.value="";
              if (v==="sync") syncExpenseTotals();
              else if (v==="resync") resyncAllSerials();
              else if (v==="merge") mergeDuplicateCases();
            }} defaultValue="" style={{ ...inp, margin:0, width:170 }}>
              <option value="" disabled>🛠 Tools...</option>
              <option value="sync">Sync Expense Totals</option>
              <option value="resync">Resync All → Serial Numbers</option>
              <option value="merge">Merge Duplicate Cases</option>
            </select>
            <select onChange={(ev)=>{
              const v=ev.target.value; ev.target.value="";
              if (v==="all") {
                if (!filtered.length) return;
                const allHTML = filtered.map(c=>initialFormHTML({ ...c, dateOfCompletion: calcCaseCompletionDate(c.caseNo) })).join('<div style="page-break-after:always"></div>');
                showPreview(allHTML);
              } else if (v) printCasesByStatus(v);
            }} defaultValue="" style={{ ...inp, margin:0, width:170 }}>
              <option value="" disabled>🖨 Print...</option>
              <option value="all">All Forms (current view)</option>
              <option value="Pending">Pending Only</option>
              <option value="Completed">Completed Only</option>
              <option value="Rejected">Rejected Only</option>
            </select>
            {syncMsg && <span style={{ fontSize:11, color:"#1565C0", padding:"4px 8px", background:"#e3f2fd", borderRadius:6 }}>{syncMsg}</span>}
            {resyncMsg && <span style={{ fontSize:11, color:"#2e7d32", padding:"4px 8px", background:"#e8f5e9", borderRadius:6 }}>{resyncMsg}</span>}
            {mergeMsg && <span style={{ fontSize:11, color:"#c62828", padding:"4px 8px", background:"#ffebee", borderRadius:6 }}>{mergeMsg}</span>}
            <button onClick={()=>downloadCSV([["Case No","Title","What Done","Category","Name","Mobile","Address","CNIC","Tehsil","District","Focal Person","Status","Total Amount"],...filtered.map(c=>[c.caseNo,c.titleOfCase,c.whatDone,c.category,c.name,c.mobile,c.address,c.cnic||"",c.tehsil||"",c.district||"",c.focalPersonName,c.status,c.totalAmount])],"cases.csv")} style={{ ...btnSec, margin:0 }}>📊 CSV</button>
            <ExcelImportButton
              moduleTitle="Cases"
              collectionName="cases"
              columns={[
                { key: "caseNo", label: "Case No", required: true, type: "text", note: "Unique case/serial number. Used to detect duplicates." },
                { key: "titleOfCase", label: "Title", required: true, type: "text", note: "Title of the case" },
                { key: "whatDone", label: "What Done", required: false, type: "text", note: "Brief description of assistance provided" },
                { key: "category", label: "Category", required: false, type: "text", note: "Case category" },
                { key: "name", label: "Name", required: false, type: "text", note: "Beneficiary name" },
                { key: "mobile", label: "Mobile", required: false, type: "text", note: "Beneficiary mobile number" },
                { key: "address", label: "Address", required: false, type: "text", note: "Home/business address" },
                { key: "cnic", label: "CNIC", required: false, type: "text", note: "13 digits, e.g. 35202-1234567-1" },
                { key: "tehsil", label: "Tehsil", required: false, type: "text", note: "Tehsil" },
                { key: "district", label: "District", required: false, type: "text", note: "District" },
                { key: "focalPersonName", label: "Focal Person", required: false, type: "text", note: "Staff/volunteer handling this case" },
                { key: "status", label: "Status", required: false, type: "text", note: "e.g. Active, Closed, Rejected, Pending" },
                { key: "totalAmount", label: "Total Amount", required: false, type: "number", note: "Numeric value only, no currency symbols or commas" },
              ]}
              uniqueKeys={["caseNo"]}
              existingList={cases}
              demoRows={[
                { caseNo: "26/1", titleOfCase: "Sample Family Support Case", whatDone: "Provided school fees", category: "Education", name: "Muhammad Ali", mobile: "03001234567", address: "Lahore", focalPersonName: "Sana Malik", status: "Active", totalAmount: "5000" },
                { caseNo: "26/2", titleOfCase: "Medical Aid Case", whatDone: "Covered surgery cost", category: "Medical", name: "Fatima Bibi", mobile: "03007654321", address: "Karachi", focalPersonName: "Sana Malik", status: "Closed", totalAmount: "15000" },
              ]}
              afterImport={async (importedCases) => {
                // Same auto-sync as manually adding a case (see save() above):
                // every imported case gets — or updates — a matching Serial
                // Number record, using a deterministic doc ID so re-imports
                // never create duplicate serials.
                const withCaseNo = importedCases.filter((c) => c.caseNo);
                if (!withCaseNo.length) return;
                const BATCH_SIZE = 400;
                for (let i = 0; i < withCaseNo.length; i += BATCH_SIZE) {
                  const batch = writeBatch(db);
                  withCaseNo.slice(i, i + BATCH_SIZE).forEach((c) => {
                    const existing = serials.find((s) => canonicalKey(s.code) === canonicalKey(c.caseNo));
                    const safeId = existing?.id || ("case_" + c.caseNo.replace(/[^a-zA-Z0-9_-]/g, "_"));
                    const ref = doc(db, "serials", safeId);
                    batch.set(ref, {
                      code: c.caseNo,
                      title: c.titleOfCase || existing?.title || c.name || c.caseNo,
                      description: existing?.description || ("Auto from Case: " + (c.name || "")),
                      category: c.category || existing?.category || "Other",
                    }, { merge: true });
                  });
                  await batch.commit();
                }
              }}
              buildRecord={(record) => ({
                ...record,
                category: record.category || "Other",
                date: today(), dateOfCompletion: "", loan: "N/A", sponsoredAmount: "N/A",
                focalPersonMobile: "", verifiedBy: "", sponsoredBy: "",
                facts: ["","","","","","","",""],
                cnicCopy:false, purchasing:false, videosPics:false, posted:false,
                status: record.status || "Active", assignedTo: "",
                photo:"", cnicFront:"", cnicBack:"", fbLink:"",
              })}
            />
          </div>
          <table style={{ width:"100%", fontSize:12, borderCollapse:"collapse" }}>
            <thead><tr style={{ background:"#fff3e0" }}>
              {["Photo","Case No","Title of Case","Focal Person","Category","Status","Actions"].map(h=><th key={h} style={th}>{h}</th>)}
            </tr></thead>
            <tbody>{filtered.map(c=>(
              <tr key={c.id} style={{ borderBottom:"1px solid #eee" }}>
                <td style={td}>
                  {c.photo
                    ? <img src={c.photo} alt="photo" style={{ width:32,height:32,borderRadius:"50%",objectFit:"cover",border:"2px solid #1565C0" }} />
                    : <div style={{ width:32,height:32,borderRadius:"50%",background:"#e3f2fd",display:"flex",alignItems:"center",justifyContent:"center",fontSize:14 }}>👤</div>}
                </td>
                <td style={{ ...td, fontWeight:"bold", color:"#D32F2F" }}>{c.caseNo||"—"} {c.workPlanLinked && <span title="Auto-synced from Work Plan" style={{ fontSize:11 }}>📅</span>}</td>
                <td style={td}><button onClick={()=>setView(c)} style={{ background:"none",border:"none",cursor:"pointer",color:"#1565C0",fontFamily: FONT,fontSize:12,textDecoration:"underline",padding:0 }}>{c.titleOfCase||"—"}</button></td>
                <td style={td}>{c.focalPersonName||"—"}</td>
                <td style={td}><span style={{ ...badge, background:"#fff3e0", color:"#e65100" }}>{c.category||"—"}</span></td>
                <td style={td}><span style={{ ...badge, background:c.status==="Closed"?"#eee":"#e8f5e9", color:c.status==="Closed"?"#666":"#2e7d32" }}>{c.status}</span></td>
                <td style={td}>
                  <button onClick={()=>edit(c)} style={btnSm}>Edit</button>
                  <button onClick={()=>printCase(c)} style={{ ...btnSm,background:"#e3f2fd",color:"#1565C0" }}>🖨</button>
                  <button onClick={()=>del(c.id)} style={{ ...btnSm,background:"#ffebee",color:"#c62828" }}>Del</button>
                </td>
              </tr>
            ))}{!filtered.length&&<tr><td colSpan={7} style={{ padding: 0 }}><Empty text="No cases found" hint="Add one with the form, or clear the search and filters." /></td></tr>}</tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ── Case Detail view ──────────────────────────────────────────────────────────
function CaseDetail({ c, completionDate, onBack, onEdit, onPrint }) {
  return (
    <div>
      <div style={{ display:"flex", gap:10, marginBottom:20, alignItems:"center" }}>
        <button onClick={onBack} style={btnSec}>← Back</button>
        <button onClick={onEdit} style={btnPrimary}>Edit</button>
        <button onClick={()=>onPrint(c)} style={btnSec}>🖨 Print Initial Form</button>
        <h2 style={{ margin:0, color:"#1565C0", flex:1, fontSize:18 }}>Case Detail</h2>
      </div>
      <div style={{ background:"white", borderRadius:12, padding:28, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", maxWidth:780 }}>
        {/* Header */}
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", borderBottom:"2px solid #1565C0", paddingBottom:14, marginBottom:18 }}>
          <div style={{ display:"flex", alignItems:"center", gap:14 }}>
            <Logo size={48} />
            <div>
              <div style={{ fontWeight:"bold", fontSize:17, color:"#1565C0" }}>Ray of Hope</div>
              <div style={{ fontSize:12, color:"#666" }}>Initial Form</div>
            </div>
          </div>
          <div style={{ display:"flex", alignItems:"center", gap:12 }}>
            {c.photo && <a href={c.photo} download={photoFileName(c.caseNo, "photo")} title={"Download " + photoFileName(c.caseNo, "photo")}><img src={c.photo} alt={photoFileName(c.caseNo, "photo")} style={{ width:58,height:58,borderRadius:"50%",objectFit:"cover",border:"3px solid #1565C0" }} /></a>}
            <div style={{ textAlign:"right" }}>
              <div style={{ fontSize:22, fontWeight:"bold", color:"#D32F2F" }}>{c.caseNo||"—"}</div>
              <div style={{ display:"flex", gap:6, marginTop:4, flexWrap:"wrap", justifyContent:"flex-end" }}>
                {[["cnicCopy","CNIC"],["purchasing","Purchasing"],["videosPics","Videos/Pics"],["posted","Posted"]].map(([k,l])=>(
                  <span key={k} style={{ ...badge, background:c[k]?"#e8f5e9":"#eee", color:c[k]?"#2e7d32":"#aaa", fontSize:10 }}>{c[k]?"✓":""} {l}</span>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* Main fields grid */}
        <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13, marginBottom:14 }}>
          <tbody>
            {[
              ["Title of the Case", c.titleOfCase, "What Has Been Done?", c.whatDone],
              ["Category", c.category, "Name", c.name],
              ["Mobile No", c.mobile, "Address", c.address || "—"],
              ["CNIC No", c.cnic || "—", "Tehsil / District", [c.tehsil, c.district].filter(Boolean).join(" / ") || "—"],
              ["Date of Completion", fmtDate(completionDate) || "— no expenses yet —", "Loan", c.loan||"N/A"],
              ["Sponsored Amount", c.sponsoredAmount||"N/A", "", ""],
            ].map((row,i)=>(
              <tr key={i} style={{ borderBottom:"1px solid #eee" }}>
                <td style={{ padding:"7px 10px", color:"#888", fontSize:11, width:"18%", background:"#fafafa" }}>{row[0]}</td>
                <td style={{ padding:"7px 10px", fontWeight:"bold", width:"32%" }}>{row[1]||"—"}</td>
                <td style={{ padding:"7px 10px", color:"#888", fontSize:11, width:"18%", background:"#fafafa" }}>{row[2]}</td>
                <td style={{ padding:"7px 10px", fontWeight:"bold", width:"32%" }}>{row[3]||"—"}</td>
              </tr>
            ))}
            <tr style={{ borderBottom:"1px solid #eee" }}>
              <td style={{ padding:"7px 10px", color:"#888", fontSize:11, background:"#fafafa" }}>Focal Person</td>
              <td style={{ padding:"7px 10px", fontWeight:"bold" }}>{c.focalPersonName||"—"}</td>
              <td style={{ padding:"7px 10px", color:"#888", fontSize:11, background:"#fafafa" }}>Mobile</td>
              <td style={{ padding:"7px 10px", fontWeight:"bold" }}>{c.focalPersonMobile||"—"}</td>
            </tr>
            <tr style={{ borderBottom:"1px solid #eee" }}>
              <td style={{ padding:"7px 10px", color:"#888", fontSize:11, background:"#fafafa" }}>Verified By</td>
              <td style={{ padding:"7px 10px", fontWeight:"bold" }}>{c.verifiedBy||"—"}</td>
              <td style={{ padding:"7px 10px", color:"#888", fontSize:11, background:"#fafafa" }}>Sponsored By</td>
              <td style={{ padding:"7px 10px", fontWeight:"bold" }}>{c.sponsoredBy||"—"}</td>
            </tr>
          </tbody>
        </table>

        {/* Important Facts */}
        {c.facts?.some(f=>f) && (
          <div style={{ marginBottom:14 }}>
            <div style={{ fontWeight:"bold", fontSize:13, marginBottom:8, color:"#333" }}>Important Facts:</div>
            <table style={{ width:"100%", borderCollapse:"collapse", border:"1px solid #ddd" }}>
              <tbody>{(c.facts||[]).map((f,i)=>(
                <tr key={i} style={{ borderBottom:"1px solid #eee" }}>
                  <td style={{ padding:"6px 10px", color:"#888", fontSize:11, width:28, textAlign:"right", background:"#fafafa", borderRight:"1px solid #eee" }}>{i+1}</td>
                  <td style={{ padding:"6px 10px", fontSize:13 }}>{f||""}</td>
                </tr>
              ))}</tbody>
            </table>
          </div>
        )}

        {/* Totals + signatures */}
        <div style={{ marginBottom:20 }}>
          <div style={{ background:"#f9f9f9", borderRadius:8, padding:12 }}>
            <div style={{ fontSize:11, color:"#888" }}>Total Amount Used</div>
            <div style={{ fontWeight:"bold", fontSize:18, color:"#c62828", marginTop:4 }}>{c.totalAmount ? fmt(c.totalAmount) : "—"}</div>
          </div>
        </div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:20 }}>
          <div style={{ borderTop:"2px solid #333", paddingTop:6, fontSize:12, color:"#555" }}>Assistant Director<br/>Ray of Hope Foundation</div>
          <div style={{ borderTop:"2px solid #333", paddingTop:6, fontSize:12, color:"#555", textAlign:"right" }}>Deputy Director<br/>Ray of Hope Foundation</div>
        </div>

        {/* CNIC photos */}
        {(c.cnicFront||c.cnicBack) && (
          <div style={{ borderTop:"1px solid #eee", marginTop:16, paddingTop:14 }}>
            <div style={{ fontSize:12, fontWeight:"bold", color:"#555", marginBottom:10 }}>🪪 CNIC / ID Card</div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              {c.cnicFront && <div><div style={{ fontSize:11, color:"#888", marginBottom:4 }}>Front · <a href={c.cnicFront} download={photoFileName(c.caseNo, "cnicFront")} style={{ color:"#1565C0" }}>⬇ {photoFileName(c.caseNo, "cnicFront")}</a></div><img src={c.cnicFront} alt={photoFileName(c.caseNo, "cnicFront")} style={{ width:"100%", borderRadius:8, border:"1px solid #ddd" }} /></div>}
              {c.cnicBack  && <div><div style={{ fontSize:11, color:"#888", marginBottom:4 }}>Back · <a href={c.cnicBack} download={photoFileName(c.caseNo, "cnicBack")} style={{ color:"#1565C0" }}>⬇ {photoFileName(c.caseNo, "cnicBack")}</a></div><img src={c.cnicBack} alt={photoFileName(c.caseNo, "cnicBack")} style={{ width:"100%", borderRadius:8, border:"1px solid #ddd" }} /></div>}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ── Initial Form Print HTML (matches your paper form exactly) ────────────────
function initialFormHTML(c) {
  const facts = (c.facts||[]);
  const chk = (v) => v ? "☑" : "☐";
  const imgTag = (src,label) => src?`<div style="text-align:center;margin-bottom:8px"><div style="font-size:10px;color:#888;margin-bottom:4px;font-weight:bold">${label}</div><img src="${src}" style="max-width:100%;max-height:160px;object-fit:contain;border:1px solid #ccc;border-radius:4px"/></div>`:"";
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Initial Form — ${c.caseNo||c.titleOfCase||"Case"}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box;margin:0;padding:0}
body{font-family:"Jameel Noori Nastaleeq",Arial,sans-serif;color:#111;font-size:11px}
@page{size:A4 portrait;margin:10mm}
@media print{.no-print{display:none}.page-break{page-break-before:always}}
.outer{border:2px solid #111;width:100%}
.header{display:flex;align-items:center;gap:14px;padding:8px 12px;border-bottom:2px solid #111}
.logo-circle{width:48px;height:48px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:18px;color:#D32F2F;font-weight:bold;flex-shrink:0}
.title{font-size:18px;font-weight:bold;color:#111}
table{width:100%;border-collapse:collapse}
td,th{border:1px solid #bbb;padding:4px 7px;font-size:10.5px;vertical-align:top}
.label{background:#f5f5f5;font-weight:bold;width:22%}
.facts td{padding:3px 7px}
.sig{border-top:2px solid #111;padding-top:4px;font-size:10px;font-weight:bold;margin-top:2px}
.chk{font-size:12px}
.section-title{font-weight:bold;font-size:10.5px;padding:3px 8px;background:#eee;border-bottom:1px solid #bbb}
.cnic-section{border-top:2px solid #111;margin-top:0;page-break-inside:avoid}
.cnic-grid{display:grid;grid-template-columns:1fr 1fr;gap:12px;padding:10px 12px}
</style></head><body>
<div class="outer">
  <div class="header">
    <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
    <div>
      <div style="font-size:9px;color:#666">RAY OF HOPE</div>
      <div class="title">Ray Of Hope Initial Form</div>
    </div>
    ${c.photo?`<img src="${c.photo}" style="width:55px;height:55px;border-radius:50%;object-fit:cover;border:2px solid #1565C0;margin-left:auto"/>`:""}
  </div>

  <table>
    <tr>
      <td class="label">Case No</td>
      <td style="font-weight:bold;color:#c00;font-size:13px">${c.caseNo||"—"}</td>
      <td colspan="2" style="font-size:11px">
        <span class="chk">${chk(c.cnicCopy)}</span> CNIC Copy &nbsp;&nbsp;
        <span class="chk">${chk(c.purchasing)}</span> Purchasing &nbsp;&nbsp;
        <span class="chk">${chk(c.videosPics)}</span> Videos/Pics &nbsp;&nbsp;
        <span class="chk">${chk(c.posted)}</span> Posted
      </td>
    </tr>
    <tr><td class="label">Title Of The Case</td><td colspan="3">${c.titleOfCase||"—"}</td></tr>
    <tr><td class="label">What Has Been Done?</td><td colspan="3" style="min-height:28px">${c.whatDone||"—"}</td></tr>
    <tr>
      <td class="label">Category</td><td>${c.category||"—"}</td>
      <td class="label">Name</td><td>${c.name||"—"}</td>
    </tr>
    <tr>
      <td class="label">Date Of Completion</td><td>${fmtDate(c.dateOfCompletion)||"—"}</td>
      <td class="label">Mobile No</td><td>${c.mobile||"—"}</td>
    </tr>
    <tr>
      <td class="label">Address</td><td colspan="3">${c.address||"—"}</td>
    </tr>
    <tr>
      <td class="label">CNIC No</td><td>${c.cnic||"—"}</td>
      <td class="label">Tehsil / District</td><td>${[c.tehsil,c.district].filter(Boolean).join(" / ")||"—"}</td>
    </tr>
    <tr>
      <td class="label">Loan</td><td>${c.loan||"N/A"}</td>
      <td class="label">Sponsored Amount</td><td>${c.sponsoredAmount||"N/A"}</td>
    </tr>
    <tr>
      <td class="label">Focal Person</td>
      <td>${c.focalPersonName||"—"}</td>
      <td class="label">Mobile</td>
      <td>${c.focalPersonMobile||"—"}</td>
    </tr>
    <tr>
      <td class="label">Verified By</td><td>${c.verifiedBy||"—"}</td>
      <td class="label">Sponsored By</td><td>${c.sponsoredBy||"—"}</td>
    </tr>
  </table>

  <div class="section-title">Important facts are:</div>
  <table class="facts">
    ${facts.map((f,i)=>`<tr><td style="width:22px;text-align:right;color:#888;border:none;border-bottom:1px solid #eee">${i+1}</td><td style="border:none;border-bottom:1px solid #eee;min-height:18px">${f||""}</td></tr>`).join("")}
  </table>

  <table style="margin-top:0;border-top:none">
    <tr>
      <td class="label">Total Amount Used</td>
      <td colspan="3" style="font-weight:bold;color:#c00;font-size:13px">${c.totalAmount?toNum(c.totalAmount).toLocaleString()+" Rs.":""}</td>
    </tr>
    ${c.fbLink?`<tr><td class="label">Social Media Link</td><td colspan="3" style="font-size:10px;color:#1565C0">${c.fbLink}</td></tr>`:""}
  </table>

  <!-- Signatures BEFORE CNIC -->
  <div style="display:grid;grid-template-columns:1fr 1fr;gap:30px;padding:18px 14px 14px">
    <div><div style="height:28px"></div><div class="sig">Assistant Director<br/>Ray Of Hope Foundation</div></div>
    <div><div style="height:28px"></div><div class="sig" style="text-align:right">Deputy Director<br/>Ray Of Hope Foundation</div></div>
  </div>

  <!-- CNIC / ID Card BELOW signatures, at bottom of form -->
  ${(c.cnicFront||c.cnicBack)?`
  <div class="cnic-section">
    <div class="section-title">🪪 CNIC / ID Card</div>
    <div class="cnic-grid">
      ${c.cnicFront?`<div>${imgTag(c.cnicFront,`CNIC — Front (${c.caseNo||""})`)}</div>`:"<div></div>"}
      ${c.cnicBack?`<div>${imgTag(c.cnicBack,`CNIC — Back (${c.caseNo||""})`)}</div>`:"<div></div>"}
    </div>
  </div>`:`
  <div class="cnic-section">
    <div class="section-title">🪪 CNIC / ID Card</div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;padding:10px 12px">
      <div style="border:1px dashed #ccc;height:100px;border-radius:4px;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:10px">CNIC Front</div>
      <div style="border:1px dashed #ccc;height:100px;border-radius:4px;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:10px">CNIC Back</div>
    </div>
  </div>`}
</div>
<div style="margin-top:6px;font-size:8px;color:#aaa;text-align:center">Ray of Hope NGO Management — Printed: ${fmtDate(new Date())}${prepLine()}</div>
</body></html>`;
}

// ── Loans Page ────────────────────────────────────────────────────────────────
function LoansPage({ loans: rawLoans, crud, serials, receivings, expenses, user, users }) {
  // Guarantee every loan has an installments array, no matter where the data
  // came from. Without this, a single loan record missing that field (from
  // a manual edit, an old/legacy row, or a future bug) would crash the
  // entire Loans page — there were 20+ places reading .installments
  // unguarded throughout this component and its print output.
  const loans = rawLoans.map(l => l.installments ? l : { ...l, installments: [] });

  const [form, setForm] = useState({ id: "", date: today(), serialNo: "", borrowerName: "", cnic: "", phone: "", address: "", amount: "", months: 12, purpose: "", status: "Active", installments: [] });
  const showPreview = usePrint();
  const confirm = useConfirm();
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [view, setView] = useState(null);
  const [tab, setTab] = useState("list"); // list | monthly
  const [loanSearch, setLoanSearch] = useState("");
  const [adv, setAdv] = useState(null);          // "Give another loan" form
  const [agr, setAgr] = useState(null);          // agreement form (loan / goods) before printing
  const [advSaving, setAdvSaving] = useState(false);

  const filteredLoans = [...loans].sort(bySerialThenDate).filter(l => {
    if (!loanSearch) return true;
    const s = loanSearch.toLowerCase();
    return l.borrowerName?.toLowerCase().includes(s)
      || l.cnic?.toLowerCase().includes(s)
      || l.phone?.toLowerCase().includes(s)
      || l.serialNo?.toLowerCase().includes(s)
      || l.address?.toLowerCase().includes(s)
      || canonicalKey(l.serialNo)===canonicalKey(loanSearch);
  }); // already in serial-number order (then date) — see bySerialThenDate

  const MONTH_NAMES = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

  // Add N months to a date (given as "YYYY-MM-DD"), clamped to the last valid day
  // of the target month (Jan 31 + 1 month -> Feb 28). Done with plain numbers —
  // not Date objects — so the result can never shift by a day or a month because
  // of the computer's time zone.
  const addMonthsClamped = (dateStr, n) => {
    const mt = String(dateStr || "").match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    const now = new Date();
    const y0 = mt ? +mt[1] : now.getFullYear();
    const m0 = mt ? +mt[2] - 1 : now.getMonth();
    const d0 = mt ? +mt[3] : now.getDate();
    const total = y0 * 12 + m0 + n;
    const y = Math.floor(total / 12), m = total % 12;
    const last = new Date(y, m + 1, 0).getDate();
    return `${y}-${String(m + 1).padStart(2, "0")}-${String(Math.min(d0, last)).padStart(2, "0")}`;
  };

  const genInstallments = (amount, months, startDate) => {
    const total = toNum(amount);
    const n = Number(months);
    const base = Math.floor((total / n) * 100) / 100; // round down to nearest paisa
    return Array.from({ length: n }, (_, i) => {
      // Put the rounding remainder on the last installment so the sum of
      // all installments always exactly equals the loan amount.
      const isLast = i === n - 1;
      const amt = isLast ? (total - base * (n - 1)).toFixed(2) : base.toFixed(2);
      return { id: uid(), dueDate: addMonthsClamped(startDate, i + 1), amount: amt, paid: false, paidDate: "", paidAmount: "", payments: [] };
    });
  };

  const save = async (skipWarn = false) => {
    if (saving) return;
    if (!form.borrowerName || !form.amount) return confirm("Borrower name and amount are required.", null);
    if (!form.date) return confirm("Date is required.", null);
    const before = editing ? loans.find((l) => l.id === editing) : null;
    const multi = !!before && (before.advances || []).length > 1; // several loans already in this record
    const received = before ? r2(before.installments.reduce((a, i) => a + instReceived(i), 0)) : 0;
    // Changing the date / amount / months means the month-by-month plan has to be rebuilt.
    const planChanged = !!before && !multi && !form.installments.length;
    if (planChanged && toNum(form.amount) + 0.005 < received) {
      return confirm(`This loan already has ${fmt(received)} collected, so its amount cannot be less than that.\n\nIf the borrower took MORE money, cancel this edit and press "➕ Give another loan" on the loan page — it is added to this same record with its own date.`, null);
    }
    if (!skipWarn && planChanged && received > 0) {
      return confirm(`Changing the date, amount or months rebuilds the month-by-month plan.\n\nThe ${fmt(received)} already collected is KEPT — every payment keeps its date and who received it, and is placed on the new plan.\n\nIf the borrower took MORE money, answer No and use "➕ Give another loan" on the loan page instead — it is added to this same record with its own date.\n\nRebuild this loan's plan?`, () => save(true));
    }
    let installments;
    if (!before) {
      installments = form.installments.length ? form.installments : genInstallments(form.amount, form.months, form.date);
    } else if (planChanged) {
      // New plan, but every payment already collected is laid back onto it (by its date).
      const fresh = genInstallments(form.amount, form.months, form.date);
      const carried = loanPaymentRecords(before.installments).map((r) => ({ id: uid(), payId: r.payId, date: r.date, amount: r.amount, receivedBy: r.receivedBy, recordedBy: r.recordedBy }));
      installments = carried.length ? rebuildLoanPayments(fresh.map((i, idx) => idx === 0 ? { ...i, payments: carried } : i)) : fresh;
    } else {
      installments = before.installments; // plan untouched: use the latest saved copy, not the one loaded when the form opened
    }
    const record = multi
      ? { ...form, amount: before.amount, date: before.date, months: before.months, advances: before.advances, installments, status: nextLoanStatus(form.status, installments) }
      : { ...form, installments, ...(planChanged ? { advances: [] } : {}), status: before ? nextLoanStatus(form.status, installments) : form.status };
    setSaving(true);
    try { await crud.loans.save(record); } finally { setSaving(false); }
    if (editing) { /* already saved above */ }
    else {
      const askReceivings = () => {
        if (!crud?.receivings) return;
        confirm(
          `Also add Rs.${toNum(form.amount).toLocaleString()} to RECEIVINGS as a loan issued record?`,
          () => crud.receivings.save({
            date: form.date,
            source: form.borrowerName,
            method: "By Hand / Cash",
            accountRef: "",
            category: "Loan",
            amount: form.amount,
            receivedBy: user?.displayName || "Office Staff",
            description: `Loan issued to ${form.borrowerName}`,
          })
        );
      };

      // Ask about Expenses first (money going out to fund the loan), then
      // Receivings — one dialog at a time so they never overwrite each other.
      if (crud?.expenses) {
        confirm(
          `Add Rs.${toNum(form.amount).toLocaleString()} loan given to "${form.borrowerName}" as an EXPENSE entry (category: Miscellaneous)?`,
          () => {
            crud.expenses.save({
              date: form.date,
              serialNo: form.serialNo || "",
              description: `Loan given to ${form.borrowerName}`,
              category: "Miscellaneous",
              amount: form.amount,
              paidTo: form.borrowerName,
              approvedBy: "", notes: form.purpose || "",
            });
            askReceivings();
          },
          false,
          askReceivings // "No" on Expenses still moves on to ask about Receivings
        );
      } else {
        askReceivings();
      }
    }
    setForm({ id: "", date: today(), serialNo: "", borrowerName: "", cnic: "", phone: "", address: "", amount: "", months: 12, purpose: "", status: "Active", installments: [] });
    setEditing(null);
  };
  const del = (id) => { confirm("Delete this loan?", () => crud.loans.remove(id), true); };
  const edit = (l) => { setForm({ ...l }); setEditing(l.id); setView(null); };

  // ── Receiving payments ─────────────────────────────────────────────────────
  // One form (amount + date), saved once — not on every keystroke. Partial
  // payments are fine. The instalment month follows the date automatically,
  // extra money rolls on to the next unpaid instalment, and the loan flips to
  // "Completed" by itself when nothing is left to pay.
  const [pay, setPay] = useState(null);
  const [paySaving, setPaySaving] = useState(false);

  // Default date/amount when "Receive" is pressed on a month line (or on the loan itself).
  const payDefaults = (loan, inst) => {
    const cur = today().slice(0, 7);
    const row = inst && inst.ym ? inst : (() => { const r = ledgerAt(loan, cur, cur); return r ? monthInst(loan, r) : null; })();
    const date = row && row.ym !== cur ? (row.dueDate || row.ym + "-01") : today();
    const owed = row ? owedOf(row) : r2(loan.installments.reduce((a, i) => a + instRemaining(i), 0));
    const part = row ? thisMonthPart(row) : 0;
    return { date, amount: String(part > 0 ? part : owed) };
  };
  const openPay = (loan, inst) => {
    const d = payDefaults(loan, inst);
    setPay({ loanId: loan.id, date: d.date, amount: d.amount, amtTouched: false, receivedBy: user?.displayName || "" });
  };

  // Runs inside a transaction on the latest server data, so two people
  // recording payments at the same moment can't overwrite each other.
  const recordPayment = async (loanId, { amount, date, targetId, meta }) => {
    let result = null;
    await runTransaction(db, async (tx) => {
      const ref = doc(db, "loans", loanId);
      const snap = await tx.get(ref);
      if (!snap.exists()) throw new Error("missing");
      const data = snap.data();
      const out = applyLoanPayment(data.installments || [], amount, date, targetId, meta);
      if (out.leftover > 0.005) throw new Error("over");
      const status = nextLoanStatus(data.status, out.installments);
      tx.update(ref, { installments: out.installments, status });
      result = { ...out, status, wasCompleted: data.status === "Completed" };
    });
    return result;
  };

  const removePayment = (loanId, payId, label) => {
    confirm(`Remove this payment?\n\n${label}\n\nThe instalment goes back to unpaid / partly paid. If you also added it to Receivings or Donations, delete it there too.`, async () => {
      try {
        await runTransaction(db, async (tx) => {
          const ref = doc(db, "loans", loanId);
          const snap = await tx.get(ref);
          if (!snap.exists()) return;
          const data = snap.data();
          const installments = dropLoanPayment(data.installments || [], payId);
          tx.update(ref, { installments, status: nextLoanStatus(data.status, installments) });
        });
      } catch (e) {
        confirm("Could not remove the payment — please check your connection and try again.", null);
      }
    }, true);
  };

  // Names offered while typing "Received by": staff accounts + anyone used before.
  const receiverNames = Array.from(new Set([
    ...(users || []).map((u) => u.displayName).filter(Boolean),
    ...loans.flatMap((l) => l.installments.flatMap((i) => instPayments(i).map((p) => p.receivedBy).filter(Boolean))),
  ]));

  // Re-file this loan's payments by the date they were received.
  const refilePayments = (loan) => {
    confirm(`Re-file the payments of "${loan.borrowerName}" by the date they were received?\n\nEach payment goes to the instalment of the month it was received in; extra money rolls on to the oldest unpaid instalments. The total received does not change. Payments you filed by hand to a chosen month stay where they are.`, async () => {
      try {
        await runTransaction(db, async (tx) => {
          const ref = doc(db, "loans", loan.id);
          const snap = await tx.get(ref);
          if (!snap.exists()) return;
          const data = snap.data();
          const installments = rebuildLoanPayments(data.installments || []);
          tx.update(ref, { installments, status: nextLoanStatus(data.status, installments) });
        });
      } catch (e) {
        confirm("Could not re-file the payments — please check your connection and try again.", null);
      }
    });
  };

  // Same repair as above, for several loans in one go (used by the banner on the list).
  const refileAll = (list) => {
    confirm(`Re-file the payments of ${list.length} loan${list.length !== 1 ? "s" : ""} by the date they were received?\n\nEach payment goes to the instalment of the month it was received in; extra money rolls on to the oldest unpaid instalments. The totals received do not change. Payments filed by hand to a chosen month stay where they are.`, async () => {
      let ok = 0, bad = 0;
      for (const l of list) {
        try {
          await runTransaction(db, async (tx) => {
            const ref = doc(db, "loans", l.id);
            const snap = await tx.get(ref);
            if (!snap.exists()) return;
            const data = snap.data();
            const before = r2((data.installments || []).reduce((a, i) => a + instReceived(i), 0));
            const installments = rebuildLoanPayments(data.installments || []);
            const after = r2(installments.reduce((a, i) => a + instReceived(i), 0));
            if (Math.abs(before - after) > 0.01) throw new Error("total changed"); // never alter the money total
            tx.update(ref, { installments, status: nextLoanStatus(data.status, installments) });
          });
          ok++;
        } catch (e) { bad++; }
      }
      confirm(bad ? `Fixed ${ok} loan(s). ${bad} could not be fixed — please try again.` : `✅ Fixed ${ok} loan${ok !== 1 ? "s" : ""}. Open a loan to see its months.`, null);
    });
  };

  // After a payment: offer to copy it into Receivings / Donations, dated the day
  // the money was received (so it lands in the right month there too).
  const offerLinkedRecords = (loan, amount, date, parts, completed, receivedBy) => {
    const months = fmtMonth(ymOf(date));
    const head = completed ? "✅ Loan fully repaid — it has been marked as Completed.\n\n" : "";
    const by = receivedBy || user?.displayName || "Office Staff";
    const askDonations = () => {
      if (!crud?.donations) return;
      confirm(
        `Also record this ${fmt(amount)} repayment from "${loan.borrowerName}" in DONATIONS, dated ${fmtDate(date)}?`,
        () => crud.donations.save({
          date, donorName: loan.borrowerName, donorPhone: loan.phone || "", category: "One-time", method: "By Hand / Cash",
          accountRef: "", amount, inKindDetails: "", receivedBy: by,
          notes: `From Loans — ${loan.borrowerName} (Installment repayment: ${months}, Loan no.: ${loan.serialNo || "N/A"})`,
          purpose: "Loan Repayment", anonymous: false,
        })
      );
    };
    if (crud?.receivings) {
      confirm(
        `${head}${fmt(amount)} received from "${loan.borrowerName}" on ${fmtDate(date)} by ${by} (${months}).\n\nAdd to RECEIVINGS?`,
        () => {
          crud.receivings.save({
            date, source: loan.borrowerName, method: "By Hand / Cash", accountRef: "", category: "Loan Repayment", amount,
            receivedBy: by, description: `Loan repayment from ${loan.borrowerName} — ${months}`,
          });
          askDonations();
        },
        false,
        askDonations // "No" on Receivings still moves on to ask about Donations
      );
    } else if (crud?.donations) {
      askDonations();
    } else if (completed) {
      confirm(head.trim(), null);
    }
  };

  const submitPay = async () => {
    if (paySaving || !pay) return;
    const loan = loans.find((l) => l.id === pay.loanId);
    if (!loan) return setPay(null);
    const amt = r2(toNum(pay.amount));
    const by = (pay.receivedBy || "").trim();
    if (!by) return confirm("Please enter who received the money from the borrower.", null);
    const targetId = autoTargetId(loan.installments, pay.date);
    setPaySaving(true);
    let res = null;
    try {
      res = await recordPayment(pay.loanId, {
        amount: amt, date: pay.date, targetId,
        meta: { receivedBy: by, recordedBy: user?.displayName || user?.email || "" },
      });
    } catch (e) {
      setPaySaving(false);
      return confirm(e.message === "over"
        ? "That is more than this loan still owes. Please check the amount."
        : "Could not save the payment — please check your connection and try again.", null);
    }
    setPaySaving(false);
    setPay(null);
    if (res) offerLinkedRecords(loan, amt, pay.date, res.parts, res.status === "Completed" && !res.wasCompleted, by);
  };

  const payDialog = (() => {
    if (!pay) return null;
    const loan = loans.find((l) => l.id === pay.loanId);
    if (!loan) return null;
    const insts = loan.installments;
    const totalRem = r2(insts.reduce((a, i) => a + instRemaining(i), 0));
    const amt = r2(toNum(pay.amount));
    const by = (pay.receivedBy || "").trim();
    const targetId = autoTargetId(insts, pay.date);
    const payYM = ymOf(pay.date);
    const rowBefore = payYM ? ledgerAt(loan, payYM, payYM) : null;
    const problem = !pay.date ? "Choose the date the money was received."
      : !(amt > 0) ? "Enter the amount received."
      : amt > totalRem + 0.005 ? `That is more than this loan still owes (${fmt(totalRem)}).`
      : !by ? "Enter who received the money from the borrower."
      : (loan.date && pay.date < loan.date) ? `That date is before the loan was given (${fmtDate(loan.date)}).` : "";
    const plan = (pay.date && amt > 0 && amt <= totalRem + 0.005) ? applyLoanPayment(insts, amt, pay.date, targetId) : null;
    const willComplete = !!plan && plan.installments.every((i) => i.paid);
    const rowAfter = plan && payYM ? ledgerAt({ ...loan, installments: plan.installments }, payYM, payYM) : null;
    const showProblem = problem && (pay.amtTouched || amt > totalRem || !pay.date || (amt > 0 && !by) || (pay.date && loan.date && pay.date < loan.date));
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 12 }}>
        <div style={{ background: "white", borderRadius: 14, padding: 22, width: 420, maxWidth: "100%", maxHeight: "92vh", overflowY: "auto", boxShadow: "0 8px 32px rgba(0,0,0,0.3)" }}>
          <h3 style={{ margin: "0 0 4px", color: "#2e7d32", fontSize: 17 }}>💰 Receive Payment</h3>
          <div style={{ fontSize: 12, color: "#666", marginBottom: 14 }}>
            <b>{loan.borrowerName}</b>{loan.serialNo ? ` — ${loan.serialNo}` : ""} · still owes <b style={{ color: "#c62828" }}>{fmt(totalRem)}</b>
          </div>

          <label style={lbl}>Date received <span style={{ fontWeight: "normal", color: "#667480" }}>— the payment is recorded in the month of this date</span></label>
          <PickerInput type="date" style={inp} value={pay.date} onChange={(e) => {
            const d = e.target.value;
            setPay((p) => {
              const n = { ...p, date: d };
              if (!n.amtTouched && d) {
                const r = ledgerAt(loan, ymOf(d), ymOf(d));
                if (r) { const m = monthInst(loan, r); n.amount = String(thisMonthPart(m) > 0 ? thisMonthPart(m) : owedOf(m)); }
              }
              return n;
            });
          }} />
          <div style={{ fontSize: 12, color: "#1565C0", fontWeight: "bold", margin: "-2px 0 10px" }}>📅 Will be recorded in {payYM ? fmtMonth(payYM) : "—"}</div>

          <label style={lbl}>Amount received (Rs.)</label>
          <input type="number" inputMode="decimal" step="any" min="0" autoFocus style={inp} value={pay.amount}
            onChange={(e) => setPay({ ...pay, amount: e.target.value, amtTouched: true })} placeholder="e.g. 1500" />
          {rowBefore && owedOf(monthInst(loan, rowBefore)) > 0 && (
            <button onClick={() => setPay({ ...pay, amount: String(owedOf(monthInst(loan, rowBefore))), amtTouched: true })}
              style={{ ...btnSm, marginBottom: 10, padding: "5px 10px", fontSize: 12 }}>Everything owed up to {fmtMonth(payYM)}: {fmt(owedOf(monthInst(loan, rowBefore)))}</button>
          )}

          <label style={lbl}>Received by <span style={{ color: "#c62828" }}>*</span> <span style={{ fontWeight: "normal", color: "#667480" }}>— who collected the money from the borrower</span></label>
          <input style={inp} list="loan-receivers" value={pay.receivedBy || ""} placeholder="Name of staff member / worker"
            onChange={(e) => setPay({ ...pay, receivedBy: e.target.value })} />
          <datalist id="loan-receivers">{receiverNames.map((n) => <option key={n} value={n} />)}</datalist>

          {plan && (
            <div style={{ background: "#f1f8e9", border: "1px solid #c5e1a5", borderRadius: 8, padding: "8px 10px", fontSize: 12, margin: "2px 0 10px", lineHeight: 1.6 }}>
              <div style={{ fontWeight: "bold", color: "#2e7d32", marginBottom: 2 }}>This payment will be recorded as:</div>
              <div>• <b>{fmtMonth(payYM)}</b>: <b>{fmt(amt)}</b> received on {fmtDate(pay.date)}</div>
              {rowBefore && <div>• Received in {fmtMonth(payYM)} so far: {fmt(rowBefore.received)} → <b>{fmt(r2(rowBefore.received + amt))}</b> (instalment due that month: {fmt(rowBefore.due)})</div>}
              {rowAfter && <div>• {rowAfter.balance <= 0.004 ? <span>Nothing left to pay up to {fmtMonth(payYM)} ✓</span> : <span>Still to pay up to {fmtMonth(payYM)}: <b>{fmt(rowAfter.balance)}</b></span>}</div>}
              {willComplete && <div style={{ marginTop: 4, fontWeight: "bold", color: "#1b5e20" }}>🎉 The loan will be fully repaid and marked Completed.</div>}
            </div>
          )}
          {showProblem && <div style={{ color: "#c62828", fontSize: 12, marginBottom: 10 }}>⚠ {problem}</div>}

          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={submitPay} disabled={!!problem || paySaving}
              style={{ ...btnPrimary, background: "#2e7d32", opacity: (problem || paySaving) ? 0.5 : 1, cursor: (problem || paySaving) ? "not-allowed" : "pointer" }}>{paySaving ? "Saving..." : "Save Payment"}</button>
            <button onClick={() => setPay(null)} disabled={paySaving} style={btnSec}>Cancel</button>
          </div>
        </div>
      </div>
    );
  })();

  // ── Another loan for the same borrower — added to the SAME record, with its own date ──
  const openAdv = (loan) => setAdv({ loanId: loan.id, date: today(), amount: "", months: String(Number(loan.months) || 12), purpose: "" });

  // Instalments that are already due (on or before the new date) or that already have money
  // on them stay exactly as they are. The unpaid FUTURE instalments are re-planned together
  // with the new money, so the borrower pays one clear amount each month.
  const planAdvance = (loan, a) => {
    const amount = r2(toNum(a.amount));
    const months = Math.max(1, Math.floor(Number(a.months) || 0));
    const inst = loan.installments || [];
    const replaced = inst.filter((i) => (i.dueDate || "") > a.date && instReceived(i) <= 0);
    const kept = inst.filter((i) => !replaced.includes(i));
    const carry = r2(replaced.reduce((s, i) => s + toNum(i.amount), 0));
    const rec = { id: uid(), date: a.date, amount, months, purpose: (a.purpose || "").trim(), carry, replaced };
    const fresh = genInstallments(r2(carry + amount), months, a.date).map((i) => ({ ...i, advanceId: rec.id }));
    rec.addedIds = fresh.map((i) => i.id);
    return { installments: [...kept, ...fresh].sort(byDue), rec, carry, fresh, keptCount: kept.length, replacedCount: replaced.length, newTotal: r2(toNum(loan.amount) + amount) };
  };

  // Money going out for the new loan: offer the same Expenses / Receivings entries as for a first loan.
  const offerIssueRecords = (loan, amount, date, purpose) => {
    const askReceivings = () => {
      if (!crud?.receivings) return;
      confirm(`Also add ${fmt(amount)} to RECEIVINGS as a loan issued record (${fmtDate(date)})?`, () => crud.receivings.save({
        date, source: loan.borrowerName, method: "By Hand / Cash", accountRef: "", category: "Loan", amount,
        receivedBy: user?.displayName || "Office Staff", description: `Loan issued to ${loan.borrowerName} (another loan)`,
      }));
    };
    if (crud?.expenses) {
      confirm(`Add ${fmt(amount)} loan given to "${loan.borrowerName}" on ${fmtDate(date)} as an EXPENSE entry (category: Miscellaneous)?`, () => {
        crud.expenses.save({ date, serialNo: "", description: `Loan given to ${loan.borrowerName}${loan.serialNo ? ` (Loan no. ${loan.serialNo})` : ""}`, category: "Miscellaneous", amount, paidTo: loan.borrowerName, approvedBy: "", notes: purpose || "" });
        askReceivings();
      }, false, askReceivings);
    } else {
      askReceivings();
    }
  };

  const saveAdvance = async () => {
    if (advSaving || !adv) return;
    const loan = loans.find((l) => l.id === adv.loanId);
    if (!loan) return setAdv(null);
    const given = { amount: r2(toNum(adv.amount)), date: adv.date, purpose: adv.purpose };
    setAdvSaving(true);
    try {
      await runTransaction(db, async (tx) => {
        const ref = doc(db, "loans", adv.loanId);
        const snap = await tx.get(ref);
        if (!snap.exists()) throw new Error("missing");
        const data = { id: adv.loanId, ...snap.data() };
        data.installments = data.installments || [];
        const p = planAdvance(data, adv);
        tx.update(ref, {
          installments: p.installments,
          advances: [...advancesOf(data), p.rec],
          amount: String(p.newTotal),
          status: nextLoanStatus(data.status, p.installments),
        });
      });
    } catch (e) {
      setAdvSaving(false);
      return confirm("Could not save the new loan — please check your connection and try again.", null);
    }
    setAdvSaving(false);
    setAdv(null);
    offerIssueRecords(loan, given.amount, given.date, given.purpose);
  };

  // Takes the LAST advance back out (only if nothing has been collected on its instalments).
  const undoAdvance = (loan) => {
    const list = loan.advances || [];
    if (list.length < 2) return;
    const last = list[list.length - 1];
    if (loan.installments.some((i) => i.advanceId === last.id && instReceived(i) > 0)) {
      return confirm("Money has already been collected on the instalments of this loan. Remove those payments first (the × on each payment), then undo it.", null);
    }
    confirm(`Undo the loan of ${fmt(last.amount)} given on ${fmtDate(last.date)}?\n\nThe earlier instalment plan comes back as it was. If you also added this loan to Expenses / Receivings, delete those entries there.`, async () => {
      try {
        await runTransaction(db, async (tx) => {
          const ref = doc(db, "loans", loan.id);
          const snap = await tx.get(ref);
          if (!snap.exists()) return;
          const data = snap.data();
          const all = data.advances || [];
          const l = all[all.length - 1];
          if (!l || l.id !== last.id) throw new Error("changed");
          if ((data.installments || []).some((i) => i.advanceId === l.id && instReceived(i) > 0)) throw new Error("paid");
          const installments = [...(data.installments || []).filter((i) => i.advanceId !== l.id), ...(l.replaced || [])].sort(byDue);
          const rest = all.slice(0, -1);
          tx.update(ref, { installments, advances: rest.length > 1 ? rest : [], amount: String(r2(toNum(data.amount) - toNum(l.amount))), status: nextLoanStatus(data.status, installments) });
        });
      } catch (e) {
        confirm(e.message === "paid" ? "Money was collected on this loan's instalments in the meantime — remove those payments first." : "Could not undo — please check your connection and try again.", null);
      }
    });
  };

  const advDialog = (() => {
    if (!adv) return null;
    const loan = loans.find((l) => l.id === adv.loanId);
    if (!loan) return null;
    const amt = r2(toNum(adv.amount));
    const mo = Math.floor(Number(adv.months) || 0);
    const owingNow = r2(loan.installments.reduce((a, i) => a + instRemaining(i), 0));
    const gotNow = r2(loan.installments.reduce((a, i) => a + instReceived(i), 0));
    const problem = !adv.date ? "Choose the date the new loan was given."
      : (loan.date && adv.date < loan.date) ? `That date is before the first loan (${fmtDate(loan.date)}).`
      : !(amt > 0) ? "Enter the amount of the new loan."
      : !(mo >= 1 && mo <= 120) ? "Enter how many months it will be repaid over." : "";
    const plan = problem ? null : planAdvance(loan, adv);
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 12 }}>
        <div style={{ background: "white", borderRadius: 14, padding: 22, width: 440, maxWidth: "100%", maxHeight: "92vh", overflowY: "auto", boxShadow: "0 8px 32px rgba(0,0,0,0.3)" }}>
          <h3 style={{ margin: "0 0 4px", color: "#1565C0", fontSize: 17 }}>➕ Give another loan</h3>
          <div style={{ fontSize: 12, color: "#666", marginBottom: 12, lineHeight: 1.5 }}>
            <b>{loan.borrowerName}</b>{loan.serialNo ? ` — ${loan.serialNo}` : ""}<br />
            So far: loan {fmt(loan.amount)} · collected <b style={{ color: "#2e7d32" }}>{fmt(gotNow)}</b> · still owes <b style={{ color: "#c62828" }}>{fmt(owingNow)}</b><br />
            It is added to this same record, with its own date. Nothing already collected is changed.
          </div>
          <label style={lbl}>Date the new loan was given</label>
          <PickerInput type="date" style={inp} value={adv.date} onChange={(e) => setAdv({ ...adv, date: e.target.value })} />
          <label style={lbl}>New loan amount (Rs.)</label>
          <input type="number" inputMode="decimal" step="any" min="0" autoFocus style={inp} value={adv.amount} onChange={(e) => setAdv({ ...adv, amount: e.target.value })} placeholder="e.g. 5000" />
          <label style={lbl}>Repay over (months)</label>
          <input type="number" inputMode="numeric" min="1" style={inp} value={adv.months} onChange={(e) => setAdv({ ...adv, months: e.target.value })} />
          <label style={lbl}>Purpose <span style={{ color: "#667480", fontWeight: "normal" }}>(optional)</span></label>
          <input style={inp} value={adv.purpose} onChange={(e) => setAdv({ ...adv, purpose: e.target.value })} />
          {plan && (
            <div style={{ background: "#e3f2fd", border: "1px solid #90caf9", borderRadius: 8, padding: "8px 10px", fontSize: 12, margin: "2px 0 10px", lineHeight: 1.6 }}>
              <div style={{ fontWeight: "bold", color: "#1565C0", marginBottom: 2 }}>What will happen:</div>
              <div>• Total loan becomes <b>{fmt(plan.newTotal)}</b>; still owed <b>{fmt(owingNow + amt)}</b>.</div>
              <div>• {plan.keptCount} existing instalment{plan.keptCount !== 1 ? "s" : ""} (already due or collected) stay as they are.</div>
              <div>• {plan.replacedCount > 0 ? `${plan.replacedCount} unpaid future instalment${plan.replacedCount !== 1 ? "s" : ""} (${fmt(plan.carry)}) are joined with the new ${fmt(amt)} and` : `The new ${fmt(amt)} is`} planned as <b>{plan.fresh.length} monthly instalments of about {fmt(plan.fresh[0].amount)}</b>, {fmtDate(plan.fresh[0].dueDate)} → {fmtDate(plan.fresh[plan.fresh.length - 1].dueDate)}.</div>
            </div>
          )}
          {problem && (adv.amount !== "" || !adv.date) && <div style={{ color: "#c62828", fontSize: 12, marginBottom: 10 }}>⚠ {problem}</div>}
          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={saveAdvance} disabled={!!problem || advSaving} style={{ ...btnPrimary, opacity: (problem || advSaving) ? 0.5 : 1, cursor: (problem || advSaving) ? "not-allowed" : "pointer" }}>{advSaving ? "Saving..." : "Add this loan"}</button>
            <button onClick={() => setAdv(null)} disabled={advSaving} style={btnSec}>Cancel</button>
          </div>
        </div>
      </div>
    );
  })();

  // Any loan that is already 100% repaid is marked Completed automatically (and a loan that
  // is no longer fully repaid, e.g. after removing a payment, goes back to Active).
  const swept = useRef({});
  useEffect(() => {
    loans.forEach((l) => {
      const want = nextLoanStatus(l.status, l.installments || []);
      const key = l.id + ":" + want;
      if (want !== (l.status || "Active") && !swept.current[key]) {
        swept.current[key] = true;
        crud.loans.save({ ...l, status: want }).catch(() => { swept.current[key] = false; });
      }
    });
  }, [loans]); // eslint-disable-line

  // ── Agreement form ──
  const blankAgr = () => ({ kind: "loan", repay: "instalments", date: today(), serialNo: "", name: "", relation: "S/o", fatherName: "", cnic: "", phone: "", address: "", amount: "", items: "", months: "12", purpose: "", returnDate: "", orgRep: user?.displayName || "", needGuarantor: true, guarantorName: "", guarantorCnic: "", guarantorPhone: "", guarantorAddress: "", witness1: "", witness2: "", extra: "", terms: agrTermsFor("loan", "instalments"), history: null });
  const openAgr = (loan) => setAgr(loan ? { ...blankAgr(), serialNo: loan.serialNo || "", name: loan.borrowerName || "", cnic: loan.cnic || "", phone: loan.phone || "", address: loan.address || "", amount: String(toNum(loan.amount)), months: String(Number(loan.months) || (loan.installments || []).length || 12), purpose: loan.purpose || "", date: advancesOf(loan)[0]?.date || loan.date || today(), history: advancesOf(loan) } : blankAgr());
  const agrSet = (patch) => setAgr((p) => {
    const n = { ...p, ...patch };
    // a new kind / repayment choice swaps in the matching standard terms (unless the user already edited them)
    if (("kind" in patch || "repay" in patch) && (p.terms === agrTermsFor(p.kind, p.repay))) n.terms = agrTermsFor(n.kind, n.repay);
    if (patch.kind === "loan") n.repay = "instalments";
    return n;
  });
  const agrDialog = (() => {
    if (!agr) return null;
    const isLoan = agr.kind === "loan";
    const row2 = { display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: "0 10px" };
    const F = (label, key, props = {}) => (<div><label style={lbl}>{label}</label><input style={inp} value={agr[key] ?? ""} onChange={(e) => agrSet({ [key]: e.target.value })} {...props} /></div>);
    const problem = !agr.name.trim() ? "Enter the " + (isLoan ? "borrower's" : "receiver's") + " name." : !(toNum(agr.amount) > 0) ? (isLoan ? "Enter the loan amount." : "Enter the estimated worth of the goods.") : (!isLoan && !agr.items.trim()) ? "Describe the goods / items given." : "";
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 12 }}>
        <div style={{ background: "white", borderRadius: 14, padding: 22, width: 640, maxWidth: "100%", maxHeight: "94vh", overflowY: "auto", boxShadow: "0 8px 32px rgba(0,0,0,0.3)" }}>
          <h3 style={{ margin: "0 0 10px", color: "#1565C0", fontSize: 17 }}>📄 Agreement form</h3>
          <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 12 }}>
            {[["loan", "💵 Cash loan"], ["goods", "🎁 Goods / items given (with worth)"]].map(([k, l]) => (
              <button key={k} onClick={() => agrSet({ kind: k })} style={{ ...btnSec, background: agr.kind === k ? "#1565C0" : "#e3f2fd", color: agr.kind === k ? "white" : "#1565C0" }}>{l}</button>
            ))}
          </div>
          <div style={row2}>
            <div><label style={lbl}>Date of agreement</label><PickerInput type="date" style={inp} value={agr.date} onChange={(e) => agrSet({ date: e.target.value })} /></div>
            {F("Serial / reference no.", "serialNo")}
          </div>
          <div style={{ fontWeight: "bold", color: "#555", fontSize: 12, margin: "4px 0" }}>{isLoan ? "Borrower" : "Receiver"}</div>
          <div style={row2}>
            {F("Name *", "name")}
            <div><label style={lbl}>Father / husband name</label><div style={{ display: "flex", gap: 4 }}><select style={{ ...inp, width: 70 }} value={agr.relation} onChange={(e) => agrSet({ relation: e.target.value })}><option>S/o</option><option>D/o</option><option>W/o</option></select><input style={inp} value={agr.fatherName} onChange={(e) => agrSet({ fatherName: e.target.value })} /></div></div>
            {F("CNIC", "cnic")}
            {F("Phone", "phone")}
          </div>
          {F("Address", "address")}
          <div style={{ fontWeight: "bold", color: "#555", fontSize: 12, margin: "4px 0" }}>{isLoan ? "Loan" : "Goods / items"}</div>
          {!isLoan && (<><label style={lbl}>What was given * (items, quantity, condition)</label><textarea style={{ ...inp, minHeight: 60 }} value={agr.items} onChange={(e) => agrSet({ items: e.target.value })} placeholder="e.g. 1 sewing machine (Singer, used, working), 1 table" /></>)}
          <div style={row2}>
            {F(isLoan ? "Loan amount (Rs.) *" : "Estimated worth (Rs.) *", "amount", { type: "number", inputMode: "decimal" })}
            {F("Purpose", "purpose")}
            {!isLoan && (<div><label style={lbl}>Arrangement</label><select style={inp} value={agr.repay} onChange={(e) => agrSet({ repay: e.target.value })}><option value="instalments">Repay its worth in instalments</option><option value="return">Goods to be returned</option><option value="none">Given as help (no repayment)</option></select></div>)}
            {(isLoan || agr.repay === "instalments") && F("Repay over (months)", "months", { type: "number", inputMode: "numeric", min: 1 })}
            {!isLoan && agr.repay === "return" && (<div><label style={lbl}>Return by (optional)</label><PickerInput type="date" style={inp} value={agr.returnDate} onChange={(e) => agrSet({ returnDate: e.target.value })} /></div>)}
          </div>
          {toNum(agr.amount) > 0 && <div style={{ fontSize: 12, color: "#1565C0", margin: "-2px 0 8px" }}>In words: Rupees {amountInWords(agr.amount)} only</div>}
          <div style={{ fontWeight: "bold", color: "#555", fontSize: 12, margin: "4px 0" }}><label style={{ cursor: "pointer" }}><input type="checkbox" checked={!!agr.needGuarantor} onChange={(e) => agrSet({ needGuarantor: e.target.checked })} /> Guarantor</label></div>
          {agr.needGuarantor && (<div style={row2}>{F("Guarantor name", "guarantorName")}{F("Guarantor CNIC", "guarantorCnic")}{F("Guarantor phone", "guarantorPhone")}{F("Guarantor address", "guarantorAddress")}</div>)}
          <div style={row2}>{F("Witness 1 (name)", "witness1")}{F("Witness 2 (name)", "witness2")}{F("Organization representative", "orgRep")}</div>
          <label style={lbl}>Terms and conditions (you can edit — one point per line)</label>
          <textarea style={{ ...inp, minHeight: 130, fontSize: 12 }} value={agr.terms} onChange={(e) => setAgr({ ...agr, terms: e.target.value })} />
          <label style={lbl}>Additional terms (optional)</label>
          <textarea style={{ ...inp, minHeight: 44 }} value={agr.extra} onChange={(e) => setAgr({ ...agr, extra: e.target.value })} />
          {problem && <div style={{ color: "#c62828", fontSize: 12, marginBottom: 8 }}>⚠ {problem}</div>}
          <div style={{ display: "flex", gap: 8 }}>
            <button disabled={!!problem} onClick={() => showPreview(agreementHTML(agr))} style={{ ...btnPrimary, opacity: problem ? 0.5 : 1, cursor: problem ? "not-allowed" : "pointer" }}>🖨 Preview / Print agreement</button>
            <button onClick={() => setAgr(null)} style={btnSec}>Close</button>
          </div>
        </div>
      </div>
    );
  })();

  // ── Monthly Overview tab ──
  const [monthlySearch, setMonthlySearch] = useState("");
  const [monthFilter, setMonthFilter] = useState(today().slice(0,7)); // defaults to current month; "" = All Months
  const [statusFilter, setStatusFilter] = useState("remaining"); // remaining | paid | all

  // Small chips under "Received", one per payment: "02 Oct 2026 · 1,500 ×"
  const payChips = (loan, inst) => instPayments(inst).map((p) => (
    <span key={p.id} style={{ display: "inline-flex", alignItems: "center", gap: 3, background: "#f1f8e9", border: "1px solid #c5e1a5", borderRadius: 10, padding: "1px 3px 1px 7px", fontSize: 10, margin: "3px 4px 0 0", whiteSpace: "nowrap" }}>
      {fmtDate(p.date)} · {toNum(p.amount).toLocaleString()}{p.receivedBy ? ` · ${p.receivedBy}` : ""}
      <button title="Remove this payment" onClick={() => removePayment(loan.id, p.payId || p.id, `${fmtDate(p.date)} — ${fmt(p.amount)}`)}
        style={{ background: "none", border: "none", color: "#c62828", cursor: "pointer", fontSize: 13, padding: "0 3px", lineHeight: 1 }}>×</button>
    </span>
  ));
  // A payment always counts in the month of the date it was received.
  const partsText = (r) => fmtMonth(ymOf(r.date) || ymOf((r.parts[0] || {}).dueDate));
  const statusBadge = (inst, isOverdue) => {
    const rec = inst.balance !== undefined ? inst.received : instReceived(inst), rem = owedOf(inst);
    if (rem <= 0) return { text: "✅ Paid", bg: "#c8e6c9", fg: "#2e7d32" };
    if (isOverdue) return { text: rec > 0 ? "⚠ Overdue (part paid)" : "⚠ Overdue", bg: "#ffe0b2", fg: "#e65100" };
    if (rec > 0) return { text: "◐ Part paid", bg: "#e1f5fe", fg: "#0277bd" };
    return { text: "⏳ Pending", bg: "#fff9c4", fg: "#f57f17" };
  };

  if (tab === "monthly") {
    // Collect all months that appear in any loan's installments
    const curYM = today().slice(0, 7);
    const allMonths = new Set();
    loans.forEach(l => {
      const lg = loanLedger(l);
      lg.forEach(r => allMonths.add(r.ym));
      // a borrower who still owes money must show up in the current month even if no instalment falls in it
      if (lg.length && lg[lg.length - 1].balance > 0.004) allMonths.add(curYM);
    });
    const sortedMonths = Array.from(allMonths).sort().reverse();
    // If the chosen month has no data at all, fall back to the most recent
    // month with data instead of an empty screen.
    const displayMonths = monthFilter
      ? (sortedMonths.includes(monthFilter) ? [monthFilter] : sortedMonths.slice(0,1))
      : sortedMonths;

    const q = monthlySearch.trim().toLowerCase();
    const matches = (l) => !q || l.borrowerName?.toLowerCase().includes(q) || l.serialNo?.toLowerCase().includes(q);
    const now = new Date();
    const loansInOrder = [...loans].sort(bySerialThenDate);
    const monthData = displayMonths.map(ym => {
      const all = [];
      loansInOrder.forEach(l => {
        if (!matches(l)) return;
        const row = ledgerAt(l, ym, curYM);
        if (row) all.push({ loan: l, inst: monthInst(l, row) });
      });
      const owing = all.filter(({ inst }) => owedOf(inst) > 0.004);
      const cleared = all.filter(({ inst }) => owedOf(inst) <= 0.004);
      const shown = statusFilter === "remaining" ? owing : statusFilter === "paid" ? cleared : all;
      // payments whose DATE falls in this month (whatever instalment they were for)
      const received = [];
      loans.forEach(l => { if (matches(l)) loanPaymentRecords(l.installments).forEach(rc => { if ((rc.date || "").slice(0, 7) === ym) received.push({ loan: l, rec: rc }); }); });
      received.sort((a, b) => (b.rec.date || "").localeCompare(a.rec.date || ""));
      return { ym, all, owing, cleared, shown, received };
    });
    const counts = {
      remaining: monthData.reduce((a, m) => a + m.owing.length, 0),
      paid: monthData.reduce((a, m) => a + m.cleared.length, 0),
      all: monthData.reduce((a, m) => a + m.all.length, 0),
      received: monthData.reduce((a, m) => a + m.received.length, 0),
    };
    // One specific month: always show its card (so the totals are visible even when
    // everyone has paid). All months: only months that have something to list.
    const visibleMonths = monthFilter ? monthData : monthData.filter(m => (statusFilter === "received" ? m.received.length : m.shown.length) > 0);
    const monthTitle = (ym) => fmtMonth(ym);

    return (
      <div>
        {payDialog}
        {advDialog}
        {agrDialog}
        <PageHeader title="Loans — Monthly Tracker" sub="Who still has to pay this month's instalment — record each payment as it comes in" />
        <div style={{ display:"flex", gap:8, marginBottom:12, flexWrap:"wrap", alignItems:"center" }}>
          <select style={{ ...inp, margin:0, width:170, fontWeight:"bold" }} value={monthFilter ? (displayMonths[0] || "") : ""} onChange={e=>setMonthFilter(e.target.value)}>
            <option value="">All Months</option>
            {sortedMonths.map(ym => <option key={ym} value={ym}>{monthTitle(ym)}</option>)}
          </select>
          <input style={{ ...inp, flex:1, margin:0, minWidth:160 }} placeholder="Search borrower name or serial..." value={monthlySearch} onChange={e=>setMonthlySearch(e.target.value)} />
          <button onClick={()=>setTab("list")} style={btnSec}>← Back to Loans List</button>
        </div>

        {/* Remaining / Paid / All */}
        <div style={{ display:"flex", gap:6, marginBottom:14, flexWrap:"wrap", alignItems:"center" }}>
          {[["remaining","⏳ Still to pay"],["paid","✅ Paid"],["all","All"],["received","💵 Received this month"]].map(([k, lb]) => (
            <button key={k} onClick={() => setStatusFilter(k)}
              style={{ ...btnSec, fontSize: 13, background: statusFilter === k ? "#1565C0" : "#e3f2fd", color: statusFilter === k ? "white" : "#1565C0" }}>
              {lb} <b>({counts[k]})</b>
            </button>
          ))}
          <button onClick={() => {
            if (statusFilter === "received") {
              const rr = [["Date Received","Borrower","Serial","Amount","Month","Received By","Entered By"]];
              monthData.forEach(({ received }) => received.forEach(({ loan, rec }) => rr.push([fmtDate(rec.date), loan.borrowerName, loan.serialNo || "", rec.amount, partsText(rec), rec.receivedBy || "", rec.recordedBy || ""])));
              return downloadCSV(rr, "loan_payments_received.csv");
            }
            const rows = [["Month","Borrower","Serial","Due this month","Received this month","Still to pay","Status","Due Date","Last Payment Date"]];
            monthData.forEach(({ ym, shown }) => shown.forEach(({ loan, inst }) => {
              const rec = inst.received, rem = owedOf(inst);
              rows.push([fmtMonth(ym), loan.borrowerName, loan.serialNo, inst.amount, rec, rem, rem <= 0 ? "Paid" : rec > 0 ? "Part paid" : "Pending", fmtDate(inst.dueDate) || "—", fmtDate(inst.paidDate)||"—"]);
            }));
            downloadCSV(rows, "loan_monthly_tracker.csv");
          }} style={{ ...btnSec, marginLeft: "auto" }}>📊 Export CSV</button>
          <button onClick={() => {
            if (statusFilter === "received") {
              const rr = []; let tot = 0;
              monthData.forEach(({ received }) => received.forEach(({ loan, rec }) => { tot += rec.amount; rr.push([fmtDate(rec.date), loan.borrowerName, loan.serialNo || "—", fmt(rec.amount), partsText(rec), rec.receivedBy || "—"]); }));
              return showPreview(tableHTML(`Loan Payments Received — ${monthFilter && displayMonths[0] ? monthTitle(displayMonths[0]) : "All Months"}`, ["Date Received","Borrower","Serial","Amount","Month","Received By"], rr, ["", "", "Total", fmt(tot), "", ""]));
            }
            const rows = [];
            monthData.forEach(({ ym, shown }) => shown.forEach(({ loan, inst }) => {
              const rec = inst.received, rem = owedOf(inst);
              rows.push([fmtMonth(ym), loan.borrowerName, loan.serialNo||"—", fmt(inst.amount), fmt(rec), fmt(rem), rem <= 0 ? "✅ Paid" : rec > 0 ? "◐ Part paid" : "⏳ Pending"]);
            }));
            const what = statusFilter === "remaining" ? "Still to Pay" : statusFilter === "paid" ? "Paid" : "All";
            const label = `Monthly Loan Tracker — ${monthFilter && displayMonths[0] ? monthTitle(displayMonths[0]) : "All Months"} — ${what}`;
            showPreview(tableHTML(label, ["Month","Borrower","Serial","Due this month","Received this month","Still to pay","Status"], rows));
          }} style={btnSec}>🖨 Print</button>
          <button onClick={() => {
            if (!monthFilter || !displayMonths[0]) return confirm("Choose a month first (the month box on the left), then print its collection sheet.", null);
            const ym = displayMonths[0];
            const md = monthData.find((m) => m.ym === ym);
            const sheetRows = (md ? md.owing : []).map(({ loan, inst }) => {
              const thisPart = thisMonthPart(inst);
              const part = thisPart > 0 ? Math.min(inst.received, inst.due) : 0;
              return { loan, inst: { dueDate: inst.dueDate, amount: String(r2(thisPart + part)), paidAmount: part > 0 ? part : "" }, arrears: r2(owedOf(inst) - thisPart) };
            });
            if (!sheetRows.length) return confirm(`Nobody has an instalment left to collect for ${monthTitle(ym)}.`, null);
            showPreview(collectionSheetHTML(monthTitle(ym), sheetRows, user?.displayName));
          }} style={{ ...btnPrimary, background: "#6a1b9a" }}>📋 Collection Sheet (for workers)</button>
          <button onClick={()=>{
            const toLoan = loans.filter(matches);
            if (!toLoan.length) return;
            showPreview(toLoan.map(l => loanMonthlyHTML(l)).join('<div style="page-break-after:always"></div>'));
          }} style={btnSec}>🖨 Print Filtered Trackers</button>
        </div>

        {displayMonths.length === 0 && (
          <div style={{ background: "white", borderRadius: 12, padding: 40, textAlign: "center", color: "#667480" }}>No installment data yet. Create loans first.</div>
        )}
        {displayMonths.length > 0 && !visibleMonths.length && (
          <div style={{ background: "white", borderRadius: 12, padding: 40, textAlign: "center", color: "#2e7d32", fontWeight: "bold" }}>🎉 Nothing outstanding{q ? " for this search" : ""}.</div>
        )}

        {visibleMonths.map(({ ym, all, shown, received }) => {
          const [yr, mo] = ym.split("-");
          const totalDue = r2(all.reduce((a, { inst }) => a + inst.due, 0));
          const totalRec = r2(all.reduce((a, { inst }) => a + inst.received, 0));
          const totalRem = r2(all.reduce((a, { inst }) => a + owedOf(inst), 0));
          const clearedCount = all.filter(({ inst }) => owedOf(inst) <= 0.004).length;
          const allPaid = all.length > 0 && clearedCount === all.length;
          const mDate = new Date(yr, Number(mo)-1);
          const isPast = mDate < new Date(now.getFullYear(), now.getMonth());
          const isCurrent = mDate.getFullYear() === now.getFullYear() && mDate.getMonth() === now.getMonth();

          return (
            <div key={ym} style={{ background: "white", borderRadius: 12, marginBottom: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", overflow: "hidden" }}>
              {/* Month header */}
              <div style={{ background: allPaid ? "#e8f5e9" : isPast ? "#fff3e0" : isCurrent ? "#e3f2fd" : "#f5f5f5", padding: "14px 20px", display: "flex", alignItems: "center", gap: 16, flexWrap: "wrap" }}>
                <div style={{ flex: 1 }}>
                  <span style={{ fontWeight: "bold", fontSize: 16, color: allPaid ? "#2e7d32" : isPast ? "#e65100" : "#1565C0" }}>
                    {monthTitle(ym)}
                  </span>
                  {isCurrent && <span style={{ ...badge, background: "#1565C0", color: "white", marginLeft: 8 }}>Current Month</span>}
                  {isPast && all.length > 0 && !allPaid && <span style={{ ...badge, background: "#ff6f00", color: "white", marginLeft: 8 }}>⚠ Has Overdue</span>}
                  {allPaid && <span style={{ ...badge, background: "#2e7d32", color: "white", marginLeft: 8 }}>✓ All Paid</span>}
                </div>
                <div style={{ display: "flex", gap: 20, fontSize: 13, flexWrap: "wrap" }}>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ fontWeight: "bold", color: "#1565C0" }}>{fmt(totalDue)}</div>
                    <div style={{ fontSize: 10, color: "#666" }}>Due this month</div>
                  </div>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ fontWeight: "bold", color: "#2e7d32" }}>{fmt(totalRec)}</div>
                    <div style={{ fontSize: 10, color: "#666" }}>Received</div>
                  </div>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ fontWeight: "bold", color: totalRem > 0 ? "#c62828" : "#2e7d32" }}>{fmt(totalRem)}</div>
                    <div style={{ fontSize: 10, color: "#666" }}>Still to pay</div>
                  </div>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ fontWeight: "bold", color: "#555" }}>{clearedCount}/{all.length}</div>
                    <div style={{ fontSize: 10, color: "#666" }}>Paid/Total</div>
                  </div>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ fontWeight: "bold", color: "#00695c" }}>{fmt(received.reduce((a, x) => a + x.rec.amount, 0))}</div>
                    <div style={{ fontSize: 10, color: "#666" }}>Collected in {monthTitle(ym)}</div>
                  </div>
                </div>
              </div>

              {/* Progress bar */}
              <div style={{ height: 6, background: "#eee" }}>
                <div style={{ height: "100%", background: allPaid ? "#2e7d32" : "#1565C0", width: `${totalDue > 0 ? Math.min(100, Math.round((totalRec/totalDue)*100)) : 0}%`, transition: "width 0.3s" }} />
              </div>

              {statusFilter === "received" ? (
                /* Money that came in during this month, by the date it was received */
                <div style={{ padding: "0 0 4px" }}>
                  <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
                    <thead><tr style={{ background: "#fafafa", borderBottom: "1px solid #eee" }}>
                      {["Date Received","Borrower","Serial","Amount","Month","Received By",""].map((h, hi) => <th key={hi} style={{ ...th, fontSize: 11 }}>{h}</th>)}
                    </tr></thead>
                    <tbody>{received.map(({ loan, rec }) => (
                      <tr key={loan.id + rec.payId} style={{ borderBottom: "1px solid #f0f0f0" }}>
                        <td style={td}>{fmtDate(rec.date)}</td>
                        <td style={{ ...td, fontWeight: "bold" }}>
                          <button onClick={() => { setView(loan); setTab("list"); }} style={{ background: "none", border: "none", cursor: "pointer", color: "#1565C0", fontFamily: FONT, fontSize: 12, textDecoration: "underline", padding: 0 }}>{loan.borrowerName}</button>
                        </td>
                        <td style={{ ...td, color: "#1565C0", fontWeight: "bold", fontSize: 11 }}>{loan.serialNo || "—"}</td>
                        <td style={{ ...td, fontWeight: "bold", color: "#2e7d32" }}>{fmt(rec.amount)}</td>
                        <td style={td}>{partsText(rec)}</td>
                        <td style={td}>{rec.receivedBy || <span style={{ color: "#667480" }}>— (not recorded)</span>}</td>
                        <td style={td}><button title="Remove this payment" onClick={() => removePayment(loan.id, rec.payId, `${fmtDate(rec.date)} — ${fmt(rec.amount)}`)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>× Remove</button></td>
                      </tr>
                    ))}
                    {!received.length && (
                      <tr><td colSpan={7} style={{ textAlign: "center", padding: 18, color: "#667480" }}>No payments were received in {monthTitle(ym)}.</td></tr>
                    )}</tbody>
                  </table>
                </div>
              ) : (
              /* Instalments due this month */
              <div style={{ padding: "0 0 4px" }}>
                <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
                  <thead><tr style={{ background: "#fafafa", borderBottom: "1px solid #eee" }}>
                    {["Borrower","Serial","Due Date","Due this month","Received this month","Still to pay","Status","Action"].map(h => <th key={h} style={{ ...th, fontSize: 11 }}>{h}</th>)}
                  </tr></thead>
                  <tbody>{shown.map(({ loan, inst }) => {
                    const rec = inst.received;
                    const rem = owedOf(inst);
                    const isOverdue = rem > 0 && isPast;
                    const sb = statusBadge(inst, isOverdue);
                    return (
                      <tr key={inst.id} style={{ borderBottom: "1px solid #f0f0f0", background: rem <= 0 ? "#f9fff9" : isOverdue ? "#fff8f0" : "white" }}>
                        <td style={{ ...td, fontWeight: "bold" }}>
                          <button onClick={() => { setView(loan); setTab("list"); }} style={{ background: "none", border: "none", cursor: "pointer", color: "#1565C0", fontFamily: FONT, fontSize: 12, textDecoration: "underline", padding: 0 }}>{loan.borrowerName}</button>
                        </td>
                        <td style={{ ...td, color: "#1565C0", fontWeight: "bold", fontSize: 11 }}>{loan.serialNo || "—"}</td>
                        <td style={td}>{fmtDate(inst.dueDate) || "—"}</td>
                        <td style={{ ...td, fontWeight: "bold" }}>{fmt(inst.amount)}{inst.arrears > 0 && <div style={{ fontSize: 10, color: "#c62828", fontWeight: "normal" }}>+ {fmt(inst.arrears)} older</div>}</td>
                        <td style={td}>
                          <div>
                            <div style={{ color: rec > 0 ? "#2e7d32" : "#aaa", fontWeight: rec > 0 ? "bold" : "normal" }}>{rec > 0 ? fmt(rec) : "—"}</div>
                            <div>{payChips(loan, inst)}</div>
                          </div>
                        </td>
                        <td style={{ ...td, fontWeight: "bold", color: rem > 0 ? "#c62828" : "#2e7d32" }}>{fmt(rem)}</td>
                        <td style={td}>
                          <span style={{ ...badge, background: sb.bg, color: sb.fg, fontSize: 10 }}>{sb.text}</span>
                        </td>
                        <td style={td}>
                          {rem > 0
                            ? <button onClick={() => openPay(loan, inst)} style={{ ...btnSm, background: "#e8f5e9", color: "#2e7d32", fontSize: 11, padding: "5px 10px" }}>💰 Receive</button>
                            : <span style={{ fontSize: 11, color: "#2e7d32" }}>✓ Cleared</span>}
                        </td>
                      </tr>
                    );
                  })}
                  {!shown.length && (
                    <tr><td colSpan={8} style={{ textAlign: "center", padding: 18, color: statusFilter === "remaining" && all.length ? "#2e7d32" : "#aaa", fontWeight: statusFilter === "remaining" && all.length ? "bold" : "normal" }}>
                      {statusFilter === "remaining" && all.length ? `🎉 Everyone has paid their ${monthTitle(ym)} instalment.` : all.length ? "Nothing to show for this filter." : "No instalments due this month."}
                    </td></tr>
                  )}</tbody>
                </table>
              </div>
              )}
            </div>
          );
        })}
      </div>
    );
  }

  // ── Detail view for single loan ──
  if (view) {
    // Always read the live copy so a payment shows up the moment it is saved.
    const lv = loans.find(l => l.id === view.id) || view;
    const insts = lv.installments;
    const advs = advancesOf(lv);
    const totalPaid = r2(insts.reduce((a, i) => a + instReceived(i), 0));
    const remaining = r2(insts.reduce((a, i) => a + instRemaining(i), 0));
    const ledger = loanLedger(lv);
    const curYM = today().slice(0, 7);
    const overdueCount = ledger.filter(r => r.ym < curYM && r.balance > 0.004).length;
    const nextDue = ledger.find(r => r.balance > 0.004);
    const pctRecovered = toNum(lv.amount) > 0 ? Math.min(100, Math.round((totalPaid / toNum(lv.amount)) * 100)) : 0;

    return (
      <div>
        {payDialog}
        {advDialog}
        {agrDialog}
        <div style={{ display: "flex", gap: 10, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
          <button onClick={() => setView(null)} style={btnSec}>← Back</button>
          {remaining > 0
            ? <button onClick={() => openPay(lv, null)} style={{ ...btnPrimary, background: "#2e7d32" }}>💰 Receive Payment</button>
            : <span style={{ ...badge, background: "#2e7d32", color: "white", fontSize: 13, padding: "6px 14px" }}>✅ Loan Completed</span>}
          <button onClick={() => edit(lv)} style={btnPrimary}>Edit Loan</button>
          <button onClick={() => openAgr(lv)} style={btnSec}>📄 Agreement</button>
          <button onClick={() => openAdv(lv)} style={{ ...btnSec, background: "#e8f5e9", color: "#2e7d32", borderColor: "#a5d6a7" }}>➕ Give another loan</button>
          <button onClick={() => {
            const recs = loanPaymentRecords(insts).sort((a, b) => (a.date || "").localeCompare(b.date || ""));
            const total = recs.reduce((a, r) => a + r.amount, 0);
            showPreview(tableHTML(`Payment Records — ${lv.borrowerName} (Serial ${lv.serialNo || "N/A"})`,
              ["#","Date Received","Amount","Month","Received By","Entered By"],
              recs.map((r, i) => [i + 1, fmtDate(r.date), fmt(r.amount), partsText(r), r.receivedBy || "—", r.recordedBy || "—"]),
              ["", "Total", fmt(total), "", "", ""]));
          }} style={btnSec}>🧾 Print Payment Records</button>
          <button onClick={() => showPreview(loanMonthlyHTML(lv))} style={btnSec}>📅 Print Monthly Tracker</button>
          <button onClick={() => showPreview(tableHTML(`Loan Statement — ${lv.borrowerName}`,
            ["#","Month","Due this month","Received this month","Still to pay","Status","Payments (date · amount · received by)"],
            ledger.map((r,idx) => [idx+1, fmtMonth(r.ym), fmt(r.due), fmt(r.received), fmt(Math.max(0, r.balance)), r.balance <= 0.004 ? "Paid" : r.received > 0 ? "Part paid" : "Pending",
              r.payments.map((p) => `${fmtDate(p.date)} · ${toNum(p.amount).toLocaleString()} · ${String(p.receivedBy || "—").replace(/[<>&]/g, "")}`).join("<br/>") || "—"])))} style={btnSec}>🖨 Print Statement</button>
          <button onClick={() => {
            const rows = [["#","Month","Due this month","Received this month","Still to pay","Status","Payments"],
              ...ledger.map((r,idx) => [idx+1, fmtMonth(r.ym), r.due, r.received, Math.max(0, r.balance), r.balance <= 0.004 ? "Paid" : r.received > 0 ? "Part paid" : "Pending",
                r.payments.map((p) => `${fmtDate(p.date)} ${p.amount} ${p.receivedBy || ""}`).join(" | ")])];
            downloadCSV(rows, `loan_${lv.borrowerName}.csv`);
          }} style={btnSec}>📊 CSV</button>
        </div>

        <div style={{ background: "white", borderRadius: 10, padding: "10px 14px", marginBottom: 14, fontSize: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.08)" }}>
          <div style={{ fontWeight: "bold", color: "#1565C0", marginBottom: 4 }}>📒 Loan history{advs.length > 1 ? ` — ${advs.length} loans, total ${fmt(lv.amount)}` : ""}</div>
          {advs.map((a, k) => (
            <div key={a.id} style={{ padding: "3px 0", display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
              <span><b>#{k + 1}</b> · given <b>{fmtDate(a.date) || "—"}</b> · <b>{fmt(a.amount)}</b>{a.months ? ` · ${a.months} month${a.months !== 1 ? "s" : ""}` : ""}{a.purpose ? ` · ${a.purpose}` : ""}</span>
              {k === advs.length - 1 && advs.length > 1 && <button onClick={() => undoAdvance(lv)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>↩ Undo this loan</button>}
            </div>
          ))}
        </div>
        <div style={{ background: "white", borderRadius: 12, padding: 24, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          {/* Header */}
          <div style={{ display: "flex", alignItems: "center", gap: 14, borderBottom: "2px solid #1565C0", paddingBottom: 14, marginBottom: 20 }}>
            <Logo size={44} />
            <div>
              <div style={{ fontWeight: "bold", fontSize: 18, color: "#1565C0" }}>{lv.borrowerName} <span style={{ ...badge, background: lv.status === "Completed" ? "#c8e6c9" : lv.status === "Defaulted" ? "#ffebee" : "#e8f5e9", color: lv.status === "Completed" ? "#1b5e20" : lv.status === "Defaulted" ? "#c62828" : "#2e7d32", marginLeft: 6, verticalAlign: "middle" }}>{lv.status}</span></div>
              <div style={{ fontSize: 12, color: "#666" }}>Loan Account — First loan: {fmtDate(lv.date) || "N/A"} — Serial: {lv.serialNo || "N/A"} — CNIC: {lv.cnic || "N/A"} — 📞 {lv.phone || "N/A"}{lv.address ? ` — 📍 ${lv.address}` : ""}</div>
              {lv.purpose && <div style={{ fontSize: 12, color: "#888", marginTop: 2 }}>Purpose: {lv.purpose}</div>}
            </div>
            <div style={{ marginLeft: "auto", textAlign: "right" }}>
              <div style={{ fontSize: 22, fontWeight: "bold", color: "#1565C0" }}>{fmt(lv.amount)}</div>
              <div style={{ fontSize: 11, color: "#666" }}>Total Loan</div>
            </div>
          </div>

          {/* Summary cards */}
          <div className="roh-stats" style={{ display: "grid", gridTemplateColumns: "repeat(5,1fr)", gap: 10, marginBottom: 20 }}>
            {[
              ["Total Loan", fmt(lv.amount), "#1565C0"],
              ["Total Received", fmt(totalPaid), "#2e7d32"],
              ["Remaining", fmt(remaining), remaining > 0 ? "#c62828" : "#2e7d32"],
              ["Overdue", overdueCount > 0 ? "since " + fmtMonth(ledger.find(r => r.balance > 0.004 && r.ym < curYM).ym) : "None", overdueCount > 0 ? "#e65100" : "#aaa"],
              ["Next Due", nextDue ? (fmtDate(nextDue.dueDate) || fmtMonth(nextDue.ym)) : "All Done", nextDue ? "#6a1b9a" : "#2e7d32"],
            ].map(([l,v,c]) => (
              <div key={l} style={{ textAlign: "center", background: "#f9f9f9", borderRadius: 8, padding: "10px 6px", borderTop: `3px solid ${c}` }}>
                <div style={{ fontWeight: "bold", color: c, fontSize: 13 }}>{v}</div>
                <div style={{ fontSize: 10, color: "#666", marginTop: 2 }}>{l}</div>
              </div>
            ))}
          </div>

          {/* Recovery progress bar */}
          <div style={{ marginBottom: 20 }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
              <span style={{ color: "#2e7d32", fontWeight: "bold" }}>Recovery Progress</span>
              <span style={{ color: "#555" }}>{pctRecovered}% recovered</span>
            </div>
            <div style={{ background: "#eee", borderRadius: 8, height: 14, overflow: "hidden" }}>
              <div style={{ height: "100%", background: "linear-gradient(90deg,#1565C0,#2e7d32)", width: `${pctRecovered}%`, borderRadius: 8, transition: "width 0.4s" }} />
            </div>
          </div>

          {/* Installment timeline */}
          <h3 style={{ fontSize: 14, color: "#333", margin: "0 0 10px" }}>📅 Monthly Installment Timeline</h3>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
              <thead><tr style={{ background: "#e3f2fd" }}>
                {["#","Month","Due Date","Due this month","Received this month","Still to pay","Status","Action"].map(h => <th key={h} style={th}>{h}</th>)}
              </tr></thead>
              <tbody>{ledger.map((row, idx) => {
                const inst = monthInst(lv, row);
                const rec = inst.received;
                const rem = owedOf(inst);
                const isOverdue = rem > 0 && row.ym < curYM;
                const sb = statusBadge(inst, isOverdue);
                return (
                  <tr key={inst.id} style={{ borderBottom: "1px solid #eee", background: rem <= 0 ? "#f1f8e9" : isOverdue ? "#fff3e0" : "white" }}>
                    <td style={{ ...td, color: "#667480" }}>{idx+1}</td>
                    <td style={{ ...td, fontWeight: "bold" }}>{fmtMonth(row.ym)}
                      {(() => { const im = insts.find((i) => ymOf(i.dueDate) === row.ym && i.advanceId); const k = im ? advs.findIndex((a) => a.id === im.advanceId) : -1; return k > 0 ? <div style={{ fontSize: 9, fontWeight: "normal", color: "#6a1b9a" }}>Loan #{k + 1} · {fmtDate(advs[k].date)}</div> : null; })()}
                    </td>
                    <td style={td}>{fmtDate(inst.dueDate) || "—"}</td>
                    <td style={{ ...td, fontWeight: "bold", color: "#1565C0" }}>{fmt(row.due)}{row.arrears > 0 && <div style={{ fontSize: 10, color: "#c62828", fontWeight: "normal" }}>+ {fmt(row.arrears)} older</div>}</td>
                    <td style={td}>
                      <div>
                        <div style={{ color: rec > 0 ? "#2e7d32" : "#aaa", fontWeight: rec > 0 ? "bold" : "normal" }}>{rec > 0 ? fmt(rec) : "—"}</div>
                        <div>{payChips(lv, inst)}</div>
                      </div>
                    </td>
                    <td style={{ ...td, fontWeight: "bold", color: rem > 0 ? "#c62828" : "#2e7d32" }}>{fmt(rem)}{row.balance < -0.004 && <div style={{ fontSize: 10, color: "#2e7d32", fontWeight: "normal" }}>paid {fmt(-row.balance)} ahead</div>}</td>
                    <td style={td}>
                      <span style={{ ...badge, background: sb.bg, color: sb.fg }}>{sb.text}</span>
                    </td>
                    <td style={td}>
                      {rem > 0
                        ? <button onClick={() => openPay(lv, inst)} style={{ ...btnSm, background: "#e8f5e9", color: "#2e7d32", padding: "5px 10px", fontSize: 11 }}>💰 Receive</button>
                        : <span style={{ fontSize: 11, color: "#2e7d32" }}>✓ Cleared</span>}
                    </td>
                  </tr>
                );
              })}</tbody>
              <tfoot>
                <tr style={{ background: "#f5f5f5", fontWeight: "bold" }}>
                  <td colSpan={3} style={{ ...td, color: "#555" }}>TOTAL</td>
                  <td style={{ ...td, color: "#1565C0" }}>{fmt(lv.amount)}</td>
                  <td style={{ ...td, color: "#2e7d32" }}>{fmt(totalPaid)}</td>
                  <td style={{ ...td, color: "#c62828" }}>{fmt(remaining)}</td>
                  <td colSpan={2} style={td}>{loanPaymentRecords(insts).length} payment(s)</td>
                </tr>
              </tfoot>
            </table>
          </div>

          {/* Who received each payment */}
          <h3 style={{ fontSize: 14, color: "#333", margin: "24px 0 10px" }}>🧾 Payment Records — who received what</h3>
          {(() => {
            const recs = loanPaymentRecords(insts);
            if (!recs.length) return <div style={{ color: "#667480", fontSize: 12 }}>No payments recorded yet.</div>;
            return (
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
                  <thead><tr style={{ background: "#e0f2f1" }}>
                    {["Date Received","Amount","Month","Received By","Entered By",""].map((h, hi) => <th key={hi} style={th}>{h}</th>)}
                  </tr></thead>
                  <tbody>{recs.map((r) => (
                    <tr key={r.payId} style={{ borderBottom: "1px solid #eee" }}>
                      <td style={td}>{fmtDate(r.date)}</td>
                      <td style={{ ...td, fontWeight: "bold", color: "#2e7d32" }}>{fmt(r.amount)}</td>
                      <td style={td}>{partsText(r)}</td>
                      <td style={td}>{r.receivedBy || <span style={{ color: "#667480" }}>— (old record)</span>}</td>
                      <td style={{ ...td, color: "#777" }}>{r.recordedBy || "—"}</td>
                      <td style={td}><button onClick={() => removePayment(lv.id, r.payId, `${fmtDate(r.date)} — ${fmt(r.amount)}`)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>× Remove</button></td>
                    </tr>
                  ))}</tbody>
                  <tfoot><tr style={{ background: "#f5f5f5", fontWeight: "bold" }}>
                    <td style={td}>TOTAL</td><td style={{ ...td, color: "#2e7d32" }}>{fmt(recs.reduce((a, r) => a + r.amount, 0))}</td><td colSpan={4} style={td}>{recs.length} payment(s)</td>
                  </tr></tfoot>
                </table>
              </div>
            );
          })()}
        </div>
      </div>
    );
  }

  // ── Loans list ──
  return (
    <div>
      {payDialog}
        {advDialog}
        {agrDialog}
      <PageHeader title="Loans" sub="Manage loans with full monthly installment tracking" />

      {/* Quick stats */}
      {loans.length > 0 && (() => {
        const totalLoaned = loans.reduce((a,l) => a+toNum(l.amount), 0);
        const totalRecovered = r2(loans.reduce((a,l) => a+l.installments.reduce((b,i) => b+instReceived(i),0), 0));
        const totalOverdue = loans.filter(l => loanLedger(l).some(r => r.ym < today().slice(0,7) && r.balance > 0.004)).length;
        return (
          <div className="roh-stats" style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 12, marginBottom: 20 }}>
            {[["Total Loaned",fmt(totalLoaned),"#1565C0"],["Recovered",fmt(totalRecovered),"#2e7d32"],["Balance Due",fmt(r2(totalLoaned-totalRecovered)),"#c62828"],["Borrowers Overdue",String(totalOverdue),totalOverdue>0?"#e65100":"#2e7d32"]].map(([l,v,c])=>(
              <div key={l} style={{ background:"white",borderRadius:10,padding:"14px 16px",textAlign:"center",borderTop:`3px solid ${c}`,boxShadow:"0 2px 6px rgba(0,0,0,0.06)" }}>
                <div style={{ fontSize:18,fontWeight:"bold",color:c }}>{v}</div>
                <div style={{ fontSize:11,color:"#666",marginTop:3 }}>{l}</div>
              </div>
            ))}
          </div>
        );
      })()}

      <div className="roh-split" style={{ display: "grid", gridTemplateColumns: "340px 1fr", gap: 20 }}>
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <h3 style={{ margin: "0 0 16px", color: "#1565C0", fontSize: 15 }}>{editing ? "Edit Loan" : "New Loan"}</h3>
          {editing && (
            <div style={{ background: "#fff8e1", border: "1px solid #ffe082", borderRadius: 8, padding: "8px 10px", fontSize: 12, marginBottom: 12, lineHeight: 1.5 }}>
              Collected instalments are kept when you edit. If the borrower took <b>more money</b>, don't change the amount here — open the loan and press <b>➕ Give another loan</b>; it is added to this same record with its own date.
              {(form.advances || []).length > 1 && <div style={{ marginTop: 4, color: "#e65100" }}>This record holds {form.advances.length} loans, so its date, amount and months are locked here (see Loan history on the loan page).</div>}
            </div>
          )}
          <label style={lbl}>Date</label>
          <PickerInput type="date" style={inp} value={form.date} disabled={!!editing && (form.advances || []).length > 1} onChange={(e) => setForm({ ...form, date: e.target.value, installments: [] })} />
          <label style={lbl}>Serial No <span style={{ color: "#667480", fontWeight:"normal" }}>{editing ? "" : "(filled in automatically)"}</span></label>
          <input style={inp} value={form.serialNo}
            onChange={e => setForm({ ...form, serialNo: e.target.value })}
            placeholder={editing ? "" : `Auto: ${highestNo(loans) + 1}`}
          />
          <label style={lbl}>Borrower Name</label>
          <input style={inp} value={form.borrowerName} onChange={(e) => setForm({ ...form, borrowerName: e.target.value })} />
          <label style={lbl}>CNIC</label>
          <input style={inp} value={form.cnic} onChange={(e) => setForm({ ...form, cnic: e.target.value })} />
          <label style={lbl}>Phone</label>
          <input style={inp} value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} />
          {(() => {
            const ck = cnicKey(form.cnic), pk = phoneKey(form.phone);
            const others = loans.filter((l) => l.id !== editing && ((ck && cnicKey(l.cnic) === ck) || (pk && phoneKey(l.phone) === pk)));
            if (!others.length) return null;
            const open = others.filter((l) => l.status !== "Completed");
            return <div role="status" style={{ margin: "6px 0 10px", padding: "7px 10px", borderRadius: 8, fontSize: 12.5, background: "#fff3e0", color: "#e65100", border: "1px solid #ffcc80" }}>⚠️ This {ck && others.some((l) => cnicKey(l.cnic) === ck) ? "CNIC" : "phone number"} already has {others.length} loan{others.length > 1 ? "s" : ""}: {others.slice(0, 3).map((l) => `${l.borrowerName} (no. ${l.serialNo || "—"}, ${l.status || "Active"})`).join(", ")}{open.length ? ` — ${open.length} not yet completed.` : "."}</div>;
          })()}
          <label style={lbl}>Address</label>
          <input style={inp} value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} placeholder="Borrower's address" />
          <label style={lbl}>Loan Amount (Rs.)</label>
          <input type="number" style={inp} value={form.amount} disabled={!!editing && (form.advances || []).length > 1} onChange={(e) => setForm({ ...form, amount: e.target.value, installments: [] })} />
          <label style={lbl}>Repayment Months</label>
          <input type="number" style={inp} value={form.months} min={1} disabled={!!editing && (form.advances || []).length > 1} onChange={(e) => setForm({ ...form, months: e.target.value, installments: [] })} />
          <label style={lbl}>Purpose</label>
          <textarea style={{ ...inp, height: 50, resize: "vertical" }} value={form.purpose} onChange={(e) => setForm({ ...form, purpose: e.target.value })} />
          <label style={lbl}>Status</label>
          <select style={inp} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>
            {["Active", "Completed", "Defaulted"].map((s) => <option key={s}>{s}</option>)}
          </select>
          <div style={{ display: "flex", gap: 8, marginTop: 4 }}>
            <button onClick={() => save()} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing ? "Update" : "Create Loan")}</button>
            {editing && <button onClick={() => { setForm({ id: "", date: today(), serialNo: "", borrowerName: "", cnic: "", phone: "", address: "", amount: "", months: 12, purpose: "", status: "Active", installments: [] }); setEditing(null); }} style={btnSec}>Cancel</button>}
          </div>
        </div>

        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 14, flexWrap:"wrap" }}>
            <input style={{ ...inp, flex:1, margin:0, minWidth:180 }} placeholder="Search borrower, CNIC, phone, or serial no..." value={loanSearch} onChange={e=>setLoanSearch(e.target.value)} />
            <button onClick={() => setTab("monthly")} style={{ ...btnPrimary, fontSize: 13 }}>📅 Monthly Tracker View</button>
            <button onClick={() => {
              // Print borrowers list as a clean table — includes the same
              // Overdue / Next Due / % Recovered figures shown on each
              // loan's own detail page, so this list gives a full recovery
              // and pendency summary across every loan at a glance.
              const today = localISO(new Date());
              showPreview(tableHTML("Loans — Borrowers List (Recovery & Pendency Summary)",
                ["#","Date","Serial","Borrower Name","CNIC","Phone","Loan Amount","Received","Remaining","Overdue","Next Due","% Recovered","Status"],
                filteredLoans.map((l,i) => {
                  const insts = l.installments || [];
                  const totalRec = r2(insts.reduce((a,inst)=>a+instReceived(inst),0));
                  const rem = Math.max(0, r2(toNum(l.amount) - totalRec));
                  const lg = loanLedger(l);
                  const overdueCount = lg.filter(r=>r.ym < today.slice(0,7) && r.balance > 0.004).length;
                  const nextDue = lg.find(r=>r.balance > 0.004);
                  const pct = toNum(l.amount) > 0 ? Math.min(100, Math.round((totalRec/toNum(l.amount))*100)) : 0;
                  return [i+1, fmtDate(l.date), l.serialNo||"—", l.borrowerName, l.cnic||"—", l.phone||"—",
                    "Rs. "+toNum(l.amount).toLocaleString(),
                    "Rs. "+totalRec.toLocaleString(),
                    "Rs. "+rem.toLocaleString(),
                    overdueCount > 0 ? `Overdue since ${fmtMonth(lg.find(r=>r.balance > 0.004).ym)}` : "—",
                    nextDue ? (fmtDate(nextDue.dueDate) || fmtMonth(nextDue.ym)) : "All Paid",
                    `${pct}%`,
                    l.status];
                }),
                ["","","","","","","Total", "Rs. "+r2(filteredLoans.reduce((a,l)=>a+(l.installments||[]).reduce((x,inst)=>x+instReceived(inst),0),0)).toLocaleString(), "", "", "", "", ""]
              ));
            }} style={{ ...btnSec, fontSize: 13 }}>🖨 Print Borrowers List</button>
            <button onClick={() => openAgr(null)} style={{ ...btnSec, fontSize: 13 }}>📄 New Agreement (loan / goods)</button>
            {loans.some((l) => !String(l.serialNo || "").trim()) && <button onClick={() => confirm(`Give a serial number to the ${loans.filter((l) => !String(l.serialNo || "").trim()).length} loan(s) that have none?\n\nThey are numbered oldest first, continuing after ${highestNo(loans)}. Existing numbers are not changed.`, async () => { try { const n = await numberMissing("loans", loans); confirm(`✅ ${n} loan(s) numbered.`, null); } catch (e) { confirm("Could not number the loans — check your connection and try again.", null); } })} style={{ ...btnSec, fontSize: 13 }}>🔢 Number old loans</button>}
            <button onClick={() => {
              // Print each loan's monthly tracker as a separate page
              if (!filteredLoans.length) return;
              const pages = filteredLoans.map(l => loanMonthlyHTML(l)).join('<div style="page-break-after:always"></div>');
              showPreview(pages);
            }} style={{ ...btnSec, fontSize: 13 }}>📋 Print All Monthly Trackers</button>
            <button onClick={() => {
              const rows = [["#","Date","Serial","Borrower","CNIC","Phone","Address","Loan Amount","Monthly","Received","Remaining","Status"],
                ...filteredLoans.map((l,i) => {
                  const totalRec = r2(l.installments.reduce((a,inst)=>a+instReceived(inst),0));
                  const mr = loanLedger(l).find(r => r.balance > 0.004 && r.due > 0);
                  return [i+1,fmtDate(l.date),l.serialNo||"",l.borrowerName,l.cnic||"",l.phone||"",l.address||"",l.amount,
                    mr ? mr.due : "",totalRec,Math.max(0, r2(toNum(l.amount)-totalRec)),l.status];
                })];
              downloadCSV(rows,"loans_borrowers.csv");
            }} style={{ ...btnSec, fontSize: 13 }}>📊 CSV</button>
            <ExcelImportButton
              moduleTitle="Loans"
              collectionName="loans"
              columns={[
                { key: "date", label: "Date", required: true, type: "date", note: "e.g. 02 Oct 2026 (YYYY-MM-DD and DD/MM/YYYY also work)" },
                { key: "serialNo", label: "Serial", required: false, type: "text", note: "Optional serial/case reference" },
                { key: "borrowerName", label: "Borrower", required: true, type: "text", note: "Full name of the borrower" },
                { key: "cnic", label: "CNIC", required: false, type: "text", note: "National ID number — used together with Borrower to detect duplicates" },
                { key: "phone", label: "Phone", required: false, type: "text", note: "Contact number" },
                { key: "address", label: "Address", required: false, type: "text", note: "Home/business address" },
                { key: "amount", label: "Loan Amount", required: true, type: "number", note: "Numeric value only, no currency symbols or commas" },
                { key: "months", label: "Months", required: false, type: "number", note: "Repayment period in months. Defaults to 12 if left blank." },
              ]}
              uniqueKeys={["borrowerName", "cnic"]}
              existingList={loans}
              buildRecord={(record) => {
                const months = Number(record.months) || 12;
                const installments = genInstallments(record.amount, months, record.date);
                return { ...record, months, purpose: "", status: "Active", installments };
              }}
              demoRows={[
                { date: "2026-01-05", serialNo: "26/3", borrowerName: "Bilal Ahmed", cnic: "35201-1234567-1", phone: "03211234567", address: "Lahore", amount: "50000", months: "10" },
                { date: "2026-01-06", serialNo: "26/4", borrowerName: "Sadia Rehman", cnic: "35201-7654321-2", phone: "03219876543", address: "Karachi", amount: "30000", months: "6" },
              ]}
            />
          </div>
          {loanSearch && <div style={{ fontSize:12, color:"#888", marginBottom:8 }}>{filteredLoans.length} of {loans.length} loans match "{loanSearch}"</div>}
          <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
            <thead><tr style={{ background: "#ede7f6" }}>
              {["Date","Serial","Borrower","Loan Amount","Monthly","Received","Remaining","Recovered","Status","Actions"].map((h) => <th key={h} style={th}>{h}</th>)}
            </tr></thead>
            <tbody>{filteredLoans.map((l) => {
              const totalRec = r2(l.installments.reduce((a,i) => a+instReceived(i),0));
              const rem = Math.max(0, r2(toNum(l.amount) - totalRec));
              const pct = toNum(l.amount) > 0 ? Math.min(100, Math.round((totalRec / toNum(l.amount)) * 100)) : 0;
              const lg = loanLedger(l);
              const hasOverdue = lg.some(r => r.ym < today().slice(0,7) && r.balance > 0.004);
              const monthlyRow = lg.find(r => r.balance > 0.004 && r.due > 0) || lg.filter(r => r.due > 0).slice(-1)[0];
              return (
                <tr key={l.id} style={{ borderBottom: "1px solid #eee", background: hasOverdue ? "#fff8f0" : "white" }}>
                  <td style={td}>{fmtDate(l.date)}</td>
                  <td style={{ ...td, color: "#1565C0", fontWeight: "bold" }}>{l.serialNo || "—"}</td>
                  <td style={td}>
                    <button onClick={() => setView(l)} style={{ background: "none", border: "none", cursor: "pointer", color: "#1565C0", fontFamily: FONT, fontSize: 12, textDecoration: "underline", padding: 0 }}>{l.borrowerName}</button>
                    {hasOverdue && <span style={{ ...badge, background: "#ff6f00", color: "white", marginLeft: 4, fontSize: 9 }}>OVERDUE</span>}
                  </td>
                  <td style={{ ...td, fontWeight: "bold" }}>{fmt(l.amount)}</td>
                  <td style={td}>{monthlyRow ? fmt(monthlyRow.due) : "—"}</td>
                  <td style={{ ...td, color: "#2e7d32", fontWeight: "bold" }}>{fmt(totalRec)}</td>
                  <td style={{ ...td, color: rem > 0 ? "#c62828" : "#2e7d32", fontWeight: "bold" }}>{fmt(rem)}</td>
                  <td style={td}>
                    <div style={{ background: "#eee", borderRadius: 4, height: 8, width: 80 }}>
                      <div style={{ background: pct === 100 ? "#2e7d32" : "#1565C0", width: `${pct}%`, height: "100%", borderRadius: 4 }} />
                    </div>
                    <div style={{ fontSize: 10, marginTop: 2 }}>{pct}%</div>
                  </td>
                  <td style={td}><span style={{ ...badge, background: l.status === "Active" ? "#e8f5e9" : l.status === "Completed" ? "#c8e6c9" : "#ffebee", color: l.status === "Active" ? "#2e7d32" : l.status === "Completed" ? "#1b5e20" : "#c62828" }}>{l.status}</span></td>
                  <td style={td}>
                    <button onClick={() => edit(l)} style={btnSm}>Edit</button>
                    <button onClick={() => openAgr(l)} title="Print the agreement form" style={btnSm}>📄</button>
                    <button onClick={() => openAdv(l)} title="The borrower took more money — add another loan to this record" style={{ ...btnSm, background: "#e8f5e9", color: "#2e7d32" }}>+ Loan</button>
                    <button onClick={() => del(l.id)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>Del</button>
                  </td>
                </tr>
              );
            })}{!filteredLoans.length && <tr><td colSpan={10} style={{ textAlign: "center", padding: 20, color: "#667480" }}>{loans.length ? "No loans match your search." : "No loans yet. Create one using the form."}</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}



// ── Donation Summary Print HTML ──────────────────────────────────────────────
function donationSummaryHTML(mode, records, byPurpose, grandTotal) {
  const today_str = fmtDate(new Date());
  const sortedPurposes = Object.entries(byPurpose).sort((a,b)=>b[1].total-a[1].total);

  const briefRows = sortedPurposes.map(([p,v],i)=>`
    <tr>
      <td>${i+1}</td>
      <td style="font-weight:bold">${p}</td>
      <td style="text-align:center">${v.count}</td>
      <td style="text-align:right;font-weight:bold;color:#c2185b">Rs. ${v.total.toLocaleString()}</td>
    </tr>`).join("");

  const detailedSections = sortedPurposes.map(([p,v])=>`
    <div style="margin-bottom:20px;page-break-inside:avoid">
      <div style="background:#c2185b;color:white;padding:6px 10px;font-weight:bold;font-size:12px;border-radius:4px 4px 0 0">
        ${p} — ${v.count} donation${v.count!==1?"s":""} — Rs. ${v.total.toLocaleString()}
      </div>
      <table style="width:100%;border-collapse:collapse;font-size:10px">
        <thead><tr style="background:#fce4ec">
          <th style="padding:5px 8px;border:1px solid #ddd">#</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Date</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Donor</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Type</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Method</th>
          <th style="padding:5px 8px;border:1px solid #ddd;text-align:right">Amount</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Received By</th>
          <th style="padding:5px 8px;border:1px solid #ddd">Notes</th>
        </tr></thead>
        <tbody>
          ${v.entries.map((d,i)=>`<tr style="background:${i%2===0?"white":"#fff9fb"}">
            <td style="padding:4px 8px;border:1px solid #eee">${i+1}</td>
            <td style="padding:4px 8px;border:1px solid #eee">${fmtDate(d.date)}</td>
            <td style="padding:4px 8px;border:1px solid #eee;font-weight:bold">${d.anonymous?"Anonymous":d.donorName||"—"}</td>
            <td style="padding:4px 8px;border:1px solid #eee">${d.category}</td>
            <td style="padding:4px 8px;border:1px solid #eee">${d.method}</td>
            <td style="padding:4px 8px;border:1px solid #eee;text-align:right;font-weight:bold;color:#c2185b">Rs. ${toNum(d.amount).toLocaleString()}</td>
            <td style="padding:4px 8px;border:1px solid #eee">${d.receivedBy||"—"}</td>
            <td style="padding:4px 8px;border:1px solid #eee">${d.notes||"—"}</td>
          </tr>`).join("")}
          <tr style="background:#fce4ec;font-weight:bold">
            <td colspan="5" style="padding:5px 8px;border:1px solid #ddd;text-align:right">Purpose Total:</td>
            <td style="padding:5px 8px;border:1px solid #ddd;text-align:right;color:#c2185b">Rs. ${v.total.toLocaleString()}</td>
            <td colspan="2" style="border:1px solid #ddd"></td>
          </tr>
        </tbody>
      </table>
    </div>`).join("");

  return `<!DOCTYPE html><html><head><meta charset="utf-8">
<title>Donation ${mode==="brief"?"Brief":"Detailed"} Summary — Ray of Hope</title>
<style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}body{font-family:"Jameel Noori Nastaleeq",Arial,sans-serif;margin:0;font-size:11px;color:#111}
@page{size:A4;margin:10mm}
.header{display:flex;align-items:center;gap:14px;border-bottom:3px solid #c2185b;padding-bottom:12px;margin-bottom:16px}
.logo{width:46px;height:46px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:17px;color:#D32F2F;font-weight:bold;flex-shrink:0}
h1{font-size:17px;color:#c2185b;margin:0 0 2px}
table{width:100%;border-collapse:collapse}
th{background:#c2185b;color:white;padding:6px 8px;text-align:left;font-size:10px}
td{border-bottom:1px solid #eee;padding:5px 8px}
.grand{background:#c2185b;color:white;font-weight:bold;font-size:13px}
</style></head><body>
<div class="header">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
  <div>
    <div style="font-size:9px;color:#888">RAY OF HOPE FOUNDATION</div>
    <h1>Donations — ${mode==="brief"?"Brief Summary":"Detailed Summary"}</h1>
    <div style="font-size:10px;color:#666">Printed: ${today_str}${prepLine()} | ${records.length} records | Grand Total: Rs. ${grandTotal.toLocaleString()}</div>
  </div>
</div>

${mode==="brief" ? `
<table>
  <thead><tr><th>#</th><th>Purpose</th><th style="text-align:center">No. of Donations</th><th style="text-align:right">Total Amount</th></tr></thead>
  <tbody>${briefRows}</tbody>
  <tfoot><tr class="grand">
    <td colspan="2" style="padding:8px">Grand Total</td>
    <td style="padding:8px;text-align:center">${records.length}</td>
    <td style="padding:8px;text-align:right">Rs. ${grandTotal.toLocaleString()}</td>
  </tr></tfoot>
</table>` : `${detailedSections}
<div class="grand" style="padding:10px;text-align:right;margin-top:10px;border-radius:4px">
  Grand Total: Rs. ${grandTotal.toLocaleString()} (${records.length} donations)
</div>`}

<div style="margin-top:30px;display:grid;grid-template-columns:1fr 1fr;gap:40px">
  <div><div style="height:24px"></div><div style="border-top:1px solid #333;padding-top:4px;font-size:10px">Assistant Director<br/>Ray of Hope Foundation</div></div>
  <div><div style="height:24px"></div><div style="border-top:1px solid #333;padding-top:4px;font-size:10px;text-align:right">Deputy Director<br/>Ray of Hope Foundation</div></div>
</div>
<div style="margin-top:10px;font-size:8px;color:#aaa;text-align:center">Ray of Hope NGO Management — ${today_str}</div>
</body></html>`;
}

// ── Donations hub: all donations · special campaigns · monthly donors ───────────
function DonationsHub(props) {
  const [tab, setTab] = useState("all");
  const tabs = [["all", "💝 All Donations"], ["campaigns", "🎯 Campaigns"], ["monthly", "🔁 Monthly Donors"]];
  return (
    <div>
      <div style={{ display: "flex", gap: 6, marginBottom: 16, flexWrap: "wrap" }}>
        {tabs.map(([k, l]) => (
          <button key={k} onClick={() => { setTab(k); window.scrollTo(0, 0); }}
            style={{ ...btnSec, fontSize: 13, background: tab === k ? "#c2185b" : "#fce4ec", color: tab === k ? "white" : "#c2185b", border: "1px solid #f48fb1" }}>{l}</button>
        ))}
      </div>
      {tab === "all" && <DonationsPage {...props} />}
      {tab === "campaigns" && <CampaignsPanel {...props} />}
      {tab === "monthly" && <MonthlyDonorsPanel {...props} />}
    </div>
  );
}

// Who may add / edit. Every other tab lets any signed-in user edit, so only an account that is
// explicitly set to "Viewer" in Users is read-only. (Role names are compared ignoring capitals,
// and an account that has no profile yet is not locked out.)
const canEditData = (user) => !(String(user?.role || "").trim().toLowerCase() === "viewer" && !user?.noProfile);
const isAdminRole = (user) => String(user?.role || "").trim().toLowerCase() === "admin" || !!user?.noProfile;
const NGO_MONEY = (n) => toNum(n).toLocaleString("en-PK", { maximumFractionDigits: 2 });
const donationBase = (extra) => ({ accountRef: "", inKindDetails: "", anonymous: false, ...extra });

function CampaignsPanel({ donations, campaigns = [], pledges = [], crud, user }) {
  const confirm = useConfirm();
  const showPreview = usePrint();
  const canEdit = canEditData(user);
  const BLANK = { id: "", name: "", description: "", targetAmount: "", unitName: "", targetUnits: "", startDate: today(), status: "Active" };
  const [form, setForm] = useState(null);       // campaign form (null = hidden)
  const [openId, setOpenId] = useState(null);   // campaign being viewed
  const [donorForm, setDonorForm] = useState(null);
  const [recv, setRecv] = useState(null);       // receive-money dialog
  const [saving, setSaving] = useState(false);

  // Everything is counted from the donation records themselves, so nothing can drift.
  const statsOf = (c) => {
    const mine = donations.filter((d) => d.campaignId === c.id);
    const arranged = r2(mine.reduce((a, d) => a + toNum(d.amount), 0));
    const target = toNum(c.targetAmount);
    const promised = r2(pledges.filter((p) => p.campaignId === c.id).reduce((a, p) => a + toNum(p.promised), 0));
    const rate = toNum(c.targetUnits) > 0 && target > 0 ? target / toNum(c.targetUnits) : 0; // Rs per unit
    return { mine, arranged, target, remaining: Math.max(0, r2(target - arranged)), pct: target > 0 ? Math.min(100, Math.round((arranged / target) * 100)) : 0, promised,
      unitsDone: rate ? Math.round((arranged / rate) * 1000) / 1000 : 0, unitsLeft: rate ? Math.max(0, Math.round(((target - arranged) / rate) * 1000) / 1000) : 0, rate };
  };

  const saveCampaign = async () => {
    if (saving) return;
    if (!form.name.trim()) return confirm("Give the campaign a name.", null);
    if (!(toNum(form.targetAmount) > 0)) return confirm("Enter the target amount to be collected.", null);
    setSaving(true);
    try {
      await crud.campaigns.save({ ...form, name: form.name.trim(), targetAmount: String(toNum(form.targetAmount)), targetUnits: form.targetUnits === "" ? "" : String(toNum(form.targetUnits)) });
      setForm(null);
    } finally { setSaving(false); }
  };
  const delCampaign = (c) => confirm(`Delete the campaign "${c.name}" and its donor list?\n\nThe donations already received stay in the Donations list (they are only un-linked from this campaign).`, async () => {
    for (const p of pledges.filter((x) => x.campaignId === c.id)) await crud.pledges.remove(p.id);
    for (const d of donations.filter((x) => x.campaignId === c.id)) await crud.donations.save({ ...d, campaignId: "", pledgeId: "" });
    await crud.campaigns.remove(c.id);
    setOpenId(null);
  }, true);

  const saveDonor = async () => {
    if (saving) return;
    if (!donorForm.donorName.trim()) return confirm("Enter the donor's name.", null);
    setSaving(true);
    try {
      await crud.pledges.save({ ...donorForm, donorName: donorForm.donorName.trim(), promised: donorForm.promised === "" ? "" : String(toNum(donorForm.promised)) });
      setDonorForm(null);
    } finally { setSaving(false); }
  };
  const delDonor = (p, st) => confirm(`Remove "${p.donorName}" from this campaign's donor list?${st ? "\n\nTheir received donations stay in the campaign total (listed under Other contributions)." : ""}`, async () => {
    for (const d of donations.filter((x) => x.pledgeId === p.id)) await crud.donations.save({ ...d, pledgeId: "" });
    await crud.pledges.remove(p.id);
  }, true);

  const submitRecv = async () => {
    if (saving) return;
    const amt = r2(toNum(recv.amount));
    if (!(amt > 0)) return confirm("Enter the amount received.", null);
    if (!recv.date) return confirm("Choose the date received.", null);
    if (!recv.receivedBy.trim()) return confirm("Enter who received the money.", null);
    const c = campaigns.find((x) => x.id === recv.campaignId);
    setSaving(true);
    try {
      await crud.donations.save(donationBase({
        date: recv.date, donorName: recv.donorName, donorPhone: recv.donorPhone || "", category: "Campaign", method: recv.method, amount: String(amt),
        receivedBy: recv.receivedBy.trim(), notes: recv.notes || "", purpose: c ? c.name : "Campaign", campaignId: recv.campaignId, pledgeId: recv.pledgeId || "",
      }));
      setRecv(null);
    } finally { setSaving(false); }
  };
  const removeContribution = (d) => confirm(`Remove this donation?\n\n${fmtDate(d.date)} — ${fmt(d.amount)} from ${d.donorName || "—"}\n\nIt is deleted from the Donations list as well.`, () => crud.donations.remove(d.id), true);

  const card = { background: "white", borderRadius: 12, padding: 18, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
  const bar = (pct) => (<div style={{ background: "#eee", borderRadius: 8, height: 12, overflow: "hidden" }}><div style={{ width: pct + "%", height: "100%", background: pct >= 100 ? "#2e7d32" : "linear-gradient(90deg,#c2185b,#f06292)" }} /></div>);

  // ── Receive dialog ──
  const recvDialog = recv && (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 12 }}>
      <div style={{ background: "white", borderRadius: 14, padding: 22, width: 400, maxWidth: "100%", maxHeight: "92vh", overflowY: "auto" }}>
        <h3 style={{ margin: "0 0 4px", color: "#c2185b", fontSize: 17 }}>💰 Receive donation</h3>
        <div style={{ fontSize: 12, color: "#666", marginBottom: 12 }}><b>{recv.donorName}</b>{recv.promised ? ` · promised ${fmt(recv.promised)}` : ""}</div>
        <label style={lbl}>Amount (Rs.)</label>
        <input type="number" inputMode="decimal" autoFocus style={inp} value={recv.amount} onChange={(e) => setRecv({ ...recv, amount: e.target.value })} />
        <label style={lbl}>Date received</label>
        <PickerInput type="date" style={inp} value={recv.date} onChange={(e) => setRecv({ ...recv, date: e.target.value })} />
        <label style={lbl}>Payment method</label>
        <select style={inp} value={recv.method} onChange={(e) => setRecv({ ...recv, method: e.target.value })}>{DON_METHODS.map((m) => <option key={m}>{m}</option>)}</select>
        <label style={lbl}>Received by *</label>
        <input style={inp} value={recv.receivedBy} onChange={(e) => setRecv({ ...recv, receivedBy: e.target.value })} />
        <label style={lbl}>Notes</label>
        <input style={inp} value={recv.notes} onChange={(e) => setRecv({ ...recv, notes: e.target.value })} />
        <div style={{ display: "flex", gap: 8 }}>
          <button disabled={saving} onClick={submitRecv} style={{ ...btnPrimary, background: "#c2185b" }}>{saving ? "Saving..." : "Save donation"}</button>
          <button disabled={saving} onClick={() => setRecv(null)} style={btnSec}>Cancel</button>
        </div>
      </div>
    </div>
  );
  const openRecv = (c, p) => setRecv({ campaignId: c.id, pledgeId: p ? p.id : "", donorName: p ? p.donorName : "", donorPhone: p ? p.phone : "", promised: p ? p.promised : "", amount: p ? String(Math.max(0, r2(toNum(p.promised) - donations.filter((d) => d.pledgeId === p.id).reduce((a, d) => a + toNum(d.amount), 0))) || "") : "", date: today(), method: "By Hand / Cash", receivedBy: user?.displayName || "", notes: "" });

  // ── One campaign ──
  const open = campaigns.find((c) => c.id === openId);
  if (open) {
    const st = statsOf(open);
    const myPledges = pledges.filter((p) => p.campaignId === open.id).sort((a, b) => (a.donorName || "").localeCompare(b.donorName || ""));
    const rows = myPledges.map((p) => {
      const got = donations.filter((d) => d.pledgeId === p.id && d.campaignId === open.id).sort((a, b) => (a.date || "").localeCompare(b.date || ""));
      const sum = r2(got.reduce((a, d) => a + toNum(d.amount), 0));
      return { p, got, sum, pending: Math.max(0, r2(toNum(p.promised) - sum)) };
    });
    const linkedIds = new Set(myPledges.map((p) => p.id));
    const others = st.mine.filter((d) => !d.pledgeId || !linkedIds.has(d.pledgeId));
    const othersSum = r2(others.reduce((a, d) => a + toNum(d.amount), 0));
    const printIt = () => showPreview(tableHTML(`Campaign — ${open.name} (Target ${fmt(st.target)} · Arranged ${fmt(st.arranged)} · Remaining ${fmt(st.remaining)})`,
      ["#", "Donor", "Reference", "Mobile", "Promised", "Donated", "Pending", "Dates"],
      [...rows.map((r, i) => [i + 1, r.p.donorName, r.p.reference || "", r.p.phone || "", r.p.promised ? fmt(r.p.promised) : "—", fmt(r.sum), r.pending > 0 ? fmt(r.pending) : "—", r.got.map((d) => fmtDate(d.date)).join(", ") || "—"]),
        ...(others.length ? [["", "Other contributions", "", "", "—", fmt(othersSum), "—", ""]] : [])],
      ["", "TOTAL", "", "", fmt(st.promised), fmt(st.arranged), "", ""]));
    const csvIt = () => downloadCSV([["Donor", "Reference", "Mobile", "Promised", "Donated", "Pending", "Dates"],
      ...rows.map((r) => [r.p.donorName, r.p.reference || "", r.p.phone || "", r.p.promised || "", r.sum, r.pending, r.got.map((d) => fmtDate(d.date)).join(" | ")]),
      ...(others.length ? [["Other contributions", "", "", "", othersSum, "", ""]] : [])], `campaign_${open.name}.csv`);
    return (
      <div>
        {recvDialog}
        <div style={{ display: "flex", gap: 8, marginBottom: 14, flexWrap: "wrap" }}>
          <button style={btnSec} onClick={() => { setOpenId(null); setDonorForm(null); }}>← All campaigns</button>
          {canEdit && <button style={btnSec} onClick={() => setForm({ ...BLANK, ...open })}>Edit campaign</button>}
          <button style={btnSec} onClick={printIt}>🖨 Print</button>
          <button style={btnSec} onClick={csvIt}>📊 CSV</button>
          {canEdit && <button style={{ ...btnSm, background: "#ffebee", color: "#c62828", padding: "8px 12px" }} onClick={() => delCampaign(open)}>Delete</button>}
        </div>
        <div style={card}>
          <div style={{ fontWeight: "bold", fontSize: 18, color: "#c2185b" }}>🎯 {open.name} {open.status === "Closed" && <span style={{ ...badge, background: "#eee", color: "#666" }}>Closed</span>}</div>
          {open.description && <div style={{ fontSize: 12, color: "#666", margin: "2px 0 8px" }}>{open.description}</div>}
          <div className="roh-stats" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 10, margin: "10px 0" }}>
            {[["Target", fmt(st.target), open.unitName && toNum(open.targetUnits) ? `${NGO_MONEY(open.targetUnits)} ${open.unitName}` : "", "#1565C0"],
              ["Arranged", fmt(st.arranged), st.rate ? `${NGO_MONEY(st.unitsDone)} ${open.unitName}` : "", "#2e7d32"],
              ["Remaining", fmt(st.remaining), st.rate ? `${NGO_MONEY(st.unitsLeft)} ${open.unitName}` : "", "#c62828"],
              ["Promised (donor list)", fmt(st.promised), `still to come ${fmt(Math.max(0, r2(st.promised - rows.reduce((a, r) => a + Math.min(r.sum, toNum(r.p.promised)), 0))))}`, "#6a1b9a"]].map(([l, v, sub, c]) => (
              <div key={l} style={{ background: "#fafafa", borderRadius: 8, padding: "10px 8px", textAlign: "center", borderTop: `3px solid ${c}` }}>
                <div style={{ fontWeight: "bold", color: c, fontSize: 15 }}>{v}</div>
                {sub && <div style={{ fontSize: 11, color: "#555" }}>{sub}</div>}
                <div style={{ fontSize: 10, color: "#888", marginTop: 2 }}>{l}</div>
              </div>))}
          </div>
          {bar(st.pct)}<div style={{ fontSize: 11, color: "#666", marginTop: 3 }}>{st.pct}% of the target collected</div>
        </div>

        {canEdit && (donorForm ? (
          <div style={card}>
            <div style={{ fontWeight: "bold", color: "#c2185b", marginBottom: 8 }}>{donorForm.id ? "Edit donor" : "Add donor to this campaign"}</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: "0 10px" }}>
              <div><label style={lbl}>Donor name *</label><input style={inp} value={donorForm.donorName} onChange={(e) => setDonorForm({ ...donorForm, donorName: e.target.value })} /></div>
              <div><label style={lbl}>Reference</label><input style={inp} value={donorForm.reference} onChange={(e) => setDonorForm({ ...donorForm, reference: e.target.value })} /></div>
              <div><label style={lbl}>Mobile</label><input style={inp} value={donorForm.phone} onChange={(e) => setDonorForm({ ...donorForm, phone: e.target.value })} /></div>
              <div><label style={lbl}>Promised amount</label><input type="number" style={inp} value={donorForm.promised} onChange={(e) => setDonorForm({ ...donorForm, promised: e.target.value })} /></div>
            </div>
            <button disabled={saving} style={{ ...btnPrimary, background: "#c2185b" }} onClick={saveDonor}>{saving ? "Saving..." : "Save donor"}</button>
            <button style={{ ...btnSec, marginLeft: 8 }} onClick={() => setDonorForm(null)}>Cancel</button>
          </div>
        ) : (
          <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
            <button style={{ ...btnPrimary, background: "#c2185b" }} onClick={() => setDonorForm({ id: "", campaignId: open.id, donorName: "", reference: "", phone: "", promised: "" })}>➕ Add donor</button>
            <button style={btnSec} onClick={() => openRecv(open, null)} title="Money from someone who is not on the donor list">💰 Receive from someone else</button>
          </div>
        ))}

        <div style={{ ...card, padding: 0, overflowX: "auto" }}>
          <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
            <thead><tr style={{ background: "#fce4ec" }}>{["Donor", "Reference", "Mobile", "Promised", "Donated", "Pending", "Received (date · amount)", ""].map((h, i) => <th key={i} style={th}>{h}</th>)}</tr></thead>
            <tbody>
              {rows.map(({ p, got, sum, pending }) => (
                <tr key={p.id} style={{ borderBottom: "1px solid #eee", background: toNum(p.promised) > 0 && pending <= 0 ? "#f1f8e9" : "white" }}>
                  <td style={{ ...td, fontWeight: "bold" }}>{p.donorName}</td>
                  <td style={td}>{p.reference || "—"}</td>
                  <td style={td}>{p.phone || "—"}</td>
                  <td style={td}>{toNum(p.promised) > 0 ? fmt(p.promised) : "—"}</td>
                  <td style={{ ...td, color: "#2e7d32", fontWeight: "bold" }}>{fmt(sum)}</td>
                  <td style={{ ...td, color: pending > 0 ? "#c62828" : "#2e7d32", fontWeight: "bold" }}>{toNum(p.promised) > 0 ? (pending > 0 ? fmt(pending) : "✓ Done") : "—"}</td>
                  <td style={td}>{got.map((d) => (
                    <span key={d.id} style={{ display: "inline-flex", alignItems: "center", gap: 3, background: "#fce4ec", borderRadius: 10, padding: "1px 3px 1px 7px", fontSize: 10, margin: "2px 4px 2px 0", whiteSpace: "nowrap" }}>
                      {fmtDate(d.date)} · {NGO_MONEY(d.amount)}{d.receivedBy ? ` · ${d.receivedBy}` : ""}
                      {canEdit && <button title="Remove" onClick={() => removeContribution(d)} style={{ background: "none", border: "none", color: "#c62828", cursor: "pointer", fontSize: 13, padding: "0 3px" }}>×</button>}
                    </span>))}</td>
                  <td style={{ ...td, whiteSpace: "nowrap" }}>
                    <button style={{ ...btnSm, background: "#fce4ec", color: "#c2185b", padding: "5px 10px" }} onClick={() => openRecv(open, p)}>💰 Receive</button>
                    {canEdit && <><button style={btnSm} onClick={() => setDonorForm({ ...p })}>Edit</button><button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => delDonor(p, got.length > 0)}>Del</button></>}
                  </td>
                </tr>
              ))}
              {others.length > 0 && (
                <tr style={{ borderBottom: "1px solid #eee", background: "#fafafa" }}>
                  <td style={{ ...td, fontWeight: "bold" }} colSpan={4}>Other contributions (not on the donor list)</td>
                  <td style={{ ...td, color: "#2e7d32", fontWeight: "bold" }}>{fmt(othersSum)}</td><td style={td}>—</td>
                  <td style={td} colSpan={2}>{others.sort((a, b) => (a.date || "").localeCompare(b.date || "")).map((d) => (
                    <span key={d.id} style={{ display: "inline-flex", alignItems: "center", gap: 3, background: "#eee", borderRadius: 10, padding: "1px 3px 1px 7px", fontSize: 10, margin: "2px 4px 2px 0", whiteSpace: "nowrap" }}>
                      {d.donorName || "Anonymous"} · {fmtDate(d.date)} · {NGO_MONEY(d.amount)}
                      {canEdit && <button title="Remove" onClick={() => removeContribution(d)} style={{ background: "none", border: "none", color: "#c62828", cursor: "pointer", fontSize: 13, padding: "0 3px" }}>×</button>}
                    </span>))}</td>
                </tr>)}
              {!rows.length && !others.length && <tr><td colSpan={8} style={{ padding: 0 }}><Empty text="No donors yet — add the first donor above." /></td></tr>}
            </tbody>
            <tfoot><tr style={{ background: "#f5f5f5", fontWeight: "bold" }}>
              <td style={td} colSpan={3}>TOTAL</td><td style={td}>{fmt(st.promised)}</td><td style={{ ...td, color: "#2e7d32" }}>{fmt(st.arranged)}</td><td style={td} colSpan={3}></td>
            </tr></tfoot>
          </table>
        </div>
      </div>
    );
  }

  // ── Campaign form ──
  if (form) {
    return (
      <div style={{ ...card, maxWidth: 560 }}>
        <h3 style={{ margin: "0 0 12px", color: "#c2185b", fontSize: 16 }}>{form.id ? "Edit campaign" : "New special campaign"}</h3>
        <label style={lbl}>Campaign name *</label>
        <input style={inp} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} placeholder="e.g. Masjid Construction" />
        <label style={lbl}>Description</label>
        <input style={inp} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} />
        <label style={lbl}>Target amount to collect (Rs.) *</label>
        <input type="number" style={inp} value={form.targetAmount} onChange={(e) => setForm({ ...form, targetAmount: e.target.value })} placeholder="e.g. 2500000" />
        <div style={{ display: "flex", gap: 10 }}>
          <div style={{ flex: 1 }}><label style={lbl}>Target in units <span style={{ fontWeight: "normal", color: "#667480" }}>(optional)</span></label>
            <input type="number" style={inp} value={form.targetUnits} onChange={(e) => setForm({ ...form, targetUnits: e.target.value })} placeholder="e.g. 5000" /></div>
          <div style={{ flex: 1 }}><label style={lbl}>Unit name</label>
            <input style={inp} value={form.unitName} onChange={(e) => setForm({ ...form, unitName: e.target.value })} placeholder="e.g. Square feet" /></div>
        </div>
        <div style={{ display: "flex", gap: 10 }}>
          <div style={{ flex: 1 }}><label style={lbl}>Start date</label><PickerInput type="date" style={inp} value={form.startDate} onChange={(e) => setForm({ ...form, startDate: e.target.value })} /></div>
          <div style={{ flex: 1 }}><label style={lbl}>Status</label><select style={inp} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}><option>Active</option><option>Closed</option></select></div>
        </div>
        <button disabled={saving} style={{ ...btnPrimary, background: "#c2185b" }} onClick={saveCampaign}>{saving ? "Saving..." : "Save campaign"}</button>
        <button style={{ ...btnSec, marginLeft: 8 }} onClick={() => setForm(null)}>Cancel</button>
      </div>
    );
  }

  // ── Campaign list ──
  return (
    <div>
      {recvDialog}
      <PageHeader title="Special Donation Campaigns" sub="Set a target, list the donors and what they promised — the totals count themselves" />
      {canEdit && <button style={{ ...btnPrimary, background: "#c2185b", marginBottom: 14 }} onClick={() => setForm({ ...BLANK })}>➕ New campaign</button>}
      {!campaigns.length && <div style={{ ...card, textAlign: "center", color: "#667480" }}>No campaigns yet.{canEdit ? " Press “New campaign” to start one." : ""}</div>}
      {[...campaigns].sort((a, b) => (a.status === "Closed") - (b.status === "Closed") || (b.startDate || "").localeCompare(a.startDate || "")).map((c) => {
        const st = statsOf(c);
        return (
          <div key={c.id} style={{ ...card, cursor: "pointer", opacity: c.status === "Closed" ? 0.75 : 1 }} onClick={() => setOpenId(c.id)}>
            <div style={{ display: "flex", gap: 10, alignItems: "baseline", flexWrap: "wrap" }}>
              <span style={{ fontWeight: "bold", fontSize: 16, color: "#c2185b" }}>🎯 {c.name}</span>
              {c.status === "Closed" && <span style={{ ...badge, background: "#eee", color: "#666" }}>Closed</span>}
              <span style={{ marginLeft: "auto", fontSize: 12, color: "#666" }}>{st.pct}%</span>
            </div>
            <div style={{ display: "flex", gap: 22, flexWrap: "wrap", margin: "8px 0", fontSize: 13 }}>
              <span>Target <b style={{ color: "#1565C0" }}>{fmt(st.target)}</b></span>
              <span>Arranged <b style={{ color: "#2e7d32" }}>{fmt(st.arranged)}</b></span>
              <span>Remaining <b style={{ color: "#c62828" }}>{fmt(st.remaining)}</b></span>
            </div>
            {bar(st.pct)}
          </div>
        );
      })}
    </div>
  );
}

function MonthlyDonorsPanel({ donations, monthlyDonors = [], crud, user }) {
  const confirm = useConfirm();
  const showPreview = usePrint();
  const canEdit = canEditData(user);
  const curYM = today().slice(0, 7);
  const [ym, setYm] = useState(curYM);
  const [by, setBy] = useState(user?.displayName || "");
  const [method, setMethod] = useState("By Hand / Cash");
  const [vals, setVals] = useState({});          // donorId -> { amount, date }
  const [form, setForm] = useState(null);        // donor form
  const [showAll, setShowAll] = useState(false); // include stopped donors
  const [saving, setSaving] = useState("");
  const [msg, setMsg] = useState("");

  const lastDay = (m) => { const [y, mo] = m.split("-").map(Number); return `${m}-${String(new Date(y, mo, 0).getDate()).padStart(2, "0")}`; };
  const defaultDate = ym === curYM ? today() : lastDay(ym);
  const donors = [...monthlyDonors].filter((d) => showAll || d.active !== false).sort((a, b) => (a.name || "").localeCompare(b.name || ""));
  const recordsOf = (id) => donations.filter((d) => d.monthlyDonorId === id && d.forMonth === ym).sort((a, b) => (a.date || "").localeCompare(b.date || ""));
  const get = (id) => vals[id] || {};
  const setVal = (id, patch) => setVals((v) => ({ ...v, [id]: { ...(v[id] || {}), ...patch } }));
  // reset typed amounts when the month changes
  const changeMonth = (m) => { if (m) { setYm(m); setVals({}); setMsg(""); } };

  const rows = donors.map((d) => { const recs = recordsOf(d.id); return { d, recs, sum: r2(recs.reduce((a, r) => a + toNum(r.amount), 0)) }; });
  const given = rows.filter((r) => r.sum > 0);
  const totalGot = r2(rows.reduce((a, r) => a + r.sum, 0));
  const totalUsual = r2(rows.filter((r) => r.d.active !== false).reduce((a, r) => a + toNum(r.d.amount), 0));

  const record = async (donor) => {
    const v = get(donor.id), amt = r2(toNum(v.amount));
    if (!(amt > 0)) return false;
    await crud.donations.save(donationBase({
      date: v.date || defaultDate, donorName: donor.name, donorPhone: donor.phone || "", category: "Monthly Pledge", method, amount: String(amt),
      receivedBy: by.trim(), notes: `Monthly donation — ${fmtMonth(ym)}`, purpose: "Monthly Donation", monthlyDonorId: donor.id, forMonth: ym,
    }));
    return true;
  };
  const needBy = () => { if (!by.trim()) { confirm("Enter who received the money (the “Received by” box above the list).", null); return true; } return false; };
  const saveOne = async (donor) => {
    if (needBy() || saving) return;
    setSaving(donor.id);
    try { if (await record(donor)) setVals((v) => { const n = { ...v }; delete n[donor.id]; return n; }); } finally { setSaving(""); }
  };
  const saveAll = async () => {
    if (needBy() || saving) return;
    const todo = rows.filter((r) => toNum(get(r.d.id).amount) > 0);
    if (!todo.length) return confirm("Type at least one amount first.", null);
    setSaving("all");
    try { let n = 0; for (const r of todo) { if (await record(r.d)) n++; } setVals({}); setMsg(`✅ ${n} donation${n !== 1 ? "s" : ""} recorded for ${fmtMonth(ym)} — they are now in the Donations list too.`); setTimeout(() => setMsg(""), 6000); } finally { setSaving(""); }
  };
  const fillUsual = () => setVals((v) => { const n = { ...v }; rows.forEach((r) => { if (r.sum <= 0 && r.d.active !== false && toNum(r.d.amount) > 0 && !(n[r.d.id] && n[r.d.id].amount)) n[r.d.id] = { ...(n[r.d.id] || {}), amount: String(r.d.amount) }; }); return n; });
  const undo = (rec) => confirm(`Remove this donation?\n\n${fmtDate(rec.date)} — ${fmt(rec.amount)} from ${rec.donorName}\n\nIt is deleted from the Donations list as well.`, () => crud.donations.remove(rec.id), true);

  const saveDonor = async () => {
    if (!form.name.trim()) return confirm("Enter the donor's name.", null);
    await crud.monthlydonors.save({ ...form, name: form.name.trim(), amount: form.amount === "" ? "" : String(toNum(form.amount)), active: form.active !== false });
    setForm(null);
  };
  const delDonor = (d) => confirm(`Remove "${d.name}" from the monthly donor list?\n\nTheir past donations stay in the Donations list. (To only pause them, use "Stop" instead.)`, () => crud.monthlydonors.remove(d.id), true);
  // bring in people who already gave "Monthly Pledge" donations
  const known = new Set(monthlyDonors.map((d) => canonicalKey(d.name)));
  const importable = (() => { const m = {}; donations.filter((d) => d.category === "Monthly Pledge" && d.donorName && !d.anonymous && !known.has(canonicalKey(d.donorName))).sort((a, b) => (a.date || "").localeCompare(b.date || "")).forEach((d) => { m[canonicalKey(d.donorName)] = { name: d.donorName, phone: d.donorPhone || "", amount: String(toNum(d.amount)) }; }); return Object.values(m); })();
  const importPast = () => confirm(`Add ${importable.length} people who already gave Monthly Pledge donations to the monthly donor list (with their last amount)?`, async () => { for (const x of importable) await crud.monthlydonors.save({ ...x, note: "", active: true }); });

  const printMonth = (onlyPending) => {
    const list = rows.filter((r) => r.d.active !== false && (!onlyPending || r.sum <= 0));
    showPreview(tableHTML(`Monthly Donors — ${fmtMonth(ym)}${onlyPending ? " — not yet given" : ""}`, ["#", "Donor", "Mobile", "Usual amount", "Given", "Date(s)", "Received by"],
      list.map((r, i) => [i + 1, String(r.d.name).replace(/[<>&]/g, ""), r.d.phone || "", r.d.amount ? fmt(r.d.amount) : "—", r.sum > 0 ? fmt(r.sum) : "", r.recs.map((x) => fmtDate(x.date)).join(", "), [...new Set(r.recs.map((x) => String(x.receivedBy || "").replace(/[<>&]/g, "")))].join(", ")]),
      ["", "TOTAL", "", fmt(list.reduce((a, r) => a + toNum(r.d.amount), 0)), fmt(list.reduce((a, r) => a + r.sum, 0)), "", ""]));
  };

  const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 14 };
  return (
    <div>
      <PageHeader title="Monthly Donors" sub="Keep the donor list once — then just type each month's amount" />
      <div style={{ ...card, display: "flex", gap: 10, flexWrap: "wrap", alignItems: "flex-end" }}>
        <div><label style={lbl}>Month</label><PickerInput type="month" style={{ ...inp, margin: 0, width: 150 }} value={ym} onChange={(e) => changeMonth(e.target.value)} /></div>
        <div><label style={lbl}>Received by</label><input style={{ ...inp, margin: 0, width: 150 }} value={by} onChange={(e) => setBy(e.target.value)} /></div>
        <div><label style={lbl}>Method</label><select style={{ ...inp, margin: 0, width: 150 }} value={method} onChange={(e) => setMethod(e.target.value)}>{DON_METHODS.map((m) => <option key={m}>{m}</option>)}</select></div>
        <div style={{ marginLeft: "auto", fontSize: 13, textAlign: "right" }}>
          <div>Collected <b style={{ color: "#2e7d32" }}>{fmt(totalGot)}</b> from <b>{given.length}</b> of {rows.filter((r) => r.d.active !== false).length} donors</div>
          <div style={{ color: "#777", fontSize: 12 }}>Usual total {fmt(totalUsual)}</div>
        </div>
      </div>

      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
        <button style={{ ...btnPrimary, background: "#c2185b" }} disabled={!!saving} onClick={saveAll}>{saving === "all" ? "Saving..." : "💾 Save all typed amounts"}</button>
        <button style={btnSec} onClick={fillUsual}>✏ Fill usual amounts</button>
        <button style={btnSec} onClick={() => printMonth(false)}>🖨 Print month</button>
        <button style={btnSec} onClick={() => printMonth(true)}>🖨 Print “not yet given”</button>
        {canEdit && <button style={btnSec} onClick={() => setForm({ id: "", name: "", phone: "", amount: "", note: "", active: true })}>➕ Add donor</button>}
        {canEdit && importable.length > 0 && <button style={btnSec} onClick={importPast}>⬇ Add {importable.length} past monthly donors</button>}
        <label style={{ fontSize: 12, color: "#666", display: "flex", alignItems: "center", gap: 4 }}><input type="checkbox" checked={showAll} onChange={(e) => setShowAll(e.target.checked)} /> show stopped donors</label>
      </div>
      {msg && <div style={{ color: "#2e7d32", fontSize: 13, marginBottom: 10 }}>{msg}</div>}

      {form && (
        <div style={card}>
          <div style={{ fontWeight: "bold", color: "#c2185b", marginBottom: 8 }}>{form.id ? "Edit monthly donor" : "Add monthly donor"}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: "0 10px" }}>
            <div><label style={lbl}>Name *</label><input style={inp} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} /></div>
            <div><label style={lbl}>Mobile</label><input style={inp} value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} /></div>
            <div><label style={lbl}>Usual monthly amount</label><input type="number" style={inp} value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} /></div>
            <div><label style={lbl}>Note</label><input style={inp} value={form.note || ""} onChange={(e) => setForm({ ...form, note: e.target.value })} /></div>
          </div>
          <button style={{ ...btnPrimary, background: "#c2185b" }} onClick={saveDonor}>Save donor</button>
          <button style={{ ...btnSec, marginLeft: 8 }} onClick={() => setForm(null)}>Cancel</button>
        </div>
      )}

      <div style={{ ...card, padding: 0, overflowX: "auto" }}>
        <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
          <thead><tr style={{ background: "#fce4ec" }}>{["#", "Donor", "Mobile", "Usual", `Amount for ${fmtMonth(ym)}`, "Date", ""].map((h, i) => <th key={i} style={th}>{h}</th>)}</tr></thead>
          <tbody>
            {rows.map(({ d, recs, sum }, i) => (
              <tr key={d.id} style={{ borderBottom: "1px solid #eee", background: sum > 0 ? "#f1f8e9" : d.active === false ? "#f5f5f5" : "white" }}>
                <td style={{ ...td, color: "#667480" }}>{i + 1}</td>
                <td style={{ ...td, fontWeight: "bold" }}>{d.name}{d.active === false && <span style={{ ...badge, background: "#eee", color: "#777", marginLeft: 6 }}>stopped</span>}{d.note && <div style={{ fontSize: 10, color: "#667480", fontWeight: "normal" }}>{d.note}</div>}</td>
                <td style={td}>{d.phone || "—"}</td>
                <td style={td}>{toNum(d.amount) > 0 ? fmt(d.amount) : "—"}</td>
                <td style={td}>
                  {sum > 0 && <div style={{ marginBottom: 3 }}>{recs.map((r) => (
                    <span key={r.id} style={{ display: "inline-flex", alignItems: "center", gap: 3, background: "#c8e6c9", borderRadius: 10, padding: "1px 3px 1px 7px", fontSize: 11, margin: "0 4px 2px 0", whiteSpace: "nowrap" }}>
                      ✓ {NGO_MONEY(r.amount)} · {fmtDate(r.date)}{r.receivedBy ? ` · ${r.receivedBy}` : ""}
                      {canEdit && <button title="Remove" onClick={() => undo(r)} style={{ background: "none", border: "none", color: "#c62828", cursor: "pointer", fontSize: 13, padding: "0 3px" }}>×</button>}
                    </span>))}</div>}
                  {d.active !== false && <input type="number" inputMode="decimal" style={{ ...inp, margin: 0, width: 120 }} placeholder={sum > 0 ? "add more…" : toNum(d.amount) > 0 ? String(d.amount) : "amount"}
                    value={get(d.id).amount || ""} onChange={(e) => setVal(d.id, { amount: e.target.value })} onKeyDown={(e) => { if (e.key === "Enter") saveOne(d); }} />}
                </td>
                <td style={td}>{d.active !== false && <PickerInput type="date" style={{ ...inp, margin: 0, width: 140 }} value={get(d.id).date || defaultDate} onChange={(e) => setVal(d.id, { date: e.target.value })} />}</td>
                <td style={{ ...td, whiteSpace: "nowrap" }}>
                  {d.active !== false && <button style={{ ...btnSm, background: "#fce4ec", color: "#c2185b", padding: "5px 10px" }} disabled={!!saving} onClick={() => saveOne(d)}>{saving === d.id ? "…" : "Save"}</button>}
                  {canEdit && <>
                    <button style={btnSm} onClick={() => setForm({ ...d })}>Edit</button>
                    <button style={btnSm} onClick={() => crud.monthlydonors.save({ ...d, active: d.active === false })}>{d.active === false ? "Resume" : "Stop"}</button>
                    <button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => delDonor(d)}>Del</button>
                  </>}
                </td>
              </tr>
            ))}
            {!rows.length && <tr><td colSpan={7} style={{ textAlign: "center", padding: 24, color: "#667480" }}>No monthly donors yet.{canEdit ? " Press “Add donor” to build the list." : ""}</td></tr>}
          </tbody>
          <tfoot><tr style={{ background: "#f5f5f5", fontWeight: "bold" }}><td style={td} colSpan={3}>TOTAL</td><td style={td}>{fmt(totalUsual)}</td><td style={{ ...td, color: "#2e7d32" }} colSpan={3}>Collected in {fmtMonth(ym)}: {fmt(totalGot)}</td></tr></tfoot>
        </table>
      </div>
    </div>
  );
}

// ── Donations Page ────────────────────────────────────────────────────────────
const DON_CATS = ["One-time", "Campaign", "Monthly Pledge", "Zakat", "Sadqah", "Fidya", "Kaffarah", "In-Kind", "Anonymous", "Corporate", "Government", "Other"];
const DON_METHODS = ["By Hand / Cash", "Easypaisa", "JazzCash", "Bank Transfer", "Sadapay", "Nayapay", "Cheque", "Other"];

function DonationsPage({ donations, crud, campaigns = [], serials = [] }) {
  const BLANK = { id: "", date: today(), serialNo: "", donorName: "", donorPhone: "", category: "One-time", method: "By Hand / Cash", accountRef: "", amount: "", inKindDetails: "", receivedBy: "", notes: "", purpose: "", anonymous: false };
  const [form, setForm] = useState(BLANK);
  const showPreview = usePrint();
  const confirm = useConfirm();
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [search, setSearch] = useState("");
  const [filterMethod, setFilterMethod] = useState("");
  const [filterCat, setFilterCat] = useState("");
  const [filterPurpose, setFilterPurpose] = useState("");
  const [viewDonor, setViewDonor] = useState(null);
  const [purposeInput, setPurposeInput] = useState("");
  const [showPurposeSuggestions, setShowPurposeSuggestions] = useState(false);

  const save = async () => {
    if (saving) return;
    if (!form.date || !form.amount) return confirm("Date and amount are required.", null);
    if (!form.anonymous && !form.donorName) return confirm("Donor name is required (or tick Anonymous).", null);
    const doSave = async () => {
      setSaving(true);
      try { await crud.donations.save(form); setForm(BLANK); setEditing(null); } finally { setSaving(false); }
    };
    const same = !editing && donations.find((d) => d.date === form.date && toNum(d.amount) === toNum(form.amount) && (form.anonymous ? d.anonymous : String(d.donorName || "").trim().toLowerCase() === String(form.donorName || "").trim().toLowerCase()));
    if (same) return confirm(`A donation of Rs. ${toNum(form.amount).toLocaleString()} ${form.anonymous ? "(anonymous)" : "from " + form.donorName} on ${fmtDate(form.date)} is already recorded (no. ${same.serialNo || "—"}).\n\nSave it again?`, doSave);
    await doSave();
  };
  const del = (id) => confirm("Delete this donation record?", () => crud.donations.remove(id), true);
  const edit = (d) => { setForm({ ...BLANK, ...d }); setEditing(d.id); setViewDonor(null); };

  // Method colour map — matched canonically, same fix as Receivings, so
  // imported rows get their real color instead of falling back to gray.
  const methodColor = { "By Hand / Cash": "#2e7d32", "Easypaisa": "#00695c", "JazzCash": "#e65100", "Bank Transfer": "#1565C0", "Sadapay": "#6a1b9a", "Nayapay": "#0277bd", "Cheque": "#37474f", "Other": "#555" };
  const mc = (m) => {
    const match = Object.keys(methodColor).find(k => canonicalKey(k) === canonicalKey(m));
    return match ? methodColor[match] : "#555";
  };

  const filtered = donations.filter((d) => {
    const s = search.toLowerCase();
    const m = !s || d.serialNo?.toLowerCase().includes(s) || d.donorName?.toLowerCase().includes(s) || d.donorPhone?.includes(s) || d.notes?.toLowerCase().includes(s) || d.purpose?.toLowerCase().includes(s);
    return m && (!filterMethod || d.method === filterMethod) && (!filterCat || d.category === filterCat) && (!filterPurpose || d.purpose === filterPurpose);
  }).sort(bySerialThenDate);

  // Collect unique purposes from all donations for autocomplete suggestions
  const allPurposes = [...new Set(donations.map(d=>d.purpose).filter(Boolean))].sort();
  const purposeSuggestions = purposeInput
    ? allPurposes.filter(p=>p.toLowerCase().includes(purposeInput.toLowerCase()) && p !== purposeInput)
    : [];

  const totalAmount = filtered.reduce((a, b) => a + toNum(b.amount), 0);
  const byMethod = groupByCanonicalSum(filtered, d => d.method, d => d.amount, DON_METHODS);
  const byCategory = groupByCanonicalSum(filtered, d => d.category, d => d.amount, DON_CATS);

  // Donor history: group by name
  const donorHistory = {};
  donations.forEach(d => {
    const key = d.anonymous ? "Anonymous" : (d.donorName || "Unknown");
    if (!donorHistory[key]) donorHistory[key] = { name: key, total: 0, count: 0, entries: [] };
    donorHistory[key].total += toNum(d.amount);
    donorHistory[key].count++;
    donorHistory[key].entries.push(d);
  });
  const topDonors = Object.values(donorHistory).sort((a, b) => b.total - a.total).slice(0, 5);

  const printReceipt = (d) => {
    showPreview(performaHTML("Donation Receipt — Ray of Hope", [
      ["Receipt Date", fmtDate(d.date)],
      d.serialNo ? ["Serial No.", d.serialNo] : null,
      ["Donor Name", d.anonymous ? "Anonymous" : (d.donorName || "—")],
      ["Donor Phone", d.donorPhone || "—"],
      ["Purpose", d.purpose || "—"],
      ["Donation Type", d.category],
      ["Payment Method", d.method],
      ["Amount Donated", fmt(d.amount)],
      d.category === "In-Kind" ? ["In-Kind Details", d.inKindDetails || "—"] : null,
      ["Received By", d.receivedBy || "—"],
      ["Notes", d.notes || "—"],
    ].filter(Boolean)));
  };

  // ── Print Donation Brief Summary (grouped by purpose) ──────────────
  const printBriefSummary = () => {
    const byPurpose = groupByCanonicalFull(filtered, d => d.purpose || "General", d => d.amount);
    const grandTotal = filtered.reduce((a,d)=>a+toNum(d.amount),0);
    showPreview(donationSummaryHTML("brief", filtered, byPurpose, grandTotal));
  };

  // ── Print Donation Detailed Summary (each record by purpose) ───────
  const printDetailedSummary = () => {
    const grandTotal = filtered.reduce((a,d)=>a+toNum(d.amount),0);
    const byPurpose = groupByCanonicalFull(filtered, d => d.purpose || "General", d => d.amount);
    showPreview(donationSummaryHTML("detailed", filtered, byPurpose, grandTotal));
  };

  if (viewDonor) {
    const dh = donorHistory[viewDonor] || { entries: [], total: 0 };
    return (
      <div>
        <div style={{ display:"flex", gap:10, marginBottom:20, alignItems:"center" }}>
          <button onClick={() => setViewDonor(null)} style={btnSec}>← Back</button>
          <h2 style={{ margin:0, color:"#1565C0", fontFamily: FONT }}>Donor: {viewDonor}</h2>
          <span style={{ marginLeft:"auto", fontWeight:"bold", color:"#2e7d32", fontSize:16 }}>Total: {fmt(dh.total)}</span>
        </div>
        <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
          <table style={{ width:"100%", fontSize:12, borderCollapse:"collapse" }}>
            <thead><tr style={{ background:"#fce4ec" }}>
              {["Date","Category","Method","Amount","Received By","Actions"].map(h=><th key={h} style={th}>{h}</th>)}
            </tr></thead>
            <tbody>{dh.entries.map(d=>(
              <tr key={d.id} style={{ borderBottom:"1px solid #eee" }}>
                <td style={td}>{fmtDate(d.date)}</td>
                <td style={td}><span style={{ ...badge, background:"#fce4ec", color:"#c2185b" }}>{d.category}</span></td>
                <td style={td}><span style={{ ...badge, background:mc(d.method)+"22", color:mc(d.method) }}>{d.method}</span></td>
                <td style={{ ...td, color:"#2e7d32", fontWeight:"bold" }}>{fmt(d.amount)}</td>
                <td style={td}>{d.receivedBy||"—"}</td>
                <td style={td}>
                  <button onClick={() => printReceipt(d)} style={{ ...btnSm, background:"#e3f2fd", color:"#1565C0" }}>🖨</button>
                </td>
              </tr>
            ))}</tbody>
            <tfoot><tr style={{ background:"#f5f5f5" }}>
              <td colSpan={4} style={{ ...td, fontWeight:"bold" }}>Total ({dh.count} donations)</td>
              <td style={{ ...td, fontWeight:"bold", color:"#2e7d32" }}>{fmt(dh.total)}</td>
              <td colSpan={2} style={td}></td>
            </tr></tfoot>
          </table>
        </div>
      </div>
    );
  }

  return (
    <div>
      <PageHeader title="Donations" sub="Record and track all donations with donor details" />

      {/* Summary pills */}
      <div className="roh-stats" style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))", gap:12, marginBottom:20 }}>
        {[
          ["Total Donations", fmt(totalAmount), "#c2185b"],
          ["No. of Records", filtered.length, "#1565C0"],
          ["Unique Donors", Object.keys(donorHistory).length, "#2e7d32"],
          ["This Month", fmt(donations.filter(d=>d.date?.startsWith(today().slice(0,7))).reduce((a,b)=>a+toNum(b.amount),0)), "#e65100"],
        ].map(([l,v,c])=>(
          <div key={l} style={{ background:"white", borderRadius:10, padding:"14px 16px", borderTop:`3px solid ${c}`, boxShadow:"0 2px 6px rgba(0,0,0,0.07)" }}>
            <div style={{ fontSize:18, fontWeight:"bold", color:c }}>{v}</div>
            <div style={{ fontSize:11, color:"#666", marginTop:3 }}>{l}</div>
          </div>
        ))}
      </div>

      <div className="roh-split" style={{ display:"grid", gridTemplateColumns:"340px 1fr", gap:20 }}>
        {/* Form */}
        <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", maxHeight:"85vh", overflowY:"auto" }}>
          <h3 style={{ margin:"0 0 14px", color:"#c2185b", fontSize:15 }}>{editing ? "Edit Donation" : "New Donation Record"}</h3>
          <label style={lbl}>Date *</label>
          <PickerInput type="date" style={inp} value={form.date} onChange={e=>setForm({...form,date:e.target.value})} />
          <label style={{ ...lbl, display:"flex", alignItems:"center", gap:6 }}>
            <input type="checkbox" checked={form.anonymous} onChange={e=>setForm({...form,anonymous:e.target.checked,donorName:e.target.checked?"":form.donorName})} />
            Anonymous Donor
          </label>
          <label style={lbl}>Serial No. <span style={{ fontWeight:"normal", color: "#667480" }}>{editing ? "" : "(filled in automatically)"}</span></label>
          <input style={inp} value={form.serialNo || ""} onChange={e=>setForm({...form,serialNo:e.target.value})} placeholder={editing ? "" : `Auto: ${highestNo(donations) + 1}`} />
          {!form.anonymous && (
            <>
              <label style={lbl}>Donor Name *</label>
              <input style={inp} value={form.donorName} onChange={e=>setForm({...form,donorName:e.target.value})} placeholder="Full name" />
              <label style={lbl}>Donor Phone</label>
              <input style={inp} value={form.donorPhone} onChange={e=>setForm({...form,donorPhone:e.target.value})} placeholder="03xx-xxxxxxx" />
            </>
          )}
          <label style={lbl}>Donation Purpose</label>
          <div style={{ position:"relative" }}>
            <input style={inp} value={form.purpose}
              onChange={e=>{ setForm({...form,purpose:e.target.value}); setPurposeInput(e.target.value); setShowPurposeSuggestions(true); }}
              onBlur={()=>setTimeout(()=>setShowPurposeSuggestions(false),200)}
              placeholder="e.g. Ration bags, Medical aid, School fees..." />
            {showPurposeSuggestions && purposeSuggestions.length>0 && (
              <div style={{ position:"absolute", top:"100%", left:0, right:0, background:"white", border:"1px solid #ddd", borderRadius:6, zIndex:99, boxShadow:"0 4px 12px rgba(0,0,0,0.1)", maxHeight:140, overflowY:"auto" }}>
                {purposeSuggestions.map(p=>(
                  <div key={p} onClick={()=>{ setForm(f=>({...f,purpose:p})); setPurposeInput(p); setShowPurposeSuggestions(false); }}
                    style={{ padding:"7px 12px", cursor:"pointer", fontSize:13, borderBottom:"1px solid #f5f5f5" }}
                    onMouseEnter={e=>e.target.style.background="#f5f5f5"}
                    onMouseLeave={e=>e.target.style.background="white"}>
                    {p}
                  </div>
                ))}
              </div>
            )}
          </div>
          {campaigns.length > 0 && <>
            <label style={lbl}>Campaign <span style={{ color: "#667480", fontWeight:"normal" }}>(optional — counted towards its target automatically)</span></label>
            <select style={inp} value={form.campaignId || ""} onChange={e=>{
              const c = campaigns.find(x=>x.id===e.target.value);
              setForm({ ...form, campaignId: e.target.value, ...(c ? { purpose: form.purpose || c.name, category: form.category === "One-time" ? "Campaign" : form.category } : {}) });
            }}>
              <option value="">— not part of a campaign —</option>
              {campaigns.filter(c=>c.status!=="Closed" || c.id===form.campaignId).map(c=><option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </>}
          <label style={lbl}>Donation Type</label>
          <select style={inp} value={form.category} onChange={e=>setForm({...form,category:e.target.value})}>
            {DON_CATS.map(c=><option key={c}>{c}</option>)}
          </select>
          {form.category === "In-Kind" && (
            <>
              <label style={lbl}>In-Kind Item Details</label>
              <input style={inp} value={form.inKindDetails} onChange={e=>setForm({...form,inKindDetails:e.target.value})} placeholder="e.g. 5 bags flour, 10 blankets" />
            </>
          )}
          <label style={lbl}>Payment Method</label>
          <select style={{ ...inp, borderLeft:`4px solid ${mc(form.method)}` }} value={form.method} onChange={e=>setForm({...form,method:e.target.value})}>
            {DON_METHODS.map(m=><option key={m}>{m}</option>)}
          </select>

          <label style={lbl}>Amount (Rs.) *</label>
          <input type="number" style={inp} value={form.amount} onChange={e=>setForm({...form,amount:e.target.value})} placeholder="0.00" />
          <label style={lbl}>Received By</label>
          <input style={inp} value={form.receivedBy} onChange={e=>setForm({...form,receivedBy:e.target.value})} placeholder="Staff name" />
          <label style={lbl}>Notes</label>
          <textarea style={{ ...inp, height:50, resize:"vertical" }} value={form.notes} onChange={e=>setForm({...form,notes:e.target.value})} />
          <div style={{ display:"flex", gap:8, marginTop:4 }}>
            <button onClick={save} disabled={saving} style={{ ...btnPrimary, background:"#c2185b", opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing ? "Update" : "Save Donation")}</button>
            {editing && <button onClick={()=>{setForm(BLANK);setEditing(null);}} style={btnSec}>Cancel</button>}
          </div>
        </div>

        {/* Right panel */}
        <div style={{ display:"flex", flexDirection:"column", gap:16 }}>
          {/* Top donors */}
          {topDonors.length > 0 && (
            <div style={{ background:"white", borderRadius:12, padding:16, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
              <h4 style={{ margin:"0 0 10px", color:"#c2185b", fontSize:13 }}>🏆 Top Donors</h4>
              <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
                {topDonors.map((d,i)=>(
                  <button key={d.name} onClick={()=>setViewDonor(d.name)} style={{ background:"#fce4ec", border:"none", borderRadius:20, padding:"5px 14px", cursor:"pointer", fontFamily: FONT, fontSize:12, color:"#c2185b" }}>
                    {i===0?"🥇":i===1?"🥈":i===2?"🥉":"  "} {d.name} — <strong>{fmt(d.total)}</strong>
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Table */}
          <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", flex:1 }}>
            <div style={{ display:"flex", gap:8, marginBottom:12, flexWrap:"wrap" }}>
              <input style={{ ...inp, flex:1, margin:0, minWidth:130 }} placeholder="Search donor, phone, notes..." value={search} onChange={e=>setSearch(e.target.value)} />
              <select style={{ ...inp, margin:0, minWidth:130 }} value={filterMethod} onChange={e=>setFilterMethod(e.target.value)}>
                <option value="">All Methods</option>
                {DON_METHODS.map(m=><option key={m}>{m}</option>)}
              </select>
              <select style={{ ...inp, margin:0, minWidth:120 }} value={filterCat} onChange={e=>setFilterCat(e.target.value)}>
                <option value="">All Types</option>
                {DON_CATS.map(c=><option key={c}>{c}</option>)}
              </select>
              <select style={{ ...inp, margin:0, minWidth:130 }} value={filterPurpose} onChange={e=>setFilterPurpose(e.target.value)}>
                <option value="">All Purposes</option>
                {allPurposes.map(p=><option key={p}>{p}</option>)}
              </select>
              {donations.some(d=>!String(d.serialNo||"").trim()) && <button onClick={()=>confirm(`Give a serial number to the ${donations.filter(d=>!String(d.serialNo||"").trim()).length} donation(s) that have none?\n\nThey are numbered oldest first, continuing after ${highestNo(donations)}. Existing numbers are not changed.`, async()=>{ try { const n = await numberMissing("donations", donations); confirm(`✅ ${n} donation(s) numbered.`, null); } catch(e) { confirm("Could not number the donations — check your connection and try again.", null); } })} style={{ ...btnSec, margin:0 }}>🔢 Number old donations</button>}
              <button onClick={()=>downloadCSV([["Serial","Date","Donor","Phone","Purpose","Type","Method","Amount","Received By"],...filtered.map(d=>[d.serialNo||"",fmtDate(d.date),d.anonymous?"Anonymous":d.donorName,d.donorPhone||"",d.purpose||"",d.category,d.method,d.amount,d.receivedBy||""])],"donations.csv")} style={{ ...btnSec, margin:0 }}>📊 CSV</button>
              <button onClick={printBriefSummary} style={{ ...btnSec, margin:0, background:"#fce4ec", color:"#c2185b" }}>🖨 Brief Summary</button>
              <button onClick={printDetailedSummary} style={{ ...btnSec, margin:0, background:"#fce4ec", color:"#c2185b" }}>📋 Detailed Summary</button>
              <ExcelImportButton
                moduleTitle="Donations"
                collectionName="donations"
                columns={[
                  { key: "date", label: "Date", required: true, type: "date", note: "e.g. 02 Oct 2026 (YYYY-MM-DD and DD/MM/YYYY also work)" },
                  { key: "donorName", label: "Donor", required: true, type: "text", note: "Donor's full name, or \"Anonymous\"" },
                  { key: "donorPhone", label: "Phone", required: false, type: "text", note: "Donor's contact number" },
                  { key: "purpose", label: "Purpose", required: false, type: "text", note: "What the donation is for" },
                  { key: "category", label: "Type", required: true, type: "enum", enumValues: DON_CATS, note: "Must match one of the allowed donation types exactly" },
                  { key: "method", label: "Method", required: true, type: "enum", enumValues: DON_METHODS, note: "Must match one of the allowed payment methods exactly" },
                  { key: "amount", label: "Amount", required: true, type: "number", note: "Numeric value only, no currency symbols or commas" },
                  { key: "receivedBy", label: "Received By", required: false, type: "text", note: "Staff name who received it" },
                ]}
                uniqueKeys={["donorName", "date", "amount"]}
                existingList={donations}
                buildRecord={(record) => ({
                  ...record,
                  accountRef: "", inKindDetails: "", notes: "",
                  anonymous: record.donorName.toLowerCase() === "anonymous",
                })}
                demoRows={[
                  { date: "2026-01-20", donorName: "Zainab Hussain", donorPhone: "03001112233", purpose: "General Fund", category: "One-time", method: "Easypaisa", amount: "3000", receivedBy: "Office Staff" },
                  { date: "2026-01-21", donorName: "Anonymous", donorPhone: "", purpose: "Emergency Relief", category: "Zakat", method: "By Hand / Cash", amount: "8000", receivedBy: "Ali Khan" },
                ]}
              />
            </div>
            <div style={{ background:"#fce4ec", borderRadius:8, padding:"7px 14px", marginBottom:10, fontSize:13 }}>
              {filtered.length} records — Total: <strong style={{ color:"#c2185b" }}>{fmt(totalAmount)}</strong>
            </div>
            <div style={{ overflowX:"auto" }}>
              <table style={{ width:"100%", fontSize:12, borderCollapse:"collapse" }}>
                <thead><tr style={{ background:"#fce4ec" }}>
                  {["Serial","Date","Donor","Purpose","Type","Method","Amount","Received By","Actions"].map(h=><th key={h} style={th}>{h}</th>)}
                </tr></thead>
                <tbody>{filtered.map(d=>(
                  <tr key={d.id} style={{ borderBottom:"1px solid #eee" }}>
                    <td style={{ ...td, color:"#1565C0", fontWeight:"bold" }}>{d.serialNo||"—"}</td>
                    <td style={td}>{fmtDate(d.date)}</td>
                    <td style={td}>
                      <button onClick={()=>setViewDonor(d.anonymous?"Anonymous":d.donorName)} style={{ background:"none", border:"none", cursor:"pointer", color:"#c2185b", fontFamily: FONT, fontSize:12, textDecoration:"underline", padding:0 }}>
                        {d.anonymous ? "🔒 Anonymous" : d.donorName}
                      </button>
                      {d.donorPhone && <div style={{ fontSize:10, color:"#888" }}>{d.donorPhone}</div>}
                    </td>
                    <td style={td}>{d.purpose||"—"}</td>
                    <td style={td}><span style={{ ...badge, background:"#fce4ec", color:"#c2185b" }}>{d.category}</span></td>
                    <td style={td}><span style={{ ...badge, background:mc(d.method)+"22", color:mc(d.method), border:`1px solid ${mc(d.method)}44` }}>{d.method}</span></td>
                    <td style={{ ...td, color:"#2e7d32", fontWeight:"bold" }}>{fmt(d.amount)}</td>
                    <td style={td}>{d.receivedBy||"—"}</td>
                    <td style={td}>
                      <button onClick={()=>edit(d)} style={btnSm}>Edit</button>
                      <button onClick={()=>printReceipt(d)} style={{ ...btnSm, background:"#e3f2fd", color:"#1565C0" }}>🖨</button>
                      <button onClick={()=>del(d.id)} style={{ ...btnSm, background:"#ffebee", color:"#c62828" }}>Del</button>
                    </td>
                  </tr>
                ))}{!filtered.length&&<tr><td colSpan={9} style={{ padding: 0 }}><Empty text="No donation records found" hint="Add one with the form, or clear the search and filters." /></td></tr>}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── Work Plan Page ───────────────────────────────────────────────────────────
function WorkPlanPage({ globalYear, setGlobalYear, cases, crud, serials, workPlanEntries }) {
  const entries = workPlanEntries;

  const showPreview = usePrint();
  const confirm     = useConfirm();
  const years = Array.from({length:8},(_,i)=>(new Date().getFullYear()+1-i).toString());

  const BLANK = {
    id:"", year:globalYear,
    // Green — basic info
    srNo:"", name:"", mobile:"", address:"", cnic:"", tehsil:"", district:"", reference:"",
    title:"", // Title field — syncs to Cases titleOfCase and Serials title
    description:"", problemIssue:"",
    verification:"Pending", caseStatus:"Pending",
    // Orange — Documentation
    caseNo:"", cnicDone:false, initialFormDone:false, estamp:false,
    purchasing:false, dataEntry:false, fileMaintained:false,
    // Yellow — Social Media — Post Preparation
    photosVideos:false, videoEditor:false, storyWriter:false,
    // Sharing on FB Id
    fbIdId:false, fbIdTagging:false, fbIdPage1:false, fbIdPage2:false,
    // Sharing on FB Pages
    fbPageScene:false, fbPagePermission:false, fbPageLists:false,
    // Sharing on WhatsApp
    waId:false, waPage1:false, waPage2:false,
    // Replying to Comments
    replyId:false, replyPage1:false, replyPage2:false,
    // Links
    fbLink:"", caseNotes:"", fbLink_na:false,
    // Per-checkbox N/A state (field_na = true means "not applicable")
    cnicDone_na:false, initialFormDone_na:false, estamp_na:false,
    purchasing_na:false, dataEntry_na:false, fileMaintained_na:false,
    photosVideos_na:false, videoEditor_na:false, storyWriter_na:false,
    fbIdId_na:false, fbIdTagging_na:false, fbIdPage1_na:false, fbIdPage2_na:false,
    waId_na:false, waPage1_na:false, waPage2_na:false,
    replyId_na:false, replyPage1_na:false, replyPage2_na:false
  };

  const [form, setForm]       = useState({...BLANK, year:globalYear});
  const [editing, setEditing]  = useState(null);
  const [saving, setSaving]    = useState(false);
  const [search, setSearch]    = useState("");
  const [filterYear, setFilterYear] = useState(globalYear);
  const [expandRow, setExpandRow]   = useState(null);
  const [viewMode, setViewMode]     = useState(typeof window !== "undefined" && window.innerWidth <= 768 ? "cards" : "table"); // table | cards

  useEffect(()=>{ setFilterYear(globalYear); setForm(f=>({...f,year:globalYear})); },[globalYear]);

  // ── Auto-number the next Case No in a year's series ─────────────────
  // Scans Cases, Serial Numbers, and Work Plan for codes like "26/33" and
  // returns "26/34" — the next one up. Uses canonicalKey so "26/033" or
  // "26/33" (however it was typed) are read as the same number 33, not
  // treated as different entries that could throw off the count.
  const getNextCaseNo = (yearPrefix) => {
    const pattern = new RegExp(`^${yearPrefix}/(\\d+)$`, "i");
    let max = 0;
    const scan = (code) => {
      if (!code) return;
      const m = canonicalKey(code).match(pattern);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    };
    cases.forEach(c => scan(c.caseNo));
    serials.forEach(s => scan(s.code));
    entries.forEach(w => scan(w.caseNo));
    return `${yearPrefix}/${max + 1}`;
  };

  // ── Sync a work-plan entry into the Cases section ──────────────────────────
  // Runs whenever Verification = Accepted. Creates the case if missing,
  // or refreshes it with the latest Work Plan data if it already exists —
  // so editing either page keeps both in sync and nothing has to be retyped.
  const promoteToCase = (e, { silent } = {}) => {
    if (!cases) return; const setCases = null; // Firebase uses crud
    let caseNo = e.caseNo;
    if (!caseNo) {
      // No Case No yet — auto-assign the next one in this year's series
      // instead of blocking acceptance, and save it back onto the entry
      // itself so it's permanently recorded, not just used transiently here.
      const yearPrefix = String(e.year || globalYear).slice(-2);
      caseNo = getNextCaseNo(yearPrefix);
      crud.workplan.save({ ...e, caseNo });
    }

    const caseData = {
      date: today(),
      caseNo,
      titleOfCase: e.title || e.description || e.name || caseNo,
      whatDone: e.description || e.problemIssue || "",
      category: "Other",
      name: e.name || "",
      mobile: e.mobile || "",
      address: e.address || "",
      cnic: e.cnic || "", tehsil: e.tehsil || "", district: e.district || "",
      dateOfCompletion: "", // auto-computed live from latest expense date — see calcCaseCompletionDate
      loan: "N/A",
      sponsoredAmount: "N/A",
      focalPersonName: e.reference || "",
      focalPersonMobile: "",
      verifiedBy: "",
      sponsoredBy: "",
      // Split description into Important Facts (up to 8) on comma, full stop,
      // or line break — whichever comes first — per fact.
      facts: (() => {
        if (!e.description) return ["","","","","","","",""];
        const parts = e.description.split(/[.,\n]+/).map(s=>s.trim()).filter(Boolean).slice(0,8);
        while (parts.length < 8) parts.push("");
        return parts;
      })(),
      totalAmount: "",
      cnicCopy: !!e.cnicDone,
      purchasing: !!e.purchasing,
      videosPics: !!e.photosVideos,
      posted: !!(e.fbIdId || e.fbPageScene || e.waId || /https?:\/\//i.test(e.fbLink || "")),
      fbLink: e.fbLink || "",
      status: "Active",
      assignedTo: "",
      photo: "", cnicFront: "", cnicBack: "",
      workPlanLinked: true, // marks this case as auto-created from Work Plan
    };

    const existing = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(caseNo));
    if (existing) {
      // Refresh the linked case with latest info, but never overwrite fields
      // staff may have already filled in manually on the Cases page.
      crud.cases.save({
        ...existing,
        name: existing.name || caseData.name,
        mobile: existing.mobile || caseData.mobile,
        address: existing.address || caseData.address,
        cnic: existing.cnic || caseData.cnic, tehsil: existing.tehsil || caseData.tehsil, district: existing.district || caseData.district,
        titleOfCase: existing.titleOfCase || caseData.titleOfCase,
        whatDone: existing.whatDone || caseData.whatDone,
        focalPersonName: existing.focalPersonName || caseData.focalPersonName,
        cnicCopy: existing.cnicCopy || caseData.cnicCopy,
        purchasing: existing.purchasing || caseData.purchasing,
        videosPics: existing.videosPics || caseData.videosPics,
        posted: existing.posted || caseData.posted,
        fbLink: existing.fbLink || caseData.fbLink,
        // Update facts from description if case facts are all blank
        facts: existing.facts?.some(f=>f) ? existing.facts : caseData.facts,
        workPlanLinked: true,
      });
      if (!silent) confirm(`Case ${caseNo} already exists in Cases — synced the latest details into it.`, null);
    } else {
      crud.cases.save(caseData);
      if (!silent) confirm(`✅ Case ${caseNo} accepted and added to the Cases section.`, null);
    }
  };

  const save = async () => {
    if (saving) return;
    if (!form.name && !form.caseNo?.trim()) return confirm("Name or Case No is required.", null);
    const trimmedForm = { ...form, caseNo: form.caseNo ? form.caseNo.trim() : form.caseNo };
    const caseNo = trimmedForm.caseNo;
    if (!editing && caseNo) {
      const dupEntry = entries.find(x => canonicalKey(x.caseNo) === canonicalKey(caseNo));
      if (dupEntry) return confirm(`Case No "${caseNo}" is already used in Work Plan (${dupEntry.name||dupEntry.description||"untitled"}). Each Case/Serial No should be used once. Edit that entry instead.`, null);
      const caseOwner = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(caseNo));
      if (caseOwner) return confirm(`Case No "${caseNo}" is already used in Cases (${caseOwner.titleOfCase||caseOwner.name||"untitled"}). Choose a different number, or this entry will conflict.`, null);
    }
    const prevEntry = editing ? entries.find(x=>x.id===editing) : null;
    const justAccepted = trimmedForm.verification==="Accepted" && (!prevEntry || prevEntry.verification!=="Accepted");

    // If this is being accepted with no Case No yet, assign the next
    // sequential number now, before the first write — so a brand-new entry
    // only gets written once (with its number already set), instead of
    // promoteToCase trying to re-save it afterward without a real doc ID yet.
    if (justAccepted && !trimmedForm.caseNo) {
      const yearPrefix = String(trimmedForm.year || globalYear).slice(-2);
      trimmedForm.caseNo = getNextCaseNo(yearPrefix);
    }

    setSaving(true);
    try {
      if (editing) await crud.workplan.save(trimmedForm);
      else await crud.workplan.save({...trimmedForm, id: undefined});

      if (justAccepted) promoteToCase(trimmedForm);
      else if (trimmedForm.caseNo) {
        // keep the linked Case in step with what was just changed here
        const linked = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(trimmedForm.caseNo));
        if (linked) {
          const patch = syncPatch(trimmedForm, prevEntry, linked, true);
          if (Object.keys(patch).length) await crud.cases.save({ ...linked, ...patch });
        }
      }
    } finally {
      setSaving(false);
    }

    setForm({...BLANK,year:globalYear}); setEditing(null);
  };
  const del  = (id) => confirm("Delete this entry?",()=>crud.workplan.remove(id), true);
  const edit = (e)  => { setForm({...BLANK,...e}); setEditing(e.id); window.scrollTo(0,0); };
  // Auto-fill description from a matching Serial title, and name/mobile from
  // a matching Case, when a known code is typed — never overwrites what's
  // already typed in the form.
  const handleWPCaseNoChange = (val) => {
    setForm(f => {
      const matchingSerial = serials.find(s => canonicalKey(s.code) === canonicalKey(val));
      const matchingCase = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(val));
      return {
        ...f,
        caseNo: val,
        description: (matchingSerial?.title && !f.description) ? matchingSerial.title : f.description,
        name: (matchingCase?.name && !f.name) ? matchingCase.name : f.name,
        mobile: (matchingCase?.mobile && !f.mobile) ? matchingCase.mobile : f.mobile,
      };
    });
  };
  const toggle = (field) => setForm(f=>({...f,[field]:!f[field]}));

  // ── Inline verification dropdown change in the table/cards — also triggers sync ──
  const setVerificationInline = (entryId, newVal) => {
    const e = entries.find(x => x.id === entryId);
    if (!e) return;
    const updated = {...e, verification: newVal};
    crud.workplan.save(updated);
    if (newVal==="Accepted" && e.verification!=="Accepted") promoteToCase(updated);
  };

  const setStatusInline = (entryId, newVal) => {
    const e = entries.find(x => x.id === entryId);
    if (!e) return;
    crud.workplan.save({...e, caseStatus: newVal});
  };

  // ── Manual safety-net button: re-sync every Accepted entry into Cases + Serials ──
  const syncAllAccepted = () => {
    const acceptedRaw = filtered.filter(e=>e.verification==="Accepted");
    if (!acceptedRaw.length) return confirm("No Accepted entries found to sync.", null);

    // Assign case numbers to any accepted entries that don't have one yet,
    // BEFORE doing anything else — so the same resolved number is used
    // consistently for both the Case and the Serial Number record below,
    // instead of promoteToCase generating one that this function's own
    // closure wouldn't see yet. A local running counter (keyed by year) is
    // used instead of calling getNextCaseNo fresh for each one — otherwise
    // multiple unnumbered entries in the same batch would all read the same
    // "current max" from React state and collide on the identical number.
    const nextNumCache = {};
    const nextNumFor = (yearPrefix) => {
      if (!(yearPrefix in nextNumCache)) {
        nextNumCache[yearPrefix] = parseInt(getNextCaseNo(yearPrefix).split("/")[1], 10);
      }
      const num = nextNumCache[yearPrefix]++;
      return `${yearPrefix}/${num}`;
    };
    const accepted = acceptedRaw.map(e => {
      if (e.caseNo) return e;
      const yearPrefix = String(e.year || globalYear).slice(-2);
      const caseNo = nextNumFor(yearPrefix);
      crud.workplan.save({ ...e, caseNo });
      return { ...e, caseNo };
    });

    accepted.forEach(e=>promoteToCase(e,{silent:true}));
    // Also sync titles into Serial Numbers via Firestore
    if (crud?.serials) {
      accepted.forEach(e => {
        const safeId = "case_" + e.caseNo.replace(/[^a-zA-Z0-9_-]/g, "_");
        const existing = serials.find(s => canonicalKey(s.code) === canonicalKey(e.caseNo));
        crud.serials.save({
          id: existing?.id || safeId,
          code: e.caseNo,
          title: e.title || existing?.title || e.description || e.name || e.caseNo,
          description: existing?.description || "Work Plan entry",
          category: existing?.category || "Other",
        });
      });
    }
    confirm(`✅ Synced ${accepted.length} accepted case(s) into Cases and Serial Numbers.`, null);
  };

  const [quickFilter, setQuickFilter] = useState("all"); // all | incomplete | done | pending-verify

  const filtered = entries.filter(e=>(e.year||globalYear)===filterYear &&
    (!search || [e.srNo,e.name,e.caseNo,e.description,e.reference].some(v=>v?.toLowerCase().includes(search.toLowerCase())) || (search && canonicalKey(e.caseNo)===canonicalKey(search)))
  ).filter(e=>{
    if (quickFilter==="all") return true;
    if (quickFilter==="done") return e.caseStatus==="Closed";
    if (quickFilter==="rejected") return e.caseStatus==="Rejected";
    if (quickFilter==="incomplete") return e.caseStatus!=="Closed" && e.caseStatus!=="Rejected";
    if (quickFilter==="pending-verify") return e.verification==="Pending";
    return true;
  }).sort((a, b) => {
    // Same natural sort as Serial Numbers / Cases — 26/1 before 26/2 before
    // 26/10, and Sp01/Sp02.. and Um01/Um02.. each ordered correctly within
    // their own group rather than mixed alphabetically.
    const key = (code) => (code || "").toLowerCase().replace(/\d+/g, (m) => m.padStart(10, "0"));
    return key(a.caseNo).localeCompare(key(b.caseNo));
  });

  // Verification = the decision on whether the case is approved (separate track)
  const verBg  = { Pending:"#fff9c4", Accepted:"#c8e6c9", Rejected:"#ffcdd2" };
  const verCol = { Pending:"#f57f17", Accepted:"#1b5e20", Rejected:"#b71c1c" };
  // Status = where the case currently is in the workflow (separate track, blue/grey family)
  const stBg   = { Pending:"#e1f5fe", "In Progress":"#bbdefb", Closed:"#cfd8dc", Rejected:"#ffcdd2" };
  const stCol  = { Pending:"#0277bd", "In Progress":"#0d47a1", Closed:"#37474f", Rejected:"#b71c1c" };

  // ── Checkbox helper for form ──
  const FB = ({f,l}) => (
    <label style={{ display:"flex",alignItems:"center",gap:5,fontSize:12,cursor:"pointer",padding:"3px 0" }}>
      <input type="checkbox" checked={!!form[f]} onChange={()=>toggle(f)}
        style={{ width:15,height:15,accentColor:"#1565C0",cursor:"pointer" }} />
      {l}
    </label>
  );

  // ── Checkbox WITH per-item N/A button ────────────────────────────────────
  // Layout: [☑ Label .............. N/A]  — checkbox left, N/A right, full row width
  const naKey = (f) => f + "_na";
  const FBna = ({f,l}) => {
    const isNA      = !!form[naKey(f)];
    const isChecked = !!form[f] && !isNA;
    return (
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", padding:"4px 6px", borderRadius:6, background: isNA?"#fafafa":"transparent", border: isNA?"1px solid #f5f5f5":"1px solid transparent", marginBottom:2 }}>
        {/* Left: checkbox + label */}
        <label style={{ display:"flex", alignItems:"center", gap:6, fontSize:12, cursor:isNA?"default":"pointer", opacity:isNA?0.45:1, flex:1, marginRight:8 }}>
          <input type="checkbox" checked={isChecked} disabled={isNA}
            onChange={()=>toggle(f)}
            style={{ width:14, height:14, accentColor:"#1565C0", cursor:isNA?"default":"pointer", flexShrink:0 }} />
          <span style={{ textDecoration:isNA?"line-through":"none", color:isNA?"#bbb":"inherit", userSelect:"none" }}>{l}</span>
        </label>
        {/* Right: N/A toggle button */}
        <button type="button"
          onClick={()=>setForm(prev=>({ ...prev, [naKey(f)]:!isNA, [f]: isNA ? prev[f] : false }))}
          style={{
            fontSize:9, padding:"2px 7px", borderRadius:10, cursor:"pointer", flexShrink:0,
            background: isNA?"#ffcdd2":"#f5f5f5",
            color:       isNA?"#c62828":"#9e9e9e",
            border:     `1px solid ${isNA?"#ef9a9a":"#e0e0e0"}`,
            fontWeight:  isNA?"bold":"normal",
          }}
          title={isNA?"Click to clear N/A":"Click to mark as N/A — not applicable for this case"}
        >{isNA ? "✕ N/A" : "N/A"}</button>
      </div>
    );
  };
  // ── Inline toggle cell for table ──
  const TC = ({entry,field}) => (
    <td style={{ textAlign:"center", padding:"4px 3px", borderBottom:"1px solid #eee" }}>
      <button onClick={()=>crud.workplan.save({...entry,[field]:!entry[field]})}
        style={{ background:"none",border:"none",cursor:"pointer",fontSize:15,padding:0,lineHeight:1 }}>
        {entry[field]?"✅":"⬜"}
      </button>
    </td>
  );

  // ── Progress calculator — a smarter view than raw checkboxes ──
  const ALL_STEPS = ["cnicDone","initialFormDone","estamp","purchasing","dataEntry","fileMaintained",
    "photosVideos","videoEditor","storyWriter","fbIdId","fbIdTagging","fbIdPage1","fbIdPage2",
    "waId","waPage1","waPage2","replyId","replyPage1","replyPage2"];
  const getProgress = (e) => {
    const done = ALL_STEPS.filter(s=>e[s]).length;
    return Math.round((done/ALL_STEPS.length)*100);
  };
  const progressColor = (p) => p===100?"#2e7d32":p>=60?"#1565C0":p>=30?"#f57f17":"#c62828";

  // ── Print full work plan HTML ──
  const printWorkPlan = () => {
    const rows = filtered.map((e,i)=>[
      i+1, e.name||"", e.mobile||"", e.address||"", e.reference||"",
      e.description||"", e.problemIssue||"", e.verification,
      e.caseStatus, `${getProgress(e)}%`
    ]);
    showPreview(workPlanPrintHTML(filterYear, rows));
  };

  return (
    <div>
      <PageHeader title={`Work Plan ${filterYear}`} sub="Case tracking — Documentation — Social Media" />

      {/* ── FORM ── */}
      <div style={{ background:"white", borderRadius:12, padding:18, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", marginBottom:20 }}>
        <h3 style={{ margin:"0 0 14px", color:"#1565C0", fontSize:14, borderBottom:"2px solid #1565C0", paddingBottom:8 }}>
          {editing ? "✏️ Edit Entry" : "➕ Add New Entry"}
        </h3>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))", gap:10 }}>
          <div>
            <label style={lbl}>Year</label>
            <select style={inp} value={form.year} onChange={e=>setForm({...form,year:e.target.value})}>
              {years.map(y=><option key={y}>{y}</option>)}
            </select>
          </div>
          <div><label style={lbl}>Sr. No.</label><input style={inp} value={form.srNo} onChange={e=>setForm({...form,srNo:e.target.value})} placeholder="Row number" /></div>
          <div><label style={lbl}>Name *</label><input style={inp} value={form.name} onChange={e=>setForm({...form,name:e.target.value})} /></div>
          <div><label style={lbl}>Mobile No.</label><input style={inp} value={form.mobile} onChange={e=>setForm({...form,mobile:e.target.value})} /></div>
          <div><label style={lbl}>Address</label><input style={inp} value={form.address} onChange={e=>setForm({...form,address:e.target.value})} /></div>
          <div><label style={lbl}>CNIC No.</label><input style={inp} inputMode="numeric" value={form.cnic||""} onChange={e=>setForm({...form,cnic:formatCnic(e.target.value)})} placeholder="35202-1234567-1" /></div>
          <div><label style={lbl}>Tehsil</label><input style={inp} value={form.tehsil||""} onChange={e=>setForm({...form,tehsil:e.target.value})} /></div>
          <div><label style={lbl}>District</label><input style={inp} value={form.district||""} onChange={e=>setForm({...form,district:e.target.value})} /></div>
          <div><label style={lbl}>Reference</label><input style={inp} value={form.reference} onChange={e=>setForm({...form,reference:e.target.value})} /></div>
        </div>
        {/* Title field — spans full width */}
        <div style={{ marginTop:8 }}>
          <label style={lbl}>📝 Title of Case <span style={{ color: "#667480", fontWeight:"normal" }}>(auto-syncs to Cases title & Serial Numbers)</span></label>
          <input style={{ ...inp, fontWeight:"bold", fontSize:13 }} value={form.title} onChange={e=>setForm({...form,title:e.target.value})} placeholder="Main title of this case/entry" />
        </div>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))", gap:10, marginTop:8 }}>
          <div>
            <label style={lbl}>✅ Verification <span style={{ color: "#667480", fontWeight:"normal" }}>(Accept / Reject decision)</span></label>
            <select style={{ ...inp, background:verBg[form.verification], color:verCol[form.verification], fontWeight:"bold" }}
              value={form.verification} onChange={e=>setForm({...form,verification:e.target.value})}>
              {["Pending","Accepted","Rejected"].map(v=><option key={v}>{v}</option>)}
            </select>
          </div>
          <div>
            <label style={lbl}>🔄 Case Status <span style={{ color: "#667480", fontWeight:"normal" }}>(Workflow progress)</span></label>
            <select style={{ ...inp, background:stBg[form.caseStatus]||"white", color:stCol[form.caseStatus]||"#333", fontWeight:"bold" }}
              value={form.caseStatus} onChange={e=>setForm({...form,caseStatus:e.target.value})}>
              {["Pending","In Progress","Closed","Rejected"].map(v=><option key={v}>{v}</option>)}
            </select>
          </div>
        </div>
        {form.verification==="Accepted" && (
          <div style={{ background:"#e8f5e9", border:"1px solid #a5d6a7", borderRadius:8, padding:"8px 12px", marginTop:8, fontSize:11, color:"#2e7d32" }}>
            ✓ Accepted cases are automatically added to the Cases section using the Case No, name, mobile, description and documentation info entered here.
          </div>
        )}
        <div className="roh-stack" style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginTop:8 }}>
          <div>
            <label style={lbl}>Description</label>
            <textarea style={{ ...inp, height:55, resize:"vertical" }} value={form.description} onChange={e=>setForm({...form,description:e.target.value})} />
          </div>
          <div>
            <label style={lbl}>Problem / Issue</label>
            <textarea style={{ ...inp, height:55, resize:"vertical" }} value={form.problemIssue} onChange={e=>setForm({...form,problemIssue:e.target.value})} />
          </div>
        </div>

        {/* Three coloured sections side by side */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(220px,1fr))", gap:10, marginTop:12 }}>

          {/* Orange — Documentation */}
          <div style={{ background:"#fff8e1", border:"1px solid #ffcc80", borderRadius:10, padding:"12px 14px" }}>
            <div style={{ fontWeight:"bold", fontSize:12, color:"#e65100", marginBottom:8, display:"flex", alignItems:"center", gap:6 }}>
              <span style={{ background:"#ff9800", color:"white", borderRadius:4, padding:"1px 6px", fontSize:10 }}>ORANGE</span>
              Documentation / Purchasing
            </div>
            <div><label style={lbl}>Case No</label><input style={inp} value={form.caseNo} onChange={e=>handleWPCaseNoChange(e.target.value)} placeholder="e.g. 26/1" /></div>
            {form.caseNo && !editing && (() => {
              const matchSerial = serials.find(s => canonicalKey(s.code) === canonicalKey(form.caseNo));
              const matchEntry = entries.find(x => canonicalKey(x.caseNo) === canonicalKey(form.caseNo));
              const matchCase = cases.find(c => canonicalKey(c.caseNo) === canonicalKey(form.caseNo));
              if (matchEntry || matchCase) return <div style={{ fontSize:10, color:"#c62828", marginTop:-4, marginBottom:6 }}>⚠ Already used {matchEntry?"in Work Plan":"in Cases"} — pick a different number</div>;
              if (matchSerial) return <div style={{ fontSize:10, color:"#2e7d32", marginTop:-4, marginBottom:6 }}>✓ Matches Serial "{matchSerial.title}"</div>;
              return null;
            })()}
            <div style={{ display:"flex", flexDirection:"column", gap:2 }}>
              <FBna f="cnicDone"        l="CNIC" />
              <FBna f="initialFormDone" l="Initial Form" />
              <FBna f="estamp"          l="E-stamp" />
              <FBna f="purchasing"      l="Purchasing" />
              <FBna f="dataEntry"       l="Data Entry" />
              <FBna f="fileMaintained"  l="File Maintained" />
            </div>
          </div>

          {/* Yellow — Post Prep + Sharing FB Id */}
          <div style={{ background:"#fffde7", border:"1px solid #fff176", borderRadius:10, padding:"12px 14px" }}>
            <div style={{ fontWeight:"bold", fontSize:12, color:"#f57f17", marginBottom:8, display:"flex", alignItems:"center", gap:6 }}>
              <span style={{ background:"#fdd835", color:"#333", borderRadius:4, padding:"1px 6px", fontSize:10 }}>YELLOW</span>
              Social Media
            </div>
            <div style={{ fontSize:10, fontWeight:"bold", color:"#555", marginBottom:4 }}>Post Preparation</div>
            <div style={{ display:"flex", flexDirection:"column", gap:2, marginBottom:8 }}>
              <FBna f="photosVideos" l="Photos/Videos" />
              <FBna f="videoEditor"  l="Video Editor" />
              <FBna f="storyWriter"  l="Story Writer" />
            </div>
            <div style={{ fontSize:10, fontWeight:"bold", color:"#555", marginBottom:4 }}>Sharing on FB Id</div>
            <div style={{ display:"flex", flexDirection:"column", gap:2, marginBottom:8 }}>
              <FBna f="fbIdId"      l="ID" />
              <FBna f="fbIdTagging" l="Tagging" />
              <FBna f="fbIdPage1"   l="Page 1" />
              <FBna f="fbIdPage2"   l="Page 2" />
            </div>
          </div>

          {/* Yellow 2 — WhatsApp + Replies + Links */}
          <div style={{ background:"#f9fbe7", border:"1px solid #dce775", borderRadius:10, padding:"12px 14px" }}>
            <div style={{ fontWeight:"bold", fontSize:12, color:"#558b2f", marginBottom:8, display:"flex", alignItems:"center", gap:6 }}>
              <span style={{ background:"#8bc34a", color:"white", borderRadius:4, padding:"1px 6px", fontSize:10 }}>YELLOW</span>
              WhatsApp + Replies
            </div>
            <div style={{ fontSize:10, fontWeight:"bold", color:"#555", marginBottom:4 }}>Sharing on WhatsApp</div>
            <div style={{ display:"flex", flexDirection:"column", gap:2, marginBottom:8 }}>
              <FBna f="waId"    l="ID" />
              <FBna f="waPage1" l="Page 1" />
              <FBna f="waPage2" l="Page 2" />
            </div>
            <div style={{ fontSize:10, fontWeight:"bold", color:"#555", marginBottom:4 }}>Replying to Comments</div>
            <div style={{ display:"flex", flexDirection:"column", gap:2, marginBottom:10 }}>
              <FBna f="replyId"    l="Id" />
              <FBna f="replyPage1" l="Page 1" />
              <FBna f="replyPage2" l="Page 2" />
            </div>
            {/* Facebook Link with N/A button */}
            <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:4 }}>
              <label style={lbl}>Facebook Link</label>
              <button type="button"
                onClick={()=>setForm(f=>({...f, fbLink_na:!f.fbLink_na, fbLink: f.fbLink_na ? f.fbLink : ""}))}
                style={{ fontSize:9, padding:"2px 7px", borderRadius:10, cursor:"pointer",
                  background: form.fbLink_na?"#ffcdd2":"#f5f5f5",
                  color:       form.fbLink_na?"#c62828":"#9e9e9e",
                  border:     `1px solid ${form.fbLink_na?"#ef9a9a":"#e0e0e0"}`,
                  fontWeight:  form.fbLink_na?"bold":"normal" }}>
                {form.fbLink_na ? "✕ N/A" : "N/A"}
              </button>
            </div>
            {form.fbLink_na
              ? <div style={{ fontSize:11, color: "#667480", padding:"6px 8px", background:"#fafafa", borderRadius:6, border:"1px solid #f5f5f5", textDecoration:"line-through", marginBottom:8 }}>Facebook Link — N/A</div>
              : <input style={inp} value={form.fbLink} onChange={e=>setForm({...form,fbLink:e.target.value})} placeholder="https://facebook.com/..." />
            }
            <label style={lbl}>Notes</label>
            <textarea style={{ ...inp, height:40, resize:"vertical" }} value={form.caseNotes} onChange={e=>setForm({...form,caseNotes:e.target.value})} />
          </div>
        </div>

        <div style={{ display:"flex", gap:8, marginTop:14 }}>
          <button onClick={save} disabled={saving} style={{ ...btnPrimary, opacity: saving?0.6:1, cursor: saving?"not-allowed":"pointer" }}>{saving ? "Saving..." : (editing?"💾 Update Entry":"➕ Add Entry")}</button>
          {editing && <button onClick={()=>{setForm({...BLANK,year:globalYear});setEditing(null);}} style={btnSec}>Cancel</button>}
        </div>
      </div>

      {/* ── TABLE ── */}
      <div style={{ background:"white", borderRadius:12, padding:18, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
        {/* Toolbar */}
        <div style={{ display:"flex", gap:8, marginBottom:14, flexWrap:"wrap", alignItems:"center" }}>
          <input style={{ ...inp, flex:1, margin:0, minWidth:140 }} placeholder="Search name, case no, description..." value={search} onChange={e=>setSearch(e.target.value)} />
          <select style={{ ...inp, margin:0, width:90 }} value={filterYear} onChange={e=>setFilterYear(e.target.value)}>
            {years.map(y=><option key={y}>{y}</option>)}
          </select>
          <div style={{ display:"flex", gap:4 }}>
            <button onClick={()=>setViewMode("table")} style={{ ...btnSm, background:viewMode==="table"?"#1565C0":"#e3f2fd", color:viewMode==="table"?"white":"#1565C0", padding:"6px 10px" }}>📊 Table</button>
            <button onClick={()=>setViewMode("cards")} style={{ ...btnSm, background:viewMode==="cards"?"#1565C0":"#e3f2fd", color:viewMode==="cards"?"white":"#1565C0", padding:"6px 10px" }}>📱 Cards</button>
          </div>
          <select value={quickFilter} onChange={e=>setQuickFilter(e.target.value)} style={{ ...inp, margin:0, width:150, fontWeight:"bold" }}>
            <option value="all">Show: All Cases</option>
            <option value="incomplete">Show: Pending Only</option>
            <option value="done">Show: Closed/Completed Only</option>
            <option value="rejected">Show: Rejected Only</option>
            <option value="pending-verify">Show: Pending Verification</option>
          </select>
          <button onClick={syncAllAccepted} style={{ ...btnSec, margin:0, background:"#e8f5e9", color:"#2e7d32", border:"1px solid #a5d6a7" }}>🔄 Sync Accepted → Cases</button>
          <button onClick={printWorkPlan} style={{ ...btnSec, margin:0 }}>🖨 Print</button>
          <button onClick={()=>downloadCSV([
            ["Year","Sr","Name","Mobile","Address","CNIC No","Tehsil","District","Reference","Description","Problem","Verification","Case No","CNIC","Init Form","E-stamp","Purchase","Data Entry","File","Photos","Video Editor","Story","FB Id-ID","FB Id-Tag","FB Id-P1","FB Id-P2","FB Pg-Scene","FB Pg-Perm","FB Pg-List","WA-ID","WA-P1","WA-P2","Reply Id","Reply P1","Reply P2","FB Link","Notes","Status"],
            ...filtered.map(e=>[e.year,e.srNo,e.name,e.mobile,e.address,e.cnic||"",e.tehsil||"",e.district||"",e.reference,e.description,e.problemIssue,e.verification,
              e.caseNo,e.cnicDone?"Yes":"",e.initialFormDone?"Yes":"",e.estamp?"Yes":"",e.purchasing?"Yes":"",e.dataEntry?"Yes":"",e.fileMaintained?"Yes":"",
              e.photosVideos?"Yes":"",e.videoEditor?"Yes":"",e.storyWriter?"Yes":"",
              e.fbIdId?"Yes":"",e.fbIdTagging?"Yes":"",e.fbIdPage1?"Yes":"",e.fbIdPage2?"Yes":"",
              e.fbPageScene?"Yes":"",e.fbPagePermission?"Yes":"",e.fbPageLists?"Yes":"",
              e.waId?"Yes":"",e.waPage1?"Yes":"",e.waPage2?"Yes":"",
              e.replyId?"Yes":"",e.replyPage1?"Yes":"",e.replyPage2?"Yes":"",
              e.fbLink,e.caseNotes,e.caseStatus])
          ],"workplan.csv")} style={{ ...btnSec, margin:0 }}>📊 CSV</button>
          <ExcelImportButton
            moduleTitle="Work Plan"
            collectionName="workplan"
            columns={[
              { key: "name", label: "Name", required: true, type: "text", note: "Beneficiary/applicant name" },
              { key: "mobile", label: "Mobile", required: false, type: "text", note: "Contact number" },
              { key: "cnic", label: "CNIC", required: false, type: "text", note: "13 digits, e.g. 35202-1234567-1" },
              { key: "tehsil", label: "Tehsil", required: false, type: "text", note: "Tehsil" },
              { key: "district", label: "District", required: false, type: "text", note: "District" },
              { key: "address", label: "Address", required: false, type: "text", note: "Home address" },
              { key: "reference", label: "Reference", required: false, type: "text", note: "Who referred this case" },
              { key: "description", label: "Description", required: false, type: "text", note: "Brief description of the request" },
              { key: "problemIssue", label: "Problem", required: false, type: "text", note: "The problem/issue being addressed" },
              { key: "caseNo", label: "Case No", required: false, type: "text", note: "Optional case/serial number. Used to detect duplicates when present." },
              { key: "verification", label: "Verification", required: false, type: "text", note: "e.g. Pending, Accepted, Rejected. Defaults to Pending." },
              { key: "caseStatus", label: "Status", required: false, type: "text", note: "e.g. Pending, Active, Closed. Defaults to Pending." },
            ]}
            uniqueKeys={["caseNo"]}
            existingList={entries}
            afterImport={async (importedEntries) => {
              // Any imported row that already comes in as "Accepted" should
              // go through the exact same promotion Cases + Serial Numbers
              // sync that happens when you manually mark an entry Accepted
              // in the UI — importing should never skip this. Rows with no
              // Case No get one auto-assigned too, same as everywhere else.
              const acceptedRaw = importedEntries.filter((e) => e.verification === "Accepted");
              if (!acceptedRaw.length) return;
              const nextNumCache = {};
              const nextNumFor = (yearPrefix) => {
                if (!(yearPrefix in nextNumCache)) {
                  nextNumCache[yearPrefix] = parseInt(getNextCaseNo(yearPrefix).split("/")[1], 10);
                }
                const num = nextNumCache[yearPrefix]++;
                return `${yearPrefix}/${num}`;
              };
              const accepted = acceptedRaw.map((e) => {
                if (e.caseNo) return e;
                const yearPrefix = String(e.year || globalYear).slice(-2);
                const caseNo = nextNumFor(yearPrefix);
                crud.workplan.save({ ...e, caseNo });
                return { ...e, caseNo };
              });
              accepted.forEach((e) => promoteToCase(e, { silent: true }));
              if (crud?.serials) {
                accepted.forEach((e) => {
                  const safeId = "case_" + e.caseNo.replace(/[^a-zA-Z0-9_-]/g, "_");
                  const existing = serials.find((s) => canonicalKey(s.code) === canonicalKey(e.caseNo));
                  crud.serials.save({
                    id: existing?.id || safeId,
                    code: e.caseNo,
                    title: e.title || existing?.title || e.description || e.name || e.caseNo,
                    description: existing?.description || "Work Plan entry",
                    category: existing?.category || "Other",
                  });
                });
              }
            }}
            buildRecord={(record) => ({
              ...record, year: globalYear, srNo: "", title: "",
              verification: record.verification || "Pending",
              caseStatus: record.caseStatus || "Pending",
              cnicDone:false, initialFormDone:false, estamp:false, purchasing:false, dataEntry:false, fileMaintained:false,
              photosVideos:false, videoEditor:false, storyWriter:false,
              fbIdId:false, fbIdTagging:false, fbIdPage1:false, fbIdPage2:false,
              fbPageScene:false, fbPagePermission:false, fbPageLists:false,
              waId:false, waPage1:false, waPage2:false,
              replyId:false, replyPage1:false, replyPage2:false,
              fbLink:"", caseNotes:"",
              cnicDone_na:false, initialFormDone_na:false, estamp_na:false, purchasing_na:false, dataEntry_na:false, fileMaintained_na:false,
              photosVideos_na:false, videoEditor_na:false, storyWriter_na:false,
              fbIdId_na:false, fbIdTagging_na:false, fbIdPage1_na:false, fbIdPage2_na:false,
              waId_na:false, waPage1_na:false, waPage2_na:false,
              replyId_na:false, replyPage1_na:false, replyPage2_na:false, fbLink_na:false, smNA:false,
            })}
            demoRows={[
              { name: "Hassan Raza", mobile: "03001231234", address: "Multan", reference: "Local Volunteer", description: "Requesting food assistance", problemIssue: "Lost job, no income", caseNo: "26/5", verification: "Pending", caseStatus: "Pending" },
              { name: "Ayesha Noor", mobile: "03004561234", address: "Faisalabad", reference: "Community Referral", description: "Requesting medical support", problemIssue: "Chronic illness, no funds for treatment", caseNo: "26/6", verification: "Pending", caseStatus: "Pending" },
            ]}
          />
        </div>

        <div style={{ fontSize:12, color:"#888", marginBottom:10, display:"flex", gap:14, flexWrap:"wrap", alignItems:"center" }}>
          <span>{filtered.length} entries — {filterYear}</span>
          <span style={{ borderLeft:"1px solid #ddd", paddingLeft:14 }}>
            <span style={{ color:"#888", fontSize:10 }}>VERIFICATION:</span>{" "}
            Accepted <strong style={{ color:"#1b5e20" }}>{filtered.filter(e=>e.verification==="Accepted").length}</strong>{" "}
            Pending <strong style={{ color:"#f57f17" }}>{filtered.filter(e=>e.verification==="Pending").length}</strong>{" "}
            Rejected <strong style={{ color:"#b71c1c" }}>{filtered.filter(e=>e.verification==="Rejected").length}</strong>
          </span>
          <span style={{ borderLeft:"1px solid #ddd", paddingLeft:14 }}>
            <span style={{ color:"#888", fontSize:10 }}>STATUS:</span>{" "}
            In Progress <strong style={{ color:"#0d47a1" }}>{filtered.filter(e=>e.caseStatus==="In Progress").length}</strong>{" "}
            Closed <strong style={{ color:"#37474f" }}>{filtered.filter(e=>e.caseStatus==="Closed").length}</strong>
          </span>
        </div>

        {/* ── CARDS VIEW (mobile friendly) ── */}
        {viewMode==="cards" && (
          <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(300px,1fr))", gap:14 }}>
            {filtered.length===0 && <div style={{ textAlign:"center", padding:40, color: "#667480", gridColumn:"1/-1" }}>No entries for {filterYear}</div>}
            {filtered.map((e,i)=>(
              <div key={e.id} style={{ border:"1px solid #eee", borderRadius:10, overflow:"hidden", boxShadow:"0 1px 4px rgba(0,0,0,0.07)" }}>
                {/* Card header — green */}
                <div style={{ background:"#4caf50", color:"white", padding:"8px 12px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                  <div>
                    <div style={{ fontWeight:"bold", fontSize:14 }}>{e.name||"—"} {cases?.some(c=>c.caseNo===e.caseNo) && <span title="Already in Cases" style={{ fontSize:11 }}>📋</span>}</div>
                    <div style={{ fontSize:11, opacity:0.85 }}>{e.mobile||""} {e.cnic?("• CNIC "+e.cnic):""} {e.address?("• "+e.address):""}{(e.tehsil||e.district)?(" • "+[e.tehsil,e.district].filter(Boolean).join(", ")):""}</div>
                  </div>
                  <div style={{ textAlign:"right" }}>
                    <div style={{ fontSize:11, background:"rgba(0,0,0,0.2)", borderRadius:10, padding:"2px 8px", marginBottom:3 }}>#{e.srNo||i+1}</div>
                    <select value={e.verification} onChange={ev=>setVerificationInline(e.id, ev.target.value)}
                      style={{ background:verBg[e.verification], color:verCol[e.verification], fontSize:10, border:"none", borderRadius:10, padding:"2px 6px", fontWeight:"bold", cursor:"pointer" }}>
                      {["Pending","Accepted","Rejected"].map(v=><option key={v} value={v}>{v}</option>)}
                    </select>
                  </div>
                </div>
                {/* Progress bar — quick visual of how complete the case is */}
                <div style={{ padding:"8px 12px 0" }}>
                  <div style={{ display:"flex", justifyContent:"space-between", fontSize:10, color:"#888", marginBottom:3 }}>
                    <span>Progress</span><span style={{ fontWeight:"bold", color:progressColor(getProgress(e)) }}>{getProgress(e)}%</span>
                  </div>
                  <div style={{ background:"#eee", borderRadius:6, height:7, overflow:"hidden" }}>
                    <div style={{ height:"100%", width:`${getProgress(e)}%`, background:progressColor(getProgress(e)), borderRadius:6, transition:"width 0.3s" }} />
                  </div>
                </div>
                {/* Card body */}
                <div style={{ padding:"10px 12px" }}>
                  {e.description && <div style={{ fontSize:12, marginBottom:6 }}><span style={{ color:"#888", fontSize:10 }}>Description: </span>{e.description}</div>}
                  {e.problemIssue && <div style={{ fontSize:12, marginBottom:8 }}><span style={{ color:"#888", fontSize:10 }}>Problem: </span>{e.problemIssue}</div>}

                  {/* Orange strip */}
                  <div style={{ background:"#fff8e1", borderRadius:6, padding:"7px 10px", marginBottom:8 }}>
                    <div style={{ fontSize:10, fontWeight:"bold", color:"#e65100", marginBottom:5 }}>📁 Documentation — Case: {e.caseNo||"—"}</div>
                    <div style={{ display:"flex", gap:6, flexWrap:"wrap" }}>
                      {[["cnicDone","CNIC"],["initialFormDone","Form"],["estamp","E-stamp"],["purchasing","Purchase"],["dataEntry","Data"],["fileMaintained","File"]].map(([f,l])=>(
                        <span key={f} style={{ fontSize:10, background:e[f]?"#c8e6c9":"#ffebee", color:e[f]?"#1b5e20":"#c62828", borderRadius:10, padding:"2px 7px" }}>{e[f]?"✓":""} {l}</span>
                      ))}
                    </div>
                  </div>
                  {/* Yellow strip */}
                  <div style={{ background:"#fffde7", borderRadius:6, padding:"7px 10px" }}>
                    <div style={{ fontSize:10, fontWeight:"bold", color:"#f57f17", marginBottom:5 }}>📱 Social Media</div>
                    <div style={{ display:"flex", gap:4, flexWrap:"wrap" }}>
                      {[["photosVideos","📷"],["videoEditor","🎬"],["storyWriter","✍"],["fbIdId","FB-ID"],["fbIdTagging","Tag"],["fbIdPage1","P1"],["fbIdPage2","P2"],["fbPageScene","Scene"],["fbPagePermission","Perm"],["sharingFbId","FB"],["waId","WA"],["replyId","Reply"]].map(([f,l])=>(
                        e[f]?<span key={f} style={{ fontSize:10, background:"#e8f5e9", color:"#1b5e20", borderRadius:10, padding:"2px 7px" }}>✓ {l}</span>:null
                      ))}
                    </div>
                    {e.fbLink && <div style={{ marginTop:5 }}><a href={e.fbLink} target="_blank" style={{ fontSize:10, color:"#1565C0" }}>🔗 FB Link</a></div>}
                  </div>

                  <div style={{ display:"flex", gap:6, marginTop:10, justifyContent:"space-between", alignItems:"center" }}>
                    <select value={e.caseStatus||"Pending"} onChange={ev=>setStatusInline(e.id, ev.target.value)}
                      style={{ background:stBg[e.caseStatus]||"#eee", color:stCol[e.caseStatus]||"#333", fontSize:11, border:"none", borderRadius:8, padding:"3px 8px", fontWeight:"bold", cursor:"pointer" }}>
                      {["Pending","In Progress","Closed","Rejected"].map(v=><option key={v} value={v}>{v}</option>)}
                    </select>
                    <div>
                      <button onClick={()=>edit(e)} style={btnSm}>Edit</button>
                      <button onClick={()=>del(e.id)} style={{ ...btnSm, background:"#ffebee", color:"#c62828" }}>Del</button>
                    </div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}

        {/* ── TABLE VIEW (Excel-like, desktop) ── */}
        {viewMode==="table" && (
          <div style={{ overflowX:"auto" }}>
            <table style={{ borderCollapse:"collapse", fontSize:10, minWidth:1400 }}>
              <thead>
                {/* Row 1 — colour group headers */}
                <tr>
                  <th colSpan={10}  style={{ background:"#388e3c", color:"white", padding:"6px 8px", textAlign:"center", border:"1px solid #2e7d32", fontSize:11, fontWeight:"bold" }}>Work Plan {filterYear}</th>
                  <th colSpan={7}  style={{ background:"#f57c00", color:"white", padding:"6px 8px", textAlign:"center", border:"1px solid #e65100", fontSize:11, fontWeight:"bold" }}>Documentation / Purchasing</th>
                  <th colSpan={3}  style={{ background:"#fbc02d", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #f9a825", fontSize:11, fontWeight:"bold" }}>Post Preparation</th>
                  <th colSpan={4}  style={{ background:"#fdd835", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #f9a825", fontSize:11, fontWeight:"bold" }}>Sharing on FB Id</th>
                  <th colSpan={3}  style={{ background:"#fff176", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #f9a825", fontSize:11, fontWeight:"bold" }}>Sharing on FB Pages</th>
                  <th colSpan={3}  style={{ background:"#e6ee9c", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #dce775", fontSize:11, fontWeight:"bold" }}>Sharing on WhatsApp</th>
                  <th colSpan={3}  style={{ background:"#dce775", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #cddc39", fontSize:11, fontWeight:"bold" }}>Replying to Comments</th>
                  <th colSpan={3}  style={{ background:"#f5f5f5", color:"#333", padding:"6px 8px", textAlign:"center", border:"1px solid #eee", fontSize:11 }}>Links / Actions</th>
                </tr>
                {/* Row 2 — column headers */}
                <tr style={{ background:"#f9f9f9" }}>
                  {[
                    // Green
                    ["#","30px"],["Name","120px"],["Mobile","90px"],["Address","100px"],["Reference","80px"],["Description","120px"],["Problem/Issue","110px"],["Verification","80px"],["Status","70px"],["Progress","70px"],
                    // Orange
                    ["Case No","70px"],["CNIC","45px"],["Init Form","55px"],["E-stamp","45px"],["Purchase","50px"],["Data Entry","55px"],["File","40px"],
                    // Yellow — Post Prep
                    ["Photos","45px"],["Video Ed.","50px"],["Story","40px"],
                    // FB Id
                    ["ID","35px"],["Tagging","45px"],["Pg 1","35px"],["Pg 2","35px"],
                    // FB Pages
                    ["Scenes","45px"],["Perm","40px"],["Lists","35px"],
                    // WA
                    ["ID","35px"],["Pg 1","35px"],["Pg 2","35px"],
                    // Reply
                    ["Id","35px"],["Pg 1","35px"],["Pg 2","35px"],
                    // Links
                    ["FB Link","80px"],["Notes","70px"],["Actions","70px"],
                  ].map(([h,w],i)=>(
                    <th key={i} style={{ border:"1px solid #ddd", padding:"5px 4px", textAlign:"center", fontSize:9, whiteSpace:"nowrap", minWidth:w, fontWeight:"bold", color:"#333" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filtered.length===0 && (
                  <tr><td colSpan={35} style={{ textAlign:"center", padding:28, color: "#667480", fontSize:13 }}>No entries for {filterYear}. Add one above.</td></tr>
                )}
                {filtered.map((e,i)=>(
                  <tr key={e.id} style={{ background:i%2===0?"white":"#fafafa" }}
                    onMouseEnter={ev=>ev.currentTarget.style.background="#e3f2fd"}
                    onMouseLeave={ev=>ev.currentTarget.style.background=i%2===0?"white":"#fafafa"}>
                    {/* Green cells */}
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", textAlign:"center", color: "#667480", fontSize:10 }}>{e.srNo||i+1}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontWeight:"bold", fontSize:11 }}>
                      <button onClick={()=>setExpandRow(expandRow===e.id?null:e.id)} style={{ background:"none",border:"none",cursor:"pointer",color:"#1565C0",fontFamily: FONT,fontSize:11,padding:0,textAlign:"left" }}>{e.name||"—"}</button>
                    </td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:10 }}>{e.mobile||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:10, maxWidth:100, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{e.address||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:10 }}>{e.reference||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:10, maxWidth:120, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{e.description||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:10, maxWidth:110, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{e.problemIssue||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"3px 4px", textAlign:"center" }}>
                      <select value={e.verification} onChange={ev=>setVerificationInline(e.id, ev.target.value)}
                        style={{ background:verBg[e.verification]||"#eee", color:verCol[e.verification]||"#333", borderRadius:8, padding:"2px 4px", fontSize:9, fontWeight:"bold", border:"none", cursor:"pointer" }}>
                        {["Pending","Accepted","Rejected"].map(v=><option key={v} value={v}>{v}</option>)}
                      </select>
                    </td>
                    <td style={{ border:"1px solid #eee", padding:"3px 4px", textAlign:"center" }}>
                      <select value={e.caseStatus||"Pending"} onChange={ev=>setStatusInline(e.id, ev.target.value)}
                        style={{ background:stBg[e.caseStatus]||"#eee", color:stCol[e.caseStatus]||"#333", borderRadius:8, padding:"2px 4px", fontSize:9, fontWeight:"bold", border:"none", cursor:"pointer" }}>
                        {["Pending","In Progress","Closed","Rejected"].map(v=><option key={v} value={v}>{v}</option>)}
                      </select>
                    </td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px" }}>
                      <div style={{ display:"flex", alignItems:"center", gap:4 }}>
                        <div style={{ background:"#eee", borderRadius:5, height:6, width:36, overflow:"hidden" }}>
                          <div style={{ height:"100%", width:`${getProgress(e)}%`, background:progressColor(getProgress(e)) }} />
                        </div>
                        <span style={{ fontSize:9, color:progressColor(getProgress(e)), fontWeight:"bold" }}>{getProgress(e)}%</span>
                      </div>
                    </td>
                    {/* Orange cells */}
                    <td style={{ border:"1px solid #ffe082", padding:"4px 5px", textAlign:"center", background:"#fffde7", fontWeight:"bold", fontSize:10, color:"#D32F2F" }}>{e.caseNo||"—"}</td>
                    {["cnicDone","initialFormDone","estamp","purchasing","dataEntry","fileMaintained"].map(f=><TC key={f} entry={e} field={f} />)}
                    {/* Yellow — Post Prep */}
                    {["photosVideos","videoEditor","storyWriter"].map(f=><TC key={f} entry={e} field={f} />)}
                    {/* FB Id */}
                    {["fbIdId","fbIdTagging","fbIdPage1","fbIdPage2"].map(f=><TC key={f} entry={e} field={f} />)}
                    {/* FB Pages */}
                    {/* FB Pages — removed per user request */}
                    {/* WA */}
                    {["waId","waPage1","waPage2"].map(f=><TC key={f} entry={e} field={f} />)}
                    {/* Reply */}
                    {["replyId","replyPage1","replyPage2"].map(f=><TC key={f} entry={e} field={f} />)}
                    {/* Links */}
                    <td style={{ border:"1px solid #eee", padding:"4px 5px" }}>
                      {e.fbLink ? <a href={e.fbLink} target="_blank" style={{ color:"#1565C0", fontSize:9 }}>🔗 Link</a> : <span style={{ color:"#ccc", fontSize:9 }}>—</span>}
                    </td>
                    <td style={{ border:"1px solid #eee", padding:"4px 5px", fontSize:9, color:"#888" }}>{e.caseNotes||"—"}</td>
                    <td style={{ border:"1px solid #eee", padding:"4px 3px", textAlign:"center" }}>
                      <button onClick={()=>edit(e)} style={{ ...btnSm, padding:"3px 6px", fontSize:9, marginRight:2 }}>Edit</button>
                      <button onClick={()=>del(e.id)} style={{ ...btnSm, background:"#ffebee", color:"#c62828", padding:"3px 6px", fontSize:9 }}>Del</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        {/* Expanded row detail */}
        {expandRow && (() => { const e = filtered.find(x=>x.id===expandRow); return e ? (
          <div style={{ background:"#f0f7ff", borderRadius:10, padding:"14px 18px", marginTop:12, border:"1px solid #bbdefb" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:8 }}>
              <strong style={{ color:"#1565C0" }}>{e.name} — Details</strong>
              <button onClick={()=>setExpandRow(null)} style={{ background:"none",border:"none",color:"#888",cursor:"pointer",fontSize:16 }}>✕</button>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))", gap:8, fontSize:12 }}>
              {[["Address",e.address],["Reference",e.reference],["Description",e.description],["Problem/Issue",e.problemIssue],["Notes",e.caseNotes],["FB Link",e.fbLink],["Case No",e.caseNo]].map(([l,v])=>
                v?<div key={l}><span style={{ color:"#888",fontSize:10 }}>{l}: </span><strong>{v}</strong></div>:null
              )}
            </div>
          </div>
        ) : null; })()}
      </div>
    </div>
  );
}

// ── Work Plan Print HTML ──────────────────────────────────────────────────────
function workPlanPrintHTML(year, rows) {
  const hdrs = ["#","Name","Mobile","Address","Reference","Description","Problem/Issue","Verification","Status","Progress"];
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Work Plan ${year}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}body{font-family:"Jameel Noori Nastaleeq",Arial,sans-serif;margin:14px;font-size:10px}
.title{font-size:14px;font-weight:bold;text-align:center;margin-bottom:8px;color:#1565C0}
table{border-collapse:collapse;width:100%}
th,td{border:1px solid #ccc;padding:5px 6px;text-align:left}
th{font-weight:bold;font-size:10px;background:#1565C0;color:white}
td:first-child,th:first-child{text-align:center;width:30px}
@media print{body{margin:8px}@page{size:A4 landscape;margin:10mm}}
</style></head><body>
<div style="display:flex;align-items:center;gap:10px;margin-bottom:10px">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:44px;width:auto;flex-shrink:0">
  <div class="title">Ray of Hope — Work Plan ${year}</div>
</div>
<table>
<thead><tr>${hdrs.map(h=>`<th>${h}</th>`).join("")}</tr></thead>
<tbody>
${rows.map((r,i)=>`<tr style="background:${i%2===0?"white":"#f9f9f9"}">${r.map(c=>`<td>${c??""}</td>`).join("")}</tr>`).join("")}
</tbody>
</table>
<div style="margin-top:8px;font-size:9px;color:#aaa;text-align:right">Ray of Hope NGO — Printed: ${fmtDate(new Date())}${prepLine()} — ${rows.length} record(s)</div>
</body></html>`;
}

// ── Collection sheet: one printable page per month for the workers who go out ──
// and collect. Everything a worker needs to find the borrower (name, CNIC, phone,
// address), what is owed (this month + older arrears), and blank boxes to write
// what was collected, the date, and sign.
// ── Serial numbers: natural ordering + photo file names ─────────────────────────
// "26/3" comes before "26/10"; records without a serial go last.
const serialCmp = (a, b) => {
  const x = String(a || "").trim(), y = String(b || "").trim();
  if (!x && !y) return 0; if (!x) return 1; if (!y) return -1;
  return x.localeCompare(y, undefined, { numeric: true, sensitivity: "base" });
};
const bySerialThenDate = (a, b) => serialCmp(a.serialNo, b.serialNo) || (a.date || "").localeCompare(b.date || "") || (a.createdAt || "").localeCompare(b.createdAt || "");
// Loans and donations have their own running numbers (1, 2, 3 …). Case numbers like 26/1 are separate
// (26 = the year 2026) and are used only by Cases, Receivings, Expenses and the photo names.
const plainNo = (s) => { const m = String(s ?? "").trim().match(/^\d+$/); return m ? parseInt(m[0], 10) : 0; };
const highestNo = (list) => list.reduce((mx, x) => Math.max(mx, plainNo(x.serialNo)), 0);
// Gives every record that has no serial number the next number, oldest first. Returns how many were numbered.
async function numberMissing(col, list) {
  const todo = list.filter((x) => !String(x.serialNo || "").trim()).sort((a, b) => (a.date || "").localeCompare(b.date || "") || (a.createdAt || "").localeCompare(b.createdAt || ""));
  let n = highestNo(list), done = 0;
  for (let i = 0; i < todo.length; i += 400) {
    const batch = writeBatch(db);
    todo.slice(i, i + 400).forEach((x) => { n += 1; batch.update(doc(db, col, x.id), { serialNo: String(n) }); });
    await batch.commit();
    done += Math.min(400, todo.length - i);
  }
  return done;
}
// Photos are named after the serial / case number:  26-3_photo.jpg · 26-3_cnic-front.jpg · 26-3_cnic-back.jpg
const PHOTO_KINDS = { photo: "photo", cnicFront: "cnic-front", cnicBack: "cnic-back" };
const photoFileName = (serial, field) => `${String(serial || "no-serial").trim().replace(/[\\/:*?"<>|\s]+/g, "-").replace(/^-+|-+$/g, "") || "no-serial"}_${PHOTO_KINDS[field] || field}.jpg`;
function downloadDataUrl(dataUrl, name) {
  const a = document.createElement("a");
  a.href = dataUrl; a.download = name; a.style.display = "none"; document.body.appendChild(a); a.click();
  setTimeout(() => a.remove(), 2000);
}
// Minimal ZIP writer (no compression — JPEG photos are already compressed), so no extra library is needed.
function makeZip(files) {
  const enc = new TextEncoder();
  const table = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc = (b) => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = table[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const parts = [], central = []; let offset = 0;
  files.forEach((f) => {
    const name = enc.encode(f.name), data = f.data, sum = crc(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true); lh.setUint32(14, sum, true); lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    parts.push(new Uint8Array(lh.buffer), name, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
    ch.setUint16(12, 0, true); ch.setUint16(14, 0x21, true); ch.setUint32(16, sum, true); ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true); ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), name);
    offset += 30 + name.length + data.length;
  });
  const cdSize = central.reduce((n, p) => n + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: "application/zip" });
}
const dataUrlBytes = (u) => { const b = atob(String(u).split(",")[1] || ""); const a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; };
// Every photo of every case, named by serial number (a second case with the same serial gets _2, _3 …).
const photoIndexCSV = (files) => "File name,Belongs to\n" + files.map((f) => `"${f.name.replace(/"/g, '""')}","${String(f.caseNo || "").replace(/"/g, '""')}"`).join("\n") + "\n";
// every photo in the app: cases (named by case number) and students (named by registration number)
function backupPhotoFiles(data) {
  const out = casePhotoFiles(data.cases || []); const used = {}; out.forEach((f) => { used[f.name] = 1; });
  EDU_DEPTS.forEach((d) => (data[d.cols.students] || []).forEach((st) => {
    if (!/^data:image\//.test(st.photo || "")) return;
    let name = `${String(st.regNo || st.id).replace(/[\\/:*?"<>|\s]+/g, "-")}_photo.jpg`;
    for (let k = 2; used[name]; k++) name = name.replace(/(_\d+)?\.jpg$/, `_${k}.jpg`);
    used[name] = 1; out.push({ name, dataUrl: st.photo, caseNo: `${d.name} student ${st.regNo || ""} ${st.name || ""}`.trim() });
  }));
  return out;
}
function casePhotoFiles(cases) {
  const used = {}, out = [];
  [...cases].sort((a, b) => serialCmp(a.caseNo, b.caseNo)).forEach((c) => {
    Object.keys(PHOTO_KINDS).forEach((field) => {
      if (!/^data:image\//.test(c[field] || "")) return;
      let name = photoFileName(c.caseNo, field);
      used[name] = (used[name] || 0) + 1;
      if (used[name] > 1) name = name.replace(/\.jpg$/, `_${used[name]}.jpg`);
      out.push({ name, dataUrl: c[field], caseNo: c.caseNo });
    });
  });
  return out;
}

// ── Agreement forms (cash loan · goods/items given with their worth) ─────────────
function amountInWords(n) {
  n = Math.floor(toNum(n));
  if (n <= 0) return "Zero";
  const ones = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
  const two = (x) => (x < 20 ? ones[x] : tens[Math.floor(x / 10)] + (x % 10 ? " " + ones[x % 10] : ""));
  const three = (x) => (x >= 100 ? ones[Math.floor(x / 100)] + " Hundred" + (x % 100 ? " " + two(x % 100) : "") : two(x));
  const parts = [];
  const crore = Math.floor(n / 10000000); n %= 10000000;
  const lakh = Math.floor(n / 100000); n %= 100000;
  const thou = Math.floor(n / 1000); n %= 1000;
  if (crore) parts.push(three(crore) + " Crore");
  if (lakh) parts.push(two(lakh) + " Lakh");
  if (thou) parts.push(two(thou) + " Thousand");
  if (n) parts.push(three(n));
  return parts.join(" ");
}
const AGR_TERMS = {
  loan: [
    "The Organization has given the amount stated above to the Borrower as a loan, and the Borrower confirms that he/she has received it in full on the date of this agreement.",
    "The Borrower will repay the loan in the instalments shown in the repayment schedule, on or before each due date.",
    "Every payment will be handed only to an authorised representative of the Organization and will be written in the Loan Register against the date it is received.",
    "The loan will be used only for the purpose stated in this agreement.",
    "If two or more instalments are missed, the Organization may ask for the whole remaining amount at once.",
    "The Guarantor is equally responsible for repayment if the Borrower is unable to pay.",
    "The Borrower will tell the Organization about any change of address or phone number.",
    "Both parties have read and understood this agreement and sign it of their own free will in front of the witnesses.",
  ],
  goods_return: [
    "The Organization has given the goods / items described above to the Receiver, who confirms that they were received in good condition.",
    "The estimated worth of the goods is the amount stated above. The goods remain the property of the Organization.",
    "The Receiver will use the goods only for the purpose stated in this agreement and will not sell, pledge or give them to anyone else.",
    "The Receiver will return the goods in good condition when the Organization asks for them (or by the return date written above). If they are lost or damaged, the Receiver will pay their worth.",
    "Both parties have read and understood this agreement and sign it of their own free will in front of the witnesses.",
  ],
  goods_instalments: [
    "The Organization has given the goods / items described above to the Receiver, who confirms that they were received in good condition.",
    "The estimated worth of the goods is the amount stated above. This amount is treated as a loan, to be repaid by the Receiver in the instalments shown in the repayment schedule.",
    "Payments will be handed only to an authorised representative of the Organization and will be written in the Loan Register against the date they are received.",
    "The goods will be used only for the stated purpose and will not be sold, pledged or given to anyone else until the full amount is repaid.",
    "If two or more instalments are missed, the Organization may ask for the whole remaining amount (or the goods back).",
    "The Guarantor is equally responsible for repayment if the Receiver is unable to pay.",
    "Both parties have read and understood this agreement and sign it of their own free will in front of the witnesses.",
  ],
  goods_none: [
    "The Organization has given the goods / items / assistance described above to the Receiver free of charge, and the Receiver confirms that it was received.",
    "The estimated worth is written above for the Organization's record only. No repayment is required.",
    "The Receiver will use it only for the purpose stated in this agreement and will not sell or transfer it to anyone else.",
    "If it is found to be misused or the information given was false, the Organization may ask for it (or its worth) to be returned.",
    "Both parties have read and understood this agreement and sign it of their own free will in front of the witnesses.",
  ],
};
const agrTermsFor = (kind, repay) => (kind === "loan" ? AGR_TERMS.loan : repay === "instalments" ? AGR_TERMS.goods_instalments : repay === "none" ? AGR_TERMS.goods_none : AGR_TERMS.goods_return).join("\n");

function agreementHTML(a) {
  const E = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const money = (n) => "Rs. " + toNum(n).toLocaleString("en-PK", { maximumFractionDigits: 2 });
  const isLoan = a.kind === "loan";
  const amount = toNum(a.amount);
  const months = Math.max(0, Math.floor(Number(a.months) || 0));
  const instal = (isLoan || a.repay === "instalments") && months > 0 && amount > 0;
  // schedule: equal instalments, the rounding paisa on the last one (same rule as the Loans screen)
  const sched = [];
  if (instal) {
    const base = Math.floor((amount / months) * 100) / 100;
    for (let i = 0; i < months && i < 120; i++) {
      const m = String(a.date || "").match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      const total = (m ? +m[1] : new Date().getFullYear()) * 12 + (m ? +m[2] - 1 : new Date().getMonth()) + i + 1;
      const y = Math.floor(total / 12), mo = total % 12, last = new Date(y, mo + 1, 0).getDate();
      const due = `${y}-${String(mo + 1).padStart(2, "0")}-${String(Math.min(m ? +m[3] : 1, last)).padStart(2, "0")}`;
      sched.push({ due, amt: i === months - 1 ? Math.round((amount - base * (months - 1)) * 100) / 100 : base });
    }
  }
  const title = isLoan ? "LOAN AGREEMENT" : "AGREEMENT FOR GOODS / ITEMS GIVEN";
  const who = isLoan ? "Borrower" : "Receiver";
  const row = (l, v) => `<tr><td class="l">${l}</td><td>${v === "" || v == null ? "&nbsp;" : v}</td></tr>`;
  const terms = String(a.terms || "").split("\n").map((t) => t.trim()).filter(Boolean);
  const sig = (label, name, extra) => `<div class="sig"><div class="box">${extra || ""}</div><div class="line"></div><div class="cap"><b>${label}</b>${name ? `<br/>${E(name)}` : ""}</div></div>`;
  const hasGuarantor = a.needGuarantor === undefined ? !!(a.guarantorName || a.guarantorCnic || a.guarantorPhone) : !!a.needGuarantor;
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${E(title)} — ${E(a.name)}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}
*{box-sizing:border-box}
body{font-family:Inter,'Segoe UI',Arial,"Jameel Noori Nastaleeq",sans-serif;margin:22px 30px;color:#111;font-size:12.5px;line-height:1.5}
.header{display:flex;align-items:center;gap:12px;border-bottom:2px solid #1565C0;padding-bottom:10px;margin-bottom:12px}
.logo{width:48px;height:48px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:19px;color:#D32F2F;font-weight:bold;flex-shrink:0}
.org{font-size:18px;font-weight:bold;color:#1565C0}.sub{font-size:11px;color:#666}
h1{text-align:center;font-size:19px;letter-spacing:1px;margin:6px 0 2px;color:#1565C0}
.ref{text-align:center;font-size:11px;color:#555;margin-bottom:10px}
h2{font-size:13px;background:#e3f2fd;color:#0d47a1;padding:4px 8px;margin:12px 0 6px;border-left:4px solid #1565C0}
table.f{width:100%;border-collapse:collapse}
table.f td{border:1px solid #999;padding:5px 8px;vertical-align:top}
table.f td.l{width:28%;background:#f5f8fc;font-weight:bold}
table.s{width:100%;border-collapse:collapse;font-size:11px}
table.s th{background:#1565C0;color:#fff;padding:4px 6px;text-align:left}
table.s td{border:1px solid #bbb;padding:3px 6px}
.cols{columns:2;column-gap:14px}
ol{margin:4px 0 0 18px;padding:0}li{margin-bottom:4px;text-align:justify}
.sigs{display:flex;flex-wrap:wrap;gap:18px 26px;margin-top:22px}
.sig{width:30%;min-width:150px;page-break-inside:avoid}
.sig .box{height:62px;border:1px dashed #999;border-radius:4px;font-size:9px;color:#999;padding:2px 4px}
.sig .line{border-top:1px solid #222;margin-top:6px}.sig .cap{font-size:11px;margin-top:3px}
.note{font-size:10px;color:#777;margin-top:14px;text-align:center}
@media print{body{margin:10mm 14mm}@page{size:A4;margin:8mm}}
</style></head><body>
<div class="header"><img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0"><div><div class="org">Ray of Hope Foundation</div><div class="sub">NGO Management System</div></div></div>
<h1>${E(title)}</h1>
<div class="ref">Date: <b>${E(fmtDate(a.date) || "____ / ____ / ________")}</b>${a.serialNo ? ` &nbsp;·&nbsp; Serial / Ref: <b>${E(a.serialNo)}</b>` : ""}</div>

<h2>1. Parties</h2>
<table class="f">
${row("Given by", "Ray of Hope Foundation (the “Organization”)" + (a.orgRep ? ` — represented by <b>${E(a.orgRep)}</b>` : ""))}
${row(who + " — name", `<b>${E(a.name)}</b>${a.fatherName ? ` &nbsp; ${E(a.relation || "S/o")} <b>${E(a.fatherName)}</b>` : ""}`)}
${row("CNIC", E(a.cnic))}
${row("Phone", E(a.phone))}
${row("Address", E(a.address))}
</table>

<h2>2. ${isLoan ? "Loan details" : "Goods / items given"}</h2>
<table class="f">
${isLoan ? row("Loan amount", `<b>${money(amount)}</b> &nbsp; (Rupees ${E(amountInWords(amount))} only)`) : `${row("Description of goods / items", E(a.items).replace(/\n/g, "<br/>"))}${row("Estimated worth", `<b>${money(amount)}</b> &nbsp; (Rupees ${E(amountInWords(amount))} only)`)}`}
${row("Purpose", E(a.purpose))}
${isLoan ? "" : row("Arrangement", a.repay === "instalments" ? `To be repaid in <b>${months}</b> monthly instalments` : a.repay === "none" ? "Given as assistance — no repayment required" : `Goods are to be returned${a.returnDate ? ` by <b>${E(fmtDate(a.returnDate))}</b>` : " when the Organization asks for them"}`)}
${instal ? row("Repayment", `<b>${months}</b> monthly instalments of about <b>${money(sched[0].amt)}</b>, first due on <b>${E(fmtDate(sched[0].due))}</b>`) : ""}
</table>
${a.history && a.history.length > 1 ? `<div style="font-size:11px;margin-top:6px"><b>Loan history on this record:</b> ${a.history.map((h) => `${E(fmtDate(h.date))} — ${money(h.amount)}`).join(" · ")}</div>` : ""}

${instal ? `<h2>3. Repayment schedule</h2>
<table class="s"><thead><tr><th>#</th><th>Due date</th><th>Instalment</th><th>Received on</th><th>Received by (sign)</th></tr></thead><tbody>
${sched.map((s, i) => `<tr><td>${i + 1}</td><td>${E(fmtDate(s.due))}</td><td>${money(s.amt)}</td><td>&nbsp;</td><td>&nbsp;</td></tr>`).join("")}
<tr style="font-weight:bold;background:#f0f6ff"><td colspan="2">Total</td><td colspan="3">${money(amount)}</td></tr></tbody></table>` : ""}

<h2>${instal ? "4" : "3"}. Terms and conditions</h2>
<ol>${terms.map((t) => `<li>${E(t)}</li>`).join("")}</ol>
${a.extra ? `<div style="margin-top:6px"><b>Additional terms:</b> ${E(a.extra).replace(/\n/g, "<br/>")}</div>` : ""}

${hasGuarantor ? `<h2>${instal ? "5" : "4"}. Guarantor</h2>
<table class="f">${row("Name", E(a.guarantorName))}${row("CNIC", E(a.guarantorCnic))}${row("Phone", E(a.guarantorPhone))}${row("Address", E(a.guarantorAddress))}</table>` : ""}

<div class="sigs">
${sig(who, a.name, "Thumb impression")}
${hasGuarantor ? sig("Guarantor", a.guarantorName, "Thumb impression") : ""}
${sig("Witness 1", a.witness1, "CNIC: ____________")}
${sig("Witness 2", a.witness2, "CNIC: ____________")}
${sig("For Ray of Hope Foundation", a.orgRep, "Stamp")}
</div>
<div class="note">Keep one signed copy with the Borrower / Receiver and one in the Organization's file. Payments are recorded in the Loans screen of the Ray of Hope app.</div>
</body></html>`;
}

function collectionSheetHTML(monthLabel, rows, preparedBy) {
  const E = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const money = (n) => toNum(n).toLocaleString("en-PK", { maximumFractionDigits: 2 });
  const sorted = [...rows].sort((a, b) => (a.loan.borrowerName || "").localeCompare(b.loan.borrowerName || ""));
  const totalMonth = r2(sorted.reduce((a, r) => a + instRemaining(r.inst), 0));
  const totalArrears = r2(sorted.reduce((a, r) => a + r.arrears, 0));
  const body = sorted.map((r, i) => {
    const { loan, inst, arrears } = r;
    const owe = instRemaining(inst);
    const part = instReceived(inst);
    return `<tr>
      <td class="c">${i + 1}</td>
      <td><strong dir="auto">${E(loan.borrowerName)}</strong><div class="sm">Serial: ${E(loan.serialNo || "—")}</div></td>
      <td>${E(loan.cnic || "—")}</td>
      <td>${E(loan.phone || "—")}</td>
      <td dir="auto">${E(loan.address || "—")}</td>
      <td class="r">${money(loan.amount)}<div class="sm">Given: ${E(advancesOf(loan).map((a) => fmtDate(a.date)).join(", ")) || "—"}</div></td>
      <td>${E(fmtDate(inst.dueDate))}</td>
      <td class="r"><strong>${money(owe)}</strong>${part > 0 ? `<div class="sm">(part paid ${money(part)})</div>` : ""}</td>
      <td class="r" style="color:${arrears > 0 ? "#c62828" : "#777"}">${arrears > 0 ? money(arrears) : "—"}</td>
      <td class="r"><strong>${money(owe + arrears)}</strong></td>
      <td></td><td></td><td></td>
    </tr>`;
  }).join("");
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Collection Sheet — ${E(monthLabel)}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}
*{box-sizing:border-box}
body{font-family:"Jameel Noori Nastaleeq",Arial,sans-serif;margin:14px;color:#111;font-size:10px}
.header{display:flex;align-items:center;gap:12px;border-bottom:2px solid #1565C0;padding-bottom:8px;margin-bottom:8px}
.logo{width:40px;height:40px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:16px;color:#D32F2F;font-weight:bold;flex-shrink:0}
.org{font-size:16px;font-weight:bold;color:#1565C0}
.sub{font-size:11px;color:#555}
.strip{display:flex;gap:18px;background:#f0f7ff;border:1px solid #bbdefb;border-radius:6px;padding:6px 10px;margin-bottom:8px;font-size:11px}
table{width:100%;border-collapse:collapse;table-layout:fixed}
thead{display:table-header-group}
tr{page-break-inside:avoid}
th{background:#1565C0;color:#fff;padding:6px 4px;font-size:9.5px;text-align:left;border:1px solid #0d47a1}
td{border:1px solid #999;padding:5px 4px;vertical-align:middle;height:36px;word-wrap:break-word;overflow-wrap:anywhere}
td.c{text-align:center}td.r,th.r{text-align:right}
.sm{font-size:8.5px;color:#666;margin-top:1px}
tfoot td{background:#e3f2fd;font-weight:bold;height:auto;padding:6px 4px}
.sign{display:flex;gap:40px;margin-top:22px;font-size:11px}
.sign div{flex:1;border-top:1px solid #333;padding-top:4px;text-align:center}
.footer{margin-top:10px;font-size:9px;color:#888;display:flex;justify-content:space-between}
@media print{body{margin:6px}@page{size:A4 landscape;margin:8mm}}
</style></head><body>
<div class="header">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
  <div><div class="org">Ray of Hope — Loan Collection Sheet</div><div class="sub">${E(monthLabel)} · ${sorted.length} borrower(s) to visit</div></div>
  <div style="margin-left:auto;text-align:right;font-size:10px;color:#555">Printed: ${fmtDate(new Date())}${preparedBy ? `<br>Prepared by: ${E(preparedBy)}` : ""}</div>
</div>
<div class="strip">
  <span>This month's instalments to collect: <strong>Rs. ${money(totalMonth)}</strong></span>
  <span>Older arrears: <strong style="color:#c62828">Rs. ${money(totalArrears)}</strong></span>
  <span>Total to collect: <strong>Rs. ${money(totalMonth + totalArrears)}</strong></span>
</div>
<table>
<colgroup><col style="width:3%"><col style="width:11%"><col style="width:9%"><col style="width:8%"><col style="width:13%"><col style="width:8%"><col style="width:7%"><col style="width:7%"><col style="width:7%"><col style="width:7%"><col style="width:7%"><col style="width:5%"><col style="width:8%"></colgroup>
<thead><tr>
  <th>#</th><th>Borrower / Serial</th><th>CNIC</th><th>Phone</th><th>Address</th><th class="r">Loan (Rs.) / Given on</th><th>Due Date</th>
  <th class="r">This Month (Rs.)</th><th class="r">Older Arrears</th><th class="r">Total to Collect</th>
  <th>Amount Collected</th><th>Date</th><th>Received By / Sign</th>
</tr></thead>
<tbody>${body}</tbody>
<tfoot><tr><td colspan="7" class="r">TOTAL</td><td class="r">${money(totalMonth)}</td><td class="r">${money(totalArrears)}</td><td class="r">${money(totalMonth + totalArrears)}</td><td></td><td></td><td></td></tr></tfoot>
</table>
<div class="sign"><div>Collected by (name &amp; signature)</div><div>Checked by (office)</div><div>Date handed over</div></div>
<div class="footer"><span>Ray of Hope NGO Management System — please enter every collection in the Loans screen the same day (with who received it).</span><span>${sorted.length} record(s)</span></div>
</body></html>`;
}

// ── Per-loan Monthly Tracker Print HTML ──────────────────────────────────────
function loanMonthlyHTML(loan) {
  const MONTH_NAMES = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const installments = loan.installments || [];
  const esc = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const totalPaid = r2(installments.reduce((a,i)=>a+instReceived(i),0));
  const remaining = r2(installments.reduce((a,i)=>a+instRemaining(i),0));
  const overdueCount = loanLedger(loan).filter(r => r.ym < localISO(new Date()).slice(0,7) && r.balance > 0.004).length;

  const nowYM = localISO(new Date()).slice(0, 7);
  const ledger = loanLedger(loan);
  const rows = ledger.map((r, idx) => {
    const owe = Math.max(0, r.balance);
    const paidUp = owe <= 0.004, late = !paidUp && r.ym < nowYM;
    const status = paidUp ? "✅ Paid" : late ? "⚠ Overdue" : (r.received > 0 ? "◐ Part paid" : "⏳ Pending");
    return `<tr style="background:${paidUp ? "#f9fff9" : late ? "#fff8f0" : "white"}">
        <td>${idx+1}</td>
        <td><strong>${fmtMonth(r.ym)}</strong></td>
        <td>${fmtDate(r.dueDate) || "—"}</td>
        <td><strong>Rs. ${r.due.toLocaleString()}</strong>${r.arrears > 0 ? `<div style="font-size:9px;color:#c62828">+ Rs. ${r.arrears.toLocaleString()} older</div>` : ""}</td>
        <td style="color:${r.received>0?"#2e7d32":"#aaa"}">Rs. ${r.received.toLocaleString()}</td>
        <td style="color:${owe>0?"#c62828":"#2e7d32"};font-weight:bold">Rs. ${owe.toLocaleString()}</td>
        <td><span style="background:${paidUp?"#c8e6c9":late?"#ffe0b2":"#fff9c4"};color:${paidUp?"#2e7d32":late?"#e65100":"#f57f17"};padding:2px 8px;border-radius:10px;font-size:11px">${status}</span></td>
        <td style="font-size:10px">${r.payments.map(p => `${fmtDate(p.date)||"—"} · Rs. ${toNum(p.amount).toLocaleString()} · <b>${esc(p.receivedBy) || "—"}</b>`).join("<br/>") || "—"}</td>
      </tr>`;
  }).join("");

  const progress = loan.amount > 0 ? Math.round((totalPaid/toNum(loan.amount))*100) : 0;

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Monthly Tracker — ${loan.borrowerName}</title>
<style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}
body{font-family:"Jameel Noori Nastaleeq",Arial,sans-serif;margin:16px;font-size:12px;color:#111}
.header{display:flex;align-items:center;gap:14px;border-bottom:2px solid #1565C0;padding-bottom:12px;margin-bottom:16px}
.logo{width:48px;height:48px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:18px;color:#D32F2F;font-weight:bold;flex-shrink:0}
h1{font-size:18px;color:#1565C0;margin:0 0 3px}
.meta{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;background:#f5f5f5;border-radius:8px;padding:12px;margin-bottom:16px}
.meta-item{text-align:center}
.meta-label{font-size:10px;color:#888;margin-bottom:2px}
.meta-value{font-weight:bold;font-size:14px}
.progress-bar{background:#eee;border-radius:6px;height:10px;overflow:hidden;margin-bottom:16px}
.progress-fill{height:100%;background:#1565C0;border-radius:6px}
table{width:100%;border-collapse:collapse;font-size:11px}
th{background:#1565C0;color:white;padding:6px 8px;text-align:left;font-size:10px}
td{border-bottom:1px solid #eee;padding:6px 8px;vertical-align:middle}
tr:last-child td{border-bottom:none}
.sig{display:grid;grid-template-columns:1fr 1fr;gap:30px;margin-top:30px}
.sig-line{border-top:1px solid #333;padding-top:4px;font-size:11px;color:#555}
@media print{body{margin:8px}@page{size:A4;margin:10mm}}
</style></head><body>
<div class="header">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
  <div>
    <div style="font-size:10px;color:#888">RAY OF HOPE — LOAN MONTHLY TRACKER</div>
    <h1>${loan.borrowerName}</h1>
    <div style="font-size:11px;color:#666">${loan.cnic ? "CNIC: "+loan.cnic : ""} ${loan.phone ? "• Phone: "+loan.phone : ""}</div>
  </div>
</div>

<div class="meta">
  <div class="meta-item">
    <div class="meta-label">Loan Amount</div>
    <div class="meta-value" style="color:#1565C0">Rs. ${toNum(loan.amount).toLocaleString()}</div>
  </div>
  <div class="meta-item">
    <div class="meta-label">Total Paid</div>
    <div class="meta-value" style="color:#2e7d32">Rs. ${totalPaid.toLocaleString()}</div>
  </div>
  <div class="meta-item">
    <div class="meta-label">Remaining</div>
    <div class="meta-value" style="color:${remaining>0?"#c62828":"#2e7d32"}">Rs. ${remaining.toLocaleString()}</div>
  </div>
  <div class="meta-item">
    <div class="meta-label">Overdue</div>
    <div class="meta-value" style="color:${overdueCount>0?"#e65100":"#2e7d32"}">${overdueCount} installment${overdueCount!==1?"s":""}</div>
  </div>
</div>

<div style="display:flex;justify-content:space-between;font-size:11px;color:#888;margin-bottom:4px">
  <span>Repayment Progress</span><span style="font-weight:bold;color:#1565C0">${progress}% recovered</span>
</div>
<div class="progress-bar"><div class="progress-fill" style="width:${progress}%"></div></div>

<table>
<thead>
  <tr><th>#</th><th>Month</th><th>Due Date</th><th>Installment Due</th><th>Amount Received</th><th>Remaining</th><th>Status</th><th>Payments received (date · amount · received by)</th></tr>
</thead>
<tbody>${rows}</tbody>
<tfoot>
  <tr style="background:#f5f5f5;font-weight:bold">
    <td colspan="3" style="text-align:right;padding:8px">Total</td>
    <td>Rs. ${toNum(loan.amount).toLocaleString()}</td>
    <td style="color:#2e7d32">Rs. ${totalPaid.toLocaleString()}</td>
    <td style="color:${remaining>0?"#c62828":"#2e7d32"}">Rs. ${remaining.toLocaleString()}</td>
    <td colspan="2"></td>
  </tr>
</tfoot>
</table>

${advancesOf(loan).length > 1 ? `<div style="margin-top:12px;font-size:11px;color:#555"><strong>Loan history:</strong> ${advancesOf(loan).map((a,k)=>`#${k+1} Rs. ${toNum(a.amount).toLocaleString()} on ${fmtDate(a.date)}`).join(" &nbsp;•&nbsp; ")}</div>` : ""}
${loan.purpose ? `<div style="margin-top:12px;font-size:11px;color:#555"><strong>Purpose:</strong> ${loan.purpose}</div>` : ""}
${loan.serialNo ? `<div style="font-size:11px;color:#555;margin-top:4px"><strong>Serial No:</strong> ${loan.serialNo}</div>` : ""}
${loan.address ? `<div style="font-size:11px;color:#555;margin-top:4px"><strong>Address:</strong> ${loan.address}</div>` : ""}

<div class="sig">
  <div><div style="height:24px"></div><div class="sig-line">Borrower Signature<br/>${loan.borrowerName}</div></div>
  <div><div style="height:24px"></div><div class="sig-line" style="text-align:right">Authorized Signatory<br/>Ray of Hope Foundation</div></div>
</div>

<div style="margin-top:12px;font-size:9px;color:#aaa;text-align:center">Ray of Hope NGO Management — Printed: ${fmtDate(new Date())}${prepLine()}</div>
</body></html>`;
}

// ── Summary Page ──────────────────────────────────────────────────────────────
const MONTH_NAMES_FULL = ["January","February","March","April","May","June","July","August","September","October","November","December"];
const MONTH_NAMES_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

function SummaryPage({ receivings, expenses, cases, loans, serials, donations, crud, workPlanEntries, users, dailyTasks, dayCounts = [], eduData = {}, events, requests }) {
  const [mode, setMode] = useState("monthly");
  const showPreview = usePrint();
  const confirm = useConfirm();
  const now = new Date();
  const [year,  setYear]  = useState(now.getFullYear().toString());
  const [month, setMonth] = useState(String(now.getMonth()+1).padStart(2,"0"));
  const [half,  setHalf]  = useState(now.getMonth() < 6 ? "1" : "2"); // "1" = Jan–Jun, "2" = Jul–Dec
  const [detail, setDetail] = useState(false); // brief vs detailed view

  // ── One-time backfill: fills in ONLY the Category field, and ONLY on
  // records where it's currently blank. Any record that already has a
  // category — even "General" — is never touched, and every other field on
  // every record is left exactly as it was. Safe to run repeatedly; once a
  // record has any category, it's permanently skipped by this tool. ──
  const [backfillMsg, setBackfillMsg] = useState("");
  const backfillCategories = async () => {
    const isBlank = (v) => !v || !String(v).trim();
    const targets = [
      { label: "Serial Numbers", list: serials,    crud: crud?.serials },
      { label: "Cases",          list: cases,      crud: crud?.cases },
      { label: "Receivings",     list: receivings, crud: crud?.receivings },
      { label: "Expenses",       list: expenses,   crud: crud?.expenses },
      { label: "Donations",      list: donations,  crud: crud?.donations },
    ];
    const counts = {};
    for (const t of targets) {
      counts[t.label] = 0;
      if (!t.list || !t.crud) continue;
      for (const rec of t.list) {
        if (isBlank(rec.category)) {
          await t.crud.save({ ...rec, category: "Other" }); // only `category` changes — every other field is spread through unchanged
          counts[t.label]++;
        }
      }
    }
    const total = Object.values(counts).reduce((a,b)=>a+b,0);
    setBackfillMsg(total
      ? `✅ Filled in a blank Category on ${total} record(s): ` + Object.entries(counts).filter(([,n])=>n>0).map(([k,n])=>`${n} ${k}`).join(", ") + ". Nothing else was changed."
      : "✅ Checked everything — no blank categories found, nothing needed changing.");
    setTimeout(()=>setBackfillMsg(""), 8000);
  };
  const confirmBackfill = () => confirm(
    "This will set Category to \"Other\" ONLY on records that currently have NO category at all. Any record that already has a category — including \"General\" — will be left completely untouched, and no other field on any record will be changed. Continue?",
    backfillCategories
  );

  const years = Array.from(new Set([...receivings,...expenses].map(r=>r.date?.split("-")[0]).filter(Boolean))).sort().reverse();
  if (!years.includes(year) && years.length) years.unshift(year);

  // ── Filter by period ──
  const periodMatch = (d) => {
    if (!d || !d.startsWith(year)) return false;
    if (mode==="monthly") return d.startsWith(`${year}-${month}`);
    if (mode==="half") {
      const m = Number(d.slice(5,7));
      return half==="1" ? (m>=1 && m<=6) : (m>=7 && m<=12);
    }
    return true; // yearly — already confirmed the year matches above
  };
  const recAll  = receivings.filter(r => periodMatch(r.date));
  const expAll  = expenses.filter(e => periodMatch(e.date));

  // ── Receivings breakdown by method — merges "By Hand / Cash" vs
  // "By Hand/Cash" vs "BY Hand/Cash" and similar formatting variants into
  // one total instead of splitting across multiple lines ──
  const byMethod = groupByCanonicalSum(recAll, r => r.method || "By Hand / Cash", r => r.amount, PAYMENT_METHODS);
  const totalRec    = recAll.reduce((a,b)=>a+toNum(b.amount),0);
  const easyJazz    = (byMethod["Easypaisa"]||0) + (byMethod["JazzCash"]||0);

  // ── Expenses grouped by serial number ──
  // Each serial = one "case" row like in your photo. Grouped by CANONICAL
  // code so formatting variants (26/03 vs 26/3, sp01 vs SP 1) merge into one
  // row instead of silently splitting one case's total across two rows.
  const bySerial = {};
  expAll.forEach(e => {
    const rawCode = e.serialNo || "General";
    const key = rawCode === "General" ? "General" : canonicalKey(rawCode);
    if (!bySerial[key]) bySerial[key] = { rawCodes: [], entries:[], total:0 };
    bySerial[key].rawCodes.push(rawCode);
    bySerial[key].entries.push(e);
    bySerial[key].total += toNum(e.amount);
  });
  const serialRows = Object.entries(bySerial).map(([key, s]) => {
    if (key === "General") return { code: "General", title: "General Expenses", entries: s.entries, total: s.total };
    // Prefer the actual registered Serial Number's code/title as the
    // "official" display spelling, regardless of how any individual expense
    // happened to type it. Falls back to the most common raw variant if no
    // Serial record exists yet.
    const matchingSerial = serials.find(x => canonicalKey(x.code) === key);
    const displayCode = matchingSerial?.code || prettiestVariant(s.rawCodes);
    return { code: displayCode, title: matchingSerial?.title || displayCode, entries: s.entries, total: s.total };
  }).sort((a,b) => a.code.localeCompare(b.code));
  const totalExp = expAll.reduce((a,b)=>a+toNum(b.amount),0);

  // ── Previous Balance — carries forward from before this period, exactly
  // like the "Previous Balance" row on the paper ledger. Computed as the net
  // of every receiving minus every expense dated before this period starts,
  // which gives the same result as chaining each month's Remaining Balance
  // forward by hand, without the risk of a transcription error breaking the
  // chain. ──
  const periodStartDate = mode==="monthly" ? `${year}-${month}-01`
    : mode==="half" ? `${year}-${half==="1"?"01":"07"}-01`
    : `${year}-01-01`;
  const previousBalance = receivings.filter(r => r.date && r.date < periodStartDate).reduce((a,b)=>a+toNum(b.amount),0)
                         - expenses.filter(e => e.date && e.date < periodStartDate).reduce((a,b)=>a+toNum(b.amount),0);
  const netBalance = previousBalance + totalRec;
  const remaining = netBalance - totalExp;

  const periodLabel = mode==="monthly" ? `${MONTH_NAMES_FULL[Number(month)-1]} ${year}`
    : mode==="half" ? `${half==="1" ? "Jan – Jun" : "Jul – Dec"} ${year}`
    : `Year ${year}`;

  // ── Print Brief Summary (like your Image 1) ──
  const printBrief = () => {
    const rows = serialRows.map(s=>[s.code, s.title, s.total]);
    showPreview(briefSummaryHTML(periodLabel, previousBalance, totalRec, easyJazz, netBalance, totalExp, remaining, byMethod, serialRows));
  };

  // ── Print Detailed Summary (like your Image 2) ──
  const printDetailed = () => {
    showPreview(detailedSummaryHTML(periodLabel, previousBalance, totalRec, easyJazz, netBalance, totalExp, remaining, byMethod, serialRows));
  };

  return (
    <div>
      <PageHeader title="Monthly / Yearly Summary" sub="Exactly like your printed records" />

      {/* Controls */}
      <div style={{ background:"white", borderRadius:12, padding:16, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", marginBottom:18, display:"flex", gap:10, flexWrap:"wrap", alignItems:"center" }}>
        <div style={{ display:"flex", gap:4 }}>
          {["monthly","half","yearly"].map(m=>(
            <button key={m} onClick={()=>setMode(m)} style={{ padding:"8px 16px", borderRadius:8, border:"none", cursor:"pointer", background:mode===m?"#1565C0":"#e3f2fd", color:mode===m?"white":"#1565C0", fontFamily: FONT, fontWeight:"bold", textTransform:"capitalize" }}>{m==="half"?"6 Months":m}</button>
          ))}
        </div>
        <select style={{ ...inp, margin:0, width:90 }} value={year} onChange={e=>setYear(e.target.value)}>
          {(years.length?years:[now.getFullYear().toString()]).map(y=><option key={y}>{y}</option>)}
        </select>
        {mode==="monthly" && (
          <select style={{ ...inp, margin:0, width:110 }} value={month} onChange={e=>setMonth(e.target.value)}>
            {["01","02","03","04","05","06","07","08","09","10","11","12"].map((m,i)=><option key={m} value={m}>{MONTH_NAMES_SHORT[i]}</option>)}
          </select>
        )}
        {mode==="half" && (
          <select style={{ ...inp, margin:0, width:140 }} value={half} onChange={e=>setHalf(e.target.value)}>
            <option value="1">Jan – Jun</option>
            <option value="2">Jul – Dec</option>
          </select>
        )}
        <div style={{ marginLeft:"auto", display:"flex", gap:8 }}>
          <button onClick={printBrief}    style={{ ...btnSec, margin:0 }}>🖨 Brief Summary</button>
          <button onClick={printDetailed} style={{ ...btnPrimary, margin:0 }}>🖨 Detailed Summary</button>
          <button onClick={()=>downloadCSV([["Case No","Date","Case Title","Amount"],...serialRows.map(s=>{const dates=(s.entries||[]).map(e=>e.date).filter(Boolean).sort();return [s.code,dates.length?fmtDate(dates[dates.length-1]):"",s.title,s.total];}),["","","TOTAL",totalExp]],"summary.csv")} style={{ ...btnSec, margin:0 }}>📊 CSV</button>
        </div>
      </div>

      {/* Data maintenance — separated from everyday actions on purpose */}
      <div style={{ background:"#fafafa", border:"1px dashed #ccc", borderRadius:12, padding:14, marginBottom:18, display:"flex", gap:10, flexWrap:"wrap", alignItems:"center" }}>
        <span style={{ fontSize:11, color:"#777" }}>🛠 Data maintenance:</span>
        <button onClick={confirmBackfill} style={{ ...btnSec, margin:0, background:"#fff8e1", color:"#8a6116", border:"1px solid #f0d98c" }}>Fill in missing Categories only</button>
        {backfillMsg && <span style={{ fontSize:11, color:"#2e7d32" }}>{backfillMsg}</span>}
        <span style={{ color:"#ddd" }}>|</span>
        <button onClick={async ()=>{
          // One click: full backup of every module (same file as the Backup page). Passwords are never included.
          try {
            const { data, notes } = await readAllCollections({ serials, receivings, expenses, cases, loans, donations, workplan: workPlanEntries, dailytasks: dailyTasks, events, requests, daycounts: dayCounts, ...eduData, users });
            const r = await saveBackupJSON(data, "");
            confirm(`✅ Backup saved — ${r.total} records (${r.fileName}).` + (notes.length ? "\n\n⚠ " + notes.join("; ") + "." : ""), null);
          } catch (e) { confirm("❌ Backup failed: " + (e?.message || e), null); }
        }} style={{ ...btnSec, margin:0, background:"#e3f2fd", color:"#1565C0", border:"1px solid #90caf9" }}>💾 Full Data Backup (all modules)</button>
      </div>

      {/* Top financial bar — exactly like Image 2 header */}
      <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", marginBottom:18 }}>
        <div style={{ fontWeight:"bold", fontSize:16, color:"#1565C0", borderBottom:"2px solid #1565C0", paddingBottom:8, marginBottom:14 }}>
          Monthly Expenditure — {periodLabel}
        </div>
        <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
          <tbody>
            {[
              ["Previous Balance",      fmt(previousBalance), previousBalance>=0?"#555":"#c62828", false],
              ["Cash / By Hand",        fmt(byMethod["By Hand / Cash"]||0), "#2e7d32", false],
              ["EasyPaisa",             fmt(byMethod["Easypaisa"]||0), "#00695c", false],
              ["JazzCash",              fmt(byMethod["JazzCash"]||0), "#00695c", false],
              ["Sadapay",               fmt(byMethod["Sadapay"]||0), "#00695c", false],
              ["Net Balance",           fmt(netBalance), "#1565C0", true],
              ["Total Amount Used",     fmt(totalExp), "#c62828", true],
              ["Remaining Balance",     fmt(remaining), remaining>=0?"#2e7d32":"#c62828", true],
            ].map(([l,v,c,bold])=>(
              <tr key={l} style={{ borderBottom:"1px solid #eee" }}>
                <td style={{ padding:"7px 12px", color:"#555", fontSize:13 }}>{l}</td>
                <td style={{ padding:"7px 12px", textAlign:"right", fontWeight:bold?"bold":"normal", color:c, fontSize:bold?15:13 }}>{v}</td>
              </tr>
            ))}
          </tbody>
        </table>
        {/* Method breakdown pills */}
        {Object.keys(byMethod).length>0 && (
          <div style={{ marginTop:12, display:"flex", gap:8, flexWrap:"wrap" }}>
            {Object.entries(byMethod).map(([m,a])=>(
              <div key={m} style={{ background:"#f5f5f5", borderRadius:20, padding:"4px 12px", fontSize:11 }}>
                <span style={{ color:"#555" }}>{m}:</span> <span style={{ fontWeight:"bold", color:"#2e7d32" }}>{fmt(a)}</span>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Brief Summary Table — like Image 1 */}
      <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)", marginBottom:18 }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:12 }}>
          <h3 style={{ margin:0, fontSize:15, color:"#333" }}>📋 Brief Summary</h3>
          <span style={{ fontSize:12, color:"#888" }}>(Like your first picture)</span>
        </div>
        <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
          <thead>
            <tr style={{ background:"#f5f5f5", borderBottom:"2px solid #ddd" }}>
              <th style={{ ...th, width:80 }}>Case No</th>
              <th style={{ ...th, width:95 }}>Date</th>
              <th style={th}>Case Title</th>
              <th style={{ ...th, textAlign:"right", width:120 }}>Amount</th>
            </tr>
          </thead>
          <tbody>
            {serialRows.map(s=>{
              const dates = (s.entries||[]).map(e=>e.date).filter(Boolean).sort();
              const lastDate = dates.length ? fmtDate(dates[dates.length-1]) : "—";
              return (
                <tr key={s.code} style={{ borderBottom:"1px solid #eee" }}>
                  <td style={{ ...td, fontWeight:"bold", color:"#1565C0" }}>{s.code}</td>
                  <td style={{ ...td, color:"#777", fontSize:12 }}>{lastDate}</td>
                  <td style={td}>
                    <div style={{ fontWeight:"bold" }}>{s.title}</div>
                  </td>
                  <td style={{ ...td, textAlign:"right", fontWeight:"bold", color:"#c62828" }}>{s.total.toLocaleString()}</td>
                </tr>
              );
            })}
            {!serialRows.length && <tr><td colSpan={4} style={{ padding: 0 }}><Empty text="No expense records for this period" /></td></tr>}
          </tbody>
          {serialRows.length>0 && (
            <tfoot>
              <tr style={{ background:"#fff3e0", borderTop:"2px solid #ddd" }}>
                <td colSpan={3} style={{ ...td, fontWeight:"bold", textAlign:"right" }}>Total Amount Used</td>
                <td style={{ ...td, textAlign:"right", fontWeight:"bold", fontSize:15, color:"#c62828" }}>{totalExp.toLocaleString()}</td>
              </tr>
            </tfoot>
          )}
        </table>
      </div>

      {/* Detailed Table — like Image 2 */}
      <div style={{ background:"white", borderRadius:12, padding:20, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:12 }}>
          <h3 style={{ margin:0, fontSize:15, color:"#333" }}>📄 Detailed Summary</h3>
          <span style={{ fontSize:12, color:"#888" }}>(Like your second picture)</span>
        </div>
        <table style={{ width:"100%", borderCollapse:"collapse", fontSize:12 }}>
          <thead>
            <tr style={{ background:"#f5f5f5", borderBottom:"2px solid #ddd" }}>
              <th style={{ ...th, width:70 }}>Case No</th>
              <th style={{ ...th, width:90 }}>Date</th>
              <th style={th}>Description</th>
              <th style={{ ...th, textAlign:"right", width:100 }}>Amount</th>
              <th style={{ ...th, textAlign:"right", width:110 }}>Case Total</th>
            </tr>
          </thead>
          <tbody>
            {serialRows.map(s=>(
              s.entries.map((e,i)=>(
                <tr key={e.id} style={{ borderBottom:"1px solid #f0f0f0", background:i%2===0?"white":"#fafafa" }}>
                  {i===0 && <td rowSpan={s.entries.length} style={{ ...td, fontWeight:"bold", color:"#1565C0", verticalAlign:"top", borderRight:"1px solid #eee", paddingTop:10 }}>{s.code}</td>}
                  <td style={{ ...td, fontSize:11, color:"#666" }}>{fmtDate(e.date)}</td>
                  <td style={td}>{e.description}</td>
                  <td style={{ ...td, textAlign:"right" }}>{toNum(e.amount).toLocaleString()}</td>
                  {i===0 && <td rowSpan={s.entries.length} style={{ ...td, textAlign:"right", fontWeight:"bold", color:"#c62828", verticalAlign:"top", borderLeft:"1px solid #eee", paddingTop:10, fontSize:13 }}>{s.total.toLocaleString()}</td>}
                </tr>
              ))
            ))}
            {!serialRows.length && <tr><td colSpan={5} style={{ padding: 0 }}><Empty text="No records" hint="Add one with the form, or clear the search and filters." /></td></tr>}
          </tbody>
          {serialRows.length>0 && (
            <tfoot>
              <tr style={{ background:"#fff3e0", borderTop:"2px solid #ddd" }}>
                <td colSpan={4} style={{ ...td, fontWeight:"bold", textAlign:"right" }}>Total Amount Used</td>
                <td style={{ ...td, textAlign:"right", fontWeight:"bold", fontSize:14, color:"#c62828" }}>{totalExp.toLocaleString()}</td>
              </tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
}

// ── Brief Summary Print HTML (Image 1 style) ──────────────────────────────────
function briefSummaryHTML(period, previousBalance, totalRec, easyJazz, netBalance, totalExp, remaining, byMethod, serialRows) {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Summary ${period}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}body{font-family:Inter,'Segoe UI',Arial,"Jameel Noori Nastaleeq",sans-serif;margin:20px;color:#222;font-size:12px}
h2{text-align:center;border:2px solid #000;padding:8px;margin-bottom:0;font-size:15px}
table{width:100%;border-collapse:collapse}
th,td{border:1px solid #ccc;padding:6px 10px}
th{background:#f5f5f5;font-weight:bold}
.right{text-align:right}.bold{font-weight:bold}.total-row{background:#f0f0f0;font-weight:bold}
.header{display:flex;align-items:center;justify-content:center;gap:12px;margin-bottom:10px}
.org{font-size:16px;font-weight:bold;color:#1565C0}
@media print{body{margin:10px}}
</style></head><body>
<div class="header"><img src="${LOGO_URI}" alt="Ray of Hope" style="height:60px;width:auto;flex-shrink:0"><div class="org">Ray of Hope</div></div>
<h2>Monthly Expenditure ${period}</h2>
<table style="margin-bottom:12px;border:none">
  <tr><td style="border:none">Previous Balance</td><td class="right bold" style="border:none">${previousBalance.toLocaleString()}</td></tr>
  <tr><td style="border:none">Cash / By Hand</td><td class="right bold" style="border:none">${(byMethod["By Hand / Cash"]||0).toLocaleString()}</td></tr>
  <tr><td style="border:none">EasyPaisa</td><td class="right bold" style="border:none">${(byMethod["Easypaisa"]||0).toLocaleString()}</td></tr>
  <tr><td style="border:none">JazzCash</td><td class="right bold" style="border:none">${(byMethod["JazzCash"]||0).toLocaleString()}</td></tr>
  <tr><td style="border:none">Sadapay</td><td class="right bold" style="border:none">${(byMethod["Sadapay"]||0).toLocaleString()}</td></tr>
  <tr><td style="border:none;font-weight:bold">NET BALANCE</td><td class="right bold" style="border:none">${netBalance.toLocaleString()}</td></tr>
  <tr><td style="border:none;font-weight:bold">Total Amount Used</td><td class="right bold" style="border:none">${totalExp.toLocaleString()}</td></tr>
  <tr><td style="border:none;font-weight:bold">Remaining Balance</td><td class="right bold" style="border:none">${remaining.toLocaleString()}</td></tr>
</table>
<table>
  <thead><tr><th style="width:80px">Case No</th><th style="width:90px">Date</th><th>Case Title</th><th style="width:110px" class="right">Amount</th></tr></thead>
  <tbody>
    ${serialRows.map(s=>{
      const dates = (s.entries||[]).map(e=>e.date).filter(Boolean).sort();
      const lastDate = dates.length ? fmtDate(dates[dates.length-1]) : "—";
      return `<tr><td class="bold" style="color:#1565C0">${s.code}</td><td>${lastDate}</td><td>${s.title}</td><td class="right bold">${s.total.toLocaleString()}</td></tr>`;
    }).join("")}
  </tbody>
  <tfoot><tr class="total-row"><td colspan="3" class="right">Total amount used</td><td class="right">${totalExp.toLocaleString()}</td></tr></tfoot>
</table>
<div style="margin-top:20px;font-size:10px;color:#aaa;text-align:center">Ray of Hope NGO — Printed: ${fmtDate(new Date())}${prepLine()}</div>
</body></html>`;
}

// ── Detailed Summary Print HTML (Image 2 style) ───────────────────────────────
function detailedSummaryHTML(period, previousBalance, totalRec, easyJazz, netBalance, totalExp, remaining, byMethod, serialRows) {
  const entryRows = serialRows.map(s => {
    const rows = s.entries.map((e,i) => `
      <tr>
        ${i===0 ? `<td rowspan="${s.entries.length}" style="font-weight:bold;color:#1565C0;vertical-align:top;border:1px solid #ccc;padding:5px 8px">${s.code}</td>` : ""}
        <td style="border:1px solid #eee;padding:5px 8px;font-size:11px;color:#555">${fmtDate(e.date)}</td>
        <td style="border:1px solid #eee;padding:5px 8px">${e.description||""}</td>
        <td style="border:1px solid #eee;padding:5px 8px;text-align:right">${toNum(e.amount).toLocaleString()}</td>
        ${i===0 ? `<td rowspan="${s.entries.length}" style="font-weight:bold;color:#c00;vertical-align:top;border:1px solid #ccc;padding:5px 8px;text-align:right">${s.total.toLocaleString()}</td>` : ""}
      </tr>`).join("");
    return rows;
  }).join("");

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Detailed Summary ${period}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}body{font-family:Inter,'Segoe UI',Arial,"Jameel Noori Nastaleeq",sans-serif;margin:20px;color:#222;font-size:12px}
h2{text-align:center;border:2px solid #000;padding:8px;margin-bottom:12px;font-size:14px}
table{width:100%;border-collapse:collapse}th{background:#f5f5f5;border:1px solid #ccc;padding:6px 8px;font-size:11px}
.header{text-align:center;font-size:15px;font-weight:bold;color:#1565C0;margin-bottom:8px}
.summary-table td{padding:5px 10px;border-bottom:1px solid #eee}.right{text-align:right}.bold{font-weight:bold}
@media print{body{margin:10px}}
</style></head><body>
<div class="header" style="display:flex;align-items:center;justify-content:center;gap:10px"><img src="${LOGO_URI}" alt="Ray of Hope" style="height:48px;width:auto;flex-shrink:0"><span>Ray of Hope</span></div>
<h2>Monthly Expenditure ${period}</h2>
<table class="summary-table" style="margin-bottom:14px">
  <tr><td>Previous Balance</td><td class="right bold">${previousBalance.toLocaleString()}</td></tr>
  <tr><td>Cash / By Hand</td><td class="right bold">${(byMethod["By Hand / Cash"]||0).toLocaleString()}</td></tr>
  <tr><td>EasyPaisa</td><td class="right bold">${(byMethod["Easypaisa"]||0).toLocaleString()}</td></tr>
  <tr><td>JazzCash</td><td class="right bold">${(byMethod["JazzCash"]||0).toLocaleString()}</td></tr>
  <tr><td>Sadapay</td><td class="right bold">${(byMethod["Sadapay"]||0).toLocaleString()}</td></tr>
  <tr><td class="bold">NET BALANCE</td><td class="right bold">${netBalance.toLocaleString()}</td></tr>
  <tr><td class="bold">Total Amount Used</td><td class="right bold">${totalExp.toLocaleString()}</td></tr>
  <tr><td class="bold">Remaining Balance</td><td class="right bold">${remaining.toLocaleString()}</td></tr>
</table>
<table>
  <thead><tr><th style="width:70px">Case No</th><th style="width:90px">Date</th><th>Description</th><th style="width:90px;text-align:right">Amount</th><th style="width:100px;text-align:right">Case Total</th></tr></thead>
  <tbody>${entryRows}</tbody>
  <tfoot><tr style="background:#f0f0f0;font-weight:bold"><td colspan="4" style="text-align:right;padding:6px 8px;border:1px solid #ccc">Total Amount Used</td><td style="text-align:right;padding:6px 8px;border:1px solid #ccc">${totalExp.toLocaleString()}</td></tr></tfoot>
</table>
<div style="margin-top:16px;font-size:9px;color:#aaa;text-align:center">Ray of Hope NGO Management — ${fmtDate(new Date())}</div>
</body></html>`;
}

// ── Users Page ────────────────────────────────────────────────────────────────
// ── Backup & Restore ─────────────────────────────────────────────
// Reads EVERY collection straight from Firestore (not just what is on screen),
// saves one JSON file, and can restore from it. User passwords are never exported.
const BACKUP_COLLECTIONS = [
  ["serials", "Serial Numbers"], ["receivings", "Receivings"], ["expenses", "Expenses"],
  ["cases", "Cases"], ["loans", "Loans"], ["donations", "Donations"],
  ["workplan", "Work Plan"], ["dailytasks", "Daily Tasks"], ["campaigns", "Donation Campaigns"], ["pledges", "Campaign Donors"], ["monthlydonors", "Monthly Donors"], ["events", "Calendar Events"], ["requests", "Department Requests"], ["daycounts", "Day Cash Counts"], ...EDU_BACKUP, ["users", "Users"], ["audit_log", "Audit log"],
];
const LAST_BACKUP_KEY = "roh_last_backup";
const getLastBackup = () => { try { return localStorage.getItem(LAST_BACKUP_KEY) || ""; } catch (e) { return ""; } };
const setLastBackup = (v) => { try { localStorage.setItem(LAST_BACKUP_KEY, v); } catch (e) { /* private mode: ignore */ } };

// Reads every collection. One section that cannot be read (e.g. blocked by Firebase rules) no longer
// stops the whole backup: the copy already loaded in the app is used instead.
async function readAllCollections(fallback = {}) {
  const data = {}, notes = [];
  for (const [col, label] of BACKUP_COLLECTIONS) {
    try {
      const snap = await getDocs(collection(db, col));
      data[col] = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
    } catch (e) {
      if (Array.isArray(fallback[col])) { data[col] = fallback[col].map((x) => ({ ...x })); notes.push(`${label}: taken from the data already on screen`); }
      else { data[col] = []; notes.push(`${label}: could not be read`); }
    }
    if (col === "users") data[col] = data[col].map(({ password, ...u }) => u); // never export passwords
  }
  return { data, notes };
}
// Saves the backup as a .json file (share sheet on phones, normal download elsewhere).
// Backup file names carry the date AND the time (RayOfHope_Backup_2026-12-27_14-05.json), so a second
// backup on the same day never overwrites the first. One press uses one stamp for all its files.
let _bkStamp = "";
const backupStamp = () => _bkStamp || (() => { const d = new Date(), p = (n) => String(n).padStart(2, "0"); return `${today()}_${p(d.getHours())}-${p(d.getMinutes())}`; })();
const beginBackup = () => { _bkStamp = ""; _bkStamp = backupStamp(); return _bkStamp; };
const endBackup = () => { _bkStamp = ""; };
const BACKUP_GAP = 1500; // pause between the downloads of one backup, so the browser lets every file through
const pause = (ms) => new Promise((ok) => setTimeout(ok, ms));
async function saveBackupJSON(data, who) {
  const stamp = new Date().toISOString();
  const payload = { app: "RayOfHope", version: 1, createdAt: stamp, createdBy: who || "", counts: Object.fromEntries(Object.entries(data).map(([k, v]) => [k, v.length])), data };
  const fileName = `RayOfHope_Backup_${backupStamp()}.json`;
  const blob = new Blob([JSON.stringify(payload)], { type: "application/json" });
  let shared = false;
  try {
    const file = new File([blob], fileName, { type: "application/json" });
    if (navigator.canShare && navigator.canShare({ files: [file] }) && /Android|iPhone|iPad/i.test(navigator.userAgent)) {
      await navigator.share({ files: [file], title: "Ray of Hope backup" });
      shared = true;
    }
  } catch (e) { /* cancelled / not allowed any more: fall back to a normal download */ }
  if (!shared) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = fileName; a.style.display = "none"; document.body.appendChild(a); a.click();
    setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 10000);
  }
  setLastBackup(stamp);
  return { fileName, stamp, total: Object.values(data).reduce((n, v) => n + v.length, 0) };
}
// Excel cells hold at most 32,767 characters — photos (base64) and long lists would crash the export.
const xlsxCell = (v) => {
  if (v === null || v === undefined) return "";
  const t = typeof v === "object" ? JSON.stringify(v) : v;
  if (typeof t !== "string") return t;
  if (/^data:/.test(t)) return "[image — kept in the .json backup]";
  return t.length > 32000 ? t.slice(0, 32000) + "…[cut]" : t;
};
function buildBackupSheets(data) {
  const sheets = [];
  const isoDay = /^\d{4}-\d{2}-\d{2}$/;
  const cell = (v) => { const c = xlsxCell(v); return typeof c === "string" && isoDay.test(c) ? fmtDate(c) : c; };
  const flat = (rows) => rows.map((r) => Object.fromEntries(Object.entries(r).map(([k, v]) => [k, cell(v)])));
  const usedNames = new Set();
  const add = (name, rows) => {
    let n = name.replace(/[\\/?*[\]:]/g, "-").slice(0, 31) || "Sheet", k = 1;
    while (usedNames.has(n.toLowerCase())) { k++; n = name.replace(/[\\/?*[\]:]/g, "-").slice(0, 28) + " " + k; }
    usedNames.add(n.toLowerCase());
    sheets.push({ name: n, rows });
  };
  for (const [col, label] of BACKUP_COLLECTIONS) {
    let rows = data[col] || [];
    if (col === "loans") {
      // readable loan sheet + one line per instalment + one line per payment (who received what, when)
      add("Loans", flat(rows.map((l) => {
        const got = r2((l.installments || []).reduce((a, i) => a + instReceived(i), 0));
        const { installments, advances, ...rest } = l;
        return { ...rest, received: got, remaining: Math.max(0, r2(toNum(l.amount) - got)) };
      })));
      add("Loan Instalments", flat(rows.flatMap((l) => (l.installments || []).map((i) => ({ borrower: l.borrowerName, serialNo: l.serialNo, dueDate: i.dueDate, amount: i.amount, received: instReceived(i), remaining: instRemaining(i) })))));
      add("Loan Payments", flat(rows.flatMap((l) => loanPaymentRecords(l.installments || []).map((p) => ({ borrower: l.borrowerName, serialNo: l.serialNo, date: p.date, amount: p.amount, receivedBy: p.receivedBy, enteredBy: p.recordedBy })))));
      add("Loan Given (advances)", flat(rows.flatMap((l) => advancesOf(l).map((a) => ({ borrower: l.borrowerName, serialNo: l.serialNo, date: a.date, amount: a.amount, months: a.months, purpose: a.purpose })))));
      continue;
    }
    if (col === "stitchorders") {
      try { rows = rows.map((o) => { const tot = stitchTotal(o), paid = stitchPaid(o); return { orderNo: o.orderNo, kind: o.kind, date: o.date, customer: o.customer, phone: o.phone, items: (o.lines || []).map((l) => `${l.qty} x ${l.item} @ ${l.rate}`).join("; "), total: tot, paid, balance: r2(tot - paid), deliveryDate: o.deliveryDate, status: o.status, stitchedBy: o.stitchedBy, notes: o.notes }; }).sort((a, b) => (toNum(b.orderNo) - toNum(a.orderNo))); } catch (e) { /* keep the raw rows */ }
    }
    if (col.endsWith("_attendance")) {
      // one readable line per student per day instead of a raw marks object
      const by = Object.fromEntries((data[col.replace("_attendance", "_students")] || []).map((x) => [x.id, x]));
      const word = { P: "Present", A: "Absent", L: "Leave" };
      rows = rows.flatMap((r) => Object.entries(r.marks || {}).map(([sid, v]) => ({ date: r.date, department: r.dept, regNo: (by[sid] || {}).regNo || "", student: (by[sid] || {}).name || sid, classOrCourse: (by[sid] || {}).cls || "", mark: word[v] || v, takenBy: r.takenBy || "" })))
        .sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(a.department).localeCompare(String(b.department)) || String(a.student).localeCompare(String(b.student)));
    }
    if (col.endsWith("_students")) rows = rows.map((st) => (st.photo ? { ...st, photo: "(photo — in the photos zip)" } : st));
    if (col === "cases") rows = rows.map((c) => { const o = { ...c }; Object.keys(PHOTO_KINDS).forEach((f) => { if (o[f]) o[f] = photoFileName(o.caseNo, f) + " (in the photos zip: RayOfHope_Photos_(same date and time).zip)"; }); return o; });
    add(label, flat(rows));
  }
  const pf = backupPhotoFiles(data);
  if (pf.length) add("Photo files", pf.map((f) => ({ file: f.name, belongsTo: f.caseNo })));
  return sheets;
}
function writeBackupXLSX(data) {
  const wb = XLSX.utils.book_new();
  buildBackupSheets(data).forEach((sh) => XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sh.rows.length ? sh.rows : [{}]), sh.name));
  XLSX.writeFile(wb, `RayOfHope_Backup_${backupStamp()}.xlsx`);
}
// The same sheets as the Excel file, as a readable PDF (made by BackupPdf.js, loaded only when needed).
// Makes sure an Urdu font is loaded before the PDF draws Urdu text (the Jameel font if the phone has it, otherwise the free Nastaliq font).
async function ensureUrduFont(sample) {
  try {
    if (!document.getElementById("roh-urdu-font")) { const l = document.createElement("link"); l.id = "roh-urdu-font"; l.rel = "stylesheet"; l.href = "https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;500;600;700&display=swap"; document.head.appendChild(l); }
    await Promise.race([Promise.all(['"ROH Jameel"', '"Noto Nastaliq Urdu"'].map((f) => document.fonts.load(`16px ${f}`, sample))), new Promise((ok) => setTimeout(ok, 5000))]);
  } catch (e) { /* draw with whatever font the device has */ }
}
async function writeBackupPDF(data, who) {
  const { makePdf } = await import("./BackupPdf.js");
  const sheets = buildBackupSheets(data);
  const r = await makePdf({ title: "Ray of Hope \u2014 Full data backup", subtitle: `Created ${fmtDateTime(new Date().toISOString())}${who ? " \u2014 by " + who : ""}`, sections: sheets, logoDataUrl: LOGO_URI, rtlFont: { ready: ensureUrduFont } });
  const fileName = `RayOfHope_Backup_${backupStamp()}.pdf`;
  const url = URL.createObjectURL(new Blob([r.bytes], { type: "application/pdf" }));
  const a = document.createElement("a");
  a.href = url; a.download = fileName; a.style.display = "none"; document.body.appendChild(a); a.click();
  setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 10000);
  return { fileName, pages: r.pages, lost: r.lost, urdu: r.rtlCells };
}

function BackupPage({ user, serials, receivings, expenses, cases, loans, donations, workPlanEntries, dailyTasks, campaigns, pledges, monthlyDonors, dayCounts = [], eduData = {}, events, requests, users, auditLog }) {
  const confirm = useConfirm();
  const isAdmin = isAdminRole(user);
  const [busy, setBusy] = useState("");
  const [msg, setMsg] = useState("");
  const [last, setLast] = useState(getLastBackup());
  const [auto, setAuto] = useState(undefined); // last automatic (server) backup: undefined = loading, null = none / not allowed
  useEffect(() => {
    let live = true;
    getDoc(doc(db, "meta", "lastBackup")).then((snap) => { if (live) setAuto(snap.exists() ? snap.data() : null); }).catch(() => { if (live) setAuto(null); });
    return () => { live = false; };
  }, []);
  const [picked, setPicked] = useState(null); // { name, data, counts }

  const daysAgo = last ? Math.floor((Date.now() - new Date(last).getTime()) / 86400000) : null;

  const live = { serials, receivings, expenses, cases, loans, donations, workplan: workPlanEntries, dailytasks: dailyTasks, events, requests, daycounts: dayCounts, ...eduData, campaigns, pledges, monthlydonors: monthlyDonors, users, audit_log: auditLog };
  const noteText = (notes) => (notes.length ? "\n⚠ " + notes.join("; ") + "." : "");

  const download = async () => {
    setBusy("backup"); setMsg(""); const stamp = beginBackup();
    try {
      setMsg("Reading all your data…");
      const { data, notes } = await readAllCollections(live);
      setMsg("Saving file 1 of 4 — the data file (.json)…");
      const r = await saveBackupJSON(data, user?.email);
      setLast(r.stamp);
      let xl = "";
      try { setMsg("Saving file 2 of 4 — the Excel copy…"); await pause(BACKUP_GAP); writeBackupXLSX(data); xl = " + the Excel file (RayOfHope_Backup_" + stamp + ".xlsx)"; } catch (e) { xl = " (the Excel file could not be made: " + (e?.message || e) + ")"; }
      let pd = "";
      try { setMsg("Saving file 3 of 4 — the PDF copy…"); await pause(BACKUP_GAP); const q = await writeBackupPDF(data, user?.email); pd = ` + the PDF (${q.fileName}, ${q.pages} pages)`; } catch (e) { pd = " (the PDF could not be made: " + (e?.message || e) + ")"; }
      // the photos too, so ONE press saves everything: data (.json), readable copy (.xlsx) and all photos (.zip)
      let ph = "";
      const pf = backupPhotoFiles(data);
      if (pf.length) { try { setMsg("Saving file 4 of 4 — the photos…"); await pause(BACKUP_GAP); saveZipFile(pf, `RayOfHope_Photos_${stamp}.zip`); ph = ` + ${pf.length} photo${pf.length !== 1 ? "s" : ""} (RayOfHope_Photos_${stamp}.zip)`; } catch (e) { ph = " (the photos zip could not be made: " + (e?.message || e) + ")"; } }
      else ph = " (no photos saved yet)";
      setMsg(`✅ Backup saved — ${r.total} records from ${BACKUP_COLLECTIONS.length} sections: ${r.fileName}${xl}${pd}${ph}.${noteText(notes)}`);
    } catch (e) {
      setMsg("❌ Backup failed: " + (e?.message || e));
    } finally { endBackup(); setBusy(""); }
  };

  const saveZipFile = (files, name) => {
    const blob = makeZip([...files.map((f) => ({ name: f.name, data: dataUrlBytes(f.dataUrl) })), { name: "_index.csv", data: new TextEncoder().encode(photoIndexCSV(files)) }]);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = name; a.style.display = "none"; document.body.appendChild(a); a.click();
    setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 10000);
  };
  const downloadPhotos = async () => {
    setBusy("photos"); setMsg("");
    try {
      const { data, notes } = await readAllCollections(live);
      const files = backupPhotoFiles(data);
      if (!files.length) { setMsg("There are no photos saved yet."); return; }
      const stamp = beginBackup();
      saveZipFile(files, `RayOfHope_Photos_${stamp}.zip`);
      setMsg(`✅ ${files.length} photo${files.length !== 1 ? "s" : ""} saved in RayOfHope_Photos_${stamp}.zip — each file is named by its serial number (for example ${files[0].name}).` + noteText(notes));
    } catch (e) { setMsg("❌ Photo download failed: " + (e?.message || e)); }
    finally { endBackup(); setBusy(""); }
  };

  const downloadExcel = async () => {
    setBusy("xlsx"); setMsg("");
    try {
      const { data, notes } = await readAllCollections(live);
      writeBackupXLSX(data);
      setMsg("✅ Excel copy saved. (To restore, use the .json backup — the Excel copy is for reading. Photos are saved with the All photos button, or by Download full backup.)" + noteText(notes));
    } catch (e) { setMsg("❌ Excel export failed: " + (e?.message || e)); }
    finally { setBusy(""); }
  };

  const downloadPDF = async () => {
    setBusy("pdf"); setMsg(""); beginBackup();
    try {
      setMsg("Reading all your data…");
      const { data, notes } = await readAllCollections(live);
      setMsg("Making the PDF…");
      const q = await writeBackupPDF(data, user?.email);
      setMsg(`✅ PDF saved: ${q.fileName} (${q.pages} pages, every section). Photos are not inside the PDF — use the All photos button. To restore, use the .json backup.` + (q.urdu ? " Urdu text is placed in the PDF as pictures of the text, so it shows correctly but cannot be selected or searched there." : "") + (q.lost ? ` ${q.lost} piece${q.lost === 1 ? "" : "s"} of text in another non-Latin script show as "?" in the PDF; they are complete in the Excel and .json files.` : "") + noteText(notes));
    } catch (e) { setMsg("❌ PDF export failed: " + (e?.message || e)); }
    finally { endBackup(); setBusy(""); }
  };

  const pickFile = (f) => {
    setMsg(""); setPicked(null);
    if (!f) return;
    const rd = new FileReader();
    rd.onload = () => {
      try {
        const j = JSON.parse(String(rd.result));
        if (j.app !== "RayOfHope" || !j.data) throw new Error("This is not a Ray of Hope backup file.");
        const counts = {};
        for (const [col] of BACKUP_COLLECTIONS) counts[col] = Array.isArray(j.data[col]) ? j.data[col].length : 0;
        setPicked({ name: f.name, createdAt: j.createdAt, data: j.data, counts });
      } catch (e) { setMsg("❌ " + (e?.message || "Could not read that file.")); }
    };
    rd.onerror = () => setMsg("❌ Could not read that file.");
    rd.readAsText(f);
  };

  const restore = () => {
    if (!picked) return;
    const cols = BACKUP_COLLECTIONS.filter(([c]) => c !== "users" && c !== "audit_log" && picked.counts[c] > 0);
    const total = cols.reduce((s, [c]) => s + picked.counts[c], 0);
    confirm(`Restore ${total} records from the backup of ${fmtDateTime(picked.createdAt)}?\n\nEvery record in the file is written back with its original ID — records that were edited or deleted since then are put back as they were in the backup. Records created AFTER the backup are not deleted.\n\nUser logins are not restored. Take a fresh backup first if unsure.`, async () => {
      setBusy("restore"); setMsg("");
      try {
        let done = 0;
        for (const [col] of cols) {
          const rows = picked.data[col].filter((r) => r && r.id);
          for (let i = 0; i < rows.length; i += 400) {
            const batch = writeBatch(db);
            rows.slice(i, i + 400).forEach((r) => { const { id, ...rest } = r; batch.set(doc(db, col, String(id)), rest); });
            await batch.commit();
            done += Math.min(400, rows.length - i);
            setMsg(`Restoring… ${done} / ${total}`);
          }
        }
        setMsg(`✅ Restored ${done} records. Everything on screen has been refreshed from the backup.`);
        setPicked(null);
      } catch (e) {
        setMsg("❌ Restore stopped part-way: " + (e?.message || e) + ". Nothing was deleted; run the restore again to finish.");
      } finally { setBusy(""); }
    }, true);
  };

  const card = { background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 18 };
  return (
    <div>
      <h2 style={{ color: "#1565C0", marginTop: 0 }}>💾 Backup &amp; Restore</h2>

      {auto !== undefined && (() => {
        const hrs = auto && auto.at ? (Date.now() - new Date(auto.at).getTime()) / 3600000 : null;
        const fresh = hrs !== null && hrs < 36;
        return (
          <div style={{ ...card, borderLeft: `5px solid ${auto ? (fresh ? "#2e7d32" : "#c62828") : "#90a4ae"}` }}>
            <div style={{ fontWeight: "bold", marginBottom: 4 }}>
              {auto ? `🤖 Last automatic backup: ${fmtDateTime(auto.at)}${fresh ? "" : " — more than a day and a half ago!"}` : "🤖 Automatic daily backup: not set up yet"}
            </div>
            <div style={{ fontSize: 12, color: "#666", lineHeight: 1.6 }}>
              {auto
                ? `${auto.total} records saved in Firebase Storage → backups (the newest 30 days are kept). Download the file there and use Restore below if you ever need it.${fresh ? "" : " Check that the dailyBackup function is still running in Firebase."}`
                : "Once the backup function is installed on Firebase (one-time setup), a full backup is saved every night at 2:00 AM and shown here. Until then, keep using the manual backup below."}
            </div>
          </div>
        );
      })()}
      <div style={{ ...card, borderLeft: `5px solid ${daysAgo === null || daysAgo > 7 ? "#ef6c00" : "#2e7d32"}` }}>
        <div style={{ fontWeight: "bold", marginBottom: 4 }}>
          {last ? `Last backup from this device: ${fmtDateTime(last)} (${daysAgo === 0 ? "today" : daysAgo + " day" + (daysAgo !== 1 ? "s" : "") + " ago"})` : "No backup has been taken from this device yet."}
        </div>
        <div style={{ fontSize: 12, color: "#666", lineHeight: 1.6 }}>
          A backup is one file holding all your data: {BACKUP_COLLECTIONS.map(([, l]) => l).join(", ")}. Take one at least once a week and keep the file somewhere safe (Google Drive, WhatsApp to yourself, or a computer). Passwords are never included.
        </div>
      </div>

      <div style={card}>
        <div style={{ fontWeight: "bold", color: "#1565C0", marginBottom: 10 }}>Take a backup now</div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button disabled={!!busy} onClick={download} style={{ ...btnPrimary, margin: 0 }}>{busy === "backup" ? "Collecting data…" : "💾 Download full backup (.json + Excel + PDF + photos)"}</button>
          <button disabled={!!busy} onClick={downloadExcel} style={{ ...btnSec, margin: 0 }}>{busy === "xlsx" ? "Preparing…" : "📊 Excel (all data)"}</button>
          <button disabled={!!busy} onClick={downloadPDF} style={{ ...btnSec, margin: 0 }}>{busy === "pdf" ? "Making PDF…" : "📄 PDF (all data)"}</button>
          <button disabled={!!busy} onClick={downloadPhotos} style={{ ...btnSec, margin: 0 }}>{busy === "photos" ? "Packing photos…" : "🖼 All photos (named by serial no.)"}</button>
        </div>
      </div>

      {isAdmin && (
        <div style={card}>
          <div style={{ fontWeight: "bold", color: "#c62828", marginBottom: 6 }}>Restore from a backup file (Admin only)</div>
          <div style={{ fontSize: 12, color: "#666", marginBottom: 10 }}>Choose a <b>.json</b> backup made by this page. You will see what is inside before anything is written.</div>
          <input type="file" accept=".json,application/json" disabled={!!busy} onChange={(e) => { pickFile(e.target.files?.[0]); e.target.value = ""; }} />
          {picked && (
            <div style={{ marginTop: 12, fontSize: 13 }}>
              <div style={{ marginBottom: 6 }}><b>{picked.name}</b> — taken {fmtDateTime(picked.createdAt)}</div>
              <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 10 }}>
                {BACKUP_COLLECTIONS.filter(([c]) => c !== "users" && c !== "audit_log").map(([c, l]) => (
                  <span key={c} style={{ background: "#e3f2fd", borderRadius: 12, padding: "3px 10px", fontSize: 12 }}>{l}: <b>{picked.counts[c]}</b></span>
                ))}
              </div>
              <button disabled={!!busy} onClick={restore} style={{ ...btnPrimary, margin: 0, background: "#c62828" }}>{busy === "restore" ? "Restoring…" : "♻ Restore this backup"}</button>
            </div>
          )}
        </div>
      )}

      {msg && <div style={{ ...card, fontSize: 13, whiteSpace: "pre-wrap" }}>{msg}</div>}
    </div>
  );
}

// ── Daily Tasks ──────────────────────────────────────────────────
// Admin types the task, picks the department and in-charge; staff tap the status.
const TASK_DEPTS = ["Office", "Field", "Accounts", "Media", "Cases", "Loans"];
const TASK_STATUS = ["Pending", "In Progress", "Done"];
const TASK_COLOR = { "Pending": "#ef6c00", "In Progress": "#1565C0", "Done": "#2e7d32" };
const shiftISO = (iso, days) => { const [y, m, d] = iso.split("-").map(Number); return localISO(new Date(y, m - 1, d + days)); };


function DailyTasksPage({ dailyTasks = [], crud, users = [], user }) {
  const confirm = useConfirm();
  const showPreview = usePrint();
  const canEdit = canEditData(user);
  const [day, setDay] = useState(today());
  const [fDept, setFDept] = useState("");
  const [fWho, setFWho] = useState("");
  const [fStat, setFStat] = useState("");
  const blank = (keep = {}) => ({ id: "", title: "", details: "", dept: keep.dept || "", inCharge: keep.inCharge || "", priority: "Normal" });
  const [form, setForm] = useState(blank());
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [msg, setMsg] = useState("");

  const deptOptions = [...new Set([...TASK_DEPTS, ...dailyTasks.map((t) => t.dept).filter(Boolean)])];
  const whoOptions = [...new Set([...(users || []).map((u) => u.username).filter(Boolean), ...dailyTasks.map((t) => t.inCharge).filter(Boolean)])];

  const dayTasks = dailyTasks.filter((t) => t.date === day);
  const shown = dayTasks
    .filter((t) => (!fDept || t.dept === fDept) && (!fWho || t.inCharge === fWho) && (!fStat || t.status === fStat))
    .sort((a, b) => (a.dept || "~").localeCompare(b.dept || "~") || (a.inCharge || "~").localeCompare(b.inCharge || "~") || (a.priority === "Urgent" ? -1 : 1) - (b.priority === "Urgent" ? -1 : 1) || (a.createdAt || "").localeCompare(b.createdAt || ""));
  const counts = { total: dayTasks.length, done: dayTasks.filter((t) => t.status === "Done").length, prog: dayTasks.filter((t) => t.status === "In Progress").length };
  const older = dailyTasks.filter((t) => t.date < day && t.status !== "Done");

  const flash = (m) => { setMsg(m); setTimeout(() => setMsg(""), 3500); };

  const save = async () => {
    if (saving) return;
    if (!form.title.trim()) return confirm("Write the task first.", null);
    if (!form.dept.trim()) return confirm("Choose the department.", null);
    if (!form.inCharge.trim()) return confirm("Choose who is in charge.", null);
    setSaving(true);
    try {
      const data = { ...form, title: form.title.trim(), details: form.details.trim(), dept: form.dept.trim(), inCharge: form.inCharge.trim() };
      if (editing) await crud.dailytasks.save({ ...data, id: editing });
      else await crud.dailytasks.save({ ...data, id: undefined, date: day, status: "Pending", assignedBy: user?.displayName || user?.email || "" });
      flash(editing ? "✅ Task updated." : `✅ Added to ${data.dept} — ${data.inCharge}.`);
      setForm(blank(editing ? {} : data)); // keep department + in-charge so several tasks can be added quickly
      setEditing(null);
    } finally { setSaving(false); }
  };
  const edit = (t) => { setForm({ id: t.id, title: t.title || "", details: t.details || "", dept: t.dept || "", inCharge: t.inCharge || "", priority: t.priority || "Normal" }); setEditing(t.id); window.scrollTo(0, 0); };
  const del = (t) => confirm(`Delete the task "${t.title}"?`, () => crud.dailytasks.remove(t.id), true);
  const setStatus = (t, status) => crud.dailytasks.save({ ...t, status, doneAt: status === "Done" ? new Date().toISOString() : "", doneBy: status === "Done" ? (user?.displayName || user?.email || "") : "" });
  const moveTo = (t, date) => crud.dailytasks.save({ ...t, date, carriedFrom: t.carriedFrom || t.date });
  const bringOlder = () => confirm(`Move ${older.length} unfinished task${older.length !== 1 ? "s" : ""} from earlier days to ${fmtDate(day)}?`, async () => { for (const t of older) await moveTo(t, day); flash(`✅ ${older.length} task(s) brought to ${fmtDate(day)}.`); });

  const esc = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const printDay = () => {
    const rows = shown.map((t, i) => [i + 1, esc(t.dept), esc(t.inCharge), `<b>${esc(t.title)}</b>${t.priority === "Urgent" ? " 🔴 URGENT" : ""}${t.details ? `<br/><span style="font-size:10px">${esc(t.details)}</span>` : ""}`, esc(t.status), "", ""]);
    showPreview(tableHTML(`Daily Work Plan — ${fmtDate(day)}`, ["#", "Department", "In-charge", "Task / Details", "Status", "Remarks", "Sign"], rows));
  };

  const groups = [];
  shown.forEach((t) => { const k = `${t.dept || "—"} · ${t.inCharge || "—"}`; let g = groups.find((x) => x.k === k); if (!g) groups.push((g = { k, dept: t.dept, who: t.inCharge, items: [] })); g.items.push(t); });

  const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
  return (
    <div>
      <h2 style={{ color: "#1565C0", marginTop: 0 }}>📝 Daily Tasks</h2>
      <HowTo id="dailytasks" lines={[
        "Type the task, choose the department and in-charge, then press Add task. Details are optional.",
        "On each task tap Pending, In Progress or Done. Everyone can do this.",
        "Tasks that were not finished show a banner so you can bring them to today, or send one to tomorrow.",
        "Approved requests and School calendar events are added here by themselves.",
      ]} />

      <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
        <button style={btnSec} onClick={() => setDay(shiftISO(day, -1))}>‹</button>
        <PickerInput type="date" style={{ ...inp, margin: 0, width: 150 }} value={day} onChange={(e) => e.target.value && setDay(e.target.value)} />
        <button style={btnSec} onClick={() => setDay(shiftISO(day, 1))}>›</button>
        {day !== today() && <button style={btnSec} onClick={() => setDay(today())}>Today</button>}
        <div style={{ marginLeft: "auto", fontSize: 13 }}>
          <b>{counts.total}</b> tasks · <span style={{ color: TASK_COLOR["Done"] }}><b>{counts.done}</b> done</span> · <span style={{ color: TASK_COLOR["In Progress"] }}><b>{counts.prog}</b> in progress</span> · <span style={{ color: TASK_COLOR["Pending"] }}><b>{counts.total - counts.done - counts.prog}</b> pending</span>
        </div>
      </div>

      {!canEdit && <div style={{ ...card, background: "#fff8e1", fontSize: 13 }}>👁 Your account is set to <b>Viewer</b>, so you can see tasks and tap their status but cannot add or edit them. Ask an Admin to change your role in <b>Users</b>.</div>}
      {canEdit && (
        <div style={card}>
          <div style={{ fontWeight: "bold", color: "#1565C0", marginBottom: 10 }}>{editing ? "Edit task" : `New task for ${fmtDate(day)}`}</div>
          <label style={lbl}>Task *</label>
          <input style={inp} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="e.g. Arrange all data" onKeyDown={(e) => { if (e.key === "Enter") save(); }} />
          <label style={lbl}>Details</label>
          <textarea style={{ ...inp, minHeight: 56, resize: "vertical" }} value={form.details} onChange={(e) => setForm({ ...form, details: e.target.value })} placeholder="What exactly should be done (optional)" />
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <div style={{ flex: "1 1 160px" }}>
              <label style={lbl}>Department *</label>
              <input style={inp} list="dt-dept" value={form.dept} onChange={(e) => setForm({ ...form, dept: e.target.value })} placeholder="Office, Field…" />
              <datalist id="dt-dept">{deptOptions.map((d) => <option key={d} value={d} />)}</datalist>
            </div>
            <div style={{ flex: "1 1 160px" }}>
              <label style={lbl}>In-charge *</label>
              <input style={inp} list="dt-who" value={form.inCharge} onChange={(e) => setForm({ ...form, inCharge: e.target.value })} placeholder="e.g. Abdullah" />
              <datalist id="dt-who">{whoOptions.map((d) => <option key={d} value={d} />)}</datalist>
            </div>
            <div style={{ flex: "0 1 120px" }}>
              <label style={lbl}>Priority</label>
              <select style={inp} value={form.priority} onChange={(e) => setForm({ ...form, priority: e.target.value })}><option>Normal</option><option>Urgent</option></select>
            </div>
          </div>
          <button disabled={saving} onClick={save} style={{ ...btnPrimary, margin: 0 }}>{editing ? "Save changes" : "➕ Add task"}</button>
          {editing && <button onClick={() => { setForm(blank()); setEditing(null); }} style={{ ...btnSec, marginLeft: 8 }}>Cancel</button>}
          {!editing && <span style={{ fontSize: 11, color: "#888", marginLeft: 10 }}>Department and in-charge stay filled so you can add the next task quickly.</span>}
        </div>
      )}

      {older.length > 0 && (
        <div style={{ background: "#fff8e1", border: "1px solid #ffca28", borderRadius: 10, padding: "10px 14px", marginBottom: 16, fontSize: 13, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <span style={{ flex: 1 }}>⚠ <b>{older.length}</b> unfinished task{older.length !== 1 ? "s" : ""} from earlier days.</span>
          {canEdit && <button style={btnPrimary} onClick={bringOlder}>Bring them to {fmtDate(day)}</button>}
        </div>
      )}

      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12, alignItems: "center" }}>
        <select style={{ ...inp, margin: 0, width: 150 }} value={fDept} onChange={(e) => setFDept(e.target.value)}><option value="">All departments</option>{[...new Set(dayTasks.map((t) => t.dept).filter(Boolean))].map((d) => <option key={d}>{d}</option>)}</select>
        <select style={{ ...inp, margin: 0, width: 150 }} value={fWho} onChange={(e) => setFWho(e.target.value)}><option value="">All in-charges</option>{[...new Set(dayTasks.map((t) => t.inCharge).filter(Boolean))].map((d) => <option key={d}>{d}</option>)}</select>
        <select style={{ ...inp, margin: 0, width: 140 }} value={fStat} onChange={(e) => setFStat(e.target.value)}><option value="">Any status</option>{TASK_STATUS.map((s) => <option key={s}>{s}</option>)}</select>
        <button style={{ ...btnSec, marginLeft: "auto" }} onClick={printDay} disabled={!shown.length}>🖨 Print day sheet</button>
      </div>
      {msg && <div style={{ fontSize: 13, color: "#2e7d32", marginBottom: 10 }}>{msg}</div>}

      {groups.length === 0 && <div style={{ ...card, color: "#888", textAlign: "center" }}>No tasks for {fmtDate(day)}{canEdit ? " — add the first one above." : "."}</div>}
      {groups.map((g) => (
        <div key={g.k} style={{ ...card, padding: 0, overflow: "hidden" }}>
          <div style={{ background: "#1565C0", color: "white", padding: "8px 14px", fontWeight: "bold", fontSize: 13 }}>
            {g.dept || "—"} <span style={{ opacity: 0.75, fontWeight: "normal" }}>· In-charge: {g.who || "—"}</span>
            <span style={{ float: "right", fontWeight: "normal", fontSize: 12 }}>{g.items.filter((t) => t.status === "Done").length}/{g.items.length} done</span>
          </div>
          {g.items.map((t) => (
            <div key={t.id} style={{ padding: "10px 14px", borderTop: "1px solid #eee", display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap", background: t.status === "Done" ? "#f6fbf6" : "white" }}>
              <div style={{ flex: "1 1 220px", minWidth: 0 }}>
                <div style={{ fontWeight: "bold", fontSize: 14, textDecoration: t.status === "Done" ? "line-through" : "none", color: t.status === "Done" ? "#777" : "#222" }}>
                  {t.priority === "Urgent" && <span style={{ color: "#c62828" }}>🔴 </span>}{t.title}
                </div>
                {t.details && <div style={{ fontSize: 12, color: "#555", marginTop: 3, whiteSpace: "pre-wrap" }}>{t.details}</div>}
                <div style={{ fontSize: 10, color: "#667480", marginTop: 3 }}>
                  {t.carriedFrom && t.carriedFrom !== t.date ? `Carried from ${fmtDate(t.carriedFrom)} · ` : ""}{t.assignedBy ? `Assigned by ${t.assignedBy}` : ""}{t.status === "Done" && t.doneAt ? ` · Done ${fmtDateTime(t.doneAt)}${t.doneBy ? " by " + t.doneBy : ""}` : ""}
                </div>
              </div>
              <div style={{ display: "flex", gap: 4, flexWrap: "wrap", alignItems: "center" }}>
                {TASK_STATUS.map((s) => (
                  <button key={s} onClick={() => t.status !== s && setStatus(t, s)} style={{ border: `1px solid ${TASK_COLOR[s]}`, background: t.status === s ? TASK_COLOR[s] : "white", color: t.status === s ? "white" : TASK_COLOR[s], borderRadius: 14, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontFamily: FONT }}>{s}</button>
                ))}
                {canEdit && <>
                  <button style={btnSm} onClick={() => edit(t)}>Edit</button>
                  {t.status !== "Done" && <button style={btnSm} title="Move to tomorrow" onClick={() => moveTo(t, shiftISO(day, 1))}>→ Tomorrow</button>}
                  <button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => del(t)}>✕</button>
                </>}
              </div>
            </div>
          ))}
        </div>
      ))}
    </div>
  );
}

function UsersPage({ users, crud, user, auditLog }) {
  const isAdmin = isAdminRole(user);
  const BLANK = { username: "", email: "", password: "", role: "Viewer", department: "" };
  const [form, setForm] = useState(BLANK);
  const [editing, setEditing] = useState(null);
  const [saving, setSaving] = useState(false);
  const [showPass, setShowPass] = useState(false);
  const [created, setCreated] = useState(null); // shown once: the new login's details
  const confirm = useConfirm();
  const roleColor = { Admin: "#c2185b", Manager: "#1565C0", Viewer: "#2e7d32" };
  const legacy = users.filter((u) => u.password !== undefined && u.password !== null);

  const genPass = () => {
    const chars = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"; const a = new Uint32Array(10);
    try { crypto.getRandomValues(a); } catch (e) { a.forEach((_, i) => { a[i] = Math.floor(Math.random() * 1e9); }); }
    return Array.from(a).map((n) => chars[n % chars.length]).join("");
  };
  const reset = () => { setForm(BLANK); setEditing(null); setShowPass(false); };

  const save = async () => {
    if (saving || !isAdmin) return;
    const name = form.username.trim(), email = form.email.trim().toLowerCase();
    if (editing) {
      if (!name) return confirm("Name is required.", null);
      setSaving(true);
      try { await crud.users.save({ id: editing, username: name, displayName: name, role: form.role, department: form.department || "" }); reset(); } catch (e) { /* message already shown */ } finally { setSaving(false); }
      return;
    }
    if (!name || !email) return confirm("Name and email are required.", null);
    if (form.password.length < 6) return confirm("Password must be at least 6 characters. Tap “Generate” for a strong one.", null);
    setSaving(true);
    let uidNew = null, linked = false;
    try {
      try {
        const cred = await createUserWithEmailAndPassword(adminAuth, email, form.password);
        uidNew = cred.user.uid;
      } catch (e) {
        if (e.code !== "auth/email-already-in-use") throw e;
        // The login already exists (made earlier in Firebase): if the password typed is its current one, just link a profile to it.
        const cred = await signInWithEmailAndPassword(adminAuth, email, form.password);
        uidNew = cred.user.uid; linked = true;
      }
      try { await signOut(adminAuth); } catch (e) { /* ignore */ }
      await crud.users.save({ id: uidNew, uid: uidNew, username: name, displayName: name, email, role: form.role, department: form.department || "", active: true, createdBy: user.displayName || user.email || "", createdAt: new Date().toISOString() });
      setCreated({ name, email, password: linked ? "" : form.password, linked });
      reset();
    } catch (e) {
      try { await signOut(adminAuth); } catch (_) { /* ignore */ }
      const c = e && e.code;
      const msg = uidNew ? "The login was created but the profile could not be saved (" + ((e && e.message) || "permission problem") + "). Check the Firestore rules for the users collection, then press Add User again with the same email and password to link it."
        : c === "auth/wrong-password" || c === "auth/invalid-credential" ? "This email already has a login, but the password typed is not its current password. Type the correct current password to link it, or use a different email."
        : c === "auth/invalid-email" ? "That email address is not valid."
        : c === "auth/weak-password" ? "Password is too weak — use at least 6 characters."
        : c === "auth/operation-not-allowed" ? "Email/password sign-in is switched off in Firebase (Authentication → Sign-in method)."
        : c === "auth/network-request-failed" ? "No internet connection."
        : "Could not create the login: " + ((e && e.message) || c);
      confirm(msg, null);
    } finally { setSaving(false); }
  };

  const edit = (u) => { setForm({ username: u.username || u.displayName || "", email: u.email || "", password: "", role: u.role || "Viewer", department: u.department || "" }); setEditing(u.id); setCreated(null); };
  const sendReset = (u) => { if (!u.email) return confirm("This entry has no email address.", null); confirm(`Send a password-reset link to ${u.email}?`, async () => {
    try { await sendPasswordResetEmail(auth, u.email); toast("Reset link sent to " + u.email); } catch (e) { toast("Could not send: " + (e.code === "auth/user-not-found" ? "no login exists for that email." : e.message), "err"); }
  }); };
  const toggleActive = (u) => {
    if (u.id === user.uid) return confirm("You cannot deactivate your own account.", null);
    if (u.active === false) return crud.users.save({ id: u.id, active: true });
    confirm(`Deactivate ${u.username || u.email}? They will be signed out and cannot log in until you activate them again.`, () => crud.users.save({ id: u.id, active: false }), true);
  };
  const del = (u) => { if (u.id === user.uid) return confirm("You cannot delete your own account.", null); confirm("Delete this old entry?", () => crud.users.remove(u.id), true); };
  const wipePasswords = () => confirm(`Remove the saved passwords from ${legacy.length} user record${legacy.length !== 1 ? "s" : ""}? Logins keep working — only the readable copies in the database are erased.`, async () => {
    try { const wb = writeBatch(db); legacy.forEach((u) => wb.update(doc(db, "users", u.id), { password: deleteField() })); await wb.commit(); toast("Saved passwords removed"); }
    catch (e) { toast("Could not remove: " + e.message, "err"); }
  }, true);
  const share = created && `Ray of Hope app login\nEmail: ${created.email}${created.password ? "\nPassword: " + created.password : ""}\nPlease change your password after the first login (use “Forgot password?”).`;

  return (
    <div>
      <PageHeader title="Users" sub="Add staff and control who can do what — no Firebase console needed" />
      {legacy.length > 0 && isAdmin && (
        <div style={{ background: "#fff3e0", border: "1px solid #ffcc80", borderRadius: 10, padding: "10px 14px", marginBottom: 14, fontSize: 13, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <span style={{ flex: 1, minWidth: 220 }}>⚠ <b>{legacy.length}</b> user record{legacy.length !== 1 ? "s" : ""} still hold a readable password in the database. Anyone who can read the data could see {legacy.length !== 1 ? "them" : "it"}.</span>
          <button onClick={wipePasswords} style={{ ...btnPrimary, background: "#e65100" }}>Remove saved passwords</button>
        </div>
      )}
      {created && (
        <div style={{ background: "#e8f5e9", border: "1px solid #a5d6a7", borderRadius: 12, padding: "14px 16px", marginBottom: 16 }}>
          <div style={{ fontWeight: 700, color: "#2e7d32", marginBottom: 6 }}>✅ {created.linked ? "Existing login linked" : "Login created"} for {created.name}</div>
          <div style={{ fontSize: 13, lineHeight: 1.7 }}>Email: <b>{created.email}</b>{created.password && <><br />Password: <b style={{ fontFamily: "monospace", fontSize: 15 }}>{created.password}</b></>}</div>
          {created.password && <div style={{ fontSize: 11.5, color: "#555", margin: "6px 0 10px" }}>This password is shown only now and is not saved anywhere in the app. Share it with them, then they can change it with “Forgot password?” on the login page.</div>}
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <button style={btnSec} onClick={() => { try { navigator.clipboard.writeText(share); toast("Copied"); } catch (e) { toast("Copy not available", "err"); } }}>📋 Copy details</button>
            <a href={"https://wa.me/?text=" + encodeURIComponent(share)} target="_blank" rel="noreferrer" style={{ ...btnSec, textDecoration: "none", display: "inline-block" }}>💬 Send on WhatsApp</a>
            <button style={btnSm} onClick={() => setCreated(null)}>Close</button>
          </div>
        </div>
      )}
      <div style={{ display: "grid", gridTemplateColumns: "1fr", gap: 20 }} className="users-grid">
        <style>{`@media(min-width:900px){.users-grid{grid-template-columns:340px 1fr!important}}`}</style>

        {/* Form */}
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", alignSelf: "start" }}>
          <h3 style={{ margin: "0 0 4px", color: "#1565C0", fontSize: 15 }}>{editing ? "Edit user" : "Add a new user"}</h3>
          {!isAdmin && <div style={{ fontSize: 12, color: "#c62828", marginBottom: 8 }}>Only an Admin can add or change users.</div>}
          {!editing && isAdmin && <div style={{ fontSize: 11.5, color: "#78909c", marginBottom: 12 }}>This creates their login and their access in one step.</div>}
          <label style={lbl}>Full name</label>
          <input style={inp} value={form.username} disabled={!isAdmin} onChange={(e) => setForm({ ...form, username: e.target.value })} placeholder="e.g. Abdullah" />
          <label style={lbl}>Email (used to log in)</label>
          <input style={inp} type="email" value={form.email} disabled={!isAdmin || !!editing} onChange={(e) => setForm({ ...form, email: e.target.value })} placeholder="name@example.com" />
          {!editing && (<>
            <label style={lbl}>Password (they can change it later)</label>
            <div style={{ display: "flex", gap: 6, marginBottom: 8 }}>
              <input style={{ ...inp, marginBottom: 0, flex: 1, fontFamily: showPass ? "monospace" : FONT }} type={showPass ? "text" : "password"} value={form.password} disabled={!isAdmin} onChange={(e) => setForm({ ...form, password: e.target.value })} placeholder="at least 6 characters" />
              <button type="button" style={btnSm} onClick={() => setShowPass((x) => !x)} title="Show / hide">{showPass ? "🙈" : "👁"}</button>
              <button type="button" style={btnSm} disabled={!isAdmin} onClick={() => { setForm({ ...form, password: genPass() }); setShowPass(true); }}>Generate</button>
            </div>
          </>)}
          <label style={lbl}>Role</label>
          <select style={inp} value={form.role} disabled={!isAdmin} onChange={(e) => setForm({ ...form, role: e.target.value })}>
            {["Admin", "Manager", "Viewer"].map((r) => <option key={r}>{r}</option>)}
          </select>
          <div style={{ fontSize: 11, color: "#78909c", margin: "-2px 0 12px", lineHeight: 1.5 }}><b>Admin</b>: everything, including users and restore · <b>Manager</b>: add and edit records · <b>Viewer</b>: look only.</div>
          <label style={lbl}>Education department (in-charge of)</label>
          <select style={inp} value={form.department} disabled={!isAdmin} onChange={(e) => setForm({ ...form, department: e.target.value })}>
            <option value="">None</option>
            {EDU_DEPTS.map((d) => <option key={d.name} value={d.name}>{d.name}</option>)}
          </select>
          <div style={{ fontSize: 11, color: "#78909c", margin: "-2px 0 12px", lineHeight: 1.5 }}>A login with a department sees <b>only</b> that department (plus Calendar and Daily Tasks) — nothing else in the app. Only Admins see all three. Make as many logins per department as you need.</div>
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={save} disabled={saving || !isAdmin} style={btnPrimary}>{saving ? "Saving…" : (editing ? "Update" : "Add user")}</button>
            {editing && <button onClick={reset} style={btnSec}>Cancel</button>}
          </div>
        </div>

        {/* List */}
        <div style={{ background: "white", borderRadius: 12, padding: 20, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", minWidth: 0 }}>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
              <thead><tr style={{ background: "#e3f2fd" }}>
                {["Name", "Email", "Role", "Department", "Status", "Actions"].map((h) => <th key={h} style={th}>{h}</th>)}
              </tr></thead>
              <tbody>{users.map((u) => (
                <tr key={u.id} style={{ borderBottom: "1px solid #eee", opacity: u.active === false ? 0.55 : 1 }}>
                  <td style={td}>{u.username || u.displayName || "—"} {u.id === user.uid && <span style={{ ...badge, background: "#e3f2fd", color: "#1565C0" }}>You</span>}</td>
                  <td style={td}>{u.email || <span style={{ color: "#667480" }}>old entry (no login linked)</span>}</td>
                  <td style={td}><span style={{ ...badge, background: (roleColor[u.role] || "#2e7d32") + "22", color: roleColor[u.role] || "#2e7d32" }}>{u.role}</span></td>
                  <td style={td}>{u.department ? <span style={{ ...badge, background: "#ede7f6", color: "#4527a0" }}>{u.department}</span> : <span style={{ color: "#667480" }}>—</span>}</td>
                  <td style={td}><span style={{ ...badge, background: u.active === false ? "#eee" : "#e8f5e9", color: u.active === false ? "#777" : "#2e7d32" }}>{u.active === false ? "Deactivated" : "Active"}</span></td>
                  <td style={td}>
                    {isAdmin ? (<>
                      <button onClick={() => edit(u)} style={btnSm}>Edit</button>
                      {u.email && <button onClick={() => sendReset(u)} style={btnSm}>Reset password</button>}
                      {u.email
                        ? <button onClick={() => toggleActive(u)} style={{ ...btnSm, background: u.active === false ? "#e8f5e9" : "#ffebee", color: u.active === false ? "#2e7d32" : "#c62828" }}>{u.active === false ? "Activate" : "Deactivate"}</button>
                        : <button onClick={() => del(u)} style={{ ...btnSm, background: "#ffebee", color: "#c62828" }}>Delete</button>}
                    </>) : <span style={{ color: "#667480" }}>—</span>}
                  </td>
                </tr>
              ))}{!users.length && <tr><td colSpan={6} style={{ padding: 0 }}><Empty text="No users yet" hint="Add the first one with the form." icon="👥" /></td></tr>}</tbody>
            </table>
          </div>
        </div>
      </div>

      {/* ── Audit Trail — every delete across the whole app, who did it, when ── */}
      <AuditTrailSection auditLog={auditLog} />
    </div>
  );
}

function AuditTrailSection({ auditLog }) {
  const [open, setOpen] = useState(false);
  const [filterCol, setFilterCol] = useState("");
  const sorted = [...(auditLog||[])].sort((a,b)=>(b.timestamp||"").localeCompare(a.timestamp||""));
  const cols = [...new Set(sorted.map(a=>a.collection))].sort();
  const rows = filterCol ? sorted.filter(a=>a.collection===filterCol) : sorted;

  const summarize = (a) => {
    const d = a.data || {};
    return d.borrowerName || d.donorName || d.source || d.description || d.titleOfCase || d.caseNo
      || d.username || d.name || d.code || "(record)";
  };

  return (
    <div style={{ marginTop:24 }}>
      <button onClick={()=>setOpen(o=>!o)} style={{ ...btnSec, background:"#fafafa" }}>
        {open ? "▾" : "▸"} 🕵️ Audit Trail — what was added, changed and deleted {sorted.length > 0 && `(${sorted.length})`}
      </button>
      {open && (
        <div style={{ background:"white", borderRadius:12, padding:20, marginTop:10, boxShadow:"0 2px 8px rgba(0,0,0,0.08)" }}>
          <div style={{ display:"flex", gap:8, marginBottom:14, alignItems:"center", flexWrap:"wrap" }}>
            <span style={{ fontSize:12, color:"#777" }}>Deletions everywhere, and additions and changes in Requests, Calendar and the departments, are logged here — who, what and when — so mistakes are traceable.</span>
            <select style={{ ...inp, margin:0, width:160, marginLeft:"auto" }} value={filterCol} onChange={e=>setFilterCol(e.target.value)}>
              <option value="">All modules</option>
              {cols.map(c=><option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          {!rows.length && <div style={{ textAlign:"center", padding:20, color: "#667480" }}>Nothing logged yet.</div>}
          <div style={{ overflowX:"auto" }}>
            <table style={{ width:"100%", fontSize:12, borderCollapse:"collapse" }}>
              <thead><tr style={{ background:"#fafafa", borderBottom:"2px solid #eee" }}>
                {["When","Module","What happened","Record","By"].map(h=><th key={h} style={th}>{h}</th>)}
              </tr></thead>
              <tbody>
                {rows.slice(0,200).map(a=>(
                  <tr key={a.id} style={{ borderBottom:"1px solid #f0f0f0" }}>
                    <td style={{ ...td, whiteSpace:"nowrap", color:"#777" }}>{a.timestamp ? fmtDateTime(a.timestamp) : "—"}</td>
                    <td style={{ ...td, textTransform:"capitalize", fontWeight:"bold", color:"#1565C0" }}>{a.collection}</td>
                    <td style={td}><span style={{ ...badge, background: a.action === "delete" ? "#ffebee" : a.action === "edit" ? "#fff3e0" : "#e8f5e9", color: a.action === "delete" ? "#c62828" : a.action === "edit" ? "#e65100" : "#2e7d32" }}>{a.action === "edit" ? "Changed" : a.action === "create" ? "Added" : "Deleted"}</span></td>
                    <td style={td}>{summarize(a)}{a.action === "edit" && a.data && a.data.changed && <div style={{ fontSize: 11, color: "#78909c" }}>{Object.entries(a.data.changed).slice(0, 4).map(([k, v]) => `${k}: ${String(v[0] === undefined || v[0] === "" ? "—" : v[0]).slice(0, 24)} → ${String(v[1] === undefined || v[1] === "" ? "—" : v[1]).slice(0, 24)}`).join(" · ")}</div>}</td>
                    <td style={{ ...td, color:"#546e7a" }}>{a.actor}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {rows.length > 200 && <div style={{ fontSize:11, color: "#667480", marginTop:8 }}>Showing the most recent 200 of {rows.length}.</div>}
          </div>
        </div>
      )}
    </div>
  );
}

// ── Shared helpers ────────────────────────────────────────────────────────────
function PageHeader({ title, sub }) {
  return (
    <div style={{ marginBottom: 20 }}>
      <h1 style={{ margin: 0, color: "#0d47a1", fontSize: 23, fontWeight: 700, fontFamily: FONT }}>{title}</h1>
      <div style={{ width: 38, height: 3, background: "#D32F2F", borderRadius: 3, margin: "6px 0 0" }} />
      {sub && <p style={{ margin: "6px 0 0", color: "#78909c", fontSize: 13 }}>{sub}</p>}
    </div>
  );
}

const inp = { display: "block", width: "100%", padding: "9px 11px", borderRadius: 8, border: "1px solid #cfd8e3", background: "white", fontFamily: FONT, fontSize: 13, boxSizing: "border-box", marginBottom: 8, outline: "none", color: "#263238" };
const lbl = { fontSize: 11.5, color: "#546e7a", display: "block", marginBottom: 4, fontWeight: 600 };
const btnPrimary = { background: "#1565C0", color: "white", border: "none", padding: "9px 18px", borderRadius: 8, cursor: "pointer", fontFamily: FONT, fontSize: 13, fontWeight: 600, boxShadow: "0 1px 3px rgba(21,101,192,.35)" };
const btnSec = { background: "#eaf3fe", color: "#1565C0", border: "1px solid #bbdefb", padding: "8px 14px", borderRadius: 8, cursor: "pointer", fontFamily: FONT, fontSize: 13, fontWeight: 600 };
const btnSm = { background: "#eaf3fe", color: "#1565C0", border: "none", padding: "4px 9px", borderRadius: 6, cursor: "pointer", fontFamily: FONT, fontSize: 11, fontWeight: 600, marginRight: 3 };
const th = { padding: "9px 10px", textAlign: "left", fontFamily: FONT, fontSize: 12, color: "#37474f", fontWeight: 700 };
const td = { padding: "8px 10px", fontSize: 12.5, verticalAlign: "middle" };
const badge = { display: "inline-block", padding: "3px 10px", borderRadius: 999, fontSize: 11, fontWeight: 600, whiteSpace: "nowrap" };

// ── Print Preview Context ─────────────────────────────────────────────────────
const PrintCtx = createContext(null);
function usePrint() { return useContext(PrintCtx); }

function PrintProvider({ children }) {
  const [preview, setPreview] = useState(null); // { html }

  const showPreview = (html) => setPreview(urHTML(html));
  const close = () => setPreview(null);

  const doPrint = () => {
    const iframe = document.getElementById("roh-print-iframe");
    if (!iframe) return;
    iframe.contentWindow.focus();
    iframe.contentWindow.print();
  };

  return (
    <PrintCtx.Provider value={showPreview}>
      {children}
      {preview && (
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.6)", zIndex:99999, display:"flex", flexDirection:"column", alignItems:"center", justifyContent:"flex-start", paddingTop:20 }}>
          {/* Toolbar */}
          <div className="roh-pv" style={{ background:"white", borderRadius:"12px 12px 0 0", padding:"10px 20px", display:"flex", gap:10, alignItems:"center", width:"80%", maxWidth:900, boxSizing:"border-box", borderBottom:"2px solid #1565C0" }}>
            <span style={{ fontWeight:"bold", color:"#1565C0", fontFamily: FONT, flex:1 }}>🖨 Print Preview — Ray of Hope</span>
            <button onClick={doPrint} style={{ background:"#1565C0", color:"white", border:"none", padding:"8px 20px", borderRadius:7, cursor:"pointer", fontFamily: FONT, fontWeight:"bold", fontSize:13 }}>🖨 Print / Save as PDF</button>
            <button onClick={close} style={{ background:"#ffebee", color:"#c62828", border:"none", padding:"8px 16px", borderRadius:7, cursor:"pointer", fontFamily: FONT, fontSize:13 }}>✕ Close</button>
          </div>
          {/* iframe preview */}
          <iframe
            id="roh-print-iframe"
            className="roh-pv"
            srcDoc={preview}
            style={{ width:"80%", maxWidth:900, flex:1, maxHeight:"80vh", border:"none", background:"white", borderRadius:"0 0 12px 12px", boxShadow:"0 8px 32px rgba(0,0,0,0.3)" }}
            title="Print Preview"
          />
        </div>
      )}
    </PrintCtx.Provider>
  );
}

// ── Print helpers (use preview, not window.open) ──────────────────────────────
function performaHTML(title, rows) {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${title}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}
body{font-family:Inter,'Segoe UI',Arial,"Jameel Noori Nastaleeq",sans-serif;margin:30px;color:#222;font-size:13px}
.header{display:flex;align-items:center;gap:16px;border-bottom:2px solid #1565C0;padding-bottom:14px;margin-bottom:20px}
.logo-circle{width:52px;height:52px;border:4px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:22px;color:#D32F2F;font-weight:bold}
.org{font-size:20px;font-weight:bold;color:#1565C0;line-height:1.2}
.sub{font-size:12px;color:#666;margin-top:2px}
table{width:100%;border-collapse:collapse}
tr td:first-child{font-weight:bold;color:#555;width:170px;background:#f5f5f5;padding:8px 12px;border-bottom:1px solid #e0e0e0}
tr td:last-child{padding:8px 12px;border-bottom:1px solid #e0e0e0}
.footer{margin-top:28px;border-top:1px solid #eee;padding-top:10px;font-size:10px;color:#999;display:flex;justify-content:space-between}
@media print{body{margin:15px}.no-print{display:none}}
</style></head><body>
<div class="header">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
  <div><div class="org">Ray of Hope</div><div class="sub">${title}</div></div>
  <div style="margin-left:auto;text-align:right;font-size:11px;color:#888">Date: ${fmtDate(new Date())}</div>
</div>
<table>${rows.map(([k,v])=>`<tr><td>${k}</td><td>${v||"—"}</td></tr>`).join("")}</table>
<div class="footer"><span>Ray of Hope NGO Management System</span><span>Printed: ${fmtDate(new Date())}${prepLine()}</span></div>
</body></html>`;
}

function tableHTML(title, headers, rows, totalRow) {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${title}</title><style>
@font-face{font-family:"Jameel Noori Nastaleeq";src:url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff2") format("woff2"),url("https://db.onlinewebfonts.com/t/0f64bc9fbd20b8f7ddb4ea11756cbbb7.woff") format("woff");font-display:swap}

*{box-sizing:border-box}
body{font-family:Inter,'Segoe UI',Arial,"Jameel Noori Nastaleeq",sans-serif;margin:24px;color:#222;font-size:12px}
.header{display:flex;align-items:center;gap:12px;border-bottom:2px solid #1565C0;padding-bottom:12px;margin-bottom:16px}
.logo-circle{width:44px;height:44px;border:3px solid #1565C0;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:18px;color:#D32F2F;font-weight:bold}
.org{font-size:17px;font-weight:bold;color:#1565C0}
.sub{font-size:11px;color:#666}
table{width:100%;border-collapse:collapse;margin-top:4px}
th{background:#1565C0;color:white;padding:8px 10px;text-align:left;font-size:11px}
td{padding:7px 10px;border-bottom:1px solid #e0e0e0;font-size:11px}
tr:nth-child(even) td{background:#f7f9fc}
tfoot td{background:#e3f2fd;font-weight:bold;font-size:12px;padding:9px 10px;border-top:2px solid #1565C0}
.footer{margin-top:16px;font-size:9px;color:#aaa;display:flex;justify-content:space-between;border-top:1px solid #eee;padding-top:8px}
@media print{body{margin:12px}}
</style></head><body>
<div class="header">
  <img src="${LOGO_URI}" alt="Ray of Hope" style="height:56px;width:auto;flex-shrink:0">
  <div><div class="org">Ray of Hope</div><div class="sub">${title}</div></div>
  <div style="margin-left:auto;text-align:right;font-size:10px;color:#888">Generated: ${fmtDate(new Date())}${prepLine()}</div>
</div>
<table>
<thead><tr>${headers.map(h=>`<th>${h}</th>`).join("")}</tr></thead>
<tbody>${rows.map(r=>`<tr>${r.map(c=>`<td>${c??""}</td>`).join("")}</tr>`).join("")}</tbody>
${totalRow ? `<tfoot><tr>${totalRow.map(c=>`<td>${c??""}</td>`).join("")}</tr></tfoot>` : ""}
</table>
<div class="footer"><span>Ray of Hope NGO Management System</span><span>Total records: ${rows.length}</span></div>
</body></html>`;
}

function downloadCSV(rows, filename) {
  const csv = rows.map((r) => r.map((c) => `"${String(c ?? "").replace(/"/g, '""')}"`).join(",")).join("\n");
  const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = filename; document.body.appendChild(a); a.click(); document.body.removeChild(a);
}

// ═══════════════════════════════════════════════════════════════════════════
// EXCEL IMPORT FEATURE — reusable across every module (Serials, Receivings,
// Expenses, Cases, Loans, Donations, Work Plan).
//
//   <ExcelImportButton
//     moduleTitle="Expenses"                 — used in modal titles + template filename
//     collectionName="expenses"              — Firestore collection to write into
//     columns={[ { key, label, required, type: "text"|"number"|"date"|"enum",
//                  enumValues, note } ]}      — defines validation + the demo template
//     uniqueKeys={["date","description","category"]}
//                                             — composite key used ONLY for duplicate
//                                               detection (e.g. Serial No is deliberately
//                                               excluded for Expenses since many expense
//                                               rows legitimately share a serial number)
//     existingList={expenses}                — live array already subscribed via Firestore
//     buildRecord={(record) => ({ ...record, extraDefaultField: "" })}
//                                             — shapes a validated row into the final
//                                               document saved to Firestore
//     demoRows={[ { date:"2026-01-15", ... } ]}  — 2-3 example rows for the template
//   />
//
// Nothing is ever overwritten or deleted — every accepted row is appended as a
// brand-new document via writeBatch (chunked to Firestore's 500-op limit).
// ═══════════════════════════════════════════════════════════════════════════

// ── Cell → clean string, handling real Excel date cells (cellDates:true) ────
function xlCellToStr(v) {
  if (v instanceof Date && !isNaN(v)) {
    // SheetJS builds cellDates using UTC internally (to avoid DST ambiguity),
    // so we MUST read it back with UTC getters too. Using local getters here
    // was a real bug — depending on the device's timezone, it could shift
    // the date by a day (e.g. a Feb 1 cell coming out as Feb 2).
    const y = v.getUTCFullYear(), m = String(v.getUTCMonth() + 1).padStart(2, "0"), d = String(v.getUTCDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return String(v ?? "").trim();
}

// ── Flexible date parser: accepts YYYY-MM-DD, DD/MM/YYYY, MM/DD/YYYY, DD-MM-YYYY.
// Returns a normalized "YYYY-MM-DD" string, or null if the date is not valid. ──
function parseFlexibleDate(str) {
  if (!str) return null;
  str = str.trim();
  let m = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const y = +m[1], mo = +m[2], d = +m[3];
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
      return `${y}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    }
    return null;
  }
  m = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    let a = +m[1], b = +m[2], y = +m[3];
    let day = a, month = b;
    if (month > 12 && day <= 12) { day = b; month = a; } // swap if only one order makes sense
    if (day > 31 || month > 12) return null;
    const dt = new Date(y, month - 1, day);
    if (dt.getFullYear() === y && dt.getMonth() === month - 1 && dt.getDate() === day) {
      return `${y}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
    return null;
  }
  // "02 Oct 2026", "2-Oct-2026", "2 October 2026"
  m = str.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3,9})\.?[\s\-\/,]*(\d{4})$/);
  if (m) {
    const day = +m[1], y = +m[3];
    const month = DATE_MONS.findIndex((x) => x.toLowerCase() === m[2].slice(0, 3).toLowerCase()) + 1;
    if (month) {
      const dt = new Date(y, month - 1, day);
      if (dt.getFullYear() === y && dt.getMonth() === month - 1 && dt.getDate() === day) {
        return `${y}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
      }
    }
  }
  return null;
}

// ── Build + download the demo Excel template (Data sheet + Instructions sheet) ──
function downloadExcelTemplate(moduleTitle, columns, demoRows) {
  // Required ("important") columns get a trailing " *" on their header so
  // they're visible right on the Data sheet, not just in the Instructions.
  const headers = columns.map((c) => (c.required ? `${c.label} *` : c.label));
  const dataAoa = [headers, ...demoRows.map((r) => columns.map((c) => r[c.key] ?? ""))];
  const wsData = XLSX.utils.aoa_to_sheet(dataAoa);
  wsData["!cols"] = headers.map((h) => ({ wch: Math.max(16, h.length + 6) }));

  const notesAoa = [
    ["Column", "Required?", "Type", "Notes"],
    ...columns.map((c) => [
      c.required ? `${c.label} *` : c.label,
      c.required ? "★ REQUIRED" : "Optional",
      c.type === "enum" ? `One of: ${c.enumValues.join(", ")}` : c.type,
      c.note || "",
    ]),
    [],
    ["General notes:"],
    ["• Fields marked with * are required — please make sure these are filled in for every row."],
    ["• Optional (non-*) fields can be left blank and filled in manually later inside the app."],
    ["• Do not rename or reorder the header row on the Data sheet — column order doesn't matter, but the header text must match (without the *)."],
    ["• Only .xlsx files are accepted for import."],
    ["• Duplicate records are detected automatically — you do not need to check for duplicates yourself before importing."],
    ["• Delete the example rows on the Data sheet before adding your real data (or just add your rows below them)."],
  ];
  const wsNotes = XLSX.utils.aoa_to_sheet(notesAoa);
  wsNotes["!cols"] = [{ wch: 20 }, { wch: 12 }, { wch: 34 }, { wch: 60 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, wsData, "Data");
  XLSX.utils.book_append_sheet(wb, wsNotes, "Instructions");
  XLSX.writeFile(wb, `${moduleTitle.replace(/\s+/g, "_")}_Import_Template.xlsx`);
}

// ── Read the first sheet of an .xlsx file into an array-of-arrays ──
async function readWorkbookRows(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
}

// ── Match the file's header row (if any) against expected column labels, and
// map every data row's cells to the correct column regardless of column order ──
function mapRowsToColumns(rows, columns) {
  if (!rows.length) return [];
  // Strip a trailing " *" required-marker (added by our own template) before
  // matching, so headers like "Date *" still map to the "Date" column.
  const first = rows[0].map((c) => xlCellToStr(c).toLowerCase().replace(/\s*\*+\s*$/, "").trim());
  const labelsLower = columns.map((c) => c.label.toLowerCase());
  const looksLikeHeader = first.some((c) => labelsLower.includes(c));

  if (looksLikeHeader) {
    const colIndex = columns.map((c) => first.indexOf(c.label.toLowerCase()));
    return rows.slice(1).map((r, i) => ({
      rowNum: i + 2,
      cells: colIndex.map((idx) => (idx === -1 ? "" : r[idx])),
    }));
  }
  return rows.map((r, i) => ({ rowNum: i + 1, cells: r }));
}

// ── Read one row into a record. Only the columns marked `required` (the
// "important" fields) are validated — an empty or malformed required field
// produces a soft warning shown in the preview, but never blocks the import.
// Non-required fields are simply taken as given if present in the file;
// if absent, blank, or malformed they're accepted silently (defaults are
// filled in later by buildRecord). ──
function validateRow(cells, columns) {
  const record = {};
  const warnings = [];
  columns.forEach((col, i) => {
    const raw = xlCellToStr(cells[i]);

    if (!raw) {
      if (col.required) warnings.push(`"${col.label}" is empty`);
      record[col.key] = "";
      return;
    }

    if (col.type === "number") {
      if (col.required && !/^-?\d+(\.\d+)?$/.test(raw)) warnings.push(`"${col.label}" isn't a plain number (got "${raw}") — imported as-is`);
      record[col.key] = raw;
    } else if (col.type === "date") {
      const norm = parseFlexibleDate(raw);
      if (col.required && !norm) warnings.push(`"${col.label}" isn't a recognized date (got "${raw}") — imported as-is`);
      record[col.key] = norm || raw;
    } else if (col.type === "enum") {
      const match = col.enumValues.find((v) => v.toLowerCase() === raw.toLowerCase());
      if (col.required && !match) warnings.push(`"${col.label}" doesn't match an allowed value (got "${raw}") — imported as-is`);
      record[col.key] = match || raw;
    } else {
      record[col.key] = raw;
    }
  });
  return { record, warnings };
}

// ── Build the composite duplicate-detection key for a record. Returns null if
// any of the required uniqueKeys fields is empty (can't safely judge duplicate) ──
function buildDupKey(record, uniqueKeys) {
  const parts = uniqueKeys.map((k) => canonicalKey(record[k]));
  if (parts.some((p) => !p)) return null;
  return parts.join("‖");
}

function ExcelImportButton({ moduleTitle, collectionName, columns, uniqueKeys = [], existingList = [], buildRecord, demoRows = [], afterImport }) {
  const confirm = useConfirm();
  const fileRef = useRef(null);
  const [stage, setStage] = useState("idle"); // idle | reading | preview | importing | result
  const [preview, setPreview] = useState(null); // { totalRows, validRows, warningRows, duplicateRows }
  const [progress, setProgress] = useState({ done: 0, total: 0 });
  const [report, setReport] = useState(null);

  const uniqueLabel = uniqueKeys.map((k) => columns.find((c) => c.key === k)?.label || k).join(" + ");

  const handleFile = async (file) => {
    if (!file) return;
    setStage("reading");
    try {
      const rawRows = await readWorkbookRows(file);
      const mapped = mapRowsToColumns(rawRows, columns)
        .filter(({ cells }) => cells.some((c) => xlCellToStr(c) !== "")); // drop fully blank rows

      if (!mapped.length) {
        setStage("idle");
        return confirm("This file has no data rows (or is empty). Please check the file and try again.", null);
      }

      const existingKeys = new Set(
        uniqueKeys.length ? existingList.map((item) => buildDupKey(item, uniqueKeys)).filter(Boolean) : []
      );
      const seenInFile = new Set();

      // Every row gets imported — empty or oddly-formatted cells just come in
      // as-is. The only rows held back are exact duplicates of something that
      // already exists (or repeats earlier in the same file).
      const validRows = [], duplicateRows = [];

      for (const { rowNum, cells } of mapped) {
        const { record, warnings } = validateRow(cells, columns);
        const key = uniqueKeys.length ? buildDupKey(record, uniqueKeys) : null;
        if (key && (existingKeys.has(key) || seenInFile.has(key))) {
          duplicateRows.push({ rowNum, record, reason: `Duplicate ${uniqueLabel} — a matching record already exists` });
          continue;
        }
        if (key) seenInFile.add(key);
        validRows.push({ rowNum, record, warnings });
      }

      const warningRows = validRows.filter((r) => r.warnings.length);
      setPreview({ totalRows: mapped.length, validRows, warningRows, duplicateRows });
      setStage("preview");
    } catch (e) {
      setStage("idle");
      confirm(`Could not read this file: ${e.message || "unknown error"}. Please make sure it's a valid .xlsx file.`, null);
    }
    if (fileRef.current) fileRef.current.value = "";
  };

  const doImport = async () => {
    if (!preview || !preview.validRows.length) { setStage("idle"); return; }
    setStage("importing");

    // If this module has a Date column, write rows in chronological order
    // (earliest date first) regardless of what order they appeared in the
    // file — so e.g. Jan 1 always gets created before Jan 2.
    const hasDate = columns.some((c) => c.key === "date");
    const rowsInOrder = hasDate
      ? [...preview.validRows].sort((a, b) => (a.record.date || "").localeCompare(b.record.date || ""))
      : preview.validRows;

    const BATCH_SIZE = 400;
    const chunks = [];
    for (let i = 0; i < rowsInOrder.length; i += BATCH_SIZE) chunks.push(rowsInOrder.slice(i, i + BATCH_SIZE));

    let imported = 0;
    const errors = [];
    const importedRecords = [];
    setProgress({ done: 0, total: rowsInOrder.length });

    for (const chunk of chunks) {
      try {
        const batch = writeBatch(db);
        chunk.forEach(({ record }, idx) => {
          const finalRecord = buildRecord(record);
          const ref = doc(collection(db, collectionName));
          // Stagger createdAt by 1ms per row within a chunk so any UI that
          // sorts by createdAt also reflects the chronological date order.
          const stamp = new Date(Date.now() + idx).toISOString();
          batch.set(ref, { ...finalRecord, createdAt: stamp });
          importedRecords.push({ ...finalRecord, id: ref.id });
        });
        await batch.commit();
        imported += chunk.length;
      } catch (e) {
        errors.push(`Batch of ${chunk.length} rows failed: ${e.message || "unknown error"}`);
      }
      setProgress((p) => ({ ...p, done: Math.min(p.total, p.done + chunk.length) }));
    }

    // Let the caller do follow-up work with what actually got imported —
    // e.g. Cases uses this to auto-create/update matching Serial Numbers.
    if (afterImport && importedRecords.length) {
      try { await afterImport(importedRecords); }
      catch (e) { errors.push(`Post-import sync failed: ${e.message || "unknown error"}`); }
    }

    setReport({
      totalRows: preview.totalRows,
      imported,
      skippedDuplicates: preview.duplicateRows.length,
      importedWithWarnings: preview.warningRows.length,
      errors,
    });
    setStage("result");
  };

  const closeAll = () => { setStage("idle"); setPreview(null); setReport(null); setProgress({ done: 0, total: 0 }); };

  return (
    <>
      <button onClick={() => fileRef.current?.click()} disabled={stage !== "idle"}
        style={{ ...btnSec, margin: 0, background: "#e8f5e9", color: "#2e7d32", border: "1px solid #a5d6a7", cursor: stage !== "idle" ? "wait" : "pointer", opacity: stage !== "idle" ? 0.7 : 1 }}>
        {stage === "reading" ? "Reading..." : "📥 Import Excel"}
      </button>
      <button onClick={() => downloadExcelTemplate(moduleTitle, columns, demoRows)} style={{ ...btnSec, margin: 0, background: "#fff8e1", color: "#f57f17", border: "1px solid #ffe082" }}>
        📄 Demo Template
      </button>
      <input ref={fileRef} type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        style={{ display: "none" }} onChange={(e) => handleFile(e.target.files[0])} />

      {/* ── Preview modal — shown after parsing, before any writes happen ── */}
      {stage === "preview" && preview && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 9999, padding: 16 }}>
          <div style={{ background: "white", borderRadius: 14, padding: "24px 26px", maxWidth: 560, width: "100%", maxHeight: "85vh", overflowY: "auto", boxShadow: "0 8px 32px rgba(0,0,0,0.25)" }}>
            <h3 style={{ margin: "0 0 4px", color: "#1565C0", fontSize: 16 }}>Preview Import — {moduleTitle}</h3>
            <p style={{ margin: "0 0 14px", fontSize: 12, color: "#777" }}>Review the results below, then confirm to import. No data has been saved yet.</p>

            <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 8, marginBottom: 16 }}>
              {[
                { label: "Total Rows", val: preview.totalRows, bg: "#e3f2fd", c: "#1565C0" },
                { label: "Will Import", val: preview.validRows.length, bg: "#e8f5e9", c: "#2e7d32" },
                { label: "With Warnings", val: preview.warningRows.length, bg: "#fff8e1", c: "#f57f17" },
                { label: "Duplicates", val: preview.duplicateRows.length, bg: "#fff3e0", c: "#e65100" },
              ].map((s) => (
                <div key={s.label} style={{ background: s.bg, borderRadius: 8, padding: "10px 6px", textAlign: "center" }}>
                  <div style={{ fontSize: 20, fontWeight: "bold", color: s.c }}>{s.val}</div>
                  <div style={{ fontSize: 10, color: s.c }}>{s.label}</div>
                </div>
              ))}
            </div>

            {preview.warningRows.length > 0 && (
              <div style={{ marginBottom: 14 }}>
                <div style={{ fontSize: 12, fontWeight: "bold", color: "#f57f17", marginBottom: 4 }}>ℹ️ Rows with empty/unrecognized values (will still be imported as-is)</div>
                <div style={{ maxHeight: 120, overflowY: "auto", background: "#fffdf5", borderRadius: 6, padding: "6px 10px" }}>
                  {preview.warningRows.slice(0, 25).map((r, i) => (
                    <div key={i} style={{ fontSize: 11, color: "#8a6116", padding: "2px 0" }}>Row {r.rowNum}: {r.warnings.join("; ")}</div>
                  ))}
                  {preview.warningRows.length > 25 && <div style={{ fontSize: 11, color: "#667480" }}>+ {preview.warningRows.length - 25} more...</div>}
                </div>
              </div>
            )}

            {preview.duplicateRows.length > 0 && (
              <div style={{ marginBottom: 14 }}>
                <div style={{ fontSize: 12, fontWeight: "bold", color: "#e65100", marginBottom: 4 }}>🔁 Duplicate rows (will be skipped)</div>
                <div style={{ maxHeight: 120, overflowY: "auto", background: "#fffaf0", borderRadius: 6, padding: "6px 10px" }}>
                  {preview.duplicateRows.slice(0, 25).map((r, i) => (
                    <div key={i} style={{ fontSize: 11, color: "#e65100", padding: "2px 0" }}>Row {r.rowNum}: {r.reason}</div>
                  ))}
                  {preview.duplicateRows.length > 25 && <div style={{ fontSize: 11, color: "#667480" }}>+ {preview.duplicateRows.length - 25} more...</div>}
                </div>
              </div>
            )}

            <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
              <button onClick={closeAll} style={{ ...btnSec, flex: 1 }}>Cancel</button>
              <button onClick={doImport} disabled={!preview.validRows.length} style={{ ...btnPrimary, flex: 1, opacity: preview.validRows.length ? 1 : 0.5, cursor: preview.validRows.length ? "pointer" : "not-allowed" }}>
                ✅ Import {preview.validRows.length} Valid Row{preview.validRows.length !== 1 ? "s" : ""}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── Importing overlay with progress bar ── */}
      {stage === "importing" && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(255,255,255,0.9)", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", zIndex: 10000, padding: 16 }}>
          <div style={{ width: 44, height: 44, border: "4px solid #e3f2fd", borderTopColor: "#1565C0", borderRadius: "50%", animation: "spin 0.8s linear infinite", marginBottom: 16 }} />
          <style>{`@keyframes spin { to { transform: rotate(360deg); } }`}</style>
          <div style={{ fontFamily: FONT, fontSize: 15, color: "#1565C0", fontWeight: "bold", marginBottom: 10 }}>
            Importing {progress.done} of {progress.total}...
          </div>
          <div style={{ width: 260, height: 10, background: "#e3f2fd", borderRadius: 6, overflow: "hidden" }}>
            <div style={{ width: `${progress.total ? (progress.done / progress.total) * 100 : 0}%`, height: "100%", background: "#1565C0", transition: "width 0.2s" }} />
          </div>
        </div>
      )}

      {/* ── Final import report ── */}
      {stage === "result" && report && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 9999, padding: 16 }} onClick={closeAll}>
          <div style={{ background: "white", borderRadius: 14, padding: "28px 26px", maxWidth: 420, width: "100%", boxShadow: "0 8px 32px rgba(0,0,0,0.25)", textAlign: "center" }} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 36, marginBottom: 10 }}>{report.imported > 0 ? "✅" : "⚠️"}</div>
            <h3 style={{ margin: "0 0 12px", color: "#1565C0", fontSize: 16 }}>Import Complete — {moduleTitle}</h3>
            <div style={{ textAlign: "left", fontSize: 13, color: "#444", background: "#f7f9fc", borderRadius: 8, padding: "12px 16px", lineHeight: 1.9 }}>
              <div>Total rows in file: <strong>{report.totalRows}</strong></div>
              <div style={{ color: "#2e7d32" }}>✅ Successfully imported: <strong>{report.imported}</strong></div>
              {report.importedWithWarnings > 0 && <div style={{ color: "#f57f17" }}>ℹ️ Imported with empty/unrecognized values: <strong>{report.importedWithWarnings}</strong></div>}
              <div style={{ color: "#e65100" }}>🔁 Skipped duplicates: <strong>{report.skippedDuplicates}</strong></div>
              {report.errors.length > 0 && <div style={{ color: "#c62828" }}>⚠️ Write errors: <strong>{report.errors.length}</strong></div>}
            </div>
            {report.errors.length > 0 && (
              <div style={{ maxHeight: 100, overflowY: "auto", textAlign: "left", background: "#fff5f5", borderRadius: 6, padding: "6px 10px", marginTop: 8 }}>
                {report.errors.map((e, i) => <div key={i} style={{ fontSize: 11, color: "#b71c1c", padding: "2px 0" }}>{e}</div>)}
              </div>
            )}
            <button onClick={closeAll} style={{ ...btnPrimary, marginTop: 16, width: "100%" }}>Close</button>
          </div>
        </div>
      )}
    </>
  );
}
