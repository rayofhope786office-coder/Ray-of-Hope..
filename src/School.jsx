// School — students, attendance and the school's own books.
// This department has its OWN file (and its own data collections), so a problem elsewhere
// cannot touch it and a problem here cannot touch the rest of the app.
// App.jsx passes in the shared helpers as `ui`.
import { useState, useEffect, lazy } from "react";
import { EDU_DEPTS, stitchTotal, stitchPaid } from "./edu-core.js";

export default function build(ui) {
  const { PageHeader, useConfirm, usePrint, canEditData, isAdminRole, btnSec, btnPrimary, btnSm, inp, lbl, th, td, badge, Empty, PickerInput, today, fmtDate, fmtMonth, fmtDateTime, fmt, toNum, r2, tableHTML, downloadCSV, formatCnic, shiftISO, dayDiff, useCrop, compressImage, HowTo, phoneKey: samePhone, cnicKey } = ui;
  const DEPT = { ...EDU_DEPTS.find((d) => d.name === "School"), expCats: ["Books & stationery", "Teacher stipend", "Rent & utilities", "Uniforms", "Events & prizes", "Repairs", "Other"], incCats: ["Donation / grant", "Other income"], example: "e.g. 40 notebooks for Class 3" };
  const C = DEPT.cols;
  // The School calendar is the shared Calendar page limited to School events. It loads only when its tab is
  // opened, inside its own safety boundary, so a problem there cannot stop the rest of this page.
  const SchoolCalendar = lazy(() => import("./Calendar.jsx").then((m) => ({ default: m.default(ui).CalendarPage })));

  const EDU_MARK = { P: ["Present", "#2e7d32"], A: ["Absent", "#c62828"], L: ["Leave", "#ef6c00"] };
  const EDU_STATUS = ["Active", "Completed", "Left"];
  const eduNum = (r) => { const m = String(r || "").match(/(\d+)\s*$/); return m ? parseInt(m[1], 10) : 0; };

  function EduStudents({ dept, mine, classOptions, crud, canEdit, card, confirm, showPreview }) {
    const blank = () => ({ id: "", name: "", fatherName: "", gender: "Male", phone: "", cnic: "", address: "", cls: "", admissionDate: today(), status: "Active", notes: "", guardianCnic: "", photo: "" });
    const [form, setForm] = useState(blank());
    const crop = useCrop();
    const [editing, setEditing] = useState(null);
    const [saving, setSaving] = useState(false);
    const [q, setQ] = useState(""); const [fCls, setFCls] = useState(""); const [fSt, setFSt] = useState("Active");
    const pickPhoto = async (file) => {
      if (!file) return;
      const f = await crop(file, { aspect: 1, title: "Crop the student's photo" });
      if (!f) return;
      try { const data = await compressImage(f, 500, 0.8); setForm((x) => ({ ...x, photo: data })); }
      catch (e) { confirm("Could not process this image. Please try a different photo.", null); }
    };
    const nextReg = () => `${dept.code}-${Math.max(0, ...mine.map((s) => eduNum(s.regNo))) + 1}`;
    const save = async () => {
      if (saving) return;
      if (!form.name.trim()) return confirm("Write the student's name first.", null);
      if (!form.cls.trim()) return confirm(`Choose or type the ${dept.name === "School" ? "class" : "course"}.`, null);
      setSaving(true);
      try {
        const { id, ...rest } = form;
        await crud[C.students].save({ ...rest, name: form.name.trim(), dept: dept.name, regNo: editing ? (form.regNo || nextReg()) : nextReg(), id: editing || undefined });
        setForm(blank()); setEditing(null);
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const edit = (s) => { setForm({ ...blank(), ...s }); setEditing(s.id); window.scrollTo(0, 0); };
    const del = (s) => confirm(`Delete ${s.name}? Their old attendance marks stay in the monthly reports of past days only if you keep the student; deleting removes them from the lists.`, () => crud[C.students].remove(s.id), true);
    const ql = q.trim().toLowerCase();
    const shown = mine.filter((s) => (!fCls || s.cls === fCls) && (!fSt || (s.status || "Active") === fSt) && (!ql || [s.name, s.fatherName, s.phone, s.regNo, s.cnic].some((v) => String(v || "").toLowerCase().includes(ql))))
      .sort((a, b) => (a.cls || "").localeCompare(b.cls || "", undefined, { numeric: true }) || (a.name || "").localeCompare(b.name || ""));
    const male = mine.filter((s) => (s.status || "Active") === "Active" && s.gender === "Male").length;
    const female = mine.filter((s) => (s.status || "Active") === "Active" && s.gender === "Female").length;
    const clsLabel = dept.name === "School" ? "Class" : "Course";
    // gentle warnings while typing (they never block saving)
    const warn = (() => {
      const w = [], other = mine.filter((x) => x.id !== editing), ck = cnicKey(form.cnic), pk = samePhone(form.phone);
      const byCnic = ck && other.find((x) => cnicKey(x.cnic) === ck);
      if (byCnic) w.push({ bad: true, t: `This B-form / CNIC is already registered for ${byCnic.name} (${byCnic.regNo}).` });
      const nm = form.name.trim().toLowerCase(), fn = (form.fatherName || "").trim().toLowerCase();
      const same = nm && fn && other.find((x) => (x.name || "").trim().toLowerCase() === nm && (x.fatherName || "").trim().toLowerCase() === fn);
      if (same) w.push({ bad: true, t: `A student with the same name and father name is already here: ${same.regNo} (${same.cls || "no class"}). Is this the same child?` });
      const sh = pk ? other.filter((x) => samePhone(x.phone) === pk) : [];
      if (sh.length) w.push({ bad: false, t: `Same phone as ${sh.map((x) => x.name).join(", ")} — fine for brothers and sisters.` });
      return w;
    })();
    const printIt = () => showPreview(tableHTML(`${dept.name} — Students`, ["Reg No", "Name", "Father name", clsLabel, "Phone", "Admission date", "Status"], shown.map((s) => [s.regNo || "", s.name, s.fatherName || "", s.cls || "", s.phone || "", s.admissionDate ? fmtDate(s.admissionDate) : "", s.status || "Active"])));
    const csv = () => downloadCSV([["Reg No", "Name", "Father name", "Gender", clsLabel, "Phone", "CNIC / B-form", "Address", "Admission date", "Status", "Notes", "Guardian CNIC"], ...shown.map((s) => [s.regNo, s.name, s.fatherName, s.gender, s.cls, s.phone, s.cnic, s.address, s.admissionDate, s.status || "Active", s.notes, s.guardianCnic])], `${dept.name.replace(/\s+/g, "_")}_students_${today()}.csv`);
    return (
      <div>
        {canEdit && (
          <div style={card}>
            <div style={{ fontWeight: "bold", color: dept.color, marginBottom: 10 }}>{editing ? `Edit student ${form.regNo || ""}` : `New student — will get ${nextReg()}`}</div>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 10 }}>
              {form.photo ? <img src={form.photo} alt="Student" style={{ width: 64, height: 64, borderRadius: 10, objectFit: "cover", border: "1px solid #cfd8dc" }} /> : <div aria-hidden="true" style={{ width: 64, height: 64, borderRadius: 10, background: "#eceff1", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 26 }}>👤</div>}
              <div>
                <label style={{ ...btnSec, display: "inline-block", cursor: "pointer", margin: 0 }}>📷 {form.photo ? "Change photo" : "Add photo"}<input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => { pickPhoto(e.target.files && e.target.files[0]); e.target.value = ""; }} /></label>
                {form.photo && <button type="button" style={{ ...btnSm, marginLeft: 6 }} onClick={() => setForm({ ...form, photo: "" })}>Remove</button>}
              </div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(200px,1fr))", gap: "0 12px" }}>
              <div><label style={lbl}>Student name *</label><input style={inp} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} /></div>
              <div><label style={lbl}>Father / guardian name</label><input style={inp} value={form.fatherName} onChange={(e) => setForm({ ...form, fatherName: e.target.value })} /></div>
              <div><label style={lbl}>Gender</label><select style={inp} value={form.gender} onChange={(e) => setForm({ ...form, gender: e.target.value })}><option>Male</option><option>Female</option></select></div>
              <div><label style={lbl}>{clsLabel} *</label><input style={inp} list="edu-cls" value={form.cls} onChange={(e) => setForm({ ...form, cls: e.target.value })} placeholder={`Choose or type a ${clsLabel.toLowerCase()}`} /><datalist id="edu-cls">{classOptions.map((c) => <option key={c} value={c} />)}</datalist></div>
              <div><label style={lbl}>Phone</label><input style={inp} value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} placeholder="0300-1234567" /></div>
              <div><label style={lbl}>B-form / CNIC</label><input style={inp} value={form.cnic} onChange={(e) => setForm({ ...form, cnic: formatCnic(e.target.value) })} placeholder="35202-1234567-1" /></div>
              <div><label style={lbl}>Guardian CNIC</label><input style={inp} value={form.guardianCnic} onChange={(e) => setForm({ ...form, guardianCnic: formatCnic(e.target.value) })} placeholder="35202-1234567-1" /></div>
              <div><label style={lbl}>Admission date</label><PickerInput type="date" style={inp} value={form.admissionDate} onChange={(e) => setForm({ ...form, admissionDate: e.target.value })} /></div>
              <div><label style={lbl}>Status</label><select style={inp} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>{EDU_STATUS.map((x) => <option key={x}>{x}</option>)}</select></div>
            </div>
            <label style={lbl}>Address</label><input style={inp} value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} />
            <label style={lbl}>Notes</label><input style={inp} value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} placeholder="Anything useful (optional)" />
            {warn.map((x, i) => <div key={i} role="status" style={{ margin: "8px 0", padding: "7px 10px", borderRadius: 8, fontSize: 12.5, background: x.bad ? "#fff3e0" : "#e3f2fd", color: x.bad ? "#e65100" : "#0d47a1", border: "1px solid " + (x.bad ? "#ffcc80" : "#bbdefb") }}>{x.bad ? "⚠️ " : "ℹ️ "}{x.t}</div>)}
            <div style={{ display: "flex", gap: 8 }}>
              <button style={{ ...btnPrimary, background: dept.color }} onClick={save} disabled={saving}>{saving ? "Saving…" : editing ? "Update student" : "➕ Add student"}</button>
              {editing && <button style={btnSec} onClick={() => { setForm(blank()); setEditing(null); }}>Cancel</button>}
            </div>
          </div>
        )}
        <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <input style={{ ...inp, margin: 0, flex: "1 1 200px" }} placeholder="Search name, father, phone, reg no…" value={q} onChange={(e) => setQ(e.target.value)} aria-label="Search students" />
          <select style={{ ...inp, margin: 0, width: 170 }} value={fCls} onChange={(e) => setFCls(e.target.value)} aria-label={clsLabel}><option value="">All {clsLabel.toLowerCase()}es</option>{classOptions.map((c) => <option key={c}>{c}</option>)}</select>
          <select style={{ ...inp, margin: 0, width: 140 }} value={fSt} onChange={(e) => setFSt(e.target.value)} aria-label="Status"><option value="">All status</option>{EDU_STATUS.map((x) => <option key={x}>{x}</option>)}</select>
          <button style={btnSec} onClick={printIt}>🖨 Print</button><button style={btnSec} onClick={csv}>⬇ CSV</button>
          <div style={{ fontSize: 12.5, color: "#546e7a", width: "100%" }}>Showing <b>{shown.length}</b> · Active boys <b>{male}</b> · Active girls <b>{female}</b></div>
        </div>
        <div style={{ ...card, padding: 0, overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead><tr>{["Reg No", "Name", "Father name", clsLabel, "Phone", "Admission date", "Status", ""].map((h, i) => <th key={i} style={th}>{h}</th>)}</tr></thead>
            <tbody>
              {shown.map((s) => (
                <tr key={s.id} style={{ borderBottom: "1px solid #eee" }}>
                  <td style={td}><b>{s.regNo || "—"}</b></td>
                  <td style={td}>{s.photo && <img src={s.photo} alt="" style={{ width: 28, height: 28, borderRadius: "50%", objectFit: "cover", verticalAlign: "middle", marginRight: 6 }} />}{s.name}</td>
                  <td style={td}>{s.fatherName || "—"}</td>
                  <td style={td}>{s.cls || "—"}</td>
                  <td style={td}>{s.phone ? <a href={"tel:" + s.phone} style={{ color: "#1565C0" }}>{s.phone}</a> : "—"}</td>
                  <td style={td}>{s.admissionDate ? fmtDate(s.admissionDate) : "—"}</td>
                  <td style={td}><span style={{ ...badge, background: (s.status || "Active") === "Active" ? "#e8f5e9" : "#eee", color: (s.status || "Active") === "Active" ? "#2e7d32" : "#666" }}>{s.status || "Active"}</span></td>
                  <td style={td}>{canEdit && <><button style={btnSm} onClick={() => edit(s)}>Edit</button><button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => del(s)}>Delete</button></>}</td>
                </tr>
              ))}
              {!shown.length && <tr><td colSpan={8} style={{ padding: 0 }}><Empty text="No students found" hint={canEdit ? "Add the first student with the form above." : ""} icon="👩‍🎓" /></td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  function EduAttendance({ dept, mine, attendance, classOptions, crud, canEdit, card, user }) {
    const [date, setDate] = useState(today());
    const [fCls, setFCls] = useState("");
    const [draft, setDraft] = useState({});
    const [dirty, setDirty] = useState(false);
    const [saving, setSaving] = useState(false);
    const recId = `${dept.slug}_${date}`;
    const record = attendance.find((a) => a.id === recId);
    useEffect(() => { if (!dirty) setDraft((record && record.marks) || {}); }, [record, date, dirty]);
    const list = mine.filter((s) => (s.status || "Active") === "Active" && (!fCls || s.cls === fCls))
      .sort((a, b) => (a.cls || "").localeCompare(b.cls || "", undefined, { numeric: true }) || (a.name || "").localeCompare(b.name || ""));
    const mark = (id, v) => { if (!canEdit) return; setDraft((d) => ({ ...d, [id]: v })); setDirty(true); };
    const allPresent = () => { if (!canEdit) return; setDraft((d) => { const n = { ...d }; list.forEach((s) => { if (!n[s.id]) n[s.id] = "P"; }); return n; }); setDirty(true); };
    const changeDate = (v) => { if (!v) return; setDirty(false); setDate(v); };
    const save = async () => {
      if (saving || !canEdit) return;
      setSaving(true);
      try {
        await crud[C.attendance].save({ id: recId, dept: dept.name, date, marks: draft, takenBy: (user && (user.displayName || user.email)) || "", updatedAt: new Date().toISOString() });
        setDirty(false);
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const cnt = { P: 0, A: 0, L: 0, none: 0 };
    list.forEach((s) => { const v = draft[s.id]; if (v === "P" || v === "A" || v === "L") cnt[v]++; else cnt.none++; });
    const shift = (n) => changeDate(shiftISO(date, n));
    return (
      <div>
        <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <button style={btnSec} onClick={() => shift(-1)} aria-label="Previous day">‹</button>
          <PickerInput type="date" style={{ ...inp, margin: 0, width: 150 }} value={date} onChange={(e) => changeDate(e.target.value)} />
          <button style={btnSec} onClick={() => shift(1)} aria-label="Next day">›</button>
          {date !== today() && <button style={btnSec} onClick={() => changeDate(today())}>Today</button>}
          <select style={{ ...inp, margin: 0, width: 170 }} value={fCls} onChange={(e) => setFCls(e.target.value)} aria-label="Class or course"><option value="">All {dept.name === "School" ? "classes" : "courses"}</option>{classOptions.map((c) => <option key={c}>{c}</option>)}</select>
          <div style={{ marginLeft: "auto", fontSize: 13 }}>
            <span style={{ color: EDU_MARK.P[1] }}><b>{cnt.P}</b> present</span> · <span style={{ color: EDU_MARK.A[1] }}><b>{cnt.A}</b> absent</span> · <span style={{ color: EDU_MARK.L[1] }}><b>{cnt.L}</b> leave</span> · <span style={{ color: "#78909c" }}><b>{cnt.none}</b> not marked</span>
          </div>
        </div>
        {record && !dirty && <div style={{ fontSize: 12, color: "#546e7a", margin: "-6px 0 10px" }}>Saved{record.takenBy ? " by " + record.takenBy : ""}{record.updatedAt ? " · " + fmtDateTime(record.updatedAt) : ""}</div>}
        {dirty && <div style={{ fontSize: 12.5, color: "#e65100", margin: "-6px 0 10px", fontWeight: 600 }}>You have unsaved changes — press “Save attendance”.</div>}
        <div style={{ ...card, padding: 0 }}>
          {list.map((s) => {
            const v = draft[s.id];
            return (
              <div key={s.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 14px", borderBottom: "1px solid #eee", flexWrap: "wrap" }}>
                <div style={{ flex: "1 1 180px", minWidth: 150 }}>
                  <div style={{ fontWeight: 600 }}>{s.name}</div>
                  <div style={{ fontSize: 11.5, color: "#78909c" }}>{s.regNo} · {s.cls}{s.fatherName ? " · s/o " + s.fatherName : ""}</div>
                </div>
                <div style={{ display: "flex", gap: 6 }} role="group" aria-label={"Attendance of " + s.name}>
                  {["P", "A", "L"].map((k) => {
                    const on = v === k;
                    return <button key={k} disabled={!canEdit} aria-pressed={on} onClick={() => mark(s.id, k)} style={{ ...btnSec, minWidth: 82, background: on ? EDU_MARK[k][1] : "#fff", color: on ? "#fff" : EDU_MARK[k][1], borderColor: EDU_MARK[k][1], opacity: canEdit ? 1 : 0.6 }}>{EDU_MARK[k][0]}</button>;
                  })}
                </div>
              </div>
            );
          })}
          {!list.length && <Empty text="No active students" hint="Add students in the Students tab first." icon="👩‍🎓" />}
        </div>
        {canEdit && list.length > 0 && (
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <button style={{ ...btnPrimary, background: dept.color }} onClick={save} disabled={saving}>{saving ? "Saving…" : "💾 Save attendance"}</button>
            <button style={btnSec} onClick={allPresent}>Mark all present</button>
          </div>
        )}
      </div>
    );
  }

  function EduReport({ dept, mine, attendance, classOptions, card, showPreview }) {
    const [month, setMonth] = useState(today().slice(0, 7));
    const [fCls, setFCls] = useState("");
    const recs = attendance.filter((a) => a.dept === dept.name && String(a.date || "").startsWith(month));
    const rows = mine.filter((s) => !fCls || s.cls === fCls)
      .sort((a, b) => (a.cls || "").localeCompare(b.cls || "", undefined, { numeric: true }) || (a.name || "").localeCompare(b.name || ""))
      .map((s) => {
        let P = 0, A = 0, L = 0;
        recs.forEach((r) => { const v = r.marks && r.marks[s.id]; if (v === "P") P++; else if (v === "A") A++; else if (v === "L") L++; });
        const tot = P + A + L;
        return { s, P, A, L, tot, pct: tot ? Math.round((P / tot) * 100) : null };
      }).filter((r) => r.tot > 0 || (r.s.status || "Active") === "Active");
    const clsLabel = dept.name === "School" ? "Class" : "Course";
    const head = ["Reg No", "Name", clsLabel, "Present", "Absent", "Leave", "Days marked", "Attendance %"];
    const data = rows.map((r) => [r.s.regNo || "", r.s.name, r.s.cls || "", r.P, r.A, r.L, r.tot, r.pct == null ? "—" : r.pct + "%"]);
    const title = `${dept.name} — Attendance ${fmtMonth(month + "-01")}`;
    return (
      <div>
        <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <input type="month" style={{ ...inp, margin: 0, width: 170 }} value={month} onChange={(e) => e.target.value && setMonth(e.target.value)} aria-label="Month" />
          <select style={{ ...inp, margin: 0, width: 170 }} value={fCls} onChange={(e) => setFCls(e.target.value)} aria-label={clsLabel}><option value="">All {dept.name === "School" ? "classes" : "courses"}</option>{classOptions.map((c) => <option key={c}>{c}</option>)}</select>
          <button style={btnSec} onClick={() => showPreview(tableHTML(title, head, data))}>🖨 Print</button>
          <button style={btnSec} onClick={() => downloadCSV([head, ...data], `${dept.name.replace(/\s+/g, "_")}_attendance_${month}.csv`)}>⬇ CSV</button>
          <div style={{ fontSize: 12.5, color: "#546e7a", width: "100%" }}>Attendance was taken on <b>{recs.length}</b> day{recs.length !== 1 ? "s" : ""} this month.</div>
        </div>
        <div style={{ ...card, padding: 0, overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead><tr>{head.map((h) => <th key={h} style={th}>{h}</th>)}</tr></thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.s.id} style={{ borderBottom: "1px solid #eee" }}>
                  <td style={td}>{r.s.regNo}</td><td style={td}>{r.s.name}</td><td style={td}>{r.s.cls}</td>
                  <td style={{ ...td, color: EDU_MARK.P[1], fontWeight: 600 }}>{r.P}</td>
                  <td style={{ ...td, color: EDU_MARK.A[1], fontWeight: 600 }}>{r.A}</td>
                  <td style={{ ...td, color: EDU_MARK.L[1], fontWeight: 600 }}>{r.L}</td>
                  <td style={td}>{r.tot}</td>
                  <td style={{ ...td, fontWeight: 700, color: r.pct == null ? "#78909c" : r.pct >= 75 ? "#2e7d32" : "#c62828" }}>{r.pct == null ? "—" : r.pct + "%"}</td>
                </tr>
              ))}
              {!rows.length && <tr><td colSpan={8} style={{ padding: 0 }}><Empty text="No students to report" icon="📊" /></td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    );
  }



  const _unusedCats = ["Fabric", "Thread & accessories", "Machine & repair", "Stipend / salaries", "Rent & utilities", "Transport", "Other"];
    const phoneKey = (p) => { const d = String(p || "").replace(/\D/g, ""); return d.length >= 7 ? d.slice(-10) : ""; };
  const money = (n) => toNum(n).toLocaleString("en-PK", { maximumFractionDigits: 2 });

  function DeptLedger({ orders, entries, hasOrders, crud, canEdit, card, confirm, showPreview, user }) {
    const blank = () => ({ id: "", type: "Expense", date: today(), category: DEPT.expCats[0], description: "", amount: "" });
    const [form, setForm] = useState(blank());
    const [editing, setEditing] = useState(null);
    const [saving, setSaving] = useState(false);
    const [view, setView] = useState("cash");
    const [mode, setMode] = useState("month");
    const [ym, setYm] = useState(today().slice(0, 7));
    const [yr, setYr] = useState(today().slice(0, 4));
    const [q, setQ] = useState("");
    const live = orders.filter((o) => o.status !== "Cancelled");

    // every line in the books: payments received on orders, plus the centre's own entries
    const all = [];
    live.forEach((o) => (o.payments || []).forEach((p, i) => all.push({ key: `p${o.id}_${i}`, date: p.date || o.date || "", part: `Payment — ${o.customer}`, ref: `${o.kind === "Sale" ? "Sale" : "Order"} ${o.orderNo}${p.note ? " (" + p.note + ")" : ""}`, cr: toNum(p.amount), dr: 0, created: "" })));
    entries.forEach((x) => { const inc = x.type !== "Expense"; all.push({ key: x.id, date: x.date || "", part: `${x.category || x.type}${x.description ? " — " + x.description : ""}`, ref: x.type, cr: inc ? toNum(x.amount) : 0, dr: inc ? 0 : toNum(x.amount), entry: x, created: x.createdAt || "" }); });
    all.sort((a, b) => String(a.date).localeCompare(String(b.date)) || String(a.created).localeCompare(String(b.created)));

    const start = mode === "month" ? `${ym}-01` : mode === "year" ? `${yr}-01-01` : "0000-00-00";
    const end = mode === "month" ? `${ym}-31` : mode === "year" ? `${yr}-12-31` : "9999-99-99";
    const opening = r2(all.filter((l) => l.date < start).reduce((a, l) => a + l.cr - l.dr, 0));
    let run = opening;
    const rows = all.filter((l) => l.date >= start && l.date <= end).map((l) => { run = r2(run + l.cr - l.dr); return { ...l, bal: run }; });
    const totCr = r2(rows.reduce((a, l) => a + l.cr, 0)), totDr = r2(rows.reduce((a, l) => a + l.dr, 0));
    const periodName = mode === "month" ? fmtMonth(ym) : mode === "year" ? yr : "All time";

    const save = async () => {
      if (saving) return;
      if (!/^\d{4}-\d{2}-\d{2}$/.test(form.date || "")) return confirm("Choose the date.", null);
      if (!(toNum(form.amount) > 0)) return confirm("Enter the amount.", null);
      setSaving(true);
      try {
        const { id, ...rest } = form;
        await crud[C.ledger].save({ ...rest, category: form.type === "Opening balance" ? "Opening balance" : form.category, amount: toNum(form.amount), description: form.description.trim(), id: editing || undefined, by: (user && (user.displayName || user.email)) || "" });
        setForm({ ...blank(), type: form.type, category: form.type === "Expense" ? DEPT.expCats[0] : DEPT.incCats[0] }); setEditing(null);
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const edit = (x) => { setForm({ ...blank(), ...x, amount: String(x.amount ?? "") }); setEditing(x.id); window.scrollTo(0, 0); };
    const del = (x) => confirm(`Delete this entry (${x.category || x.type}, ${money(x.amount)})?`, () => crud[C.ledger].remove(x.id), true);
    const typeChange = (type) => setForm({ ...form, type, category: type === "Expense" ? DEPT.expCats[0] : type === "Income" ? DEPT.incCats[0] : "Opening balance" });

    // customer ledger
    const custMap = {};
    live.forEach((o) => {
      const k = phoneKey(o.phone) || String(o.customer || "").trim().toLowerCase();
      const c = custMap[k] || (custMap[k] = { name: o.customer, phone: o.phone || "", n: 0, billed: 0, paid: 0, last: "" });
      c.n++; c.billed = r2(c.billed + stitchTotal(o)); c.paid = r2(c.paid + stitchPaid(o)); if ((o.date || "") > c.last) { c.last = o.date || ""; if (o.phone) c.phone = o.phone; }
    });
    const ql = q.trim().toLowerCase();
    const custs = Object.values(custMap).filter((c) => !ql || `${c.name} ${c.phone}`.toLowerCase().includes(ql)).sort((a, b) => (b.billed - b.paid) - (a.billed - a.paid) || String(a.name).localeCompare(String(b.name)));
    const dueTot = r2(custs.reduce((a, c) => a + Math.max(0, c.billed - c.paid), 0));

    // monthly summary for the chosen year
    const mrows = [];
    let carry = r2(all.filter((l) => l.date < `${yr}-01-01`).reduce((a, l) => a + l.cr - l.dr, 0));
    const yrOpening = carry;
    for (let m = 1; m <= 12; m++) {
      const pre = `${yr}-${String(m).padStart(2, "0")}`;
      const billed = r2(live.filter((o) => String(o.date || "").startsWith(pre)).reduce((a, o) => a + stitchTotal(o), 0));
      const inM = all.filter((l) => String(l.date).startsWith(pre));
      const recv = r2(inM.filter((l) => !l.entry).reduce((a, l) => a + l.cr, 0));
      const other = r2(inM.filter((l) => l.entry).reduce((a, l) => a + l.cr, 0));
      const spent = r2(inM.reduce((a, l) => a + l.dr, 0));
      carry = r2(carry + recv + other - spent);
      mrows.push({ label: fmtMonth(pre), billed, recv, other, spent, net: r2(recv + other - spent), bal: carry, any: billed || recv || other || spent });
    }
    const yTot = (k) => r2(mrows.reduce((a, r) => a + r[k], 0));

    const printCash = () => showPreview(tableHTML(`${DEPT.name} — Cash ledger — ${periodName}`, ["Date", "Particulars", "Ref", "Received (Rs.)", "Spent (Rs.)", "Balance (Rs.)"],
      [["", "Opening balance", "", "", "", money(opening)], ...rows.map((l) => [l.date ? fmtDate(l.date) : "", l.part, l.ref, l.cr ? money(l.cr) : "", l.dr ? money(l.dr) : "", money(l.bal)])], ["", "Total / closing balance", "", money(totCr), money(totDr), money(run)]));
    const csvCash = () => downloadCSV([["Date", "Particulars", "Ref", "Received", "Spent", "Balance"], ["", "Opening balance", "", "", "", opening], ...rows.map((l) => [l.date, l.part, l.ref, l.cr || "", l.dr || "", l.bal])], `${DEPT.slug}_cash_ledger_${mode === "month" ? ym : mode === "year" ? yr : "all"}.csv`);
    const printCust = () => showPreview(tableHTML(`${DEPT.name} — Customer ledger`, ["Customer", "Phone", "Orders", "Billed (Rs.)", "Paid (Rs.)", "Balance due (Rs.)", "Last order"], custs.map((c) => [c.name, c.phone, c.n, money(c.billed), money(c.paid), money(Math.max(0, c.billed - c.paid)), c.last ? fmtDate(c.last) : ""]), ["Total", "", "", money(custs.reduce((a, c) => a + c.billed, 0)), money(custs.reduce((a, c) => a + c.paid, 0)), money(dueTot), ""]));
    const csvCust = () => downloadCSV([["Customer", "Phone", "Orders", "Billed", "Paid", "Balance due", "Last order"], ...custs.map((c) => [c.name, c.phone, c.n, c.billed, c.paid, Math.max(0, r2(c.billed - c.paid)), c.last])], `${DEPT.slug}_customer_ledger.csv`);
    const printMonths = () => showPreview(tableHTML(`${DEPT.name} — Monthly summary ${yr}`, ["Month", "Orders billed", "Received on orders", "Other income", "Expenses", "Net", "Balance"], [["Opening balance", "", "", "", "", "", money(yrOpening)], ...mrows.filter((r) => r.any).map((r) => [r.label, money(r.billed), money(r.recv), money(r.other), money(r.spent), money(r.net), money(r.bal)])], ["Total", money(yTot("billed")), money(yTot("recv")), money(yTot("other")), money(yTot("spent")), money(yTot("net")), money(carry)]));
    const csvMonths = () => downloadCSV([["Month", "Orders billed", "Received on orders", "Other income", "Expenses", "Net", "Balance"], ["Opening balance", "", "", "", "", "", yrOpening], ...mrows.filter((r) => r.any).map((r) => [r.label, r.billed, r.recv, r.other, r.spent, r.net, r.bal])], `${DEPT.slug}_monthly_${yr}.csv`);

    const pill = (id, l) => <button role="tab" aria-selected={view === id} onClick={() => setView(id)} style={{ ...btnSec, background: view === id ? "#6a1b9a" : "#fff", color: view === id ? "#fff" : "#6a1b9a", borderColor: "#6a1b9a" }}>{l}</button>;
    const tdn = { ...td, textAlign: "right", fontVariantNumeric: "tabular-nums" };
    const years = [...new Set([today().slice(0, 4), ...all.map((l) => String(l.date).slice(0, 4)).filter((y) => /^\d{4}$/.test(y))])].sort().reverse();
    return (
      <div>
        {canEdit && (
          <div style={card}>
            <div style={{ fontWeight: "bold", color: "#6a1b9a", marginBottom: 4 }}>{editing ? "Edit entry" : "Add to the centre's books"}</div>
            <div style={{ fontSize: 11.5, color: "#78909c", marginBottom: 10 }}>{hasOrders ? "Payments received on orders and sales are added to the ledger automatically. " : ""}Here you add what the centre spends (fabric, thread, stipends…) or receives otherwise.</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: "0 12px" }}>
              <div><label style={lbl}>Type</label><select style={inp} value={form.type} onChange={(e) => typeChange(e.target.value)}><option>Expense</option><option>Income</option><option>Opening balance</option></select></div>
              <div><label style={lbl}>Date</label><PickerInput type="date" style={inp} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></div>
              {form.type !== "Opening balance" && <div><label style={lbl}>Category</label><select style={inp} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>{(form.type === "Expense" ? DEPT.expCats : DEPT.incCats).map((c) => <option key={c}>{c}</option>)}</select></div>}
              <div><label style={lbl}>Amount (Rs.) *</label><input style={inp} type="number" min="0" value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} /></div>
            </div>
            <label style={lbl}>Details</label>
            <input style={inp} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} placeholder={DEPT.example} onKeyDown={(e) => { if (e.key === "Enter") save(); }} />
            <div style={{ display: "flex", gap: 8 }}>
              <button style={{ ...btnPrimary, background: "#6a1b9a" }} onClick={save} disabled={saving}>{saving ? "Saving…" : editing ? "Update entry" : "➕ Add entry"}</button>
              {editing && <button style={btnSec} onClick={() => { setForm(blank()); setEditing(null); }}>Cancel</button>}
            </div>
          </div>
        )}
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14 }} role="tablist">{pill("cash", "📒 Cash ledger")}{hasOrders && pill("cust", "👤 Customer ledger")}{pill("months", "📅 Monthly summary")}</div>

        {view === "cash" && (<>
          <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
            <select style={{ ...inp, margin: 0, width: 130 }} value={mode} onChange={(e) => setMode(e.target.value)} aria-label="Period"><option value="month">Month</option><option value="year">Year</option><option value="all">All time</option></select>
            {mode === "month" && <input type="month" style={{ ...inp, margin: 0, width: 160 }} value={ym} onChange={(e) => e.target.value && setYm(e.target.value)} aria-label="Month" />}
            {mode === "year" && <select style={{ ...inp, margin: 0, width: 110 }} value={yr} onChange={(e) => setYr(e.target.value)} aria-label="Year">{years.map((y) => <option key={y}>{y}</option>)}</select>}
            <button style={btnSec} onClick={printCash}>🖨 Print</button><button style={btnSec} onClick={csvCash}>⬇ CSV</button>
            <div style={{ marginLeft: "auto", fontSize: 13 }}>Received <b style={{ color: "#2e7d32" }}>{money(totCr)}</b> · Spent <b style={{ color: "#c62828" }}>{money(totDr)}</b> · Closing balance <b style={{ color: run >= 0 ? "#1565C0" : "#c62828" }}>{money(run)}</b></div>
          </div>
          <div style={{ ...card, padding: 0, overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
              <thead><tr>{["Date", "Particulars", "Ref", "Received", "Spent", "Balance", ""].map((h, i) => <th key={i} style={{ ...th, textAlign: i >= 3 && i <= 5 ? "right" : undefined }}>{h}</th>)}</tr></thead>
              <tbody>
                <tr style={{ background: "#f3e5f5" }}><td style={td}></td><td style={{ ...td, fontWeight: 700 }}>Opening balance — {periodName}</td><td style={td}></td><td style={tdn}></td><td style={tdn}></td><td style={{ ...tdn, fontWeight: 700 }}>{money(opening)}</td><td style={td}></td></tr>
                {rows.map((l) => (
                  <tr key={l.key} style={{ borderBottom: "1px solid #eee" }}>
                    <td style={{ ...td, whiteSpace: "nowrap" }}>{l.date ? fmtDate(l.date) : "—"}</td>
                    <td style={td}>{l.part}</td>
                    <td style={{ ...td, color: "#78909c", fontSize: 11.5 }}>{l.ref}</td>
                    <td style={{ ...tdn, color: "#2e7d32" }}>{l.cr ? money(l.cr) : ""}</td>
                    <td style={{ ...tdn, color: "#c62828" }}>{l.dr ? money(l.dr) : ""}</td>
                    <td style={{ ...tdn, fontWeight: 700, color: l.bal < 0 ? "#c62828" : undefined }}>{money(l.bal)}</td>
                    <td style={{ ...td, whiteSpace: "nowrap" }}>{canEdit && l.entry && <><button style={btnSm} onClick={() => edit(l.entry)}>Edit</button><button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => del(l.entry)}>Delete</button></>}</td>
                  </tr>
                ))}
                {!rows.length && <tr><td colSpan={7} style={{ padding: 0 }}><Empty text="No entries in this period" hint="Payments on orders appear here by themselves. Add expenses above." icon="📒" /></td></tr>}
                {rows.length > 0 && <tr style={{ background: "#f3e5f5", fontWeight: 700 }}><td style={td}></td><td style={td}>Total · closing balance</td><td style={td}></td><td style={tdn}>{money(totCr)}</td><td style={tdn}>{money(totDr)}</td><td style={tdn}>{money(run)}</td><td style={td}></td></tr>}
              </tbody>
            </table>
          </div>
        </>)}

        {view === "cust" && (<>
          <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
            <input style={{ ...inp, margin: 0, flex: "1 1 200px" }} placeholder="Search customer or phone…" value={q} onChange={(e) => setQ(e.target.value)} aria-label="Search customers" />
            <button style={btnSec} onClick={printCust}>🖨 Print</button><button style={btnSec} onClick={csvCust}>⬇ CSV</button>
            <div style={{ fontSize: 13 }}>Total still to collect: <b style={{ color: "#c62828" }}>{money(dueTot)}</b></div>
          </div>
          <div style={{ ...card, padding: 0, overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
              <thead><tr>{["Customer", "Phone", "Orders", "Billed", "Paid", "Balance due", "Last order"].map((h, i) => <th key={h} style={{ ...th, textAlign: i >= 2 && i <= 5 ? "right" : undefined }}>{h}</th>)}</tr></thead>
              <tbody>
                {custs.map((c) => { const bal = r2(c.billed - c.paid); return (
                  <tr key={c.name + c.phone} style={{ borderBottom: "1px solid #eee" }}>
                    <td style={td}><b>{c.name}</b></td>
                    <td style={td}>{c.phone ? <a href={"tel:" + c.phone} style={{ color: "#1565C0" }}>{c.phone}</a> : "—"}</td>
                    <td style={tdn}>{c.n}</td><td style={tdn}>{money(c.billed)}</td><td style={{ ...tdn, color: "#2e7d32" }}>{money(c.paid)}</td>
                    <td style={{ ...tdn, fontWeight: 700, color: bal > 0 ? "#c62828" : "#2e7d32" }}>{bal > 0 ? money(bal) : "Clear"}</td>
                    <td style={td}>{c.last ? fmtDate(c.last) : "—"}</td>
                  </tr>); })}
                {!custs.length && <tr><td colSpan={7} style={{ padding: 0 }}><Empty text="No customers yet" hint="They appear here once you save orders." icon="👤" /></td></tr>}
              </tbody>
            </table>
          </div>
        </>)}

        {view === "months" && (<>
          <div style={{ ...card, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
            <select style={{ ...inp, margin: 0, width: 110 }} value={yr} onChange={(e) => setYr(e.target.value)} aria-label="Year">{years.map((y) => <option key={y}>{y}</option>)}</select>
            <button style={btnSec} onClick={printMonths}>🖨 Print</button><button style={btnSec} onClick={csvMonths}>⬇ CSV</button>
            <div style={{ marginLeft: "auto", fontSize: 13 }}>Brought forward <b>{money(yrOpening)}</b> · Closing balance <b style={{ color: carry >= 0 ? "#1565C0" : "#c62828" }}>{money(carry)}</b></div>
          </div>
          <div style={{ ...card, padding: 0, overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
              <thead><tr>{["Month", "Orders billed", "Received on orders", "Other income", "Expenses", "Net", "Balance"].map((h, i) => <th key={h} style={{ ...th, textAlign: i ? "right" : undefined }}>{h}</th>)}</tr></thead>
              <tbody>
                {mrows.filter((r) => r.any).map((r) => (
                  <tr key={r.label} style={{ borderBottom: "1px solid #eee" }}>
                    <td style={td}><b>{r.label}</b></td><td style={tdn}>{money(r.billed)}</td><td style={{ ...tdn, color: "#2e7d32" }}>{money(r.recv)}</td><td style={tdn}>{money(r.other)}</td>
                    <td style={{ ...tdn, color: "#c62828" }}>{money(r.spent)}</td><td style={{ ...tdn, fontWeight: 600, color: r.net < 0 ? "#c62828" : undefined }}>{money(r.net)}</td><td style={{ ...tdn, fontWeight: 700 }}>{money(r.bal)}</td>
                  </tr>
                ))}
                {!mrows.some((r) => r.any) && <tr><td colSpan={7} style={{ padding: 0 }}><Empty text={`Nothing recorded in ${yr}`} icon="📅" /></td></tr>}
                <tr style={{ background: "#f3e5f5", fontWeight: 700 }}><td style={td}>Total {yr}</td><td style={tdn}>{money(yTot("billed"))}</td><td style={tdn}>{money(yTot("recv"))}</td><td style={tdn}>{money(yTot("other"))}</td><td style={tdn}>{money(yTot("spent"))}</td><td style={tdn}>{money(yTot("net"))}</td><td style={tdn}>{money(carry)}</td></tr>
              </tbody>
            </table>
          </div>
        </>)}
      </div>
    );
  }


  function DeptPage({ eduData = {}, users = [], events = [], dailyTasks = [], crud, user, go }) {
    const confirm = useConfirm();
    const showPreview = usePrint();
    const canEdit = canEditData(user);
    const [tab, setTab] = useState("students");
    // Only an Admin, or someone whose login belongs to this department, may open it.
    if (!(isAdminRole(user) || (user && user.department === DEPT.name))) {
      return (
        <div>
          <PageHeader title={DEPT.icon + " " + DEPT.name} sub="Access restricted" />
          <div style={{ background: "#fff8e1", borderRadius: 12, padding: 16, fontSize: 13.5, lineHeight: 1.6 }}>This department can only be opened by an Admin or by its own in-charge login.</div>
        </div>
      );
    }
    const students = eduData[C.students] || [];
    const attendance = eduData[C.attendance] || [];
    const ledger = eduData[C.ledger] || [];
    const mine = students;
    const incharges = (users || []).filter((u) => u.department === DEPT.name && u.active !== false).map((u) => u.username || u.displayName || u.email).filter(Boolean);
    const classOptions = [...new Set([...DEPT.classes, ...mine.map((s) => s.cls).filter(Boolean)])];
    const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
    const tabBtn = (id, label) => <button role="tab" aria-selected={tab === id} onClick={() => setTab(id)} style={{ ...btnSec, background: tab === id ? DEPT.color : "#fff", color: tab === id ? "#fff" : DEPT.color, borderColor: DEPT.color }}>{label}</button>;
    return (
      <div>
        <PageHeader title={DEPT.icon + " " + DEPT.name} sub="Free education — students, attendance and the department's own books" />
        <HowTo id={"dept-" + DEPT.slug} lines={[
          "Students: add each student once (name, class or course, phone). Their registration number is made for you. A photo can be added and cropped.",
          "Attendance: pick the date, tap Present, Absent or Leave for each student, then press Save attendance. Mark all present does the rest in one tap.",
          "Monthly report: every student's attendance for a month. Print it or save it as CSV.",
          "Ledgers: write the department's expenses and income. The balance is worked out for you.",
          ...(DEPT.slug === "stitching" ? ["Production & Sales: record each order or sale with its garments, take an advance and later payments, and move it from Received to Delivered."] : []),
          ...(DEPT.slug === "school" ? ["Calendar: events added here also appear in the Admin's Daily Tasks and on the Dashboard."] : []),
          "Need repairs, supplies or something by a date? Send it to the Admin from the Requests page.",
        ]} />
        <div style={{ ...card, borderLeft: `5px solid ${DEPT.color}`, display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
          <div style={{ fontSize: 30 }}>{DEPT.icon}</div>
          <div style={{ flex: 1, minWidth: 200 }}>
            <div style={{ fontWeight: 700, fontSize: 17, color: DEPT.color }}>{DEPT.name}</div>
            <div style={{ fontSize: 12.5, color: "#546e7a" }}>In-charge: <b>{incharges.length ? incharges.join(", ") : "not assigned yet (set it on the Users page)"}</b></div>
          </div>
          <div style={{ fontSize: 13 }}><b>{mine.filter((s) => (s.status || "Active") === "Active").length}</b> active students · <b>{mine.length}</b> in total</div>
        </div>
        {!canEdit && <div style={{ ...card, background: "#fff8e1", fontSize: 13 }}>👁 Your account is a <b>Viewer</b>, so you can look but not add or change anything.</div>}
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14 }} role="tablist">
          {tabBtn("students", "👩‍🎓 Students")}{tabBtn("attendance", "✅ Attendance")}{tabBtn("report", "📊 Monthly report")}{tabBtn("calendar", "📆 Calendar")}{tabBtn("ledger", "📒 Ledgers")}
        </div>
        {tab === "students" && <EduStudents dept={DEPT} mine={mine} classOptions={classOptions} crud={crud} canEdit={canEdit} card={card} confirm={confirm} showPreview={showPreview} />}
        {tab === "attendance" && <EduAttendance dept={DEPT} mine={mine} attendance={attendance} classOptions={classOptions} crud={crud} canEdit={canEdit} card={card} user={user} />}
        {tab === "report" && <EduReport dept={DEPT} mine={mine} attendance={attendance} classOptions={classOptions} card={card} showPreview={showPreview} />}
        
        {tab === "calendar" && <ui.Section name="School calendar"><SchoolCalendar events={events} users={users} dailyTasks={dailyTasks} crud={crud} user={user} go={go} fixedDept="School" /></ui.Section>}
        {tab === "ledger" && <DeptLedger orders={[]} entries={ledger} hasOrders={false} crud={crud} canEdit={canEdit} card={card} confirm={confirm} showPreview={showPreview} user={user} />}
      </div>
    );
  }

  return { DeptPage };
}
