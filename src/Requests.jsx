// Requests — departments send what they need (building maintenance, supplies, things needed by a date)
// to the Admin, who approves, rejects, follows up and closes them.
// Kept in its own file and loaded only when the page is opened, so a problem here cannot stop the rest
// of the app. App.jsx passes in the shared helpers as `ui`.
import { useState } from "react";
import { EDU_DEPTS } from "./edu-core.js";

export const REQ_STATUS = {
  "Pending": { color: "#e65100", bg: "#fff3e0" },
  "Approved": { color: "#1565C0", bg: "#e3f2fd" },
  "In progress": { color: "#6a1b9a", bg: "#f3e5f5" },
  "Completed": { color: "#2e7d32", bg: "#e8f5e9" },
  "Rejected": { color: "#c62828", bg: "#ffebee" },
  "Cancelled": { color: "#546e7a", bg: "#eceff1" },
};
export const REQ_CATEGORIES = ["Building maintenance", "Repairs", "Furniture & equipment", "Supplies & stationery", "Computers / IT", "Sewing machines / material", "Staff / teacher", "Funds / payment", "Event arrangement", "Other"];
export const REQ_GENERAL = "Office / General";
export const reqTaskId = (id) => "rq_" + id;
export const newReqId = () => "rq" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
// still waiting on someone: needs a decision, or approved and not yet finished
export const reqOpen = (r) => ["Pending", "Approved", "In progress"].includes(r.status || "Pending");

export default function build(ui) {
  const { PageHeader, useConfirm, usePrint, canEditData, isAdminRole, btnSec, btnPrimary, btnSm, inp, lbl, th, td, badge, Empty, PickerInput, today, fmtDate, fmtDateTime, toNum, r2, tableHTML, downloadCSV, dayDiff, HowTo } = ui;
  const money = (n) => "Rs. " + Math.round(toNum(n)).toLocaleString("en-US");

  function RequestsPage({ requests = [], users = [], dailyTasks = [], crud, user, go }) {
    const confirm = useConfirm();
    const showPreview = usePrint();
    const t = today();
    const myDept = (!isAdminRole(user) && user && user.department) || "";   // a department login: its own requests only
    const canEdit = canEditData(user);
    const reviewer = !myDept && canEdit;                                    // Admin / Manager decide on requests
    const who = (user && (user.displayName || user.username || user.email)) || "";
    const deptNames = [REQ_GENERAL, ...EDU_DEPTS.map((d) => d.name)];
    const mine = myDept ? requests.filter((r) => r.dept === myDept) : requests;

    const blank = () => ({ id: "", title: "", details: "", category: REQ_CATEGORIES[0], dept: myDept || REQ_GENERAL, neededBy: "", priority: "Normal", estCost: "" });
    const [form, setForm] = useState(blank());
    const [editing, setEditing] = useState(null);
    const [showForm, setShowForm] = useState(false);
    const [saving, setSaving] = useState(false);
    const [fStatus, setFStatus] = useState("Open");
    const [fDept, setFDept] = useState("");
    const [q, setQ] = useState("");
    const [act, setAct] = useState(null);   // { r, status, note, cost, post } — Admin's answer being written

    const inCharge = (dept) => (users || []).filter((u) => u.department === dept && u.active !== false).map((u) => u.username || u.displayName || u.email).filter(Boolean)[0] || (dept + " staff");
    const taskDept = (r) => (r.dept === REQ_GENERAL ? "Office" : r.dept);

    // an approved request becomes a Daily Task for its date, and follows the request until it is finished
    const syncTask = async (r, status) => {
      try {
        const id = reqTaskId(r.id);
        const existing = (dailyTasks || []).find((x) => x.id === id);
        if (status === "Approved" || status === "In progress") {
          const doc = { id, title: "🛠 Request: " + r.title, details: [r.details || "", "(added automatically from request no. " + r.reqNo + ")"].filter(Boolean).join("\n"), dept: taskDept(r), inCharge: inCharge(r.dept), priority: r.priority === "Urgent" ? "Urgent" : "Normal", date: r.neededBy || t, source: "request", requestId: r.id };
          if (!existing) { doc.status = status === "In progress" ? "In Progress" : "Pending"; doc.assignedBy = "Requests"; }
          else if (existing.status !== "Done") doc.status = status === "In progress" ? "In Progress" : existing.status;
          await crud.dailytasks.save(doc);
        } else if (status === "Completed") {
          if (existing) await crud.dailytasks.save({ id, status: "Done", doneAt: new Date().toISOString(), doneBy: who || "Requests" });
        } else if (existing) await crud.dailytasks.remove(id);
      } catch (e) { /* the request itself is already saved */ }
    };

    const submit = async () => {
      if (!form.title.trim()) return confirm("Write what is needed first.", null);
      if (form.neededBy && !/^\d{4}-\d{2}-\d{2}$/.test(form.neededBy)) return confirm("Choose a valid date.", null);
      setSaving(true);
      try {
        const dept = myDept || form.dept || REQ_GENERAL;
        if (editing) {
          const { id, ...rest } = form;
          await crud.requests.save({ id: editing, ...rest, dept, title: form.title.trim(), estCost: form.estCost === "" ? "" : toNum(form.estCost) });
        } else {
          // numbered per department (SCH-1, ITC-2 …): a department login only sees its own requests,
          // so a single running number would repeat across departments
          const code = (EDU_DEPTS.find((d) => d.name === dept) || { code: "OFF" }).code;
          const seq = requests.filter((r) => r.dept === dept).reduce((m, r) => Math.max(m, toNum(r.seq || r.reqNo)), 0) + 1;
          await crud.requests.save({ id: newReqId(), seq, reqNo: `${code}-${seq}`, ...form, dept, title: form.title.trim(), estCost: form.estCost === "" ? "" : toNum(form.estCost), status: "Pending", requestedBy: who, requestedByUid: (user && (user.uid || user.id)) || "", createdAt: new Date().toISOString() });
        }
        setForm(blank()); setEditing(null); setShowForm(false);
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const edit = (r) => { setForm({ ...blank(), ...r, estCost: r.estCost === undefined ? "" : r.estCost }); setEditing(r.id); setShowForm(true); window.scrollTo && window.scrollTo(0, 0); };

    const setStatus = async (r, status, extra = {}) => {
      await crud.requests.save({ id: r.id, status, ...extra });
      await syncTask(r, status);
    };
    const startAct = (r, status) => setAct({ r, status, note: r.adminNote || "", cost: r.actualCost || r.estCost || "", post: false });
    const finishAct = async () => {
      if (!act) return;
      const { r, status, note, cost, post } = act;
      if (status === "Rejected" && !note.trim()) return confirm("Write a short reason so the department knows why.", null);
      setSaving(true);
      try {
        const extra = { adminNote: note.trim(), decidedBy: who, decidedAt: new Date().toISOString() };
        if (status === "Completed") { extra.completedAt = new Date().toISOString(); extra.actualCost = cost === "" ? "" : toNum(cost); }
        await setStatus(r, status, extra);
        // optionally record the real cost in that department's own cash ledger (once — the entry has a fixed id)
        if (status === "Completed" && post && toNum(cost) > 0) {
          const d = EDU_DEPTS.find((x) => x.name === r.dept);
          if (d && crud[d.cols.ledger]) await crud[d.cols.ledger].save({ id: "rq_" + r.id, type: "Expense", date: t, category: "Other", description: `Request no. ${r.reqNo}: ${r.title}`, amount: toNum(cost), by: who });
        }
        setAct(null);
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const cancel = (r) => confirm(`Cancel request no. ${r.reqNo}?`, () => setStatus(r, "Cancelled"), true);
    const del = (r) => confirm(`Delete request no. ${r.reqNo} (${r.title})? This cannot be undone.`, async () => { await crud.requests.remove(r.id); await syncTask(r, "Cancelled"); }, true);

    const left = (r) => (r.neededBy && reqOpen(r) ? dayDiff(t, r.neededBy) : null);
    const isOpenF = (r) => reqOpen(r);
    const shown = mine.filter((r) => {
      const s = r.status || "Pending";
      if (fStatus === "Open" ? !isOpenF(r) : fStatus !== "All" && s !== fStatus) return false;
      if (fDept && r.dept !== fDept) return false;
      if (q.trim()) { const k = q.trim().toLowerCase(); if (![r.title, r.details, r.category, r.dept, r.requestedBy, String(r.reqNo)].some((v) => String(v || "").toLowerCase().includes(k))) return false; }
      return true;
    }).sort((a, b) => {
      const oa = reqOpen(a) ? 0 : 1, ob = reqOpen(b) ? 0 : 1; if (oa !== ob) return oa - ob;
      const pa = (a.status || "Pending") === "Pending" ? 0 : 1, pb = (b.status || "Pending") === "Pending" ? 0 : 1; if (pa !== pb) return pa - pb;
      return String(a.neededBy || "9999").localeCompare(String(b.neededBy || "9999")) || toNum(b.seq || b.reqNo) - toNum(a.seq || a.reqNo);
    });

    const cnt = (f) => mine.filter(f).length;
    const stats = [
      ["⏳ Waiting for decision", cnt((r) => (r.status || "Pending") === "Pending"), "#e65100"],
      ["🔧 Approved / in progress", cnt((r) => ["Approved", "In progress"].includes(r.status)), "#1565C0"],
      ["⚠️ Overdue", cnt((r) => reqOpen(r) && r.neededBy && r.neededBy < t), "#c62828"],
      ["✅ Completed", cnt((r) => r.status === "Completed"), "#2e7d32"],
    ];
    const head = ["No", "Department", "Request", "Category", "Needed by", "Priority", "Status", "Cost (Rs.)", "Requested by", "Answer / note"];
    const rowsData = shown.map((r) => [r.reqNo, r.dept, r.title + (r.details ? " — " + r.details : ""), r.category || "", r.neededBy ? fmtDate(r.neededBy) : "", r.priority || "", r.status || "Pending", r.actualCost !== undefined && r.actualCost !== "" ? r.actualCost : (r.estCost || ""), r.requestedBy || "", r.adminNote || ""]);
    const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };

    return (
      <div>
        <PageHeader title="🙏 Requests" sub={myDept ? `Send ${myDept} needs to the Admin and follow their answer` : "Needs sent by the departments — decide, follow up and close them"} />
        <HowTo id={reviewer ? "requests-admin" : "requests-dept"} lines={reviewer ? [
          "Approve, reject or complete each request. Approved ones are added to Daily Tasks for the date they are needed.",
          "When you complete a request you can record its real cost in that department's ledger.",
        ] : [
          "Press New request, write what is needed and the date you need it by.",
          "Choose Urgent only when it cannot wait.",
          "The Admin will approve or reject it. You will see the answer here, and a red number on the menu.",
        ]} />

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 12, marginBottom: 16 }}>
          {stats.map(([l, n, c]) => <div key={l} style={{ ...card, marginBottom: 0, borderTop: `3px solid ${c}`, padding: 12 }}><div style={{ fontSize: 12, color: "#546e7a" }}>{l}</div><div style={{ fontSize: 26, fontWeight: 700, color: c }}>{n}</div></div>)}
        </div>

        {canEdit && (
          <div style={card}>
            {!showForm ? (
              <button style={btnPrimary} onClick={() => { setForm(blank()); setEditing(null); setShowForm(true); }}>➕ New request</button>
            ) : (
              <div>
                <h3 style={{ margin: "0 0 10px", color: "#0d47a1", fontSize: 15 }}>{editing ? "Edit request" : "Send a request to the Admin"}</h3>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(200px,1fr))", gap: 10 }}>
                  <div style={{ gridColumn: "1 / -1" }}><label style={lbl}>What is needed *</label><input style={inp} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="e.g. Repair the leaking roof of Class 3" /></div>
                  <div style={{ gridColumn: "1 / -1" }}><label style={lbl}>Details</label><textarea style={{ ...inp, minHeight: 60 }} value={form.details} onChange={(e) => setForm({ ...form, details: e.target.value })} placeholder="Where, how much, why it is needed…" /></div>
                  <div><label style={lbl}>Category</label><select style={inp} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>{REQ_CATEGORIES.map((c) => <option key={c}>{c}</option>)}</select></div>
                  {!myDept && <div><label style={lbl}>For department</label><select style={inp} value={form.dept} onChange={(e) => setForm({ ...form, dept: e.target.value })}>{deptNames.map((d) => <option key={d}>{d}</option>)}</select></div>}
                  <div><label style={lbl}>Needed by</label><input type="date" style={inp} value={form.neededBy} onChange={(e) => setForm({ ...form, neededBy: e.target.value })} /></div>
                  <div><label style={lbl}>Priority</label><select style={inp} value={form.priority} onChange={(e) => setForm({ ...form, priority: e.target.value })}><option>Normal</option><option>Urgent</option></select></div>
                  <div><label style={lbl}>Estimated cost (Rs.) — optional</label><input type="number" min="0" style={inp} value={form.estCost} onChange={(e) => setForm({ ...form, estCost: e.target.value })} /></div>
                </div>
                <div style={{ marginTop: 12, display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <button style={btnPrimary} disabled={saving} onClick={submit}>{saving ? "Saving…" : editing ? "Save changes" : "Send request"}</button>
                  <button style={btnSec} onClick={() => { setShowForm(false); setEditing(null); setForm(blank()); }}>Cancel</button>
                </div>
              </div>
            )}
          </div>
        )}

        {act && (
          <div style={{ ...card, border: "2px solid " + (REQ_STATUS[act.status] || {}).color }} role="group" aria-label="Answer to request">
            <h3 style={{ margin: "0 0 4px", fontSize: 15, color: (REQ_STATUS[act.status] || {}).color }}>{act.status === "Approved" ? "Approve" : act.status === "Rejected" ? "Reject" : act.status === "In progress" ? "Mark in progress" : "Complete"} request no. {act.r.reqNo}</h3>
            <div style={{ fontSize: 13, color: "#546e7a", marginBottom: 10 }}><b>{act.r.title}</b> · {act.r.dept}</div>
            <label style={lbl}>{act.status === "Rejected" ? "Reason *" : "Note to the department (optional)"}</label>
            <textarea style={{ ...inp, minHeight: 56 }} value={act.note} onChange={(e) => setAct({ ...act, note: e.target.value })} placeholder={act.status === "Rejected" ? "Why it cannot be done" : "e.g. Contractor will come on Friday"} />
            {act.status === "Completed" && (
              <div style={{ marginTop: 10, display: "flex", gap: 14, flexWrap: "wrap", alignItems: "flex-end" }}>
                <div><label style={lbl}>Actual cost (Rs.)</label><input type="number" min="0" style={{ ...inp, width: 160 }} value={act.cost} onChange={(e) => setAct({ ...act, cost: e.target.value })} /></div>
                {EDU_DEPTS.some((d) => d.name === act.r.dept) && <label style={{ fontSize: 13, display: "flex", gap: 6, alignItems: "center", paddingBottom: 8 }}><input type="checkbox" checked={act.post} onChange={(e) => setAct({ ...act, post: e.target.checked })} /> Record this cost as an expense in {act.r.dept}'s cash ledger</label>}
              </div>
            )}
            <div style={{ marginTop: 12, display: "flex", gap: 8 }}>
              <button style={btnPrimary} disabled={saving} onClick={finishAct}>{saving ? "Saving…" : "Confirm"}</button>
              <button style={btnSec} onClick={() => setAct(null)}>Cancel</button>
            </div>
          </div>
        )}

        <div style={card}>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12, alignItems: "center" }}>
            <select style={{ ...inp, width: "auto" }} value={fStatus} onChange={(e) => setFStatus(e.target.value)} aria-label="Status filter">
              <option>Open</option><option>All</option>{Object.keys(REQ_STATUS).map((s) => <option key={s}>{s}</option>)}
            </select>
            {!myDept && <select style={{ ...inp, width: "auto" }} value={fDept} onChange={(e) => setFDept(e.target.value)} aria-label="Department filter"><option value="">All departments</option>{deptNames.map((d) => <option key={d}>{d}</option>)}</select>}
            <input style={{ ...inp, width: 200 }} placeholder="Search…" value={q} onChange={(e) => setQ(e.target.value)} aria-label="Search requests" />
            <span style={{ flex: 1 }} />
            <button style={btnSec} onClick={() => showPreview(tableHTML("Department requests", head, rowsData))}>🖨 Print</button>
            <button style={btnSec} onClick={() => downloadCSV([head, ...rowsData], "requests.csv")}>⬇ CSV</button>
          </div>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
              <thead><tr>{["No", "Request", "Department", "Needed by", "Status", "Cost", "Actions"].map((h) => <th key={h} style={th}>{h}</th>)}</tr></thead>
              <tbody>
                {shown.map((r) => {
                  const s = r.status || "Pending"; const st = REQ_STATUS[s] || REQ_STATUS.Pending; const d = left(r);
                  const own = !myDept || r.dept === myDept;
                  return (
                    <tr key={r.id}>
                      <td style={td} data-label="No">{r.reqNo}</td>
                      <td style={td} data-label="Request">
                        <b>{r.priority === "Urgent" ? "🔴 " : ""}{r.title}</b>
                        {r.details && <div style={{ fontSize: 12, color: "#607d8b" }}>{r.details}</div>}
                        <div style={{ fontSize: 11, color: "#90a4ae" }}>{r.category}{r.requestedBy ? " · by " + r.requestedBy : ""}{r.createdAt ? " · " + fmtDate(r.createdAt.slice(0, 10)) : ""}</div>
                        {r.adminNote && <div style={{ fontSize: 12, color: st.color, marginTop: 3 }}>💬 {r.adminNote}{r.decidedBy ? ` — ${r.decidedBy}` : ""}</div>}
                      </td>
                      <td style={td} data-label="Department">{r.dept}</td>
                      <td style={td} data-label="Needed by">{r.neededBy ? fmtDate(r.neededBy) : "—"}{d !== null && <div style={{ fontSize: 11, fontWeight: 600, color: d < 0 ? "#c62828" : d <= 2 ? "#e65100" : "#78909c" }}>{d < 0 ? `${-d} day${d !== -1 ? "s" : ""} late` : d === 0 ? "Today" : d === 1 ? "Tomorrow" : `in ${d} days`}</div>}</td>
                      <td style={td} data-label="Status"><span style={{ ...badge, background: st.bg, color: st.color }}>{s}</span></td>
                      <td style={{ ...td, textAlign: "right" }} data-label="Cost">{r.actualCost !== undefined && r.actualCost !== "" ? money(r.actualCost) : r.estCost ? "~" + money(r.estCost) : "—"}</td>
                      <td style={td} data-label="Actions">
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {reviewer && s === "Pending" && <><button style={{ ...btnSm, color: "#2e7d32" }} onClick={() => startAct(r, "Approved")}>✔ Approve</button><button style={{ ...btnSm, color: "#c62828" }} onClick={() => startAct(r, "Rejected")}>✖ Reject</button></>}
                          {reviewer && s === "Approved" && <button style={btnSm} onClick={() => startAct(r, "In progress")}>▶ In progress</button>}
                          {reviewer && (s === "Approved" || s === "In progress") && <button style={{ ...btnSm, color: "#2e7d32" }} onClick={() => startAct(r, "Completed")}>✅ Complete</button>}
                          {reviewer && ["Rejected", "Cancelled", "Completed"].includes(s) && <button style={btnSm} onClick={() => setStatus(r, "Pending", { adminNote: "", completedAt: "" })}>↩ Reopen</button>}
                          {own && canEdit && s === "Pending" && <button style={btnSm} onClick={() => edit(r)}>✏ Edit</button>}
                          {own && canEdit && !reviewer && s === "Pending" && <button style={btnSm} onClick={() => cancel(r)}>Cancel request</button>}
                          {isAdminRole(user) && <button style={{ ...btnSm, color: "#c62828" }} onClick={() => del(r)} aria-label={`Delete request ${r.reqNo}`}>🗑</button>}
                        </div>
                      </td>
                    </tr>
                  );
                })}
                {!shown.length && <tr><td colSpan={7} style={{ padding: 0 }}><Empty text="No requests here" hint={canEdit ? "Press New request to send one." : ""} icon="🙏" /></td></tr>}
              </tbody>
            </table>
          </div>
        </div>
        {go && reviewer && <div style={{ fontSize: 12, color: "#78909c" }}>Approved requests are added to <button style={{ ...btnSm, display: "inline" }} onClick={() => go("dailytasks")}>Daily Tasks</button> automatically, for the date they are needed.</div>}
      </div>
    );
  }
  return { RequestsPage };
}
