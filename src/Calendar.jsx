// Calendar — special events and reminders.
// Kept in its own file and loaded only when the page is opened, so a problem here
// cannot stop the rest of the app. App.jsx passes in the shared helpers as `ui`.
import { useState, useEffect } from "react";
import { EV_TYPES, EV_REMIND, EDU_DEPTS, AUTOTASK_DEPTS, pad2, lastDay, evOccursOn, newEventId, syncEventTask, markEventTask, dropEventTask } from "./edu-core.js";

export default function build(ui) {
  const { PageHeader, useConfirm, usePrint, canEditData, isAdminRole, btnSec, btnPrimary, btnSm, inp, lbl, th, td, badge, Empty, PickerInput, today, fmtDate, fmtMonth, fmtDateTime, fmt, toNum, r2, tableHTML, downloadCSV, formatCnic, shiftISO, dayDiff, HowTo } = ui;

  function CalendarPage({ events: allEvents = [], stitchOrders = [], users = [], dailyTasks = [], crud, user, go, fixedDept = "" }) {
    // A department login sees general events plus its own; the department's own tab shows only its events.
    const myDept = fixedDept || (!isAdminRole(user) && user && user.department) || "";
    const events = fixedDept ? allEvents.filter((e) => e.dept === fixedDept) : myDept ? allEvents.filter((e) => !e.dept || e.dept === myDept) : allEvents;
    const confirm = useConfirm();
    const canEdit = canEditData(user);
    const showStitch = !fixedDept && (isAdminRole(user) || (user && user.department === "Stitching Centre"));
    const [ym, setYm] = useState(today().slice(0, 7));
    const [sel, setSel] = useState(today());
    const blank = (date) => ({ id: "", title: "", date: date || today(), time: "", type: "Special event", details: "", remindDays: 1, repeat: "None", done: false, dept: "" });
    const [form, setForm] = useState(blank());
    const [editing, setEditing] = useState(null);
    const [saving, setSaving] = useState(false);
    const [showForm, setShowForm] = useState(false);
    const t = today();
    const [Y, M] = ym.split("-").map(Number);
    const firstDow = (new Date(Y, M - 1, 1).getDay() + 6) % 7; // Monday first
    const cells = Array.from({ length: Math.ceil((firstDow + lastDay(Y, M)) / 7) * 7 }, (_, i) => { const d = i - firstDow + 1; return d >= 1 && d <= lastDay(Y, M) ? `${Y}-${pad2(M)}-${pad2(d)}` : null; });
    const deliveries = showStitch ? stitchOrders.filter((o) => o.deliveryDate && !["Delivered", "Cancelled"].includes(o.status)) : [];
    const itemsOn = (iso) => [
      ...events.filter((e) => evOccursOn(e, iso)).map((e) => ({ key: e.id, kind: "ev", ev: e, label: e.title, color: (EV_TYPES[e.type] || EV_TYPES.Other).color, icon: (EV_TYPES[e.type] || EV_TYPES.Other).icon, done: e.done && e.repeat !== "Yearly" })),
      ...deliveries.filter((o) => o.deliveryDate === iso).map((o) => ({ key: "o" + o.id, kind: "del", label: `Deliver: ${o.customer}`, color: "#ad1457", icon: "🧵", order: o })),
    ];
    const monthShift = (n) => { const d = new Date(Y, M - 1 + n, 1); setYm(`${d.getFullYear()}-${pad2(d.getMonth() + 1)}`); };
    const openNew = (date) => { setForm(blank(date)); setEditing(null); setShowForm(true); };
    const openEdit = (ev) => { setForm({ ...blank(), ...ev }); setEditing(ev.id); setShowForm(true); };
    const save = async () => {
      if (saving) return;
      if (!form.title.trim()) return confirm("Write the event title first.", null);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(form.date || "")) return confirm("Choose the date.", null);
      setSaving(true);
      try {
        const { id, ...rest } = form;
        const dept = myDept || form.dept || "";
        const ev = { ...rest, dept, title: form.title.trim(), remindDays: Number(form.remindDays), id: editing || newEventId(), createdBy: rest.createdBy || (user && (user.displayName || user.email)) || "" };
        await crud.events.save(ev);
        // School events are added to the Daily Tasks by themselves (and stay in step when edited)
        if (AUTOTASK_DEPTS.includes(dept)) await syncEventTask(crud, ev, users, dailyTasks, t);
        else if (editing) { const old = allEvents.find((e) => e.id === editing); if (old && AUTOTASK_DEPTS.includes(old.dept)) await dropEventTask(crud, old); }
        setShowForm(false); setEditing(null); setSel(form.date); if (form.date.slice(0, 7) !== ym) setYm(form.date.slice(0, 7));
      } catch (e) { /* message already shown */ } finally { setSaving(false); }
    };
    const del = (ev) => confirm(`Delete the event "${ev.title}"?${AUTOTASK_DEPTS.includes(ev.dept) ? " Its task in the Daily Tasks will be removed too." : ""}`, async () => { await crud.events.remove(ev.id); try { await dropEventTask(crud, ev); } catch (e) { /* task already gone */ } }, true);
    const toggleDone = async (ev) => { await crud.events.save({ id: ev.id, done: !ev.done }); try { await markEventTask(crud, ev, !ev.done, dailyTasks); } catch (e) { /* the event itself is updated */ } };
    const upcoming = [];
    for (let i = 0; i <= 45 && upcoming.length < 40; i++) { const iso = shiftISO(t, i); itemsOn(iso).forEach((x) => { if (!x.done) upcoming.push({ ...x, date: iso, days: i }); }); }
    const past = events.filter((e) => e.repeat !== "Yearly" && !e.done && e.date < t).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 10);
    const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 16 };
    const dayNames = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
    const selItems = itemsOn(sel);
    const whenWord = (d) => d === 0 ? "Today" : d === 1 ? "Tomorrow" : `in ${d} days`;
    return (
      <div>
        <PageHeader title={fixedDept ? `📆 ${fixedDept} calendar` : "📆 Calendar"} sub={fixedDept ? `${fixedDept} events — each one is added to the Daily Tasks and shows on the Dashboard` : "Special events and reminders — due ones appear on the Dashboard"} />
        <HowTo id="calendar" lines={[
          "Tap a day to see its events, and press New event to add one.",
          "Choose when to be reminded: on the day, or up to 2 weeks before. Reminders show on the Dashboard.",
          "Yearly events (like a founders day) repeat by themselves every year.",
          "School events are also added to Daily Tasks for that date.",
        ]} />
        <style>{`.cal-grid{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}.cal-cell{min-height:78px;border:1px solid #e3e8ee;border-radius:8px;padding:4px;background:#fff;cursor:pointer;text-align:left;font-family:inherit;overflow:hidden}.cal-cell:focus-visible{outline:3px solid #ffb300}.cal-chip{display:block;font-size:10.5px;line-height:1.25;border-radius:4px;padding:1px 4px;margin-top:2px;color:#fff;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}@media(max-width:600px){.cal-cell{min-height:56px}.cal-chip{font-size:0;height:6px;padding:0;margin-top:2px}}`}</style>
        <div style={{ ...card, display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          <button style={btnSec} onClick={() => monthShift(-1)} aria-label="Previous month">‹</button>
          <div style={{ fontWeight: 700, fontSize: 17, minWidth: 150, textAlign: "center", color: "#0d47a1" }}>{fmtMonth(ym)}</div>
          <button style={btnSec} onClick={() => monthShift(1)} aria-label="Next month">›</button>
          {ym !== t.slice(0, 7) && <button style={btnSec} onClick={() => { setYm(t.slice(0, 7)); setSel(t); }}>Today</button>}
          {canEdit && <button style={{ ...btnPrimary, marginLeft: "auto" }} onClick={() => openNew(sel)}>➕ New event</button>}
        </div>
        {!canEdit && <div style={{ ...card, background: "#fff8e1", fontSize: 13 }}>👁 Your account is a <b>Viewer</b>, so you can look at the calendar but not add events.</div>}

        {showForm && canEdit && (
          <div style={card}>
            <div style={{ fontWeight: "bold", color: "#6a1b9a", marginBottom: 10 }}>{editing ? "Edit event" : "New event"}</div>
            <label style={lbl}>Title *</label>
            <input style={inp} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="e.g. Annual prize distribution" onKeyDown={(e) => { if (e.key === "Enter") save(); }} />
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: "0 12px" }}>
              <div><label style={lbl}>Date *</label><PickerInput type="date" style={inp} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></div>
              <div><label style={lbl}>Time</label><input style={inp} type="time" value={form.time} onChange={(e) => setForm({ ...form, time: e.target.value })} /></div>
              <div><label style={lbl}>Type</label><select style={inp} value={form.type} onChange={(e) => setForm({ ...form, type: e.target.value })}>{Object.keys(EV_TYPES).map((k) => <option key={k}>{k}</option>)}</select></div>
              <div><label style={lbl}>Remind me</label><select style={inp} value={form.remindDays} onChange={(e) => setForm({ ...form, remindDays: e.target.value })}>{EV_REMIND.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select></div>
              <div><label style={lbl}>Repeat</label><select style={inp} value={form.repeat} onChange={(e) => setForm({ ...form, repeat: e.target.value })}><option value="None">Does not repeat</option><option value="Yearly">Every year</option></select></div>
              {!myDept && <div><label style={lbl}>For</label><select style={inp} value={form.dept} onChange={(e) => setForm({ ...form, dept: e.target.value })}><option value="">Everyone (general)</option>{EDU_DEPTS.map((d) => <option key={d.name} value={d.name}>{d.name}{AUTOTASK_DEPTS.includes(d.name) ? " — also added to Daily Tasks" : ""}</option>)}</select></div>}
            </div>
            <label style={lbl}>Details</label>
            <textarea style={{ ...inp, minHeight: 56, resize: "vertical" }} value={form.details} onChange={(e) => setForm({ ...form, details: e.target.value })} placeholder="Place, who to invite, what to bring… (optional)" />
            <div style={{ display: "flex", gap: 8 }}>
              <button style={btnPrimary} onClick={save} disabled={saving}>{saving ? "Saving…" : editing ? "Update event" : "Save event"}</button>
              <button style={btnSec} onClick={() => { setShowForm(false); setEditing(null); }}>Cancel</button>
            </div>
          </div>
        )}

        <div style={{ display: "grid", gridTemplateColumns: "1fr", gap: 16 }} className="cal-layout">
          <style>{`@media(min-width:1000px){.cal-layout{grid-template-columns:minmax(0,1.7fr) minmax(300px,1fr)!important}}`}</style>
          <div style={card}>
            <div className="cal-grid" style={{ marginBottom: 4 }}>{dayNames.map((d) => <div key={d} style={{ textAlign: "center", fontSize: 11.5, fontWeight: 700, color: "#546e7a" }}>{d}</div>)}</div>
            <div className="cal-grid">
              {cells.map((iso, i) => {
                if (!iso) return <div key={i} />;
                const its = itemsOn(iso), isT = iso === t, isS = iso === sel;
                return (
                  <button key={iso} className="cal-cell" onClick={() => setSel(iso)} aria-label={`${fmtDate(iso)}, ${its.length} item${its.length !== 1 ? "s" : ""}`} aria-pressed={isS}
                    style={{ borderColor: isS ? "#6a1b9a" : isT ? "#1565C0" : "#e3e8ee", borderWidth: isS || isT ? 2 : 1, background: isT ? "#e3f2fd" : "#fff" }}>
                    <div style={{ fontSize: 12.5, fontWeight: isT ? 800 : 600, color: isT ? "#0d47a1" : "#37474f" }}>{Number(iso.slice(8))}</div>
                    {its.slice(0, 2).map((x) => <span key={x.key} className="cal-chip" style={{ background: x.color, opacity: x.done ? 0.45 : 1, textDecoration: x.done ? "line-through" : "none" }}>{x.icon} {x.label}</span>)}
                    {its.length > 2 && <span style={{ fontSize: 10, color: "#546e7a" }}>+{its.length - 2} more</span>}
                  </button>
                );
              })}
            </div>
          </div>

          <div>
            <div style={card}>
              <div style={{ fontWeight: 700, color: "#0d47a1", marginBottom: 8 }}>{fmtDate(sel)}{sel === t ? " · Today" : ""}</div>
              {!selItems.length && <div style={{ fontSize: 13, color: "#78909c" }}>Nothing on this day.{canEdit ? " Press “New event” to add one." : ""}</div>}
              {selItems.map((x) => x.kind === "del" ? (
                <div key={x.key} style={{ padding: "8px 0", borderTop: "1px solid #eef1f5", fontSize: 13 }}>🧵 <b>Stitching delivery</b> — {x.order.customer} <span style={{ color: "#78909c" }}>(order {x.order.orderNo}, {x.order.status})</span></div>
              ) : (
                <div key={x.key} style={{ padding: "8px 0", borderTop: "1px solid #eef1f5" }}>
                  <div style={{ display: "flex", gap: 8, alignItems: "flex-start", flexWrap: "wrap" }}>
                    <div style={{ flex: 1, minWidth: 160 }}>
                      <div style={{ fontWeight: 700, color: x.color, textDecoration: x.done ? "line-through" : "none" }}>{x.icon} {x.ev.title}</div>
                      <div style={{ fontSize: 11.5, color: "#78909c" }}>{x.ev.type}{x.ev.dept ? " · " + x.ev.dept : ""}{x.ev.time ? " · " + x.ev.time : ""}{x.ev.repeat === "Yearly" ? " · every year" : ""} · reminder: {(EV_REMIND.find(([v]) => v === Number(x.ev.remindDays)) || [0, "1 day before"])[1].toLowerCase()}</div>
                      {x.ev.details && <div style={{ fontSize: 12.5, marginTop: 4, whiteSpace: "pre-wrap" }}>{x.ev.details}</div>}
                    </div>
                    {canEdit && <div style={{ whiteSpace: "nowrap" }}>
                      {x.ev.repeat !== "Yearly" && <button style={btnSm} onClick={() => toggleDone(x.ev)}>{x.ev.done ? "Undo done" : "✓ Done"}</button>}
                      <button style={btnSm} onClick={() => openEdit(x.ev)}>Edit</button>
                      <button style={{ ...btnSm, background: "#ffebee", color: "#c62828" }} onClick={() => del(x.ev)}>Delete</button>
                    </div>}
                  </div>
                </div>
              ))}
            </div>
            <div style={card}>
              <div style={{ fontWeight: 700, color: "#6a1b9a", marginBottom: 8 }}>Coming up (next 45 days)</div>
              {!upcoming.length && <div style={{ fontSize: 13, color: "#78909c" }}>No upcoming events.</div>}
              {upcoming.slice(0, 12).map((x) => (
                <div key={x.key + x.date} style={{ display: "flex", gap: 8, padding: "6px 0", borderTop: "1px solid #eef1f5", fontSize: 12.5, cursor: "pointer" }} onClick={() => { setSel(x.date); setYm(x.date.slice(0, 7)); }}>
                  <div style={{ flex: 1 }}>{x.icon} <b>{x.label}</b><div style={{ fontSize: 11, color: "#78909c" }}>{fmtDate(x.date)}</div></div>
                  <div style={{ color: x.color, fontWeight: 600, whiteSpace: "nowrap" }}>{whenWord(x.days)}</div>
                </div>
              ))}
            </div>
            {past.length > 0 && (
              <div style={{ ...card, borderLeft: "4px solid #c62828" }}>
                <div style={{ fontWeight: 700, color: "#c62828", marginBottom: 8 }}>Past and not marked done</div>
                {past.map((e) => (
                  <div key={e.id} style={{ display: "flex", gap: 8, padding: "6px 0", borderTop: "1px solid #eef1f5", fontSize: 12.5, alignItems: "center" }}>
                    <div style={{ flex: 1 }}>{(EV_TYPES[e.type] || EV_TYPES.Other).icon} <b>{e.title}</b><div style={{ fontSize: 11, color: "#78909c" }}>{fmtDate(e.date)}</div></div>
                    {canEdit && <button style={btnSm} onClick={() => toggleDone(e)}>✓ Done</button>}
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>
    );
  }


  return { CalendarPage };
}
