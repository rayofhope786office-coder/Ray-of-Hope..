// Small pure helpers for the Education, Calendar and Stitching sections.
// No React and no Firebase in here, so this file cannot break the app by itself.
const toNum = (v) => { const n = parseFloat(String(v ?? "").replace(/,/g, "")); return Number.isFinite(n) ? n : 0; };
const r2 = (n) => Math.round(n * 100) / 100;
const dayDiff = (from, to) => { const a = String(from).split("-").map(Number), b = String(to).split("-").map(Number); return Math.round((Date.UTC(b[0], b[1] - 1, b[2]) - Date.UTC(a[0], a[1] - 1, a[2])) / 86400000); };

export const EDU_DEPTS = [
  { name: "School", code: "SCH", slug: "school", page: "school", icon: "🏫", color: "#1565C0", classes: ["Nursery", "Prep", "Class 1", "Class 2", "Class 3", "Class 4", "Class 5", "Class 6", "Class 7", "Class 8", "Class 9", "Class 10"],
    cols: { students: "school_students", attendance: "school_attendance", ledger: "school_ledger" } },
  { name: "Stitching Centre", code: "STC", slug: "stitching", page: "stitching", icon: "🧵", color: "#ad1457", classes: ["Basic Stitching", "Advanced Stitching", "Cutting & Design", "Embroidery"],
    cols: { students: "stitch_students", attendance: "stitch_attendance", ledger: "stitchledger", rates: "stitchrates", orders: "stitchorders" } },
  { name: "IT Centre", code: "ITC", slug: "it", page: "it", icon: "💻", color: "#00695c", classes: ["Basic Computer", "MS Office", "Typing", "Graphic Design", "Web Development"],
    cols: { students: "it_students", attendance: "it_attendance", ledger: "it_ledger" } },
];
const COL_LABEL = { students: "Students", attendance: "Attendance", ledger: "Ledger", rates: "Rates", orders: "Orders" };
// Every collection that belongs to a department, and how they appear in the backup.
export const EDU_COLS = EDU_DEPTS.flatMap((d) => Object.values(d.cols));
export const EDU_BACKUP = EDU_DEPTS.flatMap((d) => Object.entries(d.cols).map(([k, col]) => [col, `${d.name} — ${COL_LABEL[k]}`]));
// The department a login belongs to (null for Admins, and for staff with no department).
export const deptOfUser = (user) => (user && user.department ? EDU_DEPTS.find((d) => d.name === user.department) || null : null);

export const EV_TYPES = {
  "Special event": { icon: "🎉", color: "#6a1b9a" }, "Meeting": { icon: "👥", color: "#1565C0" }, "Deadline": { icon: "⏰", color: "#c62828" },
  "Holiday": { icon: "🌙", color: "#2e7d32" }, "Reminder": { icon: "🔔", color: "#ef6c00" }, "Other": { icon: "📌", color: "#546e7a" },
};
export const EV_REMIND = [[0, "On the day"], [1, "1 day before"], [2, "2 days before"], [3, "3 days before"], [7, "1 week before"], [14, "2 weeks before"]];
export const pad2 = (n) => String(n).padStart(2, "0");
export const lastDay = (y, m) => new Date(y, m, 0).getDate(); // m is 1-12
// The date an event happens in a given year (yearly events keep their month/day; 29 Feb falls on 28 Feb in other years).
export const evDateIn = (ev, y) => { const [, m, d] = String(ev.date).split("-").map(Number); return `${y}-${pad2(m)}-${pad2(Math.min(d, lastDay(y, m)))}`; };
export const evOccursOn = (ev, iso) => {
  if (!ev || !/^\d{4}-\d{2}-\d{2}$/.test(String(ev.date || ""))) return false;
  if (ev.repeat === "Yearly") return iso >= ev.date && evDateIn(ev, Number(iso.slice(0, 4))) === iso;
  return ev.date === iso;
};
// Next date an event falls on, from today (yearly events) or its own date (single events).
export const evNext = (ev, todayStr) => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(ev.date || ""))) return null;
  if (ev.repeat !== "Yearly") return ev.date;
  const y = Number(todayStr.slice(0, 4));
  let d = evDateIn(ev, y); if (d < todayStr) d = evDateIn(ev, y + 1);
  return d < ev.date ? ev.date : d;
};
// Events that need attention now: inside their reminder window, or past and not marked done.
export function dueEvents(events, todayStr) {
  const out = [];
  (events || []).forEach((ev) => {
    if (ev.done && ev.repeat !== "Yearly") return;
    const date = evNext(ev, todayStr); if (!date) return;
    const days = dayDiff(todayStr, date);
    const win = Number.isFinite(Number(ev.remindDays)) ? Number(ev.remindDays) : 1;
    if ((days >= 0 && days <= win) || (days < 0 && ev.repeat !== "Yearly" && days >= -30)) out.push({ ev, date, days });
  });
  return out.sort((a, b) => a.date.localeCompare(b.date));
}
export const stitchTotal = (o) => r2((o.lines || []).reduce((a, l) => a + toNum(l.qty) * toNum(l.rate), 0));
export const stitchPaid = (o) => r2((o.payments || []).reduce((a, p) => a + toNum(p.amount), 0));

// ── Department events that become Daily Tasks (the daily work plan) by themselves ──
// An event saved for one of these departments creates a task for its date; editing the event
// updates that task, marking the event done marks the task done, and deleting the event removes it.
export const AUTOTASK_DEPTS = ["School"];
export const eventTaskId = (id) => "ev_" + id;
export const newEventId = () => "ev" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
export function eventTaskDoc(ev, users, todayStr, existing) {
  const date = evNext(ev, todayStr) || ev.date;
  const who = (users || []).filter((u) => u.department === ev.dept && u.active !== false).map((u) => u.username || u.displayName || u.email).filter(Boolean)[0] || (ev.dept + " staff");
  const doc = {
    id: eventTaskId(ev.id), title: ev.title,
    details: [ev.time ? "Time: " + ev.time : "", ev.details || "", "(added automatically from the " + ev.dept + " calendar)"].filter(Boolean).join("\n"),
    dept: ev.dept, inCharge: who, priority: ev.type === "Deadline" ? "Urgent" : "Normal", date, source: "calendar", eventId: ev.id,
  };
  if (!existing) { doc.status = "Pending"; doc.assignedBy = "Calendar"; }
  return doc;
}
export async function syncEventTask(crud, ev, users, dailyTasks, todayStr) {
  if (!AUTOTASK_DEPTS.includes(ev.dept)) return;
  const existing = (dailyTasks || []).find((t) => t.id === eventTaskId(ev.id));
  await crud.dailytasks.save(eventTaskDoc(ev, users, todayStr, existing));
}
export async function markEventTask(crud, ev, done, dailyTasks) {
  if (!AUTOTASK_DEPTS.includes(ev.dept)) return;
  const t = (dailyTasks || []).find((x) => x.id === eventTaskId(ev.id));
  if (t) await crud.dailytasks.save({ id: t.id, status: done ? "Done" : "Pending", doneAt: done ? new Date().toISOString() : "", doneBy: done ? "Calendar" : "" });
}
export async function dropEventTask(crud, ev) {
  if (AUTOTASK_DEPTS.includes(ev.dept)) await crud.dailytasks.remove(eventTaskId(ev.id));
}
