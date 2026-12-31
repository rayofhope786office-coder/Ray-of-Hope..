// Day Ledger + Bulk expense entry.
// Day Ledger: one row per day with what was received, what was spent, the balance left, and checks that
// point at likely mistakes (double entries, zero or odd amounts, missing dates, a counted balance that
// does not match the books ...). Bulk entry: many expenses on one date with one serial number, in one go.
// Kept in its own file and loaded only when used, so a problem here cannot stop the rest of the app.
import { useState, useMemo, useRef } from "react";

const isoOk = (s) => {
  if (typeof s !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + "T00:00:00Z");
  return !isNaN(d) && d.toISOString().slice(0, 10) === s;
};
const addD = (iso, n) => { const d = new Date(iso + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
const median = (a) => { if (!a.length) return 0; const s = [...a].sort((x, y) => x - y); const m = Math.floor(s.length / 2); return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };
const WEEK = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const weekday = (iso) => WEEK[new Date(iso + "T00:00:00Z").getUTCDay()];
const round2 = (n) => Math.round(n * 100) / 100;

export default function build(ui) {
  const { PageHeader, useConfirm, usePrint, canEditData, btnSec, btnPrimary, btnSm, inp, lbl, th, td, Empty, PickerInput, today, fmtDate, toNum, tableHTML, downloadCSV, HowTo, canonicalKey, EXP_CATS } = ui;
  const money = (n) => "Rs. " + Math.round(toNum(n)).toLocaleString("en-US");
  const moneyD = (n) => { const v = round2(n); return (v < 0 ? "−" : "") + "Rs. " + Math.abs(v).toLocaleString("en-US", { maximumFractionDigits: 2 }); };
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");

  // ───────────────────────── Day Ledger ─────────────────────────
  function DayLedgerPage({ receivings = [], expenses = [], serials = [], dayCounts = [], crud, user, go }) {
    const showPreview = usePrint();
    const canEdit = canEditData(user);
    const t = today();
    const [preset, setPreset] = useState("month");
    const [from, setFrom] = useState(t.slice(0, 8) + "01");
    const [to, setTo] = useState(t);
    const [onlyProblems, setOnlyProblems] = useState(false);
    const [showEmpty, setShowEmpty] = useState(false);
    const [search, setSearch] = useState("");
    const [open, setOpen] = useState({});

    const applyPreset = (p) => {
      setPreset(p);
      const y = Number(t.slice(0, 4)), m = Number(t.slice(5, 7));
      if (p === "month") { setFrom(t.slice(0, 8) + "01"); setTo(t); }
      else if (p === "last") {
        const ly = m === 1 ? y - 1 : y, lm = m === 1 ? 12 : m - 1;
        const first = `${ly}-${String(lm).padStart(2, "0")}-01`;
        setFrom(first); setTo(addD(t.slice(0, 8) + "01", -1));
      } else if (p === "year") { setFrom(`${y}-01-01`); setTo(t); }
      else if (p === "all") { setFrom("1900-01-01"); setTo("2999-12-31"); }
    };

    const calc = useMemo(() => {
      const regSerials = new Set((serials || []).map((s) => canonicalKey(s.code)));
      const entries = [];
      const undated = [];
      (receivings || []).forEach((r) => {
        const e = { kind: "rec", id: r.id, date: r.date, amount: toNum(r.amount), raw: r.amount, label: r.source || r.description || "(no source)", extra: [r.method, r.receivedBy && ("by " + r.receivedBy)].filter(Boolean).join(" · "), flags: [] };
        (isoOk(r.date) ? entries : undated).push(e);
      });
      (expenses || []).forEach((x) => {
        const e = { kind: "exp", id: x.id, date: x.date, amount: toNum(x.amount), raw: x.amount, label: x.description || "(no description)", serial: x.serialNo || "", extra: [x.category, x.paidTo && ("to " + x.paidTo)].filter(Boolean).join(" · "), flags: [] };
        (isoOk(x.date) ? entries : undated).push(e);
      });
      // amount checks
      const medRec = median(entries.filter((e) => e.kind === "rec" && e.amount > 0).map((e) => e.amount));
      const medExp = median(entries.filter((e) => e.kind === "exp" && e.amount > 0).map((e) => e.amount));
      const nRec = entries.filter((e) => e.kind === "rec" && e.amount > 0).length;
      const nExp = entries.filter((e) => e.kind === "exp" && e.amount > 0).length;
      const dupGroups = {};
      entries.forEach((e) => {
        const bad = e.raw === "" || e.raw == null || isNaN(Number(e.raw));
        if (bad) e.flags.push({ lvl: "warn", text: "Amount is missing or is not a number" });
        else if (e.amount <= 0) e.flags.push({ lvl: "warn", text: "Amount is zero or negative" });
        if (e.date > t) e.flags.push({ lvl: "warn", text: "Dated in the future" });
        const med = e.kind === "rec" ? medRec : medExp, n = e.kind === "rec" ? nRec : nExp;
        if (n >= 8 && med > 0 && e.amount > 10 * med) e.flags.push({ lvl: "warn", text: `Much larger than usual (usual about ${money(med)}) — extra zero?` });
        if (e.kind === "exp") {
          if (!norm(e.serial)) e.flags.push({ lvl: "note", text: "No serial number" });
          else if (!regSerials.has(canonicalKey(e.serial))) e.flags.push({ lvl: "note", text: `Serial "${e.serial}" is not in Serial Numbers` });
        }
        const key = e.kind + "|" + e.date + "|" + (e.kind === "exp" ? canonicalKey(e.serial) + "|" + norm(e.label) : norm(e.label)) + "|" + round2(e.amount);
        (dupGroups[key] = dupGroups[key] || []).push(e);
      });
      Object.values(dupGroups).forEach((g) => { if (g.length > 1) g.forEach((e) => e.flags.push({ lvl: "warn", text: `Possible double entry — the same thing is recorded ${g.length} times` })); });

      const byDate = {};
      entries.forEach((e) => { (byDate[e.date] = byDate[e.date] || []).push(e); });
      const counts = {};
      (dayCounts || []).forEach((c) => { counts[c.id || c.date] = c; });

      let opening = 0;
      entries.forEach((e) => { if (e.date < from) opening += e.kind === "rec" ? e.amount : -e.amount; });
      opening = round2(opening);

      let dates = Object.keys(byDate).filter((d) => d >= from && d <= to);
      if (showEmpty) {
        const first = from > "1900-01-01" ? from : (Object.keys(byDate).sort()[0] || t);
        const last = to < "2999-12-31" ? to : t;
        dates = []; if (first <= last) { let n = 0; for (let d = first; d <= last && n < 800; d = addD(d, 1), n++) dates.push(d); }
      }
      dates.sort();
      let bal = opening;
      const days = dates.map((d) => {
        const list = byDate[d] || [];
        const recs = list.filter((e) => e.kind === "rec"), exps = list.filter((e) => e.kind === "exp");
        const rec = round2(recs.reduce((a, b) => a + b.amount, 0)), exp = round2(exps.reduce((a, b) => a + b.amount, 0));
        bal = round2(bal + rec - exp);
        const c = counts[d];
        const hasCount = c && c.counted !== "" && c.counted != null && !isNaN(Number(c.counted));
        const counted = hasCount ? Number(c.counted) : null;
        const diff = hasCount ? round2(counted - bal) : null;
        const dayFlags = [];
        if (bal < 0) dayFlags.push({ lvl: "warn", text: `Balance is negative (${moneyD(bal)}) — something was spent that was never recorded as received, or a receiving is missing` });
        if (diff != null && Math.abs(diff) >= 1) dayFlags.push({ lvl: "warn", text: `Counted balance is ${moneyD(Math.abs(diff))} ${diff > 0 ? "MORE" : "LESS"} than the books show` });
        const warns = dayFlags.length + list.reduce((a, e) => a + (e.flags.some((f) => f.lvl === "warn") ? 1 : 0), 0);
        return { date: d, recs, exps, rec, exp, net: round2(rec - exp), bal, counted, diff, note: c && c.note, dayFlags, warns };
      });
      const q = norm(search);
      const matches = (e) => !q || norm(e.label).includes(q) || norm(e.serial).includes(q) || norm(e.extra).includes(q) || String(Math.round(e.amount)) === q.replace(/[, ]/g, "") || String(e.amount).includes(q.replace(/[, ]/g, ""));
      let shown = days;
      if (q) shown = shown.filter((d) => d.recs.some(matches) || d.exps.some(matches));
      if (onlyProblems) shown = shown.filter((d) => d.warns > 0);
      const totals = days.reduce((a, d) => ({ rec: a.rec + d.rec, exp: a.exp + d.exp }), { rec: 0, exp: 0 });
      const closing = days.length ? days[days.length - 1].bal : opening;
      return { days, shown, opening, totals: { rec: round2(totals.rec), exp: round2(totals.exp) }, closing, undated, matches, q,
        problemDays: days.filter((d) => d.warns > 0).length, diffDays: days.filter((d) => d.diff != null && Math.abs(d.diff) >= 1).length };
    }, [receivings, expenses, serials, dayCounts, from, to, showEmpty, search, onlyProblems, t]);

    const saveCount = async (date, value, note) => {
      const v = String(value).trim().replace(/,/g, "");
      const prev = (dayCounts || []).find((c) => (c.id || c.date) === date);
      const before = prev && prev.counted != null ? String(prev.counted) : "";
      if (v === before && (note == null || note === (prev && prev.note) || "")) return;
      if (v !== "" && isNaN(Number(v))) return;
      await crud.daycounts.save({ id: date, date, counted: v === "" ? "" : Number(v), note: note != null ? note : (prev && prev.note) || "", by: (user && (user.name || user.email)) || "", at: new Date().toISOString() });
    };

    const periodLabel = preset === "all" ? "All time" : `${fmtDate(from)} to ${fmtDate(to)}`;
    const rowsOut = () => calc.shown.map((d) => [fmtDate(d.date) + " " + weekday(d.date), d.recs.length, d.rec, d.exps.length, d.exp, d.net, d.bal, d.counted == null ? "" : d.counted, d.diff == null ? "" : d.diff, [...d.dayFlags, ...[...d.recs, ...d.exps].flatMap((e) => e.flags.filter((f) => f.lvl === "warn"))].map((f) => f.text).join("; ")]);
    const printIt = () => showPreview(tableHTML("Day-wise Ledger — " + periodLabel,
      ["Date", "Received", "Spent", "Net", "Balance", "Counted", "Difference", "Checks"],
      calc.shown.map((d) => [fmtDate(d.date) + " " + weekday(d.date), d.rec ? money(d.rec) : "—", d.exp ? money(d.exp) : "—", moneyD(d.net), moneyD(d.bal), d.counted == null ? "" : money(d.counted), d.diff == null ? "" : moneyD(d.diff), d.warns ? d.warns + " to check" : "OK"]),
      ["TOTAL", money(calc.totals.rec), money(calc.totals.exp), moneyD(calc.totals.rec - calc.totals.exp), "Closing " + moneyD(calc.closing), "", "", ""]));
    const csvAll = () => downloadCSV([["Date", "Receiving entries", "Received", "Expense entries", "Spent", "Net", "Balance", "Counted balance", "Difference", "Checks"], ["Opening balance", "", "", "", "", "", calc.opening, "", "", ""], ...rowsOut()], "Day_Ledger_" + from + "_to_" + to + ".csv");
    const csvProblems = () => {
      const out = [["Date", "Type", "Serial no", "Description / source", "Amount", "What to check"]];
      calc.days.forEach((d) => {
        d.dayFlags.forEach((f) => out.push([d.date, "Day", "", "", "", f.text]));
        [...d.recs, ...d.exps].forEach((e) => e.flags.filter((f) => f.lvl === "warn").forEach((f) => out.push([e.date, e.kind === "rec" ? "Receiving" : "Expense", e.serial || "", e.label, e.amount, f.text])));
      });
      calc.undated.forEach((e) => out.push(["(no valid date)", e.kind === "rec" ? "Receiving" : "Expense", e.serial || "", e.label, e.amount, "Date is missing or invalid"]));
      downloadCSV(out, "Day_Ledger_problems_" + from + "_to_" + to + ".csv");
    };

    const flagColor = (lvl) => (lvl === "warn" ? "#c62828" : "#667480");
    const card = { background: "white", borderRadius: 12, padding: 16, boxShadow: "0 2px 8px rgba(0,0,0,0.08)", marginBottom: 14 };
    const num = { textAlign: "right", whiteSpace: "nowrap", fontVariantNumeric: "tabular-nums" };
    const pill = (on) => ({ ...btnSec, margin: 0, padding: "6px 12px", fontSize: 12.5, ...(on ? { background: "#1565C0", color: "white", borderColor: "#1565C0" } : {}) });
    const stat = (label, value, color) => (
      <div style={{ background: "white", borderRadius: 10, padding: "12px 14px", borderTop: `3px solid ${color}`, boxShadow: "0 1px 4px rgba(0,0,0,0.06)" }}>
        <div style={{ fontSize: 17, fontWeight: "bold", color, fontVariantNumeric: "tabular-nums" }}>{value}</div>
        <div style={{ fontSize: 12, color: "#546e7a" }}>{label}</div>
      </div>
    );
    const entryTable = (title, color, list, kind) => (
      <div style={{ flex: 1, minWidth: 280 }}>
        <div style={{ fontWeight: 700, color, fontSize: 13, margin: "4px 0" }}>{title} ({list.length})</div>
        {!list.length ? <div style={{ color: "#667480", fontSize: 12.5 }}>None on this day.</div> : (
          <table className="roh-ledger" style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
            <thead><tr>{kind === "exp" ? <th style={th}>Serial</th> : null}<th style={th}>{kind === "rec" ? "From / details" : "Description"}</th><th style={{ ...th, textAlign: "right" }}>Amount</th></tr></thead>
            <tbody>
              {list.map((e) => (
                <tr key={e.id} style={calc.q && calc.matches(e) ? { background: "#fff8e1" } : undefined}>
                  {kind === "exp" ? <td style={td}>{e.serial || "—"}</td> : null}
                  <td style={td}>
                    <div>{e.label}</div>
                    {e.extra ? <div style={{ fontSize: 11.5, color: "#667480" }}>{e.extra}</div> : null}
                    {e.flags.map((f, i) => <div key={i} style={{ fontSize: 11.5, color: flagColor(f.lvl), fontWeight: f.lvl === "warn" ? 600 : 400 }}>{f.lvl === "warn" ? "⚠ " : "ℹ "}{f.text}</div>)}
                  </td>
                  <td style={{ ...td, ...num, fontWeight: 600 }}>{e.raw === "" || e.raw == null ? "?" : money(e.amount)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    );

    return (
      <div>
        <PageHeader title="📒 Day Ledger" sub="Every day's receivings, expenses and balance — with checks that point at mistakes" />
        <HowTo id="dayledger" lines={[
          "Each row is one day: what came in, what went out, and the balance left at the end of that day.",
          "Press a row to see that day's entries. Entries with a red ⚠ look wrong (double entry, zero amount, extra zero, future date…). Grey ℹ notes are only reminders.",
          "To prove a day is right, type the balance you really counted in the Counted box. If it differs from the books, the Difference shows in red.",
          "To fix a wrong entry, open Receivings or Expenses, search for it and edit it. This page updates by itself.",
        ]} />

        <div style={card}>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginBottom: 10 }}>
            <button style={pill(preset === "month")} onClick={() => applyPreset("month")}>This month</button>
            <button style={pill(preset === "last")} onClick={() => applyPreset("last")}>Last month</button>
            <button style={pill(preset === "year")} onClick={() => applyPreset("year")}>This year</button>
            <button style={pill(preset === "all")} onClick={() => applyPreset("all")}>All time</button>
            <span style={{ color: "#667480", fontSize: 12.5, marginLeft: 6 }}>From</span>
            <PickerInput type="date" aria-label="From date" style={{ ...inp, margin: 0, width: 150 }} value={preset === "all" ? "" : from} onChange={(e) => { if (isoOk(e.target.value)) { setPreset("custom"); setFrom(e.target.value); } }} />
            <span style={{ color: "#667480", fontSize: 12.5 }}>to</span>
            <PickerInput type="date" aria-label="To date" style={{ ...inp, margin: 0, width: 150 }} value={preset === "all" ? "" : to} onChange={(e) => { if (isoOk(e.target.value)) { setPreset("custom"); setTo(e.target.value); } }} />
          </div>
          <div style={{ display: "flex", gap: 12, flexWrap: "wrap", alignItems: "center" }}>
            <input style={{ ...inp, margin: 0, flex: 1, minWidth: 200 }} placeholder="Find: a word, serial no. or amount" aria-label="Find an entry" value={search} onChange={(e) => setSearch(e.target.value)} />
            <label style={{ fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}><input type="checkbox" checked={onlyProblems} onChange={(e) => setOnlyProblems(e.target.checked)} /> Only days with problems</label>
            <label style={{ fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}><input type="checkbox" checked={showEmpty} onChange={(e) => setShowEmpty(e.target.checked)} /> Show days with no entries</label>
            <button style={btnSec} onClick={printIt}>🖨 Print</button>
            <button style={btnSec} onClick={csvAll}>⬇ CSV</button>
            <button style={btnSec} onClick={csvProblems} title="Every entry that looks wrong, with the reason">⬇ Problem list</button>
          </div>
        </div>

        <div className="roh-stats3" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 10, marginBottom: 14 }}>
          {stat("Opening balance", moneyD(calc.opening), "#546e7a")}
          {stat("Received", money(calc.totals.rec), "#2e7d32")}
          {stat("Spent", money(calc.totals.exp), "#c62828")}
          {stat("Balance left (closing)", moneyD(calc.closing), calc.closing >= 0 ? "#1565C0" : "#b71c1c")}
          {stat("Days to check", String(calc.problemDays), calc.problemDays ? "#e65100" : "#2e7d32")}
          {stat("Counted ≠ books", String(calc.diffDays), calc.diffDays ? "#c62828" : "#2e7d32")}
        </div>

        {calc.undated.length > 0 && (
          <div style={{ background: "#fff3e0", border: "1px solid #ffb74d", borderRadius: 10, padding: 12, marginBottom: 14, fontSize: 13 }}>
            <b>⚠ {calc.undated.length} entr{calc.undated.length === 1 ? "y has" : "ies have"} no valid date</b>, so {calc.undated.length === 1 ? "it is" : "they are"} not in any day and not in the balance. Fix the date in Receivings or Expenses:
            <ul style={{ margin: "6px 0 0", paddingLeft: 18 }}>
              {calc.undated.slice(0, 8).map((e) => <li key={e.kind + e.id}>{e.kind === "rec" ? "Receiving" : "Expense"}: {e.label} — {e.raw === "" || e.raw == null ? "?" : money(e.amount)} (date: {String(e.date || "empty")})</li>)}
            </ul>
            {calc.undated.length > 8 ? <div style={{ marginTop: 4 }}>…and {calc.undated.length - 8} more (see the Problem list download).</div> : null}
          </div>
        )}

        <div style={{ ...card, padding: 0, overflowX: "auto" }}>
          <table className="roh-ledger" style={{ width: "100%", borderCollapse: "collapse", fontSize: 13, minWidth: 820 }}>
            <thead>
              <tr>
                <th style={th} aria-label="Open"></th>
                <th style={th}>Date</th>
                <th style={{ ...th, textAlign: "right" }}>Received</th>
                <th style={{ ...th, textAlign: "right" }}>Spent</th>
                <th style={{ ...th, textAlign: "right" }}>Net</th>
                <th style={{ ...th, textAlign: "right" }}>Balance left</th>
                <th style={{ ...th, textAlign: "right" }}>Counted</th>
                <th style={{ ...th, textAlign: "right" }}>Difference</th>
                <th style={th}>Checks</th>
              </tr>
            </thead>
            <tbody>
              <tr style={{ background: "#eceff1", fontWeight: 600 }}>
                <td style={td}></td>
                <td style={td} colSpan={4}>Opening balance {preset === "all" ? "" : `(before ${fmtDate(from)})`}</td>
                <td style={{ ...td, ...num }}>{moneyD(calc.opening)}</td>
                <td style={td} colSpan={3}></td>
              </tr>
              {calc.shown.length === 0 && (
                <tr><td colSpan={9} style={{ padding: 0 }}><Empty icon="📒" text={calc.q || onlyProblems ? "No days match" : "No entries in this period"} hint={calc.q || onlyProblems ? "Clear the search or the filter to see every day." : "Pick another period, or add receivings and expenses first."} /></td></tr>
              )}
              {calc.shown.map((d) => {
                const isOpen = !!open[d.date] || !!calc.q;
                const diffBad = d.diff != null && Math.abs(d.diff) >= 1;
                return [
                  <tr key={d.date} style={{ cursor: "pointer", background: d.warns ? "#fff8f6" : undefined }}
                    onClick={() => setOpen((o) => ({ ...o, [d.date]: !o[d.date] }))}>
                    <td style={td}>
                      <button aria-expanded={isOpen} aria-label={(isOpen ? "Hide " : "Show ") + fmtDate(d.date)} style={{ background: "none", border: "none", boxShadow: "none", color: "#1565C0", cursor: "pointer", fontSize: 14, padding: 0, minWidth: 0, minHeight: 0 }}
                        onClick={(e) => { e.stopPropagation(); setOpen((o) => ({ ...o, [d.date]: !o[d.date] })); }}>{isOpen ? "▾" : "▸"}</button>
                    </td>
                    <td style={{ ...td, whiteSpace: "nowrap" }}><b>{fmtDate(d.date)}</b> <span style={{ color: "#667480", fontSize: 12 }}>{weekday(d.date)}</span></td>
                    <td style={{ ...td, ...num, color: "#2e7d32" }}>{d.rec ? money(d.rec) : "—"}{d.recs.length ? <span style={{ color: "#667480", fontSize: 11 }}> ({d.recs.length})</span> : null}</td>
                    <td style={{ ...td, ...num, color: "#c62828" }}>{d.exp ? money(d.exp) : "—"}{d.exps.length ? <span style={{ color: "#667480", fontSize: 11 }}> ({d.exps.length})</span> : null}</td>
                    <td style={{ ...td, ...num }}>{moneyD(d.net)}</td>
                    <td style={{ ...td, ...num, fontWeight: 700, color: d.bal < 0 ? "#b71c1c" : "#1565C0" }}>{moneyD(d.bal)}</td>
                    <td style={{ ...td, ...num }} onClick={(e) => e.stopPropagation()}>
                      {canEdit ? (
                        <input key={d.date + ":" + (d.counted == null ? "" : d.counted)} type="text" inputMode="decimal" aria-label={"Counted balance for " + fmtDate(d.date)} placeholder="count" defaultValue={d.counted == null ? "" : d.counted}
                          style={{ ...inp, margin: 0, width: 100, textAlign: "right", padding: "4px 6px" }}
                          onBlur={(e) => saveCount(d.date, e.target.value)}
                          onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }} />
                      ) : (d.counted == null ? "—" : money(d.counted))}
                    </td>
                    <td style={{ ...td, ...num, fontWeight: 700, color: d.diff == null ? "#667480" : diffBad ? "#c62828" : "#2e7d32" }}>{d.diff == null ? "—" : diffBad ? moneyD(d.diff) : "✓ matches"}</td>
                    <td style={{ ...td, fontSize: 12.5, color: d.warns ? "#c62828" : "#2e7d32", fontWeight: 600 }}>{d.warns ? `⚠ ${d.warns} to check` : "✓ OK"}</td>
                  </tr>,
                  isOpen && (
                    <tr key={d.date + "-d"}>
                      <td></td>
                      <td colSpan={8} style={{ ...td, background: "#fafbfc", whiteSpace: "normal" }}>
                        {d.dayFlags.map((f, i) => <div key={i} style={{ color: "#c62828", fontWeight: 600, fontSize: 12.5, marginBottom: 4 }}>⚠ {f.text}</div>)}
                        <div style={{ display: "flex", gap: 18, flexWrap: "wrap" }}>
                          {entryTable("📥 Received", "#2e7d32", d.recs, "rec")}
                          {entryTable("📤 Spent", "#c62828", d.exps, "exp")}
                        </div>
                        <div style={{ display: "flex", gap: 8, marginTop: 8, flexWrap: "wrap" }}>
                          {go ? <button style={btnSm} onClick={() => go("receivings")}>Open Receivings</button> : null}
                          {go ? <button style={btnSm} onClick={() => go("expenses")}>Open Expenses</button> : null}
                          {canEdit ? (
                            <input key={"n" + d.date + (d.note || "")} aria-label={"Note for " + fmtDate(d.date)} placeholder="Note for this day (optional)" defaultValue={d.note || ""}
                              style={{ ...inp, margin: 0, flex: 1, minWidth: 200 }}
                              onBlur={(e) => { if ((e.target.value || "") !== (d.note || "")) saveCount(d.date, d.counted == null ? "" : String(d.counted), e.target.value); }} />
                          ) : (d.note ? <span style={{ fontSize: 12.5 }}>Note: {d.note}</span> : null)}
                        </div>
                      </td>
                    </tr>
                  ),
                ];
              })}
            </tbody>
            {calc.shown.length > 0 && (
              <tfoot>
                <tr style={{ background: "#e3f2fd", fontWeight: 700 }}>
                  <td style={td}></td>
                  <td style={td}>TOTAL</td>
                  <td style={{ ...td, ...num }}>{money(calc.totals.rec)}</td>
                  <td style={{ ...td, ...num }}>{money(calc.totals.exp)}</td>
                  <td style={{ ...td, ...num }}>{moneyD(calc.totals.rec - calc.totals.exp)}</td>
                  <td style={{ ...td, ...num }}>{moneyD(calc.closing)}</td>
                  <td style={td} colSpan={3}></td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
    );
  }

  // ───────────────────────── Bulk expense entry ─────────────────────────
  const emptyRow = () => ({ k: Math.random().toString(36).slice(2, 9), description: "", category: "", amount: "", paidTo: "" });
  const parseAmount = (v) => { const n = Number(String(v).replace(/,/g, "").trim()); return String(v).trim() !== "" && isFinite(n) ? n : NaN; };

  function BulkExpenses({ expenses = [], serials = [], crud, onClose }) {
    const confirm = useConfirm();
    const [date, setDate] = useState(today());
    const [serialNo, setSerialNo] = useState("");
    const [category, setCategory] = useState("Other");
    const [paidTo, setPaidTo] = useState("");
    const [approvedBy, setApprovedBy] = useState("");
    const [rows, setRows] = useState(() => Array.from({ length: 5 }, emptyRow));
    const [paste, setPaste] = useState("");
    const [pasteOpen, setPasteOpen] = useState(false);
    const [saving, setSaving] = useState(false);
    const [progress, setProgress] = useState(null);
    const [msg, setMsg] = useState("");
    const [tried, setTried] = useState(false);
    const wrap = useRef(null);

    const setRow = (i, patch) => setRows((r) => r.map((x, j) => (j === i ? { ...x, ...patch } : x)));
    const addRows = (n = 1) => setRows((r) => [...r, ...Array.from({ length: n }, emptyRow)]);
    const delRow = (i) => setRows((r) => (r.length <= 1 ? [emptyRow()] : r.filter((_, j) => j !== i)));
    const focusRow = (i, f) => setTimeout(() => { const el = wrap.current && wrap.current.querySelector(`[data-bulk="${f}-${i}"]`); if (el) el.focus(); }, 30);

    const used = rows.map((r, i) => ({ r, i })).filter(({ r }) => r.description.trim() || String(r.amount).trim() || r.paidTo.trim());
    const check = used.map(({ r, i }) => {
      const amt = parseAmount(r.amount);
      const err = !r.description.trim() ? "Write what it was for" : isNaN(amt) ? "Amount is missing" : amt <= 0 ? "Amount must be more than 0" : "";
      return { i, amt, err };
    });
    const bad = check.filter((c) => c.err);
    const good = check.filter((c) => !c.err);
    const total = good.reduce((a, c) => a + c.amt, 0);
    const keyOf = (d, s, desc, amt) => [d, canonicalKey(s), norm(desc), Math.round(amt * 100)].join("|");
    const existing = new Set((expenses || []).map((e) => keyOf(e.date, e.serialNo, e.description, toNum(e.amount))));
    const seen = {};
    const dupInfo = {};
    good.forEach((c) => {
      const k = keyOf(date, serialNo, rows[c.i].description, c.amt);
      if (existing.has(k)) dupInfo[c.i] = "Already recorded";
      else if (seen[k] != null) dupInfo[c.i] = "Same as row " + (seen[k] + 1);
      else seen[k] = c.i;
    });
    const dupCount = Object.keys(dupInfo).length;
    const match = serialNo && (serials || []).find((s) => canonicalKey(s.code) === canonicalKey(serialNo));

    const doPaste = () => {
      const parsed = String(paste).split(/\r?\n/).map((l) => l.trim()).filter(Boolean).map((line) => {
        const m = line.match(/^(.*?)[\s,:\-–=]*(?:rs\.?\s*)?([\d][\d,]*(?:\.\d+)?)\s*(?:rs\.?|\/-|-)?\s*$/i);
        if (!m || !m[1].trim()) return { ...emptyRow(), description: line.replace(/\s+/g, " ") };
        return { ...emptyRow(), description: m[1].trim().replace(/[\s,:\-–=]+$/, ""), amount: m[2].replace(/,/g, "") };
      });
      if (!parsed.length) return;
      setRows((r) => [...r.filter((x) => x.description.trim() || String(x.amount).trim() || x.paidTo.trim()), ...parsed, emptyRow()]);
      setPaste(""); setPasteOpen(false);
    };

    const doSave = async () => {
      setSaving(true); setMsg("");
      let done = 0, sum = 0;
      try {
        setProgress({ done: 0, total: good.length });
        for (const c of good) {
          const r = rows[c.i];
          await crud.expenses.save({ id: "", date, serialNo: serialNo.trim(), description: r.description.trim(), category: r.category || category, amount: c.amt, paidTo: r.paidTo.trim() || paidTo.trim(), approvedBy: approvedBy.trim(), notes: "" });
          done++; sum += c.amt; setProgress({ done, total: good.length });
        }
        setMsg(`✅ Saved ${done} expense${done === 1 ? "" : "s"} (${money(sum)}) for ${serialNo.trim() ? "serial " + serialNo.trim() : "no serial number"} on ${fmtDate(date)}.`);
        setRows(Array.from({ length: 5 }, emptyRow)); setTried(false);
      } catch (e) {
        setMsg(`⚠ Stopped after saving ${done} of ${good.length}. The rest were NOT saved — check the Expenses list, then save the remaining rows again. (${(e && e.message) || "error"})`);
        // keep only the rows that were not saved
        setRows((r) => { const left = good.slice(done).map((c) => r[c.i]); return left.length ? [...left, emptyRow()] : r; });
      } finally { setSaving(false); setProgress(null); }
    };

    const save = () => {
      setTried(true); setMsg("");
      if (!date) return setMsg("⚠ Pick the date first.");
      if (!used.length) return setMsg("⚠ Add at least one expense with a description and an amount.");
      if (bad.length) return setMsg(`⚠ ${bad.length} row${bad.length === 1 ? " needs" : "s need"} fixing (marked in red). Nothing was saved.`);
      if (dupCount) confirm(`${dupCount} row${dupCount === 1 ? " looks" : "s look"} like ${dupCount === 1 ? "an expense" : "expenses"} that ${dupCount === 1 ? "is" : "are"} already recorded or repeated here.\n\nSave all ${good.length} rows anyway?`, doSave);
      else confirm(`Save ${good.length} expense${good.length === 1 ? "" : "s"} totalling ${money(total)} on ${fmtDate(date)}${serialNo.trim() ? " under serial " + serialNo.trim() : ""}?`, doSave);
    };

    return (
      <div ref={wrap} role="region" aria-label="Bulk expense entry" style={{ background: "white", borderRadius: 12, padding: 18, boxShadow: "0 2px 8px rgba(0,0,0,0.12)", marginBottom: 18, border: "2px solid #1565C0" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
          <h3 style={{ margin: 0, color: "#1565C0", fontSize: 16 }}>➕ Bulk expense entry</h3>
          <button style={btnSec} onClick={onClose}>Close</button>
        </div>
        <p style={{ margin: "4px 0 12px", fontSize: 12.5, color: "#546e7a" }}>One date and one serial number for the whole list. Fill each expense's own description and amount, then press <b>Save all</b>.</p>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: 10 }}>
          <div><label style={lbl}>Date</label><PickerInput type="date" style={inp} value={date} onChange={(e) => setDate(e.target.value)} /></div>
          <div>
            <label style={lbl}>Serial No (same for all)</label>
            <input style={inp} value={serialNo} onChange={(e) => setSerialNo(e.target.value)} placeholder="e.g. 26/1, sp 56" list="bulk-serials" />
            <datalist id="bulk-serials">{(serials || []).map((s) => <option key={s.id} value={s.code}>{s.code} — {s.title}</option>)}</datalist>
            {match ? <div style={{ fontSize: 11, color: "#2e7d32", marginTop: -6, marginBottom: 6 }}>✓ {match.title}</div> : null}
          </div>
          <div><label style={lbl}>Default category</label><select style={inp} value={category} onChange={(e) => setCategory(e.target.value)}>{EXP_CATS.map((c) => <option key={c}>{c}</option>)}</select></div>
          <div><label style={lbl}>Default “Paid to” <span style={{ fontWeight: "normal", color: "#667480" }}>(optional)</span></label><input style={inp} value={paidTo} onChange={(e) => setPaidTo(e.target.value)} /></div>
          <div><label style={lbl}>Approved by <span style={{ fontWeight: "normal", color: "#667480" }}>(optional)</span></label><input style={inp} value={approvedBy} onChange={(e) => setApprovedBy(e.target.value)} /></div>
        </div>

        <div style={{ overflowX: "auto", marginTop: 6 }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13, minWidth: 640 }}>
            <thead>
              <tr>
                <th style={{ ...th, width: 34 }}>#</th>
                <th style={th}>Description</th>
                <th style={{ ...th, width: 150 }}>Category</th>
                <th style={{ ...th, width: 120, textAlign: "right" }}>Amount (Rs.)</th>
                <th style={{ ...th, width: 150 }}>Paid to</th>
                <th style={{ ...th, width: 40 }} aria-label="Remove"></th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r, i) => {
                const c = check.find((x) => x.i === i);
                const err = c && c.err && tried ? c.err : "";
                const cell = { padding: "3px 4px", borderBottom: "1px solid #eceff1", verticalAlign: "top" };
                const fld = { ...inp, margin: 0, ...(err ? { borderColor: "#c62828", background: "#fff5f5" } : {}) };
                return (
                  <tr key={r.k}>
                    <td style={{ ...cell, color: "#667480", paddingTop: 10 }}>{i + 1}</td>
                    <td style={cell}>
                      <input data-bulk={"description-" + i} aria-label={"Description, row " + (i + 1)} style={fld} value={r.description} placeholder="What was it for?" onChange={(e) => setRow(i, { description: e.target.value })}
                        onKeyDown={(e) => { if (e.key === "Enter") { e.preventDefault(); focusRow(i, "amount"); } }} />
                      {err ? <div style={{ fontSize: 11.5, color: "#c62828" }}>{err}</div> : null}
                      {dupInfo[i] ? <div style={{ fontSize: 11.5, color: "#e65100" }}>⚠ {dupInfo[i]}</div> : null}
                    </td>
                    <td style={cell}>
                      <select aria-label={"Category, row " + (i + 1)} style={fld} value={r.category} onChange={(e) => setRow(i, { category: e.target.value })}>
                        <option value="">{category} (default)</option>
                        {EXP_CATS.filter((x) => x !== category).map((x) => <option key={x}>{x}</option>)}
                      </select>
                    </td>
                    <td style={cell}>
                      <input data-bulk={"amount-" + i} aria-label={"Amount, row " + (i + 1)} style={{ ...fld, textAlign: "right" }} inputMode="decimal" value={r.amount} placeholder="0" onChange={(e) => setRow(i, { amount: e.target.value })}
                        onKeyDown={(e) => { if (e.key === "Enter") { e.preventDefault(); if (i === rows.length - 1) addRows(1); focusRow(i + 1, "description"); } }} />
                    </td>
                    <td style={cell}><input aria-label={"Paid to, row " + (i + 1)} style={fld} value={r.paidTo} placeholder={paidTo || ""} onChange={(e) => setRow(i, { paidTo: e.target.value })} /></td>
                    <td style={cell}><button aria-label={"Remove row " + (i + 1)} title="Remove this row" style={{ background: "none", border: "none", cursor: "pointer", fontSize: 16, color: "#c62828", padding: "6px 4px" }} onClick={() => delRow(i)}>✕</button></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginTop: 8 }}>
          <button style={btnSm} onClick={() => addRows(1)}>+ Add row</button>
          <button style={btnSm} onClick={() => addRows(5)}>+ Add 5 rows</button>
          <button style={btnSm} onClick={() => setPasteOpen((v) => !v)}>📋 Paste a list</button>
          <div style={{ marginLeft: "auto", fontSize: 14, textAlign: "right" }}>
            <b>{good.length}</b> expense{good.length === 1 ? "" : "s"} · Total <b style={{ color: "#c62828" }}>{money(total)}</b>
          </div>
        </div>

        {pasteOpen && (
          <div style={{ marginTop: 8, background: "#f5f9ff", borderRadius: 8, padding: 10 }}>
            <div style={{ fontSize: 12.5, color: "#546e7a", marginBottom: 4 }}>One expense per line, the amount at the end. For example: <i>Plumber 1500</i> or <i>Cement bags - 12,000</i></div>
            <textarea aria-label="Paste a list of expenses" style={{ ...inp, height: 90, resize: "vertical" }} value={paste} onChange={(e) => setPaste(e.target.value)} />
            <button style={btnPrimary} onClick={doPaste}>Add these lines as rows</button>
          </div>
        )}

        {msg ? <div role="status" style={{ marginTop: 10, padding: "8px 12px", borderRadius: 8, fontSize: 13, background: msg.startsWith("✅") ? "#e8f5e9" : "#fff3e0", color: msg.startsWith("✅") ? "#1b5e20" : "#bf360c" }}>{msg}</div> : null}

        <div style={{ display: "flex", gap: 8, marginTop: 12, alignItems: "center", flexWrap: "wrap" }}>
          <button style={{ ...btnPrimary, opacity: saving ? 0.6 : 1, cursor: saving ? "not-allowed" : "pointer" }} disabled={saving} onClick={save}>
            {saving ? `Saving ${progress ? progress.done + 1 : ""}${progress ? " of " + progress.total : ""}…` : `💾 Save all (${good.length})`}
          </button>
          <button style={btnSec} disabled={saving} onClick={() => { setRows(Array.from({ length: 5 }, emptyRow)); setMsg(""); setTried(false); }}>Clear rows</button>
          {dupCount ? <span style={{ fontSize: 12.5, color: "#e65100" }}>⚠ {dupCount} row{dupCount === 1 ? "" : "s"} may be a repeat — you will be asked before saving.</span> : null}
        </div>
      </div>
    );
  }

  return { DayLedgerPage, BulkExpenses };
}
