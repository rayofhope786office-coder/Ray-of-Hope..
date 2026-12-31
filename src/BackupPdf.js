// Backup PDF — turns every section of the backup into a readable PDF (cover page, contents, one table per
// section with the header repeated on every page, page numbers). Written without any library so it works
// offline and cannot clash with anything else in the app. It is loaded only when a PDF is made.
// Text uses the PDF's built-in Helvetica font, so letters outside Western-European scripts (for example Urdu)
// appear as "?" in the PDF — the Excel and .json files always hold them in full.

const W_REG = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584, 761, 556, 278, 222, 556, 333, 1000, 556, 556, 333, 1000, 667, 333, 1000, 278, 611, 278, 278, 222, 222, 333, 333, 350, 556, 1000, 333, 1000, 500, 333, 944, 278, 500, 667, 278, 333, 556, 556, 556, 556, 260, 556, 333, 737, 370, 556, 584, 333, 737, 333, 400, 584, 333, 333, 333, 556, 537, 278, 333, 333, 365, 556, 834, 834, 834, 611, 667, 667, 667, 667, 667, 667, 1000, 722, 667, 667, 667, 667, 278, 278, 278, 278, 722, 722, 778, 778, 778, 778, 778, 584, 778, 722, 722, 722, 722, 667, 667, 611, 556, 556, 556, 556, 556, 556, 889, 500, 556, 556, 556, 556, 278, 278, 278, 278, 556, 556, 556, 556, 556, 556, 556, 584, 611, 556, 556, 556, 556, 500, 556, 500];
const W_BOLD = [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584, 761, 556, 278, 278, 556, 500, 1000, 556, 556, 333, 1000, 667, 333, 1000, 278, 611, 278, 278, 278, 278, 500, 500, 350, 556, 1000, 333, 1000, 556, 333, 944, 278, 500, 667, 278, 333, 556, 556, 556, 556, 280, 556, 333, 737, 370, 556, 584, 333, 737, 333, 400, 584, 333, 333, 333, 611, 556, 278, 333, 333, 365, 556, 834, 834, 834, 611, 722, 722, 722, 722, 722, 722, 1000, 722, 667, 667, 667, 667, 278, 278, 278, 278, 722, 722, 778, 778, 778, 778, 778, 584, 778, 722, 722, 722, 722, 667, 667, 611, 556, 556, 556, 556, 556, 556, 889, 556, 556, 556, 556, 556, 278, 278, 278, 278, 611, 611, 611, 611, 611, 611, 611, 584, 611, 611, 611, 611, 611, 556, 611, 556];

const PAGE_W = 842, PAGE_H = 595, MARGIN = 28, FOOT = 26, HEAD_GAP = 4;
const BODY = 7, LH = 8.7, PAD = 3, CAP_W = 170, MIN_W = 30, MAX_LINES = 30;
const WIN = { 0x20AC: 0x80, 0x201A: 0x82, 0x0192: 0x83, 0x201E: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87, 0x02C6: 0x88, 0x2030: 0x89, 0x0160: 0x8A, 0x2039: 0x8B, 0x0152: 0x8C, 0x017D: 0x8E, 0x2018: 0x91, 0x2019: 0x92, 0x201C: 0x93, 0x201D: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x02DC: 0x98, 0x2122: 0x99, 0x0161: 0x9A, 0x203A: 0x9B, 0x0153: 0x9C, 0x017E: 0x9E, 0x0178: 0x9F, 0x2212: 0x2D, 0x00A0: 0x20 };

export async function makePdf({ title, subtitle, sections, logoDataUrl, rtlFont }) {
  let lost = 0;
  // Urdu / Arabic-script text cannot be written with the PDF's built-in font, so those cells are drawn by the
  // browser (which knows how to join the letters and run them right-to-left) and placed in the PDF as pictures.
  const hasRtl = (s) => /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/.test(s);
  let cx = null;
  const needRtl = sections.some((sec) => (sec.rows || []).some((r) => Object.values(r).some((v) => typeof v === "string" && hasRtl(v))));
  try { if (needRtl && typeof document !== "undefined") { const cv0 = document.createElement("canvas"); cx = cv0.getContext && cv0.getContext("2d"); if (cx && typeof cx.measureText !== "function") cx = null; } } catch (e) { cx = null; }
  const FAM = (rtlFont && rtlFont.family) || '"ROH Jameel","Jameel Noori Nastaleeq","Noto Nastaliq Urdu","Noto Naskh Arabic","Segoe UI",Tahoma,Arial,sans-serif';
  const SC = 4, UFS = 9, ULH = 15; // pixels per point, Urdu text size (pt) and line height (pt)
  const images = []; const imgCache = new Map(); let rtlCells = 0;
  const uSetFont = () => { cx.font = `${UFS * SC}px ${FAM}`; cx.direction = "ltr"; };
  const uMeasure = (t) => { uSetFont(); return cx.measureText(t).width / SC; };
  const uWrap = (t, width) => {
    const lines = [];
    for (const para of String(t).split("\n")) {
      let line = "";
      for (let word of para.split(" ")) {
        while (word.length > 1 && uMeasure(word) > width) { let k = word.length; while (k > 1 && uMeasure(word.slice(0, k)) > width) k--; if (line) { lines.push(line); line = ""; } lines.push(word.slice(0, k)); word = word.slice(k); }
        const tt = line ? line + " " + word : word;
        if (uMeasure(tt) <= width || !line) line = tt; else { lines.push(line); line = word; }
      }
      lines.push(line);
    }
    return lines;
  };
  const uPicture = (lines, wPt, hPt, bg) => {
    const rtl = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/.test((lines.join(" ").match(/[A-Za-z\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/) || [""])[0]);
    const key = [bg.join(","), Math.round(wPt * 10), Math.round(hPt * 10), rtl ? 1 : 0, lines.join("\n")].join("|");
    if (imgCache.has(key)) return imgCache.get(key);
    const cv = document.createElement("canvas"); cv.width = Math.max(2, Math.ceil(wPt * SC)); cv.height = Math.max(2, Math.ceil(hPt * SC));
    const c = cv.getContext("2d");
    c.fillStyle = `rgb(${bg.map((v) => Math.round(v * 255)).join(",")})`; c.fillRect(0, 0, cv.width, cv.height);
    c.fillStyle = "#1a1a1a"; c.font = `${UFS * SC}px ${FAM}`; c.textBaseline = "alphabetic"; c.direction = rtl ? "rtl" : "ltr"; c.textAlign = rtl ? "right" : "left";
    lines.forEach((ln, i) => c.fillText(ln, rtl ? cv.width - PAD * SC : PAD * SC, (PAD + i * ULH + ULH * 0.74) * SC));
    const b64 = cv.toDataURL("image/jpeg", 0.97).split(",")[1]; const bin = atob(b64); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    images.push({ bytes, w: cv.width, h: cv.height });
    const idx = images.length - 1; imgCache.set(key, idx); return idx;
  };
  if (cx) { try { if (rtlFont && rtlFont.ready) await rtlFont.ready("علی رضا لاہور اردو"); } catch (e) { /* use whatever font is available */ } }
  // text → one byte per character (WinAnsi); anything that cannot be shown becomes a single "?"
  const enc = (v) => {
    const s = v == null ? "" : String(v);
    let out = "", prevLost = false;
    for (const ch of s) {
      const cp = ch.codePointAt(0);
      let b = -1;
      if (cp === 9 || cp === 10 || cp === 13) b = 0x20;
      else if (cp >= 0x20 && cp < 0x7F) b = cp;
      else if (cp >= 0xA0 && cp <= 0xFF) b = cp;
      else if (WIN[cp] != null) b = WIN[cp];
      else if (cp === 0x200C || cp === 0x200D || cp === 0x200E || cp === 0x200F || cp === 0xFE0F) continue; // invisible marks
      if (b < 0) { if (!prevLost) { out += "?"; lost++; } prevLost = true; continue; }
      prevLost = false; out += String.fromCharCode(b);
    }
    return out;
  };
  const wOf = (s, bold) => { const T = bold ? W_BOLD : W_REG; let w = 0; for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); w += T[c >= 32 ? c - 32 : 0] || 278; } return w / 1000; };
  const esc = (s) => s.replace(/[\\()]/g, (c) => "\\" + c);
  const fmt2 = (n) => (Math.round(n * 100) / 100).toString();

  // ── pages ──
  const pages = [];
  let cur = null;
  const newPage = () => { cur = { ops: [] }; pages.push(cur); return cur; };
  const txt = (x, y, s, size, bold, rgb) => { if (!s) return; cur.ops.push(`BT /${bold ? "F2" : "F1"} ${size} Tf ${rgb ? rgb.join(" ") + " rg" : "0 0 0 rg"} ${fmt2(x)} ${fmt2(y)} Td (${esc(s)}) Tj ET`); };
  const rect = (x, y, w, h, rgb) => cur.ops.push(`${rgb.join(" ")} rg ${fmt2(x)} ${fmt2(y)} ${fmt2(w)} ${fmt2(h)} re f`);
  const hline = (x1, x2, y, rgb) => cur.ops.push(`${rgb.join(" ")} RG 0.4 w ${fmt2(x1)} ${fmt2(y)} m ${fmt2(x2)} ${fmt2(y)} l S`);

  const BLUE = [0.082, 0.396, 0.753], DARK = [0.1, 0.1, 0.1], GREY = [0.4, 0.46, 0.5];
  const usableW = PAGE_W - 2 * MARGIN;
  const bottom = MARGIN + FOOT;

  const human = (k) => { const t = String(k).replace(/[_-]+/g, " ").replace(/([a-z0-9])([A-Z])/g, "$1 $2").trim(); return t ? t[0].toUpperCase() + t.slice(1) : t; };
  const prettyVal = (v) => {
    if (v == null) return "";
    if (typeof v === "boolean") return v ? "Yes" : "No";
    const s = String(v);
    const m = s.match(/^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})/);
    return m ? `${m[1]} ${m[2]}` : s;
  };
  const isMoneyCol = (h) => /amount|total|received|remaining|balance|fee|rate|cost|paid|price|counted|difference|billed|spent|income|expense/i.test(h);
  const asMoney = (s) => { if (!/^-?\d+(\.\d+)?$/.test(s) || s.length > 13) return s; const n = Number(s); return Number.isFinite(n) ? n.toLocaleString("en-US", { maximumFractionDigits: 2 }) : s; };

  const wrap = (s, width, bold) => {
    const lines = [];
    for (const para of String(s).split("\n")) {
      let line = "";
      for (let word of para.split(" ")) {
        while (wOf(word, bold) * BODY > width && word.length > 1) {   // a single very long word
          let k = word.length; while (k > 1 && wOf(word.slice(0, k), bold) * BODY > width) k--;
          if (line) { lines.push(line); line = ""; }
          lines.push(word.slice(0, k)); word = word.slice(k);
        }
        const t = line ? line + " " + word : word;
        if (wOf(t, bold) * BODY <= width || !line) line = t; else { lines.push(line); line = word; }
      }
      lines.push(line);
    }
    return lines;
  };

  // ── prepare the sections ──
  const prepared = sections.map((sec) => {
    const rows = sec.rows || [];
    const keys = [];
    const seen = new Set();
    rows.forEach((r) => Object.keys(r).forEach((k) => { if (!seen.has(k)) { seen.add(k); keys.push(k); } }));
    const cols = keys.filter((k) => k !== "id" && rows.some((r) => { const v = r[k]; return v !== "" && v != null && v !== false; }));
    return { name: sec.name, count: rows.length, cols, rows, startPage: 0 };
  });

  // contents pages needed
  const tocFirst = 28, tocNext = 46;
  const tocPages = Math.max(1, 1 + Math.ceil(Math.max(0, prepared.length - tocFirst) / tocNext));
  // lay out the body (pages after the contents)
  for (let i = 0; i < tocPages; i++) newPage(); // placeholders, filled later
  let y = 0;
  const startBodyPage = () => { newPage(); y = PAGE_H - MARGIN; };
  startBodyPage();

  for (const sec of prepared) {
    // column widths from the content
    const cols = sec.cols.map((k) => {
      let maxV = 0;
      for (const r of sec.rows) {
        let v = prettyVal(r[k]); if (isMoneyCol(k)) v = asMoney(v.replace(/,/g, ""));
        const w = cx && hasRtl(v) ? Math.min(uMeasure(v.slice(0, 120)), CAP_W) : wOf(enc(v).slice(0, 120), false) * BODY; if (w > maxV) maxV = w;
      }
      const h = enc(human(k));
      const hw = Math.max(...h.split(" ").map((p) => wOf(p, true) * BODY), 10);
      const width = Math.min(CAP_W, Math.max(MIN_W, maxV, hw)) + 2 * PAD + 1;
      const filled = sec.rows.map((r) => prettyVal(r[k])).filter((v) => v !== "");
      const numeric = isMoneyCol(k) && filled.length > 0 && filled.filter((v) => /^-?[\d,]+(\.\d+)?$/.test(v)).length >= filled.length * 0.6;
      return { k, label: h, w: width, money: numeric };
    });
    // split into column groups that fit the page width; the first column is repeated in every group
    const groups = [];
    if (cols.length) {
      let g = [], gw = 0;
      for (const c of cols) {
        if (g.length && gw + c.w > usableW) { groups.push(g); g = []; gw = 0; if (c !== cols[0]) { g = [cols[0]]; gw = cols[0].w; } }
        g.push(c); gw += c.w;
      }
      if (g.length) groups.push(g);
    }
    // never let one group exceed the page width: shrink proportionally if needed
    groups.forEach((g) => { const tot = g.reduce((a, c) => a + c.w, 0); if (tot > usableW) { const f = usableW / tot; g.forEach((c) => { c._w = c.w * f; }); } else g.forEach((c) => { c._w = c.w; }); });

    const needFor = (h) => y - h < bottom;
    const heading = (suffix) => {
      if (needFor(78)) startBodyPage();
      if (!sec.startPage) sec.startPage = pages.length;
      rect(MARGIN, y - 14, usableW, 15, BLUE);
      txt(MARGIN + 5, y - 10, enc(sec.name) + (suffix || ""), 9, true, [1, 1, 1]);
      txt(PAGE_W - MARGIN - 5 - wOf(`${sec.count} record${sec.count === 1 ? "" : "s"}`, false) * 8, y - 10, `${sec.count} record${sec.count === 1 ? "" : "s"}`, 8, false, [1, 1, 1]);
      y -= 14 + HEAD_GAP;
    };
    if (!sec.rows.length || !groups.length) { heading(""); txt(MARGIN + 4, y - 9, sec.rows.length ? "No details to show." : "No records.", 8, false, GREY); y -= 18; continue; }

    groups.forEach((g, gi) => {
      const suffix = groups.length > 1 ? `   (columns ${gi + 1} of ${groups.length})` : "";
      heading(suffix);
      const drawHeader = () => {
        const lines = g.map((c) => wrap(c.label, c._w - 2 * PAD, true));
        const hh = Math.max(...lines.map((l) => l.length)) * LH + 2 * PAD - 1;
        if (needFor(hh + LH * 2 + 4)) { startBodyPage(); rect(MARGIN, y - 12, usableW, 12, BLUE); txt(MARGIN + 5, y - 9, enc(sec.name) + suffix + " (continued)", 8, true, [1, 1, 1]); y -= 12 + HEAD_GAP; }
        let x = MARGIN; rect(MARGIN, y - hh, g.reduce((a, c) => a + c._w, 0), hh, [0.86, 0.91, 0.97]);
        g.forEach((c, i) => { lines[i].forEach((ln, li) => txt(c.money ? x + c._w - PAD - wOf(ln, true) * BODY : x + PAD, y - PAD - BODY - li * LH + 1, ln, BODY, true, DARK)); x += c._w; });
        y -= hh;
      };
      drawHeader();
      sec.rows.forEach((r, ri) => {
        const cells = g.map((c) => {
          let v = prettyVal(r[c.k]); if (c.money) v = asMoney(v);
          if (cx && hasRtl(v)) {
            let lines = uWrap(v, c._w - 2 * PAD);
            if (lines.length > MAX_LINES) { lines = lines.slice(0, MAX_LINES); lines[MAX_LINES - 1] = lines[MAX_LINES - 1].slice(0, 20) + " ... (cut)"; }
            return { lines, lh: ULH, rtl: true };
          }
          let lines = wrap(enc(v), c._w - 2 * PAD, false);
          if (lines.length > MAX_LINES) { lines = lines.slice(0, MAX_LINES); lines[MAX_LINES - 1] = lines[MAX_LINES - 1].slice(0, 30) + "... (cut: full text in Excel)"; }
          return { lines, lh: LH, rtl: false };
        });
        const rh = Math.max(...cells.map((l) => l.lines.length * l.lh)) + 2 * PAD - 1;
        if (needFor(rh)) { startBodyPage(); rect(MARGIN, y - 12, usableW, 12, BLUE); txt(MARGIN + 5, y - 9, enc(sec.name) + suffix + " (continued)", 8, true, [1, 1, 1]); y -= 12 + HEAD_GAP; drawHeader(); }
        const tw = g.reduce((a, c) => a + c._w, 0);
        if (ri % 2 === 1) rect(MARGIN, y - rh, tw, rh, [0.955, 0.972, 0.99]);
        let x = MARGIN;
        g.forEach((c, i) => {
          if (cells[i].rtl) {
            const idx = uPicture(cells[i].lines, c._w, rh, ri % 2 === 1 ? [0.955, 0.972, 0.99] : [1, 1, 1]); rtlCells++;
            (cur.imgs = cur.imgs || new Set()).add(idx);
            cur.ops.push(`q ${fmt2(c._w)} 0 0 ${fmt2(rh)} ${fmt2(x)} ${fmt2(y - rh)} cm /Im${idx} Do Q`);
          } else cells[i].lines.forEach((ln, li) => { const wx = c.money ? x + c._w - PAD - wOf(ln, false) * BODY : x + PAD; txt(wx, y - PAD - BODY - li * LH + 1, ln, BODY, false, DARK); });
          x += c._w;
        });
        hline(MARGIN, MARGIN + tw, y - rh, [0.86, 0.89, 0.92]);
        y -= rh;
      });
      y -= 10;
    });
    y -= 4;
  }

  // ── cover + contents (the first pages) ──
  const total = pages.length;
  let img = null;
  if (logoDataUrl) {
    try {
      const b64 = logoDataUrl.split(",")[1]; const bin = atob(b64); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      let i = 2, w = 0, h = 0;
      while (i < bytes.length) { if (bytes[i] !== 0xFF) { i++; continue; } const m = bytes[i + 1]; const len = (bytes[i + 2] << 8) | bytes[i + 3]; if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) { h = (bytes[i + 5] << 8) | bytes[i + 6]; w = (bytes[i + 7] << 8) | bytes[i + 8]; break; } i += 2 + len; }
      if (w && h && bytes[0] === 0xFF && bytes[1] === 0xD8) { images.push({ bytes, w, h }); img = { bytes, w, h, idx: images.length - 1 }; }
    } catch (e) { img = null; }
  }
  cur = pages[0];
  let cy = PAGE_H - MARGIN;
  if (img) { const ih = 54, iw = ih * img.w / img.h; cur.ops.push(`q ${fmt2(iw)} 0 0 ${ih} ${MARGIN} ${fmt2(cy - ih)} cm /Im${img.idx} Do Q`); (cur.imgs = cur.imgs || new Set()).add(img.idx); txt(MARGIN + iw + 14, cy - 22, enc(title), 20, true, BLUE); txt(MARGIN + iw + 14, cy - 40, enc(subtitle), 9.5, false, GREY); cy -= ih + 16; }
  else { txt(MARGIN, cy - 20, enc(title), 20, true, BLUE); txt(MARGIN, cy - 38, enc(subtitle), 9.5, false, GREY); cy -= 56; }
  hline(MARGIN, PAGE_W - MARGIN, cy, BLUE); cy -= 18;
  const grand = prepared.reduce((a, s) => a + s.count, 0);
  txt(MARGIN, cy - 8, enc(`Contents — ${prepared.length} sections, ${grand.toLocaleString("en-US")} records`), 11, true, DARK); cy -= 22;
  const tocRow = (ph, i, p, top) => {
    cur = ph;
    const yy = top;
    if (i % 2 === 1) rect(MARGIN, yy - 11, usableW, 12, [0.955, 0.972, 0.99]);
    txt(MARGIN + 5, yy - 8, enc(p.name), 8.5, false, DARK);
    const r = `${p.count.toLocaleString("en-US")} record${p.count === 1 ? "" : "s"}`;
    txt(PAGE_W - MARGIN - 70 - wOf(r, false) * 8.5, yy - 8, r, 8.5, false, DARK);
    const pg = "page " + p.startPage; txt(PAGE_W - MARGIN - 5 - wOf(pg, false) * 8.5, yy - 8, pg, 8.5, false, BLUE);
  };
  prepared.forEach((p, i) => {
    if (i < tocFirst) tocRow(pages[0], i, p, cy - i * 12);
    else { const j = i - tocFirst; tocRow(pages[1 + Math.floor(j / tocNext)], j, p, PAGE_H - MARGIN - 4 - (j % tocNext) * 12); }
  });
  cur = pages[0];
  const ny = cy - Math.min(prepared.length, tocFirst) * 12 - 16;
  if (ny > MARGIN + 60) {
    const notes = [
      "This PDF is a readable copy of every section of the app. To RESTORE data, use the .json backup file; the Excel file holds the same data for editing.",
      "Photos are not inside this PDF: they are saved by name (serial number) in the photos .zip taken with the backup.",
      "Wide sections are split into column groups that repeat the first column, so every field is shown.",
    ];
    if (rtlCells) notes.push("Urdu text is placed in this PDF as pictures of the text (so it shows correctly), which means it cannot be selected or searched here. The Excel and .json files hold the real text.");
    if (lost) notes.push(`${lost} piece${lost === 1 ? "" : "s"} of text in a non-Latin script (for example Urdu) show as "?" in this PDF. They are complete in the Excel and .json files.`);
    notes.forEach((n, i) => wrap(enc(n), usableW - 10, false).forEach((ln, li) => txt(MARGIN + 5, ny - i * 22 - li * LH, ln, 7.5, false, GREY)));
  }
  // footers
  pages.forEach((pg, i) => {
    cur = pg;
    hline(MARGIN, PAGE_W - MARGIN, MARGIN + 14, [0.8, 0.84, 0.88]);
    txt(MARGIN, MARGIN + 4, enc(title + " — " + subtitle.split(" — ")[0]), 7, false, GREY);
    const pn = `Page ${i + 1} of ${total}`; txt(PAGE_W - MARGIN - wOf(pn, false) * 7, MARGIN + 4, pn, 7, false, GREY);
  });

  // ── write the file ──
  const parts = []; let off = 0; const offs = [];
  const s2b = (s) => { const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i) & 255; return u; };
  const push = (u) => { parts.push(u); off += u.length; };
  const obj = (n, body) => { offs[n] = off; push(s2b(`${n} 0 obj\n${body}\nendobj\n`)); };
  const objStream = async (n, dict, bytes) => { offs[n] = off; push(s2b(`${n} 0 obj\n<< ${dict} /Length ${bytes.length} >>\nstream\n`)); push(bytes); push(s2b("\nendstream\nendobj\n")); };
  const deflate = async (u8) => {
    try {
      if (typeof CompressionStream === "undefined") return null;
      const cs = new CompressionStream("deflate"); const w = cs.writable.getWriter(); w.write(u8); w.close();
      return new Uint8Array(await new Response(cs.readable).arrayBuffer());
    } catch (e) { return null; }
  };
  push(s2b("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n"));
  const firstPage = 5 + images.length; // object numbers: 1 catalog, 2 pages, 3 F1, 4 F2, 5 info, then the images, then the pages
  const imgObj = (i) => 6 + i;
  const pageNum = (i) => firstPage + 1 + i * 2, contNum = (i) => firstPage + 2 + i * 2;
  obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
  obj(2, `<< /Type /Pages /Count ${pages.length} /Kids [${pages.map((_, i) => pageNum(i) + " 0 R").join(" ")}] >>`);
  obj(3, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
  obj(4, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>");
  const d = new Date(), p2 = (n) => String(n).padStart(2, "0");
  obj(5, `<< /Title (${esc(enc(title).replace(/[^\x20-\x7E]/g, "-"))}) /Creator (Ray of Hope app) /Producer (Ray of Hope backup) /CreationDate (D:${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}) >>`);
  for (let i = 0; i < images.length; i++) await objStream(imgObj(i), `/Type /XObject /Subtype /Image /Width ${images[i].w} /Height ${images[i].h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode`, images[i].bytes);
  for (let i = 0; i < pages.length; i++) {
    const used = pages[i].imgs ? [...pages[i].imgs] : [];
    const res = `/Resources << /Font << /F1 3 0 R /F2 4 0 R >>${used.length ? ` /XObject << ${used.map((k) => `/Im${k} ${imgObj(k)} 0 R`).join(" ")} >>` : ""} >>`;
    obj(pageNum(i), `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] ${res} /Contents ${contNum(i)} 0 R >>`);
    const raw = s2b(pages[i].ops.join("\n"));
    const z = await deflate(raw);
    if (z && z.length < raw.length) await objStream(contNum(i), "/Filter /FlateDecode", z); else await objStream(contNum(i), "", raw);
  }
  const count = contNum(pages.length - 1) + 1;
  const xrefAt = off;
  let xr = `xref\n0 ${count}\n0000000000 65535 f \n`;
  for (let n = 1; n < count; n++) xr += String(offs[n]).padStart(10, "0") + " 00000 n \n";
  xr += `trailer\n<< /Size ${count} /Root 1 0 R /Info 5 0 R >>\nstartxref\n${xrefAt}\n%%EOF\n`;
  push(s2b(xr));
  const out = new Uint8Array(off); let o = 0; parts.forEach((u) => { out.set(u, o); o += u.length; });
  return { bytes: out, pages: pages.length, lost, rtlCells };
}
