// Parser for one coach's monthly sheet.
//
// The coaches' files are not identical: one calls the name column "Client Name" and another
// "Clients"; one labels the totals row "Conducted Sessions / Day" and another just
// "Conducted Sessions"; the PPS/TA block sits in a different column in each file, and the
// cancelled total lands on the Group Training row in some files and on an unnamed row in
// others. So nothing is located by a fixed row or column, and every label is matched on its
// meaning rather than its exact spelling.
const MONTH_IDX = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };

const norm = (v) => (v == null ? "" : String(v).replace(/\s+/g, " ").trim().toLowerCase());
const num = (v) => {
  if (typeof v === "number") return isFinite(v) ? v : null;
  const n = parseFloat(String(v == null ? "" : v).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
};

// "Oct 2026", "October 2026", "Sept 2026" -> "2026-10". Anything else -> null.
export function sheetNameToPeriod(name) {
  const m = norm(name).match(/^([a-z]{3,9})\.?\s+(\d{4})$/);
  if (!m) return null;
  const mo = MONTH_IDX[m[1].slice(0, 3)];
  return mo ? `${m[2]}-${String(mo).padStart(2, "0")}` : null;
}

const MONTH_FULL = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const periodAdd = (p, n) => { const [y, m] = p.split("-").map(Number), t = y * 12 + m - 1 + n; return `${Math.floor(t / 12)}-${String((t % 12) + 1).padStart(2, "0")}`; };
// A month typed another way: "Jan-27", "Jan2027", "2027 January", "01/2027", "Janurary 2027", "Jan",
// or a copied tab, "Jan 2027 (2)". { m, y, copy }, y null when no year is typed; null when it is no month.
function looseMonth(name) {
  const t = norm(name), copy = /\(\d+\)$/.test(t);
  const s = t.replace(/\(\d+\)$/, "").replace(/[^a-z0-9]+/g, " ").replace(/([a-z])(\d)/g, "$1 $2").replace(/(\d)([a-z])/g, "$1 $2").trim();
  const word = (w, typo) => 1 + MONTH_FULL.findIndex((f) => w.length >= 3 && (f.startsWith(w) || (w === "sept" && f === "september") || (typo && w.length >= 5 && w.slice(0, 3) === f.slice(0, 3) && Math.abs(w.length - f.length) <= 2)));
  const year = (v) => (v.length === 2 ? 2000 + +v : +v), out = (m, y) => (m >= 1 && m <= 12 && (y == null || (y >= 2015 && y <= 2099)) ? { m, y, copy } : null);
  let x;
  if ((x = s.match(/^([a-z]+) (\d{4}|\d{2})$/))) return out(word(x[1], true), year(x[2]));
  if ((x = s.match(/^(\d{4}) ([a-z]+)$/))) return out(word(x[2], true), +x[1]);
  if ((x = s.match(/^(\d{1,2}) (\d{4})$/))) return out(+x[1], +x[2]);
  if ((x = s.match(/^(\d{4}) (\d{1,2})$/))) return out(+x[2], +x[1]);
  if ((x = s.match(/^([a-z]+)$/))) return out(word(x[1]), null);
  return null;
}
// The month each tab of a coach's file holds: { tabs: [{ n, p, fixed }], odd: [names] }.
// Tabs are added one after the other, so the tab before settles what the name leaves out or gets
// wrong: "Jan" after Dec 2026 is Jan 2027, and so is "Jan 2026" there (the old year typed on the
// first tab of a new one). odd: names with a month in them that could not be used, for the page.
export function monthTabs(names) {
  const exact = new Set(names.map(sheetNameToPeriod).filter(Boolean)), taken = new Set(exact), tabs = [], odd = [];
  let prev = null;
  for (const n of names) {
    let p = sheetNameToPeriod(n), fixed = false;
    const next = prev && periodAdd(prev, 1);
    if (!p) {
      const g = looseMonth(n);
      if (g) p = g.y ? `${g.y}-${String(g.m).padStart(2, "0")}` : next && +next.slice(5) === g.m ? next : null;
      if (p && !(prev && p < prev && periodAdd(p, 12) === next) && taken.has(p)) p = null;     // a second tab for a month already there
      if (!p) { if (/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b/.test(norm(n).replace(/\d+/g, " ")) && !/report|sched|data/.test(norm(n))) odd.push(String(n).trim()); continue; }
      fixed = true;
    }
    if (prev && p < prev && periodAdd(p, 12) === next && !taken.has(next)) { p = next; fixed = true; }
    taken.add(p); tabs.push({ n, p, fixed }); prev = p;
  }
  return { tabs, odd };
}

// Coach name = the text before the first "_" or "-" ("Faisal - I AM Performance sheet" -> "Faisal").
export function coachFromFilename(filename) {
  const base = String(filename).replace(/\.(xlsx|xlsm|xls|csv)$/i, "");
  const m = base.match(/^([^_\-]+)/);
  return (m ? m[1] : base).trim();
}

// When a sheet will not parse, describe its STRUCTURE so the layout can be fixed without
// anyone having to send the file.
//
// A client's name must never appear here, so a cell is reported only when EVERY word in it
// belongs to the structural vocabulary below. "Conducted Sessions / Day" passes; a person's
// name cannot, because their name is not in the list.
const SAFE_WORDS = new Set(("commitment committment client clients name names customer customers pps ta rewards reward rwd " +
  "session sessions total totals cancelled canceled cancel conducted conduct revenue wasted covered cover group training " +
  "class classes day days per coach if not for charged first last assessment assessments brought forwarded rewarding " +
  "notes note weekly schedule data report salary lost bs cm bn ded extra tot min max sum rate income pt i am performance " +
  "sheet consolidated vs hours time type status month year and the of to from with in on at by is are no yes new old " +
  "mon tue wed thu fri sat sun monday tuesday wednesday thursday friday saturday sunday " +
  "jan feb mar apr may jun jul aug sep sept oct nov dec projected projection projections aed package packages size").split(" "));
function safeLabel(t) {
  if (!t || t.length > 46) return null;
  const words = t.toLowerCase().split(/[^a-z%]+/).filter((w) => w && w !== "%");
  if (!words.length) return null;                       // pure numbers carry no layout information
  if (!words.every((w) => SAFE_WORDS.has(w))) return null;
  return t;
}
export function probeSheet(arr) {
  const headerRows = [];
  for (let r = 0; r < Math.min(arr.length, 6); r++) {
    const row = arr[r]; if (!row) continue;
    const cells = [];
    for (let c = 0; c < row.length; c++) {
      const t = row[c] == null ? "" : String(row[c]).replace(/\s+/g, " ").trim();
      const safe = safeLabel(t);
      if (safe) cells.push(c + ":" + safe);
    }
    if (cells.length) headerRows.push(`row ${r}: ${cells.slice(0, 16).join(" | ")}`);
  }
  const labelled = [];
  for (let r = 0; r < arr.length; r++) {
    const row = arr[r]; if (!row) continue;
    for (let c = 0; c < Math.min(row.length, 4); c++) {
      const t = row[c] == null ? "" : String(row[c]).replace(/\s+/g, " ").trim();
      const safe = safeLabel(t);
      if (safe && /(session|total|cancel|conduct|group)/i.test(safe)) { labelled.push(`r${r}c${c}: ${safe}`); break; }
    }
  }
  // The row carrying the client-name header holds COLUMN headings, never client rows, so it
  // is reported in full apart from the name column itself — that is how an unexpected set of
  // columns gets diagnosed.
  let headerRowFull = null;
  for (let r = 0; r < Math.min(arr.length, 12) && !headerRowFull; r++) {
    const row = arr[r]; if (!row) continue;
    let nameCol = -1;
    for (let c = 0; c < Math.min(row.length, 8); c++) {
      if (NAME_HEADERS.includes(norm(row[c]))) { nameCol = c; break; }
    }
    if (nameCol < 0) continue;
    const cells = [];
    for (let c = 0; c < row.length; c++) {
      if (c === nameCol) continue;
      const t = row[c] == null ? "" : String(row[c]).replace(/\s+/g, " ").trim();
      if (t) cells.push(c + ":" + t.slice(0, 38));
    }
    headerRowFull = `row ${r} (name col ${nameCol}): ${cells.join(" | ")}`;
  }
  return { rows: arr.length, headerRows, headerRowFull, labelled: labelled.slice(0, 30) };
}

const NAME_HEADERS = ["client name", "clients", "client", "client names", "name", "names", "customer", "customers"];
// "rewarding" was too narrow: the sheets say "Rewarded Session", which slipped through and let
// the salary block's TOT be read as a client. The salary labels are listed too, in case one of
// them ever lands in the name column rather than beside it.
const NOT_A_CLIENT = /(conduct|cancell?ed|^total|sessions? ?\/ ?day|first session|last session|charged session|penultimate|reward|brought forward|assessment|^cover$|^notes?$|^legend$|salary|basic|petrol|salik|commission|bonus|deduct|^ded\b|^extra$|^tot$|^min$|^fin$|^bs$|^cm$|^bn$)/;
const GROUP_ROW = /^group\s*(training|class|classes|session|sessions)/;

// Spelling drifts: a stray space, a plural, a typo. Labels are compared with the spaces and
// punctuation stripped, and one typed character of difference is forgiven.
const squash = (s) => norm(s).replace(/[^a-z0-9]/g, "");
function within1(a, b) {
  if (a === b) return true;
  if (Math.abs(a.length - b.length) > 1) return false;
  // Two letters typed the wrong way round ("Clinet Name") counts as one slip.
  if (a.length === b.length) {
    for (let k = 0; k < a.length - 1; k++) {
      if (a[k] !== b[k]) {
        return a[k] === b[k + 1] && a[k + 1] === b[k] && a.slice(k + 2) === b.slice(k + 2);
      }
    }
  }
  let i = 0, j = 0, slips = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) { i++; j++; continue; }
    if (++slips > 1) return false;
    if (a.length > b.length) i++;
    else if (a.length < b.length) j++;
    else { i++; j++; }
  }
  return slips + (a.length - i) + (b.length - j) <= 1;
}
const matchesAny = (text, options) => { const t = squash(text); return !!t && options.some((o) => within1(t, o)); };

// Coaches book sessions ahead, so the sheet's own monthly totals include days that have not
// happened yet. For the month still running, the figures are rebuilt by counting only the
// day columns up to and including today. opts.cutoffDay says which day that is.
/* The colour family of a cell fill, by hue: coaches use their own shade of each colour, so the
   exact code is never compared. "" = no colour that means anything (white, grey, a pale row tint),
   "?" = a strong colour outside every family. The coach sheets' legend: green = first session of
   a package, red = last session, yellow = charged (late cancellation), orange = cover,
   blue = assessment, purple = rewarded session. */
export function colourFamily(rgb) {
  const h6 = String(rgb || "").slice(-6); if (!/^[0-9a-fA-F]{6}$/.test(h6)) return "";
  const R = parseInt(h6.slice(0, 2), 16) / 255, G = parseInt(h6.slice(2, 4), 16) / 255, B = parseInt(h6.slice(4, 6), 16) / 255;
  const mx = Math.max(R, G, B), mn = Math.min(R, G, B), l = (mx + mn) / 2, d = mx - mn;
  if (d < 0.08) return "";                                  // white, black, greys
  const sat = d / (1 - Math.abs(2 * l - 1));
  if (sat < 0.2 || l > 0.94) return "";
  let h = mx === R ? ((G - B) / d) % 6 : mx === G ? (B - R) / d + 2 : (R - G) / d + 4; h *= 60; if (h < 0) h += 360;
  if (h >= 345 || h < 12) return l > 0.9 ? "" : "r";
  if (h < 38) return "o";
  if (h < 70) return "y";
  if (h < 170) return l > 0.85 ? "" : "g";                // a pale green row tint is not a first session
  if (h < 255) return l > 0.88 ? "" : "b";
  return l > 0.9 ? "" : "p";
}

export function parseCoachSheet(arr, opts) {
  // 1. The header row is the one carrying the client-name column; its position and spelling
  //    both vary, so search the opening rows across the opening columns.
  const NAME_KEYS = NAME_HEADERS.map(squash);
  let headerRowIdx = -1, nameCol = -1;
  outer:
  for (let r = 0; r < Math.min(arr.length, 12); r++) {
    const row = arr[r]; if (!row) continue;
    for (let c = 0; c < Math.min(row.length, 8); c++) {
      if (matchesAny(row[c], NAME_KEYS)) { headerRowIdx = r; nameCol = c; break outer; }
    }
  }
  if (headerRowIdx < 0) return { error: "no client-name column was found in the opening rows — the sheet layout may have changed." };

  const headers = arr[headerRowIdx];
  const findCol = (test) => {
    for (let i = 0; i < headers.length; i++) if (test(norm(headers[i]))) return i;
    return -1;
  };
  // The per-session price column is "PPS" in most files and "VALUE" in at least one.
  // "PPS", "VALUE", "Price PS", "Price per session", "Rate" - the older sheets word it
  // differently again, so anything beginning with price/pps/rate is taken as the price.
  const ppsCol = findCol((h) => matchesAny(h, ["pps", "value", "rate", "price", "ppc", "sessionvalue"])
    || /^(price|pps|rate)/.test(squash(h)));
  // The money column is "TA" in most files; in some it carries no header at all, in which
  // case it sits two columns right of the price (price, session count, money).
  const taCol = findCol((h) => matchesAny(h, ["ta", "totalamount", "amount", "revenue", "total"]));
  // "Cancelled Sessions" is sometimes wrapped across two lines inside the cell.
  const cancelledCol = findCol((h) => matchesAny(h, ["cancelledsessions", "canceledsessions", "cancelled", "cancelledsession"]));
  if (ppsCol < 0) return { error: "no per-session price column (PPS / VALUE / Rate) was found — the sheet layout may have changed." };
  const sessionsCol = ppsCol + 1;            // the session count sits right after the price
  const moneyCol = taCol >= 0 ? taCol : ppsCol + 2;   // and the money right after that
  const moneyGuessed = taCol < 0;

  // The month's projection, added to the sheets in Nov 2026: "Projected Sessions" per client,
  // and "Projection (AED)" - those sessions at that client's price. Older months have neither
  // column, and nothing else on the sheet depends on them, so their absence is not a problem.
  // Found by header like everything else: anything starting "proj" that mentions sessions is
  // the session count; any other "proj" heading is the money.
  const taken = new Set([nameCol, ppsCol, sessionsCol, moneyCol, cancelledCol]);
  let projSCol = -1, projRCol = -1;
  for (const r of [headerRowIdx, headerRowIdx - 1, headerRowIdx + 1]) {
    const row = arr[r]; if (r < 0 || !row) continue;
    for (let c = 0; c < row.length; c++) {
      if (taken.has(c)) continue;
      const t = squash(row[c]);
      if (!t.startsWith("proj")) continue;
      if (/sess/.test(t)) { if (projSCol < 0) projSCol = c; }
      else if (projRCol < 0) projRCol = c;
    }
  }

  // The columns holding the days of the month. Usually numbered 1..31 on the header row,
  // but some sheets put them a row above or below it, and some hold real dates rather than
  // plain numbers. The row with the most day-like cells wins; fewer than 20 is not a
  // calendar and is refused rather than half-used.
  function dayCellsOn(r) {
    const row = arr[r]; if (!row) return [];
    const out = [];
    for (let c = 0; c < row.length; c++) {
      if (c === ppsCol || c === sessionsCol || c === moneyCol || c === nameCol || c === cancelledCol) continue;
      const v = row[c];
      let d = null;
      if (v instanceof Date && !isNaN(v)) d = v.getDate();
      else { const n = num(v); if (n != null && Number.isInteger(n) && n >= 1 && n <= 31) d = n; }
      if (d != null) out.push({ c, d });
    }
    return out;
  }
  let dayCols = [], dayRowIdx = -1;
  for (const r of [headerRowIdx, headerRowIdx - 1, headerRowIdx + 1, headerRowIdx - 2, headerRowIdx + 2]) {
    if (r < 0 || r >= arr.length) continue;
    const cand = dayCellsOn(r);
    if (cand.length > dayCols.length) { dayCols = cand; dayRowIdx = r; }
  }
  if (dayCols.length < 20) { dayCols = []; dayRowIdx = -1; }

  // 2. The totals row: "Conducted Sessions", with or without "/ Day", in or near the name column.
  let conductedRow = -1;
  for (let r = headerRowIdx + 1; r < arr.length; r++) {
    const row = arr[r]; if (!row) continue;
    for (let c = 0; c <= nameCol + 2 && c < row.length; c++) {
      const t = norm(row[c]);
      if (squash(t).startsWith("conducted")) { conductedRow = r; break; }
    }
    if (conductedRow >= 0) break;
  }
  // Some months the label is simply missing - the row is there, filled with per-day counts,
  // but nobody typed "Conducted Sessions / Day" beside it. Recognise it by its shape instead:
  // no client name, and most of the day grid filled with numbers. Without this the client
  // block has no end and the parser walks on into the legend and the salary block below.
  if (conductedRow < 0 && dayCols.length) {
    for (let r = headerRowIdx + 1; r < arr.length; r++) {
      const row = arr[r]; if (!row) continue;
      if (norm(row[nameCol])) continue;
      let filled = 0;
      for (const { c } of dayCols) if (num(row[c]) != null) filled++;
      if (filled >= Math.ceil(dayCols.length * 0.5)) { conductedRow = r; break; }
    }
  }
  // Some sheets carry no totals row at all - every August file, and a few coaches in every
  // month. There the client rows ARE the total, so they are added up rather than failing.
  const clientEnd = conductedRow >= 0 ? conductedRow : arr.length;

  // A client leaves a mark in the day grid. A legend line, a salary line and any stray total
  // below the clients never do. That one rule is what keeps money from the block beneath the
  // table out of the revenue, even when the totals row is missing and the block has no end,
  // and it holds whatever those rows happen to be called.
  const isClientRow = (row) => {
    const nm = norm(row[nameCol]);
    if (!nm || GROUP_ROW.test(nm) || NOT_A_CLIENT.test(nm)) return false;
    // The salary block labels (BS, CM, TOT, EXTRA) sit in the price column. Text there means
    // this row is part of that block, not a client with a rate.
    const priceCell = norm(row[ppsCol]);
    if (priceCell && num(row[ppsCol]) == null) return false;
    // A figure in the money column with nothing behind it - no session count, and not one mark
    // in the day grid all month - is a total, not a client. The older, simpler sheets record a
    // session count without filling the day grid, so that count alone is enough to be a client.
    if (num(row[moneyCol]) != null && num(row[sessionsCol]) == null) {
      for (const { c } of dayCols) if (norm(row[c]) !== "") return true;
      return false;
    }
    return true;
  };

  // What one day cell says. A cell formatted as a date hands back a Date for a typed 1, so it is
  // turned back into the number that was typed.
  const dayNum = (v) => (v instanceof Date ? Math.round((v.getTime() - Date.UTC(1899, 11, 30)) / 864e5) : num(v));
  // The sessions marked on a row's days, or null when the row has none, or when a day holds a
  // figure no session mark can be (a total, an amount): such a row is never taken for a client.
  const marked = (row) => {
    let t = 0;
    for (const { c } of dayCols) { const v = dayNum(row[c]); if (v == null) continue; if (v < 0 || v > 3) return null; t += v; }
    return t > 0 ? t : null;
  };
  const isOrange = (r) => { const f = opts && opts.fills && opts.fills[r]; return !!f && (f[nameCol] === "o" || dayCols.some(({ c }) => f[c] === "o" && dayNum((arr[r] || [])[c]) > 0)); };

  // The client rows: every row above the totals that reads as a client, and the ones added during
  // the month that do not quite: a client being covered or a new client with a word where the price
  // goes, a name such as "Cover", no name yet or a name in the column beside it, or a row typed
  // under Group Training or under the totals. What makes them clients is the sessions marked on
  // their days. "added" counts those, so the sheet's own total, which may not include them, is
  // not preferred over the rows below.
  const clientRows = [], added = [], unread = [];
  {
    let group = false;
    for (let r = headerRowIdx + 1; r < arr.length; r++) {
      const row = arr[r]; if (!row || r === conductedRow) continue;
      const nm = norm(row[nameCol]);
      const under = r > clientEnd;
      if (GROUP_ROW.test(nm)) { group = true; continue; }
      if (!group && !under && isClientRow(row)) { clientRows.push({ r, row, name: row[nameCol] }); continue; }
      const m = marked(row);
      if (m == null) continue;
      if (/conduct|cancell?ed|total/.test(nm)) continue;
      // A salary label where the price goes: a line of that block, whatever is beside it.
      if (/^(bs|cm|bn|ex|extra|tot|min|fin|final|ded|bonus|sgpts?|group.*)\.?$/.test(norm(row[ppsCol]))) continue;
      const priced = (num(row[ppsCol]) || 0) > 0;
      let name = row[nameCol];
      if (!nm) {
        // No name: the per-day counts under Group Training and under the totals look like this too,
        // so it has to be in the client block and carry a price or a cover colour.
        if (group || under || !(priced || isOrange(r))) { if (!group && !under) unread.push(r + 1); continue; }
        for (let c = nameCol - 1; c >= 0 && !norm(name); c--) if (typeof row[c] === "string" && /[a-z]{2}/i.test(row[c]) && num(row[c]) == null) name = row[c];
        if (!norm(name)) name = `No name (row ${r + 1})`;
      } else if (NOT_A_CLIENT.test(nm) && !(priced || isOrange(r))) { if (!under) unread.push(r + 1); continue; }
      clientRows.push({ r, row, name }); added.push(r + 1);
    }
  }
  // A row's session count and money. Their formulas are missing on a row typed in by hand, or
  // nothing was typed where they look: then the days say how many, at the row's price.
  const rowSessions = (row) => { const v = num(row[sessionsCol]); return v ? v : marked(row) ?? v; };
  const rowMoney = (row) => {
    const v = num(row[moneyCol]), p = num(row[ppsCol]); if (v) return v;
    const m = num(row[sessionsCol]) ? null : marked(row);
    return m != null && p != null ? Math.round(m * p * 100) / 100 : v;
  };
  const byHand = clientRows.filter(({ r, row }) => !added.includes(r + 1) && !num(row[sessionsCol]) && marked(row) != null).map((x) => x.r + 1);

  // 3. Cancelled sessions. The sheets disagree about where the total goes - an unnamed row
  //    in one file, the Group Training row in another, and in some files no total at all -
  //    so the per-client column is added up instead, and the sheet's own figure is only used
  //    to cross-check it below.
  let sheetCancelled = null;
  if (cancelledCol >= 0) {
    for (let r = headerRowIdx + 1; r < clientEnd; r++) {
      const v = arr[r] ? num(arr[r][cancelledCol]) : null;
      if (v != null) sheetCancelled = v;
    }
  }

  // 4. Add up the individual client rows: the cross-check when the sheet has its own total,
  //    and the figure itself when it has not. Group training is counted separately by the
  //    sheet, so it ends the client block.
  let sumS = 0, sumR = 0, sumC = 0, sumPS = 0, maxPrice = 0, clients = 0;
  let projS = 0, projR = 0, projPS = 0, projRow = 0, projClients = 0, projActive = 0, projMissing = 0;
  // Each client's own row, day by day: what training frequency and "training less often" are
  // worked out from. One character per day of the month: "." nothing, "1" a session,
  // "h" an online half, "0" cancelled, "2"-"9" that many sessions, "x" anything else positive,
  // "c" a C: the client trained with a covering coach while this coach was away (counts as no
  // session here; the programme score uses it to line up the logging that follows).
  const people = [];
  // The coach's sessions and money on each day, exactly as typed. The marks in people round anything
  // that is not a whole number up to 9 or a half (a 1.5-hour session, a 17 typed in one day) to
  // "x", so totals per day are taken from here and always add up to the month.
  const dayS = Array(31).fill(0), dayR = Array(31).fill(0);
  // k: the colour of each day's cell, one character per day ("." none or unknown): only when the
  // reader passed the fills (opts.fills, the same grid as arr).
  const fills = opts && opts.fills;
  const colours = fills ? { other: {} } : null;
  const markOf = (v) => (v == null || v < 0 ? "." : v === 0 ? "0" : v === 0.5 ? "h" : Number.isInteger(v) && v <= 9 ? String(v) : "x");
  for (const { r, row, name } of clientRows) {
    clients++;
    for (const { c, d } of dayCols) { const v = dayNum(row[c]); if (v > 0 && d >= 1 && d <= 31) { dayS[d - 1] += v; dayR[d - 1] += v * (num(row[ppsCol]) || 0); } }
    let me = null;                           // this client's entry in people, filled in below
    if (dayCols.length) {
      const m = Array(31).fill(".");
      for (const { c, d } of dayCols) if (d >= 1 && d <= 31) m[d - 1] = typeof row[c] === "string" && /^\s*c\s*$/i.test(row[c]) ? "c" : markOf(dayNum(row[c]));
      let k = null;
      if (fills) {
        const kk = Array(31).fill(".");
        for (const { c, d } of dayCols) {
          if (d < 1 || d > 31) continue;
          const f = fills[r] && fills[r][c]; if (!f) continue;
          if (f[0] === "?") { if (m[d - 1] !== ".") colours.other[f.slice(1)] = (colours.other[f.slice(1)] || 0) + 1; continue; }
          kk[d - 1] = f; colours[f] = (colours[f] || 0) + 1;
        }
        k = kk.join("");
      }
      me = { n: String(name).trim().replace(/\s+/g, " "), p: num(row[ppsCol]), m: m.join(""), k };
      people.push(me);
    }
    const s = rowSessions(row); if (s != null) sumS += s;
    const rv = rowMoney(row); if (rv != null) sumR += rv;
    const p = num(row[ppsCol]);
    if (p != null && s != null) sumPS += p * s;
    if (p != null && p > maxPrice) maxPrice = p;
    const cc = cancelledCol >= 0 ? num(row[cancelledCol]) : null; if (cc != null) sumC += cc;
    const ps = projSCol >= 0 ? num(row[projSCol]) : null;
    const pr = projRCol >= 0 ? num(row[projRCol]) : null;
    if (ps != null) { projS += ps; if (p != null) projPS += ps * p; }
    if (pr != null) projR += pr;
    if ((ps || 0) > 0 || (pr || 0) > 0) projClients++;
    // Each client's own projection (AED): the Projection (AED) cell, or - where that cell is empty
    // though sessions are projected - those sessions at the client's price, which is what the cell
    // computes. The month's projection is the sum of these, so a row whose formula was deleted
    // still counts. Kept per client too (with the client's revenue), so the projection can be
    // checked against the clients it was made for.
    if (projSCol >= 0 || projRCol >= 0) {
      const pp = (pr || 0) > 0 ? pr : (ps || 0) > 0 && p != null ? Math.round(ps * p * 100) / 100 : 0;
      projRow += pp;
      if (me) me.pp = pp;
    }
    if (me) me.r = rv;
    // A client with sessions this month but nothing projected for them: the projection is only
    // partly filled in, or the client joined after it was set. Either way it reads low.
    if (projSCol >= 0 || projRCol >= 0) {
      if ((s || 0) > 0) { projActive++; if (!((ps || 0) > 0) && !((pr || 0) > 0)) projMissing++; }
    }
  }

  // When the money column had no header and its position was inferred, prove it: on a
  // client row, price x sessions should come out at the money figure. Older sheets are laid
  // out more simply than today's, and a wrong column would otherwise pass silently.
  if (moneyGuessed) {
    let checked = 0, agreed = 0;
    for (let r = headerRowIdx + 1; r < clientEnd && checked < 12; r++) {
      const row = arr[r]; if (!row) continue;
      const nm = norm(row[nameCol]);
      if (GROUP_ROW.test(nm)) break;
      if (!isClientRow(row)) continue;
      const price = num(row[ppsCol]), sess = num(row[sessionsCol]), money = num(row[moneyCol]);
      if (price == null || !sess || money == null) continue;
      checked++;
      if (Math.abs(price * sess - money) <= Math.max(5, money * 0.1)) agreed++;
    }
    // No verifiable row either: refuse rather than report a revenue of zero for a month
    // that plainly has sessions in it.
    const unproven = checked === 0 ? sumS > 0 : agreed < Math.ceil(checked * 0.6);
    if (unproven) {
      return { error: "the revenue column could not be identified with confidence — this sheet is laid out differently." };
    }
  }

  const cancelled = (cancelledCol >= 0) ? sumC : null;
  const derived = conductedRow < 0;
  let sessions = derived ? sumS : num(arr[conductedRow][sessionsCol]);
  let revenue = derived ? Math.round(sumR * 100) / 100 : num(arr[conductedRow][moneyCol]);

  // A totals row can hold a zero - or nothing at all - in the money or session cell while the
  // client rows beneath it carry real figures. That is an empty cell, not a total, and taking
  // it at face value reports the coach as having earned nothing: Ivan's sheets read this way
  // for sixteen months. Where the totals row says zero and the clients say otherwise, the
  // clients are believed, and the substitution is reported rather than made quietly.
  const fellBack = [];
  if (!derived) {
    if (!sessions && sumS > 0) { sessions = sumS; fellBack.push("session count"); }
    if (!revenue && sumR > 0) { revenue = Math.round(sumR * 100) / 100; fellBack.push("revenue"); }
  }
  // The sheet's own total can stop short of rows added during the month. Where the caller asks
  // for it (opts.rowsWin: December 2026 onwards, so months finance has closed do not move), the client rows
  // are believed when they add to more, the same rows the month-to-date figure is counted from.
  const shortBy = [];
  if (!derived && opts && opts.rowsWin) {
    if (sumS > (sessions || 0) + 0.01) { shortBy.push(`${sessions || 0} sessions`); sessions = sumS; }
    if (sumR > (revenue || 0) + 5) { shortBy.push(`AED ${Math.round(revenue || 0)}`); revenue = Math.round(sumR * 100) / 100; }
  }
  const rate = (revenue != null && sessions) ? Math.round((revenue / sessions) * 100) / 100 : null;

  const warnings = [];
  const rowsTxt = (a) => `row${a.length > 1 ? "s" : ""} ${a.join(", ")}`;
  if (opts && opts.rowsWin) {          // closed months are not annotated: nothing on them is changed
    if (added.length) warnings.push(`${rowsTxt(added)}: counted from the days marked, though the row is not laid out like the other clients (name, price, or below the client list)`);
    if (byHand.length) warnings.push(`${rowsTxt(byHand)}: the session count on the row is empty, so the days marked were counted`);
    { const np = clientRows.filter(({ row }) => marked(row) != null && num(row[ppsCol]) == null).map((x) => x.r + 1);
      if (np.length) warnings.push(`${rowsTxt(np)}: sessions counted, but there is no price on the row, so no revenue`); }
    if (unread.length) warnings.push(`${rowsTxt(unread)}: days are marked but there is no name or price, so the row was not counted`);
  }
  if (shortBy.length) warnings.push(`the sheet's own total (${shortBy.join(", ")}) misses some client rows, so the rows were added up: ${sumS} sessions, AED ${Math.round(sumR)}`);
  if (fellBack.length) warnings.push(`the totals row carried no ${fellBack.join(" and no ")} — the client rows were added up instead`);
  if (!derived && !fellBack.includes("session count") && sessions != null && Math.abs(sumS - sessions) > 0.5) warnings.push(`sessions: sheet total ${sessions}, client rows add to ${sumS}`);
  if (!derived && !fellBack.includes("revenue") && revenue != null && Math.abs(sumR - revenue) > 5) warnings.push(`revenue: sheet total ${revenue}, client rows add to ${Math.round(sumR)}`);
  // Revenue, reached two independent ways: the money column, and price x sessions off the same
  // rows. They can only disagree if the money column picked up a figure that is not a client's.
  // This is the check that would have caught the salary block being read as a client.
  if (sumPS > 0 && Math.abs(sumR - sumPS) > Math.max(50, sumPS * 0.02)) {
    warnings.push(`revenue does not reconcile: the money column adds to ${Math.round(sumR)}, price x sessions to ${Math.round(sumPS)} — a non-client row may have been counted`);
  }
  // A rate above anything this sheet actually charges means a column was misread. Measured
  // against the sheet's own highest price rather than a fixed band, which was too wide to fire.
  if (rate != null && maxPrice > 0 && rate > maxPrice * 1.25) {
    warnings.push(`rate per session works out at ${Math.round(rate)}, above the highest price on the sheet (${Math.round(maxPrice)}) — check this sheet's columns`);
  }
  if (rate != null && (rate < 20 || rate > 5000)) warnings.push(`rate per session works out at ${Math.round(rate)} — check this sheet's columns`);
  if (sheetCancelled != null && cancelled != null && Math.abs(sheetCancelled - cancelled) > 0.5)
    warnings.push(`cancelled: client rows add to ${cancelled}, the sheet's own total row says ${sheetCancelled}`);

  // The projection is the sum of the client rows - the same rows the revenue comes from - so a
  // projection typed against the Group Training row or below the table is left out, and the
  // sheet's own total is only the check on it. Where there is no money column, the projected
  // sessions are priced at each client's rate, which is exactly what that column computes.
  let projection = null;
  if (projSCol >= 0 || projRCol >= 0) {
    const round = (v) => Math.round(v * 100) / 100;
    projection = {
      s: projSCol >= 0 ? round(projS) : null,
      // Client by client: the Projection (AED) cell, or where it is empty though sessions are
      // projected (its formula missing or deleted), those sessions at the client's price.
      r: projRCol >= 0 || projSCol >= 0 ? round(projRow) : null,
      clients: projClients,
      active: projActive,             // clients with sessions this month
      missing: projMissing,           // ...of whom this many have no projection
      priced: projRCol < 0 || (projR === 0 && projPS > 0),   // true: worked out from projected sessions x price throughout
    };
    if (projRCol >= 0 && projSCol >= 0 && projPS > 0 && projR === 0) {
      warnings.push(`the Projection (AED) column is empty though sessions are projected - used projected sessions x price (${Math.round(projPS)}) instead`);
    } else if (projRCol >= 0 && projSCol >= 0 && projPS > 0 && Math.abs(projR - projPS) > Math.max(50, projPS * 0.02)) {
      warnings.push(`projection does not reconcile: Projection (AED) adds to ${Math.round(projR)}, projected sessions x price to ${Math.round(projPS)}`);
    }
    if (conductedRow >= 0) {
      const tS = projSCol >= 0 ? num(arr[conductedRow][projSCol]) : null;
      const tR = projRCol >= 0 ? num(arr[conductedRow][projRCol]) : null;
      if (tS != null && Math.abs(tS - projS) > 0.5) warnings.push(`projected sessions: sheet total ${tS}, client rows add to ${round(projS)}`);
      if (tR != null && Math.abs(tR - projR) > 5) warnings.push(`projection (AED): sheet total ${Math.round(tR)}, client rows add to ${Math.round(projR)}`);
    }
  }

  // Month to date, counted from the day columns rather than taken from the totals.
  const cutoff = opts && opts.cutoffDay ? Number(opts.cutoffDay) : null;
  let mtd = null;
  if (cutoff) {
    if (!dayCols.length) {
      warnings.push("no row of day numbers (1-31) was found, so a month-to-date figure could not be worked out");
    } else {
      const upTo = dayCols.filter((x) => x.d <= cutoff);
      let mS = 0, mR = 0, mX = 0, marks = 0, odd = 0;
      for (const { row } of clientRows) {
        const price = num(row[ppsCol]);
        for (const { c } of upTo) {
          const v = dayNum(row[c]);
          if (v == null) continue;             // an empty day is simply no session
          marks++;
          // Matching the sheet's own rule: a 1 is a session held, an exact 0 is a session
          // cancelled. Anything else in a day cell is left out of both counts.
          // An online 1+1 session is marked 0.5: two of them for the price of one in person.
          // Any positive value is a session of that weight, so a half counts as half a session
          // and earns half the rate. The old rule wanted 1 or more, so halves were thrown away
          // and reported as unreadable - a whole month of online work could vanish this way.
          if (v > 0) { mS += v; if (price != null) mR += v * price; }
          else if (v === 0) mX += 1;
          else odd++;
        }
      }
      // The sheet's own per-day tally, where it has one, is the check on the count above.
      let tallied = null;
      if (conductedRow >= 0) {
        tallied = 0;
        for (const { c } of upTo) { const v = num(arr[conductedRow][c]); if (v != null) tallied += v; }
      }
      // The client rows are the basis: they are the same cells the revenue and the
      // cancellations come from, so the three always agree with each other. Where the
      // sheet's own day row disagrees, that is reported rather than silently preferred.
      if (tallied != null && Math.abs(tallied - mS) > 0.5) {
        warnings.push(`month to date: the client rows add to ${mS} sessions, the sheet's day row to ${tallied}`);
      }
      mtd = {
        day: cutoff,
        sessions: mS,
        dayRow: tallied,
        revenue: Math.round(mR * 100) / 100,
        cancelled: mX,
        marks,
      };
      if (!marks) warnings.push("month to date: no day cells were filled in up to today");
      if (odd) warnings.push(`month to date: ${odd} day cell(s) held something other than 0 or 1 and were not counted`);
    }
  }

  const salary = salaryLost(arr, opts && opts.errs);
  return { sessions, revenue, cancelled, rate, clients, derived, dayCols: dayCols.length, dayRow: dayRowIdx, mtd, projection, people, days: dayCols.length ? [dayS, dayR.map((v) => Math.round(v * 100) / 100)] : null, colours, warnings, salary };
}

/* Salary lost: the commission a coach would have earned had no session been cancelled without
   charge, minus the commission earned. The sheets that carry it have a "Salary Lost" line under a
   second salary block ("Total Revenue for coach if not wasted"), whose CM is the commission on
   that bigger figure; the CM of the real salary sits in the block to its left. The "Salary Lost"
   cell itself is not used: its formula differs from sheet to sheet (the sign is reversed on some,
   bonuses or group classes are taken off on others), while the two CM figures mean the same on
   every sheet. Returns null when the sheet has no such line; { v } in AED; or { miss } when the
   line is there but a CM is missing or an error. */
export function salaryLost(arr, errs) {
  let at = null;
  for (let r = 0; r < arr.length && !at; r++) { const row = arr[r]; if (!row) continue;
    for (let c = 0; c < row.length; c++) if (norm(row[c]) === "salary lost") { at = { r, c }; break; } }
  if (!at) return null;
  const bad = (r, c) => !!(errs && errs[r] && errs[r][c]);      // #REF!, #VALUE! ... in that cell
  // The figure beside a label: the next cell, or the one after it when the next is empty.
  const right = (r, c, reach) => { const row = arr[r] || [];
    for (let k = c + 1; k <= c + reach; k++) { if (bad(r, k)) return NaN; const v = row[k]; if (v == null || v === "") continue; return typeof v === "number" ? v : num(v); }
    return null; };
  let cmW;                                     // the "if not wasted" CM: above, in the Salary Lost column
  for (let r = at.r - 1; r >= Math.max(0, at.r - 10) && cmW === undefined; r--) if (norm((arr[r] || [])[at.c]) === "cm") cmW = right(r, at.c, 1);
  let cmA;                                     // the real CM: the "CM" label in a column to its left
  for (let r = 0; r < arr.length && cmA === undefined; r++) { const row = arr[r]; if (!row) continue;
    for (let c = Math.max(0, at.c - 10); c < at.c; c++) if (norm(row[c]) === "cm") { cmA = right(r, c, 2); break; } }
  if (cmW === undefined && cmA === undefined) return null;
  const w = cmW ?? null, a = cmA ?? null;
  if (Number.isNaN(w) || Number.isNaN(a)) return { miss: 1, w: null, a: null };
  if (!w && !a) return { v: 0 };                             // no commission either way (fixed salary)
  if (w == null || a == null || (w === 0 && a > 0)) return { miss: 1, w, a };
  const v = w - a;
  if (v < -1) return { miss: 1, w, a };                      // more earned than possible: a typing slip
  return { v: Math.max(0, Math.round(v)) };
}
