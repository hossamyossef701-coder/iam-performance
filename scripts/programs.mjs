// Training programme score (the programme KPI). Rules: claude/programme-kpi-rules.md in the project.
//
// Every coach keeps one workbook, "Client Programs - <Coach>", with one tab per client. A tab is
// read by its labels, never by fixed rows: "Client Name:", "Specific Goal:", "Frequency:",
// "Injuries / Limitations:" in the header; then blocks, each opened by a "Start Date:" row
// (with "Weeks:" and "Days/Wk:") under a "CYCLE ..." title, a "Day / Category / Exercise /
// W1 Load / W1 Reps ..." header, and day sections whose first cell is a weekday. On a day row the
// week's Load column holds the session tick (TRUE / FALSE); the exercise rows below it hold the
// loads and reps.
//
// A session is LOGGED when its day is ticked for that week and at least one exercise of that day
// has a load or reps above 0 for that week. The refresh counts a tab's logged sessions every
// 3 hours and keeps when the count went up (prog-log.enc.json), so coaches never type dates.
import XLSX from "xlsx";
import { words } from "./join.mjs";

const DAYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"];
const clean = (v) => (v == null ? "" : String(v).replace(/\s+/g, " ").trim());
const lab = (v) => clean(v).toLowerCase().replace(/[^a-z/ ]/g, "").trim();
const isDay = (v) => { const s = lab(v); return s.length >= 3 && DAYS.some((d) => s.startsWith(d)) && s.length <= 10; };
const filled = (v) => { if (v == null || v === "" || v === false || v === true) return false; if (typeof v === "number") return v > 0; const s = clean(v); return !!s && !/^0+([.,]0+)?$/.test(s); };
const ticked = (v) => v === true || /^(true|yes|y|✓|✔|x)$/i.test(clean(v));
// Dates are read as Excel serial numbers (exact), never as JS dates (SheetJS can land a few
// seconds before midnight and so on the day before).
const iso = (v) => {
  if (v instanceof Date && !isNaN(v)) return new Date(v.getTime() + 12 * 36e5).toISOString().slice(0, 10);
  if (typeof v === "number" && v > 30000 && v < 80000) { const d = XLSX.SSF.parse_date_code(v); return d ? `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}` : null; }
  return null;
};

// Template copies, scratch tabs and form exports are not client programmes.
export const SKIP_TAB = /^\s*(original|copy of\b|sheet\s*\d*\s*$|form responses|template)/i;
// Tabs a covering coach keeps for a colleague's client ("Cover - Maryam I.") are not scored.
export const COVER_TAB = /^\s*cover\b/i;

// The performance-sheet coach a programme file belongs to: the same name, one typed character
// apart, the same consonants ("Sheilla" / "Shyla"), or the end of the name ("Lara" / "Dilara").
export function coachFor(fileCoach, known) {
  const sq = (s) => String(s || "").toLowerCase().replace(/[^a-z]/g, "");
  const sk = (s) => sq(s).replace(/[aeiouy]/g, "").replace(/(.)\1+/g, "$1");
  const f = sq(fileCoach); if (!f) return null;
  const near = (a, b) => { if (Math.abs(a.length - b.length) > 1) return false; let i = 0, j = 0, n = 0; while (i < a.length && j < b.length) { if (a[i] === b[j]) { i++; j++; continue; } if (++n > 1) return false; if (a.length > b.length) i++; else if (a.length < b.length) j++; else { i++; j++; } } return n + (a.length - i) + (b.length - j) <= 1; };
  for (const test of [(k) => sq(k) === f, (k) => near(sq(k), f), (k) => sk(k) === sk(fileCoach) && sk(k).length >= 3, (k) => f.length >= 4 && (sq(k).endsWith(f) || sq(k).startsWith(f))]) {
    const hit = known.filter(test); if (hit.length === 1) return hit[0];
  }
  return null;
}

// The coach's name from the file name: the text after the last dash ("Client Programs - Andrew").
export function coachFromProgramFile(name) {
  const base = String(name || "").replace(/\.[a-z0-9]+$/i, "");
  const parts = base.split(/\s[-–—]\s|-(?=[^-]*$)/);
  return clean(parts[parts.length - 1]);
}

function valueRight(row, c, max = 8) {
  for (let j = c + 1; j < Math.min(row.length, c + 1 + max); j++) { const v = row[j]; if (v != null && clean(v) !== "") return v; }
  return null;
}

export function parseProgramSheet(arr, tabName) {
  const tab = clean(tabName);
  if (SKIP_TAB.test(tab)) return { tab, skip: "template" };
  if (COVER_TAB.test(tab)) return { tab, skip: "cover" };
  const head = { name: null, goal: null, freq: null, inj: null };
  // A header value that is still the template's prompt ("[e.g. Fat loss + strength]") or the next
  // label ("Specific Goal:") is not filled in.
  const real = (v) => { const s = clean(v); return s && !/^\[.*\]$/.test(s) && !/^\[(e\.g|list|client|general)/i.test(s) && !/:$/.test(s) ? s : null; };
  const blocks = [];
  for (let r = 0; r < arr.length; r++) {
    const row = arr[r] || [];
    for (let c = 0; c < Math.min(row.length, 20); c++) {
      const s = lab(row[c]); if (!s) continue;
      if (r < 12) {
        if (s.startsWith("client name")) { const v = clean(String(valueRight(row, c, 3) || "").replace(/\[client full name\]/i, "")); head.name = v && !/:$/.test(v) ? clean(v.replace(/[\[\]]/g, "")) || null : null; }
        else if (s.startsWith("specific goal") || s.startsWith("goal")) head.goal = real(valueRight(row, c, 3));
        else if (s.startsWith("frequency")) head.freq = real(valueRight(row, c, 3));
        else if (s.startsWith("injur")) head.inj = real(valueRight(row, c, 3));
      }
      if (s.startsWith("start date")) {
        const b = { row: r, label: null, start: iso(valueRight(row, c, 3)), weeks: null, days: null };
        for (let j = c + 1; j < Math.min(row.length, c + 12); j++) {
          const t = lab(row[j]);
          if (t.startsWith("weeks")) { const v = Number(valueRight(row, j, 2)); b.weeks = isFinite(v) && v > 0 ? v : null; }
          if (t.startsWith("dayswk") || t.startsWith("days/wk") || t.startsWith("days per")) { const v = Number(valueRight(row, j, 2)); b.days = isFinite(v) && v > 0 ? v : null; }
        }
        for (let up = r - 1; up >= Math.max(0, r - 3); up--) { const t = (arr[up] || []).map(clean).find((x) => /cycle|block|phase|program/i.test(x)); if (t) { b.label = t; break; } }
        blocks.push(b);
        break;
      }
    }
  }
  if (!blocks.length) return { tab, ...head, blocks: [], logged: 0, broken: "no block with a \"Start Date:\" row" };
  // Each block: its week columns, then its day sections.
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i], end = i + 1 < blocks.length ? blocks[i + 1].row - 3 : arr.length;
    let hdr = -1; const wk = {};
    for (let r = b.row + 1; r < Math.min(end, b.row + 4); r++) {
      const row = arr[r] || [];
      row.forEach((v, c) => { const m = /^w\s*(\d+)\s*(load|reps?)$/i.exec(clean(v)); if (m) { const n = +m[1]; (wk[n] = wk[n] || {})[/^l/i.test(m[2]) ? "load" : "reps"] = c; hdr = r; } });
    }
    b.wks = Object.keys(wk).length;
    b.logs = []; b.ticks = 0;
    if (hdr < 0) { b.broken = "no W1 Load / W1 Reps header"; continue; }
    let r = hdr + 1;
    while (r < end) {
      const row = arr[r] || [];
      if (!isDay(row[0])) { r++; continue; }
      const day = lab(row[0]).slice(0, 3);
      let e = r + 1; while (e < end && !isDay((arr[e] || [])[0])) e++;
      for (const n of Object.keys(wk).map(Number)) {
        const col = wk[n]; if (col.load == null) continue;
        if (!ticked(row[col.load])) continue;
        b.ticks++;
        let has = false;
        for (let x = r + 1; x < e && !has; x++) { const er = arr[x] || []; if (filled(er[col.load]) || (col.reps != null && filled(er[col.reps]))) has = true; }
        if (has) b.logs.push(day + n);
      }
      r = e;
    }
  }
  const logged = blocks.reduce((t, b) => t + (b.logs ? b.logs.length : 0), 0);
  return {
    tab, ...head, logged,
    blocks: blocks.map((b) => ({ label: b.label, start: b.start, weeks: b.weeks, days: b.days, inUse: b.ticks > 0, logged: b.logs ? b.logs.length : 0, ...(b.broken ? { broken: b.broken } : {}) })),
  };
}

// The template's own start date (the "Original" tab, else 1 Jan 2026) left in a block counts as
// no start date: the coach never set it.
export function readProgramWorkbook(buf) {
  const wb = XLSX.read(buf, { type: "buffer" });
  const tabs = wb.SheetNames.map((n) => parseProgramSheet(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }), n));
  const orig = wb.SheetNames.find((n) => /^\s*original\s*$/i.test(n));
  let dflt = "2026-01-01";
  if (orig) { const o = parseProgramSheet(XLSX.utils.sheet_to_json(wb.Sheets[orig], { header: 1, raw: true, defval: null }), "x"); if (o.blocks && o.blocks[0] && o.blocks[0].start) dflt = o.blocks[0].start; }
  for (const t of tabs) for (const b of t.blocks || []) if (b.start === dflt) { b.start = null; b.dflt = true; }
  return tabs;
}

/* ---- Matching tabs to the clients on the coach's own performance sheet ----
   Titles ("Sir", "Dr.", "Captain"), package notes ("(24)", "- 12 sessions") and spacing in
   "Al"/"El" names aside, a tab (its "Client Name:" cell first, then its tab name) matches the
   one client of that coach it fits best: the same words; or every word the start of a word of
   the other (an initial counts: "A. ISTATIEH" = "Ahmad Istatieh") with the first names agreeing;
   or the same letters but for one or two typing slips ("Jryki" / "Jyrki", "Kebali" / "Keballi").
   A tie, or no fit, goes on a list for a person to confirm once. The same client written twice
   on the sheet ("Mahir Al Hilali (12)" and "(24)") is one client. */
const TAB_TITLES = new Set(["captain", "capt", "sheikh", "sheikha", "shaikh", "atty", "eng", "coach", "dr", "sir", "mr", "mrs", "ms", "miss", "madam", "sessions", "session", "pkg", "package"]);
export function clientWords(n) {
  const w = words(n).filter((x) => !TAB_TITLES.has(x));
  const out = [];
  for (let i = 0; i < w.length; i++) { if ((w[i] === "al" || w[i] === "el") && i + 1 < w.length) { out.push(w[i] + w[i + 1]); i++; } else out.push(w[i]); }
  return out;
}
export const clientKey = (n) => clientWords(n).join(" ");
function osa(a, b) {   // edit distance, a swap of two letters counting as one slip
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i, ...Array(b.length).fill(0)]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) {
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
  }
  return d[a.length][b.length];
}
const slips = (len) => (len >= 12 ? 2 : len >= 5 ? 1 : 0);
const tok = (w, x) => x === w || (w.length === 1 && x.startsWith(w)) || (w.length >= 3 && x.startsWith(w)) || (Math.min(w.length, x.length) >= 5 && osa(w, x) <= 1);
function fitOne(t, c) {     // every word of t finds its own word of c
  const used = new Set();
  for (const w of t) { const j = c.findIndex((x, k) => !used.has(k) && tok(w, x)); if (j < 0) return 0; used.add(j); }
  if (t.length === 1) return tok(t[0], c[0]) || c.includes(t[0]) ? 1 : 0;
  return tok(t[0], c[0]) ? 2 : 1;
}
function fit(t, c) {
  if (!t.length || !c.length) return 0;
  if (t.join(" ") === c.join(" ")) return 4;
  const a = t.join(""), b = c.join("");
  if (osa(a, b) <= slips(Math.min(a.length, b.length))) return 3;
  return Math.max(fitOne(t, c), fitOne(c, t) ? Math.min(fitOne(c, t), 1.5) : 0);
}
export function matchTabs(tabs, clients, links = {}) {
  const seen = new Map();
  for (const n of clients) { const k = clientKey(n); if (k && !seen.has(k)) seen.set(k, n); }
  const C = [...seen.entries()].map(([k, n]) => ({ k, n, w: k.split(" ") }));
  const byClient = {}, tabOf = {}, unmatched = [];
  const order = tabs.map((t, i) => i).filter((i) => !tabs[i].skip && !tabs[i].broken);
  // Best fit first, so a strong match is never taken by a weaker one.
  const cand = order.map((i) => {
    const t = tabs[i];
    const link = links[clientKey(t.tab)];
    if (link) { const c = C.find((x) => x.k === clientKey(link)); if (c) return { i, best: 9, who: [c.k] }; }
    for (const src of [t.name, t.tab]) {
      const w = clientWords(src); if (!w.length) continue;
      let best = 0, who = [];
      for (const c of C) { const f = fit(w, c.w); if (f > best) { best = f; who = [c.k]; } else if (f && f === best) who.push(c.k); }
      if (best >= 2 && who.length === 1) return { i, best, who };
      if (src === t.tab) return { i, best, who };
    }
    return { i, best: 0, who: [] };
  }).sort((a, b) => b.best - a.best);
  for (const x of cand) {
    const t = tabs[x.i];
    if (x.best && x.who.length === 1 && byClient[x.who[0]] == null) { byClient[x.who[0]] = x.i; tabOf[x.i] = x.who[0]; continue; }
    unmatched.push({ tab: t.tab, name: t.name || null, why: !x.best ? "no client of this coach in the last 3 months fits" : x.who.length > 1 ? "fits " + x.who.length + " clients" : "another tab already matched that client" });
  }
  return { byClient, tabOf, unmatched, names: Object.fromEntries(C.map((c) => [c.k, c.n])) };
}

/* ---- The logging record (kept encrypted between refreshes) ----
   state = { v: 1, from: <ISO time tracking started>, tabs: { "<coach>|<tab key>": { seen: <ISO first seen>,
   log: [[<ISO lower bound>, <ISO seen>, <count>], ...] } } }
   The lower bound is when the change can first have happened: the previous read, which on the
   3-hour schedule is at most about 4 hours earlier. A coach is given that benefit. */
export const READ_GAP_H = 4;
export function updateLog(state, coach, tabs, nowIso) {
  const st = state && state.v === 1 ? state : { v: 1, from: nowIso, tabs: {} };
  let changed = !state || state.v !== 1;
  const lower = new Date(Math.max(Date.parse(st.from), Date.parse(nowIso) - READ_GAP_H * 36e5)).toISOString();
  for (const t of tabs) {
    if (t.skip || t.broken) continue;
    const key = coach + "|" + words(t.tab).join(" ");
    let e = st.tabs[key];
    if (!e) { e = st.tabs[key] = { seen: nowIso, first: nowIso === st.from ? st.from : lower, log: [[nowIso === st.from ? st.from : lower, nowIso, t.logged]] }; changed = true; continue; }
    const last = e.log[e.log.length - 1];
    if (last[2] !== t.logged) { e.log.push([lower, nowIso, t.logged]); changed = true; }
  }
  return { state: st, changed };
}

/* ---- Scoring one coach-month ----
   sessions: from the coach's performance sheet, every day with a session (1, 0.5, 2...) for a
   client, in order, as { client, date, colour }. Left out before this: cover (orange), assessments
   (blue), charged cancellations (yellow), cancellations, group training.
   Each scored session gets: gate (a tab within 48 hours of the end of the session day, else 0), logged on
   time 60, programme current 25, setup complete 15. */
export const LOG_HOURS = 48;   // a session must be on the tab and logged within 48 hours of the end of its day
export const GRACE_DAYS = 14, BREAK_DAYS = 84, MAX_WEEKS = 16, EXTRA_WEEKS = 2;
const dayN = (d) => Date.parse(d + "T00:00:00Z") / 864e5;
const endOfDubaiDay = (d) => new Date(Date.parse(d + "T23:59:59+04:00")).toISOString();

// The programme in force on a day: the latest group of blocks started within 2 weeks of each
// other, whose start is on or before the day. Its length = the Weeks on its first block (at most 16).
export function programmeOn(tab, date) {
  const starts = tab.blocks.filter((b) => b.start && b.start <= date).sort((a, b) => (a.start < b.start ? -1 : 1));
  if (!starts.length) return null;
  const last = starts[starts.length - 1];
  const group = starts.filter((b) => dayN(last.start) - dayN(b.start) <= 14);
  const first = group[0];
  const w = group.map((b) => b.weeks).find((x) => x > 0);
  return { start: first.start, weeks: Math.min(MAX_WEEKS, w || MAX_WEEKS), weeksSet: !!w };
}
// What is missing from a tab's setup (empty = complete).
// Judged on the newest programme only: blocks above the latest start date are history (a tab can
// run to hundreds of rows), so an old block without a date costs nothing; a block in use below
// the latest dated one, with no date of its own, is a new programme whose start was not set.
export function setupGaps(tab) {
  const g = [], used = tab.blocks.filter((b) => b.inUse);
  let lastDated = -1; tab.blocks.forEach((b, i) => { if (b.start && (lastDated < 0 || b.start >= tab.blocks[lastDated].start)) lastDated = i; });
  if (!used.length) g.push("no session ticked yet");
  else if (lastDated < 0 || tab.blocks.some((b, i) => i > lastDated && b.inUse && !b.start)) g.push("the newest block has no start date");
  const p = programmeOn(tab, "9999-12-31"); if (!p || !p.weeksSet) g.push("no Weeks on the programme");
  if (!tab.goal) g.push("goal"); if (!tab.freq) g.push("frequency"); if (!tab.inj) g.push("injuries");
  return g;
}
export const setupComplete = (tab) => setupGaps(tab).length === 0;

// all: every session of the coach (any month), sorted by date, for first-session, break and
// working-day checks. month: "YYYY-MM". tabs: the coach's parsed tabs. match: matchTabs result.
// log: the logging record. coach: name. nowIso: the time of this read.
// own(clientKey): true when the Clients file lists the client under this coach, false when it does
// not (a cover, or a new client not entered yet), null when unknown. A session with no tab for a
// client who is not the coach's own is not scored: it is counted apart (notOwn) and listed.
export function scoreCoachMonth({ all, work: workIn, month, tabs, match, log, coach, nowIso, own }) {
  const work = workIn || [...new Set(all.map((s) => s.date))].sort();
  const nextWork = (d) => work.find((x) => x > d) || null;
  const byClient = {};
  all.forEach((s) => (byClient[s.client] = byClient[s.client] || []).push(s));
  const from = log && log.from ? log.from.slice(0, 10) : null;
  const rows = {}; let pts = 0, n = 0, pending = 0;
  const c = { logged: 0, current: 0, setup: 0, grace: 0, noTab: 0, notOwn: 0, cov: 0 };
  for (const client of Object.keys(byClient)) {
    const list = byClient[client];
    const ti = match.byClient[client], tab = ti != null ? tabs[ti] : null;
    const key = tab ? coach + "|" + words(tab.tab).join(" ") : null, rec = key && log ? log.tabs[key] : null;
    const base = rec ? (rec.first <= (log.from || rec.first) ? rec.log[0][2] : 0) : 0;
    let start = null, prev = null, k = 0;   // k = sessions since logging was first seen
    for (const s of list) {
      if (!prev || dayN(s.date) - dayN(prev) >= BREAK_DAYS) start = s.date;     // first session, or back after a long break
      prev = s.date;
      const counted = from && s.date > from;
      if (counted) k++;
      if (s.date.slice(0, 7) !== month) continue;
      if (s.cover) { const rc = rows[client] = rows[client] || { client, tab: tab ? tab.tab : null, n: 0, pts: 0, late: 0, noTab: 0, old: 0, grace: 0, pend: 0, notOwn: 0, setup: tab ? setupGaps(tab) : [] }; rc.cov = (rc.cov || 0) + 1; c.cov++; continue; }
      const r = rows[client] = rows[client] || { client, tab: tab ? tab.tab : null, n: 0, pts: 0, late: 0, noTab: 0, old: 0, grace: 0, pend: 0, notOwn: 0, setup: tab ? setupGaps(tab) : [] };
      if (dayN(s.date) - dayN(start) < GRACE_DAYS) { r.grace++; c.grace++; continue; }
      // Deadline: 48 hours after the end of the session day (Dubai time), for the tab and the log.
      const due = new Date(Date.parse(endOfDubaiDay(s.date)) + LOG_HOURS * 36e5).toISOString();
      // Has a programme: the tab was there by the deadline.
      const hasTab = tab && rec && (rec.first <= (log.from || "") || !due || rec.first <= due);
      if (!hasTab) {
        if (!tab && own && own(client) === false) { r.notOwn++; c.notOwn++; continue; }
        if (!due || due > nowIso) { if (!tab) { r.pend++; pending++; continue; } }
        r.n++; n++; r.noTab++; c.noTab++; continue;
      }
      // Logged on time: the k-th session since tracking began is logged when the tab's count has
      // grown by k; the change is dated at its lower bound.
      let at = null;
      if (counted) { for (const e of rec.log) if (e[2] - base >= k) { at = e[0]; break; } }
      if (counted && at == null && (!due || due > nowIso)) { r.pend++; pending++; continue; }   // not logged yet, still in time
      let p = 0;
      const onTime = counted ? (at != null && due != null && at <= due) : null;
      if (onTime) { p += 60; c.logged++; } else if (counted) r.late++;
      // Programme current: weeks trained since the programme start, no more than its length + 2,
      // and the programme starts after a long break if there was one.
      const pr = programmeOn(tab, s.date);
      if (pr && pr.start >= start) {
        const wks = new Set(list.filter((x) => x.date >= pr.start && x.date <= s.date).map((x) => Math.floor((dayN(x.date) - dayN(pr.start)) / 7)));
        if (wks.size <= pr.weeks + EXTRA_WEEKS) { p += 25; c.current++; } else r.old++;
      } else r.old++;
      if (setupComplete(tab)) { p += 15; c.setup++; }
      // Sessions before logging was tracked are scored on the other two checks only, out of 40.
      const scale = counted ? 1 : 100 / 40;
      r.n++; n++; r.pts += p * scale; pts += p * scale;
    }
  }
  return { pct: n ? pts / n : null, n, pts, pending, counts: c, rows: Object.values(rows) };
}

/* ---- The whole read: programme files + coach sheets -> scores ----
   files: [{ name, buf, folder }] from the programmes folder. periods: the coach sheets as read
   (each coach-month's cl rows: [name, price, marks, colours, ...]). Returns the scores for every
   month from FIRST_MONTH, a report of what was read (no client names outside the DATA file), and
   the logging record to save. */
export const FIRST_MONTH = "2026-12";
const wOf = (ch) => (ch === "1" || ch === "x" ? 1 : ch === "h" ? 0.5 : ch >= "2" && ch <= "9" ? +ch : 0);
export function sessionsOf(periods, coach, now, today) {
  const out = [], work = new Set();
  for (const p of Object.keys(periods).sort()) {
    const v = periods[p] && periods[p][coach]; if (!v || !v.cl) continue;
    for (const row of v.cl) {
      const m = row[2] || "", k = row[3] || "", key = clientKey(row[0]);
      for (let i = 0; i < m.length; i++) {
        if (p === now && i + 1 > today) break;
        // C: covered by a colleague while this coach was away. Not scored, but kept so the
        // sets and reps the coach logs for it on return are not taken for later sessions.
        if (m[i] === "c") { if (key) out.push({ client: key, name: row[0], date: p + "-" + String(i + 1).padStart(2, "0"), cover: true }); continue; }
        if (!(wOf(m[i]) > 0)) continue;
        const col = k[i] || "", date = p + "-" + String(i + 1).padStart(2, "0");
        if (col !== "y") work.add(date);                       // a day the coach worked
        if (col === "o" || col === "b" || col === "y" || !key) continue;   // cover, assessment, charged cancellation
        out.push({ client: key, name: row[0], date });
      }
    }
  }
  out.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
  return { sessions: out, work: [...work].sort() };
}
// rosters: the Clients file's list by coach ({ coach: [[name, status]] }, status a/s active,
// r renewal due, n not started, e ended), or null when the Clients file was not read.
// Loose on purpose: the Clients file has full names ("Rouba Al Rostmani"), the sheets and tabs
// often the first name alone ("Rouba (24)", "Rouba"). One name fitting the other is enough here,
// so a client is never flagged as having no tab, or her sessions treated as not the coach's own,
// only because one side has the surname and the other does not.
const fitsName = (a, b) => { const x = clientWords(a), y = clientWords(b); return fit(x, y) >= 1 || fit(y, x) >= 1; };
export function buildProgramScores({ files, periods, now, today, state, nowIso, known, links = {}, rosters = null, firstMonth = FIRST_MONTH }) {
  const report = { from: null, files: [] }, scores = {};
  let st = state && state.v === 1 ? state : null, changed = false;
  const byCoach = {};
  for (const f of files) {
    const fc = coachFromProgramFile(f.name), coach = coachFor(fc, known);
    const fr = { file: f.name, coach: coach || null, fileCoach: fc, folder: f.folder || null, tabs: 0, matched: 0, unmatched: [], broken: [], skipped: 0 };
    report.files.push(fr);
    if (f.folder) { fr.ignored = "in a subfolder"; continue; }
    if (!coach) { fr.ignored = "no coach sheet for this name"; continue; }
    if (byCoach[coach]) { fr.ignored = "a second file for this coach"; continue; }
    let tabs; try { tabs = readProgramWorkbook(f.buf); } catch { fr.ignored = "could not be read as Excel"; continue; }
    byCoach[coach] = { tabs, fr };
    fr.tabs = tabs.filter((t) => !t.skip).length; fr.skipped = tabs.filter((t) => t.skip).length;
    fr.broken = tabs.filter((t) => t.broken).map((t) => ({ tab: t.tab, why: t.broken }));
    const u = updateLog(st, coach, tabs, nowIso); st = u.state; changed = changed || u.changed;
  }
  if (!st) { st = { v: 1, from: nowIso, tabs: {} }; changed = true; }
  report.from = st.from;
  const months = Object.keys(periods).filter((p) => p >= firstMonth && p <= now).sort();
  for (const coach of Object.keys(byCoach)) {
    const { tabs, fr } = byCoach[coach];
    const { sessions, work } = sessionsOf(periods, coach, now, today);
    // Tabs are matched against the clients of the last 3 months, so an old client of the same
    // first name does not make a tie.
    const since = new Date(Date.parse(now + "-01T00:00:00Z") - 62 * 864e5).toISOString().slice(0, 7);
    const names = new Set();
    for (const p of Object.keys(periods)) if (p >= since && p <= now) { const v = periods[p][coach]; if (v && v.cl) v.cl.forEach((row) => names.add(row[0])); }
    // Links confirmed on the Head coach page win over the guess.
    const lk = links[coach] || {};
    const match = matchTabs(tabs, [...names], lk);
    fr.matched = Object.keys(match.tabOf).length; fr.unmatched = match.unmatched;
    // The coach's clients of the last 3 months, for linking a tab by hand; and the tabs linked so.
    fr.clients = [...names].sort();
    fr.linked = tabs.filter((t, i) => match.tabOf[i] != null && lk[clientKey(t.tab)]).map((t) => ({ tab: t.tab, client: lk[clientKey(t.tab)] }));
    // The Clients file: whose clients are this coach's own, and which of the active ones have no tab.
    const rl = rosters ? (rosters[coach] || []) : null, ownCache = {};
    const own = rl ? (k) => (k in ownCache ? ownCache[k] : (ownCache[k] = rl.some((x) => fitsName(x[0], k)))) : null;
    if (rl) {
      // Every client tab counts, matched or not: a tab is there even when the dashboard could not
      // decide which sheet client it belongs to.
      const tabNames = tabs.flatMap((t, i) => t.skip ? [] : [t.tab, t.name, match.tabOf[i] != null ? match.names[match.tabOf[i]] : null].filter(Boolean));
      const first = {}; for (const x of sessions) if (!first[x.client]) first[x.client] = x.date;
      fr.activeNoTab = rl.filter((x) => (x[1] === "a" || x[1] === "s") && !tabNames.some((n) => fitsName(x[0], n)))
        .map((x) => { const k = Object.keys(first).find((q) => fitsName(x[0], q)); const d = k ? first[k] : null;
          return { client: x[0], since: d, grace: !!d && dayN(nowIso.slice(0, 10)) - dayN(d) < GRACE_DAYS }; });
    }
    for (const p of months) {
      if (!(periods[p] && periods[p][coach])) continue;
      const r = scoreCoachMonth({ all: sessions, work, month: p, tabs, match, log: st, coach, nowIso, own });
      if (r.n || r.pending) (scores[p] = scores[p] || {})[coach] = { pct: r.pct == null ? null : Math.round(r.pct * 10) / 10, n: r.n, pts: Math.round(r.pts), pending: r.pending, counts: r.counts,
        rows: r.rows.map((x) => ({ ...x, client: match.names[x.client] || x.client, pts: Math.round(x.pts) })) };
    }
  }
  return { scores, report, state: st, changed };
}
