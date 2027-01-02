// Runs before every refresh. These are not anybody's real sheets: each case is a LAYOUT
// FAMILY the parser must handle, written from scratch. If a change to the parser breaks one,
// the job stops here rather than publishing figures nobody has checked.
import { buildClientsModel } from "./clients-model.mjs";
import { parseCoachSheet, monthTabs, sheetNameToPeriod, colourFamily, salaryLost } from "./parse.mjs";
import { parseAssessments, monthToPeriod } from "./assess.mjs";
import { buildOverview, convWithoutPackage } from "./join.mjs";
import { guardProjections, addNewBusiness } from "./projection.mjs";
import { parseProgramSheet, matchTabs, coachFor, updateLog, scoreCoachMonth, coachFromProgramFile } from "./programs.mjs";

const W = 48;
const row = (pairs) => { const r = Array(W).fill(null); for (const [i, v] of pairs) r[i] = v; return r; };
const days = (at, n = 31, from = 1) => Array.from({ length: n }, (_, i) => [at + i, from + i]);
const marks = (at, list) => list.map((d) => [at + d - 1, 1]);

let failures = 0;
function check(name, got, want) {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if (!ok) { failures++; console.error(`FAIL ${name}\n  expected ${JSON.stringify(want)}\n  got      ${JSON.stringify(got)}`); }
  else console.log(`pass  ${name}`);
}
const totals = (r) => (r.error ? { error: r.error } : { s: r.sessions, r: Math.round(r.revenue), x: r.cancelled });

/* 1. A totals row that is labelled, with PPS/TA headers and a cancelled column. */
{
  const sheet = [
    row([[2, "Mon"]]),
    row([[0, "Commitment %"], [1, "Client Name"], ...days(2), [34, "PPS"], [36, "TA"], [40, "Cancelled Sessions"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [40, 1], ...marks(2, [1, 3, 5, 7])]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], [40, 0], ...marks(2, [2, 4])]),
    row([[1, "Group Training"], [35, 9]]),
    row([[1, "Conducted Sessions / Day"], [35, 6], [36, 1700]]),
  ];
  check("labelled totals row", totals(parseCoachSheet(sheet)), { s: 6, r: 1700, x: 1 });
}

/* 2. No totals row at all: the client rows are the total. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Clients"], ...days(2), [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200]]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500]]),
    row([[1, "Group Classes"], [35, 9]]),
    row([[1, "First Session"]]),
  ];
  check("no totals row", totals(parseCoachSheet(sheet)), { s: 6, r: 1700, x: null });
}

/* 3. Price headed differently and the money column unheaded, two columns along. */
{
  const sheet = [
    row([[0, "CLIENTS"], ...days(1), [33, "Price PS"]]),
    row([[0, "Ann"], [33, 250], [34, 4], [35, 1000], ...marks(1, [2, 4])]),
    row([[0, "GROUP SESSIONS"], [34, 0], [35, 0]]),
  ];
  check("unheaded money column", totals(parseCoachSheet(sheet)), { s: 4, r: 1000, x: null });
}

/* 4. The same, but the money column holds something else: it must refuse, not guess. */
{
  const sheet = [
    row([[0, "CLIENTS"], ...days(1), [33, "Price PS"]]),
    row([[0, "Ann"], [33, 250], [34, 4], [35, 99999], ...marks(1, [2])]),
  ];
  const r = parseCoachSheet(sheet);
  check("refuses an unproven money column", !!r.error, true);
}

/* 5. Typos and stray spaces in every label. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Clinet  Name"], ...days(2), [34, "PPS "], [36, "TA"], [40, "Cancelled Session"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [40, 2]]),
    row([[1, "Conducted  Sesssions / Day"], [35, 4], [36, 1200]]),
  ];
  check("typos tolerated", totals(parseCoachSheet(sheet)), { s: 4, r: 1200, x: 2 });
}

/* 6. Day numbers on the row above the header, weekdays above those. */
{
  const sheet = [
    row(days(2).map(([c]) => [c, "Mon"])),
    row(days(2)),
    row([[0, "Commitment %"], [1, "Client Name"], [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 300], [35, 3], [36, 900], ...marks(2, [1, 2, 20])]),
    row([[1, "Group Training"], [35, 0]]),
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 10 });
  check("day row above the header", { cols: r.dayCols, mtd: r.mtd && r.mtd.sessions }, { cols: 31, mtd: 2 });
}

/* 7. Day headers that are real dates rather than numbers. */
{
  const sheet = [
    row(Array.from({ length: 30 }, (_, i) => [i + 2, new Date(2026, 9, i + 1)])),
    row([[0, "Commitment %"], [1, "Client Name"], [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 300], [35, 2], [36, 600], ...marks(2, [1, 15])]),
    row([[1, "Group Training"], [35, 0]]),
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 10 });
  check("dates as day headers", { cols: r.dayCols, mtd: r.mtd && r.mtd.sessions }, { cols: 30, mtd: 1 });
}

/* 8. Month to date: bookings ahead are excluded, zeros are cancellations. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Client Name"], ...days(2), [34, "PPS"], [36, "TA"], [40, "Cancelled Sessions"]]),
    // day 1 held, day 2 cancelled, days 5 and 25 held, days 28 and 30 booked ahead
    row([[1, "Ann"], [34, 300], [35, 5], [36, 1500], [40, 2], [2, 1], [3, 0], [6, 1], [26, 1], [29, 1], [31, 1]]),
    row([[1, "Group Training"], [35, 0]]),
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 27 });
  check("month to date excludes bookings ahead",
    { s: r.mtd.sessions, r: r.mtd.revenue, x: r.mtd.cancelled, whole: r.sessions },
    { s: 3, r: 900, x: 1, whole: 5 });
  check("each client's days are kept, one character a day",
    r.people.map((x) => [x.n, x.p, x.m]), [["Ann", 300, "10..1" + ".".repeat(19) + "1..1.1."]]);
}

/* 9. A sheet with no calendar at all: no month-to-date figure, and it says so. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Client Name"], [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200]]),
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 27 });
  check("no calendar leaves no to-date figure", { mtd: r.mtd, warned: r.warnings.some((w) => /day numbers/.test(w)) }, { mtd: null, warned: true });
}

/* 9b. The totals row carries no label, and a salary block sits below the clients. This is the
   April 2026 shape: the client block has no end, so the parser used to walk on into the block
   beneath and read its TOT as a thirteenth client - revenue 63,402 against the sheet's 37,839.
   The rows below the clients must contribute nothing. */
{
  const sheet = [
    row([[0, "Committment %"], [1, "Clients"], ...days(2, 30), [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], ...marks(2, [1, 3, 5, 7])]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], ...marks(2, [2, 4])]),
    row([[0, 0.846], ...days(2, 30).map(([i]) => [i, 1]), [35, 6], [36, 1700]]),  // totals row, no label
    row([[1, "First Session"], [34, "BS"], [36, 12000]]),
    row([[1, "Cover"], [34, "CM"], [36, 13244]]),
    row([[1, "Rewarded Session"], [34, "TOT"], [36, 25563]]),    // the row that used to slip in
  ];
  check("salary block below the clients is not revenue",
        totals(parseCoachSheet(sheet)), { s: 6, r: 1700, x: null });
}

/* 8b. Online 1+1 sessions are marked 0.5 - two of them for the price of one in person. Half a
   session counts as half, earns half the rate, and is never treated as an unreadable cell. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Client Name"], ...days(2), [34, "PPS"], [36, "TA"]]),
    // two in person, three online halves, one cancelled - 3.5 sessions at 300
    row([[1, "Ann"], [34, 300], [35, 3.5], [36, 1050], [2, 1], [3, 0.5], [4, 0.5], [5, 1], [6, 0.5], [7, 0]]),
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 27 });
  check("half sessions count as half",
        { s: r.mtd.sessions, r: r.mtd.revenue, x: r.mtd.cancelled },
        { s: 3.5, r: 1050, x: 1 });
  check("...and are not called unreadable",
        r.warnings.some((w) => /other than 0 or 1/.test(w)), false);
}

/* 9c. The totals row is there but its money and session cells are zero, while the client rows
   below hold real figures - Ivan's sheets for sixteen months. A zero there is an empty cell,
   not a total: believing it reported his revenue as nothing. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Clients"], ...days(2), [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 250], [35, 8], [36, 2000], ...marks(2, [1, 3, 5, 7, 9, 11, 13, 15])]),
    row([[1, "Ben"], [34, 250], [35, 5], [36, 1250], ...marks(2, [2, 4, 6, 8, 10])]),
    row([[1, "Conducted Sessions / Day"], [35, 0], [36, 0]]),
  ];
  const r = parseCoachSheet(sheet);
  check("zero totals row falls back to the client rows", totals(r), { s: 13, r: 3250, x: null });
  check("...and says so", r.warnings.some((w) => /client rows were added up instead/.test(w)), true);
}

/* 9d. A coach who genuinely did nothing stays at zero - the fallback must not invent figures. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Clients"], ...days(2), [34, "PPS"], [36, "TA"]]),
    row([[1, "Ann"], [34, 250], [35, 0], [36, 0]]),
    row([[1, "Conducted Sessions / Day"], [35, 0], [36, 0]]),
  ];
  check("an empty month stays empty", totals(parseCoachSheet(sheet)), { s: 0, r: 0, x: null });
}

/* 9e. The Nov 2026 layout: Projected Sessions and Projection (AED) after TA, Rewards after those,
   the totals row summing both, and the progress % on the row beneath it. The projection is the
   client rows; the % row and the Group Training row add nothing; the rest of the sheet reads as
   before. */
const PROJ_HEAD = [[0, "Commitment %"], [1, "Client Name"], ...days(2, 30), [34, "PPS"], [36, "TA"],
                   [38, "Projected Sessions"], [39, "Projection\n(AED)"], [40, "Rewards (AED)"], [41, "Rwd Session"]];
{
  const sheet = [
    row([[1, "Sun"]]),
    row(PROJ_HEAD),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [38, 12], [39, 3600], [40, 60], ...marks(2, [1, 3, 5, 7])]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], [38, 8], [39, 2000], [40, 48], ...marks(2, [2, 4])]),
    row([[1, "Cy"], [34, 280], [35, 0], [36, 0]]),                       // no projection typed: still a client
    row([[1, "Group Training"], [35, 0], [38, 4]]),                       // must not join the projection
    row([[1, "Conducted Sessions / Day"], [35, 6], [36, 1700], [38, 24], [39, 5600]]),
    row([[39, 0.3036]]),                                                  // the progress % row
  ];
  const r = parseCoachSheet(sheet, { cutoffDay: 10 });
  check("projection read from the client rows", { ...totals(r), p: r.projection },
        { s: 6, r: 1700, x: null, p: { s: 20, r: 5600, clients: 2, active: 2, missing: 0, priced: false } });
  check("...and the Group Training figure is reported, not added",
        r.warnings.some((w) => /projected sessions: sheet total 24, client rows add to 20/.test(w)), true);
}

/* 9f. Projected sessions without the money column: priced at each client's own rate. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Clients"], ...days(2, 30), [34, "PPS"], [36, "TA"], [38, "Projected Sessions"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [38, 10]]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], [38, 6]]),
  ];
  check("projection priced when the money column is missing", parseCoachSheet(sheet).projection,
        { s: 16, r: 4500, clients: 2, active: 2, missing: 0, priced: true });
}

/* 9g. A projection in AED that is not projected sessions x price is flagged. */
{
  const sheet = [
    row(PROJ_HEAD),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [38, 12], [39, 9999]]),
  ];
  check("an unreconciled projection is flagged",
        parseCoachSheet(sheet).warnings.some((w) => /projection does not reconcile/.test(w)), true);
}

/* 9g2. Projected sessions typed but the Projection (AED) formulas missing: priced instead of 0. */
{
  const sheet = [
    row(PROJ_HEAD),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [38, 10]]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], [38, 6]]),
  ];
  const r = parseCoachSheet(sheet);
  check("an empty Projection (AED) column falls back to sessions x price",
        { r: r.projection.r, priced: r.projection.priced, flagged: r.warnings.some((w) => /column is empty/.test(w)) },
        { r: 4500, priced: true, flagged: true });
}

/* 9h. Every earlier layout: no projection columns, no projection, no new warnings. */
{
  const sheet = [
    row([[0, "Commitment %"], [1, "Client Name"], ...days(2), [34, "PPS"], [36, "TA"], [40, "Cancelled Sessions"]]),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [40, 1], ...marks(2, [1, 3, 5, 7])]),
    row([[1, "Conducted Sessions / Day"], [35, 4], [36, 1200]]),
  ];
  const r = parseCoachSheet(sheet);
  check("older sheets carry no projection", { p: r.projection, w: r.warnings.length }, { p: null, w: 0 });
}

/* 9i. The columns are there but nothing is typed yet: a projection of zero, not an error. */
{
  const sheet = [
    row(PROJ_HEAD),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], ...marks(2, [1, 3, 5, 7])]),
  ];
  check("blank projection columns read as zero", parseCoachSheet(sheet).projection,
        { s: 0, r: 0, clients: 0, active: 1, missing: 1, priced: false });
}

/* 9j. Partly filled: three clients have sessions, one of them has nothing projected. */
{
  const sheet = [
    row(PROJ_HEAD),
    row([[1, "Ann"], [34, 300], [35, 4], [36, 1200], [38, 12], [39, 3600]]),
    row([[1, "Ben"], [34, 250], [35, 2], [36, 500], [38, 8], [39, 2000]]),
    row([[1, "New client"], [34, 280], [35, 1], [36, 280]]),
    row([[1, "Old client"], [34, 280], [35, 0], [36, 0]]),            // no sessions: not counted either way
  ];
  const p = parseCoachSheet(sheet).projection;
  check("a client with sessions but no projection is counted", { active: p.active, missing: p.missing }, { active: 3, missing: 1 });
}

/* 9k. The Clients page: every status and renewal decision worked out from the typed tabs alone.
   One made-up client per rule. Day numbers are Excel's (D(y, m, d) below). */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const settings = [["Settings"], [], ["Grace period (days)", 90], ["Go-live date", D(2026, 11, 4)], ["Carry-over period (days)", 120],
    ["Every purchase logged since", D(2026, 1, 1)], ["Expiring soon window (days)", 10], [],
    ["Sessions", "Valid for (days)", "Applies to purchases from"], [12, 49, D(2020, 1, 1)], [24, 84, D(2020, 1, 1)], [12, 60, D(2027, 1, 1)]];
  const clients = [[], ["Client ID", "Full name", "Coach", "Carried-over status", "End date (if they told us)"],
    ["C0001", "Running", "Sue"], ["C0002", "Ran out in September", "Sue"], ["C0003", "Ran out in June", "Ann"],
    ["C0004", "Extended", "Ann"], ["C0005", "Told us", "Ann", null, D(2026, 10, 15)], ["C0006", "Moved over", "Sue", "Active"],
    ["C0007", "Family member", "Sue"], ["C0008", "Family payer", "Sue"], ["C0009", "Renewed then left", "Ann"], ["C0010", "Ends soon", "Ann"]];
  const packages = [[], ["Date", "Client ID", "Size", "Unit", "Coach", "Extended until", "Shared with (Client IDs)"],
    [D(2026, 11, 1), "C0001", 12, "Sessions", "Sue"],
    [D(2026, 8, 1), "C0002", 12, "Sessions", "Sue"],
    [D(2026, 5, 1), "C0003", 12, "Sessions", "Ann"],
    [D(2026, 9, 1), "C0004", 12, "Sessions", "Ann", D(2026, 12, 1)],
    [D(2026, 9, 1), "C0005", 24, "Sessions", "Ann"],
    [D(2026, 11, 5), "C0008", 24, "Sessions", "Sue", null, "C0007"],
    [D(2026, 3, 1), "C0009", 12, "Sessions", "Ann"],
    [D(2026, 4, 15), "C0009", 12, "Sessions", "Ann"],
    [D(2026, 9, 25), "C0010", 12, "Sessions", "Ann"]];
  const sheets = { Settings: settings, Clients: clients, Packages: packages };
  const m = buildClientsModel(sheets, { today: D(2026, 11, 11), debug: true });
  const count = (o) => m.debug.decisions.filter((x) => x[1] === o).length;
  check("clients: who is active (running, extended, moved over, family, payer, ends soon)", m.kpi.active, 6);
  check("clients: renewal due", m.debug.due, ["C0002"]);
  check("clients: ending in 30 days is cover from a package, never the move from the old lists", m.debug.soon, ["C0004", "C0010"]);
  check("clients: renewal decisions", { kept: count("kept"), lost: count("lost"), pending: count("pending") }, { kept: 1, lost: 3, pending: 1 });
  const { debug, ...page } = m;
  check("clients: no names and no Client IDs in what the page receives", /Running|Ran out in|Family|C00\d\d/.test(JSON.stringify(page)), false);
  check("clients: every month adds up (start + new + came back - ran out = end)",
        m.months.every((x) => x.start + x.nw + x.back - x.out === x.end), true);
  // A new rule for 12 sessions from 1 Jan 2027: a package bought after it runs 60 days, one before it 49.
  packages.push([D(2027, 1, 2), "C0001", 12, "Sessions", "Sue"], [D(2026, 12, 30), "C0002", 12, "Sessions", "Sue"]);
  const later = buildClientsModel(sheets, { today: D(2027, 2, 25), debug: true });
  check("clients: a dated rule applies only to purchases from its date", { due: later.debug.due, soon: later.debug.soon },
        // C0002 (bought before: 49 days) has run out; C0001 (bought after: 60 days) is about to.
        // The extension, the family package and C0010 have all run out by then too.
        { due: ["C0002", "C0004", "C0007", "C0008"], soon: ["C0001"] });
  // Amounts are without VAT: a price typed as 1,050 counts as 1,000.
  packages.push([D(2027, 2, 20), "C0009", 12, "Sessions", "Ann", null, null, 1050]);
  packages[1].push("Price (AED incl. VAT)");
  const vat = buildClientsModel(sheets, { today: D(2027, 2, 25) });
  check("clients: package sales are without VAT", vat.kpi.salesMonth, 1000);
}

/* 9l. Coach-sheet names joined to the Clients file. */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const pk = (date, coach, size = 12, days = 49) => ({ date, end: date + days, size, unit: "Sessions", px: 2000, coach, coaches: [coach], type: "Renewal" });
  const cl = (id, name, coach, extra = {}) => ({ id, name, coach, status: "Active", P: D(2026, 12, 1), joined: D(2026, 10, 1), told: null, agreed: null, pk: [pk(D(2026, 10, 13), coach)], ...extra });
  const inner = { today: D(2026, 11, 11), grace: 90, loggedFrom: D(2026, 1, 1), vat: 5, decisions: [], clients: [
    cl("C0001", "Lisa Roberts", "Sue"),
    cl("C0002", "Lisa Thompson", "Ann"),                       // same first name, another coach
    cl("C0003", "Omar Khalid", "Sue"),
    cl("C0004", "Omar Farouk", "Sue"),                         // two Omars with Sue
    cl("C0005", "Mohamed Saleh", "Sue"),
    cl("C0006", "Dana Brook", "Sue", { status: "Ended", P: D(2026, 9, 1) }),
  ] };
  const m = ".".repeat(31);
  const periods = { "2026-11": { Sue: { cl: [["Lisa R (24)", 300, m], ["Omar", 300, m], ["Muhammad Saleh", 300, m], ["Dana", 300, m], ["Walk-in", 300, m]] } } };
  const links = [["Coach", "Name on coach sheet", "Client ID"], ["Sue", "Omar", "C0004"]];
  const ov = buildOverview({ inner, periods, links, now: "2026-11", cutoffDay: 11, revenueOf: () => ({ r: 0, s: 0 }) });
  check("join: an initial, a package note and a spelling of Mohamed are matched; a confirmed link wins",
    { auto: ov.names.auto, byHand: ov.names.byHand, notInFile: ov.names.notInFile.map((x) => x.name), ended: ov.names.endedOnSheet.map((x) => x.id) },
    { auto: 3, byHand: 1, notInFile: ["Walk-in"], ended: ["C0006"] });
  const unl = buildOverview({ inner, periods, links: [], now: "2026-11", cutoffDay: 11, revenueOf: () => ({ r: 0, s: 0 }) });
  check("join: two clients who both fit are left for a person to confirm", unl.names.unclear.map((x) => [x.name, x.sug.map((s) => s.id).sort()]), [["Omar", ["C0003", "C0004"]]]);
}

/* 9m. Sessions are counted against packages in order, so sessions before a late renewal belong to it. */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const pk = (date, end) => ({ date, end, size: 24, unit: "Sessions", px: 5000, coach: "Sue", coaches: ["Sue"], type: "Renewal" });
  const oct = "1".repeat(24) + ".".repeat(7);                      // 24 sessions, 1-24 Oct
  const nov = "1.1.1.1" + ".".repeat(24);                           // 1, 3, 5 and 7 Nov
  const periods = { "2026-10": { Sue: { cl: [["Lisa Roberts", 300, oct]] } }, "2026-11": { Sue: { cl: [["Lisa Roberts", 300, nov]] } } };
  const run = (today, pks, status) => buildOverview({ inner: { today, grace: 90, loggedFrom: D(2026, 1, 1), vat: 5, decisions: [],
    clients: [{ id: "C0001", name: "Lisa Roberts", coach: "Sue", status, P: pks[pks.length - 1].end, joined: D(2026, 10, 1), told: null, agreed: null, pk: pks }] },
    periods, links: [], now: "2026-11", cutoffDay: today - D(2026, 10, 31), revenueOf: () => null }).inUse[0];
  // 5 Nov, renewal not logged yet: 3 sessions beyond what is paid.
  const before = run(D(2026, 11, 5), [pk(D(2026, 10, 1), D(2026, 11, 25))], "Active");
  // 8 Nov, renewed on 6 Nov: the 3 sessions and the one on 7 Nov are the new package's first 4.
  const after = run(D(2026, 11, 8), [pk(D(2026, 10, 1), D(2026, 11, 25)), pk(D(2026, 11, 6), D(2027, 1, 29))], "Active");
  check("packages: sessions before a late renewal count toward it",
    { before: [before.state, before.unpaid], after: [after.used, after.left] }, { before: ["unpaid", 3], after: [4, 20] });
}

/* 9s. Salary lost = the "if not wasted" CM minus the real CM, whatever the sheet's own cell says. */
{
  const grid = (cmW, cmA, cell, gap) => { const a = []; for (let r = 0; r < 12; r++) a.push(new Array(12).fill(null));
    a[2][1] = "CM"; a[2][gap ? 3 : 2] = cmA; a[4][6] = "CM"; a[4][7] = cmW; a[6][6] = "TOT"; a[7][6] = "Salary Lost"; a[7][7] = cell; return a; };
  check("salary lost: commission gap", salaryLost(grid(24412, 15117, -999, true)), { v: 9295 });
  check("salary lost: the sheet's own cell is not used", salaryLost(grid(2000, 1500, 123)), { v: 500 });
  check("salary lost: no commission either way is 0", salaryLost(grid(0, 0, 200)), { v: 0 });
  check("salary lost: the 'if not wasted' CM left empty", salaryLost(grid(null, 9835, -9835)).miss, 1);
  const g = grid(5000, 4000, 0); const errs = []; errs[4] = []; errs[4][7] = 1;
  check("salary lost: a #REF! CM is missing, not 0", salaryLost(g, errs).miss, 1);
  check("salary lost: no Salary Lost line", salaryLost([["Name"], ["CM", 10]]), null);
}

/* 9n. Renewals on time: bought before the package before expired, or up to 7 days after.
       Later than that (but inside the grace period) is late; a client who left is no renewal. */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const run = (decisions) => buildOverview({ inner: { today: D(2026, 11, 20), grace: 90, loggedFrom: D(2026, 1, 1), vat: 5, decisions, clients: [] },
    periods: {}, links: [], now: "2026-11", cutoffDay: 20, revenueOf: () => null }).kpiM.rt.Sue || {};
  const dec = (at, outcome = "kept") => ({ id: "C0001", coach: "Sue", E: D(2026, 10, 10), outcome, at });
  check("renewals: bought before expiry is on time", run([dec(D(2026, 10, 2))])["2026-10"], { n: 1, ok: 1 });
  check("renewals: bought 7 days after expiry is on time", run([dec(D(2026, 10, 17))])["2026-10"], { n: 1, ok: 1 });
  check("renewals: bought 8 days after expiry is late", run([dec(D(2026, 10, 18))])["2026-10"], { n: 1, ok: 0 });
  check("renewals: moving to another coach still counts for the coach whose package ran out", run([dec(D(2026, 10, 12), "moved")])["2026-10"], { n: 1, ok: 1 });
  check("renewals: a client who left is not a renewal", run([dec(D(2026, 11, 1), "lost")])["2026-11"], undefined);
}

/* 9r. Money on the table: a package of 10 (valid 7 days) trained 1-10 Oct is used 2 sessions past
       its expiry with no fee (one fee not charged, 2 sessions after expiry, used up 2 days late);
       2 more sessions after it, then the client ends: never paid. With a fee typed: charged. */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const run = (fee) => buildOverview({ inner: { today: D(2026, 11, 20), grace: 30, loggedFrom: D(2026, 1, 1), vat: 5, extFee: 200,
    decisions: [{ id: "C0001", coach: "Sue", E: D(2026, 10, 8), outcome: "lost", px: 5000 }],
    clients: [{ id: "C0001", name: "Lisa Roberts", coach: "Sue", status: "Ended", P: D(2026, 10, 8), joined: D(2026, 10, 1), told: null, agreed: null,
      pk: [{ date: D(2026, 10, 1), end: D(2026, 10, 8), rule: D(2026, 10, 8), fee, size: 10, unit: "Sessions", px: 5000, coach: "Sue", coaches: ["Sue"], type: "New" }] }] },
    periods: { "2026-10": { Sue: { cl: [["Lisa Roberts", 500, "1".repeat(10) + ".11" + ".".repeat(18), null]] } } },
    links: [], now: "2026-11", cutoffDay: 20, revenueOf: () => null }).leak.m.Sue["2026-10"];
  check("money on the table: fee not charged, sessions after expiry, late, never paid, lost", run(null),
    { xf: [1, 200], ax: [2, 1000], fl: [1, 1429], fd: [2, 0], rl: [0, 1], ul: [2, 1000], lc: [1, 5000] });
  check("money on the table: a typed fee counts as charged", run(200),
    { xc: [1, 200], fl: [1, 1429], fd: [2, 0], rl: [0, 1], ul: [2, 1000], lc: [1, 5000] });
}

/* 9p. A covered client: a name on the covering coach's sheet, sessions in orange, for a client who
       never had a package with that coach. Linked when it can only be one client in the file;
       left to be confirmed when two clients fit, or when nothing marks it as a cover. */
{
  const D = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const cl = (id, name, coach) => ({ id, name, coach, status: "Active", P: D(2026, 12, 20), joined: D(2026, 9, 1), told: null, agreed: null,
    pk: [{ date: D(2026, 10, 1), end: D(2026, 12, 20), size: 24, unit: "Sessions", px: 5000, coach, coaches: [coach], type: "New" }] });
  const marks = "1".repeat(3) + ".".repeat(28), orange = "o".repeat(3) + ".".repeat(28), plain = ".".repeat(31);
  const run = (clients, name, cols) => buildOverview({ inner: { today: D(2026, 11, 10), grace: 90, loggedFrom: D(2026, 1, 1), vat: 5, decisions: [], clients },
    periods: { "2026-11": { Andrew: { cl: [[name, 300, marks, cols]] } } }, links: [], now: "2026-11", cutoffDay: 10, revenueOf: () => null }).names;
  const one = run([cl("C0001", "Deema Pharoah", "Hossam"), cl("C0002", "Lisa Roberts", "Sue")], "Deema", orange);
  check("cover: an orange row for the only client of that name is linked", [one.auto, one.unclear.length], [1, 0]);
  const two = run([cl("C0001", "Deema Pharoah", "Hossam"), cl("C0002", "Deema Salem", "Sue")], "Deema", orange);
  check("cover: two clients of that name are left to confirm", [two.auto, two.unclear.length], [0, 1]);
  const nocol = run([cl("C0001", "Deema Pharoah", "Hossam")], "Deema", plain);
  check("cover: a first name with no cover colour is left to confirm", [nocol.auto, nocol.unclear.length], [0, 1]);
  const full = run([cl("C0001", "Deema Pharoah", "Hossam")], "Deema Pharoah (12)", plain);
  check("cover: the full name as the file has it is linked without a colour", [full.auto, full.unclear.length], [1, 0]);
}

/* 9q. Assessments read from the Clients file's tab: the month arrives as a day number. */
{
  const r = parseAssessments([["Assessments", null], ["Client name", "Assessment status", "Month", "Converted", "Sessions availed", "Coach"],
    ["A", "Done", 46327, "✓", 12, "Sue"], ["B", "Done", 46327, "×", "×", "Sue"], ["C", "Scheduled", 46327, "", "", "Sue"], ["D", "Done", 46300, "TBC", "TBC", "Sue"]]);
  check("assessments tab: months from day numbers, only Done rows", r.periods, { "2026-11": { Sue: { a: 2, c: 1 } } });
  check("assessments tab: a TBC row waits", r.pending, 1);
}

/* 9o. Cell colours by family, whatever the shade. */
check("colours: families", ["FFE699", "FFFF00", "FFC000", "E06666", "FF0000", "F4CCCC", "92D050", "A9D08E", "E2EFDA", "F4B084", "ED7D31", "6D9EEB", "B4A7D6", "FFFFFF", "D9D9D9"].map(colourFamily),
  ["y", "y", "y", "r", "r", "r", "g", "g", "", "o", "o", "b", "p", "", ""]);

/* 10. Month tab names. */
{
  const last = (...n) => monthTabs(["Weekly Schedule", "Jan 2026", "Nov 2026 ", "Dec 2026 ", ...n, "Assessment Report - 2026"]);
  const p = (n) => last(n).tabs.slice(3).map((x) => x.p)[0] || null;
  check("month tabs: January 2027 however it is typed", ["Jan 2027 ", "January 2027", "Jan-27", "Jan2027", "JAN. 2027", "2027 Jan", "01-2027", "Janurary 2027", "Jan", "Jan 2027 (2)", "January 2026", "Jan 26"].map(p), Array(12).fill("2027-01"));
  check("month tabs: not a month", ["Dec 2026 (2)", "Sheet1", "March list", "weekly sched nov 2025", "2026", "Mar"].map(p), Array(6).fill(null));
  check("month tabs: an unused copy is named on the page", last("Dec 2026 (2)").odd, ["Dec 2026 (2)"]);
  check("month tabs: newest first is left alone", monthTabs(["Feb 2026", "Jan 2026", "Dec 2025"]).tabs.map((x) => x.p), ["2026-02", "2026-01", "2025-12"]);
}
check("sheet names", ["Oct 2026", "Sept 2026", "October 2026", " October 2022", "Assessment Report - 2026"].map(sheetNameToPeriod),
  ["2026-10", "2026-09", "2026-10", "2022-10", null]);

/* 11. The assessment tracker. */
{
  const H = ["Client's Name", "Assessment Status", "Month", "Converted", "Sessions Billed", "Coach", "Survey"];
  const r = parseAssessments([H,
    ["A", "Done", "Jul-26", "✓", 6, "Shayla", "Done"],
    ["B", "Done", "Jul-26", "×", "×", "Shayla", "Done"],
    ["C", "Done", "Aug-26", "Online Training", "1Month", "Sue", "Done"],
    ["D", "Scheduled", "Aug-26", "-", "-", "Sue", "-"],
  ]);
  check("assessment tracker", r.periods, { "2026-07": { Shayla: { a: 2, c: 1 } }, "2026-08": { Sue: { a: 1, c: 1 } } });
  check("tracker month forms", ["Jul-26", "July 2026", "2026-07"].map(monthToPeriod), ["2026-07", "2026-07", "2026-07"]);
}

/* 9t. Converted on the Assessments tab with no package logged: listed; with one, not. */
{
  const ser = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5);
  const inner = { clients: [{ name: "Deep Sajnani", pk: [{ date: ser(2026, 11, 14) }] }, { name: "Old Client", pk: [{ date: ser(2025, 1, 5) }] }] };
  const rows = [{ p: "2026-11", coach: "Jo", client: "Deep Sajnani", conv: true }, { p: "2026-11", coach: "Jo", client: "Lilan", conv: true },
    { p: "2026-11", coach: "Jo", client: "Old Client", conv: true }, { p: "2026-11", coach: "Jo", client: "Nope", conv: false }, { p: "2026-06", coach: "Jo", client: "Gone", conv: true }];
  check("converted, no package: listed; logged: not; not converted or older than 3 months: left out",
    convWithoutPackage(rows, inner, "2026-11").map((x) => x.name), ["Lilan", "Old Client"]);
}

/* 9s. The projection that counts: locked on the 3rd, never below the floor, overrides win,
       and sessions delivered are never touched. */
{
  const mk = () => {
    const P = {};
    for (const p of ["2026-08", "2026-09", "2026-10"]) P[p] = { A: { s: 100, r: 30000 }, B: { s: 100, r: 30000 }, C: { s: 100, r: 30000 }, N: { s: 5, r: 1500 } };
    P["2026-11"] = { A: { s: 40, r: 12000, ps: 30, pr: 9000 }, B: { s: 45, r: 13500 }, C: { s: 50, r: 15000, ps: 120, pr: 36000 }, N: { s: 9, r: 2700 } };
    return P;
  };
  let P = mk(); let g = guardProjections(P, { now: "2026-11", today: 2, todayIso: "2026-11-02" });
  check("before the 3rd nothing is locked", [g.lockChanged, P["2026-11"].A.pg.lk], [false, null]);
  check("before the 3rd, no projection: pending, floor stands in", [P["2026-11"].B.pg.st, P["2026-11"].B.ps > 0], ["pending", true]);
  P = mk(); g = guardProjections(P, { now: "2026-11", today: 3, todayIso: "2026-11-03" });
  const lock = g.lock;
  check("locks on the 3rd", [g.lockChanged, lock["2026-11"].A.ps], [true, 30]);
  check("below the floor: the floor counts", [P["2026-11"].A.pg.st, P["2026-11"].A.ps > 30, P["2026-11"].A.ps0], ["below", true, 30]);
  check("not set by the 3rd: unset, floor counts", [P["2026-11"].B.pg.st, P["2026-11"].B.ps === P["2026-11"].B.pg.fl], ["unset", true]);
  check("above the floor: as projected", [P["2026-11"].C.pg.st, P["2026-11"].C.ps], ["ok", 120]);
  check("no 3 steady months: no floor, sessions kept", [P["2026-11"].N.pg.st, P["2026-11"].N.s], ["none", 9]);
  check("sessions delivered never change", [P["2026-11"].A.s, P["2026-11"].B.s, P["2026-11"].C.r], [40, 45, 15000]);
  P = mk(); P["2026-11"].C.ps = 200;
  g = guardProjections(P, { now: "2026-11", today: 10, todayIso: "2026-11-10", lock });
  check("edit after the lock is shown, not counted", [P["2026-11"].C.ps, P["2026-11"].C.pg.changed && P["2026-11"].C.pg.changed.ps], [120, 200]);
  P = mk(); P["2026-11"].C.ps = 200;
  g = guardProjections(P, { now: "2026-11", today: 10, todayIso: "2026-11-10", lock,
    overrides: { "2026-11": { C: { mode: "set", ps: 200, pr: 60000, why: "agreed" }, A: { mode: "nofloor", why: "leave" } } } });
  check("override set: your figure counts", [P["2026-11"].C.pg.st, P["2026-11"].C.ps, P["2026-11"].C.pr], ["override", 200, 60000]);
  check("override no floor: the locked projection counts as given", [P["2026-11"].A.pg.st, P["2026-11"].A.ps], ["override", 30]);
  // The projection against the clients it was made for: a client projected at the lock counts,
  // a new client who arrives after it does not, and later edits to a client's projection don't.
  {
    const Q = { "2026-12": { K: { s: 20, r: 6000, ps: 20, pr: 6000, cl: [["Amy", 300, "1111", null, 3000, 2700], ["Ben", 300, "1111", null, 3000, 3300]] } } };
    const lk = {};
    guardProjections(Q, { now: "2026-12", today: 3, todayIso: "2026-12-03", lock: lk });
    const v = Q["2026-12"].K;
    v.cl.push(["New client", 300, "11", null, 0, 1500]);    // joins after the 3rd
    v.cl[0][4] = 9000;                                          // Amy's projection raised after the lock
    guardProjections(Q, { now: "2026-12", today: 20, todayIso: "2026-12-20", lock: lk });
    check("projection checked on the clients projected at the lock", [v.pk.own, v.pk.got, v.pk.n, v.pk.of], [6000, 6000, 2, 2]);
    check("lock keeps each client's projection", [lk["2026-12"].K.pc.amy, lk["2026-12"].K.pc.ben], [3000, 3000]);
    // New and returning clients (from the Clients file) are added; a client already training but
    // left out of the projection is not.
    v.cl.push(["Old forgotten", 300, "11", null, 0, 600]);
    guardProjections(Q, { now: "2026-12", today: 21, todayIso: "2026-12-21", lock: lk });
    addNewBusiness(Q, { "2026-12": { K: ["new client"] } }, (n) => String(n).toLowerCase().trim());
    check("new and returning clients count towards the projection, forgotten ones don't", [v.pk.got, v.pk.ng, v.pk.nn], [6000, 1500, 1]);
    // Covered clients: sessions on orange (cover) cells on a row neither projected nor new count too;
    // the same orange on a projected client's row is already in got.
    v.cl.push(["Covered client", 250, "1.1.", "o.o."], ["Covered elsewhere", 250, "11", ".."]);
    v.cl[0][3] = "o";
    guardProjections(Q, { now: "2026-12", today: 22, todayIso: "2026-12-22", lock: lk });
    addNewBusiness(Q, { "2026-12": { K: ["new client"] } }, (n) => String(n).toLowerCase().trim());
    check("covered clients count towards the projection like new ones", [v.pk.got, v.pk.ng, v.pk.gc, v.pk.nc], [6000, 1500, 500, 1]);
    // A sheet that moves the package size out of the name ("Lisa (24)" -> "Lisa" + a Package
    // column) still matches a projection locked under the old name.
    const Q2 = { "2026-12": { H: { s: 3, r: 951, cl: [["Lisa Roberts", 317, "1..", null, 2540, 317], ["Heather", 317, "11.", null, 3487, 634]] } } };
    guardProjections(Q2, { now: "2026-12", today: 10, todayIso: "2026-12-10", lock: { "2026-12": { H: { pc: { "lisa roberts 24": 2540, "heather 24": 3487 }, s: 0, r: 6027 } } } });
    check("a locked name with its package size matches the clean name", [Q2["2026-12"].H.pk.n, Q2["2026-12"].H.pk.got], [2, 951]);
  }
}

if (failures) { console.error(`\n${failures} self-test(s) failed - refusing to publish figures.`); process.exit(1); }
/* 10. Finance and Overview are the Performance page under another name: the file name picks the
       view. They must stay byte-for-byte the same file, or one would drift. */
{
  const fs = await import("fs"), url = await import("url"), path = await import("path");
  const root = path.dirname(path.dirname(url.fileURLToPath(import.meta.url)));
  const rep = fs.readFileSync(path.join(root, "report.html"), "utf8");
  for (const f of ["finance.html", "overview.html", "load.html"]) {
    const other = fs.existsSync(path.join(root, f)) ? fs.readFileSync(path.join(root, f), "utf8") : null;
    if (other !== rep) { console.error(`FAIL: ${f} differs from report.html - copy report.html over it (cp report.html ${f})`); process.exit(1); }
  }
  console.log("ok  finance.html, overview.html and load.html match report.html");
  const coach = fs.readFileSync(path.join(root, "coach.html"), "utf8");
  const dir = fs.existsSync(path.join(root, "director.html")) ? fs.readFileSync(path.join(root, "director.html"), "utf8") : null;
  if (dir !== coach) { console.error("FAIL: director.html differs from coach.html - copy coach.html over it (cp coach.html director.html)"); process.exit(1); }
  console.log("ok  director.html matches coach.html");
  const prz = fs.existsSync(path.join(root, "prize.html")) ? fs.readFileSync(path.join(root, "prize.html"), "utf8") : null;
  if (prz !== coach) { console.error("FAIL: prize.html differs from coach.html - copy coach.html over it (cp coach.html prize.html)"); process.exit(1); }
  console.log("ok  prize.html matches coach.html");
}
/* 11. Training programmes: reading a tab by its labels, matching it to a client, and scoring. */
{
  const W = (n) => ["W" + n + " Load", "W" + n + " Reps"];
  const tab = [
    [null, null, null, "I AM TRAINING PROGRAM"], [],
    ["Client Name:", null, "Mariam Ismail", null, null, null, "Specific Goal:", null, "Strength"],
    ["Training Type:", null, null, null, null, null, "Frequency:", null, "3 Days / Week / Parallel"],
    ["Injuries / Limitations:", null, "None"], [], [], [], [],
    [null, null, null, "CYCLE 1 A"],
    ["Start Date:", 46258, "Weeks:", 12, "Days/Wk:", 3, "Notes:"],
    ["Day", "Category", "Exercise", "Notes", null, null, "Sets", ...W(1), ...W(2)],
    ["Tuesday", null, null, null, null, null, null, true, null, true, null],
    [null, "Core", "Plank", null, null, null, 3, 0, 30, 0, 0],
    [null, "Hip", "Squat", null, null, null, 3, 16, 8, null, null],
    ["Thursday", null, null, null, null, null, null, true, null, false, null],
    [null, "Pull", "Row", null, null, null, 3, 10, 8, 12, 8],
  ];
  const t = parseProgramSheet(tab, "Mariam Ismail");
  // Tuesday W1 ticked with loads = logged; Tuesday W2 ticked, nothing filled = not logged;
  // Thursday W1 ticked = logged; Thursday W2 has loads but no tick = not logged.
  check("programme tab read by its labels", [t.logged, t.blocks[0].start, t.blocks[0].weeks, !!t.goal, !!t.freq, !!t.inj], [2, "2026-08-24", 12, true, true, true]);
  check("template copies are skipped", parseProgramSheet(tab, "Copy of Original").skip, "template");
  check("coach from a programme file name", [coachFromProgramFile("Client Programs - Andrew.xlsx"), coachFor("Sheilla", ["Shyla", "Sue"]), coachFor("Lara", ["Dilara", "Kartik"])], ["Andrew", "Shyla", "Dilara"]);
  const m = matchTabs([{ tab: "A. ISTATIEH", blocks: [] }, { tab: "Jryki Ivars", blocks: [] }, { tab: "Sir Majed", name: "Majed Al Deeb", blocks: [] }, { tab: "Nobody", blocks: [] }],
    ["Ahmad Istatieh (24)", "Jyrki Ivars", "Majed Al Deeb (12)", "Basil Istatieh"]);
  check("tabs matched to clients, typos and initials included", [m.names[m.tabOf[0]], m.names[m.tabOf[1]], m.names[m.tabOf[2]], m.unmatched.map((u) => u.tab)], ["Ahmad Istatieh (24)", "Jyrki Ivars", "Majed Al Deeb (12)", ["Nobody"]]);
  // Logging: first read on 1 Dec (2 logged), then 3 on 3 Dec at 10:00 UTC, 4 on 9 Dec.
  let s = updateLog(null, "K", [{ tab: "Mariam Ismail", logged: 2, blocks: [] }], "2026-12-01T06:00:00.000Z").state;
  s = updateLog(s, "K", [{ tab: "Mariam Ismail", logged: 3, blocks: [] }], "2026-12-03T10:00:00.000Z").state;
  s = updateLog(s, "K", [{ tab: "Mariam Ismail", logged: 4, blocks: [] }], "2026-12-09T10:00:00.000Z").state;
  const tabs = [{ ...t, blocks: [{ ...t.blocks[0], start: "2026-11-01" }] }];
  const all = [["2026-10-01"], ["2026-12-02"], ["2026-12-05"]].map(([d]) => ({ client: "mariam ismail", name: "Mariam Ismail", date: d }));
  const r = scoreCoachMonth({ all, work: ["2026-12-02", "2026-12-03", "2026-12-05", "2026-12-06"], month: "2026-12", tabs, match: { byClient: { "mariam ismail": 0 }, names: {} }, log: s, coach: "K", nowIso: "2026-12-10T00:00:00.000Z" });
  // 2 Dec: logged by the 3 Dec read, before the end of the next working day (3 Dec) = 100.
  // 5 Dec: logged on the 9 Dec read, after the end of 6 Dec = 40 (current + setup only).
  check("programme score: logged on time, then late", [r.n, Math.round(r.pct)], [2, 70]);
}
/* 10. Rows added during the month (v117). The layout is the December 2026 sheet: a Package column
   before the names, ready-made empty rows inside the client block, totals and legend below. */
{
  const O = (r, cells) => { const f = []; f[r] = []; cells.forEach((c) => { f[r][c] = "o"; }); return f; };
  const make = (put, at = 4) => {
    const s = [
      row([[3, "Tue"]]),
      row([[0, "Committment %"], [1, "Package"], [2, "Clients"], ...days(3), [35, "PPS"], [37, "TA"], [38, "Projected Sessions"], [39, "Projection (AED)"]]),
      row([[1, 24], [2, "Ann"], [35, 300], [36, 3], [37, 900], ...marks(3, [1, 3, 5])]),
      row([[36, 0], [37, 0]]),
      row([[36, 0], [37, 0]]),
      row([[2, "Conducted Sessions / Day"], [36, 3], [37, 900], ...marks(3, [1, 3, 5])]),
      row([[2, "Cancelled Sessions / Day"], [4, 1]]),
      row([[2, "First Session"], [35, " BS "], [37, 16000]]),
      row([[2, "Cover"]]),
      row([]),
    ];
    if (put) put.forEach(([c, v]) => { s[at][c] = v; });
    return s;
  };
  const read = (put, at, o) => { const r = parseCoachSheet(make(put, at), { cutoffDay: 24, rowsWin: true, ...o }); return r.error || [r.mtd.sessions, r.mtd.revenue, r.sessions, r.revenue, r.clients]; };
  const two = marks(3, [2, 4]), both = [5, 1400, 5, 1400, 2];
  check("added rows: the sheet as it was", read(), [3, 900, 3, 900, 1]);
  check("added rows: a new client, the sheet total not following", read([[2, "Bea"], [35, 250], [36, 2], [37, 500], ...two]), both);
  check("added rows: a new client, no session count on the row", read([[2, "Bea"], [35, 250], [36, null], [37, null], ...two]), both);
  check("added rows: no name typed yet", read([[35, 250], [36, 2], [37, 500], ...two]), both);
  check("added rows: the name typed in the Package column", parseCoachSheet(make([[1, "Bea"], [35, 250], ...two]), {}).people.map((x) => x.n), ["Ann", "Bea"]);
  check("added rows: named 'Bea - Assessment'", read([[2, "Bea - Assessment"], [35, 250], ...two]), both);
  check("added rows: named 'Cover'", read([[2, "Cover"], [35, 250], ...two]), both);
  check("added rows: covered client, a word for the price", read([[2, "Bea"], [35, "cover"], ...two]), [5, 900, 5, 900, 2]);
  check("added rows: covered client, orange, no name and no price", read(two, 4, { fills: O(4, [4, 6]) }), [5, 900, 5, 900, 2]);
  check("added rows: typed under the totals", read([[2, "Bea"], [35, 250], ...two], 9), both);
  check("added rows: day cells formatted as dates", read([[2, "Bea"], [35, 250], [4, new Date(Date.UTC(1899, 11, 31))], [6, new Date(Date.UTC(1899, 11, 31))]]), both);
  check("added rows: a salary line with marks is still not a client", read([[2, "Days in the week"], [35, "SGPTs"], [36, 2], ...two]), [3, 900, 3, 900, 1]);
  check("days as typed: a 1.5 and a lump on one day keep their size", (({ days, people }) => [days[0].slice(0, 6), days[1][5], people[1].m.slice(0, 6)])(parseCoachSheet(make([[2, "Bea"], [35, 200], [4, 1.5], [8, 17]]), {})), [[1, 1.5, 1, 0, 1, 17], 3400, ".x...x"]);
  const closed = parseCoachSheet(make([[2, "Bea"], [35, 250], [36, 2], [37, 500], ...two]), {});
  check("added rows: a month closed before December 2026 keeps the sheet's total", [closed.sessions, closed.revenue], [3, 900]);
}
console.log("\nAll layout self-tests passed.");
