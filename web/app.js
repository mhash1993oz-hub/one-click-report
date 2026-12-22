"use strict";
{
const $ = id => document.getElementById(id);
const esc = v => String(v ?? "").replace(/[&<>"']/g, c => "&#" + c.charCodeAt(0) + ";");
const whole = c => Math.round(Math.abs(c) / 100).toLocaleString("en-AU");
const money = c => (c < 0 ? "-$" : "$") + whole(c);
const change = c => (Math.round(c / 100) === 0 ? "" : c < 0 ? "-" : "+") + "$" + whole(c);
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const monthName = m => MONTHS[+m.slice(5) - 1] + " " + m.slice(0, 4);
const pause = () => new Promise(r => setTimeout(r, 0));

// What is awkward about each site's file, matched by the word in its name.
const QUIRKS = {
  jarrah: "The tidiest one, but some dates are only text and a few lines are typed in twice.",
  karri: "Every amount includes GST. No other site does that.",
  marri: "A separate tab for each type of cost, so the category is never written on the row.",
  tuart: "Dates like 3.11.26, dollar signs typed as text, and weekly totals mixed in with the costs.",
  wandoo: "Dates show as Excel day numbers, and credits are in brackets.",
  banksia: "Debit and credit columns, with the headings repeated part way down.",
};
const books = new Map();   // file name -> workbook as SheetJS reads it, for the viewer
const bytes = new Map();   // file name -> the file itself
const edits = new Map();   // "file|sheet|cell" -> what the visitor typed
let month, file, sheet, marks = null, SQL;

// ---------- reading Excel files ----------
const isDate = cell => cell.t === "n" && cell.z && XLSX.SSF.is_date(cell.z);
function plain(cell) {     // the same values make_report.py gets
  if (isDate(cell)) {
    const d = XLSX.SSF.parse_date_code(cell.v);
    return `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
  }
  return cell.t === "b" ? (cell.v ? "True" : "False") : cell.v;
}
const open = data => XLSX.read(data, { type: "array", cellNF: true, cellHTML: false });
function* cellsOf(name, book) {
  for (const tab of book.SheetNames) {
    const ws = book.Sheets[tab];
    for (const at in ws) {
      if (at[0] === "!" || ws[at].v === undefined || ws[at].v === "") continue;
      const { r, c } = XLSX.utils.decode_cell(at);
      const typed = edits.get(`${name}|${tab}|${at}`);
      const value = typed === undefined ? plain(ws[at]) : typed;
      if (value !== "") yield [name, tab, r + 1, c + 1, value];
    }
  }
}

// ---------- the run: read, then the same four SQL files as the desktop version ----------
async function makeReport() {
  const button = $("run");
  button.disabled = true; button.textContent = "Working";
  await pause();
  try {
    SQL = SQL || await initSqlJs();
    const db = new SQL.Database(), times = [];
    const start = performance.now(); let t = start;
    const lap = () => { const n = performance.now(); times.push(n - t); t = n; };
    db.run("CREATE TABLE raw_cells (file, sheet, row, col, value); BEGIN");
    const add = db.prepare("INSERT INTO raw_cells VALUES (?,?,?,?,?)");
    for (const f of FILES) for (const cell of cellsOf(f.name, open(bytes.get(f.name)))) add.run(cell);
    add.free();
    db.run("COMMIT; CREATE TABLE run (report_month)");
    db.run("INSERT INTO run VALUES (?)", [month]);
    lap(); await pause(); t = performance.now();
    for (const step of STEPS) { db.exec(step.sql); lap(); }
    const all = sql => { const [res] = db.exec(sql); return res ? res.values.map(v => Object.fromEntries(res.columns.map((c, i) => [c, v[i]]))) : []; };
    const out = {
      h: all("SELECT * FROM headline")[0], sites: all("SELECT * FROM by_site ORDER BY over DESC"), cats: all("SELECT * FROM by_site_category"),
      trend: all("SELECT month, sum(budget) AS budget, sum(actual) AS actual FROM month_costs WHERE job = (SELECT worst_job FROM headline) GROUP BY month"),
      todo: all("SELECT c.* FROM to_check c, run WHERE month = report_month ORDER BY in_total DESC, site, row"),
      fixes: all("SELECT * FROM fixes WHERE scope = 'month' ORDER BY place"), bridge: all("SELECT * FROM bridge ORDER BY place"),
      checks: all("SELECT f.* FROM file_checks f JOIN run ON month = report_month ORDER BY job"),
      judged: all("SELECT j.* FROM judged j JOIN run ON month = report_month"),
      cols: all("SELECT * FROM columns_found"), total: all("SELECT count(*) AS n FROM costs")[0].n, months: all("SELECT DISTINCT month FROM site_files").map(r => r.month),
    };
    db.close();
    draw(out, times);
    $("status").textContent = `Done in ${(times.reduce((a, b) => a + b) / 1000).toFixed(2)} seconds on your device. The company, people and figures are all made up.`;
    button.textContent = "Make it again";
    return true;
  } catch (error) {
    console.error(error);
    $("status").textContent = "The report could not be made. Undo your last change to the files, or reload the page, and try again.";
    button.textContent = "Make the report";
    return false;
  } finally { button.disabled = false; }
}

// ---------- drawing the report ----------
function draw(o, times) {
  const { h } = o, sec = n => (n / 1000).toFixed(2) + " s", name = monthName(month);
  $("after").hidden = false;
  $("steps").innerHTML = [
    [sec(times[0]), `Read ${FILES.length} Excel files`], [sec(times[1]), "Matched files, settings and budget"],
    [sec(times[2]), `Cleaned ${o.total.toLocaleString("en-AU")} cost rows across ${new Set(o.months).size} months`],
    [sec(times[3]), "Checked every row"], [sec(times.reduce((a, b) => a + b)), "Report ready, start to finish"],
  ].map(([n, s]) => `<li><b>${n}</b>${s}</li>`).join("");
  $("rtitle").textContent = `Monthly cost report, ${name}`;
  $("finding").textContent = `${h.finding} ${h.main_reason}`;
  $("kpis").innerHTML = [["Budget", money(h.budget)], ["Actual", money(h.actual)], ["Difference", change(h.over)], ["Year to date difference", change(h.over_ytd)]]
    .map(([k, v]) => `<div><dt>${k}</dt><dd>${v}</dd></div>`).join("");

  const big = Math.max(...o.sites.map(s => s.over), 0), low = Math.min(...o.sites.map(s => s.over), 0), span = big - low || 1, zero = -low / span * 100;
  $("bars").innerHTML = o.sites.map(s => {
    const w = Math.abs(s.over) / span * 100;
    return `<div class="dv" title="${esc(s.site)}: budget ${money(s.budget)}, actual ${money(s.actual)}"><span>${esc(s.site)}</span><span class="track" style="--zero:${zero}%"><i class="${s.over > 0 ? "o" : "u"}" style="left:${s.over > 0 ? zero : zero - w}%;width:${w}%"></i></span><span class="val">${change(s.over)}</span></div>`;
  }).join("");
  $("ttitle").textContent = `${h.worst_site}, cost each month`;
  lastTrend = o.trend; drawTrend();

  const names = [...new Set(o.cats.map(c => c.category))], most = Math.max(...o.cats.map(c => Math.abs(c.over))) || 1;
  const shade = v => `background:color-mix(in srgb,${v > 0 ? "var(--over)" : "var(--blue)"} ${Math.round(Math.abs(v) / most * 45)}%,#fff)`;
  $("heat").innerHTML = `<thead><tr><th>Site</th>${names.map(n => `<th class="r">${esc(n)}</th>`).join("")}<th class="r">Difference</th></tr></thead><tbody>` +
    o.sites.map(s => `<tr><th>${esc(s.site)}</th>${names.map(n => { const v = o.cats.find(c => c.job === s.job && c.category === n).over; return `<td class="r" style="${shade(v)}">${change(v)}</td>`; }).join("")}<td class="r">${change(s.over)}</td></tr>`).join("") +
    `</tbody><tfoot><tr><th>All sites</th>${names.map(n => `<td class="r">${change(o.cats.filter(c => c.category === n).reduce((a, c) => a + c.over, 0))}</td>`).join("")}<td class="r">${change(h.over)}</td></tr></tfoot>`;

  // From the sites' own totals to the true figure
  const naive = o.bridge[0].cents, gap = naive - h.budget, side = v => `${money(Math.abs(v))} ${v > 0 ? "over" : "under"} budget`;
  $("btitle").textContent = `Adding up the site totals would have been ${money(Math.abs(naive - h.actual))} out`;
  $("blead").textContent = `The six files each end with a total. Add those up and ${name.split(" ")[0]} looks ${side(gap)}. The checked answer is ${side(h.over)}. This is where the difference went.`;
  const floor = Math.min(naive, h.actual) * 0.9, top = Math.max(naive, h.actual) * 1.01, at = v => (v - floor) / (top - floor) * 100;
  let run = 0;
  $("bridge").innerHTML = o.bridge.map((b, i) => {
    const end = i === 0 || i === o.bridge.length - 1, from = end ? floor : run, to = end ? b.cents : run + b.cents;
    run = to;
    return `<div class="b ${end ? "end" : ""}"><span>${esc(b.step)}</span><span class="t"><i style="left:${at(Math.min(from, to))}%;width:${Math.abs(at(to) - at(from))}%;background:${end ? "var(--blue)" : b.cents > 0 ? "var(--over)" : "#7FA9C2"}"></i></span><span class="v">${end ? money(b.cents) : change(b.cents)}</span></div>`;
  }).join("") + `<p class="small">Bars start at ${money(floor)}, not zero, so the smaller steps can be seen.</p>`;

  $("ctitle").textContent = h.rows_to_check ? `${h.rows_to_check} rows need a person` : "Nothing needs a person this month";
  $("todo").innerHTML = "<thead><tr><th>Question</th><th>What we know</th><th>Site</th><th>Supplier</th><th>In the total?</th><th class=\"r\">Amount</th></tr></thead><tbody>" +
    o.todo.map((r, i) => `<tr data-i="${i}"><td><button type="button">${esc(r.question)}</button></td><td>${esc(r.detail)}</td><td>${esc(r.site)}</td><td>${esc(r.supplier)}, ${esc(r.invoice)}</td><td><span class="pill ${r.in_total === "Counted" ? "" : "out"}">${esc(r.in_total)}</span></td><td class="r">${r.cents === null ? "" : money(r.cents)}</td></tr>`).join("") + "</tbody>";
  $("todo").onclick = e => { const tr = e.target.closest("tr[data-i]"); if (tr) show(o.todo[tr.dataset.i]); };

  const fixed = o.fixes.reduce((a, f) => a + f.n, 0), max = Math.max(...o.fixes.map(f => f.n), 1);
  $("fixlead").textContent = `${fixed.toLocaleString("en-AU")} fixes in the ${name.split(" ")[0]} files, counted as it ran. Someone doing this by hand would make each one.`;
  $("fixes").innerHTML = o.fixes.map(f => `<div class="fx"><span>${esc(f.fix)}</span><b>${f.n}</b><i style="width:${f.n / max * 100}%"></i></div>`).join("");
  $("checks").innerHTML = "<thead><tr><th>Site</th><th class=\"r\">Rows read</th><th class=\"r\">Used</th><th class=\"r\">Twice</th><th class=\"r\">Left out</th><th>Site total</th></tr></thead><tbody>" +
    o.checks.map(c => `<tr><th>${esc(c.site)}</th><td class="r">${c.rows_read ?? 0}</td><td class="r">${c.rows_included ?? 0}</td><td class="r">${c.rows_duplicate ?? 0}</td><td class="r">${c.rows_held ?? 0}</td><td class="${c.result === "Agrees" ? "good" : "bad"}">${c.result === "Site total is wrong" ? `Out by ${money(Math.abs(c.gap_cents))}` : esc(c.result)}</td></tr>`).join("") + "</tbody>";

  // Shade the site files with what happened to each row and cell
  marks = { rows: new Map(), cells: new Set() };
  for (const j of o.judged) {
    const at = `${j.file}|${j.sheet}|${j.row}`;
    if (j.status !== "included") marks.rows.set(at, j.status === "held" ? "held" : "dup");
    const field = f => o.cols.find(c => c.file === j.file && c.sheet === j.sheet && c.field === f)?.col;
    const mark = (f, yes) => yes && marks.cells.add(`${at}|${field(f)}`);
    mark("date", j.date && j.date_raw !== j.date);
    mark("supplier", j.supplier_known && j.supplier_raw !== j.supplier);
    mark("category", j.category && j.category_raw !== null && j.category_raw !== j.category);
    mark(j.has_gst ? "amount with gst" : "amount", j.cents !== null && (j.has_gst || typeof j.amount_raw === "string"));
  }
  $("key").innerHTML = `<span><i style="background:var(--fixed)"></i>Fixed</span><span><i style="background:#F1EFEA"></i>Typed twice, removed</span><span><i style="background:var(--left)"></i>Left out for a person</span>`;
  drawGrid();
}

let lastTrend = null;
function drawTrend() {
  if (!lastTrend || $("after").hidden) return;
  const svg = $("trend"), W = svg.clientWidth || 400, H = 236, L = 48, R = 12, T = 12, B = 28, d = lastTrend;
  const v = d.flatMap(p => [p.budget, p.actual]), step = 2500000, lo = Math.floor(Math.min(...v) / step) * step, hi = Math.max(Math.ceil(Math.max(...v) / step) * step, lo + step);
  const x = i => d.length < 2 ? (L + W - R) / 2 : L + 14 + i * (W - L - R - 28) / (d.length - 1), y = c => T + (hi - c) / (hi - lo) * (H - T - B);
  const line = k => d.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)} ${y(p[k]).toFixed(1)}`).join("");
  let s = "";
  for (let c = lo; c <= hi; c += step) s += `<line x1="${L}" x2="${W - R}" y1="${y(c)}" y2="${y(c)}" stroke="#E3DFD6"/><text x="${L - 8}" y="${y(c) + 4}" text-anchor="end">$${c / 100000}K</text>`;
  s += `<path d="${line("budget")}" fill="none" stroke="#52607A" stroke-width="1.5" stroke-dasharray="6 4"/><path d="${line("actual")}" fill="none" stroke="#C2571A" stroke-width="2" stroke-linejoin="round"/>`;
  s += d.map((p, i) => `<text x="${x(i)}" y="${H - 6}" text-anchor="middle">${monthName(p.month).slice(0, 3)}</text><circle cx="${x(i)}" cy="${y(p.actual)}" r="4.5" fill="#C2571A" stroke="#fff" stroke-width="2"/><rect x="${x(i) - 26}" y="0" width="52" height="${H}" fill="transparent"><title>${monthName(p.month)}: actual ${money(p.actual)}, budget ${money(p.budget)}</title></rect>`).join("");
  svg.setAttribute("aria-label", d.map(p => `${monthName(p.month)} actual ${money(p.actual)}, budget ${money(p.budget)}`).join("; "));
  svg.innerHTML = s;
}

// ---------- the spreadsheet viewer ----------
const monthFiles = () => FILES.filter(f => f.name.startsWith(month + "/")).sort((a, b) => siteWord(a.name) < siteWord(b.name) ? -1 : 1);
const tabsHtml = (list, on, label) => list.map(n => `<button type="button" role="tab" aria-selected="${n === on}" data-n="${esc(n)}">${esc(label(n))}</button>`).join("");
const siteWord = name => Object.keys(QUIRKS).find(w => name.toLowerCase().includes(w));
function pick(name, tab) {
  file = name; sheet = tab || books.get(name).SheetNames[0];
  $("files").innerHTML = tabsHtml(monthFiles().map(f => f.name), file, n => { const w = siteWord(n); return w[0].toUpperCase() + w.slice(1); });
  const sheets = books.get(file).SheetNames;
  $("sheets").innerHTML = tabsHtml(sheets, sheet, n => n);
  $("fname").textContent = file.split("/")[1];
  $("quirk").textContent = QUIRKS[siteWord(file)];
  drawGrid();
}
function drawGrid(look) {
  const ws = books.get(file).Sheets[sheet], range = XLSX.utils.decode_range(ws["!ref"]);
  let html = "<thead><tr><th></th>";
  for (let c = 0; c <= range.e.c; c++) html += `<th>${XLSX.utils.encode_col(c)}</th>`;
  html += "</tr></thead><tbody>";
  for (let r = 0; r <= range.e.r; r++) {
    const at = `${file}|${sheet}|${r + 1}`;
    html += `<tr id="row${r + 1}" class="${marks?.rows.get(at) || ""}${look === r + 1 ? " look" : ""}"><th>${r + 1}</th>`;
    for (let c = 0; c <= range.e.c; c++) {
      const a = XLSX.utils.encode_cell({ r, c }), cell = ws[a], typed = edits.get(`${file}|${sheet}|${a}`);
      const text = typed !== undefined ? typed : cell ? cell.w ?? cell.v : "";
      html += `<td class="${cell?.t === "n" ? "num" : ""}${marks?.cells.has(`${at}|${c + 1}`) ? " fix" : ""}${typed !== undefined ? " edited" : ""}"${cell && cell.v !== "" ? ` data-a="${a}" contenteditable="plaintext-only" spellcheck="false"` : ""}>${esc(text)}</td>`;
    }
    html += "</tr>";
  }
  const top = $("grid").scrollTop, left = $("grid").scrollLeft;
  $("grid").innerHTML = `<table>${html}</tbody></table>`;
  $("grid").scrollTop = top; $("grid").scrollLeft = left;
}
function show(row) {
  pick(row.file, row.sheet); drawGrid(row.row);
  const tr = $("row" + row.row);
  $("grid").scrollTop = tr.offsetTop - 120; $("grid").scrollLeft = 0;
  document.querySelector(".book").scrollIntoView({ block: "center" });
}
$("files").onclick = e => { const b = e.target.closest("button"); if (b) { pick(b.dataset.n); $("grid").scrollTop = 0; } };
$("sheets").onclick = e => { const b = e.target.closest("button"); if (b) { pick(file, b.dataset.n); $("grid").scrollTop = 0; } };
$("grid").addEventListener("keydown", e => { if (e.key === "Enter" && e.target.dataset.a) { e.preventDefault(); e.target.blur(); } });
$("grid").addEventListener("focusin", e => { if (e.target.dataset.a) e.target.dataset.was = e.target.textContent; });
$("grid").addEventListener("focusout", e => {
  const td = e.target; if (!td.dataset.a || td.textContent === td.dataset.was) return;
  const text = td.textContent.trim(), number = text.replace(/[$,\s]/g, ""), cell = books.get(file).Sheets[sheet][td.dataset.a];
  edits.set(`${file}|${sheet}|${td.dataset.a}`, cell.t === "n" && !isDate(cell) && number !== "" && !isNaN(number) ? +number : text);
  td.classList.add("edited");
  $("status").textContent = "You changed a cell. Press the button to make the report with your change.";
});

// ---------- cost of the current report ----------
function calc() {
  const hours = Math.max(0, +$("hours").value || 0) * 12, cost = hours * Math.max(0, +$("rate").value || 0);
  $("answer").textContent = `That is ${Math.round(hours).toLocaleString("en-AU")} hours and $${Math.round(cost).toLocaleString("en-AU")} a year spent putting one report together.`;
}
$("hours").oninput = $("rate").oninput = calc; calc();

// ---------- the SQL ----------
function code(name) {
  $("stepTabs").innerHTML = tabsHtml(STEPS.map(s => s.name), name, n => n.replace(".sql", "").replace(/_/g, " "));
  $("sql").innerHTML = esc(STEPS.find(s => s.name === name).sql).replace(/^(\s*--.*|.*?)(\s--.*)?$/gm, (m, a, b) => /^\s*--/.test(a) ? `<i>${a}</i>` : b ? `${a}<i>${b}</i>` : m);
  $("sql").scrollTop = 0;
}
$("stepTabs").onclick = e => { const b = e.target.closest("button"); if (b) code(b.dataset.n); };
code(STEPS[1].name);

const sizes = new ResizeObserver(drawTrend); sizes.observe($("trend"));

// ---------- start ----------
(async () => {
  try {
    await Promise.all(FILES.map(async f => {
      const res = await fetch(f.path);
      if (!res.ok) throw new Error(f.path + " " + res.status);
      bytes.set(f.name, new Uint8Array(await res.arrayBuffer()));
    }));
    const months = [...new Set(FILES.filter(f => f.name.includes("/")).map(f => f.name.slice(0, 7)))].sort().reverse();
    for (const f of FILES) if (f.name.includes("/")) books.set(f.name, open(bytes.get(f.name)));
    month = months[0];
    $("month").innerHTML = months.map(m => `<option value="${m}">${monthName(m)}</option>`).join("");
    const first = () => pick(monthFiles().find(f => siteWord(f.name) === "tuart").name);
    first();
    $("month").onchange = async () => { month = $("month").value; const ran = marks !== null; marks = null; first(); if (ran) await makeReport(); };
    $("run").onclick = async () => { if (await makeReport()) $("steps").closest("section").scrollIntoView({ block: "start" }); };
    $("month").disabled = $("run").disabled = false;
    $("run").textContent = "Make the report";
  } catch (error) {
    console.error(error);
    $("run").textContent = "Not available";
    $("status").textContent = "The files did not load. Please reload the page.";
  }
})();
}
