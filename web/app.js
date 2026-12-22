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
    const out = Object.fromEntries(Object.entries(QUERIES).map(([name, sql]) => [name, all(sql)]));
    const judged = all("SELECT j.* FROM judged j JOIN run ON month = report_month"), cols = all("SELECT * FROM columns_found");
    db.close();
    draw(out);
    shade(judged, cols);
    const sec = n => (n / 1000).toFixed(2) + " s", total = times.reduce((a, b) => a + b);
    $("times").innerHTML = [[`Read ${FILES.length} Excel files`, times[0]], ["Match files, settings and budget", times[1]],
      [`Clean ${out.count[0].n.toLocaleString("en-AU")} rows`, times[2]], ["Check every row", times[3]], ["Build the report", times[4]], ["Start to finish", total]]
      .map(([what, n]) => `<li><span>${what}</span><b>${sec(n)}</b></li>`).join("");
    $("speed").textContent = (total / 1000).toFixed(1) + " seconds"; $("speednote").textContent = "to build the whole report, measured on your device just now";
    $("nowtext").textContent = ["finding", "main_reason", "waiting"].map(k => out.head[0][k]).join(" ");
    $("times").hidden = $("now").hidden = false;
    $("status").textContent = edits.size ? `Built with your ${edits.size === 1 ? "change" : edits.size + " changes"}. Reload the page to undo.` : "Done. The shaded cells show what was fixed.";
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
function draw(o) {
  const h = o.head[0], name = monthName(h.report_month);
  $("rtitle").textContent = `Monthly cost report, ${name}`;
  $("finding").innerHTML = `<span>${esc(h.finding)}</span> <span>${esc(h.main_reason)}</span>`;
  $("waiting").textContent = h.waiting;
  $("kpis").innerHTML = [["Budget", money(h.budget)], ["Actual", money(h.actual)], ["Difference", change(h.over)], [`Difference since ${monthName(o.trend[0].month).split(" ")[0]}`, change(h.over_ytd)]]
    .map(([k, v]) => `<div><dt>${k}</dt><dd>${v}</dd></div>`).join("");

  const big = Math.max(...o.sites.map(s => s.over), 0), low = Math.min(...o.sites.map(s => s.over), 0), span = big - low || 1, zero = -low / span * 100;
  $("bars").innerHTML = `<div class="dv ends"><span></span><span class="track" style="--zero:${zero}%">${low < 0 ? `<em style="right:${100 - zero}%">Under</em>` : ""}${big > 0 ? `<em style="left:${zero}%">Over</em>` : ""}</span></div>` + o.sites.map(s => {
    const w = Math.abs(s.over) / span * 100;
    return `<div class="dv" title="${esc(s.site)}: budget ${money(s.budget)}, actual ${money(s.actual)}"><span>${esc(s.site)}</span><span class="track" style="--zero:${zero}%"><i class="${s.over > 0 ? "o" : "u"}" style="left:${s.over > 0 ? zero : zero - w}%;width:${w}%"></i></span><span class="val">${change(s.over)}</span></div>`;
  }).join("");
  $("ttitle").textContent = `${h.worst_site}, cost each month`;
  $("dots").textContent = o.trend.some(p => p.actual > p.budget) ? "Orange dots are months over budget." : "";
  lastTrend = o.trend; drawTrend();

  // The Excel report's own two tables, as real text so they stay sharp at any size
  const since = `since ${monthName(o.trend[0].month).split(" ")[0]}`, pct = r => { const p = r.budget ? (r.over / r.budget * 100).toFixed(1) : "0.0"; return `${+p > 0 ? "+" : ""}${+p === 0 ? "0.0" : p}%`; };
  const cells = r => [money(r.budget), money(r.actual), change(r.over), pct(r), money(r.budget_ytd), money(r.actual_ytd), change(r.over_ytd)].map(v => `<td class="r">${v}</td>`).join("");
  $("xtitle").textContent = `Monthly cost report, ${name}`;
  $("xsites").innerHTML = `<thead><tr><th>Site</th>${["Budget", "Actual", "Difference", "Difference %", `Budget ${since}`, `Actual ${since}`, `Difference ${since}`].map(t => `<th class="r">${t}</th>`).join("")}</tr></thead><tbody>` +
    o.sites.map(r => `<tr><th>${esc(r.site)}</th>${cells(r)}</tr>`).join("") + `</tbody><tfoot><tr><th>All sites</th>${cells(h)}</tr></tfoot>`;
  const kinds = [...new Set(o.cats.map(c => c.category))], most = Math.max(...o.cats.map(c => Math.abs(c.over)), 1);
  $("xcats").innerHTML = `<thead><tr><th>Site</th>${kinds.map(k => `<th class="r">${esc(k)}</th>`).join("")}</tr></thead><tbody>` + o.sites.map(r => `<tr><th>${esc(r.site)}</th>${kinds.map(k => {
    const v = o.cats.find(c => c.job === r.job && c.category === k)?.over ?? 0;
    return `<td class="r" style="background:rgba(${v > 0 ? "237,166,121" : "143,185,211"},${(Math.abs(v) / most).toFixed(2)})">${change(v)}</td>`; }).join("")}</tr>`).join("") + "</tbody>";

  // From the sites' own totals to the true figure
  const naive = o.bridge[0].cents, gap = naive - h.budget, side = v => `${money(Math.abs(v))} ${v > 0 ? "over" : "under"} budget`;
  const caught = -(o.bridge[2].cents + o.bridge[3].cents), held = h.held_cents;
  $("btitle").textContent = `${money(caught)} that should never have been counted`;
  $("blead").textContent = `The six files each end with a total. Add those up and ${name.split(" ")[0]} looks ${side(gap)}. But ${money(caught)} of what they counted is GST and lines typed in twice. The checked answer is ${side(h.over)}${held ? `, with ${money(held)} still waiting for a person` : ""}.`;
  // Every bar is measured from the budget, so the axis starts at a true zero
  const last = o.bridge.length - 1, bars = []; let run = 0;
  for (const [i, b] of o.bridge.entries()) {
    if (!b.cents) continue;
    const end = i === 0 || i === last, from = end ? 0 : run, to = end ? b.cents - h.budget : run + b.cents;
    bars.push({ from, to, end, label: i === 0 ? "Before checking" : i === last ? "After checking" : b.step, value: end ? side(to).replace(" budget", "") : change(b.cents), kind: end ? "end" : i === 2 || i === 3 ? "caught" : "" });
    run = to;
  }
  const lo = Math.min(0, ...bars.map(b => b.to)), hi = Math.max(0, ...bars.map(b => b.to)), at = v => (v - lo) / (hi - lo || 1) * 100;
  $("bridge").innerHTML = `<div class="b top"><span></span><span class="t"><em style="left:${at(0)}%" class="${at(0) > 70 ? "flip" : ""}">Budget ${money(h.budget)}</em></span></div>` + bars.map((b, i) =>
    `<div class="b ${b.kind}"><span>${esc(b.label)}</span><span class="t" style="--zero:${at(0)}%"><i style="left:${at(Math.min(b.from, b.to))}%;width:${Math.abs(at(b.to) - at(b.from))}%"></i>${i < bars.length - 1 ? `<u style="left:${at(b.to)}%"></u>` : ""}</span><span class="v">${b.value}</span></div>`).join("");

  $("ctitle").textContent = h.rows_to_check ? `${h.rows_to_check} questions only a person can answer` : "Nothing needs a person this month";
  $("todo").innerHTML = "<thead><tr><th>Question</th><th>What we know</th><th>Site</th><th>Supplier</th><th>In the total?</th><th class=\"r\">Amount</th></tr></thead><tbody>" +
    o.todo.map((r, i) => `<tr data-i="${i}"><td><button type="button">${esc(r.question)}</button></td><td>${esc(r.detail)}</td><td>${esc(r.site)}</td><td>${esc(r.supplier)}, ${esc(r.invoice)}</td><td><span class="pill ${r.in_total === "Counted" ? "" : "out"}">${esc(r.in_total)}</span></td><td class="r">${r.cents === null ? "" : money(r.cents)}</td></tr>`).join("") + "</tbody>";
  $("todo").onclick = e => { const tr = e.target.closest("tr[data-i]"); if (tr) show(o.todo[tr.dataset.i]); };

  const fixed = o.fixes.reduce((a, f) => a + f.n, 0), max = Math.max(...o.fixes.map(f => f.n), 1);
  $("fixlead").textContent = `${fixed.toLocaleString("en-AU")} fixes in the ${name.split(" ")[0]} files, counted by the tool as it ran.`;
  $("fixes").innerHTML = [...o.fixes].sort((a, b) => b.n - a.n).map(f => `<div class="fx"><span>${esc(f.fix)}</span><i style="width:${f.n / max * 88}%"></i><b>${f.n}</b></div>`).join("");
  $("checks").innerHTML = "<thead><tr><th>Site</th><th class=\"r\">Read</th><th class=\"r\">Used</th><th class=\"r\">Typed twice</th><th class=\"r\">Left out</th><th>Site total</th></tr></thead><tbody>" +
    o.checks.map(c => `<tr><th>${esc(c.site)}</th><td class="r">${c.rows_read ?? 0}</td><td class="r">${c.rows_included ?? 0}</td><td class="r">${c.rows_duplicate ?? 0}</td><td class="r">${c.rows_held ?? 0}</td><td class="${c.result === "Agrees" ? "good" : "bad"}">${c.result === "Site total is wrong" ? `Out by ${money(Math.abs(c.gap_cents))}` : c.result === "Agrees" ? "Matches" : esc(c.result)}</td></tr>`).join("") + "</tbody>";

  $("proof").innerHTML = [[money(caught), "of GST and double entries caught before they reached the total"], [fixed.toLocaleString("en-AU"), "fixes made in the six files for the month"],
    [h.rows_to_check, "doubtful rows set aside for a person, each with its file and row number"], ["1 second", "or so to build the whole report, once the files are in", "speed"]]
    .map(([n, what, id]) => `<div><dt${id ? ` id="${id}note"` : ""}>${what}</dt><dd${id ? ` id="${id}"` : ""}>${n}</dd></div>`).join("");
  $("rowcount").textContent = o.count[0].n.toLocaleString("en-AU");
}

// Shade the site files with what happened to each row and cell
function shade(judged, cols) {
  marks = { rows: new Map(), cells: new Set() };
  for (const j of judged) {
    const at = `${j.file}|${j.sheet}|${j.row}`;
    if (j.status !== "included") marks.rows.set(at, j.status === "held" ? "held" : "dup");
    const field = f => cols.find(c => c.file === j.file && c.sheet === j.sheet && c.field === f)?.col;
    const mark = (f, yes) => yes && marks.cells.add(`${at}|${field(f)}`);
    mark("date", j.date && j.date_raw !== j.date);
    mark("supplier", j.supplier_known && j.supplier_raw !== j.supplier);
    mark("category", j.category && j.category_raw !== null && j.category_raw !== j.category);
    mark(j.has_gst ? "amount with gst" : "amount", j.cents !== null && (j.has_gst || typeof j.amount_raw === "string"));
  }
  $("key").innerHTML = `<span><i style="background:var(--fixed)"></i>Fixed</span><span><i style="background:#EDEDED"></i>Typed twice, removed</span><span><i style="background:var(--left)"></i>Left out for a person</span>`;
  drawGrid();
}

let lastTrend = null;
function drawTrend() {
  if (!lastTrend) return;
  // Each point carries its own value and each line its own name, so no grid, scale or legend is needed
  const svg = $("trend"), W = svg.clientWidth || 400, H = 226, L = 24, R = 72, T = 26, B = 50, d = lastTrend;
  const v = d.flatMap(p => [p.budget, p.actual]), lo = Math.min(...v), hi = Math.max(...v, lo + 1), n = d.length - 1;
  const x = i => n ? L + i * (W - L - R) / n : W / 2, y = c => T + (hi - c) / (hi - lo) * (H - T - B);
  const line = k => d.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)} ${y(p[k]).toFixed(1)}`).join("");
  let ya = y(d[n].actual), yb = y(d[n].budget);
  if (Math.abs(ya - yb) < 18) { const mid = (ya + yb) / 2, up = ya <= yb ? -9 : 9; ya = mid + up; yb = mid - up; }
  let s = `<line x1="0" x2="${W}" y1="${H - 24}" y2="${H - 24}" stroke="#000" stroke-width="2"/>`;
  if (!n) s += `<line x1="${x(0) - 30}" x2="${x(0) + 8}" y1="${y(d[0].budget)}" y2="${y(d[0].budget)}" stroke="#000" stroke-width="2.25" stroke-dasharray="6 4"/>`;
  s += `<path d="${line("budget")}" fill="none" stroke="#000" stroke-width="2.25" stroke-dasharray="6 4"/><path d="${line("actual")}" fill="none" stroke="#0B5786" stroke-width="3.5" stroke-linejoin="round"/>`;
  s += `<text x="${x(n) + 12}" y="${ya + 5}" class="strong">Actual</text><text x="${x(n) + 12}" y="${yb + 5}">Budget</text>`;
  s += d.map((p, i) => { const over = p.actual > p.budget;
    return `<text x="${x(i)}" y="${H - 6}" text-anchor="middle">${monthName(p.month).slice(0, 3)}</text><circle cx="${x(i)}" cy="${y(p.actual)}" r="5" fill="${over ? "#C2571A" : "#0B5786"}" stroke="#fff" stroke-width="2"/><text x="${x(i)}" y="${y(p.actual) + (over ? -12 : 21)}" text-anchor="middle" class="strong">$${Math.round(p.actual / 100000)}K</text><rect x="${x(i) - 26}" y="0" width="52" height="${H}" fill="transparent"><title>${monthName(p.month)}: actual ${money(p.actual)}, budget ${money(p.budget)}</title></rect>`; }).join("");
  svg.setAttribute("aria-label", d.map(p => `${monthName(p.month)} actual ${money(p.actual)}, budget ${money(p.budget)}`).join("; "));
  svg.innerHTML = s;
}

// ---------- the messy cards and the one row story ----------
const dmy = iso => `${+iso.slice(8)}/${+iso.slice(5, 7)}/${iso.slice(0, 4)}`;
const asTyped = v => typeof v === "string" && /^\d{4}-\d\d-\d\d$/.test(v) ? dmy(v) : String(v);
const amount = v => typeof v === "number" ? v.toLocaleString("en-AU", { minimumFractionDigits: 2 }) : v;
function drawIntro(s) {
  const tilt = ["-0.9deg", "0.6deg", "-0.4deg", "0.9deg", "-0.6deg", "0.5deg"];
  $("cards").innerHTML = Object.values(s.samples).map((rows, i) => `<div class="card" style="--tilt:${tilt[i]}"><b>${esc(rows[0].file.split("/")[1])}</b>` +
    rows.map(r => `<span><i>${esc(asTyped(r.date_raw))}</i><i>${esc(r.supplier_raw)}</i><i>${esc(amount(r.amount_raw))}</i></span>`).join("") + "</div>").join("");
  const r = s.story, cell = s.cats.find(c => c.job === r.job && c.category === r.category);
  const list = pairs => `<dl>${pairs.map(([k, v]) => `<dt>${k}</dt><dd>${esc(v)}</dd>`).join("")}</dl>`;
  $("walk").innerHTML = `
    <li class="raw"><h3>Read</h3><p>Copied exactly as typed, so you can always go back to it.</p>${list([["Date", r.date_raw], ["Supplier", r.supplier_raw], ["Category", r.category_raw], ["Amount", r.amount_raw]])}</li>
    <li class="clean"><h3>Clean</h3><p>One date style, one name per supplier, real numbers without GST.</p>${list([["Date", `${+r.date.slice(8)} ${monthName(r.date.slice(0, 7))}`], ["Supplier", r.supplier], ["Category", r.category], ["Amount", "$" + amount(r.cents / 100)]])}</li>
    <li><h3>Check</h3><p>Each row is tested before it counts. Doubtful ones go to a person.</p><ul><li>The date is in this month</li><li>The category is known</li><li>It is not typed in twice</li><li>The amount is a normal size</li><li>Counted</li></ul></li>
    <li><h3>Report</h3><p>It joins the other rows in one figure on the report.</p><div class="sum"><b>${money(cell.actual)}</b><span>${esc(r.category)} at ${esc(r.site)}, from ${r.peers} rows. That is ${money(Math.abs(cell.over))} ${cell.over > 0 ? "over" : "under"} budget.</span><div class="vs"><span>Budget</span><i class="plan" style="width:${cell.budget / Math.max(cell.budget, cell.actual) * 100}%"></i><b>${money(cell.budget)}</b><span>Actual</span><i style="width:${cell.actual / Math.max(cell.budget, cell.actual) * 100}%"></i><b>${money(cell.actual)}</b></div></div></li>`;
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
  if (!books.size) return;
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
month = SNAPSHOT.head[0].report_month;
draw(SNAPSHOT); drawIntro(SNAPSHOT);

const script = src => new Promise((done, fail) => { const s = document.createElement("script"); s.src = src; s.onload = done; s.onerror = () => fail(new Error(src)); document.body.append(s); });
(async () => {
  try {
    await Promise.all([script("lib/xlsx.core.min.js"), script("lib/sql-wasm-inline.js")]);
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
    $("month").onchange = async () => { month = $("month").value; marks = null; first(); await makeReport(); };
    $("run").onclick = makeReport;
    $("month").disabled = $("run").disabled = false;
    $("run").textContent = "Make the report";
  } catch (error) {
    console.error(error);
    $("run").textContent = "Not available";
    $("status").textContent = "The files did not load. Please reload the page.";
  }
})();
}
