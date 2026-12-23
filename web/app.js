"use strict";
{
const $ = id => document.getElementById(id);
const esc = v => String(v ?? "").replace(/[&<>"']/g, c => "&#" + c.charCodeAt(0) + ";");
const whole = c => Math.round(Math.abs(c) / 100).toLocaleString("en-AU");
const money = c => (c < 0 ? "−$" : "$") + whole(c);
const change = c => (Math.round(c / 100) === 0 ? "" : c < 0 ? "−" : "+") + "$" + whole(c);
const signed = n => (+n > 0 ? "+" : "") + String(+n === 0 ? "0.0" : n).replace("-", "−");   // a true minus sign, as wide as the plus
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
let month, file, sheet, marks = null, last = null, SQL;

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
    const db = new SQL.Database(), start = performance.now();
    db.run("CREATE TABLE raw_cells (file, sheet, row, col, value); BEGIN");
    const add = db.prepare("INSERT INTO raw_cells VALUES (?,?,?,?,?)");
    for (const f of FILES) for (const cell of cellsOf(f.name, open(bytes.get(f.name)))) add.run(cell);
    add.free();
    db.run("COMMIT; CREATE TABLE run (report_month)");
    db.run("INSERT INTO run VALUES (?)", [month]);
    for (const step of STEPS) db.exec(step.sql);
    const all = sql => { const [res] = db.exec(sql); return res ? res.values.map(v => Object.fromEntries(res.columns.map((c, i) => [c, v[i]]))) : []; };
    const out = Object.fromEntries(Object.entries(QUERIES).map(([name, sql]) => [name, all(sql)]));
    const judged = all("SELECT j.* FROM judged j JOIN run ON month = report_month"), cols = all("SELECT * FROM columns_found");
    db.close();
    const seconds = ((performance.now() - start) / 1000).toFixed(1);
    draw(out);
    shade(judged, cols);
    last = { out, judged };
    $("speed").textContent = seconds + " seconds"; $("speednote").textContent = "to build the whole report, measured on your device just now";
    $("undo").hidden = !edits.size;
    $("status").textContent = `Done. Read ${FILES.length} Excel files and checked ${out.count[0].n.toLocaleString("en-AU")} rows in ${seconds} seconds${edits.size ? ", with your changes" : ""}.`;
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
  $("waiting").textContent = h.waiting; $("nowtext").textContent = `${h.finding} ${h.main_reason}`;
  $("kpis").innerHTML = [["Budget", money(h.budget)], ["Actual", money(h.actual)], ["Difference", change(h.over)], [`Difference since ${monthName(o.trend[0].month).split(" ")[0]}`, change(h.over_ytd)]]
    .map(([k, v]) => `<div><dt>${k}</dt><dd>${v}</dd></div>`).join("");

  const big = Math.max(...o.sites.map(s => s.over), 0), low = Math.min(...o.sites.map(s => s.over), 0), span = big - low || 1, zero = -low / span * 100;
  $("bars").innerHTML = o.sites.map(s => {
    const w = Math.abs(s.over) / span * 100;
    return `<div class="dv" title="${esc(s.site)}: budget ${money(s.budget)}, actual ${money(s.actual)}"><span>${esc(s.site)}</span><span class="track" style="--zero:${zero}%"><i class="${s.over > 0 ? "o" : "u"}" style="left:${s.over > 0 ? zero : zero - w}%;width:${w}%"></i></span><span class="val">${change(s.over)}</span></div>`;
  }).join("");
  $("stitle").textContent = h.sites_title; $("ttitle").textContent = h.trend_title;
  lastTrend = o.trend; drawTrend();

  // The Excel report's own two tables, as real text so they stay sharp at any size
  const since = `since ${monthName(o.trend[0].month).split(" ")[0]}`, pct = r => signed((r.budget ? r.over / r.budget * 100 : 0).toFixed(1)) + "%";
  const cells = r => [money(r.budget), money(r.actual), change(r.over), pct(r), money(r.budget_ytd), money(r.actual_ytd), change(r.over_ytd)].map(v => `<td class="r">${v}</td>`).join("");
  $("xtitle").textContent = `Monthly cost report, ${name}`;
  $("xsites").innerHTML = `<thead><tr class="group"><td></td><th colspan="4" scope="colgroup">${name}</th><th colspan="3" scope="colgroup">S${since.slice(1)}</th></tr><tr><th>Site</th>` +
    ["Budget", "Actual", "Difference", "Difference %"].map(t => `<th class="r">${t}</th>`).join("") + ["Budget", "Actual", "Difference"].map(t => `<th class="r">${t}<span class="since"> ${since}</span></th>`).join("") + "</tr></thead><tbody>" +
    o.sites.map(r => `<tr><th>${esc(r.site)}</th>${cells(r)}</tr>`).join("") + `</tbody><tfoot><tr><th>All sites</th>${cells(h)}</tr></tfoot>`;
  const kinds = [...new Set(o.cats.map(c => c.category))], most = Math.max(...o.cats.map(c => Math.abs(c.over)), 1);
  const inThousands = c => signed((c / 100000).toFixed(1));
  $("xcats").innerHTML = `<thead><tr><th>Site</th>${kinds.map(k => `<th class="r">${esc(k).replace(/^(\w{6})(\w{6,})$/, "$1&shy;$2")}</th>`).join("")}</tr></thead><tbody>` + o.sites.map(r => `<tr><th>${esc(r.site)}</th>${kinds.map(k => {
    const v = o.cats.find(c => c.job === r.job && c.category === k)?.over ?? 0;
    return `<td class="r" style="background:rgba(${v > 0 ? "237,166,121" : "143,185,211"},${(Math.abs(v) / most).toFixed(2)})"><span class="full">${change(v)}</span><span class="phone">${inThousands(v)}</span></td>`; }).join("")}</tr>`).join("") + "</tbody>";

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
  $("todo").innerHTML = "<thead><tr><th>Question</th><th>What is known</th><th>Site</th><th>Supplier</th><th>In the total?</th><th class=\"r\">Amount</th></tr></thead><tbody>" +
    o.todo.map((r, i) => `<tr data-i="${i}"><td><button type="button">${esc(r.question)}</button></td><td>${esc(r.detail)}</td><td>${esc(r.site)}</td><td>${esc(r.supplier)}, ${esc(r.invoice)}</td><td><span class="pill ${r.in_total === "Counted" ? "" : "out"}">${esc(r.in_total)}</span></td><td class="r">${r.cents === null ? "" : money(r.cents)}</td></tr>`).join("") + "</tbody>";
  $("todo").classList.remove("all"); $("more").parentElement.hidden = o.todo.length <= 5; $("more").textContent = `Show all ${o.todo.length} questions`;
  $("todo").onclick = e => { const tr = e.target.closest("tr[data-i]"); if (tr) show(o.todo[tr.dataset.i]); };

  const fixed = o.fixes.reduce((a, f) => a + f.n, 0), max = Math.max(...o.fixes.map(f => f.n), 1);
  $("fixtitle").textContent = `${fixed.toLocaleString("en-AU")} fixes in the ${name.split(" ")[0]} files`;
  $("fixes").innerHTML = [...o.fixes].sort((a, b) => b.n - a.n).map(f => `<div class="fx"><span>${esc(f.fix)}</span><i style="width:${f.n / max * 88}%"></i><b>${f.n}</b></div>`).join("");
  const sum = key => o.checks.reduce((a, c) => a + (c[key] ?? 0), 0), all = ["rows_read", "rows_included", "rows_duplicate", "rows_held"].map(sum), wrong = o.checks.filter(c => c.result !== "Agrees");
  $("checklead").textContent = `${all[0]} rows read: ${all[1]} used, ${all[2]} typed in twice and ${all[3]} left out for a person. ` + (wrong.length ? `The tool also adds up each file and compares it with the total the site wrote. ${["", "One does", "Two do", "Three do", "Four do", "Five do"][wrong.length] || wrong.length + " do"} not match.` : "Every total the sites wrote matches their rows.");
  $("checks").innerHTML = "<thead><tr><th>Site</th><th class=\"r\">Read</th><th class=\"r\">Used</th><th class=\"r\">Typed twice</th><th class=\"r\">Left out</th><th>Site total</th></tr></thead><tbody>" +
    o.checks.map(c => `<tr><th>${esc(c.site)}</th><td class="r">${c.rows_read ?? 0}</td><td class="r">${c.rows_included ?? 0}</td><td class="r">${c.rows_duplicate ?? 0}</td><td class="r">${c.rows_held ?? 0}</td><td class="${c.result === "Agrees" ? "good" : "bad"}">${c.result === "Site total is wrong" ? `Out by ${money(Math.abs(c.gap_cents))}` : c.result === "Agrees" ? "Matches" : esc(c.result)}</td></tr>`).join("") + `</tbody><tfoot><tr><th>All sites</th>${all.map(n => `<td class="r">${n}</td>`).join("")}<td></td></tr></tfoot>`;

  $("proof").innerHTML = [[money(caught), "of GST and double entries caught before they reached the total"], [fixed.toLocaleString("en-AU"), `fixes made in the six ${name.split(" ")[0]} files`],
    [h.rows_to_check, "doubtful rows listed for a person, each with its file and row number"], ["1 second", "or so to build the whole report, once the files are in", "speed"]]
    .map(([n, what, id]) => `<div><dt${id ? ` id="${id}note"` : ""}>${what}</dt><dd${id ? ` id="${id}"` : ""}>${n}</dd></div>`).join("");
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
  $("key").innerHTML = `<span><i class="fixed"></i>Fixed</span><span><i class="dup"></i>Typed twice, removed</span><span><i class="held"></i>Left out for a person</span>`;
  drawGrid();
}

let lastTrend = null;
function drawTrend() {
  if (!lastTrend) return;
  // Only the peak and the latest month are labelled, and each line is named at its end
  const svg = $("trend"), W = svg.clientWidth || 400, H = 226, L = 16, R = 112, T = 26, B = 40, d = lastTrend, n = d.length - 1;
  const v = d.flatMap(p => [p.budget, p.actual]), lo = Math.min(...v), hi = Math.max(...v, lo + 1), k = c => `$${Math.round(c / 100000)}K`;
  const x = i => n ? L + i * (W - L - R) / n : L + 40, y = c => T + (hi - c) / (hi - lo) * (H - T - B);
  const line = key => d.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)} ${y(p[key]).toFixed(1)}`).join("");
  let ya = y(d[n].actual), yb = y(d[n].budget);
  if (Math.abs(ya - yb) < 20) { const mid = (ya + yb) / 2, up = ya <= yb ? -10 : 10; ya = mid + up; yb = mid - up; }
  const peak = d.reduce((m, p, i) => p.actual > d[m].actual ? i : m, 0);
  let s = `<line x1="0" x2="${x(n) + 8}" y1="${H - 24}" y2="${H - 24}" stroke="#000" stroke-width="1.5"/>`;
  if (!n) s += `<line x1="${x(0) - 30}" x2="${x(0) + 6}" y1="${y(d[0].budget)}" y2="${y(d[0].budget)}" stroke="#000" stroke-width="1.5" stroke-dasharray="5 4"/>`;
  s += `<path d="${line("budget")}" fill="none" stroke="#000" stroke-width="1.5" stroke-dasharray="5 4"/><path d="${line("actual")}" fill="none" stroke="#0B5786" stroke-width="3" stroke-linejoin="round"/>`;
  s += [...new Set([peak, n])].map(i => `<circle cx="${x(i)}" cy="${y(d[i].actual)}" r="4.5" fill="#0B5786"/>`).join("");
  if (peak !== n) s += `<text x="${x(peak)}" y="${y(d[peak].actual) - 12}" text-anchor="middle" class="strong">${k(d[peak].actual)}</text>`;
  s += `<text x="${x(n) + 12}" y="${ya + 5}">Actual ${k(d[n].actual)}</text><text x="${x(n) + 12}" y="${yb + 5}">Budget ${k(d[n].budget)}</text>`;
  s += d.map((p, i) => `<text x="${x(i)}" y="${H - 6}" text-anchor="middle">${monthName(p.month).slice(0, 3)}</text><rect x="${x(i) - 26}" y="0" width="52" height="${H}" fill="transparent"><title>${monthName(p.month)}: actual ${money(p.actual)}, budget ${money(p.budget)}</title></rect>`).join("");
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
  $("rowcount").textContent = `${s.count[0].n.toLocaleString("en-AU")} rows the sites have sent since ${monthName(s.trend[0].month).split(" ")[0]}`; $("rowsright").textContent = s.count[0].n.toLocaleString("en-AU");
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
  let html = "<thead><tr><td class=\"corner\"></td>";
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
function bring(row) {       // scrolls the sheet so the row sits just below the headings
  $("grid").scrollTop = $("row" + Math.max(1, row - 3)).offsetTop - $("grid").querySelector("thead").offsetHeight; $("grid").scrollLeft = 0;
}
function show(row) {
  if (!books.size) return;
  pick(row.file, row.sheet); drawGrid(row.row);
  bring(row.row);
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
  $("status").textContent = "You changed a cell. Press the button to make the report with your change."; $("undo").hidden = false;
});

$("undo").onclick = () => { edits.clear(); $("caught").textContent = ""; drawGrid(); makeReport(); };
$("more").onclick = () => { $("todo").classList.add("all"); $("more").parentElement.hidden = true; };

// ---------- four common mistakes to try, made in rows 7 and 8 of the Tuart file ----------
const SLIPS = {
  zero: at => ({ G7: "$" + (parseFloat(at("G7").replace(/[$,]/g, "")) * 10).toLocaleString("en-AU", { minimumFractionDigits: 2 }) }),
  date: () => { const [y, m] = month.split("-"); return { B7: `${new Date(y, m, 0).getDate() + 1}.${+m}.${y.slice(2)}` }; },  // the day after the last one
  name: at => ({ D7: at("D7").slice(0, 3) + at("D7").slice(4) }),                                                              // one letter missing
  twice: at => Object.fromEntries(["B", "C", "D", "E", "F", "G"].map(c => [c + 8, at(c + 7)])),
};
let slipped = [];
$("fool").onclick = async e => {
  const slip = e.target.dataset.slip; if (!slip) return;
  for (const key of slipped) edits.delete(key);
  pick(monthFiles().find(f => siteWord(f.name) === "tuart").name);
  const tab = books.get(file).Sheets[sheet], row = slip === "twice" ? 8 : 7;
  slipped = Object.entries(SLIPS[slip](a => String(tab[a].v))).map(([a, text]) => { edits.set(`${file}|${sheet}|${a}`, text); return `${file}|${sheet}|${a}`; });
  $("caught").textContent = "";
  if (!await makeReport()) return;
  drawGrid(row); bring(row);
  const same = r => r.file === file && r.sheet === sheet && r.row === row, asked = last.out.todo.find(same);
  $("caught").innerHTML = "<b>Caught.</b> " + (last.judged.find(same).status === "duplicate" ? "Row 8 is the same line as row 7, so the second copy is not counted."
    : `It asks: <b>${esc(asked.question)}</b> ${esc(asked.detail)}. The row is ${asked.in_total === "Counted" ? "counted until you answer" : "left out until you answer"}.`);
};

// ---------- cost of the current report ----------
function calc() {
  const hours = Math.max(0, +$("hours").value || 0) * 12, cost = hours * Math.max(0, +$("rate").value || 0);
  $("answer").textContent = `That is ${Math.round(hours).toLocaleString("en-AU")} hours and $${Math.round(cost).toLocaleString("en-AU")} a year spent putting one report together.`;
}
$("hours").oninput = $("rate").oninput = calc; calc();

// ---------- the SQL ----------
function code(name) {
  $("stepTabs").innerHTML = tabsHtml(STEPS.map(s => s.name), name, n => n.replace(".sql", "").replace(/_/g, " ").replace(/^(\d) (.)/, (m, d, c) => `${d}. ${c.toUpperCase()}`));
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
    $("month").disabled = $("run").disabled = false; for (const b of document.querySelectorAll("#fool button")) b.disabled = false;
    $("run").textContent = "Make the report";
  } catch (error) {
    console.error(error);
    $("run").textContent = "Not available";
    $("status").textContent = "The files did not load. Please reload the page.";
  }
})();
}
