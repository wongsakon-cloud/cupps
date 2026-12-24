/* global Core, Chart, XLSX, supabase, CONFIG */
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = v => String(v ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const n0 = v => Math.round(v || 0).toLocaleString("en-US");
const hm = m => `${Math.floor(m / 60).toLocaleString("en-US")}:${String(Math.round(m % 60)).padStart(2, "0")}`;
const TN = { KBV: "กระบี่", UBP: "อุบลราชธานี", KKC: "ขอนแก่น", URT: "สุราษฎร์ธานี", NST: "นครศรีธรรมราช", TST: "ตรัง", PHS: "พิษณุโลก" };
const iso = d => d.toISOString().slice(0, 10);
const addDays = (s, n) => iso(new Date(Date.parse(s) + n * 864e5));
const days = () => (Date.parse(S.to) - Date.parse(S.from)) / 864e5 + 1;

let db, me, bounds, airlines = {}, charts = [], seq = 0;
const S = { mode: "month", from: "", to: "", terminal: "", client: "", type: "", grain: "day" };

function toast(msg, err) {
  const p = document.createElement("p"); p.textContent = msg; if (err) p.className = "err";
  $("#toast").append(p); setTimeout(() => p.remove(), err ? 7000 : 3500);
}
async function q(promise) { const { data, error } = await promise; if (error) throw new Error(error.message); return data; }
const CACHED = ["data_bounds", "summary", "compare", "timeline", "gate_pairs"];
async function rpc(fn, args) {
  if (CACHED.includes(fn)) {
    const { data, error } = await db.rpc("cached", { p_fn: fn, p_args: args || {} });
    if (!error) return data;
    if (error.code !== "PGRST202") throw new Error(error.message);   // ยังไม่ได้รัน schema.sql ใหม่ = เรียกแบบเดิม
  }
  return q(db.rpc(fn, args));
}
let xlsxLoad;   // โหลดตัวอ่าน Excel เฉพาะตอนนำเข้า/ส่งออก
const loadXlsx = () => xlsxLoad ||= new Promise((ok, fail) => {
  const s = document.createElement("script"); s.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
  s.onload = ok; s.onerror = () => { xlsxLoad = null; s.remove(); fail(new Error("โหลดตัวอ่าน Excel ไม่สำเร็จ")); };
  document.head.append(s);
});
const filters = () => ({ p_from: S.from, p_to: S.to, p_terminal: S.terminal || null, p_client: S.client || null, p_type: S.type || null });

function logo(code) {
  const a = airlines[code] || {};
  const src = a.logo_url || `https://images.kiwi.com/airlines/64/${encodeURIComponent(code || "")}.png`;
  return `<span class="logo" style="--c:${esc(a.color || "#475569")}" title="${esc(code)} ${esc(a.name || "")}">${esc(code)}<img src="${esc(src)}" alt="" loading="lazy" onerror="this.remove()"></span>`;
}
const color = c => (airlines[c] && airlines[c].color) || "#475569";

// ---------------------------------------------------------------- เข้าสู่ระบบ
function authView(signup) {
  $("#app").innerHTML = `<div class="auth">
  <svg class="sky" viewBox="0 0 1000 600" preserveAspectRatio="none" aria-hidden="true"><path d="M-20 520 Q 400 60 1020 140"/><path d="M-20 580 Q 600 300 1020 420"/><circle r="6"/></svg>
  <form class="card"><h1>CUPPS Usage</h1><p>${signup ? "สมัครสมาชิก (รอแอดมินอนุมัติ)" : "เข้าสู่ระบบสมาชิก"}</p>
  ${signup ? '<div><label for="nm">ชื่อ-นามสกุล</label><input id="nm" required autocomplete="name"></div>' : ""}
  <div><label for="em">อีเมล</label><input id="em" type="email" required autocomplete="email"></div>
  <div><label for="pw">รหัสผ่าน (อย่างน้อย 8 ตัว)</label><input id="pw" type="password" required minlength="8" autocomplete="${signup ? "new-password" : "current-password"}"></div>
  <button class="btn primary">${signup ? "สมัครสมาชิก" : "เข้าสู่ระบบ"}</button>
  <button type="button" class="btn" id="sw">${signup ? "มีบัญชีแล้ว" : "สมัครสมาชิกใหม่"}</button></form></div>`;
  $("#sw").onclick = () => authView(!signup);
  $("form").onsubmit = async e => {
    e.preventDefault();
    const email = $("#em").value, password = $("#pw").value;
    const { data, error } = signup
      ? await db.auth.signUp({ email, password, options: { data: { full_name: $("#nm").value }, emailRedirectTo: location.href.split("#")[0] } })
      : await db.auth.signInWithPassword({ email, password });
    if (error) return toast(error.message, true);
    if (signup && !data.session) { toast("สมัครแล้ว กรุณายืนยันอีเมล แล้วเข้าสู่ระบบ"); return authView(false); }
    start();
  };
}
const logout = async () => { await db.auth.signOut(); me = null; authView(); };

// ---------------------------------------------------------------- โครงหน้า
const ICON = {
  timeline: '<path d="M3 4v16h18M7 8h7M10 12h8M8 16h5"/>',
  dashboard: '<path d="M4 13h6V4H4zM14 20h6v-9h-6zM4 20h6v-3H4zM14 7h6V4h-6z"/>',
  counters: '<path d="M3 6h10M3 12h16M8 18h13"/>',
  compare: '<path d="M5 20V10M12 20V4M19 20v-7"/>',
  import: '<path d="M12 16V4m0 0-4 4m4-4 4 4M4 20h16"/>',
  edit: '<path d="M4 20l4-1L19 8l-3-3L5 16z"/>',
  members: '<circle cx="12" cy="12" r="3"/><path d="M12 3v3M12 18v3M3 12h3M18 12h3M5.6 5.6l2.1 2.1M16.3 16.3l2.1 2.1M5.6 18.4l2.1-2.1M16.3 7.7l2.1-2.1"/>'
};
const PAGES = { dashboard: ["แดชบอร์ด", pageDashboard], counters: ["เคาน์เตอร์", pageCounters], timeline: ["ไทม์ไลน์", pageTimeline], compare: ["เปรียบเทียบ", pageCompare], import: ["นำเข้า/ส่งออก", pageImport, 1], edit: ["แก้ไขข้อมูล", pageEdit, 1], members: ["ตั้งค่า", pageMembers] };

function shell() {
  $("#app").innerHTML = `<div class="shell"><nav class="side" aria-label="เมนูหลัก"><div class="brand"><i></i>CUPPS Usage</div>
  ${Object.entries(PAGES).filter(([, p]) => !p[2] || me.role === "admin").map(([k, p]) => `<a href="#${k}" data-p="${k}"><svg viewBox="0 0 24 24" aria-hidden="true">${ICON[k]}</svg>${p[0]}</a>`).join("")}
  <div class="me"><span>${esc(me.full_name || me.email)} · ${me.role === "admin" ? "แอดมิน" : "สมาชิก"}<br></span><button class="btn" id="thm">โหมดมืด/สว่าง</button><button class="btn" id="out">ออกจากระบบ</button></div></nav><main id="main"></main></div>`;
  $("#out").onclick = logout;
  $("#thm").onclick = toggleTheme;
}
function toggleTheme() {
  const dark = (document.documentElement.dataset.theme || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light")) === "dark";
  document.documentElement.dataset.theme = dark ? "light" : "dark"; route();
}

async function route() {
  if (!me || me.role === "pending") return;
  let k = location.hash.slice(1); if (!PAGES[k] || (PAGES[k][2] && me.role !== "admin")) k = "dashboard";
  $$(".side a").forEach(a => { a.classList.toggle("on", a.dataset.p === k); a.toggleAttribute("aria-current", a.dataset.p === k); });
  charts.forEach(c => c.destroy()); charts = []; $("#tip").hidden = true;
  const main = $("#main"); seq++;
  main.innerHTML = '<div class="boot"><span class="spin"></span>กำลังโหลด…</div>';
  try { await PAGES[k][1](main, seq); } catch (e) { main.innerHTML = `<div class="card empty">โหลดไม่สำเร็จ: ${esc(e.message)}<br><button class="btn" onclick="route()">ลองใหม่</button></div>`; }
}

// ---------------------------------------------------------------- ตัวกรองช่วงเวลา (วัน / ช่วงวัน / เดือน / ปี)
function setMode(mode, ref = S.to && S.to < bounds.max ? S.to : bounds.max) {   // ไม่กระโดดไปวันที่ยังไม่มีข้อมูล
  S.mode = mode;
  if (mode === "day") S.from = S.to = ref;
  if (mode === "range") { S.to = ref; S.from = addDays(ref, -6); }
  if (mode === "month") { S.from = ref.slice(0, 7) + "-01"; S.to = iso(new Date(Date.UTC(+ref.slice(0, 4), +ref.slice(5, 7), 0))); }
  if (mode === "year") { S.from = ref.slice(0, 4) + "-01-01"; S.to = ref.slice(0, 4) + "-12-31"; }
  S.grain = mode === "day" ? "hour" : mode === "year" ? "month" : "day";
}
function filterBar(extra = "", terminalRequired = false) {
  const opt = (list, val, label) => list.map(v => `<option value="${esc(v)}"${v === val ? " selected" : ""}>${esc(label(v))}</option>`).join("");
  const years = [...new Set(bounds.months.map(m => m.slice(0, 4)))].sort();
  const date = (id, label, v, type = "date") => `<div><label for="${id}">${label}</label><input id="${id}" type="${type}" value="${v}"></div>`;
  return `<div class="bar"><div><label>ดูแบบ</label><div class="seg">${[["day", "วัน"], ["range", "ช่วงวัน"], ["month", "เดือน"], ["year", "ปี"]].map(([k, t]) => `<button data-mode="${k}" class="${S.mode === k ? "on" : ""}">${t}</button>`).join("")}</div></div>
  ${S.mode === "day" ? date("from", "วันที่", S.from) : S.mode === "range" ? date("from", "ตั้งแต่", S.from) + date("to", "ถึง", S.to) : S.mode === "month" ? date("month", "เดือน", S.from.slice(0, 7), "month") : `<div><label for="year">ปี</label><select id="year">${opt(years, S.from.slice(0, 4), v => v)}</select></div>`}
  <div><label for="terminal">ท่าอากาศยาน</label><select id="terminal">${terminalRequired ? "" : '<option value="">ทุกท่า</option>'}${opt(bounds.terminals, S.terminal, v => v + " " + (TN[v] || ""))}</select></div>${extra}</div>`;
}
const airlinesAt = t => [...((t && bounds.air?.[t]) || bounds.clients)].sort();
const airTypeFilters = () => `<div><label for="client">สายการบิน</label><select id="client"><option value="">ทุกสายการบิน</option>${airlinesAt(S.terminal).map(c => `<option value="${esc(c)}"${c === S.client ? " selected" : ""}>${esc(c)} ${esc(airlines[c]?.name || "")}</option>`).join("")}</select></div>
<div><label for="type">ประเภทเครื่อง</label><select id="type">${[["", "ทุกประเภท"], ["Check", "เช็คอิน"], ["Gate", "ประตู"]].map(([v, t]) => `<option value="${v}"${v === S.type ? " selected" : ""}>${t}</option>`).join("")}</select></div>`;
function bindBar(el) {
  $$("[data-mode]", el).forEach(b => b.onclick = () => { setMode(b.dataset.mode); route(); });
  $$(".bar input,.bar select", el).forEach(i => i.onchange = () => {
    if (!i.value && i.type) return;
    if (i.id === "month") setMode("month", i.value + "-01");
    else if (i.id === "year") setMode("year", i.value + "-01-01");
    else if (i.id === "from") { S.from = i.value; if (S.mode === "day" || S.to < S.from) S.to = S.from; }
    else if (i.id === "to") { S.to = i.value; if (S.from > S.to) S.from = S.to; }
    else S[i.id] = i.value;
    if (i.id === "terminal" && !airlinesAt(S.terminal).includes(S.client)) S.client = "";
    if (S.mode === "range") S.grain = days() > 62 ? "month" : days() === 1 ? "hour" : "day";
    route();
  });
}

function download(name, rows) {
  const t = "\ufeff" + rows.map(r => r.map(c => { let v = String(c ?? ""); if (/^[=+\-@]/.test(v)) v = "'" + v; return `"${v.replace(/"/g, '""')}"`; }).join(",")).join("\r\n");
  const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([t], { type: "text/csv" })); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
function chart(canvas, type, labels, datasets, opts = {}) {
  const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
  Chart.defaults.color = css("--sub"); Chart.defaults.borderColor = css("--line"); Chart.defaults.font.family = '"IBM Plex Sans Thai",sans-serif';
  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  charts.push(new Chart(canvas, { type, data: { labels, datasets }, options: { responsive: true, maintainAspectRatio: false, animation: still ? false : { duration: 800, easing: "easeOutQuart" }, interaction: { mode: "index", intersect: false }, plugins: { legend: { display: datasets.length > 1, position: "bottom" } }, scales: { x: { stacked: !!opts.stack, grid: { display: false } }, y: { stacked: !!opts.stack, beginAtZero: true } } } }));
}
function countUp(el) {
  const to = +el.dataset.v, asTime = el.dataset.t, show = v => el.textContent = asTime ? hm(v) : n0(v);
  if (matchMedia("(prefers-reduced-motion: reduce)").matches) return show(to);
  const t0 = performance.now();
  (function step(t) { const p = Math.min(1, (t - t0) / 700); show(to * (1 - (1 - p) ** 3)); if (p < 1) requestAnimationFrame(step); })(t0);
}

// กลุ่ม (ZONE / GATE) ของแต่ละเครื่อง
async function grouper() {
  const partners = Core.pairGates(await rpc("gate_pairs", { p_from: S.from, p_to: S.to }));
  return (station, terminal) => Core.groupOf(station, terminal, partners);
}
function groupStats(stations, group) {
  const g = {};
  for (const s of stations) {
    const key = s.terminal + "|" + group(s.station, s.terminal);
    const o = g[key] || (g[key] = { terminal: s.terminal, name: group(s.station, s.terminal), mins: 0, n: 0, tx: 0, st: [], clients: new Set() });
    o.mins += s.mins; o.n += s.n; o.tx += s.bp + s.gate; o.st.push(s.station); s.clients.forEach(c => o.clients.add(c));
  }
  return Object.values(g).sort((a, b) => a.terminal.localeCompare(b.terminal) || a.name.localeCompare(b.name, "th", { numeric: true }));
}
const zoneCards = list => list.length ? `<div class="zones">${list.map((z, i) => `<div class="zone reveal" style="--i:${Math.min(i, 12)}"><b>${esc(z.terminal)} · ${esc(z.name)}</b><strong>${hm(z.mins)}</strong> ชม.
<small>${z.st.length} เครื่อง · ${n0(z.n)} session · บัตร ${n0(z.tx)}</small><div class="logos">${[...z.clients].map(logo).join("")}</div></div>`).join("")}</div>` : '<p class="empty">ไม่มีข้อมูลในช่วงนี้</p>';

// ---------------------------------------------------------------- แดชบอร์ด
async function pageDashboard(el, id) {
  const [d, group] = await Promise.all([rpc("summary", { ...filters(), p_grain: S.grain }), grouper()]);
  if (id !== seq) return;
  const T = d.total;
  const delta = (k, o, label) => o[k] > 0 ? `<em><span class="${T[k] >= o[k] ? "up" : "dn"}">${T[k] >= o[k] ? "▲" : "▼"} ${Math.abs((T[k] / o[k] - 1) * 100).toFixed(1)}%</span> ${label}</em>` : "";
  const kpi = [["bp", "บัตรขึ้นเครื่อง (เช็คอิน)"], ["gate", "ผ่านประตู"], ["bag", "ป้ายกระเป๋า"], ["n", "จำนวน Session"], ["mins", "เวลาใช้งาน (ชม.:นาที)", 1], ["ocr", "OCR อ่านเอกสาร"]];
  const maxA = Math.max(1, ...d.airlines.map(a => a.mins));
  const used = d.stations.map(s => ({ ...s, tx: s.bp + s.gate + s.bag }));
  const idle = used.filter(s => !(s.tx + s.ocr + s.chars) && s.mins >= 600).sort((a, b) => b.mins - a.mins);
  const table = list => `<div class="tw"><table><thead><tr><th>เครื่อง</th><th>กลุ่ม</th><th class="r">ชม.</th><th class="r">ธุรกรรม</th></tr></thead><tbody>${list.map(s => `<tr><td>${esc(s.station)}</td><td>${esc(group(s.station, s.terminal))}</td><td class="r">${hm(s.mins)}</td><td class="r">${n0(s.tx)}</td></tr>`).join("") || '<tr><td colspan="4" class="empty">ไม่มี</td></tr>'}</tbody></table></div>`;
  const top = d.airlines[0], tt = d.terminals[0], tx = T.bp + T.gate;
  const insight = !T.n ? "ไม่มีข้อมูลในช่วงที่เลือก" : [
    tt && tx ? `ท่า ${tt.k} ${TN[tt.k] || ""} มีธุรกรรมสูงสุด ${Math.round((tt.bp + tt.gate) / tx * 100)}%` : "",
    top ? `อันดับ 1 คือ ${airlines[top.k]?.name || top.k}` : "", idle.length ? `มี ${idle.length} เครื่องเปิดค้างเกิน 10 ชม. โดยไม่มีการใช้งาน` : ""].filter(Boolean).join(" · ");

  el.innerHTML = `<div class="head"><div><h1>แดชบอร์ด</h1><small>${S.from}${S.to !== S.from ? " ถึง " + S.to : ""}</small></div><div><button class="btn" id="csv">ส่งออก CSV</button> <button class="btn" onclick="print()">พิมพ์ / PDF</button></div></div>
  ${filterBar(airTypeFilters())}
  <div class="kpis">${kpi.map(([k, t, time], i) => `<div class="kpi reveal" style="--i:${i}"><small>${t}</small><b data-v="${T[k]}"${time ? ' data-t="1"' : ""}></b>${delta(k, d.prev, "ช่วงก่อน")}${delta(k, d.yoy, "ปีก่อน")}</div>`).join("")}</div>
  <p class="card reveal" style="--i:6">${esc(insight)}</p>
  <div class="grid">
   <section class="card full"><header><h2>แนวโน้ม</h2><div class="seg">${[["hour", "ชั่วโมง"], ["day", "วัน"], ["month", "เดือน"], ["year", "ปี"]].map(([k, t]) => `<button data-g="${k}" class="${S.grain === k ? "on" : ""}">${t}</button>`).join("")}</div></header><div class="chart"><canvas id="c1" aria-label="กราฟแนวโน้ม" role="img"></canvas></div></section>
   <section class="card full"><header><h2>สรุปตาม ZONE / GATE</h2><span>KBV แยกโซน · UBP ตามผังเกต · ท่าอื่นจับคู่อัตโนมัติ</span></header>${zoneCards(groupStats(d.stations, group))}</section>
   <section class="card"><header><h2>สายการบิน</h2><span>เวลาใช้งาน · ธุรกรรม</span></header>${d.airlines.slice(0, 12).map(a => `<div class="rank">${logo(a.k)}<span>${esc(airlines[a.k]?.name || a.k)}</span><div class="track"><i style="width:${a.mins / maxA * 100}%"></i></div><span>${hm(a.mins)} · ${n0(a.bp + a.gate)}</span></div>`).join("")}</section>
   <section class="card"><header><h2>ท่าอากาศยาน</h2></header><div class="chart"><canvas id="c2" aria-label="กราฟตามท่าอากาศยาน" role="img"></canvas></div></section>
   <section class="card full"><header><h2>ช่วงเวลาที่เริ่มใช้งาน</h2><span>จำนวน Session ตามชั่วโมง</span></header><div class="chart"><canvas id="c3" aria-label="กราฟรายชั่วโมง" role="img"></canvas></div></section>
   <section class="card"><header><h2>10 เครื่องที่ใช้งานมากที่สุด</h2></header>${table([...used].sort((a, b) => b.tx - a.tx).slice(0, 10))}</section>
   <section class="card"><header><h2>เชื่อมต่อแต่ไม่มีการใช้งาน</h2><span>10 ชม. ขึ้นไป</span></header>${table(idle.slice(0, 10))}</section>
  </div>`;
  bindBar(el); $$("[data-v]", el).forEach(countUp);
  $$("[data-g]", el).forEach(b => b.onclick = () => { S.grain = b.dataset.g; route(); });
  $("#csv").onclick = () => download(`summary_${S.from}_${S.to}.csv`, [["ช่วง", "Session", "นาที", "Boarding pass", "Gate", "Bag tag"], ...d.series.map(s => [s.k, s.n, s.mins, s.bp, s.gate, s.bag])]);
  const ds = (label, data, c, extra) => ({ label, data, backgroundColor: c, borderColor: c, borderRadius: 4, ...extra });
  chart($("#c1"), "bar", d.series.map(s => s.k), [ds("เช็คอิน", d.series.map(s => s.bp), "#1d5fe0"), ds("ผ่านประตู", d.series.map(s => s.gate), "#8a95a8"), ds("ป้ายกระเป๋า", d.series.map(s => s.bag), "#d92d3a", { type: "line", tension: .3 })]);
  chart($("#c2"), "bar", d.terminals.map(t => t.k), [ds("เช็คอิน", d.terminals.map(t => t.bp), "#1d5fe0"), ds("ผ่านประตู", d.terminals.map(t => t.gate), "#8a95a8")], { stack: true });
  const h = [...Array(24).keys()], at = (x, k) => d.hours.find(r => r.h === x)?.[k] || 0;
  chart($("#c3"), "bar", h.map(x => String(x).padStart(2, "0") + ":00"), [ds("เครื่องเช็คอิน", h.map(x => at(x, "ci")), "#1d5fe0"), ds("เครื่องประตู", h.map(x => at(x, "gt")), "#38a3f5")]);
}

// ---------------------------------------------------------------- เคาน์เตอร์: ช่วงเวลาการใช้งาน
async function pageCounters(el, id) {
  if (!S.terminal) S.terminal = bounds.terminals.includes("KBV") ? "KBV" : bounds.terminals[0];
  const gantt = days() <= 7;
  const [d, group, rows] = await Promise.all([
    rpc("summary", { p_from: S.from, p_to: S.to, p_terminal: S.terminal, p_grain: "day" }), grouper(),
    gantt ? rpc("timeline", { p_from: S.from, p_to: S.to, p_terminal: S.terminal }) : []]);
  if (id !== seq) return;
  const t0 = Date.parse(S.from + "T00:00:00Z"), span = days() * 864e5;
  const ms = s => Date.parse(s.replace(" ", "T").slice(0, 19) + "Z"), pct = t => Math.max(0, Math.min(100, (t - t0) / span * 100));
  const byStation = {}; rows.forEach(r => (byStation[r.station] ||= []).push(r));
  const clock = s => s.replace("T", " ").slice(5, 16);
  const ticks = days() === 1 ? [...Array(13).keys()].map(i => [i / 12 * 100, String(i * 2).padStart(2, "0")]) : [...Array(days()).keys()].map(i => [(i + .5) / days() * 100, addDays(S.from, i).slice(5)]);
  const lines = days() === 1 ? ticks.map(t => t[0]) : [...Array(days()).keys()].map(i => i / days() * 100);
  // ตัดเวลาให้อยู่ในช่วงที่เลือก สำหรับผลรวมข้างแถว
  const inRange = list => list.reduce((s, r) => s + Math.max(0, Math.min(ms(r.end_at), t0 + span) - Math.max(ms(r.start_at), t0)), 0) / 6e4;
  const groups = groupStats(d.stations, group);
  const stations = [...new Set([...d.stations.map(s => s.station), ...Object.keys(byStation)])];
  const names = [...new Set(stations.map(s => group(s, S.terminal)))].sort((a, b) => a.localeCompare(b, "th", { numeric: true }));
  let i = 0;
  const bar = r => {
    const left = pct(ms(r.start_at)), w = pct(ms(r.end_at)) - left;
    const tip = `${r.client} ${airlines[r.client]?.name || ""}\n${clock(r.start_at)} → ${clock(r.end_at)} (${hm(r.dur_min)} ชม.)\nบัตร ${r.bp + r.gate} · กระเป๋า ${r.bag}`;
    return `<button class="tl-bar" style="left:${left}%;width:${w}%;--c:${esc(color(r.client))}" data-tip="${esc(tip)}" aria-label="${esc(tip)}">${logo(r.client)}</button>`;
  };
  el.innerHTML = `<div class="head"><div><h1>เวลาใช้งานเคาน์เตอร์</h1><small>${esc(S.terminal)} ${TN[S.terminal] || ""} · ${S.from}${S.to !== S.from ? " ถึง " + S.to : ""}</small></div><button class="btn" id="csv">ส่งออก CSV</button></div>
  ${filterBar("", true)}
  <section class="card"><header><h2>สรุปตาม ZONE / GATE</h2></header>${zoneCards(groups)}</section>
  <section class="card" style="margin-top:14px"><header><h2>ช่วงเวลาการใช้งาน</h2><span>${gantt ? "ชี้หรือแตะแท่งเพื่อดูเวลา" : "ไทม์ไลน์แสดงเมื่อเลือกไม่เกิน 7 วัน"}</span></header>
  ${gantt && stations.length ? `<div class="tl"><div class="tl-in"><div class="tl-row"><span></span><div class="axis">${ticks.map(([x, t]) => `<span style="left:${x}%">${t}</span>`).join("")}</div><span>ชม.</span></div>
  ${names.map(g => `<h3>${esc(g)}</h3>${stations.filter(s => group(s, S.terminal) === g).sort().map(s => `<div class="tl-row reveal" style="--i:${Math.min(i++, 14)}"><button data-st="${esc(s)}">${esc(s.replace(S.terminal + "R1", ""))}</button><div class="tl-track">${lines.map(x => `<u style="left:${x}%"></u>`).join("")}${(byStation[s] || []).map(bar).join("")}</div><span>${hm(inRange(byStation[s] || []))}</span></div>`).join("")}`).join("")}</div></div>` : gantt ? '<p class="empty">ไม่มีการใช้งานในช่วงนี้</p>' : ""}
  </section>
  <section class="card" style="margin-top:14px"><header><h2>รายเครื่อง</h2><span>เลือกชื่อเครื่องเพื่อดูรายการ (ชม. นับตาม Session ที่เริ่มในช่วง)</span></header><div class="tw"><table><thead><tr><th>เครื่อง</th><th>กลุ่ม</th><th>สายการบิน</th><th class="r">ชม.</th><th class="r">Session</th><th class="r">บัตร</th><th class="r">กระเป๋า</th></tr></thead>
  <tbody>${d.stations.map(s => `<tr><td><button class="btn" data-st="${esc(s.station)}">${esc(s.station)}</button></td><td>${esc(group(s.station, S.terminal))}</td><td><div class="logos">${s.clients.map(logo).join("")}</div></td><td class="r">${hm(s.mins)}</td><td class="r">${n0(s.n)}</td><td class="r">${n0(s.bp + s.gate)}</td><td class="r">${n0(s.bag)}</td></tr>`).join("") || '<tr><td colspan="7" class="empty">ไม่มีข้อมูล</td></tr>'}</tbody></table></div></section>
  <dialog id="dlg"></dialog>`;
  bindBar(el);
  $$("[data-st]", el).forEach(b => b.onclick = async () => {
    try {
      const list = await q(db.from("sessions").select("*").eq("station", b.dataset.st).eq("is_dup", false).gte("start_at", S.from).lt("start_at", addDays(S.to, 1)).order("start_at").limit(500));
      const dlg = $("#dlg");
      dlg.innerHTML = `<h2>${esc(b.dataset.st)}</h2><small>${list.length === 500 ? "แสดง 500 รายการแรก" : list.length + " รายการ"}</small><div class="tw"><table><thead><tr><th>สายการบิน</th><th>เริ่ม</th><th>สิ้นสุด</th><th class="r">ชม.</th><th class="r">บัตร</th></tr></thead><tbody>${list.map(r => `<tr><td>${logo(r.client)} ${esc(r.client)}</td><td>${clock(r.start_at)}</td><td>${r.end_at ? clock(r.end_at) : "-"}</td><td class="r">${hm(r.dur_min)}</td><td class="r">${r.bp + r.gate}</td></tr>`).join("")}</tbody></table></div><form method="dialog"><button class="btn">ปิด</button></form>`;
      dlg.showModal();
    } catch (e) { toast(e.message, true); }
  });
  $("#csv").onclick = () => download(`counters_${S.terminal}_${S.from}_${S.to}.csv`, [["Station", "Group", "Airlines", "Minutes", "Sessions", "Boarding", "Bags"], ...d.stations.map(s => [s.station, group(s.station, S.terminal), s.clients.join(" "), s.mins, s.n, s.bp + s.gate, s.bag])]);
}

// ---------------------------------------------------------------- ไทม์ไลน์รายวัน (ZONE / GATE, กดโลโก้เพื่อกรอง, ส่งออก PDF)
const TL = { date: "", kind: "", zone: "", air: new Set(), zoom: 1, key: "" };
async function pageTimeline(el, id) {
  if (!S.terminal) S.terminal = bounds.terminals.includes("KBV") ? "KBV" : bounds.terminals[0];
  TL.date ||= bounds.max;
  const date = TL.date, term = S.terminal;
  if (TL.key !== term) { TL.zone = ""; TL.air.clear(); TL.key = term; }
  const [rows, pairs] = await Promise.all([
    rpc("timeline", { p_from: date, p_to: date, p_terminal: term }), rpc("gate_pairs", { p_from: date, p_to: date })]);
  if (id !== seq) return;
  const partners = Core.pairGates(pairs), t0 = Date.parse(date + "T00:00:00Z");
  const ms = s => Date.parse(s.replace(" ", "T").slice(0, 19) + "Z");
  const list = rows.map(r => ({ ...r, a: Math.max(0, (ms(r.start_at) - t0) / 36e5), b: Math.min(24, (ms(r.end_at) - t0) / 36e5),
    zone: Core.groupOf(r.station, term, partners), kind: /R\dGT/.test(r.station) ? "gate" : /R\dCK/.test(r.station) ? "checkin" : "other" }))
    .filter(r => r.b > 0 && r.a < 24);
  const present = [...new Set(list.map(r => r.client))].sort();
  TL.air.forEach(c => present.includes(c) || TL.air.delete(c));
  const h0 = list.length ? Math.floor(Math.min(...list.map(r => r.a))) : 0, h1 = list.length ? Math.ceil(Math.max(...list.map(r => r.b))) : 24;
  const span = Math.max(1, h1 - h0), pct = h => (h - h0) / span * 100;
  const clock = s => s.replace("T", " ").slice(11, 16), dmy = date.split("-").reverse().join("/");
  const ticks = Array.from({ length: span + 1 }, (_, i) => h0 + i);
  const rank = z => ["ZONE A", "ZONE B", "GATE INTER", "GATE DOM", "GATE"].indexOf(z) + 1 || 9;
  const zones = [...new Set(list.map(r => r.zone))].sort((a, b) => (term === "KBV" && rank(a) - rank(b)) || a.localeCompare(b, "th", { numeric: true }));
  const chip = (attr, v, label) => `<button class="tl-chip" data-${attr}="${esc(v)}">${label}</button>`;

  const bar = r => {
    const tip = `${r.client} ${airlines[r.client]?.name || ""}\n${r.station}\n${clock(r.start_at)} → ${clock(r.end_at)} (${hm(r.dur_min)} ชม.)\nบัตร ${r.bp + r.gate} · กระเป๋า ${r.bag}`;
    return `<button class="tl2-bar" data-c="${esc(r.client)}" style="left:${pct(r.a)}%;width:${pct(r.b) - pct(r.a)}%;top:${r.lane * 30 + 3}px;--c:${esc(color(r.client))}" data-tip="${esc(tip)}" aria-label="${esc(tip)}">${logo(r.client)}<span>${clock(r.start_at)}–${clock(r.end_at)}</span></button>`;
  };
  const label = s => {
    const g = term === "KBV" && /R1GT([A-Z])(\d+)$/.exec(s);
    return g ? `Gate ${+g[2]} · GT${g[1]}` : s.replace(term === "KBV" ? "KBVR1CK" : term + "R1", "");
  };
  // ชนกัน = เครื่องเดียวกันเวลาซ้อน หรือคนละสายการบินใช้เกตเดียวกันพร้อมกัน (สายเดียวกันใช้ GTA+GTP พร้อมกัน = ปกติ)
  const hits = {};
  if (term === "KBV") {
    const gateOf = r => r.kind === "gate" ? (/GT[A-Z](\d+)$/.exec(r.station) || [])[1] : null, min = h => Math.floor(h * 60 + 0.001);
    list.forEach((x, i) => list.slice(i + 1).forEach(y => {
      if (x.station !== y.station && !(gateOf(x) && +gateOf(x) === +gateOf(y) && x.client !== y.client)) return;
      const s = Math.max(min(x.a), min(y.a)), e = Math.min(min(x.b), min(y.b));
      if (e > s) new Set([x.station, y.station]).forEach(k => (hits[k] ||= []).push([s / 60, e / 60]));
    }));
  }
  const clash = s => (hits[s] || []).map(([a, b]) => `<i class="tl2-hit" style="left:${pct(a)}%;width:${pct(b) - pct(a)}%"></i>`).join("");
  const row = s => {
    const mine = list.filter(r => r.station === s).sort((x, y) => x.a - y.a), ends = [];
    mine.forEach(r => { let n = ends.findIndex(e => e <= r.a + 1 / 60); if (n < 0) n = ends.length; ends[n] = r.b; r.lane = n; });   // เวลาซ้อนกันขึ้นแถวใหม่
    return `<div class="tl2-row${hits[s] ? " bad" : ""}" data-s="${esc(s)}"><b>${esc(label(s))}</b><div class="tl2-track" style="height:${ends.length * 30 + 4}px;--step:${100 / span}%">${mine.map(bar).join("")}${clash(s)}</div></div>`;
  };
  el.innerHTML = `<div class="head"><div><h1>ไทม์ไลน์การใช้งาน</h1><small>${esc(term)} ${TN[term] || ""} · วันที่ ${dmy}<span id="tl-what"></span></small></div><button class="btn" id="pdf">ส่งออก PDF</button></div>
  <div class="bar">
    <div><label for="tl-date">วันที่</label><div class="seg"><button data-day="-1" aria-label="วันก่อนหน้า">‹</button><input id="tl-date" type="date" value="${date}" min="${bounds.min}" max="${bounds.max}"><button data-day="1" aria-label="วันถัดไป">›</button></div></div>
    <div><label for="tl-term">ท่าอากาศยาน</label><select id="tl-term">${bounds.terminals.map(t => `<option value="${esc(t)}"${t === term ? " selected" : ""}>${esc(t)} ${esc(TN[t] || "")}</option>`).join("")}</select></div>
    <div><label>ประเภท</label><div class="seg">${[["", "ทั้งหมด"], ["checkin", "เช็คอิน"], ["gate", "เกต"]].map(([v, t]) => `<button data-kind="${v}">${t}</button>`).join("")}</div></div>
    <div><label for="tl-zoom">ซูม</label><input id="tl-zoom" type="range" min="1" max="4" step="0.25" value="${TL.zoom}"></div>
  </div>
  <div class="tl-chips" id="tl-zones"></div>
  <div class="tl-chips">${present.map(c => chip("air", c, `${logo(c)}<span>${esc(airlines[c]?.name || c)}</span><small></small>`)).join("")}</div>
  <p class="tl-sum" id="tl-sum"></p>${Object.keys(hits).length ? `<p class="tl-sum"><i class="tl2-key"></i> ชนกัน: เครื่องเดียวกันเวลาซ้อน หรือคนละสายการบินใช้เกตเดียวกันพร้อมกัน</p>` : ""}
  <section class="card tl2"><div class="tl2-in" style="--zoom:${TL.zoom}">
    <div class="tl2-row tl2-axis"><b>เครื่อง</b><div>${ticks.map(h => `<span style="left:${pct(h)}%">${String(h % 24).padStart(2, "0")}:00</span>`).join("")}</div></div>
    ${zones.map(z => `<div class="tl2-zone" data-z="${esc(z)}"><h3>${esc(z)}</h3>${[...new Set(list.filter(r => r.zone === z).map(r => r.station))].sort((a, b) => label(a).localeCompare(label(b), "th", { numeric: true })).map(row).join("")}</div>`).join("")}
    <p class="empty" id="tl-empty" hidden>ไม่มีการใช้งานตามที่เลือก ลองเปลี่ยนวันที่หรือตัวกรอง</p>
  </div></section>`;

  // กรองในหน้า ไม่โหลดข้อมูลใหม่
  const draw = () => {
    const inKind = list.filter(r => !TL.kind || r.kind === TL.kind);
    const zs = zones.filter(z => inKind.some(r => r.zone === z));
    // "GATE รวม" = ทุกเกตพร้อมกัน วางก่อนปุ่มเกตแรก (ต่อจากเช็คอิน)
    const gz = zs.filter(z => inKind.some(r => r.zone === z && r.kind === "gate")), menu = ["", ...zs];
    if (gz.length > 1) menu.splice(menu.indexOf(gz[0]), 0, "*gate");
    if (TL.zone && !menu.includes(TL.zone)) TL.zone = "";
    const inPick = r => !TL.zone || (TL.zone === "*gate" ? r.kind === "gate" : r.zone === TL.zone);
    $("#tl-zones").innerHTML = menu.map(z => chip("zone", z, esc(z === "*gate" ? "GATE รวม" : z || "ทุกโซน / เกต"))).join("");
    $$("[data-zone]", el).forEach(b => { b.classList.toggle("on", b.dataset.zone === TL.zone); b.onclick = () => { TL.zone = b.dataset.zone; draw(); }; });
    const inZone = inKind.filter(inPick), shown = inZone.filter(r => !TL.air.size || TL.air.has(r.client));
    $$("[data-kind]", el).forEach(b => b.classList.toggle("on", b.dataset.kind === TL.kind));
    $$("[data-air]", el).forEach(b => { const n = inZone.filter(r => r.client === b.dataset.air).length; b.hidden = !n; $("small", b).textContent = n; b.classList.toggle("on", TL.air.has(b.dataset.air)); b.setAttribute("aria-pressed", TL.air.has(b.dataset.air)); });
    const keys = new Set(shown.map(r => r.station));   // แถวที่ต้องแสดง
    $$(".tl2-zone", el).forEach(z => {
      let any = false;
      $$("[data-s]", z).forEach(line => {
        const bars = $$(".tl2-bar", line);
        bars.forEach(x => x.hidden = TL.air.size > 0 && !TL.air.has(x.dataset.c));
        const on = keys.has(line.dataset.s);
        line.hidden = !on; any ||= on;
      });
      z.hidden = !any || !shown.some(r => r.zone === z.dataset.z);
    });
    $("#tl-empty").hidden = shown.length > 0;
    $("#tl-sum").textContent = `${keys.size} เครื่อง · ${n0(shown.length)} รอบใช้งาน · ${new Set(shown.map(r => r.client)).size} สายการบิน`;
    $("#tl-what").textContent = [TL.kind && (TL.kind === "gate" ? "เกต" : "เช็คอิน"), TL.zone === "*gate" ? "GATE รวม" : TL.zone, [...TL.air].join(" ")].filter(Boolean).map(x => " · " + x).join("");
  };
  draw();
  $$("[data-kind]", el).forEach(b => b.onclick = () => { TL.kind = b.dataset.kind; draw(); });
  $$("[data-air]", el).forEach(b => b.onclick = () => { TL.air.has(b.dataset.air) ? TL.air.delete(b.dataset.air) : TL.air.add(b.dataset.air); draw(); });
  $$("[data-day]", el).forEach(b => b.onclick = () => { const d = addDays(TL.date, +b.dataset.day); if (d >= bounds.min && d <= bounds.max) { TL.date = d; route(); } });
  $("#tl-date").onchange = e => { if (e.target.value) { TL.date = e.target.value; route(); } };
  $("#tl-term").onchange = e => { S.terminal = e.target.value; S.client = ""; route(); };
  $("#tl-zoom").oninput = e => { TL.zoom = +e.target.value; $(".tl2-in").style.setProperty("--zoom", TL.zoom); };
  $("#pdf").onclick = async () => {
    if (term === "KBV") return printKbv(list.filter(r => r.start_at.startsWith(date) && (!TL.air.size || TL.air.has(r.client))), date);
    const imgs = $$("img", el); imgs.forEach(i => i.loading = "eager");
    await Promise.race([Promise.all(imgs.map(i => i.decode().catch(() => {}))), new Promise(r => setTimeout(r, 3000))]);
    const title = document.title; document.title = `Timeline_${term}_${date}`;
    addEventListener("afterprint", () => document.title = title, { once: true });
    print();
  };
}

// ---------------------------------------------------------------- PDF กระบี่: ZONE A, ZONE B, Gate (หน้าละแผ่น A4 แนวนอน)
const KBV_CSS = `:host{display:block;font-family:"Sarabun","Noto Sans Thai",system-ui,sans-serif;color:#1f2937;background:#fff;text-align:left;line-height:normal}
*{box-sizing:border-box}
.chip{display:inline-flex;align-items:center;justify-content:center;height:22px;width:54px;background:#fff;border-radius:5px;overflow:hidden;flex:none}
.chip img{max-width:48px;max-height:18px}
.chip.txt{color:#fff;font-weight:700;font-size:12px}
.pg{color:#1f2937;font-size:12px}
.title{text-align:center;padding:4px 0 8px;border-bottom:2px solid #475569;margin-bottom:4px}.title h2{margin:0;font-size:24px}.title div{color:#475569;font-size:15px}
.r{display:flex;border-bottom:1px solid #d1d5db;break-inside:avoid}.r .n{width:76px;flex:none;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:15px;border-right:1px solid #9ca3af}
.axis .n{font-size:11px;color:#475569}.t{position:relative;flex:none}.t i{position:absolute;top:0;bottom:0;border-left:1px solid #eceef1}.t i.p{border-left:1px dashed #9ca3af}
.per,.hr{position:absolute;top:2px;font-weight:700;color:#475569;text-align:center}.per{border-left:1px dashed #9ca3af}.hr{transform:translateX(-50%)}
.zone{background:#f1f5f9;font-weight:700;font-size:13px;padding:4px 10px;border-bottom:1px solid #d1d5db}
.c{position:absolute;height:38px;border:1px solid;border-radius:3px;overflow:hidden;text-align:center;line-height:1.15;padding-top:5px;white-space:nowrap}
.c em{display:block;margin-top:-3px;font-style:normal;font-weight:700;font-size:9.5px;line-height:10.5px;letter-spacing:-.02em;color:#111}
.hit{position:absolute;top:0;background:repeating-linear-gradient(45deg,rgba(220,38,38,.28) 0 3px,rgba(220,38,38,.08) 3px 7px);border:solid #dc2626;border-width:0 2px;z-index:2}
.near{position:absolute;top:0;background:#f59e0b55;border-left:2px dashed #b45309;z-index:2}
.r .n.bad{background:#fee2e2;color:#991b1b}.lg{display:inline-block;position:static;width:22px;height:11px;vertical-align:middle}
.c u{position:absolute;top:0;height:4px}.c b{display:block;font-size:12px;color:#111}.c span{display:flex;gap:4px;justify-content:center;align-items:center;font-size:10px;color:#374151}.c .chip{height:13px;width:36px}.c .chip img{max-height:11px;max-width:32px}.c .chip.txt{display:none}
.keys{display:flex;flex-wrap:wrap;gap:6px 18px;align-items:center;padding:8px 6px 0;max-width:1480px}.k{display:inline-flex;align-items:center;gap:5px}.k .chip{border:1px solid #cbd5e1}.k i{width:26px;height:14px;border:1px solid #94a3b8;border-radius:3px}.k small,.note{color:#5b6b8c}
.c .chip{height:15px;width:52px;background:transparent}.c .chip img{max-height:15px;max-width:50px}.c span{margin-top:1px}
.r:not(.axis):nth-child(even){background:#f7f9fc}.t i{border-color:#f0f2f5}.t i.p{border-color:#cbd5e1}
.c em+span .chip{width:24px;height:12px}.c em+span .chip img{max-width:23px;max-height:12px}.c em+span{margin-top:0;gap:2px;line-height:11px}
.c.s2 .chip{width:17px!important;height:10px}.c.s2 .chip img{max-width:17px!important;max-height:10px}.c.s2 em+span{gap:0;font-size:8px}.c.s2>.chip{width:100%!important}.note .chip{width:36px;height:13px;vertical-align:middle}.note .chip img{max-width:34px;max-height:12px}
.r .n>span{flex:1;text-align:center;font-size:14px}.r .n:has(.gts){width:104px}.gts{position:relative;width:36px;flex:none;border-left:1px solid #d1d5db;align-self:flex-start}.gts i{position:absolute;left:0;right:0;text-align:center;font-style:normal;font-size:11px;color:#475569}.split{position:absolute;left:0;right:0;border-top:1px dashed #cbd5e1}
.r.axis .n{width:76px}
.title h2,.title div{color:#111827}
.pg{width:max-content;margin:0 auto;background:#fff;break-after:page}.pg:last-child{break-after:auto}`;
const KBV_PERIODS = [[0, 5, "กลางคืน"], [5, 11, "เช้า"], [11, 13, "กลางวัน"], [13, 17, "บ่าย"], [17, 21, "เย็น"], [21, 29, "กลางคืน"]];
const KBV_NOEQ = new Set([2, 5, 9, 13]);   // เกตที่ไม่ได้ติดตั้งอุปกรณ์ (แก้เลขตรงนี้ได้)

function kbvSheet(type, title, unit, date, l, gates) {
  if (!l.length) return "";
  const pad = n => String(n).padStart(2, "0"), clock = m => pad(Math.floor(m / 60) % 24) + ":" + pad(m % 60);
  const sub = x => (/GT([A-Z])\d+$/.exec(x.station) || [])[1] || "";
  const from = Math.min(300, ...l.map(x => Math.floor(x.m0 / 60) * 60)), to = Math.max(1380, ...l.map(x => Math.ceil(x.m1 / 60) * 60));
  const NAME = type === 2 ? 104 : 76, W = type === 2 ? 1850 : 1324, px = W / (to - from), X = m => (m - from) * px;
  const chip = c => `<span class="chip" title="${esc(airlines[c]?.name || c)}" data-c="${esc(c)}" style="--c:${esc(color(c))}"><img src="${esc(airlines[c]?.logo_url || `https://images.kiwi.com/airlines/64/${encodeURIComponent(c)}.png`)}" alt="${esc(c)}"></span>`;
  const rows = new Map();
  if (type === 2) gates.forEach(n => rows.set(n, []));
  l.forEach(x => { const k = type === 2 ? +(/GT[A-Z](\d+)$/.exec(x.station) || [])[1] : x.station.replace("KBVR1CK", ""); if (!rows.has(k)) rows.set(k, []); rows.get(k).push(x); });
  const hasA = new Set(l.filter(x => sub(x) === "A").map(x => +x.station.replace(/.*GTA/, "")));
  const hours = []; for (let h = from / 60; h <= to / 60; h++) hours.push(h);
  const grid = hours.map(h => `<i class="${KBV_PERIODS.some(p => p[0] === h % 24) ? "p" : ""}" style="left:${X(h * 60)}px"></i>`).join("");
  const head = `<div class="r axis"><div class="n" style="width:${NAME}px">ช่วงเวลา</div><div class="t" style="width:${W}px;height:22px">${KBV_PERIODS.map(p => { const a = Math.max(from, p[0] * 60), b = Math.min(to, p[1] * 60); return b - a >= 60 ? `<span class="per" style="left:${X(a)}px;width:${(b - a) * px}px">${p[2]}</span>` : ""; }).join("")}</div></div><div class="r axis"><div class="n" style="width:${NAME}px">${unit}</div><div class="t" style="width:${W}px;height:20px">${hours.map((h, i) => `<span class="hr" style="left:${X(h * 60) + (i ? 0 : 18) - (h * 60 === to ? 18 : 0)}px">${clock(h * 60)}</span>`).join("")}</div></div>`;
  let body = "", last = ""; const notes = [];
  [...rows].sort((a, b) => String(a[0]).localeCompare(String(b[0]), "th", { numeric: true })).forEach(([k, v]) => {
    const zone = type === 2 ? (k < 8 ? "Gate Inter (เกต 1–7)" : "Gate Dom (เกต 8–14)") : "Zone " + String(k)[0];
    if (zone !== last) { last = zone; body += `<div class="zone">${zone}</div>`; }
    const items = v.map(x => ({ ...x })).sort((a, b) => a.m0 - b.m0), name = type === 2 ? "Gate " + k : k;
    // เกตแยกแถว GTA / GTP
    const subs = type !== 2 ? [""] : KBV_NOEQ.has(k) ? (v.length ? [...new Set(v.map(sub))].sort() : [""]) : [...new Set([...(hasA.has(k) ? ["A"] : []), "P", ...v.map(sub)])];
    const hit = [], near = [], tags = []; let base = 0;
    subs.forEach(u => {
      const ends = []; let prev = null; tags.push([u, base]);
      items.filter(x => !u || sub(x) === u).forEach(x => {
        let i = ends.findIndex(e => e <= x.m0); if (i < 0) i = ends.length;
        if (prev !== null && x.m0 >= prev && x.m0 - prev <= 5) near.push([prev, x.m0, base + i]);
        prev = Math.max(prev || 0, x.m1); ends[i] = Math.max(x.m1, x.m0 + 1); x.ln = base + i;
      });
      base += Math.max(1, ends.length);
    });
    // ชนกัน = เครื่องเดียวกันเวลาซ้อน หรือคนละสายการบินใช้เกตเดียวกันพร้อมกัน
    items.forEach((x, j) => items.slice(j + 1).forEach(y => { const s = Math.max(x.m0, y.m0), e = Math.min(x.m1, y.m1); if (e > s && (type !== 2 || sub(x) === sub(y) || x.client !== y.client)) hit.push([s, e]); }));
    const clash = []; hit.sort((a, b) => a[0] - b[0]).forEach(([s, e]) => { const p = clash[clash.length - 1]; if (p && s <= p[1]) p[1] = Math.max(p[1], e); else clash.push([s, e]); });
    let cards = "";
    items.forEach((x, idx) => {
      const bx = X(x.m0), bw = Math.max(3, (x.m1 - x.m0) * px), nx = items.find((y, j) => j > idx && y.ln === x.ln);
      const cw = Math.max(bw, Math.min(80, (nx ? X(nx.m0) : W) - bx)) - 1, c = esc(color(x.client)), code = esc(x.client), t0 = clock(x.m0), t1 = clock(x.m1);
      let txt;
      if (cw >= 72) txt = `<b>${t0}–${t1}</b><span>${chip(x.client)}${code}</span>`;
      else if (cw >= 29) txt = `<em>${t0}<br>${t1}</em><span>${chip(x.client)}${code}</span>`;
      else { notes.push(`${esc(name)} ${t0}–${t1} ${chip(x.client)} ${code}`); txt = `<em>${notes.length}</em>${chip(x.client)}`; }
      cards += `<div class="c${cw < 44 ? " s2" : cw < 72 ? " s1" : ""}" style="left:${bx}px;top:${3 + x.ln * 41}px;width:${cw}px;background:linear-gradient(90deg,${c}24 ${bw}px,#fff ${bw}px);border-color:${c}88;border-left:3px solid ${c}"><u style="left:0;width:${bw}px;background:${c}"></u>${txt}</div>`;
    });
    const off = type === 2 && KBV_NOEQ.has(k), idle = off && !v.length, h = idle ? 20 : base * 41 + 1;
    let marks = idle ? `<span class="offtxt">ไม่ได้ติดตั้งอุปกรณ์</span>` : "";
    clash.forEach(([s, e]) => marks += `<div class="hit" style="left:${X(s)}px;width:${Math.max(3, X(e) - X(s))}px;height:${h}px"></div>`);
    near.forEach(([s, e, ln]) => marks += `<div class="near" style="left:${X(s)}px;width:${Math.max(3, X(e) - X(s))}px;top:${ln * 41 + 2}px;height:40px"></div>`);
    if (type === 2) tags.forEach(([, at]) => { if (at) marks += `<div class="split" style="top:${at * 41 + 1}px"></div>`; });
    body += `<div class="r${off ? " off" : ""}"><div class="n${clash.length ? " bad" : ""}">${type === 2 ? `<span>${name}</span><div class="gts" style="height:${h}px">${tags.map(([u, at]) => u ? `<i style="top:${at * 41 + 12}px">GT${u}</i>` : "").join("")}</div>` : esc(name)}</div><div class="t" style="width:${W}px;height:${h + 2}px">${grid}${cards}${marks}</div></div>`;
  });
  const key = [...new Set(l.map(x => x.client))].sort().map(c => `<span class="k">${chip(c)}<b>${esc(c)}</b>${esc(airlines[c]?.name === c ? "" : airlines[c]?.name || "")}</span>`).join("");
  const when = new Date(date + "T00:00:00").toLocaleDateString("th-TH", { weekday: "long", day: "numeric", month: "long", year: "numeric" });
  return `<section class="pg" style="width:${NAME + W}px"><div class="title"><h2>${title}</h2><div>${when} · KBV</div></div>${head}${body}<div class="keys">${key}</div>${type === 2 ? `<div class="note"><b>GTA</b> = Gate Service · <b>GTP</b> = Gate Boarding</div>` : ""}${notes.length ? `<div class="note">ช่องแคบ: ${notes.map((n, i) => `<b>${i + 1}</b> = ${n}`).join(" · ")}</div>` : ""}<div class="note"><i class="lg hit"></i> ชนกัน · <i class="lg near"></i> ต่อกระชั้น (ห่างไม่เกิน 5 นาที)</div></section>`;
}

async function printKbv(rows, date) {
  const t0 = Date.parse(date + "T00:00:00Z"), min = s => Math.floor((Date.parse(s.replace(" ", "T").slice(0, 19) + "Z") - t0) / 6e4);
  const all = rows.map(r => ({ ...r, m0: min(r.start_at), m1: min(r.end_at) }));
  const want = z => !TL.zone || (TL.zone === "*gate" ? z.startsWith("GATE") : TL.zone === z);
  const pages = ["ZONE A", "ZONE B"].filter(z => TL.kind !== "gate" && want(z))
    .map(z => kbvSheet(1, `ตารางการใช้เคาน์เตอร์ Check-in · ${z}`, "เคาน์เตอร์", date, all.filter(x => x.kind === "checkin" && x.zone === z)));
  if (TL.kind !== "checkin") {
    const gates = Array.from({ length: 14 }, (_, i) => i + 1).filter(n => want(n < 8 ? "GATE INTER" : "GATE DOM"));
    pages.push(kbvSheet(2, "ตารางการใช้เกต (Gate)", "เกต", date, all.filter(x => x.kind === "gate" && x.zone !== "GATE" && want(x.zone)), gates));
  }
  if (!pages.join("")) return toast("ไม่มีข้อมูลสำหรับส่งออกตามตัวกรองนี้", true);
  $("#ksheet")?.remove();
  const host = document.body.appendChild(Object.assign(document.createElement("div"), { id: "ksheet" }));
  const root = host.attachShadow({ mode: "open" });
  root.innerHTML = `<style>${KBV_CSS}</style>${pages.join("")}`;
  // โลโก้โหลดไม่ได้ = แสดงรหัสบนพื้นสีของสายการบิน
  const imgs = [...root.querySelectorAll("img")];
  await Promise.race([Promise.all(imgs.map(i => i.decode().catch(() => { const s = i.parentNode; s.classList.add("txt"); s.style.background = "var(--c)"; s.textContent = s.dataset.c; }))), new Promise(r => setTimeout(r, 4000))]);
  root.querySelectorAll(".pg").forEach(p => p.style.zoom = Math.min(1050 / p.scrollWidth, 690 / p.offsetHeight));
  const page = document.head.appendChild(Object.assign(document.createElement("style"), { textContent: "@page{size:A4 landscape;margin:6mm}" }));
  const title = document.title; document.title = `Counter_Timeline_KBV_${date}`;
  addEventListener("afterprint", () => { host.remove(); page.remove(); document.title = title; }, { once: true });
  print();
}

// ---------------------------------------------------------------- เปรียบเทียบ
const CMP = { x: "ym", s: "air", m: "bp", g: "stack", from: "", to: "" };
const DIM = { ym: "ปี-เดือน", mon: "เดือน", year: "ปี", air: "สายการบิน", term: "ท่าอากาศยาน", type: "ประเภทเครื่อง" };
const MET = { bp: "เช็คอิน", gate: "ผ่านประตู", bag: "ป้ายกระเป๋า", n: "Session", mins: "นาทีใช้งาน", ocr: "OCR" };
async function pageCompare(el, id) {
  CMP.from ||= bounds.min; CMP.to ||= bounds.max;
  const data = await rpc("compare", { ...filters(), p_from: CMP.from, p_to: CMP.to, p_x: CMP.x, p_s: CMP.s });
  if (id !== seq) return;
  const sum = (k) => data.reduce((o, r) => (o[r[k]] = (o[r[k]] || 0) + r[CMP.m], o), {});
  const xt = sum("x"), st = sum("s"), time = ["ym", "mon", "year"].includes(CMP.x);
  const xs = Object.keys(xt).sort((a, b) => time ? a.localeCompare(b) : xt[b] - xt[a]);
  const ss = Object.keys(st).sort((a, b) => ["year", "mon"].includes(CMP.s) ? a.localeCompare(b) : st[b] - st[a]).slice(0, 12);
  const val = (x, s) => data.find(r => r.x === x && r.s === s)?.[CMP.m] || 0;
  const PAL = ["#1d5fe0", "#0b1f4d", "#38a3f5", "#8a95a8", "#d92d3a", "#6d8fd6", "#111827", "#9cc9f5", "#c4cad6", "#7f1d2b", "#2dd4bf", "#4b5563"];
  const sel = (k, label, o) => `<div><label for="m-${k}">${label}</label><select id="m-${k}" data-c="${k}">${Object.entries(o).map(([v, t]) => `<option value="${v}"${CMP[k] === v ? " selected" : ""}>${t}</option>`).join("")}</select></div>`;
  const head = [DIM[CMP.s] || MET[CMP.m], ...xs, "รวม"], body = ss.map(s => [s || MET[CMP.m], ...xs.map(x => val(x, s)), st[s]]);
  el.innerHTML = `<div class="head"><h1>เปรียบเทียบ</h1><button class="btn" id="csv">ส่งออก CSV</button></div>
  <div class="bar">${sel("m", "ตัวชี้วัด", MET)}${sel("x", "แกน X", DIM)}${sel("s", "แยกชุดตาม", { "": "ไม่แยก", year: "ปี", mon: "เดือน", air: "สายการบิน", term: "ท่าอากาศยาน", type: "ประเภทเครื่อง" })}${sel("g", "กราฟ", { stack: "แท่งซ้อน", bar: "แท่งเทียบ", line: "เส้น" })}
  <div><label for="cf">ตั้งแต่</label><input type="date" id="cf" data-c="from" value="${CMP.from}"></div><div><label for="ct">ถึง</label><input type="date" id="ct" data-c="to" value="${CMP.to}"></div></div>
  <section class="card"><div class="chart" style="height:400px"><canvas id="cc" role="img" aria-label="กราฟเปรียบเทียบ"></canvas></div></section>
  <section class="card" style="margin-top:14px"><div class="tw"><table><thead><tr>${head.map(h => `<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${body.map(r => `<tr>${r.map((c, i) => `<td${i ? ' class="r"' : ""}>${i ? n0(c) : esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table></div></section>`;
  $$("[data-c]", el).forEach(i => i.onchange = () => { CMP[i.dataset.c] = i.value; route(); });
  $("#csv").onclick = () => download("compare.csv", [head, ...body]);
  chart($("#cc"), CMP.g === "line" ? "line" : "bar", xs, ss.map((s, i) => ({ label: s || MET[CMP.m], data: xs.map(x => val(x, s)), backgroundColor: PAL[i], borderColor: PAL[i], tension: .25 })), { stack: CMP.g === "stack" });
}

// ---------------------------------------------------------------- นำเข้า / ส่งออก (แอดมิน)
async function pageImport(el) {
  el.innerHTML = `<div class="head"><div><h1>นำเข้า / ส่งออกข้อมูล</h1><small>ไฟล์รายเดือน &lt;Mon&gt;_&lt;YYYY&gt;_Session และ _WorkStation (.xls / .xlsx) เลือกหลายไฟล์พร้อมกันได้</small></div></div>
  <label class="drop" id="drop"><b>ลากไฟล์มาวาง หรือแตะเพื่อเลือก</b><input type="file" id="files" accept=".xls,.xlsx" multiple hidden></label>
  <div style="margin-top:10px"><button class="btn primary" id="all" hidden>นำเข้าทุกไฟล์ที่รออยู่</button></div>
  <div id="queue"></div>
  <section class="card" style="margin-top:14px"><header><h2>ส่งออกไฟล์ All (รูปแบบเดียวกับ build.py)</h2></header><div class="bar" style="margin:0">
   <div><label for="ef">ตั้งแต่เดือน</label><input type="month" id="ef" value="${bounds.max?.slice(0, 7) || ""}"></div><div><label for="et">ถึงเดือน</label><input type="month" id="et" value="${bounds.max?.slice(0, 7) || ""}"></div>
   <button class="btn" data-x="sessions">All_Session.xlsx</button><button class="btn" data-x="workstations">All_WorkStation.xlsx</button></div></section>`;
  $("#all").onclick = async e => {
    e.target.disabled = true;
    for (const b of $$("#queue .btn.primary:not(:disabled)")) await b.onclick();
    e.target.disabled = false;
  };
  const drop = $("#drop");
  drop.ondragover = e => { e.preventDefault(); drop.classList.add("over"); };
  drop.ondragleave = () => drop.classList.remove("over");
  drop.ondrop = e => { e.preventDefault(); drop.classList.remove("over"); readFiles(e.dataTransfer.files); };
  $("#files").onchange = e => { readFiles(e.target.files); e.target.value = ""; };
  $$("[data-x]", el).forEach(b => b.onclick = async () => {
    b.disabled = true;
    try { await exportAll(b.dataset.x, $("#ef").value, $("#et").value); } catch (e) { toast(e.message, true); }
    b.disabled = false;
  });
}
async function readFiles(files) {
  for (const f of [...files]) {   // คัดลอกก่อน: FileList จะว่างเมื่อล้างค่า input
    const card = document.createElement("section"); card.className = "card reveal"; card.style.marginTop = "14px";
    card.innerHTML = `<span class="spin"></span> กำลังอ่าน ${esc(f.name)}`; $("#queue").append(card);
    await new Promise(r => setTimeout(r, 30));
    try {
      if (/^all[_ ]/i.test(f.name) || f.size > 8e6) { await readAllFile(f, card); continue; }   // ไฟล์รวม/ไฟล์ใหญ่
      await loadXlsx();
      const wb = XLSX.read(await f.arrayBuffer());
      const p = Core.parseFile(f.name, XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null, raw: true }));
      const table = p.kind === "session" ? "sessions" : "workstations";
      let old = db.from(table).select("id", { count: "exact", head: true });
      old = p.range ? old.in("terminal", p.range.terminals).gte("start_at", p.range.from).lt("start_at", addDays(p.range.to, 1)) : old.eq("month", p.month || "");
      const { count } = await old;
      card.innerHTML = `<header><h2>${esc(f.name)}</h2><span class="tag">${p.kind === "session" ? "Session" : "WorkStation"}</span></header>
      <p>${n0(p.rows.length)} แถว · ข้าม ${n0(p.skipped)} แถว${p.kind === "session" ? ` · ซ้ำ ${n0(p.dups)} แถว (เก็บไว้แต่ไม่นับ)` : ""}${count ? ` · <b style="color:var(--red)">จะแทนที่ข้อมูลเดิม${p.range ? "" : "เดือนนี้"} ${n0(count)} แถว</b>` : ""}${p.noCounts ? '<br><b style="color:var(--red)">ไฟล์นี้ไม่มียอดบัตร/กระเป๋า ยอดของช่วงที่แทนที่จะเป็น 0</b>' : ""}</p>
      <div class="bar" style="margin:0">${p.range ? `<span>แทนที่เฉพาะ ${esc(p.range.terminals.join(", "))} วันที่ ${p.range.from}${p.range.to !== p.range.from ? " ถึง " + p.range.to : ""}</span>` : `<div><label>เดือนของข้อมูล</label><input type="month" value="${p.month || ""}"></div>`}<button class="btn primary">นำเข้า</button></div>`;
      const btn = $("button", card);
      $("#all").hidden = false;
      btn.onclick = async () => {
        const month = p.range ? null : $("input", card).value;
        if (!p.range && !month) return toast("กรุณาเลือกเดือน", true);
        btn.disabled = true; btn.textContent = "กำลังนำเข้า…";
        try {
          const n = p.range ? await rpc("import_range", { p_rows: p.rows }) : await rpc("import_month", { p_kind: p.kind, p_month: month, p_rows: p.rows });
          btn.textContent = `สำเร็จ ${n0(n)} แถว`; toast(`นำเข้า ${f.name} แล้ว`);
          bounds = await rpc("data_bounds"); setMode(S.mode, bounds.max);
        } catch (e) { btn.disabled = false; btn.textContent = "ลองอีกครั้ง"; toast(e.message, true); }
      };
    } catch (e) { card.innerHTML = `<b>${esc(f.name)}</b>: ${esc(e.message)}`; }
  }
}
// All_Session / All_WorkStation: แยกตามคอลัมน์ Month แล้วนำเข้าทีละเดือน (แทนที่เฉพาะเดือนที่อยู่ในไฟล์)
async function readAllFile(f, card) {
  const groups = {};
  let cols = null, total = 0, noMonth = 0;
  await streamXlsx(f, row => {
    cols ||= Object.keys(row).filter(c => c !== "Month" && c !== "Session Station" && c !== "Is_Duplicate");
    const month = String(row.Month ?? "");
    if (!/^\d{4}-\d{2}$/.test(month)) { noMonth++; return; }
    (groups[month] ||= []).push(cols.map(c => row[c]));       // เก็บเป็น array ประหยัดหน่วยความจำ
    if (++total % 20000 === 0) card.innerHTML = `<span class="spin"></span> กำลังอ่าน ${esc(f.name)} · ${n0(total)} แถว`;
  });
  const months = Object.keys(groups).sort();
  if (!months.length) throw new Error("ไม่พบคอลัมน์ Month (ใช้ได้กับไฟล์ All ที่สร้างจาก build.py หรือส่งออกจากแอป)");
  const toObjects = m => groups[m].map(a => Object.fromEntries(cols.map((c, i) => [c, a[i]])));
  const kind = Core.parseFile(f.name, toObjects(months[0]).slice(0, 1)).kind;
  const table = kind === "session" ? "sessions" : "workstations";
  const { count } = await db.from(table).select("id", { count: "exact", head: true }).gte("month", months[0]).lte("month", months[months.length - 1]);
  card.innerHTML = `<header><h2>${esc(f.name)}</h2><span class="tag">${kind === "session" ? "Session" : "WorkStation"}</span></header>
  <p>${n0(total)} แถว · ${months.length} เดือน (${months[0]} ถึง ${months[months.length - 1]})${noMonth ? ` · ข้าม ${n0(noMonth)} แถวที่ไม่มีเดือน` : ""}${count ? ` · <b style="color:var(--red)">จะแทนที่ข้อมูลเดิมของเดือนเหล่านี้ (ปัจจุบันมี ${n0(count)} แถวในช่วง)</b>` : ""}</p>
  <progress max="${months.length}" value="0" style="width:100%"></progress> <button class="btn primary">นำเข้าทั้ง ${months.length} เดือน</button>`;
  const btn = $("button", card), bar = $("progress", card);
  $("#all").hidden = false;
  let next = 0, done = 0;                                     // พลาดกลางทาง กดซ้ำจะทำต่อจากเดือนที่ค้าง
  btn.onclick = async () => {
    btn.disabled = true;
    try {
      for (; next < months.length; next++) {
        const m = months[next];
        btn.textContent = `กำลังนำเข้า ${m} (${next + 1}/${months.length}) อย่าปิดหน้านี้`;
        const p = Core.parseFile(f.name, toObjects(m));
        done += await rpc("import_month", { p_kind: kind, p_month: m, p_rows: p.rows });
        bar.value = next + 1; delete groups[m];
      }
      btn.textContent = `สำเร็จ ${n0(done)} แถว`; toast(`นำเข้า ${f.name} แล้ว`);
      bounds = await rpc("data_bounds"); setMode(S.mode, bounds.max);
    } catch (e) { btn.disabled = false; btn.textContent = `ลองต่อจาก ${months[next]}`; toast(e.message, true); }
  };
}
async function fetchAll(table, from, to) {
  const out = [];
  for (let i = 0; ; i += 1000) {
    const page = await q(db.from(table).select("*").gte("month", from).lte("month", to).order("id").range(i, i + 999));
    out.push(...page); if (page.length < 1000) return out;
  }
}
async function exportAll(table, from, to) {
  if (!from || !to || from > to) throw new Error("เลือกช่วงเดือนให้ถูกต้อง");
  toast("กำลังดึงข้อมูล…");
  const rows = await fetchAll(table, from, to);
  if (!rows.length) throw new Error("ไม่มีข้อมูลในช่วงนี้");
  if (rows.length > 1048575) throw new Error("เกินจำนวนแถวของ Excel กรุณาแบ่งช่วงเดือน");
  const base = r => ({ Month: r.month, Client: r.client, Terminal: r.terminal, Zone: r.zone, Station: r.station, "Workstations type": r.wtype });
  let out;
  if (table === "sessions") {
    const t = s => s ? s.replace("T", " ") : "";
    out = rows.map(r => ({ ...base(r), "Connection date": t(r.start_at), "Connection time": t(r.start_at), "Disconnection time": t(r.end_at), "Connection duration (min)": r.dur_min, ...Object.fromEntries(Object.entries(Core.NUMS).map(([k, h]) => [h, r[k]])), Is_Duplicate: r.is_dup }));
  } else {
    const key = r => [r.month, r.terminal, r.station, r.client, r.wtype].join("|"), cnt = {};
    (await fetchAll("sessions", from, to)).forEach(r => cnt[key(r)] = (cnt[key(r)] || 0) + 1);
    out = rows.map(r => {
      const e = Object.entries({ ...base(r), ...Object.fromEntries(Object.entries(Core.WNUMS).map(([k, h]) => [h, r[k]])) });
      e.splice(15, 0, ["Session Station", cnt[key(r)] || 0]);          // คอลัมน์ P
      return Object.fromEntries(e);
    });
  }
  await loadXlsx();
  const wb = XLSX.utils.book_new(), name = table === "sessions" ? "Session" : "WorkStation";
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(out), name);
  XLSX.writeFile(wb, `All_${name}.xlsx`, { compression: true });
}

// ---------------------------------------------------------------- แก้ไขข้อมูล (แอดมิน)
const num = l => [l, "number"];
const SCHEMA = {
  sessions: { title: "Session", pk: "id", cols: { month: ["เดือน (YYYY-MM)"], client: ["สายการบิน"], terminal: ["ท่า"], zone: ["Zone"], station: ["เครื่อง"], wtype: ["ประเภท"], start_at: ["เริ่ม", "datetime-local"], end_at: ["สิ้นสุด", "datetime-local"], dur_min: num("นาที"), bp: num("BP"), gate: num("Gate"), bag: num("Bag"), chars: num("Chars"), ocr: num("OCR"), is_dup: ["แถวซ้ำ", "checkbox"] }, order: "start_at" },
  workstations: { title: "WorkStation", pk: "id", cols: { month: ["เดือน (YYYY-MM)"], client: ["สายการบิน"], terminal: ["ท่า"], zone: ["Zone"], station: ["เครื่อง"], wtype: ["ประเภท"], dur_min: num("นาที"), dur_hr: num("ชม."), bp: num("BP"), gate: num("Gate"), bag: num("Bag"), chars: num("Chars"), ocr: num("OCR") }, order: "month" },
  airlines: { title: "สายการบิน / โลโก้", pk: "code", cols: { code: ["รหัส"], name: ["ชื่อ"], color: ["สี", "color"], logo_url: ["URL โลโก้"] }, order: "code" }
};
const E = { table: "sessions", page: 0, station: "", month: "" };
async function pageEdit(el, id) {
  const sc = SCHEMA[E.table], PER = 50;
  let query = db.from(E.table).select("*", { count: "exact" }).order(sc.order, { ascending: E.table !== "sessions" }).order(sc.pk).range(E.page * PER, E.page * PER + PER - 1);
  if (E.table !== "airlines") {
    if (E.station) query = query.ilike("station", `%${E.station}%`);
    if (E.month) query = query.eq("month", E.month);
  }
  const { data, count, error } = await query;
  if (error) throw new Error(error.message);
  if (id !== seq) return;
  const cols = Object.entries(sc.cols);
  const cell = (r, k) => k === "logo_url" || k === "code" ? (k === "code" ? logo(r.code) + " " + esc(r.code) : esc((r[k] || "อัตโนมัติ").slice(0, 40))) : esc(String(r[k] ?? "").replace("T", " "));
  el.innerHTML = `<div class="head"><h1>แก้ไขข้อมูล</h1><button class="btn primary" id="add">+ เพิ่มรายการ</button></div>
  <div class="bar"><div class="seg">${Object.entries(SCHEMA).map(([k, s]) => `<button data-t="${k}" class="${E.table === k ? "on" : ""}">${s.title}</button>`).join("")}</div>
  ${E.table === "airlines" ? "" : `<div><label for="es">ค้นหาเครื่อง</label><input id="es" value="${esc(E.station)}" placeholder="เช่น CKA04"></div><div><label for="em">เดือน</label><input id="em" type="month" value="${E.month}"></div>`}</div>
  <section class="card"><div class="tw"><table><thead><tr>${cols.map(([, c]) => `<th>${c[0]}</th>`).join("")}<th></th></tr></thead><tbody>
  ${data.map((r, i) => `<tr>${cols.map(([k]) => `<td>${cell(r, k)}</td>`).join("")}<td><button class="btn" data-e="${i}">แก้ไข</button> <button class="btn danger" data-d="${i}">ลบ</button></td></tr>`).join("") || `<tr><td colspan="${cols.length + 1}" class="empty">ไม่พบรายการ</td></tr>`}</tbody></table></div>
  <div class="head" style="margin:10px 0 0"><small>${n0(count)} รายการ · หน้า ${E.page + 1}/${Math.max(1, Math.ceil(count / PER))}</small><div><button class="btn" id="pv"${E.page ? "" : " disabled"}>ก่อนหน้า</button> <button class="btn" id="nx"${(E.page + 1) * PER < count ? "" : " disabled"}>ถัดไป</button></div></div></section><dialog id="dlg"></dialog>`;
  $$("[data-t]", el).forEach(b => b.onclick = () => { E.table = b.dataset.t; E.page = 0; route(); });
  if ($("#es")) { $("#es").onchange = e => { E.station = e.target.value.trim(); E.page = 0; route(); }; $("#em").onchange = e => { E.month = e.target.value; E.page = 0; route(); }; }
  $("#pv").onclick = () => { E.page--; route(); }; $("#nx").onclick = () => { E.page++; route(); };
  const after = async msg => { toast(msg); bounds = await rpc("data_bounds"); await loadAirlines(); route(); };
  $$("[data-d]", el).forEach(b => b.onclick = async () => {
    const r = data[b.dataset.d];
    if (!confirm(`ลบ ${r.station || r.code} ? (กู้คืนไม่ได้)`)) return;
    try { await q(db.from(E.table).delete().eq(sc.pk, r[sc.pk])); await after("ลบแล้ว"); } catch (e) { toast(e.message, true); }
  });
  const form = r => {
    const dlg = $("#dlg"), isNew = !r; r ||= {};
    dlg.innerHTML = `<form><h2>${isNew ? "เพิ่ม" : "แก้ไข"} ${sc.title}</h2><div class="form">${cols.map(([k, [label, type = "text"]]) => `<div><label for="x-${k}">${label}</label><input id="x-${k}" name="${k}" type="${type}" ${type === "checkbox" ? (r[k] ? "checked" : "") : `value="${esc(type === "datetime-local" ? String(r[k] || "").replace(" ", "T").slice(0, 19) : r[k] ?? (type === "number" ? 0 : type === "color" ? "#2563eb" : ""))}"`} ${["station", "month", "start_at", "code"].includes(k) ? "required" : ""} ${k === "month" ? 'pattern="\\d{4}-\\d{2}"' : ""} ${type === "datetime-local" ? 'step="1"' : ""}></div>`).join("")}
    ${E.table === "airlines" ? '<div><label for="up">อัปโหลดโลโก้ (ไม่เกิน 500 KB)</label><input id="up" type="file" accept="image/png,image/jpeg,image/webp"></div>' : ""}</div>
    <button class="btn primary">บันทึก</button> <button type="button" class="btn" id="cancel">ยกเลิก</button></form>`;
    dlg.showModal(); $("#cancel").onclick = () => dlg.close();
    $("form", dlg).onsubmit = async ev => {
      ev.preventDefault();
      const o = {};
      cols.forEach(([k, [, type]]) => { const i = ev.target.elements[k]; o[k] = type === "checkbox" ? i.checked : type === "number" ? Number(i.value) || 0 : i.value.trim() || null; });
      try {
        const file = $("#up")?.files[0];
        if (file) {
          if (file.size > 512000) throw new Error("ไฟล์โลโก้ใหญ่เกิน 500 KB");
          const path = `${o.code}-${Date.now()}.${file.type.split("/")[1]}`;
          await q(db.storage.from("logos").upload(path, file));
          o.logo_url = db.storage.from("logos").getPublicUrl(path).data.publicUrl;
        }
        await q(isNew ? db.from(E.table).insert(o) : db.from(E.table).update(o).eq(sc.pk, r[sc.pk]));
        dlg.close(); await after("บันทึกแล้ว");
      } catch (e) { toast(e.message, true); }
    };
  };
  $$("[data-e]", el).forEach(b => b.onclick = () => form(data[b.dataset.e]));
  $("#add").onclick = () => form();
}

// ---------------------------------------------------------------- สมาชิก
async function pageMembers(el, id) {
  const list = me.role === "admin" ? await q(db.from("profiles").select("*").order("created_at")) : [];
  if (id !== seq) return;
  const R = { pending: "รออนุมัติ / ระงับ", member: "สมาชิก", admin: "แอดมิน" };
  el.innerHTML = `<div class="head"><h1>ตั้งค่า</h1></div>
  <section class="card reveal"><h2>${esc(me.full_name || me.email)}</h2><p>${esc(me.email)} <span class="tag ${me.role}">${R[me.role]}</span></p>
  <div class="bar" style="margin:0 0 12px"><div><label for="home">ท่าอากาศยานหลัก (แสดงเมื่อเปิดเว็บ)</label><select id="home"><option value="">ทุกท่า</option>${bounds.terminals.map(t => `<option value="${esc(t)}">${esc(t)} ${esc(TN[t] || "")}</option>`).join("")}</select></div></div>
  <form class="bar" id="pwf" style="margin:0"><div><label for="np">รหัสผ่านใหม่</label><input id="np" type="password" minlength="8" required autocomplete="new-password"></div><button class="btn">เปลี่ยนรหัสผ่าน</button><button type="button" class="btn" id="thm2">โหมดมืด/สว่าง</button><button type="button" class="btn danger" id="out2">ออกจากระบบ</button></form></section>
  ${me.role === "admin" ? `<section class="card reveal" style="margin-top:14px;--i:1"><header><h2>จัดการสมาชิก (${list.length})</h2><span>เลือก “รออนุมัติ / ระงับ” เพื่อปิดการเข้าถึง</span></header><div class="tw"><table><thead><tr><th>ชื่อ</th><th>อีเมล</th><th>สมัครเมื่อ</th><th>สิทธิ์</th></tr></thead><tbody>
  ${list.map(u => `<tr><td>${esc(u.full_name || "-")}</td><td>${esc(u.email)}</td><td>${esc(u.created_at.slice(0, 10))}</td><td>${u.id === me.id ? `<span class="tag admin">${R[u.role]} (คุณ)</span>` : `<select data-u="${u.id}" aria-label="สิทธิ์ของ ${esc(u.email)}">${Object.entries(R).map(([v, t]) => `<option value="${v}"${u.role === v ? " selected" : ""}>${t}</option>`).join("")}</select>`}</td></tr>`).join("")}</tbody></table></div></section>` : ""}`;
  const home = $("#home");
  db.auth.getSession().then(({ data }) => { home.value = data.session?.user.user_metadata?.default_terminal || ""; });
  home.onchange = async () => {
    const { error } = await db.auth.updateUser({ data: { default_terminal: home.value } });
    if (!error) S.terminal = home.value;
    toast(error ? error.message : "บันทึกท่าหลักแล้ว", !!error);
  };
  $("#thm2").onclick = toggleTheme; $("#out2").onclick = logout;
  $("#pwf").onsubmit = async e => { e.preventDefault(); const { error } = await db.auth.updateUser({ password: $("#np").value }); toast(error ? error.message : "เปลี่ยนรหัสผ่านแล้ว", !!error); if (!error) e.target.reset(); };
  $$("[data-u]", el).forEach(s => s.onchange = async () => {
    try { await q(db.from("profiles").update({ role: s.value }).eq("id", s.dataset.u)); toast("อัปเดตสิทธิ์แล้ว"); } catch (e) { toast(e.message, true); route(); }
  });
}

// ---------------------------------------------------------------- เริ่มต้น
async function loadAirlines() { airlines = Object.fromEntries((await q(db.from("airlines").select("*"))).map(a => [a.code, a])); }
async function start() {
  const { data: { session } } = await db.auth.getSession();
  if (!session) return authView();
  try {
    me = await q(db.from("profiles").select("*").eq("id", session.user.id).single());
    if (me.role === "pending") {
      $("#app").innerHTML = `<div class="auth"><div class="card"><h1>รอแอดมินอนุมัติ</h1><p>${esc(me.email)}</p><button class="btn primary" onclick="start()">ตรวจสอบอีกครั้ง</button><button class="btn" id="out">ออกจากระบบ</button></div></div>`;
      $("#out").onclick = logout; return;
    }
    [, bounds] = await Promise.all([loadAirlines(), rpc("data_bounds")]);
    const home = session.user.user_metadata?.default_terminal || "";   // ท่าหลักของผู้ใช้คนนี้
    S.terminal = bounds.terminals.includes(home) ? home : "";
    shell();
    if (!bounds.max) {
      bounds.max = bounds.min = iso(new Date());
      if (me.role === "admin") location.hash = "import";
    }
    if (!S.to) setMode("month", bounds.max);
    route();
  } catch (e) { $("#app").innerHTML = `<div class="boot">เชื่อมต่อไม่สำเร็จ: ${esc(e.message)}</div>`; }
}
document.addEventListener("pointerover", tipOn); document.addEventListener("focusin", tipOn);
function tipOn(e) {
  const t = e.target.closest?.("[data-tip]"), tip = $("#tip");
  if (!t) { tip.hidden = true; return; }
  tip.textContent = t.dataset.tip; tip.hidden = false;
  const r = t.getBoundingClientRect();
  tip.style.left = Math.max(8, Math.min(r.left, innerWidth - tip.offsetWidth - 8)) + "px";
  tip.style.top = (r.top > tip.offsetHeight + 12 ? r.top - tip.offsetHeight - 8 : r.bottom + 8) + "px";
}
addEventListener("hashchange", route);
if (!CONFIG.SUPABASE_URL || !CONFIG.SUPABASE_ANON_KEY) {
  $("#app").innerHTML = '<div class="boot">ยังไม่ได้ตั้งค่า: กรอก SUPABASE_URL และ SUPABASE_ANON_KEY ในไฟล์ config.js (ดู README)</div>';
} else {
  db = supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_ANON_KEY);
  start();
}
