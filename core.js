// ตรรกะล้วน ๆ (ไม่แตะหน้าจอ) ใช้ทั้งในเบราว์เซอร์และ test.js
(function (root) {
  const MON = "jan feb mar apr may jun jul aug sep oct nov dec".split(" ");
  const pad = n => String(n).padStart(2, "0");

  // Excel serial / Date / "YYYY-MM-DD HH:MM:SS" -> ข้อความเวลาท้องถิ่น (ไม่ผ่าน timezone)
  function toStamp(v) {
    if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400) * 1000).toISOString().slice(0, 19).replace("T", " ");
    if (v instanceof Date) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())} ${pad(v.getHours())}:${pad(v.getMinutes())}:${pad(v.getSeconds())}`;
    const m = String(v ?? "").trim().match(/^(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}(:\d{2})?)/);
    return m ? `${m[1]} ${m[2]}${m[3] ? "" : ":00"}` : null;
  }

  const str = v => (v == null || String(v).trim() === "") ? null : String(v).trim();
  const num = v => Number(v) || 0;
  const NUMS = { bp: "Number of boarding passes", gate: "Number of boarding passes at gate", bag: "Number of bag tags", chars: "Number of printed chars", ocr: "Sum of OCR read", msr: "Sum of MSR read", bcr: "Sum of BCR read" };
  const WNUMS = { dur_min: "Duration (min)", dur_hr: "Duration (hr)", bp: "Sum of boarding passes", gate: "Sum of boarding passes at gate", bag: "Sum of bag tags", chars: "Sum of printed chars", ocr: "Sum of OCR read", msr: "Sum of MSR read", bcr: "Sum of BCR read" };

  function monthFromName(name) {
    const m = name.match(/(?:^|[_\-\s])([A-Za-z]{3})[_\-\s](\d{4})/);
    const i = m ? MON.indexOf(m[1].toLowerCase()) : -1;
    return i < 0 ? null : `${m[2]}-${pad(i + 1)}`;
  }

  // rows = object ต่อแถวจากไฟล์ Excel
  function parseFile(name, rows) {
    if (!rows.length) throw new Error("ไฟล์ว่าง");
    const cols = new Set(rows.flatMap(Object.keys));
    const kind = cols.has("Connection time") || cols.has("Connection date") ? "session" : cols.has("Duration (min)") ? "workstation" : null;
    if (!kind) throw new Error("ไม่ใช่ไฟล์ Session หรือ WorkStation");
    const need = ["Station", "Terminal", "Client", "Workstations type", ...(kind === "session" ? ["Disconnection time"] : ["Duration (min)"])];
    const miss = need.filter(c => !cols.has(c));
    if (miss.length) throw new Error("ไม่พบคอลัมน์: " + miss.join(", "));
    const base = r => ({ client: str(r.Client), terminal: str(r.Terminal), zone: str(r.Zone), station: str(r.Station), wtype: str(r["Workstations type"]) });
    let out = [], skipped = 0, dups = 0;
    if (kind === "session") {
      const seen = new Set();
      for (const r of rows) {
        const o = { ...base(r), start_at: toStamp(r["Connection time"] ?? r["Connection date"]), end_at: toStamp(r["Disconnection time"]), dur_min: num(r["Connection duration (min)"]) };
        if (!cols.has("Connection duration (min)") && o.end_at) o.dur_min = Math.max(0, Math.round((Date.parse(o.end_at.replace(" ", "T") + "Z") - Date.parse(o.start_at.replace(" ", "T") + "Z")) / 6e4));
        if (!o.station || !o.start_at) { skipped++; continue; }
        for (const k in NUMS) o[k] = num(r[NUMS[k]]);
        const key = JSON.stringify(o);                       // ซ้ำทุกคอลัมน์ = duplicate (เหมือน build.py)
        o.is_dup = seen.has(key); seen.add(key); dups += o.is_dup;
        out.push(o);
      }
    } else {
      for (const r of rows) {
        const vals = [...cols].filter(c => c !== "Airline").map(c => str(r[c]));
        const junk = vals.some(v => v && /\btotaux?\b/i.test(v)) || vals.filter(v => v === null).length / vals.length > 0.5;
        const o = base(r);
        if (junk || !o.station) { skipped++; continue; }
        for (const k in WNUMS) o[k] = num(r[WNUMS[k]]);
        if (!cols.has("Duration (hr)")) o.dur_hr = Math.ceil(o.dur_min / 60);
        out.push(o);
      }
    }
    let month = monthFromName(name);
    if (!month && kind === "session") {                      // เดือนที่พบบ่อยที่สุดในไฟล์
      const c = {}; out.forEach(o => { const m = o.start_at.slice(0, 7); c[m] = (c[m] || 0) + 1; });
      month = Object.keys(c).sort((a, b) => c[b] - c[a])[0] || null;
    }
    // ชื่อไฟล์ไม่ระบุเดือน = ไฟล์บางช่วง: แทนที่เฉพาะท่า+วันที่มีในไฟล์
    let range = null;
    if (kind === "session" && !monthFromName(name) && out.length) {
      const d = out.map(o => o.start_at.slice(0, 10)).sort();
      range = { from: d[0], to: d[d.length - 1], terminals: [...new Set(out.map(o => o.terminal).filter(Boolean))] };
    }
    const noCounts = kind === "session" && !cols.has("Number of boarding passes");
    return { kind, month, rows: out, skipped, dups, range, noCounts };
  }

  // [{a,b,n}] -> { stationA: stationB } เฉพาะคู่ที่ต่างเลือกกันเป็นอันดับ 1
  function pairGates(pairs) {
    const best = {};
    for (const p of pairs) if (p.n >= 2 && (!best[p.a] || p.n > best[p.a].n || (p.n === best[p.a].n && p.b < best[p.a].b))) best[p.a] = p;
    const out = {};
    for (const a in best) { const b = best[a].b; if (best[b] && best[b].b === a) out[a] = b; }
    return out;
  }

  const UBP_GATE = { 1: 1, 6: 1, 2: 2, 7: 2, 3: 3, 8: 3, 4: 4, 9: 4, 5: 5, 10: 5, 11: 5, 12: 5 };
  const short = s => s.replace(/^[A-Z]{3}R\d/, "");
  // กระบี่: เกต 1–7 = Inter, 8–14 = Dom
  function kbvGate(s) { const n = +(/GT[A-Z]?(\d+)/.exec(s) || [])[1]; return n >= 1 && n <= 7 ? "GATE INTER" : n >= 8 && n <= 14 ? "GATE DOM" : "GATE"; }
  function groupOf(station, terminal, partners = {}) {
    if (/BOB/.test(station)) return "Back Office";
    const gate = /R\dGT/.test(station);
    if (terminal === "KBV") return /CKA/.test(station) ? "ZONE A" : /CKB/.test(station) ? "ZONE B" : gate ? kbvGate(station) : "อื่น ๆ";
    if (!gate) return /R\dCK/.test(station) ? "เช็คอิน" : "อื่น ๆ";
    if (terminal === "UBP") { const g = UBP_GATE[parseInt(station.split("GT")[1], 10)]; if (g) return "GATE " + g; }
    const p = partners[station];
    return "GATE " + (p ? [short(station), short(p)].sort().join(" + ") : short(station));
  }

  const api = { toStamp, monthFromName, parseFile, pairGates, groupOf, NUMS, WNUMS };
  if (typeof module !== "undefined") module.exports = api; else root.Core = api;
})(this);
