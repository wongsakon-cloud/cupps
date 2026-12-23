// node test.js
const assert = require("assert"), C = require("./core.js");
assert.equal(C.groupOf("KBVR1CKA05", "KBV"), "ZONE A");
assert.equal(C.groupOf("KBVR1CKB12", "KBV"), "ZONE B");
for (const [s, g] of [["01", 1], ["06", 1], ["02", 2], ["07", 2], ["03", 3], ["08", 3], ["04", 4], ["09", 4], ["05", 5], ["10", 5], ["010", 5], ["11", 5], ["12", 5]])
  assert.equal(C.groupOf("UBPR1GT" + s, "UBP"), "GATE " + g, s);
const p = C.pairGates([{ a: "A", b: "B", n: 9 }, { a: "B", b: "A", n: 9 }, { a: "C", b: "A", n: 3 }, { a: "A", b: "C", n: 3 }]);
assert.deepEqual(p, { A: "B", B: "A" });
assert.equal(C.groupOf("KKCR1GT06", "KKC", { KKCR1GT06: "KKCR1GT01" }), "GATE GT01 + GT06");
assert.equal(C.monthFromName("Nov_2026_Session.xlsx"), "2026-11");
assert.equal(C.toStamp(46327.5), "2026-11-01 12:00:00");
const row = { Station: "X", Terminal: "KBV", Client: "FD", "Workstations type": "Gate Workstation", "Connection time": "2026-11-01 10:00:00", "Disconnection time": "2026-11-01 11:00:00", "Connection duration (min)": 60 };
const r = C.parseFile("a.xls", [row, row]);
assert.deepEqual([r.kind, r.month, r.rows.length, r.dups], ["session", "2026-11", 2, 1]);
const w = { Station: "X", Terminal: "KBV", Client: "FD", "Workstations type": "Gate Workstation", Zone: "Z", "Duration (min)": 61 };
const t = C.parseFile("Nov_2026_WorkStation.xls", [w, { ...w, Client: "Totaux" }]);
assert.deepEqual([t.rows.length, t.skipped, t.rows[0].dur_hr], [1, 1, 2]);
console.log("ok");
