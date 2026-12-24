#!/usr/bin/env node
// MediSense cash movements (MCP tool get_cash_movements, detail=full, saved as JSON) → Excel that Slip Tracker imports.
//   node tools/medisense-cash-xlsx.js cash.json "MediSense cash 2026-11.xlsx"
// Sheets: สรุป (period + per-branch totals), รายวัน (per day), ลิ้นชัก (deposits / top-ups / other income), เงินสดย่อย (petty items).
// Upload the file on the web (📤 Upload) or put it in the Drive folder — it fills drawer.json and petty.json for that period.
const fs = require("fs");
const ExcelJS = require("exceljs");

const [, , inFile, outFile] = process.argv;
if (!inFile || !outFile) { console.error("usage: node tools/medisense-cash-xlsx.js cash.json out.xlsx"); process.exit(1); }
const d = JSON.parse(fs.readFileSync(inFile, "utf8"));
if (!d.period || !Array.isArray(d.by_branch)) { console.error("not a get_cash_movements reply (period / by_branch missing)"); process.exit(1); }
if (d.detail !== "full") console.error("⚠️  detail is not \"full\": deposits and petty items will be missing");

const wb = new ExcelJS.Workbook();
const sum = wb.addWorksheet("สรุป");
sum.addRow(["MediSense เงินสด (get_cash_movements)"]);
sum.addRow(["ช่วงวันที่", d.period.from, d.period.to]);
sum.addRow(["ดึงเมื่อ", d.as_of || ""]);
sum.addRow([]);
sum.addRow(["สาขา", "ลิ้นชัก ยอดยกมา", "รับเงินสด", "ยกเลิก/คืน", "รายรับอื่น", "เบิกไปเงินสดย่อย", "นำฝาก", "ลิ้นชัก ยอดปิด",
  "เงินสดย่อย ยอดยกมา", "เติมจากลิ้นชัก", "เติมด้วยโอน", "รายจ่ายเงินสดย่อย", "เงินสดย่อย ยอดปิด", "ยอดต่อกัน"]);
const day = wb.addWorksheet("รายวัน");
day.addRow(["สาขา", "วันที่", "รับเงินสด", "ยกเลิก/คืน", "รายรับอื่น", "เบิกไปเงินสดย่อย", "นำฝาก", "ลิ้นชักคงเหลือ", "เติมจากลิ้นชัก", "เติมด้วยโอน", "รายจ่ายเงินสดย่อย", "เงินสดย่อยคงเหลือ"]);
const drw = wb.addWorksheet("ลิ้นชัก");
drw.addRow(["สาขา", "เวลา", "วันที่บันทึก", "kind", "จำนวน", "คงเหลือ", "สถานะ", "หมายเหตุ"]);
const pc = wb.addWorksheet("เงินสดย่อย");
pc.addRow(["สาขา", "เวลา", "วันที่บันทึก", "kind", "รายการ", "จำนวน", "คงเหลือ", "สถานะ", "หมายเหตุ"]);

d.by_branch.forEach(function(b) {
  const D = b.drawer || {}, P = b.petty_cash || {};
  sum.addRow([b.name, D.opening_balance, D.cash_received, D.receipt_reversals, D.other_income, D.moved_to_petty_cash, D.bank_deposits, D.closing_balance,
    P.opening_balance, P.refill_from_drawer, P.refill_by_transfer, P.expenses, P.closing_balance, b.checks && b.checks.ok ? "ok" : "ไม่ตรง"]);
  (b.by_day || []).forEach(function(r) {
    const x = r.drawer || {}, y = r.petty_cash || {};
    day.addRow([b.name, r.date, x.cash_received, x.receipt_reversals, x.other_income, x.moved_to_petty_cash, x.bank_deposits, x.closing_balance,
      y.refill_from_drawer, y.refill_by_transfer, y.expenses, y.closing_balance]);
  });
  (b.drawer_movements || []).forEach(function(m) { drw.addRow([b.name, m.at, m.recorded_date, m.kind, m.amount, m.balance_after, m.status, m.note || ""]); });
  (b.petty_cash_movements || []).forEach(function(m) { pc.addRow([b.name, m.at, m.recorded_date, m.kind, m.item || "", m.amount, m.balance_after, m.status, m.note || ""]); });
});
[sum, day, drw, pc].forEach(function(ws) { ws.columns.forEach(function(c) { c.width = 16; }); });
wb.xlsx.writeFile(outFile).then(function() {
  console.log("✅ " + outFile + " · " + d.period.from + " → " + d.period.to + " · " + d.by_branch.map(function(b) { return b.name; }).join(", "));
});
