"use strict";

const express = require("express");
const line = require("@line/bot-sdk");
const axios = require("axios");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const ExcelJS = require("exceljs");
const { format, parseISO } = require("date-fns");

const app = express();
app.use(express.json({ limit: "30mb" }));
const PORT = process.env.PORT || 8080;

const LINE_CONFIG = {
  channelAccessToken: process.env.LINE_CHANNEL_ACCESS_TOKEN || "",
  channelSecret: process.env.LINE_CHANNEL_SECRET || "",
};
const ANTHROPIC_KEY = process.env.ANTHROPIC_API_KEY || "";
const WEB_PASSWORD = process.env.WEB_PASSWORD || "";
const BASE_URL = process.env.DASHBOARD_URL || "https://slip-tracker-bot-production.up.railway.app";

const DATA_DIR   = process.env.DATA_DIR || path.join(__dirname, "data");
const SLIPS_DIR  = path.join(DATA_DIR, "slips");
const BILLS_DIR  = path.join(DATA_DIR, "bills");
const DATA_FILE  = path.join(DATA_DIR, "payments.json");
const INBOX_FILE = path.join(DATA_DIR, "inbox.json");
const CATS_FILE  = path.join(DATA_DIR, "categories.json");
const ACCTS_FILE    = path.join(DATA_DIR, "accounts.json");
const SETTINGS_FILE = path.join(DATA_DIR, "settings.json");
const SCHED_FILE    = path.join(DATA_DIR, "report_schedule.json");

[DATA_DIR, SLIPS_DIR, BILLS_DIR].forEach(function(d) {
  if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true });
});

// One-time safety backups (v4: multi-bill migration, v8: branch split / internal transfer fields, v9: date fix / re-numbering, v10: name memory / duplicate flags)
["payments_backup_v4.json", "payments_backup_v8.json", "payments_backup_v9.json", "payments_backup_v10.json"].forEach(function(bn) {
  var bf = path.join(DATA_DIR, bn);
  try {
    if (fs.existsSync(DATA_FILE) && !fs.existsSync(bf)) fs.copyFileSync(DATA_FILE, bf);
  } catch (e) { console.error("Backup error:", e.message); }
});

// ── Storage ────────────────────────────────────────────────────────────────
function loadPayments() {
  try {
    if (!fs.existsSync(DATA_FILE)) return [];
    return JSON.parse(fs.readFileSync(DATA_FILE, "utf8"));
  } catch (e) { return []; }
}
function savePayments(list) {
  var before = null;
  try { before = fs.existsSync(DATA_FILE) ? JSON.parse(fs.readFileSync(DATA_FILE, "utf8")) : []; } catch (e) {}
  fs.writeFileSync(DATA_FILE, JSON.stringify(list, null, 2));
  try { if (before) logClosedMonthChanges(before, list); } catch (e) { console.error("change log:", e.message); }
}
// ── Change log: edits to months whose report was already sent (closed months) ──
const CHANGES_FILE = path.join(DATA_DIR, "changes.json");
var CHANGE_FIELDS = ["amount", "transaction_date", "category", "cost_type", "cost_month", "prepaid", "prepaid_from", "prepaid_months", "internal", "split", "bank_from", "account_from", "recipient_name"];
function closedMonths() {
  var s = loadSchedule(), out = {};
  Object.keys(s.months || {}).forEach(function(k) { if (s.months[k].sentAt) out[k] = true; });
  return out;
}
function slipMonths(p) {
  var m = {};
  if (p.transaction_date) m[p.transaction_date.slice(0, 7)] = true;
  costShares(p).forEach(function(x) { if (x.ym) m[x.ym] = true; });
  return Object.keys(m);
}
function logClosedMonthChanges(before, after) {
  var closed = closedMonths();
  if (!Object.keys(closed).length) return;
  var hit = function(ms) { return ms.filter(function(k) { return closed[k]; }); };
  var old = {}, now = {}, entries = [], at = new Date().toISOString();
  before.forEach(function(p) { old[p.id] = p; });
  after.forEach(function(p) { now[p.id] = p; });
  after.forEach(function(p) {
    var o = old[p.id];
    if (!o) { var ma = hit(slipMonths(p)); if (ma.length) entries.push({ at: at, id: p.id, display_id: showId(p), months: ma, action: "added", amount: Number(p.amount) || 0 }); return; }
    var ch = CHANGE_FIELDS.filter(function(f) { return JSON.stringify(o[f] === undefined ? null : o[f]) !== JSON.stringify(p[f] === undefined ? null : p[f]); })
      .map(function(f) { return { field: f, from: o[f] === undefined ? null : o[f], to: p[f] === undefined ? null : p[f] }; });
    if (!ch.length) return;
    var mc = hit(slipMonths(o).concat(slipMonths(p)));
    if (mc.length) entries.push({ at: at, id: p.id, display_id: showId(p), months: mc.filter(function(k, i) { return mc.indexOf(k) === i; }), action: "changed", changes: ch });
  });
  before.forEach(function(p) {
    if (now[p.id]) return;
    var md = hit(slipMonths(p));
    if (md.length) entries.push({ at: at, id: p.id, display_id: showId(p), months: md, action: "deleted", amount: Number(p.amount) || 0, recipient: p.recipient_name || "" });
  });
  if (!entries.length) return;
  var log = loadJsonFile(CHANGES_FILE, null) || [];
  fs.writeFileSync(CHANGES_FILE, JSON.stringify(log.concat(entries).slice(-2000), null, 2));
}
var DEFAULT_CATS = ["ยา/Medicine","เงินเดือน/Salary","โบนัส/Bonus","อาหารพนักงาน/Staff meal","พยาบาล/Nursing fee","หมอ/Doctor fee","ค่าเช่า/Rent","โฆษณา/Advertising","ขนส่ง/Logistics","อุปกรณ์/Equipment","ค่าน้ำค่าไฟ/Utilities","ภาษี-ประกันสังคม/Tax & SSO","อื่นๆ/Other"];
function loadCategories() {
  try {
    if (!fs.existsSync(CATS_FILE)) { fs.writeFileSync(CATS_FILE, JSON.stringify(DEFAULT_CATS, null, 2)); return DEFAULT_CATS.slice(); }
    var c = JSON.parse(fs.readFileSync(CATS_FILE, "utf8"));
    return Array.isArray(c) ? c : DEFAULT_CATS.slice();
  } catch (e) { return DEFAULT_CATS.slice(); }
}
function saveCategories(list) { fs.writeFileSync(CATS_FILE, JSON.stringify(list, null, 2)); }

// ── Category learning: vendor memory + examples from past corrections ──
function vendorKey(name) { return String(name || "").trim().toLowerCase().replace(/\s+/g, " "); }
// category_source: "rule" (keyword in purpose) / "vendor" (recipient memory) / "ai" — or "manual" once a person picked or confirmed it
var AUTO_CAT_SOURCES = ["rule", "vendor", "ai"];
// how often each recipient went to each category — learnt only from choices not made by the auto-pickers
function vendorCategoryStats(list, skipId) {
  var st = {};
  (list || loadPayments()).forEach(function(p) {
    if (!p.category || !p.recipient_name || p.id === skipId) return;
    if (AUTO_CAT_SOURCES.indexOf(p.category_source) !== -1 && !p.cat_ok) return;
    var k = vendorKey(p.recipient_name), o = st[k] || (st[k] = {});
    o[p.category] = (o[p.category] || 0) + 1;
  });
  return st;
}
function topCategory(o) {
  var n = 0, best = null;
  Object.keys(o || {}).forEach(function(c) { n += o[c]; if (!best || o[c] > o[best]) best = c; });
  return best ? { category: best, count: o[best], total: n, share: o[best] / n } : null;
}
// recipient → category, only when the past choices clearly agree (a recipient used for several kinds of payment is left to the rules / AI)
function vendorCategoryMap(list) {
  var st = vendorCategoryStats(list), map = {};
  Object.keys(st).forEach(function(k) { var t = topCategory(st[k]); if (t && t.share >= 0.75) map[k] = t.category; });
  return map;
}
// keyword rules on purpose / recipient (settings.catRules), first match wins; beats the recipient memory
function catRules() {
  var s = loadSettings();
  if (Array.isArray(s.catRules)) return s.catRules;
  var cats = loadCategories(), find = function(pre) { return cats.find(function(c) { return c.split("/")[0].trim() === pre; }) || null; };
  var doc = find("หมอ"), med = find("ยา");
  return [["df", doc], ["all skin", med], ["juve", med], ["botox", med]].filter(function(r) { return r[1]; }).map(function(r) { return { match: r[0], category: r[1] }; });
}
function ruleRe(match) {
  var m = String(match || "").trim().toLowerCase();
  if (!m) return null;
  var esc = m.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s*");
  // latin words: whole word at the start ("df" not in "pdf"), Thai: anywhere
  return /^[a-z0-9 ]+$/.test(m) ? new RegExp("(^|[^a-z0-9])" + esc, "i") : new RegExp(esc, "i");
}
function ruleCategory(p, rules) {
  var t = String(p.purpose || "") + " | " + String(p.recipient_name || ""), cats = loadCategories();
  var hit = (rules || catRules()).find(function(r) { var re = ruleRe(r.match); return re && re.test(t) && cats.indexOf(r.category) !== -1; });
  return hit ? { category: hit.category, match: hit.match } : null;
}
// automatic pick for a new record: keyword rule → recipient memory → (the AI guess already in rec.category)
function autoCategory(rec) {
  var r = ruleCategory(rec);
  if (r) { rec.category = r.category; rec.category_source = "rule"; return; }
  var vm = rec.recipient_name ? vendorCategoryMap()[vendorKey(rec.recipient_name)] : null;
  if (vm) { rec.category = vm; rec.category_source = "vendor"; return; }
  if (rec.category) rec.category_source = "ai";
}
// a category that looks wrong: the purpose says otherwise, or the recipient usually goes elsewhere
function catFlag(p, ctx) {
  if (!p.category || p.cat_ok) return null;
  var r = ruleCategory(p, ctx.rules);
  if (r && r.category !== p.category) return { suggest: r.category, why: "purpose has \"" + r.match + "\"" };
  if (!p.recipient_name) return null;
  var o = Object.assign({}, ctx.stats[vendorKey(p.recipient_name)] || {});
  if (p.category_source !== "rule" && p.category_source !== "vendor" && p.category_source !== "ai" && o[p.category]) o[p.category]--; // not counting itself
  var t = topCategory(o);
  if (t && t.category !== p.category && t.count >= 2 && t.share >= 0.6) return { suggest: t.category, why: "this recipient is usually " + t.category.split("/")[0] + " (" + t.count + " of " + t.total + ")" };
  return null;
}
function catFlagCtx(list) { return { rules: catRules(), stats: vendorCategoryStats(list) }; }
// withNames=false for the image reader: it once copied a past recipient onto a slip that never showed that name
function categoryExamples(limit, withNames) {
  var ex = [];
  var l = loadPayments();
  for (var i = l.length - 1; i >= 0 && ex.length < (limit || 15); i--) {
    var p = l[i];
    if (withNames === false) { if (p.category && p.purpose) ex.push({ purpose: p.purpose, category: p.category }); continue; }
    if (p.category && (p.purpose || p.recipient_name)) ex.push({ purpose: p.purpose || "", recipient: p.recipient_name || "", category: p.category });
  }
  return ex;
}

// ── Name memory: corrections you made to AI-read names, and Biller IDs → the vendor's real name ──
function correctedName(data) {
  var byRead = {}, byBiller = {};
  loadPayments().forEach(function(p) {
    if (p.recipient_read && p.recipient_name && p.recipient_read !== p.recipient_name) byRead[vendorKey(p.recipient_read)] = p.recipient_name;
    if (p.biller_id && p.recipient_name) byBiller[String(p.biller_id).replace(/\D/g, "")] = p.recipient_name;
  });
  var biller = String(data.biller_id || "").replace(/\D/g, "");
  if (biller.length >= 6 && byBiller[biller]) return byBiller[biller];
  return byRead[vendorKey(data.recipient_name)] || null;
}

// ── Possible duplicates: same transaction number, or same paying account + amount + date + recipient ──
function refKey(r) { var k = String(r || "").replace(/[^0-9a-z]/gi, "").toUpperCase(); return k.length >= 6 ? k : null; }
// Same paying account + amount + date always required (two branches may pay one biller the same amount);
// then the transaction number decides if both have one (a biller's customer reference repeats every time), else the recipient
function sameSlip(a, b) {
  if (a.id === b.id || !a.transaction_date || a.transaction_date !== b.transaction_date) return false;
  if (Math.abs((Number(a.amount) || 0) - (Number(b.amount) || 0)) >= 0.01) return false;
  if (normalizeBank(a.bank_from) !== normalizeBank(b.bank_from)) return false;
  if (String(a.account_from || "").replace(/\D/g, "").slice(-4) !== String(b.account_from || "").replace(/\D/g, "").slice(-4)) return false;
  var ra = refKey(a.reference_number), rb = refKey(b.reference_number);
  if (ra && rb && ra === rb) return true;
  // different transaction numbers usually mean two payments, but the AI can misread them — same recipient too = ask the owner
  return vendorKey(a.recipient_name) === vendorKey(b.recipient_name);
}
// Same bank transaction number + same amount = the same transfer uploaded twice, even if the date or account was misread.
// Bill payments are left out: their customer reference is the same every month.
function sameRef(a, b) {
  if (a.id === b.id || a.biller_id || b.biller_id || !a.bank_to || !b.bank_to) return false;
  var ra = refKey(a.reference_number), rb = refKey(b.reference_number);
  return !!ra && ra === rb && Math.abs((Number(a.amount) || 0) - (Number(b.amount) || 0)) < 0.01;
}
// the newer slip of each pair is the suspect; dup_ok = you said "not a duplicate"
function duplicateOf(p, list) {
  if (p.dup_ok) return null;
  return list.find(function(q) { return Number(q.id) < Number(p.id) && (sameSlip(p, q) || sameRef(p, q)); }) || null;
}
// Recipient paid before at an account one digit away (9408 vs 9498) → probably a misread
function similarToAccount(p, list) {
  var mine = String(p.account_to || "").replace(/\D/g, "").slice(-4);
  if (mine.length < 4 || !p.recipient_name) return null;
  var counts = {};
  list.forEach(function(q) {
    if (q.id === p.id || vendorKey(q.recipient_name) !== vendorKey(p.recipient_name) || normalizeBank(q.bank_to) !== normalizeBank(p.bank_to)) return;
    var l = String(q.account_to || "").replace(/\D/g, "").slice(-4);
    if (l.length === 4 && l !== mine) counts[l] = (counts[l] || 0) + 1;
  });
  var hit = null;
  Object.keys(counts).forEach(function(l) {
    var diff = 0;
    for (var i = 0; i < 4; i++) if (l[i] !== mine[i]) diff++;
    if (diff === 1 && (!hit || counts[l] > counts[hit])) hit = l;
  });
  return hit;
}
// Recipient read as our own / the sender's name while the money did not go to our account → reader got confused
function recipientLooksLikeSender(p, reg) {
  if (!p.recipient_name || p.recipient_ok) return false;
  if (classify(p, reg || loadAccounts()).kind === "internal") return false; // our account → our account: same name is right
  var n = normName(p.recipient_name);
  var sn = normName(p.sender_name);
  return !!(sn.length >= 3 && n.length >= 3 && (n === sn || n.indexOf(sn) !== -1 || sn.indexOf(n) !== -1));
}

function loadInbox() {
  try {
    if (!fs.existsSync(INBOX_FILE)) return [];
    return JSON.parse(fs.readFileSync(INBOX_FILE, "utf8"));
  } catch (e) { return []; }
}
function saveInbox(list) {
  fs.writeFileSync(INBOX_FILE, JSON.stringify(list, null, 2));
}

// ── Display ID: yymmNN (e.g. 261001 = 2026 Oct #1) ────────────────────────
function nextDisplayId(dateStr) {
  var d = dateStr ? new Date(dateStr) : new Date();
  if (isNaN(d.getTime())) d = new Date();
  var yy = String(d.getFullYear()).slice(2);
  var mm = String(d.getMonth() + 1).padStart(2, "0");
  var prefix = yy + mm;
  var max = 0;
  loadPayments().forEach(function(p) {
    if (p.display_id && String(p.display_id).indexOf(prefix) === 0) {
      var n = parseInt(String(p.display_id).slice(4));
      if (!isNaN(n) && n > max) max = n;
    }
  });
  return prefix + String(max + 1).padStart(2, "0");
}
function nextNumericId() {
  var max = 0;
  loadPayments().forEach(function(p) { if (Number(p.id) > max) max = Number(p.id); });
  return max + 1;
}
function showId(p) { return p.display_id ? p.display_id : String(p.id); }

// ── Multi-bill support: billFiles[] is the new store; billFile kept for compatibility ──
function getBillFiles(p) {
  if (Array.isArray(p.billFiles)) return p.billFiles;
  return p.billFile ? [p.billFile] : [];
}
function setBillFiles(p, arr) {
  p.billFiles = arr;
  p.billFile = arr.length ? arr[0] : null;
}
function moveToInboxAsItem(file, type, billAmount, source) {
  var inbox = loadInbox();
  var item = { id: "ib" + Date.now() + Math.floor(Math.random()*1000), file: file, type: type || "bill", billAmount: (billAmount === 0 || billAmount) ? billAmount : null, uploadedAt: new Date().toISOString(), source: source || "web" };
  inbox.push(item);
  saveInbox(inbox);
  return item;
}
async function readInboxAmountsInBackground(ids) {
  for (var i = 0; i < ids.length; i++) {
    try {
      var inbox = loadInbox();
      var idx = inbox.findIndex(function(x) { return x.id === ids[i]; });
      if (idx === -1) continue;
      if (inbox[idx].billAmount !== null && inbox[idx].billAmount !== undefined) continue;
      var fp = path.join(BILLS_DIR, inbox[idx].file);
      if (!fs.existsSync(fp)) continue;
      var amt = await readBillAmount(fs.readFileSync(fp).toString("base64"));
      inbox = loadInbox();
      idx = inbox.findIndex(function(x) { return x.id === ids[i]; });
      if (idx === -1) continue;
      inbox[idx].billAmount = (amt === 0 || amt) ? amt : null;
      saveInbox(inbox);
    } catch (e) { console.error("bg amount error:", e.message); }
  }
}

// ── Last slip per user (for purpose note in LINE) ─────────────────────────
const lastSlip = {};
function getLastSlip(uid) {
  var s = lastSlip[uid];
  if (!s) return null;
  if (Date.now() > s.expiresAt) { delete lastSlip[uid]; return null; }
  return s;
}

// ── Detect the REAL image format (JPEG / PNG / GIF / WEBP) from the file bytes ──
function sniffMediaType(b64) {
  try {
    var h = Buffer.from(String(b64).slice(0, 64), "base64");
    if (h[0] === 0x89 && h[1] === 0x50 && h[2] === 0x4E && h[3] === 0x47) return "image/png";
    if (h[0] === 0x47 && h[1] === 0x49 && h[2] === 0x46) return "image/gif";
    if (h[0] === 0x52 && h[1] === 0x49 && h[2] === 0x46 && h[3] === 0x46 && h[8] === 0x57 && h[9] === 0x45 && h[10] === 0x42 && h[11] === 0x50) return "image/webp";
  } catch (e) {}
  return "image/jpeg";
}

function safeJson(raw) {
  var t = String(raw || "").replace(/```json/gi, "").replace(/```/g, "").trim();
  try { return JSON.parse(t); } catch (e) {}
  var m = t.match(/\[[\s\S]*\]|\{[\s\S]*\}/);
  if (m) { try { return JSON.parse(m[0]); } catch (e2) {} }
  return null;
}

// ── Claude: shared call for slips / bills / names / categories ─────────────
// One place for the model name: change SLIP_MODEL on Railway when a model is retired.
var SLIP_MODEL = process.env.SLIP_MODEL || "claude-sonnet-5-5";
var lastAiError = null;
function aiPost(body) {
  body = Object.assign({}, body, { model: SLIP_MODEL, output_config: { effort: "low" } });
  var headers = { "x-api-key": ANTHROPIC_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json" };
  if (/^claude-(sonnet-5-5|opus-5|fable-5)/.test(SLIP_MODEL)) { body.fallbacks = "default"; headers["anthropic-beta"] = "server-side-fallback-2026-07-01"; }
  return axios.post("https://api.anthropic.com/v1/messages", body, { headers: headers });
}
// The reply can start with a thinking block — read only the text blocks
function aiText(resp) {
  var c = (resp && resp.data && resp.data.content) || [];
  return c.filter(function(b) { return b.type === "text"; }).map(function(b) { return b.text; }).join("").trim();
}
// Plain reason for the owner (model retired, no credit, bad key…)
function aiErrorText(e) {
  var d = e && e.response && e.response.data && e.response.data.error;
  var msg = (d && d.message) || (e && e.message) || "unknown error";
  var st = e && e.response && e.response.status;
  if (/credit balance/i.test(msg)) return "AI credit ran out — top up at console.anthropic.com → Billing";
  if (st === 401 || (d && d.type === "authentication_error")) return "AI key is wrong or expired (ANTHROPIC_API_KEY on Railway)";
  if (st === 404 || (d && d.type === "not_found_error")) return "AI model " + SLIP_MODEL + " is not available (retired?) — set SLIP_MODEL on Railway";
  if (st === 429 || st === 529 || (st && st >= 500)) return "AI service busy — try again in a minute";
  return "AI error: " + msg;
}

// ── Claude: detect image type ──────────────────────────────────────────────
async function detectImageType(imageBase64) {
  try {
    const resp = await aiPost({
        max_tokens: 1000,
        messages: [{
          role: "user",
          content: [
            { type: "image", source: { type: "base64", media_type: sniffMediaType(imageBase64), data: imageBase64 } },
            { type: "text", text: "Look at this image carefully and decide if it is a bank transfer confirmation slip or a bill/invoice.\n\nIt is a SLIP if it shows ANY of these:\n- 'Transfer Completed' or 'Transfer Successful'\n- 'โอนเงินสำเร็จ' or 'รายการสำเร็จ'\n- 'Transaction No' or 'Reference No' or 'เลขที่รายการ'\n- Sender account AND receiver account with bank names\n- FROM and TO with account numbers\n- Banks: SCB, KBank, KBIZ, GSB, Krungthai, Bangkok Bank, Krungsri, TMB, TTB, PromptPay\n\nIt is a BILL if it shows ANY of these:\n- QR code for payment (even if it shows an amount or bank account number)\n- Invoice or receipt with list of products/services\n- 'Please pay' or 'Amount due' or 'ยอดที่ต้องชำระ'\n- Bill with company name and itemized costs\n- Bank account number for receiving payment (but NO transfer confirmation)\n\nKEY RULE: A QR code or bank account number shown on a bill is NOT a slip. A slip must show transfer confirmation that money has already been sent.\n\nKEY RULE 2: If the image shows NO sender (no From bank/account) and no transfer-success wording, it is a BILL — even when it shows a recipient name and an amount.\n\nReturn ONLY one word: SLIP, BILL, or UNKNOWN" }
          ]
        }]
      });
    const result = aiText(resp).toUpperCase();
    console.log("Image type:", result);
    if (result.indexOf("SLIP") !== -1) return "SLIP";
    if (result.indexOf("BILL") !== -1) return "BILL";
    return "UNKNOWN";
  } catch (e) {
    console.error("Detect error:", e.message, e.response ? JSON.stringify(e.response.data) : "");
    lastAiError = aiErrorText(e);
    return "UNKNOWN";
  }
}

// ── Claude: read slip details ──────────────────────────────────────────────
async function readSlip(imageBase64, caption) {
  try {
    const resp = await aiPost({
        max_tokens: 4000,
        messages: [{
          role: "user",
          content: [
            { type: "image", source: { type: "base64", media_type: sniffMediaType(imageBase64), data: imageBase64 } },
            { type: "text", text: "You are an expert Thai bank payment slip reader. Extract ALL details carefully.\n\nToday is " + format(new Date(), "yyyy-MM-dd") + " — slips are almost always from the last few weeks.\n\nDate formats:\n- DD/MM/YYYY or DD/MM/YY\n- DD MMM YYYY (e.g. 08 พ.ค. 2568)\n- Buddhist year (พ.ศ.) subtract 543 to get AD. 2568=2025, 2569=2026\n- 2-digit years: with an ENGLISH month (e.g. \"28 Oct 26\") the year is AD 20YY → 2026. With a THAI month (e.g. \"28 ต.ค. 69\") it is พ.ศ. 25YY → 2569 → 2026.\n- Time: HH:MM or HH:MM:SS\n\nAccounts: the slip shows FROM (sender = us) and TO (recipient). account_from / account_to = the last 4 DIGITS shown for that account (e.g. xxx-x-x8464-x → 8464). Read each digit carefully (6 vs 8, 3 vs 8, 1 vs 7). Use the digits only (XXX-XXX009-4 → 0094).\n\nNames: copy names EXACTLY as printed, letter by letter, including Thai tone marks and ์ (e.g. เช้นจ์ซี is not เซนซี). NEVER output a name that does not appear on this document — use null if unreadable.\n\nSCB \"ใบแจ้งการชำระเงิน / Payment Advice\" (bulk / payroll transfer): the recipient is \"ชื่อบัญชี / Account Name\" with \"เลขที่บัญชี/พร้อมเพย์\" in the upper block (NOT the bank name, NOT the sender); the sender is the \"Sender Details / รายละเอียดผู้จ่ายเงิน\" box; date = Transaction Date; amount = Grand Total Amount; purpose = \"Customer Transaction Reference / ข้อมูลอ้างอิงรายการ\"; reference_number = Customer Batch Reference.\nBill Payment slips: the TO side has no bank — bank_to = null, put the Biller ID in biller_id.\n\nBanks: SCB, Krungthai (KTB), Bangkok Bank (BBL), Kasikorn (KBank), Krungsri (BAY), TMB, GSB, PromptPay.\nUser note: \"" + (caption || "") + "\"\nOwner's past category choices (match this style): " + JSON.stringify(categoryExamples(15, false)) + "\n\nReturn ONLY valid JSON:\n{\n  \"bank_from\": \"bank name or null\",\n  \"account_from\": \"last 4 digits or null\",\n  \"bank_to\": \"bank name or null\",\n  \"account_to\": \"last 4 digits or null\",\n  \"sender_name\": \"FROM / sender account name or null\",\n  \"recipient_name\": \"TO name exactly as printed, or null\",\n  \"biller_id\": \"Biller ID digits or null\",\n  \"amount\": 0.00,\n  \"transaction_date\": \"YYYY-MM-DD or null\",\n  \"transaction_time\": \"HH:MM or null\",\n  \"reference_number\": \"ref or null\",\n  \"purpose\": \"use user note if given, else the slip memo or what is paid to the TO/recipient — never describe it as a payment to the FROM/sender name\",\n  \"category\": \"exactly one string from this list that best fits the payment, or null: " + JSON.stringify(loadCategories()) + "\",\n  \"slip_type\": \"mobile_banking or internet_banking or prompt_pay\"\n}" }
          ]
        }]
      });
    const raw = aiText(resp);
    console.log("Claude slip:", raw);
    var parsed = safeJson(raw);
    lastAiError = parsed ? null : (resp.data.stop_reason === "refusal" ? "AI declined to read this picture" : "AI could not read this picture as a slip");
    return parsed;
  } catch (e) {
    console.error("Claude slip error:", e.message, e.response ? JSON.stringify(e.response.data) : "");
    lastAiError = aiErrorText(e);
    return null;
  }
}

// ── Claude: read bill amount only ──────────────────────────────────────────
async function readBillAmount(imageBase64) {
  try {
    const resp = await aiPost({
        max_tokens: 1000,
        messages: [{
          role: "user",
          content: [
            { type: "image", source: { type: "base64", media_type: sniffMediaType(imageBase64), data: imageBase64 } },
            { type: "text", text: "Look at this bill or invoice image. Find the TOTAL amount to pay.\nReturn ONLY a JSON object, nothing else:\n{\"amount\": 0.00}\nAmount must be a number. No commas. If you cannot find an amount return {\"amount\": null}" }
          ]
        }]
      });
    const raw = aiText(resp);
    const parsed = safeJson(raw);
    if (!parsed) { console.error("Bill amount: no JSON in reply:", raw.slice(0,80)); return null; }
    return (parsed.amount === 0 || parsed.amount) ? parsed.amount : null;
  } catch (e) {
    console.error("Bill amount error:", e.message, e.response ? JSON.stringify(e.response.data) : "");
    return null;
  }
}

async function getImage(client, messageId) {
  const stream = await client.getMessageContent(messageId);
  const parts = [];
  for await (const chunk of stream) parts.push(chunk);
  return Buffer.concat(parts);
}

// ── Create records ─────────────────────────────────────────────────────────
// ── Date sanity: a slip dated far from its upload time almost always has a misread year ──
var DATE_PAST_DAYS = 183, DATE_FUTURE_DAYS = 7;
function dateLooksWrong(dateStr, refMs) {
  var t = Date.parse(dateStr || "");
  if (isNaN(t)) return false;
  return t > refMs + DATE_FUTURE_DAYS * 86400000 || t < refMs - DATE_PAST_DAYS * 86400000;
}
// Same day/month, year moved to the one closest to the upload time (null if nothing fits)
function suggestYearFix(dateStr, refMs) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr || "");
  if (!m) return null;
  var refY = new Date(refMs).getUTCFullYear();
  var best = null;
  [refY - 1, refY, refY + 1].forEach(function(y) {
    var cand = y + "-" + m[2] + "-" + m[3];
    if (cand === dateStr || dateLooksWrong(cand, refMs)) return;
    var d = Math.abs(Date.parse(cand) - refMs);
    if (!best || d < best.d) best = { date: cand, d: d };
  });
  return best ? best.date : null;
}
function suspectDates(list) {
  return list.filter(function(p) {
    return p.transaction_date && !p.date_ok && dateLooksWrong(p.transaction_date, Date.parse(p.savedAt || "") || Date.now());
  }).map(function(p) {
    return { id: p.id, display_id: showId(p), date: p.transaction_date, savedAt: p.savedAt || null, suggested: suggestYearFix(p.transaction_date, Date.parse(p.savedAt || "") || Date.now()) };
  });
}

function createSlipRecord(buf, data, source, lineMsgId) {
  if (data && dateLooksWrong(data.transaction_date, Date.now())) {
    var fixed = suggestYearFix(data.transaction_date, Date.now());
    if (fixed) {
      console.log("Year auto-fixed:", data.transaction_date, "→", fixed);
      data.date_autofixed_from = data.transaction_date;
      data.transaction_date = fixed;
    }
  }
  if (data && data.category) {
    var catsV = loadCategories();
    if (catsV.indexOf(data.category) === -1) data.category = null;
  }
  if (data && (data.recipient_name || data.biller_id)) {
    var cn = correctedName(data);
    if (cn && cn !== data.recipient_name) {
      console.log("Name memory:", data.recipient_name, "→", cn);
      data.recipient_read = data.recipient_name;
      data.recipient_name = cn;
    }
  }
  if (data) autoCategory(data); // keyword rule → your past choice for this recipient → the AI guess
  var fname = "slip_" + Date.now() + ".jpg";
  fs.writeFileSync(path.join(SLIPS_DIR, fname), buf);
  var list = loadPayments();
  var rec = Object.assign({
    id: nextNumericId(),
    display_id: nextDisplayId(data.transaction_date),
    imageFile: fname,
    billFile: null,
    savedAt: new Date().toISOString(),
    source: source,
    line_msg_ids: lineMsgId ? [lineMsgId] : []
  }, data);
  list.push(rec);
  savePayments(list);
  var reg = loadAccounts();
  if (registerFromAccount(reg, rec)) saveAccounts(reg);
  setImmediate(function() {
    flagInternalCandidates([rec.id], false).catch(function(e) { console.error("internal flag error:", e.message); });
  });
  return rec;
}

function createInboxItem(buf, type, billAmount, source) {
  var fname = "img_" + Date.now() + "_" + Math.floor(Math.random()*1000) + ".jpg";
  fs.writeFileSync(path.join(BILLS_DIR, fname), buf);
  var inbox = loadInbox();
  var item = {
    id: "ib" + Date.now() + Math.floor(Math.random()*1000),
    file: fname,
    type: type || "unknown",      // "bill" | "unknown"
    billAmount: (billAmount === 0 || billAmount) ? billAmount : null,
    uploadedAt: new Date().toISOString(),
    source: source
  };
  inbox.push(item);
  saveInbox(inbox);
  return item;
}

function slipReply(rec) {
  var amt = rec.amount ? "฿" + Number(rec.amount).toLocaleString("th-TH", { minimumFractionDigits: 2 }) : "?";
  var reg = loadAccounts();
  var c = classify(rec, reg);
  var lines = [
    "✅ #" + showId(rec) + "  " + (rec.bank_from || "?") + "  " + amt,
    "→ " + (rec.recipient_name || rec.bank_to || "?") + (rec.purpose ? "  (" + rec.purpose + ")" : "") + (rec.category ? "  🏷" + rec.category.split("/")[0] : "")
  ];
  if (c.kind === "internal") lines.push("🔁 โอนภายใน — ไม่นับเป็นค่าใช้จ่าย");
  if (c.kind === "petty_cash") lines.push("💵 เงินสดย่อย → " + (c.toBranch || "?"));
  if (c.from && !c.from.branch && c.from.firstSeenSlip === rec.id) {
    var sim = similarAccount(reg, c.from);
    lines.push(sim
      ? "🆕 " + c.from.bank + " ****" + c.from.last4 + " — หรืออ่านผิดจาก ****" + sim.last4 + "? ถ้าผิด แก้เลขบัญชีใน /app (Edit)"
      : "🆕 บัญชีใหม่ " + c.from.bank + " ****" + c.from.last4 + " — ตั้งสาขาที่ /app → Report");
  }
  var allR = loadPayments();
  var dup = duplicateOf(rec, allR);
  if (dup) lines.push("⚠️ อาจซ้ำกับ #" + showId(dup) + " (" + (dup.transaction_date || "") + " " + baht(dup.amount) + ") — เช็กใน /app → Report");
  var simTo = similarToAccount(rec, allR);
  if (simTo) lines.push("⚠️ บัญชีปลายทาง ****" + String(rec.account_to).replace(/\D/g, "").slice(-4) + " — เคยโอนให้ผู้รับนี้ที่ ****" + simTo + " อ่านผิด?");
  if (recipientLooksLikeSender(rec, reg)) lines.push("⚠️ ผู้รับไม่ชัด (อ่านได้ชื่อเดียวกับผู้โอน) — แก้ชื่อผู้รับใน /app");
  if (rec.recipient_read) lines.push("✏️ ชื่อผู้รับแก้ตามที่เคยแก้ไว้: " + rec.recipient_read + " → " + rec.recipient_name);
  if (rec.date_autofixed_from) lines.push("📅 ปีบนสลิปอ่านได้ " + rec.date_autofixed_from + " → แก้เป็น " + rec.transaction_date + " (เช็กได้ใน /app)");
  lines.push("📎 Match bills at " + BASE_URL + "/app");
  return lines.join("\n");
}

// ── Excel helpers ──────────────────────────────────────────────────────────
function styleHdr(row, color) {
  row.eachCell(function(c) {
    c.font = { bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: color || "FF1565C0" } };
    c.alignment = { horizontal: "center", vertical: "middle" };
  });
  row.height = 22;
}
function normalizeBank(b) {
  var s = (b || "Unknown").trim();
  var l = s.toLowerCase();
  if (/kasikorn|kbank|kbiz|กสิกร/.test(l)) return "KBank";
  if (/government\s*savings|gsb|ออมสิน/.test(l)) return "GSB";
  if (/ayudhya|krungsri|(^|[^a-z])bay([^a-z]|$)|กรุงศรี/.test(l)) return "Krungsri";
  if (/krung\s*thai|ktb|กรุงไทย/.test(l)) return "Krungthai";
  if (/bangkok\s*bank|bbl|กรุงเทพ/.test(l)) return "Bangkok Bank";
  if (/siam\s*commercial|scb|ไทยพาณิชย์/.test(l)) return "SCB";
  if (/tmb|ttb|thanachart|ทหารไทย|ธนชาต/.test(l)) return "TTB";
  if (/baac|เพื่อการเกษตร/.test(l)) return "BAAC";
  if (/prompt\s*pay|พร้อมเพย์/.test(l)) return "PromptPay";
  if (/uob/.test(l)) return "UOB";
  return s;
}
function getBankColor(bank) {
  var map = { "SCB":"FF4E2E8C","Kasikorn":"FF1A8C2E","KBank":"FF1A8C2E","Krungthai":"FF009FDA","KTB":"FF009FDA","Bangkok":"FF0050A0","BBL":"FF0050A0","Krungsri":"FFD4A017","BAY":"FFD4A017","GSB":"FF8B0000","TMB":"FF0056A6","TTB":"FF0056A6","BAAC":"FF0B7A3B","UOB":"FF003087","PromptPay":"FF2D7DD2" };
  var found = Object.keys(map).find(function(k) { return (bank||"").toLowerCase().indexOf(k.toLowerCase()) !== -1; });
  return found ? map[found] : "FF1565C0";
}

// ── Accounts registry: which bank account belongs to which branch ─────────
// accounts.json = { branches: [name], aliases: [our company names], accounts: [{bank,last4,alt[],branch,type,label,firstSeenSlip}] }
// Branch / internal status is worked out at report time from this registry, so editing it re-classifies past months too.
var ACCT_TYPES = ["company", "petty_cash", "personal", "external"];
var PETTY_CAT = "เงินสดย่อย/Petty cash";
var NO_BRANCH = "❓ ยังไม่ระบุสาขา";

function loadJsonFile(f, def) {
  try {
    if (!fs.existsSync(f)) return def;
    return JSON.parse(fs.readFileSync(f, "utf8"));
  } catch (e) { console.error("Read " + path.basename(f) + ":", e.message); return def; }
}
function loadAccounts() {
  var a = loadJsonFile(ACCTS_FILE, null) || {};
  return {
    branches: Array.isArray(a.branches) ? a.branches : [],
    aliases: Array.isArray(a.aliases) ? a.aliases : [],
    accounts: Array.isArray(a.accounts) ? a.accounts : [],
    salesRouting: a.salesRouting && typeof a.salesRouting === "object" ? a.salesRouting : undefined
  };
}
function saveAccounts(a) { fs.writeFileSync(ACCTS_FILE, JSON.stringify(a, null, 2)); }
function loadSettings() { return loadJsonFile(SETTINGS_FILE, null) || {}; }
function saveSettings(s) { fs.writeFileSync(SETTINGS_FILE, JSON.stringify(s, null, 2)); }

function last4(acct) {
  var d = String(acct || "").replace(/\D/g, "");
  return d.length >= 3 ? d.slice(-4) : null;
}
// Banks show different slices of one number (168-3-58464-5 → "8464" on slips, "X4645" / "X584645" on statements);
// with the full number saved, any 4+ digit slice of it matches
function findAccount(reg, bank, acct) {
  var l = last4(acct);
  if (!l) return null;
  var nb = normalizeBank(bank);
  var digits = String(acct || "").replace(/\D/g, "");
  return reg.accounts.find(function(a) { return a.bank === nb && (a.last4 === l || (a.alt || []).indexOf(l) !== -1); }) ||
    (digits.length >= 4 ? reg.accounts.find(function(a) { return a.bank === nb && a.full && a.full.indexOf(digits) !== -1; }) : null) || null;
}
// Paying (from) accounts are discovered automatically from slips
function registerFromAccount(reg, p) {
  if (!last4(p.account_from) || findAccount(reg, p.bank_from, p.account_from)) return false;
  reg.accounts.push({ bank: normalizeBank(p.bank_from), last4: last4(p.account_from), alt: [], branch: null, type: "company", label: "", firstSeenSlip: p.id, firstSeenAt: new Date().toISOString() });
  return true;
}
// Same bank, same length, exactly one digit different → probably a misread (6284 vs 8284)
function similarAccount(reg, acct) {
  return reg.accounts.find(function(a) {
    if (a === acct || a.bank !== acct.bank || a.last4.length !== acct.last4.length || a.type === "external") return false;
    var diff = 0;
    for (var i = 0; i < a.last4.length; i++) if (a.last4[i] !== acct.last4[i]) diff++;
    return diff === 1;
  }) || null;
}
function syncAccounts() {
  var reg = loadAccounts();
  var added = 0;
  loadPayments().forEach(function(p) { if (registerFromAccount(reg, p)) added++; });
  if (added) saveAccounts(reg);
  return reg;
}

// Split amounts across branches; whatever is not split stays with the home branch
function allocate(amount, home, split) {
  var out = {}, used = 0;
  (Array.isArray(split) ? split : []).forEach(function(s) {
    var a = Number(s.amount) || 0;
    if (!s.branch || a <= 0) return;
    out[s.branch] = (out[s.branch] || 0) + a;
    used += a;
  });
  var rest = Math.round((amount - used) * 100) / 100;
  if (rest > 0.009) out[home] = (out[home] || 0) + rest;
  return Object.keys(out).map(function(k) { return { branch: k, amount: Math.round(out[k] * 100) / 100 }; });
}

// kind: "expense" | "internal" (not counted) | "petty_cash" (counted as expense of the petty-cash branch)
function classify(p, reg) {
  var from = findAccount(reg, p.bank_from, p.account_from);
  var to = findAccount(reg, p.bank_to, p.account_to);
  if (from && from.type === "external") from = null;
  if (to && to.type === "external") to = null;
  if (to && to.type === "personal") to = null; // paying a person (salary / reimbursement) is a real expense
  var kind = "expense", via = null;
  if (p.internal === true) { kind = "internal"; via = "manual"; }
  else if (to && to.type === "petty_cash") { kind = "petty_cash"; via = "account"; }
  else if (p.internal === false) { kind = "expense"; via = "manual"; }
  else if (to) { kind = "internal"; via = "account"; }
  var fromBranch = (from && from.branch) || null;
  var toBranch = (to && to.branch) || null;
  var amount = Number(p.amount) || 0;
  var home = (kind === "petty_cash" ? toBranch : fromBranch) || NO_BRANCH;
  return {
    kind: kind, via: via, from: from, to: to, fromBranch: fromBranch, toBranch: toBranch,
    category: p.category || (kind === "petty_cash" ? PETTY_CAT : null),
    alloc: kind === "internal" ? [] : allocate(amount, home, p.split),
    pending: kind === "expense" && p.internal == null && p.internal_suggest === "pending",
    needsBill: kind === "expense"
  };
}

// Internal transfer B→A that is a share of an expense A paid (e.g. 50,000 of a 100,000 ad bill)
var NICE_RATIOS = [1, 0.5, 1/3, 2/3, 0.25, 0.75, 0.2, 0.4, 0.6, 0.8];
function linkSuggestions(t, all, reg) {
  var ct = classify(t, reg);
  if (ct.kind !== "internal" || t.linked_to || !t.transaction_date) return [];
  if (!ct.fromBranch || !ct.toBranch || ct.fromBranch === ct.toBranch) return [];
  var ta = Number(t.amount) || 0;
  if (!ta) return [];
  var td = parseISO(t.transaction_date).getTime();
  var out = [];
  all.forEach(function(e) {
    if (e.id === t.id || !e.transaction_date) return;
    if ((t.link_dismissed || []).indexOf(e.id) !== -1) return;
    var ce = classify(e, reg);
    if (ce.kind !== "expense" || ce.fromBranch !== ct.toBranch) return;
    var ea = Number(e.amount) || 0;
    if (ea < ta - 1) return;
    var days = Math.abs(parseISO(e.transaction_date).getTime() - td) / 86400000;
    if (days > 30) return;
    var r = ta / ea;
    var off = NICE_RATIOS.reduce(function(b, n) { return Math.min(b, Math.abs(r - n)); }, 1);
    if (off > 0.005) return;
    out.push({ id: e.id, display_id: showId(e), amount: ea, date: e.transaction_date, purpose: e.purpose || "", recipient: e.recipient_name || "", pct: Math.round(r * 1000) / 10, score: days + off * 1000 });
  });
  return out.sort(function(a, b) { return a.score - b.score; }).slice(0, 3);
}

// ── Our-company name matching (aliases) → "is this an internal transfer?" suggestions ──
function normName(s) {
  return String(s || "").toLowerCase()
    .replace(/บริษัท|บจก\.?|จำกัด|\(มหาชน\)|มหาชน|หจก\.?|ห้างหุ้นส่วน/g, "")
    .replace(/\b(company|limited|co|ltd|inc|plc|public)\b\.?/g, "")
    .replace(/[^a-z0-9฀-๿]/g, "");
}
function nameMatchesAlias(name, aliases) {
  var n = normName(name);
  if (n.length < 3) return false;
  return aliases.some(function(a) {
    var x = normName(a);
    if (x.length < 3) return false;
    return n.indexOf(x) !== -1 || (n.length >= 4 && x.indexOf(n) !== -1);
  });
}
async function aiOurNames(names, aliases) {
  var found = [];
  for (var off = 0; off < names.length; off += 80) {
    var chunk = names.slice(off, off + 80);
    var resp = await aiPost({ max_tokens: 8000, messages: [{ role: "user", content:
        "Our company group's names (Thai/English, any of our legal entities or branches): " + JSON.stringify(aliases) +
        "\nBelow are recipient names read from bank transfer slips. Which ones are OUR OWN company (same entity — Thai/English versions, abbreviations, or names cut off on the slip count)? Employees, people and outside vendors are NOT ours." +
        "\nNames: " + JSON.stringify(chunk) +
        "\nReturn ONLY a JSON array of the matching names copied exactly as given, or [] if none." }] });
    var arr = safeJson(aiText(resp));
    if (Array.isArray(arr)) arr.forEach(function(n) { if (chunk.indexOf(n) !== -1) found.push(n); });
  }
  return found;
}
// Marks slips as internal_suggest "pending" (asks the owner) — never changes amounts or the internal flag itself.
// force = re-check slips already checked (used by the back-scan after aliases change)
async function flagInternalCandidates(ids, force) {
  var reg = loadAccounts();
  if (!reg.aliases.length) return { checked: 0, flagged: 0 };
  var idSet = {};
  ids.forEach(function(id) { idSet[String(id)] = true; });
  var targets = loadPayments().filter(function(p) {
    if (!idSet[String(p.id)] || !p.recipient_name || p.internal != null) return false;
    if (p.internal_suggest === "pending") return false;
    if (p.internal_suggest && !force) return false;
    return classify(p, reg).kind === "expense";
  });
  if (!targets.length) return { checked: 0, flagged: 0 };
  var ours = {};
  var unsure = [];
  targets.forEach(function(p) {
    if (nameMatchesAlias(p.recipient_name, reg.aliases)) ours[p.recipient_name] = true;
    else if (unsure.indexOf(p.recipient_name) === -1) unsure.push(p.recipient_name);
  });
  if (unsure.length && ANTHROPIC_KEY) {
    (await aiOurNames(unsure, reg.aliases)).forEach(function(n) { ours[n] = true; });
  }
  var flagged = 0;
  var fresh = loadPayments();
  targets.forEach(function(t) {
    var i = fresh.findIndex(function(p) { return p.id === t.id; });
    if (i === -1 || fresh[i].internal != null) return;
    fresh[i].internal_suggest = ours[t.recipient_name] ? "pending" : "no";
    if (ours[t.recipient_name]) flagged++;
  });
  savePayments(fresh);
  return { checked: targets.length, flagged: flagged };
}

// ── Bank statements: import, balance check, match with slips ──────────────
// The statement is the bank's own record; slips and bills are the evidence attached to it.
// statements.json = { files: {key: info}, lines: [line], drive: {fileId: modifiedTime} }
const STMT_FILE = path.join(DATA_DIR, "statements.json");
const STMT_DIR = path.join(DATA_DIR, "statements"); // original files, kept for audit
const PAYROLL_DIR = path.join(DATA_DIR, "payroll");
function loadStatements() {
  var d = loadJsonFile(STMT_FILE, null) || {};
  if (!d.files) d.files = {};
  if (!Array.isArray(d.lines)) d.lines = [];
  if (!d.drive) d.drive = {};
  return d;
}
function saveStatements(d) { fs.writeFileSync(STMT_FILE, JSON.stringify(d)); }
function round2(n) { return Math.round(n * 100) / 100; }
function sha(s) { return crypto.createHash("sha1").update(s).digest("hex"); }

// RFC-4180 CSV (quoted fields may contain commas and new lines)
function parseCsv(text) {
  var rows = [], row = [], cell = "", q = false;
  for (var i = 0; i < text.length; i++) {
    var ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
      else cell += ch;
    } else if (ch === '"') q = true;
    else if (ch === ",") { row.push(cell); cell = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += ch;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows;
}
// UTF-8, or Thai Windows-874 when the bytes are not valid UTF-8
function decodeText(buf) {
  var t = buf.toString("utf8");
  if (t.indexOf("�") !== -1) { try { t = new TextDecoder("windows-874").decode(buf); } catch (e) {} }
  return t.replace(/^﻿/, "");
}
function toNum(v) {
  var s = String(v == null ? "" : v).replace(/[,\s"]/g, "");
  if (!s) return null;
  var neg = /^\(.*\)$/.test(s);
  var n = Number(s.replace(/[()]/g, ""));
  return isNaN(n) ? null : (neg ? -n : n);
}
function dmyToIso(d) { var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(d || "").trim()); return m ? m[3] + "-" + m[2] + "-" + m[1] : null; }

function detectFileKind(text) {
  var first = text.split(/\r?\n/)[0] || "";
  if (/K-DEPOSIT STATEMENT/i.test(text.slice(0, 600))) return "kbank_csv";
  if (/^Account Number,Account Name,Account Type/i.test(first)) return "scb_csv";
  if (/(^|,)Branch(,|$)/i.test(first) && /NET PAY/i.test(first)) return "payroll_csv";
  return null;
}

// "โอนไป SCB X6710 บริษัท …", "รับโอนจาก KBANK x4645 …", "PromptPay to x2484 MR …", "เพื่อชำระ Ref X5042 บจก. บัตรกรุงศรีอยุธยา"
function parseCounterparty(desc, ownBank) {
  var d = String(desc || "").replace(/\+\+\s*$/, "").trim();
  var bill = /เพื่อชำระ\s+(?:([A-Z]{2,6})\s+)?Ref\s+\S+\s+(.*)$/i.exec(d);
  if (bill) return { bank: null, digits: null, name: bill[2].trim(), bill: true };
  var m = /(?:^|\s)(?:([A-Z]{2,6})\s+)?[xX](\d{3,})\s*(.*)$/.exec(d);
  if (!m) return { bank: null, digits: null, name: d };
  var bank = m[1] && !/^(TO|REF)$/i.test(m[1]) ? normalizeBank(m[1]) : null;
  if (/พร้อมเพย์|promptpay/i.test(d)) bank = "PromptPay";
  return { bank: bank || ownBank, digits: m[2], name: (m[3] || "").replace(/\+\+$/, "").trim() };
}

function parseKBankCsv(text) {
  var rows = parseCsv(text), acct = null, period = null, opening = null, lines = [];
  rows.forEach(function(r) {
    var c = r.map(function(x) { return String(x || "").trim(); });
    var i = c.indexOf("เลขที่บัญชีเงินฝาก");
    if (i !== -1) acct = c.slice(i + 1).find(function(x) { return /\d{3}-\d/.test(x); }) || acct;
    i = c.indexOf("รอบระหว่างวันที่");
    if (i !== -1) period = c.slice(i + 1).find(function(x) { return /\d{2}\/\d{2}\/\d{4}/.test(x); }) || period;
    var dm = /^(\d{2})-(\d{2})-(\d{2})$/.exec(c[1] || "");
    if (!dm) return;
    if (c[3] === "ยอดยกมา") { opening = toNum(c[8]); return; }
    lines.push({ date: "20" + dm[3] + "-" + dm[2] + "-" + dm[1], time: c[2] || "", type: c[3], out: toNum(c[4]), in: toNum(c[6]), balance: toNum(c[8]), channel: c[10] || "", desc: c[12] || "" });
  });
  var pm = /(\d{2}\/\d{2}\/\d{4})\s*-\s*(\d{2}\/\d{2}\/\d{4})/.exec(period || "");
  return { bank: "KBank", full: String(acct || "").replace(/\D/g, ""), period: pm ? { from: dmyToIso(pm[1]), to: dmyToIso(pm[2]) } : null, opening: opening, lines: lines };
}

function parseScbCsv(text) {
  var rows = parseCsv(text), lines = [], full = null;
  rows.slice(1).forEach(function(r) {
    if (r.length < 14 || !dmyToIso(r[5])) return;
    full = full || String(r[0]).replace(/\D/g, "");
    lines.push({ date: dmyToIso(r[5]), time: String(r[6] || "").trim(), type: String(r[8] || "").trim(), out: toNum(r[11]), in: toNum(r[12]), balance: toNum(r[13]), channel: String(r[9] || "").trim(), desc: String(r[14] || "").trim() });
  });
  if (!lines.length) return { bank: "SCB", full: full, period: null, opening: null, lines: [] };
  var f = lines[0];
  var opening = round2(f.balance + (f.out || 0) - (f.in || 0)); // export has no opening row
  return { bank: "SCB", full: full, period: { from: lines[0].date, to: lines[lines.length - 1].date }, opening: opening, lines: lines };
}

// every running balance must follow from the previous one — catches a bad file before it is trusted
function checkBalances(opening, lines) {
  if (opening === null || opening === undefined) return { ok: false, error: "no opening balance found" };
  var bal = opening;
  for (var i = 0; i < lines.length; i++) {
    bal = round2(bal - (lines[i].out || 0) + (lines[i].in || 0));
    if (lines[i].balance !== null && Math.abs(bal - lines[i].balance) > 0.005) {
      return { ok: false, error: "balance does not add up at line " + (i + 1) + " (" + lines[i].date + " " + lines[i].time + "): expected " + bal.toFixed(2) + ", file says " + lines[i].balance.toFixed(2) };
    }
  }
  return { ok: true, closing: bal };
}

// find (or add) the registry entry for a statement's account; remembers the full number
function accountForStatement(reg, bank, full) {
  var a = reg.accounts.find(function(x) { return x.bank === bank && x.full === full; }) ||
    reg.accounts.find(function(x) { return x.bank === bank && !x.full && [x.last4].concat(x.alt || []).some(function(l) { return l && full.indexOf(l) !== -1; }); });
  if (a) { a.full = full; return a; }
  a = { bank: bank, last4: full.slice(-4), alt: [], full: full, branch: null, type: "company", label: "", firstSeenSlip: null, firstSeenAt: new Date().toISOString() };
  reg.accounts.push(a);
  return a;
}
function acctLabelOf(a) { return a ? a.bank + " ****" + a.last4 + (a.label ? " " + a.label : "") + (a.branch ? " · " + a.branch : "") : "?"; }

function importStatement(text, info) {
  var kind = detectFileKind(text);
  if (kind === "payroll_csv") return importPayroll(text, info);
  if (!kind) return { ok: false, skipped: true, error: "not a bank statement this app can read (KBank CSV, SCB CSV, payroll CSV)" };
  var P = kind === "kbank_csv" ? parseKBankCsv(text) : parseScbCsv(text);
  // SCB exports carry no date range: an account with few payments (e.g. payroll only) would look like "part of the month".
  // When every line is in the month of its folder (1026) or the month chosen for the upload, the file covers that month.
  var hint = info.folderMonth || info.month;
  if (kind === "scb_csv" && hint && P.lines.length && P.lines.every(function(l) { return l.date.slice(0, 7) === hint; })) {
    P.period = { from: hint + "-01", to: hint + "-" + String(new Date(+hint.slice(0, 4), +hint.slice(5), 0).getDate()).padStart(2, "0") };
  }
  return saveParsedStatement(P, kind, info, text, "csv");
}

// store a parsed statement (CSV or PDF): balance chain checked, lines merged, original kept
function saveParsedStatement(P, kind, info, original, ext) {
  if (!P.full || P.full.length < 8) return { ok: false, error: "account number not found in file" };
  if (!P.lines.length) return { ok: false, error: "no transactions in file" };
  var bc = checkBalances(P.opening, P.lines);
  if (!bc.ok) return { ok: false, error: bc.error };
  if (typeof P.closing === "number" && Math.abs(P.closing - bc.closing) > 0.005) return { ok: false, error: "closing balance " + P.closing.toFixed(2) + " ≠ " + bc.closing.toFixed(2) + " from the lines" };
  var reg = loadAccounts();
  var acct = accountForStatement(reg, P.bank, P.full);
  saveAccounts(reg);
  var st = loadStatements();
  var key = sha(P.bank + P.full + P.period.from + P.period.to).slice(0, 16);
  // keep your earlier decisions on lines that come back in a re-import
  var old = {};
  st.lines.forEach(function(l) { old[l.id] = l; });
  st.lines = st.lines.filter(function(l) { return l.file !== key; });
  var have = {};
  st.lines.forEach(function(l) { have[l.id] = true; });
  var added = 0;
  P.lines.forEach(function(l) {
    var id = sha([P.full, l.date, l.time, l.out, l.in, l.balance].join("|")).slice(0, 12);
    if (have[id]) return; // same line already imported from an overlapping export
    var cp = l.counterparty || parseCounterparty(l.desc, P.bank);
    var rec = Object.assign({}, l, { id: id, file: key, bank: P.bank, account: P.full, counterparty: cp });
    if (old[id]) ["slipId", "resolved"].forEach(function(f) { if (old[id][f] !== undefined) rec[f] = old[id][f]; });
    st.lines.push(rec);
    have[id] = true;
    added++;
  });
  st.lines.sort(function(a, b) { return (a.date + a.time).localeCompare(b.date + b.time); });
  st.files[key] = { key: key, name: info.name || "", source: info.source || "upload", driveId: info.driveId || null, bank: P.bank, account: P.full,
    period: P.period, opening: P.opening, closing: bc.closing, count: P.lines.length, importedAt: new Date().toISOString() };
  saveStatements(st);
  try {
    if (!fs.existsSync(STMT_DIR)) fs.mkdirSync(STMT_DIR, { recursive: true });
    fs.writeFileSync(path.join(STMT_DIR, key + "." + ext), original);
  } catch (e) { console.error("statement copy:", e.message); }
  return { ok: true, kind: kind, account: acctLabelOf(acct), period: P.period, lines: P.lines.length, added: added, closing: bc.closing };
}

// ── PDF statements (Krungsri, GSB …): Claude reads the PDF into rows, then the balance chain must add up ──
var PDF_MODEL = "claude-opus-5-5";
var PDF_KINDS = { card_sale: "รับเงินจากการขาย (บัตร)", cash_deposit: "ฝากเงินสดจากการขาย", transfer_in: "รับโอน", transfer_out: "โอนเงิน", bill_payment: "ชำระเงิน", fee: "ค่าธรรมเนียม", other: "อื่นๆ" };
var NS = { type: ["string", "null"] }, NN = { type: ["number", "null"] };
var PDF_SCHEMA = {
  type: "object", additionalProperties: false,
  required: ["is_statement", "bank", "account_number", "period_from", "period_to", "opening_balance", "closing_balance", "lines"],
  properties: {
    is_statement: { type: "boolean" }, bank: NS, account_number: NS, period_from: NS, period_to: NS, opening_balance: NN, closing_balance: NN,
    lines: { type: "array", items: { type: "object", additionalProperties: false,
      required: ["date", "time", "withdrawal", "deposit", "balance", "kind", "description", "counterparty_bank", "counterparty_account", "counterparty_name"],
      properties: { date: { type: "string" }, time: NS, withdrawal: NN, deposit: NN, balance: NN, kind: { type: "string", enum: Object.keys(PDF_KINDS) },
        description: { type: "string" }, counterparty_bank: NS, counterparty_account: NS, counterparty_name: NS } } }
  }
};
var PDF_PROMPT = "This PDF should be a Thai bank account statement (e.g. Krungsri, GSB / ออมสิน). Read it into JSON.\n" +
  "- is_statement: false if it is not an account statement (e.g. a payroll debit advice, a payment slip, a receipt). Then return empty lines.\n" +
  "- account_number: every digit of the account number, no dashes. bank: the bank's name.\n" +
  "- Dates as YYYY-MM-DD in the Gregorian year: Buddhist years (e.g. 2569) minus 543 → 2026. period_from / period_to: the statement's date range.\n" +
  "- opening_balance: ยอดยกมา / B/F. closing_balance: ยอดยกไป / closing balance (null if not printed).\n" +
  "- lines: EVERY transaction in the order printed, skipping the opening-balance row. withdrawal or deposit as a positive number (the other null). balance = the running balance printed on that line.\n" +
  "- Thai text extracted from these PDFs can lose vowels; use the running balance to tell money in from money out.\n" +
  "- kind: card_sale (card / ACH merchant settlement), cash_deposit (cash deposited, e.g. 'Deposit by Cash'), transfer_in, transfer_out, bill_payment, fee, other.\n" +
  "- counterparty_*: the other side when printed (bank name, account digits as shown, name), else null.\n" +
  "Copy numbers exactly as printed; never invent a line.";
async function readPdfStatement(buf, retryNote) {
  var resp = await axios.post("https://api.anthropic.com/v1/messages", {
    model: PDF_MODEL, max_tokens: 16000,
    output_config: { effort: "medium", format: { type: "json_schema", schema: PDF_SCHEMA } },
    fallbacks: "default",
    messages: [{ role: "user", content: [
      { type: "document", source: { type: "base64", media_type: "application/pdf", data: buf.toString("base64") } },
      { type: "text", text: PDF_PROMPT + (retryNote ? "\n\nYour previous reading did not add up: " + retryNote + ". Re-read every line and amount carefully." : "") }
    ] }]
  }, { headers: { "x-api-key": ANTHROPIC_KEY, "anthropic-version": "2023-06-01", "anthropic-beta": "server-side-fallback-2026-07-01", "content-type": "application/json" } });
  if (resp.data.stop_reason === "refusal") throw new Error("the AI declined to read this PDF");
  if (resp.data.stop_reason === "max_tokens") throw new Error("statement too long for one reading");
  var text = (resp.data.content || []).filter(function(b) { return b.type === "text"; }).map(function(b) { return b.text; }).join("");
  var j = safeJson(text);
  if (!j) throw new Error("the AI reply was not JSON");
  return j;
}
function pdfToParsed(j) {
  return {
    bank: normalizeBank(j.bank), full: String(j.account_number || "").replace(/\D/g, ""),
    period: j.period_from && j.period_to ? { from: j.period_from, to: j.period_to } : null,
    opening: j.opening_balance, closing: j.closing_balance,
    lines: (j.lines || []).map(function(l) {
      var bank = l.counterparty_bank ? normalizeBank(l.counterparty_bank) : null;
      var digits = String(l.counterparty_account || "").replace(/\D/g, "") || null;
      return { date: l.date, time: l.time || "", type: PDF_KINDS[l.kind] || "อื่นๆ", out: l.withdrawal || null, in: l.deposit || null, balance: l.balance,
        channel: "", desc: l.description || "", counterparty: { bank: bank, digits: digits, name: l.counterparty_name || l.description || "" } };
    })
  };
}
async function importPdfStatement(buf, info) {
  if (/payroll|เงินเดือน/i.test(info.name || "")) return { ok: false, skipped: true, error: pdfSkip(info.name) };
  if (!ANTHROPIC_KEY) return { ok: false, error: "ANTHROPIC_API_KEY is not set — needed to read PDF statements" };
  var hash = sha(buf.toString("base64"));
  var st = loadStatements();
  if (st.pdfSeen && st.pdfSeen[hash]) return Object.assign({ cached: true }, st.pdfSeen[hash]); // same file already read: no second AI call
  var j, P, r, note = null;
  for (var attempt = 0; attempt < 2; attempt++) {
    try { j = await readPdfStatement(buf, note); }
    catch (e) { return { ok: false, error: "PDF: " + (e.response && e.response.data && e.response.data.error ? e.response.data.error.message : e.message) }; }
    if (!j.is_statement) { r = { ok: false, skipped: true, error: "PDF is not an account statement (e.g. a debit advice) — not needed" }; break; }
    P = pdfToParsed(j);
    if (!P.period) {
      var hint = info.folderMonth || info.month;
      var ds = P.lines.map(function(l) { return l.date; }).sort();
      P.period = hint ? { from: hint + "-01", to: hint + "-" + String(new Date(+hint.slice(0, 4), +hint.slice(5), 0).getDate()).padStart(2, "0") } : { from: ds[0], to: ds[ds.length - 1] };
    }
    r = saveParsedStatement(P, "pdf", info, buf, "pdf");
    if (r.ok || !/balance/.test(r.error || "")) break;
    note = r.error; // one more careful reading when the numbers don't chain
  }
  if (r.ok || r.skipped) {
    st = loadStatements();
    if (!st.pdfSeen) st.pdfSeen = {};
    st.pdfSeen[hash] = { ok: r.ok, skipped: !!r.skipped, kind: r.kind, account: r.account, period: r.period, lines: r.lines, error: r.error };
    saveStatements(st);
  }
  return r;
}

// ── Matching statement lines ↔ slips ──
function lineAccount(reg, l) { return reg.accounts.find(function(a) { return a.bank === l.bank && a.full === l.account; }) || null; }
function counterpartyAccount(reg, l) {
  var cp = l.counterparty || {};
  if (!cp.digits) return null;
  var a = findAccount(reg, cp.bank || l.bank, cp.digits);
  return a && a.type !== "external" && a.type !== "personal" ? a : null;
}
function daysApart(a, b) { return Math.abs(Date.parse(a) - Date.parse(b)) / 86400000; }
function minutesOf(t) { var m = /^(\d{1,2}):(\d{2})/.exec(t || ""); return m ? +m[1] * 60 + +m[2] : null; }

// one-to-one: each money-out line gets at most one slip of the same account, amount and ±2 days
function matchLines(lines, slips, reg) {
  var used = {}, byLine = {};
  lines.forEach(function(l) {
    var sid = l.slipId || (l.resolved && l.resolved.slipId);
    if (sid) { byLine[l.id] = sid; used[sid] = true; }
  });
  var pairs = [];
  lines.forEach(function(l) {
    if (byLine[l.id] || l.resolved || !(l.out > 0)) return;
    var la = lineAccount(reg, l);
    slips.forEach(function(p) {
      if (used[p.id] || !p.transaction_date) return;
      if (Math.abs((Number(p.amount) || 0) - l.out) >= 0.01) return;
      if (findAccount(reg, p.bank_from, p.account_from) !== la) return;
      var dd = daysApart(p.transaction_date, l.date);
      if (dd > 2) return;
      var tm = minutesOf(p.transaction_time), lm = minutesOf(l.time);
      pairs.push({ line: l.id, slip: p.id, score: dd * 1440 + (tm !== null && lm !== null ? Math.abs(tm - lm) : 720) });
    });
  });
  pairs.sort(function(a, b) { return a.score - b.score; });
  pairs.forEach(function(x) { if (!byLine[x.line] && !used[x.slip]) { byLine[x.line] = x.slip; used[x.slip] = true; } });
  return { byLine: byLine, used: used };
}

function statementCoverage(st, full, ym) {
  var first = ym + "-01", last = ym + "-" + String(new Date(+ym.slice(0, 4), +ym.slice(5), 0).getDate()).padStart(2, "0");
  var files = Object.values(st.files).filter(function(f) { return f.account === full && f.period && f.period.from <= last && f.period.to >= first; });
  if (!files.length) return "none";
  var from = files.map(function(f) { return f.period.from; }).sort()[0], to = files.map(function(f) { return f.period.to; }).sort().pop();
  return from <= first && to >= last ? "full" : "partial";
}
function lineCovered(st, full, date) {
  return Object.values(st.files).some(function(f) { return f.account === full && f.period && f.period.from <= date && f.period.to >= date; });
}

function reconMonth(y, m) {
  var ym = ymKey(y, m);
  var st = loadStatements(), reg = loadAccounts(), all = loadPayments();
  var near = function(d) { return d && d.slice(0, 7) >= ymKey(prevMonthOf(y, m).y, prevMonthOf(y, m).m) && d.slice(0, 7) <= ymKey(m === 12 ? y + 1 : y, m === 12 ? 1 : m + 1); };
  var lines = st.lines.filter(function(l) { return near(l.date); });
  var slips = all.filter(function(p) { return near(p.transaction_date); });
  var mt = matchLines(lines, slips, reg);
  var byId = {};
  all.forEach(function(p) { byId[p.id] = p; });
  var out = { ym: ym, accounts: [], noSlip: [], notInStatement: [], ownTransfer: [], missingStatements: [], slipLineDate: {}, counts: { matched: 0, internal: 0, noSlip: 0, resolved: 0 } };
  lines.forEach(function(l) { var sid = mt.byLine[l.id]; if (sid) out.slipLineDate[sid] = l.date; });
  var monthLines = lines.filter(function(l) { return l.date.slice(0, 7) === ym; });
  monthLines.forEach(function(l) {
    var sid = mt.byLine[l.id];
    if (l.out > 0) {
      if (l.resolved && l.resolved.how === "ignored") { l.status = "ignored"; out.counts.resolved++; }
      else if (sid) {
        l.status = "matched"; l.slip = byId[sid] ? { id: sid, display_id: showId(byId[sid]) } : { id: sid }; out.counts.matched++;
        var own = counterpartyAccount(reg, l);
        if (own && byId[sid] && classify(byId[sid], reg).kind === "expense") out.ownTransfer.push({ slipId: sid, to: acctLabelOf(own) });
      }
      else if (counterpartyAccount(reg, l)) { l.status = "internal"; out.counts.internal++; }
      else {
        l.status = "noSlip"; out.counts.noSlip++;
        // likely slips: same amount ±10 days, any account (helps when the slip's account was misread)
        l.candidates = all.filter(function(p) { return !mt.used[p.id] && p.transaction_date && Math.abs((Number(p.amount) || 0) - l.out) < 0.01 && daysApart(p.transaction_date, l.date) <= 10; })
          .slice(0, 5).map(function(p) { return { id: p.id, display_id: showId(p), date: p.transaction_date, from: (p.bank_from || "") + " ****" + (p.account_from || ""), recipient: p.recipient_name || "" }; });
        out.noSlip.push(l);
      }
    } else l.status = "in";
  });
  // slips whose account has a statement for that day but no line matched them
  all.forEach(function(p) {
    if (!p.transaction_date || p.transaction_date.slice(0, 7) !== ym || mt.used[p.id] || p.stmt_ok) return;
    var a = findAccount(reg, p.bank_from, p.account_from);
    if (!a || !a.full || !lineCovered(st, a.full, p.transaction_date)) return;
    out.notInStatement.push(p.id);
  });
  // accounts that use statements must have one for this month
  var withFiles = {};
  Object.values(st.files).forEach(function(f) { if (!withFiles[f.account] || f.period.from < withFiles[f.account]) withFiles[f.account] = f.period.from; });
  reg.accounts.forEach(function(a) {
    if (!a.full || !withFiles[a.full]) return;
    var cov = statementCoverage(st, a.full, ym);
    var ls = monthLines.filter(function(l) { return l.account === a.full && l.bank === a.bank; });
    var sum = function(f) { return round2(ls.reduce(function(s, l) { return s + (f(l) || 0); }, 0)); };
    var info = { label: acctLabelOf(a), bank: a.bank, full: a.full, branch: a.branch, coverage: cov, lines: ls.length,
      moneyOut: sum(function(l) { return l.out; }), moneyIn: sum(function(l) { return l.in; }),
      sales: sum(function(l) { return l.in && /ขาย|sale/i.test(l.type) ? l.in : 0; }),
      matched: ls.filter(function(l) { return l.status === "matched"; }).length,
      internal: ls.filter(function(l) { return l.status === "internal"; }).length,
      // bank truth: money to our own accounts is a transfer, whatever the matched slip says
      internalOut: sum(function(l) { return l.status === "internal" || (l.status === "matched" && (counterpartyAccount(reg, l) || (byId[mt.byLine[l.id]] && classify(byId[mt.byLine[l.id]], reg).kind !== "expense"))) ? l.out : 0; }),
      ignoredOut: sum(function(l) { return l.status === "ignored" ? l.out : 0; }),
      // paid on the last / first days: the bank line is in this month, the matched slip is dated in the next or previous one
      crossOut: sum(function(l) { var sp = l.status === "matched" && byId[mt.byLine[l.id]]; return sp && (sp.transaction_date || "").slice(0, 7) !== ym && !counterpartyAccount(reg, l) && classify(sp, reg).kind === "expense" ? l.out : 0; }),
      noSlip: ls.filter(function(l) { return l.status === "noSlip"; }).length };
    out.accounts.push(info);
    if (cov !== "full" && withFiles[a.full] <= ym + "-31") out.missingStatements.push(info.label + (cov === "partial" ? " (part of the month only)" : ""));
  });
  return out;
}

// ── Payroll file → split the payroll batch by branch ──
var MONTHS_EN = ["january","february","march","april","may","june","july","august","september","october","november","december"];
function payrollMonthFromName(name) {
  var m = new RegExp("(" + MONTHS_EN.join("|") + ")[^0-9]{0,3}(\\d{4})", "i").exec(name || "");
  return m ? ymKey(+m[2], MONTHS_EN.indexOf(m[1].toLowerCase()) + 1) : null;
}
function importPayroll(text, info) {
  var nameYm = payrollMonthFromName(info.name);
  var ym = info.folderMonth || nameYm || info.month;
  if (!ym) return { ok: false, error: "payroll month unknown — put it in the month folder (e.g. 1026) or name it like RCG_Payroll_October_2026.csv" };
  var note = info.folderMonth && nameYm && nameYm !== info.folderMonth ? "file name says " + nameYm + " but it is in folder " + info.folderMonth.slice(5) + info.folderMonth.slice(2, 4) + " → used " + ym : null;
  var rows = parseCsv(text);
  var h = rows[0].map(function(x) { return String(x).trim().toLowerCase(); });
  var ix = { name: h.indexOf("name"), nick: h.indexOf("nickname"), branch: h.indexOf("branch"), net: h.indexOf("net pay") };
  if (ix.branch === -1 || ix.net === -1) return { ok: false, error: "payroll file needs Branch and NET PAY columns" };
  var people = rows.slice(1).filter(function(r) { return r.length > ix.net; }).map(function(r) {
    return { name: String(r[ix.name] || "").trim(), nick: ix.nick !== -1 ? String(r[ix.nick] || "").trim() : "", branchRaw: String(r[ix.branch] || "").trim(), net: toNum(r[ix.net]) || 0 };
  }).filter(function(p) { return p.net > 0; });
  if (!fs.existsSync(PAYROLL_DIR)) fs.mkdirSync(PAYROLL_DIR, { recursive: true });
  fs.writeFileSync(path.join(PAYROLL_DIR, ym + ".json"), JSON.stringify({ ym: ym, file: info.name || "", driveId: info.driveId || null, importedAt: new Date().toISOString(), people: people }, null, 2));
  return { ok: true, kind: "payroll_csv", month: ym, note: note, people: people.length, total: round2(people.reduce(function(s, p) { return s + p.net; }, 0)) };
}
function payrollBranch(raw, reg, pnl) {
  var map = pnl.payrollBranchMap || {};
  if (map[raw] && reg.branches.indexOf(map[raw]) !== -1) return map[raw];
  var hit = reg.branches.find(function(b) { return raw.toLowerCase().indexOf(b.toLowerCase()) !== -1; });
  if (hit) return hit;
  if (/สำนักงานใหญ่|head ?office|\bhq\b/i.test(raw) && pnl.hqBranches.length) return pnl.hqBranches[0];
  return null;
}
function isSalary(p) { return /salary|เงินเดือน|payroll/i.test((p.category || "") + " " + (p.purpose || "")); }
// individual transfers = exact NET PAY of one person; the biggest remaining salary payment = the batch
function payrollPlan(y, m) {
  var ym = ymKey(y, m);
  var f = path.join(PAYROLL_DIR, ym + ".json");
  if (!fs.existsSync(f)) return { ym: ym, imported: false };
  var pr = JSON.parse(fs.readFileSync(f, "utf8"));
  var reg = loadAccounts(), pnl = loadPnl();
  var people = pr.people.map(function(p) { return Object.assign({}, p, { branch: payrollBranch(p.branchRaw, reg, pnl) }); });
  var unmapped = {};
  people.forEach(function(p) { if (!p.branch) unmapped[p.branchRaw] = true; });
  var pays = loadPayments().filter(function(p) { return costYm(p) === ym && classify(p, reg).kind === "expense" && isSalary(p); });
  var left = people.slice(), individual = [];
  pays.slice().sort(function(a, b) { return a.amount - b.amount; }).forEach(function(p) {
    var hits = left.filter(function(x) { return Math.abs(x.net - (Number(p.amount) || 0)) < 0.01; });
    if (hits.length === 1) { individual.push({ slipId: p.id, display_id: showId(p), amount: Number(p.amount), person: hits[0].nick || hits[0].name, branch: hits[0].branch }); left.splice(left.indexOf(hits[0]), 1); }
  });
  var rest = pays.filter(function(p) { return !individual.some(function(i) { return i.slipId === p.id; }); }).sort(function(a, b) { return b.amount - a.amount; });
  var batch = null;
  if (rest.length) {
    var b = rest[0], netLeft = left.reduce(function(s, p) { return s + p.net; }, 0);
    var byB = {};
    left.forEach(function(p) { var k = p.branch || "?"; byB[k] = (byB[k] || 0) + p.net; });
    var scale = netLeft > 0 ? Number(b.amount) / netLeft : 0;
    batch = { slipId: b.id, display_id: showId(b), amount: Number(b.amount), netLeft: round2(netLeft), diff: round2(Number(b.amount) - netLeft),
      alloc: Object.keys(byB).map(function(k) { return { branch: k, net: round2(byB[k]), amount: round2(byB[k] * scale) }; }) };
  }
  var byBranch = {};
  people.forEach(function(p) { var k = p.branch || "?"; byBranch[k] = round2((byBranch[k] || 0) + p.net); });
  return { ym: ym, imported: true, file: pr.file, importedAt: pr.importedAt, people: people.length, total: round2(people.reduce(function(s, p) { return s + p.net; }, 0)),
    byBranch: byBranch, unmapped: Object.keys(unmapped), individual: individual, batch: batch, applied: pays.some(function(p) { return p.payroll_ym === ym; }), branches: reg.branches };
}
function applyPayroll(y, m) {
  var plan = payrollPlan(y, m);
  if (!plan.imported) return { ok: false, error: "no payroll file for this month" };
  if (plan.unmapped.length) return { ok: false, error: "match these payroll branches first: " + plan.unmapped.join(", ") };
  var reg = loadAccounts(), list = loadPayments();
  var setSplit = function(id, alloc) {
    var p = list.find(function(x) { return x.id === id; });
    if (!p) return;
    var home = classify(p, reg).fromBranch || NO_BRANCH;
    var split = alloc.filter(function(a) { return a.branch !== home && a.amount > 0.009; }).map(function(a) { return { branch: a.branch, amount: a.amount }; });
    if (split.length) p.split = split; else delete p.split;
    p.payroll_ym = plan.ym;
  };
  plan.individual.forEach(function(i) { setSplit(i.slipId, [{ branch: i.branch, amount: i.amount }]); });
  if (plan.batch) {
    setSplit(plan.batch.slipId, plan.batch.alloc);
    // links from internal transfers moved shares of this slip before — the payroll file replaces them
    list.forEach(function(t) { if (String(t.linked_to) === String(plan.batch.slipId)) { t.linked_to_replaced = t.linked_to; delete t.linked_to; } });
  }
  savePayments(list);
  return { ok: true, plan: payrollPlan(y, m) };
}

// ── Google Drive (service account, read-only, only folders shared with it) ──
function driveCreds() { try { return JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON || ""); } catch (e) { return null; } }
function driveConfigError() {
  var v = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  if (!v) return "GOOGLE_SERVICE_ACCOUNT_JSON is not set on Railway (or Railway has not redeployed since)";
  var c;
  try { c = JSON.parse(v); } catch (e) { return "GOOGLE_SERVICE_ACCOUNT_JSON is not valid JSON (" + e.message.slice(0, 80) + ") — paste the whole key file, plain quotes"; }
  if (!c.client_email || !c.private_key) return "the JSON has no client_email / private_key — use the service-account key file";
  return null;
}
var DRIVE_API = process.env.DRIVE_API_URL || "https://www.googleapis.com/drive/v3";
var driveTok = null;
function b64url(x) { return Buffer.from(x).toString("base64").replace(/=+$/, "").replace(/\+/g, "-").replace(/\//g, "_"); }
async function driveToken() {
  if (driveTok && driveTok.exp > Date.now() + 60000) return driveTok.token;
  var c = driveCreds();
  if (!c || !c.client_email || !c.private_key) throw new Error("GOOGLE_SERVICE_ACCOUNT_JSON is not set on the server");
  var now = Math.floor(Date.now() / 1000), aud = c.token_uri || "https://oauth2.googleapis.com/token";
  var unsigned = b64url(JSON.stringify({ alg: "RS256", typ: "JWT" })) + "." + b64url(JSON.stringify({ iss: c.client_email, scope: "https://www.googleapis.com/auth/drive.readonly", aud: aud, iat: now, exp: now + 3600 }));
  var sig = crypto.createSign("RSA-SHA256").update(unsigned).sign(c.private_key, "base64").replace(/=+$/, "").replace(/\+/g, "-").replace(/\//g, "_");
  var r = await axios.post(aud, "grant_type=" + encodeURIComponent("urn:ietf:params:oauth:grant-type:jwt-bearer") + "&assertion=" + unsigned + "." + sig, { headers: { "content-type": "application/x-www-form-urlencoded" } });
  driveTok = { token: r.data.access_token, exp: Date.now() + (r.data.expires_in || 3600) * 1000 };
  return driveTok.token;
}
async function driveListAll(folderId) {
  var tok = await driveToken(), files = [], queue = [{ id: folderId, path: "" }], guard = 0;
  while (queue.length && guard++ < 200) {
    var f = queue.shift(), pageToken = null;
    do {
      var r = await axios.get(DRIVE_API + "/files", { headers: { Authorization: "Bearer " + tok }, params: {
        q: "'" + f.id + "' in parents and trashed=false", fields: "nextPageToken,files(id,name,mimeType,modifiedTime,size)",
        pageSize: 200, pageToken: pageToken || undefined, supportsAllDrives: true, includeItemsFromAllDrives: true } });
      (r.data.files || []).forEach(function(x) {
        if (x.mimeType === "application/vnd.google-apps.folder") queue.push({ id: x.id, path: f.path + x.name + "/" });
        else files.push(Object.assign({ path: f.path + x.name }, x));
      });
      pageToken = r.data.nextPageToken;
    } while (pageToken);
  }
  return files;
}
async function driveDownload(id) {
  var r = await axios.get(DRIVE_API + "/files/" + id, { headers: { Authorization: "Bearer " + await driveToken() }, params: { alt: "media", supportsAllDrives: true }, responseType: "arraybuffer" });
  return Buffer.from(r.data);
}
function driveFolderId(link) { var m = /folders\/([\w-]{10,})/.exec(link || "") || /^([\w-]{10,})$/.exec(String(link || "").trim()); return m ? m[1] : null; }
// last 60 files read (Drive or upload) with their outcome — shown on the Report tab
function importMessage(r) {
  if (r.ok) {
    if (r.kind === "sales_xlsx") return "sales " + r.months.join(", ") + " · " + r.bills + " bills";
    if (r.kind === "medisense_cash") return "MediSense cash " + r.period.from + " → " + r.period.to + " · " + Object.keys(r.branches).map(function(b) { return b + " " + r.branches[b].drawer + "+" + r.branches[b].petty + " items"; }).join(", ");
    if (r.kind === "drawer_xlsx") return "cash drawer " + r.branch + " " + r.period.from + " → " + r.period.to + " · " + r.entries + " items";
    if (r.kind === "petty_xlsx") return "petty cash " + r.branch + " " + r.period.from + " → " + r.period.to + " · " + r.entries + " items";
    if (r.kind === "payroll_csv") return "payroll " + r.month + " · " + r.people + " people · " + baht(r.total) + (r.note ? " · ⚠️ " + r.note : "");
    return (r.cached ? "(already read) " : "") + r.account + " " + r.period.from + " → " + r.period.to + " · " + r.lines + " lines" + (r.kind === "pdf" ? " · read by AI, balance checked" : "");
  }
  return r.error || "not read";
}
function logImport(file, source, r) {
  var s = loadSettings();
  s.importLog = [{ at: new Date().toISOString(), file: file, source: source, ok: !!r.ok, skipped: !!r.skipped, msg: importMessage(r) }]
    .concat((s.importLog || []).filter(function(x) { return x.file !== file; })).slice(0, 80); // one row per file: its latest result
  saveSettings(s);
}
function pdfSkip(name) { return "payroll PDF (per person) — not needed, the payroll CSV is used"; }
function driveErrorText(e) {
  var st = e.response && e.response.status;
  if (st === 403) return "Drive would not let the app download this file — downloading may be turned off for viewers, or it is a shortcut to someone else's file. Put the real file in the folder, or allow downloads.";
  if (st === 404) return "file not found on Drive (moved or deleted during the check)";
  return e.message;
}
var driveSyncing = false;
// full = read every file again (after a fix, or to re-check)
async function driveSync(full) {
  if (driveSyncing) return { ok: false, error: "sync already running" };
  var folders = driveFolders(loadSettings());
  if (!folders.length) return { ok: false, error: "no Drive folder set" };
  driveSyncing = true;
  var results = [];
  try {
    var files = [];
    for (var fi = 0; fi < folders.length; fi++) files = files.concat(await driveListAll(folders[fi]));
    var st = loadStatements();
    var from = driveReadFrom(), older = 0;
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      if (isBeforeReadFrom(f.path, from)) { older++; continue; }
      if (!full && st.drive[f.id] === f.modifiedTime) continue; // unchanged since last sync
      var isCsv = /\.csv$/i.test(f.name) || f.mimeType === "text/csv";
      var isXlsx = /\.xlsx$/i.test(f.name) || f.mimeType === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      var r;
      if ((isCsv || isXlsx) && Number(f.size || 0) < 15e6) {
        try { r = await importAny(await driveDownload(f.id), { name: f.name, source: "drive", driveId: f.id, folderMonth: monthFromPath(f.path) }); }
        catch (e) { r = { ok: false, error: driveErrorText(e) }; }
      } else if (/\.pdf$/i.test(f.name) || f.mimeType === "application/pdf") {
        if (/payroll|เงินเดือน/i.test(f.name)) r = { ok: false, skipped: true, error: pdfSkip(f.name) };
        else {
          try { r = await importAny(await driveDownload(f.id), { name: f.name, source: "drive", driveId: f.id, folderMonth: monthFromPath(f.path) }); }
          catch (e) { r = { ok: false, error: driveErrorText(e) }; }
        }
      }
      else if (f.mimeType === "application/vnd.google-apps.spreadsheet") r = { ok: false, skipped: true, error: "Google Sheets file — keep the original .xlsx / .csv (turn off Drive's 'Convert uploads')" };
      else r = { ok: false, skipped: true, error: "not a statement / report file" };
      results.push(Object.assign({ file: f.path }, r));
      logImport(f.path, "drive", r);
      st = loadStatements();
      if (r.ok || r.skipped) { st.drive[f.id] = f.modifiedTime; saveStatements(st); }
    }
    // a payroll file deleted from Drive (e.g. put in the wrong month) takes its month's payroll with it
    var alive = {};
    files.forEach(function(f) { alive[f.id] = true; });
    if (fs.existsSync(PAYROLL_DIR)) fs.readdirSync(PAYROLL_DIR).forEach(function(fn) {
      try {
        var pr = JSON.parse(fs.readFileSync(path.join(PAYROLL_DIR, fn), "utf8"));
        if (pr.driveId && !alive[pr.driveId]) { fs.unlinkSync(path.join(PAYROLL_DIR, fn)); results.push({ file: pr.file, ok: true, removed: true, msg: "payroll " + pr.ym + " removed (file no longer in Drive)" }); logImport(pr.file, "drive", { ok: false, skipped: true, error: "payroll " + pr.ym + " removed — the file is no longer in Drive" }); }
      } catch (e) {}
    });
    var s2 = loadSettings();
    s2.driveLastSync = new Date().toISOString();
    saveSettings(s2);
    return { ok: true, checked: files.length - older, skippedOlder: older, readFrom: from, results: results };
  } catch (e) {
    var msg = e.response && e.response.data ? JSON.stringify(e.response.data).slice(0, 300) : e.message;
    console.error("Drive sync:", msg);
    return { ok: false, error: msg };
  } finally { driveSyncing = false; }
}
// folder names like "1026" (MM + YY) say which month the files inside belong to
function monthFromPath(p) {
  var parts = String(p || "").split("/").slice(0, -1).reverse();
  for (var i = 0; i < parts.length; i++) {
    var x = parts[i].trim(), m = /^(0[1-9]|1[0-2])(\d{2})$/.exec(x);
    if (m) return "20" + m[2] + "-" + m[1];
    m = /^(20\d{2})[_-](0[1-9]|1[0-2])$/.exec(x);
    if (m) return m[1] + "-" + m[2];
  }
  return null;
}
function yearFromPath(p) {
  var y = String(p || "").split("/").slice(0, -1).map(function(x) { return x.trim(); }).filter(function(x) { return /^20\d{2}$/.test(x); });
  return y.length ? y[y.length - 1] : null;
}
// files in month folders before this month are history: skipped, not logged (owner can change it)
var DRIVE_READ_FROM = "2026-09";
function driveReadFrom() { return loadSettings().driveReadFrom || DRIVE_READ_FROM; }
function isBeforeReadFrom(p, from) {
  var m = monthFromPath(p);
  if (m) return m < from;
  var y = yearFromPath(p);
  return !!y && y < from.slice(0, 4);
}
function driveFolders(s) { return (s.driveFolders || []).concat(s.driveFolderId && (s.driveFolders || []).indexOf(s.driveFolderId) === -1 ? [s.driveFolderId] : []); }
function driveAutoSync() {
  var s = loadSettings();
  if (!driveCreds() || !driveFolders(s).length) return;
  if (s.driveLastSync && Date.now() - Date.parse(s.driveLastSync) < 6 * 3600 * 1000) return;
  driveSync().catch(function() {});
}

// ── POS sales report (xlsx) and petty-cash report (xlsx) ───────────────────
// Only totals are kept (branch × month / day × channel) — no customer names.
const SALES_DIR = path.join(DATA_DIR, "sales");
const PETTY_FILE = path.join(DATA_DIR, "petty.json");
function xv(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return v.toISOString();
  if (typeof v === "object") { if (v.result !== undefined) return v.result; if (v.richText) return v.richText.map(function(x) { return x.text; }).join(""); if (v.text !== undefined) return v.text; }
  return v;
}
function xnum(v) { v = xv(v); return typeof v === "number" ? v : (toNum(v) || 0); }
function rowVals(ws, i) { return ws.getRow(i).values.slice(1).map(xv); }
function headerIndex(vals) { var ix = {}; vals.forEach(function(h, c) { if (h !== null && h !== undefined) ix[String(h).trim()] = c; }); return ix; }
// "01/10/2026 10:26" or a real date → "2026-10-01"
function anyDateIso(v) {
  v = xv(v);
  if (!v) return null;
  if (/^\d{4}-\d{2}-\d{2}/.test(v)) return String(v).slice(0, 10);
  var m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(String(v).trim());
  return m ? m[3] + "-" + m[2] + "-" + m[1] : null;
}
// POS / petty-cash branch names → our branches (same name, contained, or chosen once by the owner)
function mapPosBranch(raw, reg, pnl) {
  raw = String(raw || "").trim();
  var map = pnl.posBranchMap || {};
  if (map[raw] && reg.branches.indexOf(map[raw]) !== -1) return map[raw];
  var l = raw.toLowerCase();
  return reg.branches.find(function(b) { return b.toLowerCase() === l; }) ||
    reg.branches.find(function(b) { var x = b.toLowerCase(); return l.indexOf(x) !== -1 || x.indexOf(l) !== -1; }) || null;
}

function importSalesWb(wb, info) {
  var ws = wb.getWorksheet("รายการขาย");
  var hr = 0;
  for (var i = 1; i <= Math.min(ws.rowCount, 6); i++) if (rowVals(ws, i).indexOf("วันที่เปิดบิล") !== -1) { hr = i; break; }
  if (!hr) return { ok: false, error: "sales report: header row not found" };
  var ix = headerIndex(rowVals(ws, hr));
  var need = ["วันที่เปิดบิล", "สาขา", "ยอดรวม (฿)", "รับรู้รายได้ (฿)"];
  var miss = need.filter(function(h) { return ix[h] === undefined; });
  if (miss.length) return { ok: false, error: "sales report: missing columns " + miss.join(", ") };
  var col = function(v, h) { return ix[h] === undefined ? 0 : xnum(v[ix[h]]); };
  var months = {}, rows = 0;
  for (var r = hr + 1; r <= ws.rowCount; r++) {
    var v = rowVals(ws, r);
    var br = v[ix["สาขา"]], d = anyDateIso(v[ix["วันที่เปิดบิล"]]);
    if (!br || !d) continue; // summary rows at the bottom have no branch
    if (ix["สถานะ"] !== undefined && /void|cancel|ยกเลิก/i.test(String(v[ix["สถานะ"]] || ""))) continue;
    var ym = d.slice(0, 7);
    if (!months[ym]) months[ym] = {};
    var B = months[ym][br] || (months[ym][br] = { bills: 0, gross: 0, discBill: 0, discCard: 0, discPoints: 0, netSales: 0, sales: 0, recognized: 0,
      cash: 0, transfer: 0, card: 0, wallet: 0, online: 0, voucher: 0, walletTopup: 0, deferredAdded: 0, deferredUsed: 0, byDay: {} });
    var g = col(v, "ยอดรวม (฿)"), db = col(v, "ส่วนลดท้ายบิล (฿)"), dc = col(v, "ส่วนลดบัตร (฿)");
    B.bills++; B.gross += g; B.discBill += db; B.discCard += dc; B.discPoints += col(v, "ส่วนลดใช้แต้ม (฿)");
    B.netSales += col(v, "ยอดสุทธิ (฿)"); B.sales += g - db - dc; B.recognized += col(v, "รับรู้รายได้ (฿)");
    var ch = { cash: col(v, "เงินสด (฿)"), transfer: col(v, "โอนเงิน (฿)"), card: col(v, "บัตรเครดิต (฿)") };
    B.cash += ch.cash; B.transfer += ch.transfer; B.card += ch.card; B.wallet += col(v, "Wallet (฿)"); B.online += col(v, "ซื้อออนไลน์ (฿)"); B.voucher += col(v, "Voucher (฿)");
    B.walletTopup += col(v, "เติม Wallet (฿)"); B.deferredAdded += col(v, "ตั้งหนี้สินเพิ่ม (฿)"); B.deferredUsed += col(v, "รับรู้จากหนี้สินเดิม (฿)");
    var day = B.byDay[d] || (B.byDay[d] = { cash: 0, transfer: 0, card: 0 });
    day.cash += ch.cash; day.transfer += ch.transfer; day.card += ch.card;
    // every total per day too, so a later file that covers only part of the month can be merged day by day
    var full = B.daily || (B.daily = {}), fd = full[d] || (full[d] = {});
    var add = { bills: 1, gross: g, discBill: db, discCard: dc, discPoints: col(v, "ส่วนลดใช้แต้ม (฿)"), netSales: col(v, "ยอดสุทธิ (฿)"), sales: g - db - dc, recognized: col(v, "รับรู้รายได้ (฿)"),
      cash: ch.cash, transfer: ch.transfer, card: ch.card, wallet: col(v, "Wallet (฿)"), online: col(v, "ซื้อออนไลน์ (฿)"), voucher: col(v, "Voucher (฿)"),
      walletTopup: col(v, "เติม Wallet (฿)"), deferredAdded: col(v, "ตั้งหนี้สินเพิ่ม (฿)"), deferredUsed: col(v, "รับรู้จากหนี้สินเดิม (฿)") };
    Object.keys(add).forEach(function(k) { fd[k] = (fd[k] || 0) + add[k]; });
    rows++;
  }
  if (!rows) return { ok: false, error: "sales report: no bills found" };
  var pm = /(\d{4}-\d{2}-\d{2})_to_(\d{4}-\d{2}-\d{2})/.exec(info.name || "");
  if (!fs.existsSync(SALES_DIR)) fs.mkdirSync(SALES_DIR, { recursive: true });
  var saved = [];
  Object.keys(months).forEach(function(ym) {
    var last = ym + "-" + String(new Date(+ym.slice(0, 4), +ym.slice(5), 0).getDate()).padStart(2, "0");
    var days = [].concat.apply([], Object.values(months[ym]).map(function(b) { return Object.keys(b.byDay); })).sort();
    var covers = pm ? { from: pm[1] > ym + "-01" ? pm[1] : ym + "-01", to: pm[2] < last ? pm[2] : last } : { from: days[0], to: days[days.length - 1] };
    var full = pm ? (pm[1] <= ym + "-01" && pm[2] >= last) : (days[0] <= ym + "-03" && days[days.length - 1] >= ym + "-" + String(+last.slice(8) - 2).padStart(2, "0"));
    var res = mergeSalesMonth(loadSales(ym), months[ym], covers, full, ym, last);
    if (res.skip) { saved.push(ym + " (kept the earlier full-month file — this one covers only " + covers.from.slice(8) + "–" + covers.to.slice(8) + ")"); return; }
    Object.values(res.branches).forEach(function(b) { Object.keys(b).forEach(function(k) { if (typeof b[k] === "number" && k !== "bills") b[k] = round2(b[k]); }); });
    fs.writeFileSync(path.join(SALES_DIR, ym + ".json"), JSON.stringify({ ym: ym, file: info.name || "", files: res.files.concat([info.name || ""]), importedAt: new Date().toISOString(), fullMonth: res.full, branches: res.branches }, null, 2));
    saved.push(ym + (res.full ? "" : " (part)") + (res.merged ? " (merged with the earlier file)" : ""));
  });
  return { ok: true, kind: "sales_xlsx", months: saved, bills: rows,
    summary: Object.keys(months).map(function(ym) { return ym + ": " + Object.keys(months[ym]).map(function(b) { return b + " " + baht(months[ym][b].recognized); }).join(", "); }).join(" · ") };
}
// A new export covers [covers.from, covers.to] of the month. Days outside that range keep the earlier file's numbers.
// Files saved before the per-day totals existed cannot be merged: then a partial file never replaces a fuller one.
var SALES_SUM_KEYS = ["bills", "gross", "discBill", "discCard", "discPoints", "netSales", "sales", "recognized", "cash", "transfer", "card", "wallet", "online", "voucher", "walletTopup", "deferredAdded", "deferredUsed"];
function mergeSalesMonth(old, fresh, covers, freshFull, ym, last) {
  var none = { branches: fresh, full: !!freshFull, files: [], merged: false };
  if (!old || freshFull) return none;
  var oldBranches = old.branches || {};
  var canMerge = Object.keys(oldBranches).every(function(b) { return oldBranches[b].daily; });
  var outside = function(d) { return d < covers.from || d > covers.to; };
  var oldHasOutside = Object.keys(oldBranches).some(function(b) { return Object.keys(oldBranches[b].byDay || {}).some(outside); });
  if (!oldHasOutside) return none; // the new file covers everything the old one had
  if (!canMerge) {
    var count = function(br) { var d = {}; Object.values(br).forEach(function(b) { Object.keys(b.byDay || {}).forEach(function(k) { d[k] = true; }); }); return Object.keys(d).length; };
    return (old.fullMonth || count(oldBranches) > count(fresh)) ? { skip: true } : none;
  }
  var out = {};
  Object.keys(oldBranches).concat(Object.keys(fresh)).forEach(function(b) {
    if (out[b]) return;
    var daily = {}, byDay = {};
    var o = oldBranches[b] || { daily: {}, byDay: {} }, n = fresh[b] || { daily: {}, byDay: {} };
    Object.keys(o.daily || {}).forEach(function(d) { if (outside(d)) { daily[d] = o.daily[d]; byDay[d] = o.byDay[d]; } });
    Object.keys(n.daily || {}).forEach(function(d) { daily[d] = n.daily[d]; byDay[d] = n.byDay[d]; });
    var B = { byDay: byDay, daily: daily };
    SALES_SUM_KEYS.forEach(function(k) { B[k] = Object.keys(daily).reduce(function(s, d) { return s + (daily[d][k] || 0); }, 0); });
    out[b] = B;
  });
  var allDays = [].concat.apply([], Object.values(out).map(function(b) { return Object.keys(b.daily); })).sort();
  var full = !!old.fullMonth || (allDays[0] <= ym + "-03" && allDays[allDays.length - 1] >= ym + "-" + String(+last.slice(8) - 2).padStart(2, "0"));
  return { branches: out, full: full, files: old.files || (old.file ? [old.file] : []), merged: true };
}
function loadSales(ym) { var f = path.join(SALES_DIR, ym + ".json"); return fs.existsSync(f) ? JSON.parse(fs.readFileSync(f, "utf8")) : null; }
// sales of one month keyed by our branch names
function salesByBranch(ym, reg, pnl) {
  var s = loadSales(ym), out = { data: {}, unmapped: [], file: s ? s.file : null, fullMonth: s ? s.fullMonth : false };
  if (!s) return out;
  Object.keys(s.branches).forEach(function(raw) {
    var b = mapPosBranch(raw, reg, pnl);
    if (!b) { out.unmapped.push(raw); return; }
    out.data[b] = s.branches[raw];
  });
  return out;
}

function loadPetty() { var d = loadJsonFile(PETTY_FILE, null) || {}; if (!d.branches) d.branches = {}; return d; }
function savePetty(d) { fs.writeFileSync(PETTY_FILE, JSON.stringify(d)); }
function importPettyWb(wb, info) {
  var ws = wb.getWorksheet("รายการ");
  var head = {};
  for (var i = 1; i <= 7; i++) { var v = rowVals(ws, i); if (v[0]) head[String(v[0]).trim()] = v[1]; }
  var branch = String(head["สาขา"] || "").trim();
  var pm = /(\d{2}\/\d{2}\/\d{4})\s*[–-]\s*(\d{2}\/\d{2}\/\d{4})/.exec(String(head["ช่วงวันที่"] || ""));
  if (!branch || !pm) return { ok: false, error: "petty cash: branch or date range not found at the top of the sheet" };
  var hr = 0;
  for (i = 1; i <= 12; i++) if (rowVals(ws, i).indexOf("ID") !== -1) { hr = i; break; }
  if (!hr) return { ok: false, error: "petty cash: header row not found" };
  var ix = headerIndex(rowVals(ws, hr));
  var entries = [], bal = xnum(head["ยอดยกมา"]);
  for (var r = hr + 1; r <= ws.rowCount; r++) {
    var v = rowVals(ws, r);
    var id = v[ix["ID"]];
    if (id === null || id === undefined || id === "") continue;
    var e = { id: String(id), date: anyDateIso(v[ix["วันที่รายการ"]]) || anyDateIso(v[ix["วันที่บันทึก/อนุมัติ"]]), type: String(v[ix["ประเภท"]] || ""),
      category: String(v[ix["รายการ"]] || "").trim(), detail: String(v[ix["รายละเอียด"]] || "").trim(),
      in: xnum(v[ix["เข้า"]]), out: xnum(v[ix["ออก"]]), other: xnum(v[ix["รายรับอื่น (เข้าลิ้นชัก)"]]), status: String(v[ix["สถานะ"]] || "") };
    var balance = v[ix["ยอดคงเหลือ"]];
    // every row moves the balance as recorded: a cancelled item was deducted when entered and its
    // "กลับรายการ" row adds it back later — only "สำเร็จ" items count as spending (see pettyCosts)
    bal = round2(bal + e.in - e.out);
    if (typeof balance === "number" && Math.abs(bal - balance) > 0.005) return { ok: false, error: "petty cash " + branch + ": balance does not add up at ID " + e.id + " (expected " + bal.toFixed(2) + ", file says " + balance.toFixed(2) + ")" };
    entries.push(e);
  }
  var closing = typeof xv(head["ยอดปิดช่วง"]) === "number" ? xv(head["ยอดปิดช่วง"]) : null;
  if (closing !== null && Math.abs(bal - closing) > 0.005) return { ok: false, error: "petty cash " + branch + ": closing balance " + closing.toFixed(2) + " ≠ " + bal.toFixed(2) + " from the items" };
  var d = loadPetty();
  dropRange(d, mapPosBranch(branch, loadAccounts(), loadPnl()) || branch, dmyToIso(pm[1]), dmyToIso(pm[2]), loadAccounts(), loadPnl(), true);
  var B = d.branches[branch] || (d.branches[branch] = { periods: [], entries: {} });
  entries.forEach(function(e) { B.entries[e.id] = e; }); // exports overlap (60-day window) → the ID keeps one copy
  var per = { from: dmyToIso(pm[1]), to: dmyToIso(pm[2]), file: info.name || "", importedAt: new Date().toISOString() };
  B.periods = B.periods.filter(function(p) { return !(p.from === per.from && p.to === per.to); }).concat([per]);
  savePetty(d);
  return { ok: true, kind: "petty_xlsx", branch: branch, period: { from: per.from, to: per.to }, entries: entries.length };
}
// ── Front-desk cash drawer report (เงินสดหน้าร้าน), same layout as the petty-cash export ──
// Sheet "รายการ": A1 title with "เงินสดหน้าร้าน"; rows สาขา / ช่วงวันที่ (dd/mm/yyyy – dd/mm/yyyy) / ยอดยกมา / ยอดปิดช่วง;
// a header row with ID, วันที่รายการ (or วันที่), ประเภท, เข้า, ออก, and optionally รายการ, รายละเอียด, ยอดคงเหลือ, สถานะ.
const DRAWER_FILE = path.join(DATA_DIR, "drawer.json");
function loadDrawer() { var d = loadJsonFile(DRAWER_FILE, null) || {}; if (!d.branches) d.branches = {}; return d; }
function drawerKind(e) {
  var t = (e.type || "") + " " + (e.category || "");
  if (/กลับรายการ|ยกเลิก/.test(t)) return "reversal";
  if (/ฝาก|deposit/i.test(t)) return "deposit";
  if (/petty|เงินสดย่อย/i.test(t)) return "topup";
  if (/ขาย|รายรับเงินสด|รับเงินสด|sale/i.test(t)) return "sale";
  return e.in > 0 ? "other_in" : "other_out";
}
function importDrawerWb(wb, info) {
  var ws = wb.getWorksheet("รายการ");
  var head = {};
  for (var i = 1; i <= 8; i++) { var v = rowVals(ws, i); if (v[0]) head[String(v[0]).trim()] = v[1]; }
  var branch = String(head["สาขา"] || "").trim();
  var pm = /(\d{2}\/\d{2}\/\d{4})\s*[–-]\s*(\d{2}\/\d{2}\/\d{4})/.exec(String(head["ช่วงวันที่"] || ""));
  if (!branch || !pm) return { ok: false, error: "cash drawer: branch or date range not found at the top of the sheet" };
  var hr = 0;
  for (i = 1; i <= 14; i++) { var hv = rowVals(ws, i); if (hv.indexOf("ประเภท") !== -1 && (hv.indexOf("เข้า") !== -1 || hv.indexOf("ออก") !== -1)) { hr = i; break; } }
  if (!hr) return { ok: false, error: "cash drawer: header row (ประเภท / เข้า / ออก) not found" };
  var ix = headerIndex(rowVals(ws, hr));
  var g = function(v, h) { return ix[h] === undefined ? null : v[ix[h]]; };
  var entries = [], bal = xnum(head["ยอดยกมา"]), n = 0;
  for (var r = hr + 1; r <= ws.rowCount; r++) {
    var v = rowVals(ws, r);
    var date = anyDateIso(g(v, "วันที่รายการ")) || anyDateIso(g(v, "วันที่"));
    if (!date) continue;
    n++;
    var e = { id: String(g(v, "ID") || (date + "#" + n)), date: date, type: String(g(v, "ประเภท") || ""), category: String(g(v, "รายการ") || "").trim(),
      detail: String(g(v, "รายละเอียด") || "").trim(), in: xnum(g(v, "เข้า")), out: xnum(g(v, "ออก")), status: String(g(v, "สถานะ") || "") };
    e.kind = drawerKind(e);
    bal = round2(bal + e.in - e.out);
    var b = g(v, "ยอดคงเหลือ");
    if (typeof b === "number" && Math.abs(bal - b) > 0.005) return { ok: false, error: "cash drawer " + branch + ": balance does not add up at " + e.date + " ID " + e.id + " (expected " + bal.toFixed(2) + ", file says " + b.toFixed(2) + ")" };
    e.balance = bal;
    entries.push(e);
  }
  var closing = typeof xv(head["ยอดปิดช่วง"]) === "number" ? xv(head["ยอดปิดช่วง"]) : null;
  if (closing !== null && Math.abs(bal - closing) > 0.005) return { ok: false, error: "cash drawer " + branch + ": closing balance " + closing.toFixed(2) + " ≠ " + bal.toFixed(2) + " from the items" };
  var d = loadDrawer();
  dropRange(d, mapPosBranch(branch, loadAccounts(), loadPnl()) || branch, dmyToIso(pm[1]), dmyToIso(pm[2]), loadAccounts(), loadPnl(), true);
  var B = d.branches[branch] || (d.branches[branch] = { periods: [], entries: {} });
  entries.forEach(function(e) { B.entries[e.id] = e; });
  var per = { from: dmyToIso(pm[1]), to: dmyToIso(pm[2]), opening: xnum(head["ยอดยกมา"]), closing: bal, file: info.name || "", importedAt: new Date().toISOString() };
  B.periods = B.periods.filter(function(p) { return !(p.from === per.from && p.to === per.to); }).concat([per]);
  fs.writeFileSync(DRAWER_FILE, JSON.stringify(d));
  return { ok: true, kind: "drawer_xlsx", branch: branch, period: { from: per.from, to: per.to }, entries: entries.length };
}
// ── MediSense cash movements (made by tools/medisense-cash-xlsx.js from the MediSense AI tool get_cash_movements) ──
// One file covers every branch for a period: the drawer (daily takings, deposits, top-ups) goes to drawer.json and the
// petty-cash items to petty.json. Whatever was stored for that branch and period before is replaced, so nothing is counted twice.
var MS_STATUS = { completed: "สำเร็จ", cancelled: "ยกเลิก", reverse: "กลับรายการ" };
function sheetRows(ws) {
  if (!ws) return [];
  var ix = headerIndex(rowVals(ws, 1)), out = [];
  for (var r = 2; r <= ws.rowCount; r++) {
    var v = rowVals(ws, r), o = {}, any = false;
    Object.keys(ix).forEach(function(h) { o[h] = v[ix[h]]; if (v[ix[h]] !== null && v[ix[h]] !== undefined && v[ix[h]] !== "") any = true; });
    if (any) out.push(o);
  }
  return out;
}
function dropRange(store, b, from, to, reg, pnl, onlyMs) {
  Object.keys(store.branches).forEach(function(raw) {
    if ((mapPosBranch(raw, reg, pnl) || raw) !== b) return;
    var E = store.branches[raw].entries;
    Object.keys(E).forEach(function(id) { if (E[id].date >= from && E[id].date <= to && (!onlyMs || id.indexOf("ms-") === 0)) delete E[id]; });
  });
}
function importMsCashWb(wb, info) {
  var sum = wb.getWorksheet("สรุป");
  var per = rowVals(sum, 2), from = anyDateIso(per[1]), to = anyDateIso(per[2]);
  if (!from || !to) return { ok: false, error: "MediSense cash: period not found (สรุป row 2)" };
  var hr = 0;
  for (var i = 3; i <= 8; i++) if (rowVals(sum, i)[0] === "สาขา") { hr = i; break; }
  if (!hr) return { ok: false, error: "MediSense cash: branch table not found" };
  var ix = headerIndex(rowVals(sum, hr)), heads = [];
  for (var r = hr + 1; r <= sum.rowCount; r++) { var v = rowVals(sum, r); if (v[0]) heads.push({ name: String(v[0]).trim(), opening: xnum(v[ix["ลิ้นชัก ยอดยกมา"]]), closing: xnum(v[ix["ลิ้นชัก ยอดปิด"]]), ok: v[ix["ยอดต่อกัน"]] === "ok" }); }
  if (!heads.length) return { ok: false, error: "MediSense cash: no branch rows" };
  var days = sheetRows(wb.getWorksheet("รายวัน")), drw = sheetRows(wb.getWorksheet("ลิ้นชัก")), pcs = sheetRows(wb.getWorksheet("เงินสดย่อย"));
  var reg = loadAccounts(), pnl = loadPnl(), D = loadDrawer(), P = loadPetty(), now = new Date().toISOString(), counts = {};
  var dateOf = function(x) { return anyDateIso(x["วันที่บันทึก"]) || anyDateIso(x["เวลา"]); };
  heads.forEach(function(h) {
    var b = mapPosBranch(h.name, reg, pnl) || h.name;
    dropRange(D, b, from, to, reg, pnl, false);
    dropRange(P, b, from, to, reg, pnl, false);
    var DB = D.branches[h.name] || (D.branches[h.name] = { periods: [], entries: {} }), PB = P.branches[h.name] || (P.branches[h.name] = { periods: [], entries: {} });
    // every drawer entry carries the closing balance of its day, so "balance before / after a date" works whatever the order within the day
    var close = {}, n = 0;
    days.filter(function(x) { return String(x["สาขา"]).trim() === h.name; }).forEach(function(x) {
      var d = anyDateIso(x["วันที่"]);
      if (!d) return;
      close[d] = xnum(x["ลิ้นชักคงเหลือ"]);
      var got = xnum(x["รับเงินสด"]), rev = -xnum(x["ยกเลิก/คืน"]);
      if (got || rev) { DB.entries["ms-" + d + "-sale"] = { id: "ms-" + d + "-sale", date: d, type: "รับเงินสด (MediSense รวมทั้งวัน)", category: "", detail: "", in: got, out: rev, status: "สำเร็จ", kind: "sale", balance: close[d] }; n++; }
    });
    var KIND = { bank_deposits: "deposit", moved_to_petty_cash: "topup", other_income: "other_in" };
    drw.filter(function(x) { return String(x["สาขา"]).trim() === h.name; }).forEach(function(x, k) {
      if (x["สถานะ"] !== "completed") return; // a cancelled item and its "reverse" row cancel out
      var d = dateOf(x), amt = xnum(x["จำนวน"]), kind = KIND[x["kind"]] || (amt > 0 ? "other_in" : "other_out");
      if (!d) return;
      var id = "ms-" + String(x["เวลา"] || d).replace(/\D/g, "") + "-" + k;
      DB.entries[id] = { id: id, date: d, type: String(x["kind"] || ""), category: "", detail: String(x["หมายเหตุ"] || ""), in: amt > 0 ? amt : 0, out: amt < 0 ? -amt : 0,
        status: "สำเร็จ", kind: kind, balance: close[d] !== undefined ? close[d] : xnum(x["คงเหลือ"]) };
      n++;
      // other income goes into the drawer; the petty-cash export lists it too (column รายรับอื่น) — keep that shape for the cash check
      if (kind === "other_in") PB.entries[id] = { id: id, date: d, type: "รายรับอื่น (เข้าลิ้นชัก)", category: "", detail: String(x["หมายเหตุ"] || ""), in: 0, out: 0, other: amt, status: "สำเร็จ" };
    });
    var PT = { expenses: "รายจ่าย", refill_from_drawer: "เติมเงิน (หักเงินสดหน้าร้าน)", refill_by_transfer: "เติมเงิน (โอน)" }, pn = 0;
    pcs.filter(function(x) { return String(x["สาขา"]).trim() === h.name; }).forEach(function(x, k) {
      var d = dateOf(x), amt = xnum(x["จำนวน"]);
      if (!d) return;
      var id = "ms-p-" + String(x["เวลา"] || d).replace(/\D/g, "") + "-" + k;
      PB.entries[id] = { id: id, date: d, type: PT[x["kind"]] || String(x["kind"] || ""), category: String(x["รายการ"] || "").trim(), detail: String(x["หมายเหตุ"] || ""),
        in: amt > 0 ? amt : 0, out: amt < 0 ? -amt : 0, other: 0, status: MS_STATUS[x["สถานะ"]] || String(x["สถานะ"] || "") };
      pn++;
    });
    var p0 = { from: from, to: to, file: info.name || "", importedAt: now, source: "medisense" };
    DB.periods = DB.periods.filter(function(p) { return !(p.from === from && p.to === to); }).concat([Object.assign({ opening: h.opening, closing: h.closing, checksOk: h.ok }, p0)]);
    PB.periods = PB.periods.filter(function(p) { return !(p.from === from && p.to === to); }).concat([p0]);
    counts[h.name] = { drawer: n, petty: pn };
  });
  fs.writeFileSync(DRAWER_FILE, JSON.stringify(D));
  savePetty(P);
  return { ok: true, kind: "medisense_cash", period: { from: from, to: to }, branches: counts };
}
function pettyCoverage(raw, ym) {
  var B = loadPetty().branches[raw];
  if (!B) return "none";
  var first = ym + "-01", last = ym + "-" + String(new Date(+ym.slice(0, 4), +ym.slice(5), 0).getDate()).padStart(2, "0");
  // periods may chain (each export covers 60 days): walk from the 1st and see if they reach the last day
  var ps = B.periods.slice().sort(function(a, b) { return a.from.localeCompare(b.from); }), reach = null;
  var dayAfter = function(d) { return new Date(Date.parse(d + "T00:00:00Z") + 86400000).toISOString().slice(0, 10); };
  ps.forEach(function(p) { if (p.from <= first && (reach === null || p.to > reach)) reach = p.to; else if (reach !== null && p.from <= dayAfter(reach) && p.to > reach) reach = p.to; });
  if (reach !== null && reach >= last) return "full";
  return ps.some(function(p) { return p.from <= last && p.to >= first; }) ? "partial" : "none";
}
// petty-cash spending of one month for P&L: [{branch, category (ours), pettyCategory, amount}]
var PETTY_SKIP = "-", REFUND_RE = /คืนเงิน|คืนมัดจำ|refund/i;
function pettyCosts(ym, reg, pnl) {
  var out = [], d = loadPetty(), map = pnl.pettyCatMap || {};
  Object.keys(d.branches).forEach(function(raw) {
    var b = mapPosBranch(raw, reg, pnl);
    Object.values(d.branches[raw].entries).forEach(function(e) {
      if (e.status !== "สำเร็จ" || !(e.out > 0) || !e.date || e.date.slice(0, 7) !== ym || !/รายจ่าย/.test(e.type)) return;
      if (map[e.category] === PETTY_SKIP) return; // owner marked this petty item as not a cost (refund to a customer)
      out.push({ branch: b, rawBranch: raw, pettyCategory: e.category || "อื่นๆ", category: map[e.category] || PETTY_CAT, amount: e.out });
    });
  });
  return out;
}

// read any uploaded / Drive file: xlsx (sales, petty cash) or CSV (statements, payroll)
async function importAny(buf, info) {
  if (buf[0] === 0x25 && buf[1] === 0x50 && buf[2] === 0x44 && buf[3] === 0x46) return importPdfStatement(buf, info); // "%PDF"
  if (buf[0] === 0x50 && buf[1] === 0x4B) { // "PK" = xlsx
    var wb = new ExcelJS.Workbook();
    try { await wb.xlsx.load(buf); } catch (e) { return { ok: false, error: "cannot open Excel file: " + e.message }; }
    if (wb.getWorksheet("รายการขาย")) return importSalesWb(wb, info);
    var ms = wb.getWorksheet("สรุป");
    if (ms && /medisense/i.test(String(xv(ms.getCell("A1").value) || "")) && /เงินสด/.test(String(xv(ms.getCell("A1").value) || ""))) return importMsCashWb(wb, info);
    var pc = wb.getWorksheet("รายการ");
    if (pc && /petty cash/i.test(String(xv(pc.getCell("A1").value) || ""))) return importPettyWb(wb, info);
    if (pc && /เงินสดหน้าร้าน|ลิ้นชัก|เก๊ะ|cash drawer/i.test(String(xv(pc.getCell("A1").value) || ""))) return importDrawerWb(wb, info);
    return { ok: false, skipped: true, error: "Excel file is not a sales, petty-cash or cash-drawer report" };
  }
  return importStatement(decodeText(buf), info);
}

// ── Daily sales e-mail ("รายงานประจำวัน LIV CLINIC"), sent here by a Google Apps Script in the owner's Gmail ──
// Only totals per branch: patients, revenue, cash / card / transfer. Used to estimate money coming into accounts.
const DAILY_DIR = path.join(DATA_DIR, "daily");
// "152,112.00 บาท" / "25 คน" → number
function numIn(v) { var m = /-?[\d,]+(?:\.\d+)?/.exec(String(v || "")); return m ? Number(m[0].replace(/,/g, "")) : null; }
function htmlText(h) { return String(h).replace(/<[^>]+>/g, " ").replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/\s+/g, " ").trim(); }
function parseDailyReport(html, subject) {
  var dm = /(\d{2})\/(\d{2})\/(\d{4})/.exec(subject || "") || /วันที่\s*(\d{2})\/(\d{2})\/(\d{4})/.exec(htmlText(html));
  if (!dm) return null;
  var date = dm[3] + "-" + dm[2] + "-" + dm[1];
  var branches = {};
  var B = function(name) { return branches[name] || (branches[name] = { patients: null, revenue: null, cash: null, card: null, transfer: null }); };
  // each section = <h3>title</h3> followed by a table
  String(html).split(/<h3[^>]*>/i).slice(1).forEach(function(part) {
    var title = htmlText(part.split(/<\/h3>/i)[0]);
    var rows = (part.match(/<tr[\s\S]*?<\/tr>/gi) || []).map(function(tr) { return (tr.match(/<t[dh][^>]*>[\s\S]*?<\/t[dh]>/gi) || []).map(htmlText); });
    if (!rows.length) return;
    var head = rows[0];
    rows.slice(1).forEach(function(cells) {
      var name = cells[0];
      if (!name || /รวม/.test(name)) return; // total row
      if (/จำนวนคนไข้/.test(title)) B(name).patients = numIn(cells[1]);
      else if (/ช่องทาง/.test(title)) head.forEach(function(h, i) {
        if (/เงินสด/.test(h)) B(name).cash = numIn(cells[i]);
        else if (/บัตร/.test(h)) B(name).card = numIn(cells[i]);
        else if (/โอน/.test(h)) B(name).transfer = numIn(cells[i]);
      });
      else if (/รายรับแยกสาขา/.test(title)) B(name).revenue = numIn(cells[1]);
    });
  });
  return Object.keys(branches).length ? { date: date, branches: branches } : null;
}
// days in the last week (since the first report ever received) whose daily e-mail has not arrived, up to yesterday
function missingDailyDates(today) {
  if (!fs.existsSync(DAILY_DIR)) return [];
  var have = {}, first = null;
  fs.readdirSync(DAILY_DIR).forEach(function(f) { var d = f.slice(0, 10); if (/^\d{4}-\d{2}-\d{2}\.json$/.test(f)) { have[d] = true; if (!first || d < first) first = d; } });
  if (!first) return [];
  var out = [];
  for (var i = 7; i >= 1; i--) {
    var d = new Date(Date.parse(today + "T00:00:00Z") - i * 86400000).toISOString().slice(0, 10);
    if (d >= first && !have[d]) out.push(d);
  }
  return out;
}
function loadDaily(date) { var f = path.join(DAILY_DIR, date + ".json"); return fs.existsSync(f) ? JSON.parse(fs.readFileSync(f, "utf8")) : null; }

// which account each kind of sales money lands in, per branch (defaults guessed from the account list; owner can change)
var SALES_CHANNELS = ["transfer", "card", "cash"];
function acctKeyOf(a) { return a.bank + "_" + a.last4; }
function salesRouting(reg) {
  var saved = reg.salesRouting || {}, out = {};
  reg.branches.forEach(function(b) {
    var mine = reg.accounts.filter(function(a) { return a.branch === b && (a.type === "company" || a.type === "petty_cash"); });
    var pick = function(bank) { var a = mine.find(function(x) { return x.bank === bank; }); return a ? acctKeyOf(a) : null; };
    var guess = { transfer: pick("KBank"), card: pick("Krungsri") || pick("KBank"), cash: pick("GSB"), cardFeePct: 0 };
    out[b] = Object.assign(guess, saved[b] || {});
  });
  return out;
}

// ── Money-in check: POS takings vs what the bank statements show ──
// transfer: POS transfer per day vs money received on the branch's transfer account
// card: POS card vs merchant settlements a few days later → the bank's fee %
// cash: POS cash + other income into the drawer − petty-cash top-ups (taken from the drawer) − cash deposited = change of cash in the drawer
// owner's labels for statement money-in lines (settings.inflowRules = [{bank, type, desc, kind}]): desc "" = every line of that type
function descKey(d) { return String(d || "").toLowerCase().replace(/[0-9x*#:\/.,()\-]+/g, " ").replace(/\s+/g, " ").trim().split(" ").slice(0, 3).join(" "); }
function typeKey(t) { return String(t || "").replace(/\s+/g, " ").trim(); }
function inflowRule(l, rules) {
  var t = typeKey(l.type), dk = descKey(l.desc), best = null;
  (rules || []).forEach(function(r) {
    if (r.bank !== l.bank || r.type !== t) return;
    if (r.desc && dk.indexOf(r.desc) !== 0) return;
    if (!best || (r.desc || "").length > (best.desc || "").length) best = r;
  });
  return best;
}
function inflowKind(l, rules) {
  var r = inflowRule(l, rules);
  if (r) return r.kind;
  var t = (l.type || "") + " " + (l.desc || "");
  if (/ฝากเงินสด|cash ?dep|deposit by cash|cdm/i.test(t)) return "cash";
  if (/บัตร|card|edc|merchant|settle|ขาย/i.test(t)) return "card";
  if (/ฝาก/i.test(l.type || "")) return "cash";
  return "transfer";
}
function addDays(d, n) { return new Date(Date.parse(d + "T00:00:00Z") + n * 86400000).toISOString().slice(0, 10); }
function monthDays(ym) { var n = new Date(+ym.slice(0, 4), +ym.slice(5), 0).getDate(), out = []; for (var i = 1; i <= n; i++) out.push(ym + "-" + String(i).padStart(2, "0")); return out; }
function incomeCheck(y, m) {
  var ym = ymKey(y, m), reg = loadAccounts(), pnl = loadPnl(), st = loadStatements(), routing = salesRouting(reg), rules = loadSettings().inflowRules || [];
  var days = monthDays(ym), first = days[0], last = days[days.length - 1];
  var prev = prevMonthOf(y, m), S = salesByBranch(ym, reg, pnl), Sp = salesByBranch(ymKey(prev.y, prev.m), reg, pnl);
  var byKey = {};
  reg.accounts.forEach(function(a) { byKey[acctKeyOf(a)] = a; });
  var inflows = function(a, from, to) {
    return st.lines.filter(function(l) { return a && a.full && l.account === a.full && l.bank === a.bank && l.in > 0 && l.date >= from && l.date <= to && !counterpartyAccount(reg, l); })
      .map(function(l) { return { id: l.id, date: l.date, time: l.time || "", amount: l.in, kind: inflowKind(l, rules), type: l.type || "", desc: l.desc || "" }; })
      .filter(function(l) { return l.kind !== "ignore"; });
  };
  var covered = function(a, from, to) { return !!(a && a.full) && lineCovered(st, a.full, from) && lineCovered(st, a.full, to); };
  var posDay = function(b, ch, d) { var src = d.slice(0, 7) === ym ? S : Sp, B = src.data[b]; return B && B.byDay && B.byDay[d] ? B.byDay[d][ch] || 0 : 0; };
  var out = { ym: ym, salesFile: S.file, salesFull: S.fullMonth, transfer: [], card: [], cash: [] };
  // group branches by the account each channel lands in
  var groups = function(ch) {
    var g = {};
    reg.branches.forEach(function(b) { var k = routing[b] && routing[b][ch]; if (k && S.data[b]) (g[k] = g[k] || []).push(b); });
    return Object.keys(g).map(function(k) { return { key: k, acct: byKey[k], branches: g[k] }; });
  };
  // transfer: same day (a late-evening transfer can show the next day)
  groups("transfer").forEach(function(G) {
    var lines = inflows(G.acct, first, last).filter(function(l) { return l.kind === "transfer"; });
    var rows = days.map(function(d) {
      var pos = round2(G.branches.reduce(function(s, b) { return s + posDay(b, "transfer", d); }, 0));
      var bank = round2(lines.filter(function(l) { return l.date === d; }).reduce(function(s, l) { return s + l.amount; }, 0));
      return { date: d, pos: pos, bank: bank, diff: round2(bank - pos) };
    });
    var run = 0;
    rows.forEach(function(r) { run = round2(run + r.diff); r.running = run; });
    var pos = round2(rows.reduce(function(s, r) { return s + r.pos; }, 0)), bank = round2(rows.reduce(function(s, r) { return s + r.bank; }, 0));
    out.transfer.push({ account: acctLabelOf(G.acct), branches: G.branches, coverage: G.acct && G.acct.full ? statementCoverage(st, G.acct.full, ym) : "none",
      pos: pos, bank: bank, diff: round2(bank - pos), days: rows.filter(function(r) { return Math.abs(r.diff) >= 1; }) });
  });
  // card: settlements arrive 0-3 days later; pick the delay that lines up best day by day
  groups("card").forEach(function(G) {
    var lines = inflows(G.acct, first, addDays(last, 5)).filter(function(l) { return l.kind === "card"; });
    var posOf = function(d) { return G.branches.reduce(function(s, b) { return s + posDay(b, "card", d); }, 0); };
    var bankOn = function(d) { return lines.filter(function(l) { return l.date === d; }).reduce(function(s, l) { return s + l.amount; }, 0); };
    var pos = round2(days.reduce(function(s, d) { return s + posOf(d); }, 0)), best = null;
    for (var lag = 0; lag <= 3; lag++) {
      var bank = round2(days.reduce(function(s, d) { return s + bankOn(addDays(d, lag)); }, 0));
      var fee = pos > 0 ? 1 - bank / pos : null;
      var err = days.reduce(function(s, d) { return s + Math.abs(bankOn(addDays(d, lag)) - posOf(d) * (1 - (fee || 0))); }, 0);
      if (!best || err < best.err) best = { lag: lag, bank: bank, fee: fee, err: err };
    }
    var cov = covered(G.acct, addDays(first, best.lag), addDays(last, best.lag));
    var feePct = best.fee === null ? null : Math.round(best.fee * 10000) / 100;
    out.card.push({ account: acctLabelOf(G.acct), branches: G.branches, coverage: cov ? "full" : (G.acct && G.acct.full ? statementCoverage(st, G.acct.full, ym) : "none"),
      pos: pos, bank: best.bank, lagDays: best.lag, feePct: feePct, fee: round2(pos - best.bank), setFeePct: G.branches.map(function(b) { return Number(routing[b].cardFeePct) || 0; })[0],
      odd: feePct !== null && (feePct < 0 || feePct > 4) });
  });
  // what the bank calls each kind of money in, per account used for sales — the owner says which is card / transfer / cash
  var used = {};
  reg.branches.forEach(function(b) { SALES_CHANNELS.forEach(function(ch) { var k = routing[b] && routing[b][ch]; if (k && byKey[k] && S.data[b]) (used[k] = used[k] || {})[ch] = (used[k][ch] || []).concat([b]); }); });
  out.labels = Object.keys(used).map(function(k) {
    var a = byKey[k], g = {};
    if (!a.full) return null;
    st.lines.filter(function(l) { return l.account === a.full && l.bank === a.bank && l.in > 0 && l.date >= first && l.date <= last && !counterpartyAccount(reg, l); }).forEach(function(l) {
      var key = typeKey(l.type) + "|" + descKey(l.desc), x = g[key] || (g[key] = { type: typeKey(l.type), desc: descKey(l.desc), sample: l.desc || "", count: 0, amount: 0 });
      x.count++; x.amount = round2(x.amount + l.in);
      var r = inflowRule(l, rules);
      x.kind = inflowKind(l, rules); x.rule = r ? { desc: r.desc || "", kind: r.kind } : null;
    });
    var groups = Object.values(g).sort(function(p, q) { return q.amount - p.amount; });
    var byType = {};
    groups.forEach(function(x) { var t = byType[x.type] || (byType[x.type] = { type: x.type, count: 0, amount: 0 }); t.count += x.count; t.amount = round2(t.amount + x.amount); });
    return { account: acctLabelOf(a), bank: a.bank, channels: Object.keys(used[k]), types: Object.values(byType).sort(function(p, q) { return q.amount - p.amount; }),
      groups: groups.slice(0, 30), more: groups.length > 30 ? { count: groups.slice(30).reduce(function(x, y) { return x + y.count; }, 0), amount: round2(groups.slice(30).reduce(function(x, y) { return x + y.amount; }, 0)) } : null };
  }).filter(Boolean);
  // transfer + card together per account: right even while the bank's labels are not sorted out yet (card fees make bank a little lower)
  out.combined = Object.keys(used).filter(function(k) { return used[k].transfer || used[k].card; }).map(function(k) {
    var a = byKey[k], pos = 0;
    ["transfer", "card"].forEach(function(ch) { (used[k][ch] || []).forEach(function(b) { pos += days.reduce(function(x, d) { return x + posDay(b, ch, d); }, 0); }); });
    var bank = round2(inflows(a, first, last).filter(function(l) { return l.kind !== "cash"; }).reduce(function(x, l) { return x + l.amount; }, 0));
    pos = round2(pos);
    return { account: acctLabelOf(a), channels: ["transfer", "card"].filter(function(ch) { return used[k][ch]; }), branches: [].concat(used[k].transfer || [], used[k].card || []).filter(function(v, i, arr) { return arr.indexOf(v) === i; }),
      coverage: a.full ? statementCoverage(st, a.full, ym) : "none", pos: pos, bank: bank, diff: round2(bank - pos), pct: pos > 0 ? Math.round((bank / pos - 1) * 10000) / 100 : null };
  });
  // cash: front-desk drawer per branch. Petty cash is a separate box topped up FROM the drawer,
  // so the drawer loses the top-ups ("เติมเงิน (หักเงินสดหน้าร้าน)"), not the petty spending.
  var P = loadPetty(), DR = loadDrawer(), okStatus = function(e) { return !e.status || /สำเร็จ|อนุมัติ/.test(e.status); };
  reg.branches.forEach(function(b) {
    var k = routing[b] && routing[b].cash, a = k && byKey[k];
    if (!S.data[b]) return;
    var topup = {}, other = {}, spent = 0, refunds = [];
    Object.keys(P.branches).forEach(function(raw) {
      if (mapPosBranch(raw, reg, pnl) !== b) return;
      Object.values(P.branches[raw].entries).forEach(function(e) {
        if (!e.date || e.date < first || e.date > last || e.status !== "สำเร็จ") return;
        if (/เติม/.test(e.type) && !/โอน/.test(e.type) && e.in > 0) topup[e.date] = (topup[e.date] || 0) + e.in;
        if (/รายจ่าย/.test(e.type) && e.out > 0 && REFUND_RE.test(e.category || "")) refunds.push({ date: e.date, amount: e.out, item: e.category });
        if (/รายจ่าย/.test(e.type) && e.out > 0) spent += e.out;
        if (e.other > 0) other[e.date] = (other[e.date] || 0) + e.other;
      });
    });
    var sumObj = function(o) { return round2(Object.values(o).reduce(function(x, v) { return x + v; }, 0)); };
    var deps = inflows(a, addDays(first, -1), addDays(last, 5)).filter(function(l) { return l.kind === "cash"; });
    var monthDeps = deps.filter(function(l) { return l.date >= first && l.date <= last; });
    var hand = 0, sinceIn = 0, sinceOut = 0, lastDep = null, rounds = [];
    days.forEach(function(d) {
      // a deposit on day d holds cash taken up to the day before
      monthDeps.filter(function(l) { return l.date === d; }).forEach(function(l) {
        rounds.push({ date: d, deposited: l.amount, collected: round2(sinceIn), spent: round2(sinceOut), expected: round2(sinceIn - sinceOut), diff: round2(l.amount - (sinceIn - sinceOut)) });
        hand = round2(hand - l.amount); sinceIn = 0; sinceOut = 0; lastDep = d;
      });
      var cin = posDay(b, "cash", d) + (other[d] || 0), cout = topup[d] || 0;
      hand = round2(hand + cin - cout); sinceIn += cin; sinceOut += cout;
    });
    var posCash = round2(days.reduce(function(x, d) { return x + posDay(b, "cash", d); }, 0));
    var row = { branch: b, account: a ? acctLabelOf(a) : null, coverage: a && a.full ? statementCoverage(st, a.full, ym) : "none",
      posCash: posCash, otherIn: sumObj(other), topups: sumObj(topup), deposited: round2(monthDeps.reduce(function(x, l) { return x + l.amount; }, 0)),
      pettySpent: round2(spent), refunds: refunds, lastDeposit: lastDep,
      daysSinceDeposit: lastDep ? Math.round((Date.parse(last) - Date.parse(lastDep)) / 86400000) : null, rounds: rounds, drawer: null };
    row.movement = round2(row.posCash + row.otherIn - row.topups - row.deposited);
    // drawer report (when MediSense exports it): recorded deposits vs the bank, drawer takings vs the sales report, balance
    var raws = Object.keys(DR.branches).filter(function(raw) { return mapPosBranch(raw, reg, pnl) === b; });
    if (raws.length) {
      var ents = [].concat.apply([], raws.map(function(raw) { return Object.values(DR.branches[raw].entries); }))
        .filter(okStatus).sort(function(x, y) { return x.date.localeCompare(y.date); });
      var inMonth = ents.filter(function(e) { return e.date >= first && e.date <= last; });
      if (inMonth.length) {
        var before = ents.filter(function(e) { return e.date < first; }), upto = ents.filter(function(e) { return e.date <= last; });
        var startPer = [].concat.apply([], raws.map(function(raw) { return DR.branches[raw].periods; })).filter(function(p) { return p.from <= first && p.to >= first; })[0];
        var opening = before.length ? before[before.length - 1].balance : (startPer ? startPer.opening : null), closing = upto.length ? upto[upto.length - 1].balance : null;
        var sumK = function(kind, f) { return round2(inMonth.filter(function(e) { return e.kind === kind; }).reduce(function(x, e) { return x + (e[f] || 0); }, 0)); };
        var salesNet = round2(sumK("sale", "in") - sumK("sale", "out")); // MediSense day rows carry cancelled / refunded receipts as "out"
        var usedL = {}, recDeps = inMonth.filter(function(e) { return e.kind === "deposit"; }).map(function(e) {
          var hit = deps.find(function(l) { return !usedL[l.id] && Math.abs(l.amount - e.out) < 0.01 && l.date >= addDays(e.date, -1) && l.date <= addDays(e.date, 5); });
          if (hit) usedL[hit.id] = true;
          return { date: e.date, amount: e.out, detail: e.detail || e.category, bankDate: hit ? hit.date : null };
        });
        var srcPer = [].concat.apply([], raws.map(function(raw) { return DR.branches[raw].periods; })).filter(function(p) { return p.from <= last && p.to >= first; });
        row.drawer = { source: srcPer.some(function(p) { return p.source === "medisense"; }) ? "medisense" : "file", opening: opening, closing: closing, sales: salesNet, topups: sumK("topup", "out"), deposits: sumK("deposit", "out"),
          otherIn: sumK("other_in", "in"), topupsDiff: round2(sumK("topup", "out") - row.topups),
          salesDiff: round2(salesNet - posCash),
          recordedNotInBank: recDeps.filter(function(x) { return !x.bankDate; }),
          bankNotRecorded: monthDeps.filter(function(l) { return !usedL[l.id]; }).map(function(l) { return { date: l.date, amount: l.amount }; }),
          expectedClosing: opening === null ? null : round2(opening + row.posCash + row.otherIn - row.topups - row.deposited) };
        if (row.drawer.expectedClosing !== null && closing !== null) row.drawer.closingDiff = round2(closing - row.drawer.expectedClosing);
      }
    }
    out.cash.push(row);
  });
  return out;
}
// keyword → category rules (checked before the recipient memory)
app.get("/api/cat-rules", auth, function(req, res) { res.json({ rules: catRules(), categories: loadCategories() }); });
app.post("/api/cat-rules", auth, function(req, res) {
  if (!Array.isArray(req.body.rules)) return res.status(400).json({ error: "rules required" });
  var cats = loadCategories(), seen = {};
  var rules = req.body.rules.map(function(r) { return { match: String((r && r.match) || "").trim().toLowerCase().slice(0, 60), category: r && r.category }; })
    .filter(function(r) { if (!r.match || cats.indexOf(r.category) === -1 || seen[r.match]) return false; seen[r.match] = true; return true; }).slice(0, 200);
  var s = loadSettings(); s.catRules = rules; saveSettings(s);
  res.json({ ok: true, rules: rules });
});
// label a kind of statement money-in line: {bank, type, desc ("" = whole type), kind: card|transfer|cash|ignore|"" (remove)}
app.post("/api/inflow-rule", auth, function(req, res) {
  var b = req.body || {}, kind = String(b.kind || "");
  if (!b.bank || b.type === undefined) return res.status(400).json({ error: "bank and type required" });
  if (kind && ["card", "transfer", "cash", "ignore"].indexOf(kind) === -1) return res.status(400).json({ error: "bad kind" });
  var r = { bank: String(b.bank), type: typeKey(b.type), desc: descKey(b.desc || "") };
  var s = loadSettings();
  s.inflowRules = (s.inflowRules || []).filter(function(x) { return !(x.bank === r.bank && x.type === r.type && (x.desc || "") === r.desc); });
  if (kind) { r.kind = kind; s.inflowRules.push(r); }
  saveSettings(s);
  res.json({ ok: true, rules: s.inflowRules });
});
app.get("/api/income-check", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  res.json(incomeCheck(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m));
});

// ── Rough account balances: last statement closing − slips paid out since (+ our own transfers in) ──
// Money coming in after the statement (sales, deposits) is not known until the next statement, so this runs low.
function balanceEstimate(nowMs) {
  var today = bkkNow(nowMs).date;
  var reg = loadAccounts(), st = loadStatements(), all = loadPayments(), pnl = loadPnl(), routing = salesRouting(reg);
  var rows = [], total = 0, counted = 0;
  reg.accounts.forEach(function(a) {
    if (a.type !== "company" && a.type !== "petty_cash") return;
    var files = !a.full ? [] : Object.values(st.files).filter(function(f) {
      return f.account === a.full && f.bank === a.bank && f.period && f.period.to <= today && typeof f.closing === "number";
    }).sort(function(x, y) { return x.period.to.localeCompare(y.period.to) || String(x.importedAt).localeCompare(String(y.importedAt)); });
    var base = files.pop();
    if (!base) { if (a.branch) rows.push({ label: acctLabelOf(a), base: null }); return; } // no branch + no statement = probably a misread account
    var paid = 0, paidN = 0, got = 0, gotN = 0;
    all.forEach(function(p) {
      if (!p.transaction_date || p.transaction_date <= base.period.to || p.transaction_date > today) return;
      var amt = Number(p.amount) || 0;
      if (findAccount(reg, p.bank_from, p.account_from) === a) { paid += amt; paidN++; }
      else if (findAccount(reg, p.bank_to, p.account_to) === a) { got += amt; gotN++; }
    });
    // sales money for this account from the daily reports, days after the statement up to yesterday
    var sales = 0, salesDays = 0, key = acctKeyOf(a);
    if (fs.existsSync(DAILY_DIR)) fs.readdirSync(DAILY_DIR).forEach(function(fn) {
      var d = fn.slice(0, 10);
      if (!/^\d{4}-\d{2}-\d{2}\.json$/.test(fn) || d <= base.period.to || d >= today) return;
      var rep = loadDaily(d), counted0 = false;
      Object.keys(rep.branches).forEach(function(raw) {
        var b = mapPosBranch(raw, reg, pnl), r = b && routing[b];
        if (!r) return;
        SALES_CHANNELS.forEach(function(ch) {
          var v = rep.branches[raw][ch];
          if (r[ch] !== key || !(v > 0)) return;
          sales += ch === "card" ? v * (1 - (Number(r.cardFeePct) || 0) / 100) : v;
          counted0 = true;
        });
      });
      if (counted0) salesDays++;
    });
    var est = round2(base.closing - paid + got + sales);
    total += est; counted++;
    rows.push({ label: acctLabelOf(a), base: base.closing, baseDate: base.period.to, paid: round2(paid), paidN: paidN, got: round2(got), gotN: gotN, sales: round2(sales), salesDays: salesDays, estimate: est });
  });
  return { date: today, rows: rows, total: round2(total), counted: counted };
}
function thShortDate(iso) {
  var m = ["ม.ค.","ก.พ.","มี.ค.","เม.ย.","พ.ค.","มิ.ย.","ก.ค.","ส.ค.","ก.ย.","ต.ค.","พ.ย.","ธ.ค."];
  return +iso.slice(8, 10) + " " + m[+iso.slice(5, 7) - 1] + (iso.slice(0, 4) === String(new Date().getFullYear()) ? "" : " " + iso.slice(0, 4));
}
function balanceText(nowMs) {
  var B = balanceEstimate(nowMs);
  var L = ["💰 เงินในบัญชีโดยประมาณ ณ " + thShortDate(B.date) + " " + B.date.slice(0, 4)];
  B.rows.forEach(function(r) {
    if (r.base === null) { L.push("• " + r.label + ": — ยังไม่มี statement"); return; }
    L.push("• " + r.label + ": " + baht(r.estimate));
    L.push("   (statement " + thShortDate(r.baseDate) + " " + baht(r.base) + (r.paidN ? " − สลิป " + r.paidN + " รายการ " + baht(r.paid) : "") + (r.gotN ? " + โอนเข้าจากบัญชีเรา " + baht(r.got) : "") +
      (r.salesDays ? " + ยอดขายเข้า " + r.salesDays + " วัน " + baht(r.sales) : "") + ")");
  });
  if (!B.rows.length) L.push("ยังไม่มีบัญชีในระบบ");
  L.push("🏦 รวม " + B.counted + " บัญชีที่มี statement: " + baht(B.total));
  L.push(B.rows.some(function(r) { return r.salesDays; })
    ? "ℹ️ เงินเข้า = ยอดขายจากรายงานประจำวัน (บัตรหักค่าธรรมเนียมตามที่ตั้งไว้) · ยังไม่รวมเงินเข้าอื่น ๆ — เป็นยอดคร่าว ๆ"
    : "⚠️ นับเฉพาะเงินออกตามสลิป ยังไม่รวมเงินเข้าหลังวันที่ statement (ยอดขาย เงินฝาก) — ยอดจริงน่าจะสูงกว่านี้");
  return L.join("\n");
}

// ── Report 2 (5th of the month): overview / P&L, once every document is in ──
function opBranchesOf(reg, pnl) { return reg.branches.filter(function(b) { return pnl.hqBranches.indexOf(b) === -1; }); }
function pnlReadiness(y, m) {
  var ym = ymKey(y, m), reg = loadAccounts(), pnl = loadPnl();
  var op = opBranchesOf(reg, pnl);
  var r = { year: y, month: m, ym: ym };
  var sched = loadSchedule().months[ym] || {};
  r.expenseDone = !!sched.sentAt || checkMonth(y, m).ready;
  var S = salesByBranch(ym, reg, pnl);
  r.salesFile = S.file;
  r.salesMissing = S.file ? op.filter(function(b) { return !S.data[b]; }) : op.slice();
  r.salesPartial = !!S.file && !S.fullMonth;
  r.unmappedBranches = S.unmapped.slice();
  var petty = loadPetty();
  Object.keys(petty.branches).forEach(function(raw) { if (!mapPosBranch(raw, reg, pnl) && r.unmappedBranches.indexOf(raw) === -1) r.unmappedBranches.push(raw); });
  r.pettyMissing = op.filter(function(b) {
    var raws = Object.keys(petty.branches).filter(function(raw) { return mapPosBranch(raw, reg, pnl) === b; });
    return !raws.some(function(raw) { return pettyCoverage(raw, ym) === "full"; });
  });
  var pl = payrollPlan(y, m);
  r.payrollMissing = !pl.imported;
  r.payrollNotApplied = !!pl.imported && !pl.applied;
  r.ready = r.expenseDone && !r.salesMissing.length && !r.salesPartial && !r.unmappedBranches.length && !r.pettyMissing.length && !r.payrollMissing && !r.payrollNotApplied;
  return r;
}
function pnlReadinessText(r) {
  if (r.ready) return "✅ Overview " + thMonthRange(r.year, r.month) + " — เอกสารครบแล้ว";
  var L = ["⏳ Overview / กำไร " + thMonthRange(r.year, r.month) + " ยังออกไม่ได้", "ต้องมีให้ครบก่อน:"];
  if (!r.expenseDone) L.push("🧾 รีพอตค่าใช้จ่ายยังไม่ผ่าน (/check)");
  if (r.salesMissing.length) L.push("📊 รีพอตขาย: " + r.salesMissing.join(", "));
  if (r.salesPartial) L.push("📊 รีพอตขายยังไม่ครบทั้งเดือน");
  if (r.pettyMissing.length) L.push("💵 Petty cash: " + r.pettyMissing.join(", "));
  if (r.payrollMissing) L.push("👥 ไฟล์ payroll");
  if (r.payrollNotApplied) L.push("👥 ยังไม่กด Apply แบ่งเงินเดือนตามสาขา (แท็บ P&L)");
  if (r.unmappedBranches.length) L.push("🏢 ชื่อสาขาในรีพอตที่ยังไม่ได้จับคู่: " + r.unmappedBranches.join(", "));
  L.push("", "👉 " + BASE_URL + "/app (ใส่ไฟล์ใน Drive แล้วกด 🔄 หรืออัปโหลด)", "ครบแล้ว overview ออกเองภายใน ~10 นาที", "/overview send = ออกเลยแม้ยังไม่ครบ");
  return L.join("\n");
}
function overviewText(y, m, forced) {
  var P = pnlMonth(y, m);
  var line = function(b) { return "  • " + b.branch + ": รายได้ " + baht(b.revenue) + " · ต้นทุน " + baht(b.variable + b.fixed + b.unset) + " · กำไร " + baht(b.profit) + (b.profitPct !== null ? " (" + (b.profitPct * 100).toFixed(1) + "%)" : ""); };
  return [
    (forced ? "📊" : "📈") + " Overview " + thMonthRange(y, m) + " พร้อมแล้ว" + (forced ? " (ออกก่อนเอกสารครบ)" : ""),
    "📝 ร่างเพื่อตรวจสอบ ไม่ใช่งบการเงิน · รายได้ = รายได้ที่รับรู้ (บริการที่ทำแล้ว)"
  ].concat(P.branches.map(line)).concat([
    "🏦 รวม: รายได้ " + baht(P.company.revenue) + " · กำไร " + baht(P.company.profit) + (P.company.profitPct !== null ? " (" + (P.company.profitPct * 100).toFixed(1) + "%)" : ""),
    "", "📊 Dashboard: " + BASE_URL + "/app (แท็บ 💹 P&L)", "⬇️ Excel: " + reportLink(y, m)
  ]).join("\n");
}
async function sendOverviewReport(to, y, m, forced) {
  var pn = loadPnl(); snapshotAlloc(pn, ymKey(y, m)); savePnl(pn);
  await makeReport(y, m);
  await pushText(to, overviewText(y, m, forced));
}

// ── Month helpers / readiness check ────────────────────────────────────────
var TH_MONTHS = ["มกราคม","กุมภาพันธ์","มีนาคม","เมษายน","พฤษภาคม","มิถุนายน","กรกฎาคม","สิงหาคม","กันยายน","ตุลาคม","พฤศจิกายน","ธันวาคม"];
function thMonth(y, m) { return TH_MONTHS[m - 1] + " " + y; }
function thMonthRange(y, m) { return thMonth(y, m) + " (1–" + new Date(y, m, 0).getDate() + ")"; }
function prevMonthOf(y, m) { return m === 1 ? { y: y - 1, m: 12 } : { y: y, m: m - 1 }; }
function inMonth(p, y, m) {
  if (!p.transaction_date) return false;
  var d = parseISO(p.transaction_date);
  return d.getFullYear() === y && d.getMonth() + 1 === m;
}
function baht(n) { return "฿" + Number(n || 0).toLocaleString("th-TH", { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }

// Statement vs slips per account, minus what the readiness list already shows on its own:
// bank lines with no slip (bank > slips) and slips the bank never shows (slips > bank).
function unexplainedDiffs(y, m, rc) {
  rc = rc || reconMonth(y, m);
  var reg = loadAccounts(), all = loadPayments(), ym = ymKey(y, m);
  var notIn = {};
  rc.notInStatement.forEach(function(id) { notIn[id] = true; });
  return statsRecon(y, m).accounts.filter(function(a) { return a.coverage === "full"; }).map(function(a) {
    var noSlipOut = rc.noSlip.filter(function(l) { return l.account === a.full; }).reduce(function(s, l) { return s + (l.out || 0); }, 0);
    var acct = reg.accounts.find(function(x) { return x.full === a.full; });
    var notInAmt = all.filter(function(p) { return notIn[p.id] && (p.transaction_date || "").slice(0, 7) === ym && findAccount(reg, p.bank_from, p.account_from) === acct && classify(p, reg).kind === "expense"; })
      .reduce(function(s, p) { return s + (Number(p.amount) || 0); }, 0);
    return { label: a.label, full: a.full, diff: a.diff, unexplained: round2(a.diff + noSlipOut - notInAmt), slipsTotal: a.slipsTotal, stmtExpense: a.stmtExpense };
  });
}
function checkMonth(y, m) {
  var reg = syncAccounts();
  var all = loadPayments();
  var rows = all.filter(function(p) { return inMonth(p, y, m); });
  var r = { year: y, month: m, count: rows.length, missingBill: [], noCategory: [], pendingInternal: [], unassigned: [], noDate: [], inbox: loadInbox().length };
  var ua = {};
  rows.forEach(function(p) {
    var c = classify(p, reg);
    if (c.pending) r.pendingInternal.push(showId(p));
    if (c.kind === "internal") return;
    if (c.needsBill && !getBillFiles(p).length && !p.evidence_note && !p.no_bill_expected) r.missingBill.push(showId(p));
    if (!c.category) r.noCategory.push(showId(p));
    var acct = c.kind === "petty_cash" ? c.to : c.from;
    if (acct && !acct.branch) ua[acct.bank + " ****" + acct.last4] = true;
    else if (!acct && c.kind === "expense" && !(p.split && p.split.length)) ua["#" + showId(p) + " (ไม่รู้บัญชีต้นทาง)"] = true;
  });
  r.unassigned = Object.keys(ua);
  r.noDate = all.filter(function(p) { return !p.transaction_date; }).map(showId);
  r.suspectDate = suspectDates(all);
  r.duplicates = [];
  r.recipientUnclear = [];
  rows.forEach(function(p) {
    var d = duplicateOf(p, all);
    if (d) r.duplicates.push({ id: p.id, display_id: showId(p), of: showId(d), date: p.transaction_date, amount: Number(p.amount) || 0, recipient: p.recipient_name || "" });
    if (recipientLooksLikeSender(p, reg)) r.recipientUnclear.push(showId(p));
  });
  // bank statements: money out with no slip, slips the bank never shows, accounts without this month's statement
  var rc = reconMonth(y, m);
  r.stmtNoSlip = rc.noSlip.map(function(l) { return { id: l.id, date: l.date, time: l.time, amount: l.out, account: acctLabelOf(lineAccount(reg, l)), desc: l.desc, counterparty: l.counterparty, candidates: l.candidates }; });
  r.notInStatement = rc.notInStatement.map(function(id) { var p = all.find(function(x) { return x.id === id; }); return p ? showId(p) : String(id); });
  r.missingStatements = rc.missingStatements;
  // per account: slips must add up to the statement (the bank is the truth) — only the part not already listed above
  var okd = (loadSettings().reconOk || {});
  // categories that look wrong (does not block "ready" — a hint to check)
  var cfx = catFlagCtx(all);
  r.catFlags = [];
  rows.forEach(function(p) {
    var c = classify(p, reg);
    if (c.kind === "internal") return;
    var f = catFlag(p, cfx);
    if (f) r.catFlags.push({ id: p.id, display_id: showId(p), date: p.transaction_date, amount: Number(p.amount) || 0, recipient: p.recipient_name || "", purpose: p.purpose || "",
      category: p.category, source: p.category_source || null, suggest: f.suggest, why: f.why });
  });
  r.stmtDiff = unexplainedDiffs(y, m, rc).filter(function(a) {
    if (Math.abs(a.unexplained) < 1) return false;
    var k = okd[ymKey(y, m) + "|" + a.full];
    return !(k && Math.abs(k.diff - a.unexplained) < 0.01);
  });
  r.ready = !r.stmtDiff.length && !r.missingBill.length && !r.noCategory.length && !r.pendingInternal.length && !r.unassigned.length && !r.noDate.length && !r.suspectDate.length && !r.duplicates.length && !r.recipientUnclear.length &&
    !r.stmtNoSlip.length && !r.notInStatement.length && !r.missingStatements.length;
  // numeric ids per problem + the records themselves (web page shows picture / details and fixes in place)
  var byShow = {};
  all.forEach(function(p) { byShow[showId(p)] = p; });
  var toIds = function(arr) { return arr.map(function(d) { return byShow[d] ? byShow[d].id : null; }).filter(function(x) { return x !== null; }); };
  r.items = {
    missingBill: toIds(r.missingBill), noCategory: toIds(r.noCategory), pendingInternal: toIds(r.pendingInternal),
    noDate: toIds(r.noDate), recipientUnclear: toIds(r.recipientUnclear), notInStatement: toIds(r.notInStatement),
    duplicates: r.duplicates.map(function(d) { return [d.id, byShow[d.of] ? byShow[d.of].id : null]; })
  };
  var need = {};
  Object.keys(r.items).forEach(function(k) { r.items[k].forEach(function(x) { [].concat(x).forEach(function(id) { if (id !== null) need[id] = true; }); }); });
  r.suspectDate.forEach(function(x) { need[x.id] = true; });
  r.catFlags.forEach(function(x) { need[x.id] = true; });
  r.slips = {};
  all.forEach(function(p) { if (need[p.id]) r.slips[p.id] = p; });
  return r;
}

function monthTotals(y, m) {
  var reg = loadAccounts();
  var rows = loadPayments().filter(function(p) { return inMonth(p, y, m); });
  var t = { count: rows.length, expense: 0, internal: 0, internalCount: 0, byBranch: {} };
  rows.forEach(function(p) {
    var c = classify(p, reg);
    if (c.kind === "internal") { t.internal += Number(p.amount) || 0; t.internalCount++; return; }
    c.alloc.forEach(function(a) { t.byBranch[a.branch] = (t.byBranch[a.branch] || 0) + a.amount; t.expense += a.amount; });
  });
  return t;
}

// ── P&L: revenue, fixed / variable costs, HQ cost sharing ─────────────────
// pnl.json = { costTypes: {category: type}, hqBranches: [name], months: { "YYYY-MM": { revenue: {branch: amount}, alloc: {mode, pct} } } }
// Each month keeps its own HQ-sharing setting, so changing it later never rewrites earlier months.
const PNL_FILE = path.join(DATA_DIR, "pnl.json");
var COST_TYPES = ["fixed", "variable", "capex", "unset"];
function loadPnl() {
  var d = loadJsonFile(PNL_FILE, null) || {};
  if (!d.costTypes) d.costTypes = {};
  if (!d.months) d.months = {};
  if (!Array.isArray(d.hqBranches)) {
    d.hqBranches = loadAccounts().branches.filter(function(b) { return /main|\bhq\b|head ?office|ส่วนกลาง|สำนักงานใหญ่/i.test(b); });
  }
  return d;
}
function savePnl(d) { fs.writeFileSync(PNL_FILE, JSON.stringify(d, null, 2)); }
// suggested type for the standard categories; anything else stays "unset" until the owner picks
function defaultCostType(cat) {
  var c = String(cat || "").toLowerCase();
  if (/rent|ค่าเช่า|salary|เงินเดือน|tax|sso|ประกันสังคม|utilit|ค่าน้ำ|ค่าไฟ|accounting|ค่าบัญชี/.test(c)) return "fixed";
  if (/medicine|ยา|doctor|หมอ|nursing|พยาบาล|bonus|โบนัส|commission|ค่าคอม|ค่ามือ|logistic|ขนส่ง/.test(c)) return "variable";
  if (/equipment|อุปกรณ์/.test(c)) return "capex";
  return "unset";
}
function costTypeOf(cat, pnl) {
  if (cat && pnl.costTypes[cat]) return pnl.costTypes[cat];
  return defaultCostType(cat);
}
function costYm(p) { return p.cost_month || (p.transaction_date || "").slice(0, 7); }
function addMonths(ym, n) { var y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + n; return ymKey(y + Math.floor(m / 12), (m % 12 + 12) % 12 + 1); }
// prepaid (rent, insurance …) with a number of months → an equal share in each month; otherwise the whole amount in its cost month
function costShares(p) {
  var n = parseInt(p.prepaid_months) || 0;
  if (p.prepaid && n >= 1) {
    var from = p.prepaid_from || costYm(p);
    if (/^\d{4}-\d{2}$/.test(from)) { var out = []; for (var i = 0; i < n; i++) out.push({ ym: addMonths(from, i), frac: 1 / n }); return out; }
  }
  return [{ ym: costYm(p), frac: 1 }];
}
function costShareIn(p, ym) { var h = costShares(p).filter(function(s) { return s.ym === ym; })[0]; return h ? h.frac : 0; }
// HQ share % per operating branch for one month (revenue mode = by that month's sales)
function allocFor(ym, pnl, opBranches, revenue) {
  var md = pnl.months[ym] || {};
  var a = md.alloc || { mode: "revenue" };
  var pct = {};
  if (a.mode === "custom" && a.pct) {
    opBranches.forEach(function(b) { pct[b] = Number(a.pct[b]) || 0; });
  } else {
    var rev = revenue || md.revenue || {};
    var tot = opBranches.reduce(function(s, b) { return s + (Number(rev[b]) || 0); }, 0);
    var mode = (a.mode === "equal" || tot <= 0) ? "equal" : "revenue";
    opBranches.forEach(function(b) { pct[b] = opBranches.length ? (mode === "equal" ? 100 / opBranches.length : (Number(rev[b]) || 0) / tot * 100) : 0; });
    a = { mode: a.mode === "equal" ? "equal" : "revenue", fallbackEqual: mode === "equal" && a.mode !== "equal" };
  }
  return { mode: a.mode, pct: pct, fallbackEqual: !!a.fallbackEqual, saved: !!md.alloc };
}
// freeze this month's sharing setting (called when revenue / setting for the month is saved)
function snapshotAlloc(pnl, ym) {
  if (!pnl.months[ym]) pnl.months[ym] = {};
  if (pnl.months[ym].alloc) return;
  var prev = Object.keys(pnl.months).filter(function(k) { return k < ym && pnl.months[k].alloc; }).sort().pop();
  var pa = prev ? pnl.months[prev].alloc : null;
  pnl.months[ym].alloc = pa && pa.mode === "custom" ? { mode: "custom", pct: Object.assign({}, pa.pct) } : { mode: pa ? pa.mode : "revenue" };
}

function pnlMonth(y, m) {
  var ym = ymKey(y, m);
  var reg = loadAccounts(), pnl = loadPnl();
  var hq = pnl.hqBranches.filter(function(b) { return reg.branches.indexOf(b) !== -1; });
  var op = reg.branches.filter(function(b) { return hq.indexOf(b) === -1; });
  var manualRev = (pnl.months[ym] || {}).revenue || {};
  var S = salesByBranch(ym, reg, pnl);
  // revenue = recognised revenue from the POS report; typed-in sales only when there is no report
  var rev = {}, revSource = {};
  op.forEach(function(b) {
    if (S.data[b]) { rev[b] = S.data[b].recognized; revSource[b] = "sales report"; }
    else if (Number(manualRev[b]) > 0) { rev[b] = Number(manualRev[b]); revSource[b] = "typed in"; }
  });
  var al = allocFor(ym, pnl, op, rev);
  function blank() { return { variable: 0, fixed: 0, unset: 0, capex: 0, cats: {} }; }
  var direct = {}, hqCost = blank(), unassigned = blank();
  op.forEach(function(b) { direct[b] = blank(); });
  function add(bucket, type, cat, amt) {
    bucket[type] += amt;
    var k = cat || "Uncategorized";
    if (!bucket.cats[k]) bucket.cats[k] = { amount: 0, type: type };
    bucket.cats[k].amount += amt;
  }
  // a branch whose petty-cash report is in: its spending counts from the report, so a bank top-up of its petty cash is just moving money
  var pettyIn = {};
  Object.keys(loadPetty().branches).forEach(function(raw) { var b = mapPosBranch(raw, reg, pnl); if (b && pettyCoverage(raw, ym) !== "none") pettyIn[b] = true; });
  var prepaidOpen = [];
  loadPayments().forEach(function(p) {
    var frac = costShareIn(p, ym);
    if (!frac) return;
    var c = classify(p, reg);
    if (c.kind === "internal") return;
    if (c.kind === "petty_cash" && pettyIn[c.toBranch]) return;
    if (p.prepaid && !(parseInt(p.prepaid_months) >= 1)) prepaidOpen.push(showId(p));
    var type = (p.cost_type && COST_TYPES.indexOf(p.cost_type) !== -1) ? p.cost_type : costTypeOf(c.category, pnl);
    c.alloc.forEach(function(a) {
      var bucket = direct[a.branch] || (hq.indexOf(a.branch) !== -1 ? hqCost : unassigned);
      add(bucket, type, c.category, a.amount * frac);
    });
  });
  // cash spent from the shop's petty cash (no slips)
  pettyCosts(ym, reg, pnl).forEach(function(e) {
    var bucket = (e.branch && direct[e.branch]) || (e.branch && hq.indexOf(e.branch) !== -1 ? hqCost : unassigned);
    add(bucket, costTypeOf(e.category, pnl), e.category, e.amount);
  });
  var r2 = function(n) { return Math.round(n * 100) / 100; };
  var branches = op.map(function(b) {
    var d = direct[b], share = (al.pct[b] || 0) / 100;
    var t = { variable: d.variable + hqCost.variable * share, fixed: d.fixed + hqCost.fixed * share, unset: d.unset + hqCost.unset * share, capex: d.capex + hqCost.capex * share };
    var cats = {};
    [[d.cats, 1], [hqCost.cats, share]].forEach(function(x) {
      Object.keys(x[0]).forEach(function(k) {
        if (!cats[k]) cats[k] = { amount: 0, type: x[0][k].type };
        cats[k].amount += x[0][k].amount * x[1];
      });
    });
    var revenue = Number(rev[b]) || 0;
    var sd = S.data[b];
    var cm = revenue - t.variable;
    var cmPct = revenue > 0 ? cm / revenue : null;
    var fixedAll = t.fixed + t.unset;
    var profit = cm - fixedAll;
    var be = cmPct && cmPct > 0 ? fixedAll / cmPct : null;
    return {
      branch: b, revenue: revenue, revenueSource: revSource[b] || null,
      billed: sd ? sd.sales : null, received: sd ? { cash: sd.cash, transfer: sd.transfer, card: sd.card, wallet: sd.wallet, online: sd.online } : null,
      deferredAdded: sd ? sd.deferredAdded : null, deferredUsed: sd ? sd.deferredUsed : null, bills: sd ? sd.bills : null,
      hqSharePct: r2(al.pct[b] || 0),
      hqShare: r2((hqCost.variable + hqCost.fixed + hqCost.unset) * share),
      variable: r2(t.variable), fixed: r2(t.fixed), unset: r2(t.unset), capex: r2(t.capex),
      cm: r2(cm), cmPct: cmPct, profit: r2(profit), profitPct: revenue > 0 ? profit / revenue : null,
      breakeven: be === null ? null : r2(be), mos: be !== null && revenue > 0 ? (revenue - be) / revenue : null,
      cats: Object.keys(cats).map(function(k) { return { category: k, type: cats[k].type, amount: r2(cats[k].amount), pctOfRevenue: revenue > 0 ? cats[k].amount / revenue : null }; })
        .sort(function(a, b2) { return b2.amount - a.amount; })
    };
  });
  var sum = function(f) { return r2(branches.reduce(function(s, b) { return s + b[f]; }, 0)); };
  var company = { revenue: sum("revenue"), variable: sum("variable"), fixed: sum("fixed"), unset: sum("unset"), capex: sum("capex"),
    billed: branches.some(function(b) { return b.billed !== null; }) ? r2(branches.reduce(function(s, b) { return s + (b.billed || 0); }, 0)) : null };
  // costs whose branch is unknown belong to no branch but are still the company's
  company.unassigned = r2(unassigned.variable + unassigned.fixed + unassigned.unset);
  company.profit = r2(company.revenue - company.variable - company.fixed - company.unset - company.unassigned);
  company.profitPct = company.revenue > 0 ? company.profit / company.revenue : null;
  var warnings = [];
  var missingRev = op.filter(function(b) { return !(Number(rev[b]) > 0); });
  if (missingRev.length) warnings.push("ยังไม่มีรายได้ (รีพอตขาย): " + missingRev.join(", "));
  if (S.unmapped.length) warnings.push("ชื่อสาขาในรีพอตขายที่ยังไม่ได้จับคู่: " + S.unmapped.join(", "));
  if (!op.length) warnings.push("ยังไม่มีสาขาที่มียอดขาย — ติ๊กสาขาส่วนกลาง (HQ) ใน Dashboard → Settings");
  if (company.unset > 0) warnings.push("มีค่าใช้จ่ายที่ยังไม่ได้เลือก Fixed/Variable " + baht(company.unset) + " (นับเป็น fixed ไปก่อน)");
  var unassignedTotal = unassigned.variable + unassigned.fixed + unassigned.unset + unassigned.capex;
  if (unassignedTotal > 0) warnings.push("ค่าใช้จ่ายที่ยังไม่รู้สาขา " + baht(unassignedTotal) + " ไม่อยู่ในสาขาใด (หักในยอดรวมบริษัทแล้ว)");
  if (prepaidOpen.length) warnings.push("⏳ จ่ายล่วงหน้าที่ยังไม่ได้ใส่จำนวนเดือน (ยังลงเต็มก้อน): " + idList(prepaidOpen));
  var refunds = pettyCosts(ym, reg, pnl).filter(function(e) { return REFUND_RE.test(e.pettyCategory); });
  if (refunds.length) warnings.push("💸 คืนเงินลูกค้าจากเงินสดย่อย " + baht(refunds.reduce(function(x, e) { return x + e.amount; }, 0)) + " ยังนับเป็นค่าใช้จ่าย (" + refunds.map(function(e) { return e.branch + " " + e.pettyCategory; }).filter(function(v, i, a) { return a.indexOf(v) === i; }).join(", ") +
    ") — ถ้ารายงานขายหักยอดนี้ไปแล้ว ให้ตั้งหมวดนี้เป็น \"ไม่ใช่ค่าใช้จ่าย\" ในกล่องหมวดเงินสดย่อย");
  if (al.fallbackEqual) warnings.push("ยังไม่มียอดขาย จึงหารต้นทุนส่วนกลางเท่า ๆ กันไปก่อน");
  return {
    ym: ym, year: y, month: m, branches: branches, company: company, hqBranches: hq, alloc: al,
    hqCost: { variable: r2(hqCost.variable), fixed: r2(hqCost.fixed), unset: r2(hqCost.unset), capex: r2(hqCost.capex) },
    unassigned: r2(unassignedTotal), warnings: warnings,
    salesFile: S.file,
    caveat: "รายได้ = รายได้ที่รับรู้จากรีพอตขาย · ต้นทุน = สลิป/statement + petty cash (จ่ายล่วงหน้าที่ใส่จำนวนเดือนแล้วจะหารรายเดือน) — ยังไม่รวมรายการบัตรเครดิตรายตัว ค่าเสื่อม และสต็อกยา"
  };
}
function idList(ids) { return ids.slice(0, 8).map(function(i) { return "#" + i; }).join(" ") + (ids.length > 8 ? " +" + (ids.length - 8) : ""); }
function readinessText(r) {
  if (r.ready) return "✅ " + thMonthRange(r.year, r.month) + " ครบแล้ว — " + r.count + " รายการ" + (r.inbox ? "\n📥 Inbox ค้าง " + r.inbox + " รูป (ไม่บล็อก)" : "");
  var lines = ["⏳ Report ค่าใช้จ่าย " + thMonthRange(r.year, r.month) + " ยังออกไม่ได้", "ต้องเคลียร์ก่อน:"];
  if (r.missingBill.length) lines.push("⚠️ ขาดบิล/note: " + r.missingBill.length + " — " + idList(r.missingBill));
  if (r.noCategory.length) lines.push("🏷 ยังไม่จัดหมวด: " + r.noCategory.length + " — " + idList(r.noCategory));
  if (r.noDate.length) lines.push("📅 ไม่มีวันที่: " + r.noDate.length + " — " + idList(r.noDate));
  if (r.duplicates.length) lines.push("♊ อาจซ้ำ: " + r.duplicates.length + " — " + r.duplicates.slice(0, 6).map(function(d) { return "#" + d.display_id + "=#" + d.of; }).join(" ") + (r.duplicates.length > 6 ? " +" + (r.duplicates.length - 6) : ""));
  if (r.recipientUnclear.length) lines.push("❓ ผู้รับไม่ชัด: " + r.recipientUnclear.length + " — " + idList(r.recipientUnclear));
  if (r.stmtNoSlip.length) lines.push("🏦 มีใน statement แต่ไม่มีสลิป: " + r.stmtNoSlip.length + " รายการ (" + baht(r.stmtNoSlip.reduce(function(s, l) { return s + l.amount; }, 0)) + ")");
  if (r.notInStatement.length) lines.push("🔍 สลิปที่ไม่เจอใน statement: " + r.notInStatement.length + " — " + idList(r.notInStatement));
  if (r.missingStatements.length) lines.push("📄 ยังไม่มี statement: " + r.missingStatements.join(", "));
  if ((r.stmtDiff || []).length) lines.push("🧮 ยอดสลิปไม่ตรงกับ statement (ยังไม่รู้สาเหตุ): " + r.stmtDiff.map(function(a) { return a.label.split(" · ")[0] + " " + (a.unexplained > 0 ? "+" : "") + baht(a.unexplained); }).join(", "));
  if (r.suspectDate.length) lines.push("📅 ปีน่าสงสัย (ห่างจากวันอัปโหลด): " + r.suspectDate.length + " — " + idList(r.suspectDate.map(function(x) { return x.display_id; })));
  if (r.unassigned.length) lines.push("🆕 บัญชียังไม่ระบุสาขา: " + r.unassigned.slice(0, 5).join(", ") + (r.unassigned.length > 5 ? " +" + (r.unassigned.length - 5) : ""));
  if (r.pendingInternal.length) lines.push("🔁 รอยืนยันโอนภายใน: " + r.pendingInternal.length + " — " + idList(r.pendingInternal));
  if (r.inbox) lines.push("📥 Inbox ค้าง " + r.inbox + " รูป (ไม่บล็อก)");
  lines.push("", "👉 " + BASE_URL + "/app", "ทำครบแล้ว report ออกเองภายใน ~10 นาที", "/report send = ออกเลยแม้ยังไม่ครบ");
  return lines.join("\n");
}
function reportReadyText(y, m, forced) {
  var t = monthTotals(y, m);
  var br = Object.entries(t.byBranch).sort(function(a, b) { return b[1] - a[1]; })
    .map(function(e) { return "  • " + e[0] + ": " + baht(e[1]); });
  return [
    (forced ? "📊" : "✅") + " Report ค่าใช้จ่าย " + thMonthRange(y, m) + " พร้อมแล้ว" + (forced ? " (ออกก่อนเคลียร์ครบ)" : ""),
    "📋 " + t.count + " รายการ",
    "💰 ค่าใช้จ่ายจริง: " + baht(t.expense),
    t.internalCount ? "🔁 โอนภายใน (ไม่นับ): " + t.internalCount + " รายการ " + baht(t.internal) : null,
    br.length ? "🏢 แยกสาขา:\n" + br.join("\n") : null,
    "",
    "⬇️ Download Excel:",
    reportLink(y, m),
    "(ลิงก์ใช้ได้ " + LINK_DAYS_REPORT + " วัน · หลังจากนั้นโหลดได้ที่ /app → Report)"
  ].filter(function(l) { return l !== null; }).join("\n");
}

async function makeReport(year, month) {
  const all = loadPayments();
  const rows = all.filter(function(p) {
    if (!p.transaction_date) return false;
    const d = parseISO(p.transaction_date);
    return d.getFullYear() === year && d.getMonth() + 1 === month;
  });
  const wb = new ExcelJS.Workbook();
  const label = format(new Date(year, month - 1), "MMMM yyyy");
  const grandTotal = rows.reduce(function(s,p) { return s+(Number(p.amount)||0); }, 0);
  const baseUrl = BASE_URL;
  const reg = loadAccounts();
  const cls = {};
  rows.forEach(function(p) { cls[p.id] = classify(p, reg); });
  const internalRows = rows.filter(function(p) { return cls[p.id].kind === "internal"; });
  const expenseRows = rows.filter(function(p) { return cls[p.id].kind !== "internal"; });
  const expenseTotal = expenseRows.reduce(function(s,p) { return s+(Number(p.amount)||0); }, 0);
  const internalTotal = grandTotal - expenseTotal;
  function acctLabel(a) { return a ? (a.bank+" ****"+a.last4+(a.label?" "+a.label:"")) : ""; }
  function kindLabel(c) { return c.kind === "internal" ? "🔁 Internal" : (c.kind === "petty_cash" ? "💵 Petty cash" : ""); }
  function branchText(c) { return c.kind === "internal" ? "" : c.alloc.map(function(a){ return c.alloc.length>1 ? a.branch+" "+a.amount.toLocaleString("th-TH") : a.branch; }).join(" / "); }
  var TYPE_LABEL = { company: "Company", petty_cash: "Petty cash", personal: "Personal", external: "External" };

  const s1 = wb.addWorksheet("All Transactions");
  s1.mergeCells("A1:Q1");
  var t1 = s1.getCell("A1");
  t1.value = "Payment Report — " + label;
  t1.font = { size: 14, bold: true, color: { argb: "FFFFFFFF" } };
  t1.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1565C0" } };
  t1.alignment = { horizontal: "center" };
  s1.getRow(1).height = 30;
  styleHdr(s1.addRow(["#","Date","Time","Amount (฿)","From Bank","Acct","To Bank","Acct","Recipient","Purpose","Category","Ref","Type","Evidence","Branch","Acct type","Internal"]), "FF0D47A1");
  rows.forEach(function(p, i) {
    var c = cls[p.id];
    var ev = c.kind === "internal" ? "—" : (getBillFiles(p).length?("✅ "+getBillFiles(p).length):(p.evidence_note?"📝":(p.no_bill_expected?"➖":(c.kind==="petty_cash"?"—":"⚠️"))));
    var row = s1.addRow([showId(p),p.transaction_date||"",p.transaction_time||"",Number(p.amount)||0,p.bank_from||"",p.account_from||"",p.bank_to||"",p.account_to||"",p.recipient_name||"",p.purpose||"",c.category||"",p.reference_number||"",(p.slip_type||"").replace(/_/g," "),ev,branchText(c),c.from?TYPE_LABEL[c.from.type]||"":"",kindLabel(c)]);
    if (i%2===0) row.eachCell(function(cc){cc.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFF3F8FF"}};});
    if (c.kind === "internal") row.eachCell(function(cc){cc.font={color:{argb:"FF9E9E9E"},italic:true};});
    row.getCell(4).numFmt="#,##0.00"; row.getCell(4).font={bold:true,color:{argb:c.kind==="internal"?"FF9E9E9E":"FF1565C0"}}; row.height=20;
  });
  var tr=s1.addRow(["","TOTAL EXPENSE","",expenseTotal,"(excl. internal transfers)"]);
  tr.getCell(4).numFmt="#,##0.00"; tr.getCell(4).font={bold:true,size:13};
  tr.eachCell(function(c){c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF9C4"}};});
  if (internalRows.length) {
    var tri=s1.addRow(["","Internal (not counted)","",internalTotal,internalRows.length+" transfer(s)"]);
    tri.getCell(4).numFmt="#,##0.00"; tri.eachCell(function(c){c.font={italic:true,color:{argb:"FF757575"}};});
    var trg=s1.addRow(["","All money out","",grandTotal]);
    trg.getCell(4).numFmt="#,##0.00"; trg.eachCell(function(c){c.font={italic:true,color:{argb:"FF757575"}};});
  }
  s1.columns=[{width:9},{width:12},{width:7},{width:14},{width:15},{width:11},{width:15},{width:11},{width:20},{width:28},{width:20},{width:16},{width:15},{width:10},{width:22},{width:12},{width:12}];
  s1.views=[{state:"frozen",ySplit:2}];

  const s2 = wb.addWorksheet("Summary");
  s2.mergeCells("A1:D1");
  var t2=s2.getCell("A1"); t2.value="Summary — "+label;
  t2.font={size:13,bold:true,color:{argb:"FFFFFFFF"}}; t2.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF1565C0"}}; t2.alignment={horizontal:"center"}; s2.getRow(1).height=28;
  s2.addRow([]);
  var k1=s2.addRow(["💰 Real expense (excl. internal transfers)",expenseRows.length,expenseTotal,""]);
  k1.getCell(3).numFmt="#,##0.00"; k1.eachCell(function(c){c.font={bold:true,size:12};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF9C4"}};});
  var k2=s2.addRow(["🔁 Internal transfers (not counted)",internalRows.length,internalTotal,""]);
  k2.getCell(3).numFmt="#,##0.00"; k2.eachCell(function(c){c.font={italic:true,color:{argb:"FF757575"}};});
  s2.addRow([]);
  function summaryTable(title, map, total) {
    styleHdr(s2.addRow([title,"Transactions","Total (฿)","% of Total"]),"FF0D47A1");
    Object.entries(map).sort(function(a,b){return b[1].sum-a[1].sum;}).forEach(function(e,i){
      var pct=total>0?(e[1].sum/total*100).toFixed(1)+"%":"0%";
      var row=s2.addRow([e[0],e[1].count,e[1].sum,pct]);
      row.getCell(3).numFmt="#,##0.00"; row.getCell(3).font={bold:true,color:{argb:"FF1565C0"}};
      if(i%2===0) row.eachCell(function(c){c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFF8FBFF"}};});
    });
    return total;
  }
  function totalRow(count, total) {
    var r=s2.addRow(["TOTAL",count,total,"100%"]);
    r.getCell(3).numFmt="#,##0.00"; r.eachCell(function(c){c.font={bold:true};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF9C4"}};});
    s2.addRow([]); s2.addRow([]);
  }
  var brMap={};
  expenseRows.forEach(function(p){ cls[p.id].alloc.forEach(function(a){ if(!brMap[a.branch])brMap[a.branch]={count:0,sum:0}; brMap[a.branch].count++; brMap[a.branch].sum+=a.amount; }); });
  summaryTable("Branch (expense)", brMap, expenseTotal); totalRow(expenseRows.length, expenseTotal);
  var purMap={};
  expenseRows.forEach(function(p){var k=cls[p.id].category||"Uncategorized"; if(!purMap[k])purMap[k]={count:0,sum:0}; purMap[k].count++; purMap[k].sum+=Number(p.amount)||0;});
  summaryTable("Category (expense)", purMap, expenseTotal); totalRow(expenseRows.length, expenseTotal);
  var acctMap={};
  rows.forEach(function(p){var k=normalizeBank(p.bank_from)+" ****"+(p.account_from||"????"); if(!acctMap[k])acctMap[k]={count:0,sum:0}; acctMap[k].count++; acctMap[k].sum+=Number(p.amount)||0;});
  summaryTable("Bank Account (all money out, incl. internal)", acctMap, grandTotal); totalRow(rows.length, grandTotal);
  s2.columns=[{width:42},{width:14},{width:18},{width:12}];

  // Branch × Category: which branch spends what
  const s3 = wb.addWorksheet("Branch x Category");
  var brNames = Object.keys(brMap).sort(function(a,b){ return brMap[b].sum-brMap[a].sum; });
  var grid = {};
  expenseRows.forEach(function(p){
    var cat = cls[p.id].category || "Uncategorized";
    if (!grid[cat]) grid[cat] = {};
    cls[p.id].alloc.forEach(function(a){ grid[cat][a.branch] = (grid[cat][a.branch]||0) + a.amount; });
  });
  var lastCol = String.fromCharCode(65 + Math.min(brNames.length + 1, 25));
  s3.mergeCells("A1:" + lastCol + "1");
  var t3=s3.getCell("A1"); t3.value="Branch × Category — "+label+" (excl. internal transfers)";
  t3.font={size:13,bold:true,color:{argb:"FFFFFFFF"}}; t3.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF1565C0"}}; t3.alignment={horizontal:"center"}; s3.getRow(1).height=28;
  s3.addRow([]);
  styleHdr(s3.addRow(["Category"].concat(brNames).concat(["Total (฿)"])),"FF0D47A1");
  var cats = Object.keys(grid).sort(function(a,b){ return (purMap[b]?purMap[b].sum:0)-(purMap[a]?purMap[a].sum:0); });
  cats.forEach(function(cat, i){
    var vals = brNames.map(function(b){ return grid[cat][b] || 0; });
    var row = s3.addRow([cat].concat(vals).concat([vals.reduce(function(s,v){return s+v;},0)]));
    for (var ci=2; ci<=brNames.length+2; ci++) row.getCell(ci).numFmt="#,##0.00";
    row.getCell(brNames.length+2).font={bold:true};
    if(i%2===0) row.eachCell(function(c){c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFF8FBFF"}};});
  });
  var bt = s3.addRow(["TOTAL"].concat(brNames.map(function(b){ return brMap[b].sum; })).concat([expenseTotal]));
  for (var bci=2; bci<=brNames.length+2; bci++) bt.getCell(bci).numFmt="#,##0.00";
  bt.eachCell(function(c){c.font={bold:true};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF9C4"}};});
  s3.addRow([]);
  styleHdr(s3.addRow(["% of branch"].concat(brNames).concat(["% of total"])),"FF0D47A1");
  cats.forEach(function(cat){
    var tot = brNames.reduce(function(s,b){ return s+(grid[cat][b]||0); },0);
    s3.addRow([cat].concat(brNames.map(function(b){ return brMap[b].sum>0 ? ((grid[cat][b]||0)/brMap[b].sum*100).toFixed(1)+"%" : "-"; })).concat([expenseTotal>0?(tot/expenseTotal*100).toFixed(1)+"%":"-"]));
  });
  s3.columns=[{width:32}].concat(brNames.map(function(){ return {width:18}; })).concat([{width:18}]);
  s3.views=[{state:"frozen",xSplit:1,ySplit:3}];

  // Internal transfers: shown for audit, not counted
  const s4 = wb.addWorksheet("Internal Transfers");
  s4.mergeCells("A1:I1");
  var t4=s4.getCell("A1"); t4.value="🔁 Internal Transfers (not counted as expense) — "+label;
  t4.font={size:13,bold:true,color:{argb:"FFFFFFFF"}}; t4.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF546E7A"}}; t4.alignment={horizontal:"center"}; s4.getRow(1).height=28;
  s4.addRow([]);
  styleHdr(s4.addRow(["#","Date","Amount (฿)","From account","From branch","To account","To branch","Purpose","Share of expense"]),"FF546E7A");
  internalRows.forEach(function(p){
    var c = cls[p.id];
    var linked = p.linked_to ? all.find(function(q){ return String(q.id)===String(p.linked_to); }) : null;
    var row = s4.addRow([showId(p),p.transaction_date||"",Number(p.amount)||0,acctLabel(c.from)||((p.bank_from||"")+" ****"+(p.account_from||"????")),c.fromBranch||"",acctLabel(c.to)||(p.recipient_name||""),c.toBranch||"",p.purpose||"",linked?("#"+showId(linked)+" ("+(linked.purpose||linked.recipient_name||"")+")"):""]);
    row.getCell(3).numFmt="#,##0.00";
  });
  var it = s4.addRow(["","TOTAL",internalTotal]);
  it.getCell(3).numFmt="#,##0.00"; it.eachCell(function(c){c.font={bold:true};});
  s4.columns=[{width:9},{width:12},{width:14},{width:24},{width:16},{width:24},{width:16},{width:28},{width:30}];

  // P&L by branch (by cost month; HQ costs shared by this month's frozen setting)
  const P = pnlMonth(year, month);
  if (P.branches.length) {
    const s5 = wb.addWorksheet("P&L by Branch");
    var lastP = String.fromCharCode(65 + Math.min(P.branches.length + 1, 25));
    s5.mergeCells("A1:" + lastP + "1");
    var t5 = s5.getCell("A1"); t5.value = "P&L by Branch — " + label + " (ร่างเพื่อตรวจสอบ ไม่ใช่งบการเงิน)";
    t5.font={size:13,bold:true,color:{argb:"FFFFFFFF"}}; t5.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF2E7D32"}}; t5.alignment={horizontal:"center"}; s5.getRow(1).height=28;
    s5.addRow([P.caveat]).getCell(1).font = { italic: true, color: { argb: "FF757575" } };
    styleHdr(s5.addRow([""].concat(P.branches.map(function(b){ return b.branch; })).concat(["Company"])), "FF2E7D32");
    var money = function(lbl, f, comp, bold) {
      var r = s5.addRow([lbl].concat(P.branches.map(function(b){ return b[f]; })).concat([comp]));
      for (var ci = 2; ci <= P.branches.length + 2; ci++) r.getCell(ci).numFmt = "#,##0.00";
      if (bold) r.eachCell(function(c){ c.font = { bold: true }; c.fill = { type:"pattern", pattern:"solid", fgColor:{ argb:"FFF1F8E9" } }; });
    };
    var pctRow = function(lbl, f) {
      s5.addRow([lbl].concat(P.branches.map(function(b){ return b[f] === null ? "-" : (b[f] * 100).toFixed(1) + "%"; })).concat([""]));
    };
    var C = P.company;
    money("Revenue (ยอดขาย)", "revenue", C.revenue, true);
    if (C.billed !== null) {
      money("  Billed sales (after discounts)", "billed", C.billed);
      var recRow = s5.addRow(["  Money received (cash + transfer + card + online)"].concat(P.branches.map(function(b) { return b.received ? round2(b.received.cash + b.received.transfer + b.received.card + b.received.online) : null; })).concat([""]));
      for (var rci = 2; rci <= P.branches.length + 1; rci++) recRow.getCell(rci).numFmt = "#,##0.00";
    }
    money("Variable cost", "variable", C.variable);
    money("Contribution margin", "cm", C.revenue - C.variable, true);
    pctRow("CM %", "cmPct");
    money("Fixed cost", "fixed", C.fixed);
    money("Not classified (counted as fixed)", "unset", C.unset);
    if (C.unassigned) money("Branch unknown (company only)", "_none", C.unassigned);
    money("  of which HQ share", "hqShare", "");
    pctRow("  HQ share %", "hqSharePct");
    money("Operating profit", "profit", C.profit, true);
    pctRow("Profit %", "profitPct");
    money("Break-even revenue", "breakeven", "");
    pctRow("Margin of safety", "mos");
    money("Investment (capex, not in profit)", "capex", C.capex);
    s5.addRow([]);
    styleHdr(s5.addRow(["Cost as % of revenue"].concat(P.branches.map(function(b){ return b.branch; })).concat(["Type"])), "FF2E7D32");
    var catNames = {};
    P.branches.forEach(function(b){ b.cats.forEach(function(c){ catNames[c.category] = c.type; }); });
    Object.keys(catNames).forEach(function(cat) {
      s5.addRow([cat].concat(P.branches.map(function(b){
        var c = b.cats.find(function(x){ return x.category === cat; });
        return c && c.pctOfRevenue !== null ? (c.pctOfRevenue * 100).toFixed(1) + "%" : (c ? c.amount.toLocaleString("th-TH") : "-");
      })).concat([catNames[cat]]));
    });
    if (P.warnings.length) { s5.addRow([]); P.warnings.forEach(function(w){ s5.addRow(["⚠️ " + w]).getCell(1).font = { color: { argb: "FFBF360C" } }; }); }
    s5.columns = [{ width: 36 }].concat(P.branches.map(function(){ return { width: 18 }; })).concat([{ width: 18 }]);
  }

  var accountGroups={};
  rows.forEach(function(p){
    var nb=normalizeBank(p.bank_from);
    var key=nb+"_"+(p.account_from||"????");
    if(!accountGroups[key])accountGroups[key]={bank:nb,acct:p.account_from||"????",payments:[]};
    accountGroups[key].payments.push(p);
  });

  var accountKeys=Object.keys(accountGroups).sort();
  for(var ai=0;ai<accountKeys.length;ai++){
    var grp=accountGroups[accountKeys[ai]];
    var acctTotal=grp.payments.reduce(function(s,p){return s+(Number(p.amount)||0);},0);
    var color=getBankColor(grp.bank);
    var sheetName=(grp.bank+" ("+grp.acct+")").replace(/[*?:\\/\[\]]/g,"-").substring(0,31);
    var sa=wb.addWorksheet(sheetName);
    sa.mergeCells("A1:F1");
    var ta=sa.getCell("A1"); ta.value=grp.bank+" (****"+grp.acct+") — "+label;
    ta.font={size:13,bold:true,color:{argb:"FFFFFFFF"}}; ta.fill={type:"pattern",pattern:"solid",fgColor:{argb:color}}; ta.alignment={horizontal:"center"}; sa.getRow(1).height=28;
    sa.addRow([]);
    styleHdr(sa.addRow(["Purpose","Count","Total (฿)","% of Account"]),color);
    var apMap={};
    grp.payments.forEach(function(p){var k=p.purpose||"Unspecified"; if(!apMap[k])apMap[k]={count:0,sum:0}; apMap[k].count++; apMap[k].sum+=Number(p.amount)||0;});
    Object.entries(apMap).sort(function(a,b){return b[1].sum-a[1].sum;}).forEach(function(e,i){
      var pct=acctTotal>0?(e[1].sum/acctTotal*100).toFixed(1)+"%":"0%";
      var row=sa.addRow([e[0],e[1].count,e[1].sum,pct]);
      row.getCell(3).numFmt="#,##0.00"; row.getCell(3).font={bold:true};
      if(i%2===0) row.eachCell(function(c){c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFF8FBFF"}};});
    });
    var atot=sa.addRow(["TOTAL",grp.payments.length,acctTotal,"100%"]);
    atot.getCell(3).numFmt="#,##0.00"; atot.eachCell(function(c){c.font={bold:true};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF9C4"}};});
    sa.addRow([]); sa.addRow([]);
    sa.mergeCells("A"+(sa.rowCount)+":F"+(sa.rowCount));
    var evT=sa.getCell("A"+sa.rowCount); evT.value="📎 Payment Evidence";
    evT.font={bold:true,size:12,color:{argb:"FFFFFFFF"}}; evT.fill={type:"pattern",pattern:"solid",fgColor:{argb:color}}; evT.alignment={horizontal:"center"}; sa.getRow(sa.rowCount).height=24;
    sa.addRow([]);
    var maxBills=1;
    grp.payments.forEach(function(p){ var n=getBillFiles(p).length; if(n>maxBills) maxBills=n; });
    var evHdr=["#","Date","Amount (฿)","Purpose","💳 Payment Slip"];
    for(var bi=1;bi<=maxBills;bi++) evHdr.push(maxBills>1 ? ("📄 Bill "+bi) : "📄 Bill / Invoice");
    styleHdr(sa.addRow(evHdr),color);
    var evCols=[{width:9},{width:12},{width:14},{width:30},{width:28}];
    for(bi=0;bi<maxBills;bi++) evCols.push({width:28});
    sa.columns=evCols;
    var ri=sa.rowCount+1;
    for(var pi=0;pi<grp.payments.length;pi++){
      var p=grp.payments[pi];
      var row=sa.getRow(ri); row.height=22;
      row.getCell(1).value="#"+showId(p);
      row.getCell(2).value=p.transaction_date||"";
      row.getCell(3).value=Number(p.amount)||0; row.getCell(3).numFmt="#,##0.00"; row.getCell(3).font={bold:true,color:{argb:"FF1565C0"}};
      row.getCell(4).value=p.purpose||""; row.getCell(4).alignment={wrapText:true,vertical:"middle"};
      if(p.imageFile){
        row.getCell(5).value={text:"🔗 View Slip",hyperlink:signedUrl("/slips/"+p.imageFile, LINK_DAYS_FILES)};
        row.getCell(5).font={color:{argb:"FF1565C0"},underline:true,bold:true};
      } else {
        row.getCell(5).value="No slip image";
        row.getCell(5).font={italic:true,color:{argb:"FF9E9E9E"}};
      }
      var bills=getBillFiles(p);
      for(bi=0;bi<maxBills;bi++){
        var cell=row.getCell(6+bi);
        if(bills[bi]){
          cell.value={text:"🔗 View Bill"+(maxBills>1?(" "+(bi+1)):""),hyperlink:signedUrl("/bills/"+bills[bi], LINK_DAYS_FILES)};
          cell.font={color:{argb:"FF2E7D32"},underline:true,bold:true};
        } else if(bi===0){
          if(p.evidence_note){
            cell.value="📝 "+p.evidence_note;
            cell.font={italic:true,color:{argb:"FF37474F"}};
            cell.alignment={wrapText:true,vertical:"top"};
            var noteLines=Math.ceil(String(p.evidence_note).length/26)+(String(p.evidence_note).split("\n").length-1);
            var nh=Math.max(22,Math.min(140,(noteLines+1)*13));
            if(nh>row.height) row.height=nh;
          } else if(p.no_bill_expected){
            cell.value="➖ No bill expected";
            cell.font={italic:true,color:{argb:"FF9E9E9E"}};
          } else {
            cell.value="⚠️ No bill";
            cell.font={italic:true,color:{argb:"FFBF360C"}};
          }
        }
      }
      for(var ci=1;ci<=5+maxBills;ci++){
        row.getCell(ci).border={bottom:{style:"thin",color:{argb:"FFE0E0E0"}}};
        if(!row.getCell(ci).alignment) row.getCell(ci).alignment={vertical:"middle"};
      }
      if(pi%2===0){for(ci=1;ci<=4;ci++){row.getCell(ci).fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFF8FBFF"}};}}
      ri++;
    }
  }

  var outPath=path.join(DATA_DIR,"report_"+year+"_"+String(month).padStart(2,"0")+".xlsx");
  await wb.xlsx.writeFile(outPath);
  return outPath;
}

// ── LINE bot ───────────────────────────────────────────────────────────────
const client = new line.Client(LINE_CONFIG);

// ── Auto monthly report: 1st of month 09:00 (Bangkok), reminders 13/17/21 until ready ──
// State lives on the volume so a redeploy never re-sends or forgets.
var REMIND_SLOTS = [9, 13, 17, 21];
function reportRecipient() { return process.env.REPORT_LINE_ID || loadSettings().reportTo || null; }
function loadSchedule() { var s = loadJsonFile(SCHED_FILE, null) || {}; if (!s.months) s.months = {}; return s; }
function saveSchedule(s) { fs.writeFileSync(SCHED_FILE, JSON.stringify(s, null, 2)); }
function ymKey(y, m) { return y + "-" + String(m).padStart(2, "0"); }
function bkkNow(nowMs) {
  var d = new Date((nowMs || Date.now()) + 7 * 3600 * 1000);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, day: d.getUTCDate(), h: d.getUTCHours(), date: d.toISOString().slice(0, 10) };
}
function remindSlot(h) {
  if (h < REMIND_SLOTS[0] || h >= 22) return null; // quiet 22:00–08:59
  var s = null;
  REMIND_SLOTS.forEach(function(x) { if (h >= x) s = x; });
  return s;
}
function pushText(to, text) { return client.pushMessage(to, { type: "text", text: text }); }

async function sendMonthlyReport(to, y, m, forced) {
  var pn = loadPnl(); snapshotAlloc(pn, ymKey(y, m)); savePnl(pn); // freeze this month's HQ sharing
  await makeReport(y, m); // fail here (not in the user's download) if something is broken
  await pushText(to, reportReadyText(y, m, forced));
}
function markReportSent(y, m, forced) {
  var st = loadSchedule();
  var k = ymKey(y, m);
  st.months[k] = Object.assign(st.months[k] || {}, { sentAt: new Date().toISOString(), forced: !!forced });
  saveSchedule(st);
}

var ticking = false;
// report 1 (1st): expenses match slips / bills / statements · report 2 (5th): overview / P&L once every document is in
var REPORT_JOBS = [
  { state: "months", start: "startReportMonth", day: 1, check: function(y, m) { return checkMonth(y, m); }, text: function(r) { return readinessText(r); },
    send: function(to, y, m) { return sendMonthlyReport(to, y, m, false); } },
  { state: "pnl", start: "pnlStartMonth", day: 5, check: function(y, m) { return pnlReadiness(y, m); }, text: function(r) { return pnlReadinessText(r); },
    send: function(to, y, m) { return sendOverviewReport(to, y, m, false); } }
];
async function scheduleTick(nowMs) {
  if (ticking) return;
  ticking = true;
  try {
    var to = reportRecipient();
    if (!to) return;
    var t = bkkNow(nowMs);
    var cur = ymKey(t.y, t.m);
    var slot = remindSlot(t.h);
    for (var j = 0; j < REPORT_JOBS.length; j++) {
      var job = REPORT_JOBS[j];
      var st = loadSchedule();
      if (!st[job.state]) st[job.state] = {};
      if (!st[job.start]) {
        // first run: don't chase months whose report day already passed before this feature existed
        var nx = t.m === 12 ? { y: t.y + 1, m: 1 } : { y: t.y, m: t.m + 1 };
        st[job.start] = t.day <= job.day ? cur : ymKey(nx.y, nx.m);
        saveSchedule(st);
      }
      var ry = +st[job.start].slice(0, 4), rm = +st[job.start].slice(5);
      while (ymKey(ry, rm) <= cur) {
        var due = ymKey(ry, rm) < cur || t.day >= job.day;
        var tg = prevMonthOf(ry, rm);
        var k = ymKey(tg.y, tg.m);
        var ms = st[job.state][k] || {};
        if (due && !ms.sentAt && (ms.firstAt || slot !== null)) {
          var chk = job.check(tg.y, tg.m);
          if (chk.ready) {
            await job.send(to, tg.y, tg.m);
            ms.sentAt = new Date().toISOString();
          } else if (slot !== null && ms.lastSlot !== t.date + "_" + slot) {
            await pushText(to, job.text(chk));
            ms.lastSlot = t.date + "_" + slot;
            ms.reminders = (ms.reminders || 0) + 1;
          }
          if (!ms.firstAt) ms.firstAt = new Date().toISOString();
          st = loadSchedule();
          if (!st[job.state]) st[job.state] = {};
          st[job.state][k] = ms;
          saveSchedule(st);
        }
        if (rm === 12) { ry++; rm = 1; } else rm++;
      }
    }
    // daily sales e-mail should be in by ~01:00 — at 09:00 say once if yesterday's (or another day this week) is missing
    var sd = loadSchedule(), miss = missingDailyDates(t.date);
    if (slot !== null && miss.length && sd.dailyAlert !== t.date) {
      await pushText(to, "⚠️ รายงานประจำวัน LIV CLINIC ยังไม่เข้าระบบ: " + miss.map(thShortDate).join(", ") +
        "\nเช็ก: อีเมลมาที่ Gmail ไหม · script.google.com → Executions มี error ไหม" +
        "\nสคริปต์ส่งฉบับที่ค้างให้เองรอบตีหนึ่งคืนนี้ หรือกด Run sendDailyReports ตอนนี้ได้");
      sd = loadSchedule(); sd.dailyAlert = t.date; saveSchedule(sd);
    }
    // balances: once a month from the 5th (days 5–10 in case the server was down), daytime only
    var sb = loadSchedule();
    if (!sb.balance) sb.balance = {};
    if (t.day >= 5 && t.day <= 10 && slot !== null && !sb.balance[cur]) {
      await pushText(to, balanceText(nowMs));
      sb = loadSchedule(); if (!sb.balance) sb.balance = {};
      sb.balance[cur] = new Date().toISOString();
      saveSchedule(sb);
    }
  } catch (e) {
    console.error("Schedule tick error:", e.message);
  } finally {
    ticking = false;
  }
}

async function handleEvent(event) {
  if (event.type !== "message") return;
  var uid = event.source.userId;
  var gid = event.source.groupId || event.source.roomId || uid;

  // ═══ IMAGE: simple save mode ═══
  if (event.message.type === "image") {
    var buf = await getImage(client, event.message.id);
    var base64 = buf.toString("base64");
    var type = await detectImageType(base64);

    if (type === "SLIP") {
      await client.replyMessage(event.replyToken, { type: "text", text: "🔍 Reading slip..." });
      var data = await readSlip(base64, "");
      if (!data) {
        // Could not read — keep the picture anyway in inbox
        var item = createInboxItem(buf, "unknown", null, "line");
        return client.pushMessage(gid, { type: "text", text: "⚠️ Could not read slip — image saved to inbox." + (lastAiError ? "\n(" + lastAiError + ")" : "") + "\nOrganize at " + BASE_URL + "/app" });
      }
      var rec = createSlipRecord(buf, data, "line", event.message.id);
      lastSlip[uid] = { paymentId: rec.id, expiresAt: Date.now() + 5 * 60 * 1000 };
      try {
        var pr = await client.pushMessage(gid, { type: "text", text: slipReply(rec) });
        if (pr && pr.sentMessages && pr.sentMessages[0] && pr.sentMessages[0].id) {
          var lc = loadPayments();
          var li = lc.findIndex(function(p) { return p.id === rec.id; });
          if (li !== -1) { lc[li].line_msg_ids = (lc[li].line_msg_ids || []).concat([pr.sentMessages[0].id]); savePayments(lc); }
        }
      } catch (e) { console.error("confirm push error:", e.message); }
      return;
    }

    // BILL or UNKNOWN → just keep the picture, read amount in background for matching
    var billAmount = null;
    if (type === "BILL") billAmount = await readBillAmount(base64);
    var item = createInboxItem(buf, type === "BILL" ? "bill" : "unknown", billAmount, "line");
    var amtTxt = (billAmount === 0 || billAmount) ? " (฿" + Number(billAmount).toLocaleString("th-TH") + ")" : "";
    return client.replyMessage(event.replyToken, { type: "text", text: "📸 Saved to inbox" + amtTxt + "\nOrganize at " + BASE_URL + "/app" });
  }

  // ═══ TEXT ═══
  if (event.message.type === "text") {
    var txt = event.message.text.trim();
    var tl = txt.toLowerCase();
    var last = getLastSlip(uid);

    // ── Reply to a slip (or its bot confirmation) = evidence note, any time later ──
    var qid = event.message.quotedMessageId;
    if (qid && txt && tl.indexOf("/") !== 0) {
      var listQ = loadPayments();
      var qi = listQ.findIndex(function(p) { return (p.line_msg_ids || []).indexOf(qid) !== -1; });
      if (qi !== -1) {
        var noteTxtQ = txt.replace(/^note\s*:/i, "").trim();
        if (noteTxtQ) {
          listQ[qi].evidence_note = noteTxtQ;
          savePayments(listQ);
          return client.replyMessage(event.replyToken, { type: "text", text: "📝 Evidence note saved for #" + showId(listQ[qi]) });
        }
      } else if (/^note\b/i.test(txt)) {
        return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ Can't link this reply to a recorded slip (reply-link works for slips recorded after this update).\nUse instead: note #261015: your text\n(the # number is in the bot's reply, or /list)" });
      }
      // otherwise fall through — normal chat reply, not a note
    }

    // ── note #id: <text> — attach an evidence note to any slip, any age ──
    var noteIdM = txt.match(/^note\s*#?\s*(\d+)\s*:\s*([\s\S]+)/i);
    if (noteIdM) {
      var listN = loadPayments();
      var ni = listN.findIndex(function(p) { return String(p.display_id) === noteIdM[1] || String(p.id) === noteIdM[1] || (p.old_display_ids || []).indexOf(noteIdM[1]) !== -1; });
      if (ni === -1) return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ No transaction #" + noteIdM[1] + " found. Check /list or the web app." });
      listN[ni].evidence_note = noteIdM[2].trim();
      savePayments(listN);
      return client.replyMessage(event.replyToken, { type: "text", text: "📝 Evidence note saved for #" + showId(listN[ni]) });
    }

    // ── /notify here — this private chat receives the monthly report & reminders ──
    if (tl === "/notify" || tl === "/notify here" || tl === "/notify off") {
      if (process.env.REPORT_LINE_ID) return client.replyMessage(event.replyToken, { type: "text", text: "ℹ️ ผู้รับ report ถูกตั้งไว้ใน env REPORT_LINE_ID แล้ว — แก้ได้ที่ Railway" });
      if (event.source.type !== "user") return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ ใช้ได้เฉพาะแชทส่วนตัวกับ bot (ไม่รับในกลุ่ม เพื่อประหยัดโควตาข้อความ)" });
      var stN = loadSettings();
      if (stN.reportTo && stN.reportTo !== uid) return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ มีผู้รับ report ตั้งไว้แล้ว — เปลี่ยนได้จากแชทของผู้รับเดิมเท่านั้น (/notify off)" });
      if (tl === "/notify off") {
        delete stN.reportTo; saveSettings(stN);
        return client.replyMessage(event.replyToken, { type: "text", text: "🔕 ปิดการส่ง report อัตโนมัติแล้ว" });
      }
      stN.reportTo = uid; saveSettings(stN);
      return client.replyMessage(event.replyToken, { type: "text", text: "🔔 ตั้งแชทนี้เป็นผู้รับ report แล้ว\nทุกวันที่ 1 เวลา 09:00 จะเช็กเดือนก่อน — ถ้ายังไม่ครบจะเตือน 13:00 / 17:00 / 21:00 จนครบ\n/check = เช็กตอนนี้" });
    }

    // ── /check [YYYY MM] — readiness of last month (default) ──
    if (tl.indexOf("/check") === 0) {
      var cp = txt.split(/\s+/);
      var pm = prevMonthOf(bkkNow().y, bkkNow().m);
      var cy = parseInt(cp[1]) || pm.y, cm = parseInt(cp[2]) || pm.m;
      var chkR = checkMonth(cy, cm);
      await client.replyMessage(event.replyToken, { type: "text", text: readinessText(chkR) });
      if (chkR.ready && uid === reportRecipient()) scheduleTick().catch(function() {});
      return;
    }

    // ── /report send [YYYY MM] — release last month's report now, even if not complete ──
    if (tl.indexOf("/report send") === 0) {
      var sp = txt.split(/\s+/);
      var spm = prevMonthOf(bkkNow().y, bkkNow().m);
      var sy = parseInt(sp[2]) || spm.y, sm = parseInt(sp[3]) || spm.m;
      var chkS = checkMonth(sy, sm);
      try {
        await sendMonthlyReport(gid, sy, sm, !chkS.ready);
        markReportSent(sy, sm, !chkS.ready);
      } catch (err) {
        console.error("Report send error:", err.message);
        return client.pushMessage(gid, { type: "text", text: "❌ Report error: " + err.message });
      }
      return;
    }

    if (tl === "/help" || tl === "help") {
      return client.replyMessage(event.replyToken, {
        type: "text",
        text: [
          "💳 Slip Tracker Bot",
          "━━━━━━━━━━━━━━━━━━",
          "📸 Send slip → auto-read & recorded",
          "📸 Send bill/other → saved to inbox",
          "💬 Text after slip → sets purpose",
          "📝 Reply to a slip → saves evidence note",
          "📝 note #261015: text → note for any slip",
          "",
          "🌐 Web App (upload, match, edit):",
          BASE_URL + "/app",
          "",
          "/summary — this month totals",
          "/list — last 5 payments",
          "/report — Excel for this month",
          "/report YYYY MM — specific month",
          "",
          "🗓 Auto report (1st of month):",
          "/notify here — send it to this chat",
          "/check — is last month ready?",
          "/report send — release last month now",
          "/balance — rough balance of every account",
          "/overview — is the 5th-of-month overview ready?",
          "/overview send — release the overview now",
          "/revenue 2026 10 Samui 2010869 — sales (if no sales report)",
          "/help — this menu"
        ].join("\n")
      });
    }

    if (tl === "/summary" || tl === "summary") {
      var list = loadPayments(); var now = new Date();
      var thisMonth = list.filter(function(p) { if (!p.transaction_date) return false; var d = parseISO(p.transaction_date); return d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth(); });
      var regS = loadAccounts();
      var total = thisMonth.reduce(function(s,p) { return classify(p, regS).kind === "internal" ? s : s+(Number(p.amount)||0); }, 0);
      var withBill = thisMonth.filter(function(p) { return getBillFiles(p).length > 0; }).length;
      var inboxCount = loadInbox().length;
      var aMap = {}; thisMonth.forEach(function(p) { var k=normalizeBank(p.bank_from)+" ****"+(p.account_from||"????"); aMap[k]=(aMap[k]||0)+(Number(p.amount)||0); });
      var aLines = Object.entries(aMap).map(function(e) { return "  • "+e[0]+": ฿"+e[1].toLocaleString("th-TH",{minimumFractionDigits:2}); }).join("\n");
      return client.replyMessage(event.replyToken, { type: "text", text: ["📊 "+format(now,"MMMM yyyy")+" Summary","━━━━━━━━━━━━━━━━━━","📋 Transactions: "+thisMonth.length,"💰 Expense (excl. internal): ฿"+total.toLocaleString("th-TH",{minimumFractionDigits:2}),"📎 With bill: "+withBill+"/"+thisMonth.length,"📥 Inbox (unorganized): "+inboxCount,"","By Account:",aLines||"  (none yet)","","Organize: "+BASE_URL+"/app"].join("\n") });
    }

    if (tl === "/list" || tl === "list") {
      var list = loadPayments();
      if (!list.length) return client.replyMessage(event.replyToken, { type: "text", text: "No payments recorded yet." });
      var recent = list.slice(-5).reverse();
      var lines = recent.map(function(p) { return ["#"+showId(p)+"  "+(p.transaction_date||"?")+"  ฿"+Number(p.amount||0).toLocaleString("th-TH"),"  "+(p.bank_from||"?")+" ****"+(p.account_from||"????"),"  "+(p.purpose||"-")+"  "+(getBillFiles(p).length?"📎✅":"⚠️")].join("\n"); });
      return client.replyMessage(event.replyToken, { type: "text", text: "📋 Last 5:\n\n" + lines.join("\n\n") });
    }

    if (tl.indexOf("/report") === 0 || tl === "report") {
      var parts = txt.split(" "); var now = new Date();
      var year = parseInt(parts[1]) || now.getFullYear();
      var month = parseInt(parts[2]) || now.getMonth() + 1;
      await client.replyMessage(event.replyToken, { type: "text", text: "📊 Generating report..." });
      try {
        await makeReport(year, month);
        var list = loadPayments();
        var filtered = list.filter(function(p) { if (!p.transaction_date) return false; var d = parseISO(p.transaction_date); return d.getFullYear() === year && d.getMonth()+1 === month; });
        var total = monthTotals(year, month).expense;
        var withBill = filtered.filter(function(p){return getBillFiles(p).length > 0;}).length;
        var accts = {}; filtered.forEach(function(p){accts[normalizeBank(p.bank_from)+" ****"+(p.account_from||"????")] = true;});
        return client.pushMessage(gid, { type: "text", text: ["✅ Report ready — "+format(new Date(year,month-1),"MMMM yyyy"),"📋 "+filtered.length+" transactions","💰 ฿"+total.toLocaleString("th-TH",{minimumFractionDigits:2})+" (excl. internal)","🏦 "+Object.keys(accts).length+" account sheet(s)","📎 Bill evidence: "+withBill+"/"+filtered.length,"","⬇️ Download Excel (link valid "+LINK_DAYS_REPORT+" days):",reportLink(year, month)].join("\n") });
      } catch(err) {
        console.error("Report error:", err.message);
        return client.pushMessage(gid, { type: "text", text: "❌ Report error: " + err.message });
      }
    }

    // ── /balance — rough balance of every account now ──
    if (tl === "/balance") return client.replyMessage(event.replyToken, { type: "text", text: balanceText() });

    // ── /overview [send] [YYYY MM] — report 2 (P&L) readiness, or release it now ──
    if (tl.indexOf("/overview") === 0) {
      var op2 = txt.split(/\s+/), force = /^send$/i.test(op2[1] || "");
      var opm = prevMonthOf(bkkNow().y, bkkNow().m);
      var oy = parseInt(op2[force ? 2 : 1]) || opm.y, om = parseInt(op2[force ? 3 : 2]) || opm.m;
      var orr = pnlReadiness(oy, om);
      if (!force) {
        await client.replyMessage(event.replyToken, { type: "text", text: pnlReadinessText(orr) });
        if (orr.ready && uid === reportRecipient()) scheduleTick().catch(function() {});
        return;
      }
      try {
        await sendOverviewReport(gid, oy, om, !orr.ready);
        var sto = loadSchedule(); if (!sto.pnl) sto.pnl = {};
        sto.pnl[ymKey(oy, om)] = Object.assign(sto.pnl[ymKey(oy, om)] || {}, { sentAt: new Date().toISOString(), forced: !orr.ready });
        saveSchedule(sto);
      } catch (err) { return client.pushMessage(gid, { type: "text", text: "❌ Overview error: " + err.message }); }
      return;
    }

    // ── /revenue YYYY MM <branch> <amount> — monthly sales for the P&L ──
    if (tl.indexOf("/revenue") === 0) {
      var rv = txt.match(/^\/revenue\s+(\d{4})\s+(\d{1,2})\s+(.+?)\s+([\d,\.]+)\s*$/i);
      var brs = loadAccounts().branches;
      if (!rv) return client.replyMessage(event.replyToken, { type: "text", text: "พิมพ์: /revenue 2026 10 Samui 2010869\nสาขา: " + (brs.join(", ") || "(ยังไม่มี)") });
      var bName = brs.find(function(b) { return b.toLowerCase() === rv[3].trim().toLowerCase(); });
      if (!bName) return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ ไม่รู้จักสาขา \"" + rv[3] + "\" — มี: " + brs.join(", ") });
      var rym = ymKey(+rv[1], +rv[2]);
      var pn = loadPnl();
      snapshotAlloc(pn, rym);
      if (!pn.months[rym].revenue) pn.months[rym].revenue = {};
      pn.months[rym].revenue[bName] = Number(rv[4].replace(/,/g, ""));
      savePnl(pn);
      return client.replyMessage(event.replyToken, { type: "text", text: "💰 ยอดขาย " + bName + " " + thMonth(+rv[1], +rv[2]) + ": " + baht(pn.months[rym].revenue[bName]) });
    }

    if (tl.charAt(0) === "/") {
      return client.replyMessage(event.replyToken, { type: "text", text: "❓ ไม่รู้จักคำสั่ง " + txt.split(/\s+/)[0] + " — พิมพ์ /help ดูรายการคำสั่ง" });
    }

    // Text after a slip: "note:" = evidence note, plain = purpose (window stays open 5 min)
    if (last) {
      var list = loadPayments();
      var idx = list.findIndex(function(p) { return p.id === last.paymentId; });
      if (idx === -1) { delete lastSlip[uid]; return; }
      var pid = showId(list[idx]);
      if (/^note\s*:/i.test(txt)) {
        var noteTxt = txt.replace(/^note\s*:/i, "").trim();
        if (noteTxt) {
          list[idx].evidence_note = noteTxt;
          savePayments(list);
          return client.replyMessage(event.replyToken, { type: "text", text: "📝 Evidence note saved for #" + pid });
        }
        return client.replyMessage(event.replyToken, { type: "text", text: "⚠️ Empty note — type: note: <your text>" });
      }
      list[idx].purpose = txt;
      savePayments(list);
      return client.replyMessage(event.replyToken, { type: "text", text: "✅ Purpose saved for #" + pid + ": " + txt + "\n(You can also send: note: <evidence text>)" });
    }
  }
}

// ── Web auth ───────────────────────────────────────────────────────────────
// Sessions live on the volume so a redeploy doesn't log everyone out.
// The token also goes in an HttpOnly cookie so <img> tags and downloads (which can't send headers) are authorised.
const SESS_FILE = path.join(DATA_DIR, "sessions.json");
const SESSION_MS = 12 * 3600 * 1000;
const sessions = loadJsonFile(SESS_FILE, null) || {};
var sessSaveTimer = null;
function saveSessionsSoon() {
  if (sessSaveTimer) return;
  sessSaveTimer = setTimeout(function() {
    sessSaveTimer = null;
    var now = Date.now();
    Object.keys(sessions).forEach(function(k) { if (sessions[k] < now) delete sessions[k]; });
    try { fs.writeFileSync(SESS_FILE, JSON.stringify(sessions)); } catch (e) { console.error("Session save:", e.message); }
  }, 2000);
}
function cookieToken(req) {
  var m = /(?:^|;\s*)st_auth=([a-f0-9]+)/.exec(req.headers.cookie || "");
  return m ? m[1] : null;
}
function sessionOk(req) {
  var t = req.headers["x-auth"] || cookieToken(req);
  if (!t || !sessions[t] || sessions[t] < Date.now()) return null;
  sessions[t] = Date.now() + SESSION_MS;
  saveSessionsSoon();
  return t;
}
function setAuthCookie(req, res, t) {
  var secure = req.headers["x-forwarded-proto"] === "https" ? "; Secure" : "";
  res.setHeader("Set-Cookie", "st_auth=" + (t || "") + "; Path=/; HttpOnly; SameSite=Lax" + secure + "; Max-Age=" + (t ? SESSION_MS / 1000 : 0));
}
function auth(req, res, next) {
  if (sessionOk(req)) return next();
  res.status(401).json({ error: "unauthorized" });
}

// ── Signed, expiring links for LINE messages and Excel files (no login needed while valid) ──
function linkSecret() {
  if (process.env.LINK_SECRET) return process.env.LINK_SECRET;
  var st = loadSettings();
  if (!st.linkSecret) { st.linkSecret = crypto.randomBytes(32).toString("hex"); saveSettings(st); }
  return st.linkSecret;
}
function linkSig(pathname, year, month, exp) {
  return crypto.createHmac("sha256", linkSecret()).update(pathname + "|" + (year || "") + "|" + (month || "") + "|" + exp).digest("hex").slice(0, 32);
}
var LINK_DAYS_REPORT = 7, LINK_DAYS_FILES = 90;
function signedUrl(pathname, days, year, month) {
  var exp = Math.floor(Date.now() / 1000) + days * 86400;
  var q = (year ? "year=" + year + "&month=" + month + "&" : "") + "exp=" + exp + "&sig=" + linkSig(pathname, year, month, exp);
  return BASE_URL + pathname + "?" + q;
}
function reportLink(y, m) { return signedUrl("/api/report", LINK_DAYS_REPORT, y, m); }
function signatureOk(req) {
  var exp = parseInt(req.query.exp), sig = String(req.query.sig || "");
  if (!exp || !sig || exp * 1000 < Date.now()) return false;
  var want = linkSig(req.originalUrl.split("?")[0], req.query.year, req.query.month, exp);
  return sig.length === want.length && crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(want));
}
function authOrSigned(req, res, next) {
  if (signatureOk(req) || sessionOk(req)) return next();
  res.status(401).send("🔒 This link has expired or needs login. Open " + BASE_URL + "/app (log in), then download again.");
}

app.post("/api/login", function(req, res) {
  if (!WEB_PASSWORD) return res.status(500).json({ error: "WEB_PASSWORD not set on server" });
  if ((req.body && req.body.password) === WEB_PASSWORD) {
    var token = crypto.randomBytes(24).toString("hex");
    sessions[token] = Date.now() + SESSION_MS;
    saveSessionsSoon();
    setAuthCookie(req, res, token);
    return res.json({ token: token });
  }
  res.status(401).json({ error: "wrong password" });
});
// re-issue the cookie for a browser that is already logged in (header token)
app.get("/api/session", function(req, res) {
  var t = sessionOk(req);
  if (!t) return res.status(401).json({ error: "unauthorized" });
  setAuthCookie(req, res, t);
  res.json({ ok: true });
});
app.post("/api/logout", function(req, res) {
  var t = req.headers["x-auth"] || cookieToken(req);
  if (t) { delete sessions[t]; saveSessionsSoon(); }
  setAuthCookie(req, res, null);
  res.json({ ok: true });
});

// ── Web API ────────────────────────────────────────────────────────────────
app.get("/api/inbox", auth, function(req, res) { res.json(loadInbox()); });

app.get("/api/slips", auth, function(req, res) {
  var list = loadPayments();
  var year = parseInt(req.query.year), month = parseInt(req.query.month);
  if (year && month) {
    var wantYm = ymKey(year, month);
    list = list.filter(function(p) {
      if (req.query.by === "cost") return costShareIn(p, wantYm) > 0;
      if (!p.transaction_date) return req.query.nodate === "1";
      var d = parseISO(p.transaction_date);
      return d.getFullYear() === year && d.getMonth()+1 === month;
    });
  }
  // _cls = branch / internal classification for display (computed, never stored)
  var reg = syncAccounts();
  var all = loadPayments(), cfx = catFlagCtx(all);
  res.json(list.map(function(p) {
    var c = classify(p, reg);
    return Object.assign({}, p, req.query.by === "cost" && year && month ? { _share: costShareIn(p, ymKey(year, month)) } : {}, { _cls: {
      kind: c.kind, via: c.via, fromBranch: c.fromBranch, toBranch: c.toBranch, category: c.category,
      alloc: c.alloc, pending: c.pending, needsBill: c.needsBill,
      newAcct: !!(c.from && !c.from.branch),
      fromAcct: c.from ? c.from.bank + " ****" + c.from.last4 + (c.from.label ? " " + c.from.label : "") : null,
      noFromAcct: c.kind !== "internal" && !last4(p.account_from),
      suggestions: c.kind === "internal" ? linkSuggestions(p, all, reg) : [],
      duplicateOf: (function() { var d = duplicateOf(p, all); return d ? showId(d) : null; })(),
      toSimilar: similarToAccount(p, all),
      recipientUnclear: recipientLooksLikeSender(p, reg),
      catFlag: c.kind === "internal" ? null : catFlag(p, cfx),
      linkedDisplay: p.linked_to ? (function() { var e = all.find(function(q) { return String(q.id) === String(p.linked_to); }); return e ? showId(e) : null; })() : null
    } });
  }));
});

// ── Stats: check slip totals against bank statements (by transfer date, like the statement) ──
function statsRecon(y, m) {
  var ym = ymKey(y, m), reg = loadAccounts(), all = loadPayments();
  var rc = reconMonth(y, m);
  var monthSlips = all.filter(function(p) { return (p.transaction_date || "").slice(0, 7) === ym && classify(p, reg).kind === "expense"; });
  var slipInfo = function(id) {
    var p = all.find(function(q) { return String(q.id) === String(id); });
    return p ? { id: p.id, display_id: showId(p), date: p.transaction_date, amount: Number(p.amount) || 0, recipient: p.recipient_name || "", category: classify(p, reg).category || p.category || "", from: (p.bank_from || "") + " ****" + (p.account_from || "") } : { id: id };
  };
  var counted = {};
  var accounts = rc.accounts.map(function(a) {
    var acct = reg.accounts.find(function(x) { return x.full === a.full && x.bank === a.bank; });
    var internalOut = a.internalOut, ignored = a.ignoredOut;
    var mine = monthSlips.filter(function(p) { return findAccount(reg, p.bank_from, p.account_from) === acct; });
    mine.forEach(function(p) { counted[p.id] = true; });
    var slipsTotal = round2(mine.reduce(function(s, p) { return s + (Number(p.amount) || 0); }, 0));
    var stmtExpense = round2(a.moneyOut - internalOut - ignored);
    // slips of this month whose bank line is in another month (and the reverse) are timing, not a difference
    var crossSlips = round2(mine.reduce(function(s, p) { var ld = rc.slipLineDate[p.id]; return s + (ld && ld.slice(0, 7) !== ym ? Number(p.amount) || 0 : 0); }, 0));
    var diff = round2((slipsTotal - crossSlips) - (stmtExpense - (a.crossOut || 0)));
    return { label: a.label, full: a.full, coverage: a.coverage, moneyOut: a.moneyOut, internalOut: internalOut, ignored: ignored, stmtExpense: stmtExpense, slips: mine.length, slipsTotal: slipsTotal,
      otherMonth: round2(crossSlips - (a.crossOut || 0)), diff: diff, noSlip: a.noSlip };
  });
  var unchecked = monthSlips.filter(function(p) { return !counted[p.id]; });
  var byAcct = {};
  unchecked.forEach(function(p) {
    var a = findAccount(reg, p.bank_from, p.account_from), k = a ? acctLabelOf(a) : ((p.bank_from || "?") + " ****" + (p.account_from || "????") + " (not in account list)");
    if (!byAcct[k]) byAcct[k] = { label: k, slips: 0, total: 0 };
    byAcct[k].slips++; byAcct[k].total = round2(byAcct[k].total + (Number(p.amount) || 0));
  });
  return { ym: ym, accounts: accounts,
    noStatement: Object.values(byAcct).sort(function(a, b) { return b.total - a.total; }),
    ownTransfer: rc.ownTransfer.map(function(x) { return Object.assign(slipInfo(x.slipId), { to: x.to }); }),
    notInStatement: rc.notInStatement.map(slipInfo),
    noSlip: rc.noSlip.map(function(l) { return { date: l.date, amount: l.out, account: l.bank + " " + l.account, desc: l.desc || l.type || "" }; }),
    missingStatements: rc.missingStatements };
}
// "this account's difference is explained" — kept only while the difference stays the same
app.post("/api/recon-ok", auth, function(req, res) {
  var y = parseInt(req.body.year), m = parseInt(req.body.month), full = String(req.body.full || ""), note = String(req.body.note || "").trim();
  if (!y || !m || !full) return res.status(400).json({ error: "year, month and account needed" });
  if (!note) return res.status(400).json({ error: "say why the difference is OK" });
  var a = unexplainedDiffs(y, m).find(function(x) { return x.full === full; });
  if (!a) return res.status(404).json({ error: "account not found for this month" });
  var st = loadSettings();
  st.reconOk = st.reconOk || {};
  st.reconOk[ymKey(y, m) + "|" + full] = { diff: a.unexplained, note: note, at: new Date().toISOString() };
  saveSettings(st);
  res.json({ ok: true });
});
app.get("/api/changes", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  var ym = ymKey(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m);
  var log = loadJsonFile(CHANGES_FILE, null) || [];
  res.json({ ym: ym, sentAt: (loadSchedule().months[ym] || {}).sentAt || null, changes: log.filter(function(e) { return (e.months || []).indexOf(ym) !== -1; }).reverse() });
});
app.get("/api/stats/recon", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  res.json(statsRecon(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m));
});

// ── Daily sales e-mail from the Apps Script (header x-report-token = DAILY_REPORT_TOKEN) ──
app.post("/api/daily-report", function(req, res) {
  var want = process.env.DAILY_REPORT_TOKEN || "", got = String(req.headers["x-report-token"] || "");
  if (!want) return res.status(503).json({ error: "DAILY_REPORT_TOKEN is not set on the server" });
  if (got.length !== want.length || !crypto.timingSafeEqual(Buffer.from(got), Buffer.from(want))) return res.status(401).json({ error: "wrong token" });
  var r = parseDailyReport((req.body && req.body.html) || "", (req.body && req.body.subject) || "");
  if (!r) return res.status(422).json({ error: "could not read the report (no date or no branch rows)" });
  if (!fs.existsSync(DAILY_DIR)) fs.mkdirSync(DAILY_DIR, { recursive: true });
  fs.writeFileSync(path.join(DAILY_DIR, r.date + ".json"), JSON.stringify(Object.assign({ receivedAt: new Date().toISOString() }, r), null, 2));
  res.json({ ok: true, date: r.date, branches: Object.keys(r.branches) });
});

// ── Bank statements & payroll ──
// upload one file (CSV) from the web app: { name, data: base64, month?: "YYYY-MM" for payroll }
app.post("/api/statements/upload", auth, function(req, res) {
  try {
    var b = req.body || {};
    var buf = Buffer.from(String(b.data || "").replace(/^data:[^,]*,/, ""), "base64");
    if (!buf.length) return res.status(400).json({ error: "empty file" });
    importAny(buf, { name: b.name, source: "upload", month: b.month }).then(function(r) { logImport(b.name, "upload", r); res.json(r); })
      .catch(function(e) { logImport(b.name, "upload", { ok: false, error: e.message }); res.status(500).json({ error: e.message }); });
  } catch (e) { res.status(500).json({ error: e.message }); }
});
app.get("/api/statements", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  var y = parseInt(req.query.year) || pm.y, m = parseInt(req.query.month) || pm.m;
  var rc = reconMonth(y, m), st = loadStatements();
  res.json({ recon: { ym: rc.ym, accounts: rc.accounts, counts: rc.counts, missingStatements: rc.missingStatements },
    files: Object.values(st.files).sort(function(a, b) { return (b.importedAt || "").localeCompare(a.importedAt || ""); }).slice(0, 40) });
});
// money-out line without a slip: record it (creates a transaction), point it to a slip, or set it aside with a note
app.post("/api/statements/line/:id", auth, function(req, res) {
  var st = loadStatements();
  var l = st.lines.find(function(x) { return x.id === req.params.id; });
  if (!l) return res.status(404).json({ error: "line not found" });
  var a = req.body.action;
  if (a === "record") {
    var reg = loadAccounts(), acct = lineAccount(reg, l), cp = l.counterparty || {};
    var list = loadPayments();
    var rec = { id: nextNumericId(), display_id: nextDisplayId(l.date), imageFile: null, billFile: null, savedAt: new Date().toISOString(), source: "statement", stmt_line: l.id,
      bank_from: acct ? acct.bank : l.bank, account_from: l.account, transaction_date: l.date, transaction_time: l.time, amount: l.out,
      recipient_name: cp.name || l.desc, bank_to: cp.bill ? null : (cp.bank || null), account_to: cp.digits || null, purpose: null, category: null };
    autoCategory(rec);
    list.push(rec);
    savePayments(list);
    l.resolved = { how: "recorded", slipId: rec.id, at: new Date().toISOString() };
    saveStatements(st);
    return res.json({ ok: true, record: rec });
  }
  if (a === "match") {
    var p = loadPayments().find(function(x) { return String(x.id) === String(req.body.slipId); });
    if (!p) return res.status(404).json({ error: "slip not found" });
    l.slipId = p.id;
    delete l.resolved;
    saveStatements(st);
    return res.json({ ok: true });
  }
  if (a === "ignore") {
    var note = String(req.body.note || "").trim();
    if (!note) return res.status(400).json({ error: "say why (e.g. refund, moved between own accounts)" });
    l.resolved = { how: "ignored", note: note, at: new Date().toISOString() };
    saveStatements(st);
    return res.json({ ok: true });
  }
  if (a === "reset") { delete l.slipId; delete l.resolved; saveStatements(st); return res.json({ ok: true }); }
  res.status(400).json({ error: "unknown action" });
});
app.get("/api/payroll", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  res.json(payrollPlan(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m));
});
app.post("/api/payroll/apply", auth, function(req, res) { res.json(applyPayroll(parseInt(req.body.year), parseInt(req.body.month))); });
app.post("/api/payroll/branch-map", auth, function(req, res) {
  var pnl = loadPnl();
  var key = req.body.kind === "pos" ? "posBranchMap" : "payrollBranchMap"; // pos = sales & petty-cash reports
  if (!pnl[key]) pnl[key] = {};
  if (req.body.branch) pnl[key][String(req.body.raw)] = String(req.body.branch); else delete pnl[key][String(req.body.raw)];
  savePnl(pnl);
  res.json({ ok: true });
});
app.get("/api/drive", auth, function(req, res) {
  var c = driveCreds(), s = loadSettings();
  res.json({ configured: !!(c && c.client_email), email: c ? c.client_email : null, configError: driveConfigError(), folders: driveFolders(s), lastSync: s.driveLastSync || null, readFrom: driveReadFrom(), log: s.importLog || [] });
});
// several folders (e.g. sales / petty cash, and statement/2026/MMYY); remove: true takes one out
app.post("/api/drive/folder", auth, function(req, res) {
  var id = driveFolderId(req.body.link);
  if (!id) return res.status(400).json({ error: "paste the folder link from Google Drive" });
  var s = loadSettings();
  var list = driveFolders(s).filter(function(x) { return x !== id; });
  if (!req.body.remove) list.push(id);
  s.driveFolders = list; delete s.driveFolderId; saveSettings(s);
  res.json({ ok: true, folders: list });
});
app.get("/api/overview/check", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  var r = pnlReadiness(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m);
  r.sentAt = ((loadSchedule().pnl || {})[r.ym] || {}).sentAt || null;
  res.json(r);
});
// petty-cash categories seen so far → which of our categories they count as
app.get("/api/petty/categories", auth, function(req, res) {
  var d = loadPetty(), pnl = loadPnl(), tot = {};
  Object.values(d.branches).forEach(function(B) { Object.values(B.entries).forEach(function(e) { if (e.status === "สำเร็จ" && e.out > 0 && /รายจ่าย/.test(e.type)) tot[e.category] = (tot[e.category] || 0) + e.out; }); });
  res.json({ categories: Object.keys(tot).sort(function(a, b) { return tot[b] - tot[a]; }).map(function(c) { return { category: c, total: round2(tot[c]), mapped: (pnl.pettyCatMap || {})[c] || null }; }),
    branches: Object.keys(d.branches).map(function(raw) { var B = d.branches[raw]; return { name: raw, periods: B.periods.map(function(p) { return p.from + " → " + p.to; }) }; }) });
});
app.post("/api/drive/read-from", auth, function(req, res) {
  var v = String(req.body.month || "");
  if (!/^\d{4}-\d{2}$/.test(v)) return res.status(400).json({ error: "month as YYYY-MM" });
  var s = loadSettings(); s.driveReadFrom = v;
  // forget files logged from months now before the start
  s.importLog = (s.importLog || []).filter(function(x) { return !isBeforeReadFrom(x.file, v); });
  saveSettings(s);
  res.json({ ok: true, readFrom: v });
});
app.post("/api/drive/sync", auth, async function(req, res) { res.json(await driveSync(!!(req.body && req.body.full))); });
// remove one month's payroll (wrong file)
app.post("/api/payroll/remove", auth, function(req, res) {
  var f = path.join(PAYROLL_DIR, ymKey(parseInt(req.body.year), parseInt(req.body.month)) + ".json");
  if (fs.existsSync(f)) fs.unlinkSync(f);
  res.json({ ok: true });
});

// ── P&L dashboard ──
app.get("/api/pnl", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  var y = parseInt(req.query.year) || pm.y, m = parseInt(req.query.month) || pm.m;
  var cur = pnlMonth(y, m);
  var trend = [];
  var ty = y, tm = m;
  for (var i = 0; i < 6; i++) {
    var P = i === 0 ? cur : pnlMonth(ty, tm);
    trend.unshift({ ym: P.ym, company: P.company, branches: P.branches.map(function(b) { return { branch: b.branch, revenue: b.revenue, cost: b.variable + b.fixed + b.unset, profit: b.profit }; }) });
    var pv = prevMonthOf(ty, tm); ty = pv.y; tm = pv.m;
  }
  var pnl = loadPnl();
  res.json({ pnl: cur, trend: trend, revenue: (pnl.months[cur.ym] || {}).revenue || {}, salesFile: cur.salesFile });
});
app.get("/api/pnl/settings", auth, function(req, res) {
  var pnl = loadPnl();
  var types = {};
  loadCategories().forEach(function(c) { types[c] = costTypeOf(c, pnl); });
  res.json({ costTypes: types, hqBranches: pnl.hqBranches, branches: loadAccounts().branches });
});
app.post("/api/pnl/settings", auth, function(req, res) {
  var pnl = loadPnl();
  var b = req.body || {};
  if (b.costTypes && typeof b.costTypes === "object") {
    Object.keys(b.costTypes).forEach(function(c) { if (COST_TYPES.indexOf(b.costTypes[c]) !== -1) pnl.costTypes[c] = b.costTypes[c]; });
  }
  if (b.pettyCatMap && typeof b.pettyCatMap === "object") {
    if (!pnl.pettyCatMap) pnl.pettyCatMap = {};
    var cats0 = loadCategories();
    Object.keys(b.pettyCatMap).forEach(function(k) { var v = b.pettyCatMap[k]; if (!v) delete pnl.pettyCatMap[k]; else if (cats0.indexOf(v) !== -1 || v === PETTY_CAT || v === PETTY_SKIP) pnl.pettyCatMap[k] = v; });
  }
  if (Array.isArray(b.hqBranches)) {
    var brs = loadAccounts().branches;
    pnl.hqBranches = b.hqBranches.filter(function(x) { return brs.indexOf(x) !== -1; });
  }
  savePnl(pnl);
  res.json({ ok: true });
});
// one month: sales per branch and how HQ costs are shared (frozen for that month)
app.post("/api/pnl/month", auth, function(req, res) {
  var y = parseInt(req.body.year), m = parseInt(req.body.month);
  if (!y || !m) return res.status(400).json({ error: "year/month required" });
  var ym = ymKey(y, m);
  var pnl = loadPnl();
  snapshotAlloc(pnl, ym);
  var brs = loadAccounts().branches;
  if (req.body.revenue && typeof req.body.revenue === "object") {
    var rv = {};
    Object.keys(req.body.revenue).forEach(function(k) {
      var v = Number(String(req.body.revenue[k]).replace(/,/g, ""));
      if (brs.indexOf(k) !== -1 && v > 0) rv[k] = v;
    });
    pnl.months[ym].revenue = rv;
  }
  var a = req.body.alloc;
  if (a && ["revenue", "equal", "custom"].indexOf(a.mode) !== -1) {
    if (a.mode === "custom") {
      var pct = {}, tot = 0;
      Object.keys(a.pct || {}).forEach(function(k) { if (brs.indexOf(k) !== -1) { pct[k] = Number(a.pct[k]) || 0; tot += pct[k]; } });
      if (Math.abs(tot - 100) > 0.5) return res.status(400).json({ error: "custom % must add up to 100 (now " + tot.toFixed(1) + ")" });
      pnl.months[ym].alloc = { mode: "custom", pct: pct };
    } else pnl.months[ym].alloc = { mode: a.mode };
  }
  savePnl(pnl);
  res.json({ ok: true, month: pnl.months[ym] });
});

// ── Accounts / branches / aliases ──
app.get("/api/accounts", auth, function(req, res) {
  var reg = syncAccounts();
  reg.salesRoutingResolved = salesRouting(reg);
  var dl = fs.existsSync(DAILY_DIR) ? fs.readdirSync(DAILY_DIR).filter(function(f) { return /\.json$/.test(f); }).sort() : [];
  reg.dailyReports = { count: dl.length, last: dl.length ? dl[dl.length - 1].slice(0, 10) : null, tokenSet: !!process.env.DAILY_REPORT_TOKEN, missing: missingDailyDates(bkkNow().date) };
  var counts = {};
  loadPayments().forEach(function(p) { var a = findAccount(reg, p.bank_from, p.account_from); if (a) counts[a.bank + "_" + a.last4] = (counts[a.bank + "_" + a.last4] || 0) + 1; });
  res.json(Object.assign({}, reg, { accounts: reg.accounts.map(function(a) {
    var sim = similarAccount(reg, a);
    return Object.assign({}, a, { _slips: counts[a.bank + "_" + a.last4] || 0, _similar: sim ? sim.last4 : null });
  }) }));
});
app.post("/api/accounts", auth, function(req, res) {
  var b = req.body || {};
  var clean = function(arr) {
    var out = [];
    (Array.isArray(arr) ? arr : []).forEach(function(x) { x = String(x || "").trim(); if (x && out.indexOf(x) === -1) out.push(x); });
    return out;
  };
  var branches = clean(b.branches), aliases = clean(b.aliases);
  var seen = {};
  var accounts = (Array.isArray(b.accounts) ? b.accounts : []).map(function(a) {
    var l4 = last4(a.last4);
    if (!l4) return null;
    var bank = normalizeBank(a.bank);
    if (seen[bank + "_" + l4]) return null;
    seen[bank + "_" + l4] = true;
    return {
      bank: bank, last4: l4,
      alt: clean(a.alt).map(last4).filter(Boolean),
      full: String(a.full || "").replace(/\D/g, "").length >= 8 ? String(a.full).replace(/\D/g, "") : null,
      branch: branches.indexOf(a.branch) !== -1 ? a.branch : null,
      type: ACCT_TYPES.indexOf(a.type) !== -1 ? a.type : "company",
      label: String(a.label || "").trim(),
      firstSeenSlip: a.firstSeenSlip || null,
      firstSeenAt: a.firstSeenAt || new Date().toISOString()
    };
  }).filter(Boolean);
  var reg = { branches: branches, aliases: aliases, accounts: accounts };
  var keys = accounts.map(acctKeyOf);
  if (b.salesRouting && typeof b.salesRouting === "object") {
    reg.salesRouting = {};
    Object.keys(b.salesRouting).forEach(function(br) {
      if (branches.indexOf(br) === -1) return;
      var r = b.salesRouting[br] || {}, o = { cardFeePct: Math.max(0, Math.min(20, Number(r.cardFeePct) || 0)) };
      SALES_CHANNELS.forEach(function(ch) { o[ch] = keys.indexOf(r[ch]) !== -1 ? r[ch] : null; });
      reg.salesRouting[br] = o;
    });
  } else if (loadAccounts().salesRouting) reg.salesRouting = loadAccounts().salesRouting;
  saveAccounts(reg);
  res.json(reg);
});
// Rename a branch everywhere (accounts + saved splits)
app.post("/api/branches/rename", auth, function(req, res) {
  var from = String(req.body.from || "").trim(), to = String(req.body.to || "").trim();
  if (!from || !to) return res.status(400).json({ error: "from/to required" });
  var reg = loadAccounts();
  if (reg.branches.indexOf(from) === -1) return res.status(404).json({ error: "branch not found" });
  if (reg.branches.indexOf(to) !== -1) return res.status(400).json({ error: "name already used" });
  reg.branches[reg.branches.indexOf(from)] = to;
  reg.accounts.forEach(function(a) { if (a.branch === from) a.branch = to; });
  saveAccounts(reg);
  var list = loadPayments(), changed = 0;
  list.forEach(function(p) { (p.split || []).forEach(function(s) { if (s.branch === from) { s.branch = to; changed++; } }); });
  if (changed) savePayments(list);
  res.json({ ok: true, accounts: reg, splitsUpdated: changed });
});
// Back-scan: ask AI which recipients are our own companies (suggestions only)
app.post("/api/accounts/scan", auth, async function(req, res) {
  try {
    var y = parseInt(req.body.year), m = parseInt(req.body.month);
    if (!y || !m) return res.status(400).json({ error: "year/month required" });
    if (!loadAccounts().aliases.length) return res.status(400).json({ error: "add your company names first" });
    var from = ymKey(y, m) + "-01";
    var ids = loadPayments().filter(function(p) { return p.transaction_date && p.transaction_date >= from; }).map(function(p) { return p.id; });
    var r = await flagInternalCandidates(ids, true);
    res.json(Object.assign({ ok: true }, r));
  } catch (e) {
    console.error("Scan error:", e.message, e.response ? JSON.stringify(e.response.data) : "");
    res.status(500).json({ error: e.message });
  }
});
app.get("/api/check", auth, function(req, res) {
  var pm = prevMonthOf(bkkNow().y, bkkNow().m);
  var r = checkMonth(parseInt(req.query.year) || pm.y, parseInt(req.query.month) || pm.m);
  var st = loadSchedule().months[ymKey(r.year, r.month)] || {};
  r.sentAt = st.sentAt || null;
  r.recipientSet = !!reportRecipient();
  res.json(r);
});

// Internal transfer: true = internal, false = real expense, null = automatic
app.post("/api/slips/:id/internal", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var v = req.body.value;
  if (v === true || v === false) list[idx].internal = v; else delete list[idx].internal;
  if (list[idx].internal_suggest === "pending" && list[idx].internal != null) list[idx].internal_suggest = "done";
  savePayments(list);
  res.json({ ok: true, record: list[idx] });
});
// Branch split of one expense: [{branch, amount}] — remainder stays with the paying account's branch
app.post("/api/slips/:id/split", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var branches = loadAccounts().branches;
  var split = (Array.isArray(req.body.split) ? req.body.split : []).map(function(s) {
    return { branch: String(s.branch || ""), amount: Math.round((Number(s.amount) || 0) * 100) / 100 };
  }).filter(function(s) { return s.amount > 0; });
  if (split.some(function(s) { return branches.indexOf(s.branch) === -1; })) return res.status(400).json({ error: "unknown branch" });
  var sum = split.reduce(function(s, x) { return s + x.amount; }, 0);
  if (sum > (Number(list[idx].amount) || 0) + 1) return res.status(400).json({ error: "split is more than the slip amount" });
  if (split.length) list[idx].split = split; else delete list[idx].split;
  savePayments(list);
  res.json({ ok: true, record: list[idx] });
});
// "No, not a share" — hide one link suggestion for good
app.post("/api/slips/:id/link-dismiss", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var eid = Number(req.body.expenseId);
  if (!eid) return res.status(400).json({ error: "expenseId required" });
  list[idx].link_dismissed = (list[idx].link_dismissed || []).filter(function(x) { return x !== eid; }).concat([eid]);
  savePayments(list);
  res.json({ ok: true });
});
// Link internal transfer → the expense it pays a share of; moves that share to the sender's branch
app.post("/api/slips/:id/link", auth, function(req, res) {
  var list = loadPayments();
  var reg = loadAccounts();
  var ti = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (ti === -1) return res.status(404).json({ error: "not found" });
  var t = list[ti];
  var ct = classify(t, reg);
  var share = Number(t.amount) || 0;
  // move `amt` of expense e from branch fromB to toB; the home branch keeps the remainder implicitly
  function shift(e, fromB, toB, amt) {
    var home = classify(e, reg).fromBranch || NO_BRANCH;
    var map = {};
    classify(e, reg).alloc.forEach(function(a) { map[a.branch] = a.amount; });
    var move = Math.min(amt, map[fromB] || 0);
    map[fromB] = (map[fromB] || 0) - move;
    map[toB] = (map[toB] || 0) + move;
    var split = Object.keys(map).filter(function(b) { return b !== home && map[b] > 0.009; })
      .map(function(b) { return { branch: b, amount: Math.round(map[b] * 100) / 100 }; });
    if (split.length) e.split = split; else delete e.split;
  }
  var expenseId = req.body.expenseId;
  if (expenseId == null) {
    if (!t.linked_to) return res.json({ ok: true });
    var oi = list.findIndex(function(p) { return String(p.id) === String(t.linked_to); });
    if (oi !== -1 && ct.fromBranch) shift(list[oi], ct.fromBranch, classify(list[oi], reg).fromBranch || NO_BRANCH, share);
    delete t.linked_to;
    savePayments(list);
    return res.json({ ok: true });
  }
  if (ct.kind !== "internal") return res.status(400).json({ error: "not an internal transfer" });
  if (!ct.fromBranch) return res.status(400).json({ error: "set the branch of the sending account first" });
  if (t.linked_to) return res.status(400).json({ error: "already linked — unlink first" });
  var ei = list.findIndex(function(p) { return String(p.id) === String(expenseId); });
  if (ei === -1) return res.status(404).json({ error: "expense not found" });
  var ce = classify(list[ei], reg);
  if (ce.kind !== "expense") return res.status(400).json({ error: "target must be a normal expense" });
  if (!ce.fromBranch) return res.status(400).json({ error: "set the branch of the paying account first" });
  shift(list[ei], ce.fromBranch, ct.fromBranch, share);
  t.linked_to = list[ei].id;
  savePayments(list);
  res.json({ ok: true, record: t, expense: list[ei] });
});

// Upload one image from the web app (base64). Auto-detect & process.
app.post("/api/upload", auth, async function(req, res) {
  try {
    var b64 = (req.body && req.body.imageBase64) || "";
    b64 = b64.replace(/^data:image\/\w+;base64,/, "");
    if (!b64) return res.status(400).json({ error: "no image" });
    var buf = Buffer.from(b64, "base64");
    var type = await detectImageType(b64);
    if (type === "SLIP") {
      var data = await readSlip(b64, "");
      if (data) {
        var rec = createSlipRecord(buf, data, "web");
        return res.json({ result: "slip", record: rec });
      }
      var item = createInboxItem(buf, "unknown", null, "web");
      return res.json({ result: "inbox", item: item, note: lastAiError || "slip unreadable" });
    }
    var billAmount = (type === "BILL") ? await readBillAmount(b64) : null;
    var item = createInboxItem(buf, type === "BILL" ? "bill" : "unknown", billAmount, "web");
    res.json({ result: "inbox", item: item });
  } catch (e) {
    console.error("Upload error:", e.message);
    res.status(500).json({ error: e.message });
  }
});

// Inbox item → treat as SLIP (read it, create payment)
app.post("/api/inbox/:id/as-slip", auth, async function(req, res) {
  var inbox = loadInbox();
  var idx = inbox.findIndex(function(x) { return x.id === req.params.id; });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var item = inbox[idx];
  var fpath = path.join(BILLS_DIR, item.file);
  if (!fs.existsSync(fpath)) return res.status(404).json({ error: "file missing" });
  var buf = fs.readFileSync(fpath);
  var data = await readSlip(buf.toString("base64"), "");
  if (!data) return res.status(422).json({ error: lastAiError || "could not read as slip" });
  var rec = createSlipRecord(buf, data, item.source || "web");
  fs.unlinkSync(fpath);
  inbox.splice(idx, 1);
  saveInbox(inbox);
  res.json({ record: rec });
});

// Inbox item → mark as BILL (read amount if missing)
app.post("/api/inbox/:id/as-bill", auth, async function(req, res) {
  var inbox = loadInbox();
  var idx = inbox.findIndex(function(x) { return x.id === req.params.id; });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  inbox[idx].type = "bill";
  if (inbox[idx].billAmount === null || inbox[idx].billAmount === undefined) {
    var fpath = path.join(BILLS_DIR, inbox[idx].file);
    if (fs.existsSync(fpath)) {
      inbox[idx].billAmount = await readBillAmount(fs.readFileSync(fpath).toString("base64"));
    }
  }
  saveInbox(inbox);
  res.json({ item: inbox[idx] });
});

// Match inbox bill → slip (Option B: instant amount compare, warn on mismatch)
app.post("/api/match", auth, function(req, res) {
  var slipId = req.body.slipId, inboxId = req.body.inboxId, force = !!req.body.force;
  var list = loadPayments();
  var pIdx = list.findIndex(function(p) { return String(p.id) === String(slipId); });
  if (pIdx === -1) return res.status(404).json({ error: "slip not found" });
  var inbox = loadInbox();
  var iIdx = inbox.findIndex(function(x) { return x.id === inboxId; });
  if (iIdx === -1) return res.status(404).json({ error: "inbox item not found" });
  var slipAmt = Number(list[pIdx].amount) || null;
  var billAmt = (inbox[iIdx].billAmount === 0 || inbox[iIdx].billAmount) ? Number(inbox[iIdx].billAmount) : null;
  if (!force && slipAmt !== null && billAmt !== null && Math.abs(slipAmt - billAmt) > 1) {
    return res.json({ warning: true, slipAmount: slipAmt, billAmount: billAmt });
  }
  var bills = getBillFiles(list[pIdx]);
  bills.push(inbox[iIdx].file);
  setBillFiles(list[pIdx], bills);
  list[pIdx].no_bill_expected = false;
  savePayments(list);
  inbox.splice(iIdx, 1);
  saveInbox(inbox);
  res.json({ matched: true, record: list[pIdx] });
});

// Unmatch: detach bill from slip, put it back in inbox
app.post("/api/unmatch", auth, function(req, res) {
  var list = loadPayments();
  var pIdx = list.findIndex(function(p) { return String(p.id) === String(req.body.slipId); });
  if (pIdx === -1) return res.status(404).json({ error: "slip not found" });
  var bills = getBillFiles(list[pIdx]);
  if (!bills.length) return res.status(400).json({ error: "no bill attached" });
  bills.forEach(function(f) { moveToInboxAsItem(f, "bill", null, "unmatch"); });
  setBillFiles(list[pIdx], []);
  savePayments(list);
  res.json({ ok: true });
});

// Remove ONE bill from a slip → back to inbox
app.post("/api/slips/:id/remove-bill", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var bills = getBillFiles(list[idx]);
  var f = req.body.file;
  var bIdx = bills.indexOf(f);
  if (bIdx === -1) return res.status(404).json({ error: "bill not on this slip" });
  bills.splice(bIdx, 1);
  setBillFiles(list[idx], bills);
  savePayments(list);
  moveToInboxAsItem(f, "bill", null, "removed");
  res.json({ ok: true, record: list[idx] });
});

// Add a bill directly to a slip by upload (no AI — user chose the slip)
app.post("/api/slips/:id/bill-upload", auth, function(req, res) {
  try {
    var list = loadPayments();
    var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
    if (idx === -1) return res.status(404).json({ error: "not found" });
    var b64 = (req.body && req.body.imageBase64) || "";
    b64 = b64.replace(/^data:image\/\w+;base64,/, "");
    if (!b64) return res.status(400).json({ error: "no image" });
    var buf = Buffer.from(b64, "base64");
    var fname = "img_" + Date.now() + "_" + Math.floor(Math.random()*1000) + ".jpg";
    fs.writeFileSync(path.join(BILLS_DIR, fname), buf);
    var bills = getBillFiles(list[idx]);
    bills.push(fname);
    setBillFiles(list[idx], bills);
    list[idx].no_bill_expected = false;
    savePayments(list);
    res.json({ ok: true, record: list[idx] });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// Categories
app.get("/api/categories", auth, function(req, res) { res.json(loadCategories()); });
app.post("/api/categories", auth, function(req, res) {
  var cats = req.body && req.body.categories;
  if (!Array.isArray(cats)) return res.status(400).json({ error: "categories must be an array" });
  cats = cats.map(function(c){ return String(c).trim(); }).filter(function(c){ return c.length > 0; });
  if (!cats.length) return res.status(400).json({ error: "list cannot be empty" });
  saveCategories(cats);
  res.json({ ok: true, categories: cats });
});

// Bulk auto-categorize one month (text-only AI call, chunks of 60)
app.post("/api/categorize", auth, async function(req, res) {
  try {
    var year = parseInt(req.body.year), month = parseInt(req.body.month);
    if (!year || !month) return res.status(400).json({ error: "year/month required" });
    var cats = loadCategories();
    var list = loadPayments();
    var targets = list.filter(function(p) {
      if (p.category) return false;
      if (!p.transaction_date) return false;
      var d = parseISO(p.transaction_date);
      return d.getFullYear() === year && d.getMonth() + 1 === month;
    });
    var totalTargets = targets.length;
    if (!totalTargets) return res.json({ ok: true, categorized: 0, of: 0 });
    var updated = 0;
    // Pass 1: vendor memory (no AI, free)
    var vmB = vendorCategoryMap(), rulesB = catRules();
    var freshPre = loadPayments();
    targets = targets.filter(function(p) {
      var k = vendorKey(p.recipient_name), rc = ruleCategory(p, rulesB);
      if (rc || (p.recipient_name && vmB[k])) {
        var iP = freshPre.findIndex(function(q) { return q.id === p.id; });
        if (iP !== -1 && !freshPre[iP].category) { freshPre[iP].category = rc ? rc.category : vmB[k]; freshPre[iP].category_source = rc ? "rule" : "vendor"; updated++; }
        return false;
      }
      return true;
    });
    savePayments(freshPre);
    for (var off = 0; off < targets.length; off += 60) {
      var chunk = targets.slice(off, off + 60).map(function(p) {
        return { id: p.id, purpose: p.purpose || "", recipient: p.recipient_name || "", amount: Number(p.amount) || 0 };
      });
      var resp = await aiPost({ max_tokens: 8000, messages: [{ role: "user", content:
          "You are classifying clinic expense transactions into categories.\nCategories (use the exact strings): " + JSON.stringify(cats) +
          "\nThe owner's past choices (match this style): " + JSON.stringify(categoryExamples(20)) +
          "\nTransactions: " + JSON.stringify(chunk) +
          "\nReturn ONLY a JSON array like [{\"id\":1,\"category\":\"...\"}]. Use null when nothing fits well." }] });
      var mapping = safeJson(aiText(resp));
      if (!Array.isArray(mapping)) { console.error("Categorize: no JSON array in reply"); continue; }
      var fresh = loadPayments();
      mapping.forEach(function(m) {
        if (!m || m.category == null) return;
        if (cats.indexOf(m.category) === -1) return;
        var i2 = fresh.findIndex(function(p) { return p.id === m.id; });
        if (i2 !== -1 && !fresh[i2].category) { fresh[i2].category = m.category; fresh[i2].category_source = "ai"; updated++; }
      });
      savePayments(fresh);
    }
    res.json({ ok: true, categorized: updated, of: totalTargets });
  } catch (e) {
    console.error("Categorize error:", e.message, e.response ? JSON.stringify(e.response.data) : "");
    res.status(500).json({ error: e.message });
  }
});

// Mark / unmark a slip as "no bill expected"
app.post("/api/slips/:id/no-bill", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  list[idx].no_bill_expected = !!req.body.expected;
  savePayments(list);
  res.json({ ok: true, record: list[idx] });
});

// Send a recorded slip back to the inbox (deletes the transaction; bills return too)
app.post("/api/slips/:id/to-inbox", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var p = list[idx];
  // as:"bill" = the picture was a bill read as a slip by mistake → it goes to the inbox as a bill with the amount already read
  var asBill = req.body && req.body.as === "bill";
  var amt = asBill && p.amount != null && p.amount !== "" && !isNaN(Number(p.amount)) ? Number(p.amount) : null;
  var item = null;
  getBillFiles(p).forEach(function(f) { moveToInboxAsItem(f, "bill", null, "back"); });
  if (p.imageFile) {
    var oldPath = path.join(SLIPS_DIR, p.imageFile);
    var newName = "img_" + Date.now() + "_" + Math.floor(Math.random()*1000) + ".jpg";
    try {
      if (fs.existsSync(oldPath)) fs.renameSync(oldPath, path.join(BILLS_DIR, newName));
      item = moveToInboxAsItem(newName, asBill ? "bill" : "unknown", amt, "back");
    } catch (e) { console.error("to-inbox move error:", e.message); }
  }
  list.splice(idx, 1);
  savePayments(list);
  if (asBill && item && amt === null) readInboxAmountsInBackground([item.id]);
  res.json({ ok: true, item: item });
});

// Batch inbox actions: mark as bill (instant, amounts read in background) or delete
app.post("/api/inbox/batch", auth, function(req, res) {
  var ids = Array.isArray(req.body.ids) ? req.body.ids : [];
  var action = req.body.action;
  if (!ids.length) return res.status(400).json({ error: "no ids" });
  var inbox = loadInbox();
  if (action === "bill") {
    var needAmount = [];
    ids.forEach(function(id) {
      var idx = inbox.findIndex(function(x) { return x.id === id; });
      if (idx === -1) return;
      inbox[idx].type = "bill";
      if (inbox[idx].billAmount === null || inbox[idx].billAmount === undefined) needAmount.push(id);
    });
    saveInbox(inbox);
    if (needAmount.length) readInboxAmountsInBackground(needAmount);
    return res.json({ ok: true, marked: ids.length, readingAmounts: needAmount.length });
  }
  if (action === "delete") {
    var deleted = 0;
    ids.forEach(function(id) {
      var idx = inbox.findIndex(function(x) { return x.id === id; });
      if (idx === -1) return;
      var fp = path.join(BILLS_DIR, inbox[idx].file);
      if (fs.existsSync(fp)) { try { fs.unlinkSync(fp); } catch(e) {} }
      inbox.splice(idx, 1);
      deleted++;
    });
    saveInbox(inbox);
    return res.json({ ok: true, deleted: deleted });
  }
  res.status(400).json({ error: "unknown action" });
});

// Edit slip fields
app.patch("/api/slips/:id", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var allowed = ["amount","transaction_date","transaction_time","bank_from","account_from","bank_to","account_to","recipient_name","purpose","reference_number","category","evidence_note","date_ok","dup_ok","recipient_ok","cost_type","cost_month","stmt_ok","prepaid","prepaid_from","prepaid_months"];
  var newName = req.body.recipient_name;
  if (newName !== undefined && newName && list[idx].recipient_name && newName !== list[idx].recipient_name && !list[idx].recipient_read) {
    list[idx].recipient_read = list[idx].recipient_name; // what the AI read — used to auto-correct the same misread next time
  }
  var catBefore = list[idx].category || null;
  allowed.forEach(function(f) {
    if (req.body[f] !== undefined) list[idx][f] = req.body[f];
  });
  // a person picked a different category, or ticked "category is right" → no longer an automatic pick
  if ((req.body.category !== undefined && (req.body.category || null) !== catBefore) || req.body.cat_ok === true) {
    if (list[idx].category) { list[idx].category_source = "manual"; list[idx].cat_ok = true; }
    else { delete list[idx].category_source; delete list[idx].cat_ok; }
  }
  if (list[idx].cost_type && COST_TYPES.indexOf(list[idx].cost_type) === -1) delete list[idx].cost_type;
  if (!list[idx].cost_type) delete list[idx].cost_type;
  if (list[idx].cost_month && !/^\d{4}-\d{2}$/.test(list[idx].cost_month)) delete list[idx].cost_month;
  if (!list[idx].cost_month) delete list[idx].cost_month;
  // prepaid: flag + (optional) first month and number of months to spread over
  if (!list[idx].prepaid) { delete list[idx].prepaid; delete list[idx].prepaid_from; delete list[idx].prepaid_months; }
  else {
    list[idx].prepaid = true;
    if (!/^\d{4}-\d{2}$/.test(list[idx].prepaid_from || "")) delete list[idx].prepaid_from;
    var pm = parseInt(list[idx].prepaid_months);
    if (pm >= 1 && pm <= 120) list[idx].prepaid_months = pm; else delete list[idx].prepaid_months;
  }
  if (list[idx].category) {
    var catsP = loadCategories();
    if (catsP.indexOf(list[idx].category) === -1) list[idx].category = null;
  }
  // display id = yymmNN of the transaction month — re-number when the date moves to another month
  var td = list[idx].transaction_date;
  var wantPrefix = td && /^\d{4}-\d{2}/.test(td) ? td.slice(2, 4) + td.slice(5, 7) : null;
  if (wantPrefix && (!list[idx].display_id || String(list[idx].display_id).indexOf(wantPrefix) !== 0)) {
    if (list[idx].display_id) list[idx].old_display_ids = (list[idx].old_display_ids || []).concat([String(list[idx].display_id)]);
    list[idx].display_id = nextDisplayId(td);
  }
  savePayments(list);
  res.json(list[idx]);
});

app.delete("/api/slips/:id", auth, function(req, res) {
  var list = loadPayments();
  var idx = list.findIndex(function(p) { return String(p.id) === String(req.params.id); });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  list.splice(idx, 1);
  savePayments(list);
  res.json({ ok: true });
});

app.delete("/api/inbox/:id", auth, function(req, res) {
  var inbox = loadInbox();
  var idx = inbox.findIndex(function(x) { return x.id === req.params.id; });
  if (idx === -1) return res.status(404).json({ error: "not found" });
  var fpath = path.join(BILLS_DIR, inbox[idx].file);
  if (fs.existsSync(fpath)) { try { fs.unlinkSync(fpath); } catch(e) {} }
  inbox.splice(idx, 1);
  saveInbox(inbox);
  res.json({ ok: true });
});

// ── Routes ─────────────────────────────────────────────────────────────────
app.get("/", function(req, res) { res.send("✅ Slip Tracker Bot is running!"); });
app.get("/app", function(req, res) { res.sendFile(path.join(__dirname, "webapp.html")); });
app.use("/slips", authOrSigned, express.static(SLIPS_DIR));
app.use("/bills", authOrSigned, express.static(BILLS_DIR));
app.use("/dashboard", authOrSigned, express.static(path.join(__dirname, "dashboard")));
app.get("/api/report", authOrSigned, async function(req, res) {
  var now = new Date(); var year = parseInt(req.query.year) || now.getFullYear(); var month = parseInt(req.query.month) || now.getMonth() + 1;
  try { var file = await makeReport(year, month); res.download(file, "Payment_Report_"+year+"_"+String(month).padStart(2,"0")+".xlsx"); }
  catch(err) { res.status(500).send("Error: " + err.message); }
});

app.post("/webhook", function(req, res) {
  console.log("WEBHOOK HIT!");
  res.status(200).end();
  if (!req.body || !req.body.events) return;
  req.body.events.forEach(function(event) {
    handleEvent(event).catch(function(err) { console.error("Event error:", err.message); });
  });
});

if (require.main === module) {
  app.listen(PORT, function() {
    console.log("✅ Slip Tracker v8 running on port " + PORT);
    setTimeout(function() { scheduleTick(); }, 30 * 1000);
    setInterval(function() { scheduleTick(); driveAutoSync(); }, 10 * 60 * 1000);
  });
}
// exported for offline test scripts only
module.exports = { incomeCheck: incomeCheck, statsRecon: statsRecon, app: app, client: client, classify: classify, loadAccounts: loadAccounts, checkMonth: checkMonth, monthTotals: monthTotals, makeReport: makeReport, scheduleTick: scheduleTick, linkSuggestions: linkSuggestions, nameMatchesAlias: nameMatchesAlias, readinessText: readinessText, reportReadyText: reportReadyText, suggestYearFix: suggestYearFix, suspectDates: suspectDates, duplicateOf: duplicateOf, similarToAccount: similarToAccount, correctedName: correctedName, pnlMonth: pnlMonth, loadPnl: loadPnl,
  importStatement: importStatement, importAny: importAny, parseDailyReport: parseDailyReport, monthFromPath: monthFromPath, isBeforeReadFrom: isBeforeReadFrom, missingDailyDates: missingDailyDates, salesRouting: salesRouting, balanceEstimate: balanceEstimate, balanceText: balanceText, pnlReadiness: pnlReadiness, overviewText: overviewText, reconMonth: reconMonth, payrollPlan: payrollPlan, applyPayroll: applyPayroll, driveSync: driveSync, parseCounterparty: parseCounterparty, loadStatements: loadStatements };
