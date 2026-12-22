/**
 * Coastal Biryani · Sales backup (Google Sheets)
 *
 * Every finished sale from the counter lands here:
 *   Column A  Walk-in            (orders at the counter)
 *   Column B  Delivery / Pick-up (online orders)
 *   Column C  Reservation        (closed bills and no-shows)
 * One tab per month, with a date row for each day.
 * Click a customer's name to open their receipt.
 *
 * Setup: see SETUP.md beside this file.
 */

const TOKEN = "cb-7Kq2xV9";          // must match SHEET_TOKEN in the counter
const TZ = "Asia/Manila";
const COLS = { dinein: 1, online: 2, reservation: 3 };
const HEAD = ["Walk-in", "Delivery / Pick-up", "Reservation"];
const GOLD = "#D9A24E", DARK = "#1E1B18";

/* ---------- the counter sends a sale ---------- */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_("bad"); }
  if (!d || d.token !== TOKEN || !/^[A-Z]{3}-[A-Z0-9]{4,8}$/.test(String(d.code || "")) || !COLS[d.col]) return out_("no");
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { save_(d); } finally { lock.releaseLock(); }
  return out_("ok");
}

function save_(d) {
  const ss = SpreadsheetApp.getActive();
  const data = dataSheet_(ss);
  // already saved? (the counter can send twice if someone taps fast)
  if (data.getRange("A:A").createTextFinder(d.code).matchEntireCell(true).findNext()) return;

  delete d.token;
  const when = new Date(d.at || Date.now());
  data.appendRow([d.code, Utilities.formatDate(when, TZ, "yyyy-MM-dd HH:mm"), d.col, clean_(d.name), JSON.stringify(d)]);

  const sh = monthSheet_(ss, when);
  const dayLabel = Utilities.formatDate(when, TZ, "EEEE, MMMM d");
  const props = PropertiesService.getDocumentProperties();
  const key = "day_" + sh.getSheetId();
  let dayRow = Number(props.getProperty(key + "_row") || 0);
  if (props.getProperty(key) !== dayLabel || !dayRow) {
    dayRow = Math.max(lastRowAll_(sh), 1) + 1 + (lastRowAll_(sh) > 1 ? 1 : 0);
    const r = sh.getRange(dayRow, 1, 1, 3);
    r.merge().setValue("📅  " + dayLabel).setFontWeight("bold").setFontColor(DARK).setFontFamily("Georgia")
      .setBackground("#F6EBD6").setHorizontalAlignment("left").setFontSize(11)
      .setBorder(true, true, true, true, null, null, "#E6DCCB", SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(dayRow, 30);
    props.setProperty(key, dayLabel);
    props.setProperty(key + "_row", String(dayRow));
  }

  const col = COLS[d.col];
  const row = Math.max(lastRowCol_(sh, col), dayRow) + 1;
  const url = ScriptApp.getService().getUrl() + "?r=" + encodeURIComponent(d.code);
  const label = clean_(d.name) || d.code;
  const rich = SpreadsheetApp.newRichTextValue().setText(label).setLinkUrl(url).build();
  sh.getRange(row, col).setRichTextValue(rich).setNote(d.code + " · ₱" + money_(d.total)).setFontColor("#9C5B12").setHorizontalAlignment("left");
}

/* ---------- clicking a name opens the receipt ---------- */
function doGet(e) {
  const code = String((e && e.parameter && e.parameter.r) || "");
  if (!/^[A-Z]{3}-[A-Z0-9]{4,8}$/.test(code)) return page_("<p class='miss'>Open a receipt by clicking a name in the sales sheet.</p>");
  const hit = dataSheet_(SpreadsheetApp.getActive()).getRange("A:A").createTextFinder(code).matchEntireCell(true).findNext();
  if (!hit) return page_("<p class='miss'>No receipt found for " + esc_(code) + ".</p>");
  const d = JSON.parse(hit.offset(0, 4).getValue());
  return page_(receipt_(d));
}

function receipt_(d) {
  const at = new Date(d.at);
  const kind = d.col === "dinein" ? "Walk-in" : d.col === "reservation" ? (d.kind === "noshow" ? "Reservation · no-show" : "Reservation · dine-in")
    : d.type === "delivery" ? "Delivery" : "Pick-up";
  const line = (k, v) => "<div class='ln'><span>" + k + "</span><b>" + v + "</b></div>";
  let h = "<div class='paper'><div class='hd'><div class='nm'>Coastal Biryani</div><div class='sub'>Macabebe, Pampanga</div></div>";
  h += "<div class='kind'>" + esc_(kind) + "</div>";
  h += line("Code", esc_(d.code)) + line("Date", Utilities.formatDate(at, TZ, "MMM d, yyyy · h:mm a"));
  h += "<hr>";
  if (d.col === "dinein") h += line("Table", esc_(d.table || "—"));
  else {
    h += line("Customer", esc_(d.name));
    if (d.mobile) h += line("Mobile", esc_(d.mobile));
    if (d.col === "online" && d.type === "delivery" && d.address) h += "<div class='ln col'><span>Deliver to</span><b>" + esc_(d.address) + "</b></div>";
    if (d.col === "online" && d.when) h += line("Time", esc_(d.when));
    if (d.res) { const rd = /^\d{4}-\d{2}-\d{2}$/.test(d.res.date) ? Utilities.formatDate(new Date(d.res.date + "T12:00:00+08:00"), TZ, "MMM d, yyyy") : d.res.date; h += line("Booked for", esc_(rd) + " · " + esc_(d.res.time)); h += line("Guests", esc_(d.res.pax)); }
  }
  if (d.note) h += "<div class='ln col'><span>Note</span><b>" + esc_(d.note) + "</b></div>";
  h += "<hr>";
  if ((d.items || []).length) {
    d.items.forEach(function (i) { h += "<div class='it'><span>" + esc_(i[1]) + " × " + esc_(i[0]) + "</span><b>₱" + money_(i[1] * i[2]) + "</b></div>"; });
    h += "<hr>";
    h += line("Subtotal", "₱" + money_(d.sub));
    if (d.col === "online" && d.type === "delivery") h += line("Delivery fee", d.fee ? "₱" + money_(d.fee) : "Free");
    if (d.col === "reservation") h += line("Less reservation fee", "−₱" + money_(d.fee));
  } else if (d.kind === "noshow") {
    h += "<p class='miss'>Guest didn't arrive. Reservation fee kept (non-refundable).</p>";
  }
  h += "<div class='tot'><span>" + (d.col === "reservation" && d.kind !== "noshow" ? "Guest paid" : "Total") + "</span><b>₱" + money_(d.total) + "</b></div>";
  h += "<hr>";
  const p = d.pay || {};
  h += line("Paid by", esc_(p.method || "—"));
  if (p.ref) h += line("Reference no.", esc_(p.ref));
  if (p.method === "Cash" && p.cash) { h += line("Cash", "₱" + money_(p.cash)); h += line("Change", "₱" + money_(p.change)); }
  if (d.col === "reservation") h += line("Reservation fee", "₱" + money_(d.fee) + " (paid online)");
  h += "<div class='paid'>PAID</div><div class='ft'>Sales record copy · not an official receipt</div></div>";
  h += "<button class='pr' onclick='window.print()'>Print</button>";
  return h;
}

function page_(body) {
  const css = "body{margin:0;background:#EFEAE2;font-family:'Courier New',ui-monospace,monospace;color:#222;padding:28px 12px}" +
    ".paper{max-width:340px;margin:0 auto;background:#fff;padding:22px 20px 18px;box-shadow:0 6px 24px rgba(0,0,0,.12);border-top:6px solid " + GOLD + "}" +
    ".hd{text-align:center;margin-bottom:8px}.nm{font-family:Georgia,serif;font-size:22px;font-weight:700}.sub{font-size:12px;color:#666}" +
    ".kind{text-align:center;font-weight:700;font-size:13px;margin:6px 0 10px;letter-spacing:.04em}" +
    ".ln,.it,.tot{display:flex;justify-content:space-between;gap:12px;font-size:13px;margin:4px 0}.ln b,.it b{font-weight:600;text-align:right}" +
    ".ln.col{flex-direction:column;gap:2px}.ln.col b{text-align:left}" +
    ".tot{font-size:17px;font-weight:700;margin-top:8px}hr{border:0;border-top:1px dashed #999;margin:10px 0}" +
    ".paid{margin:14px auto 4px;width:max-content;border:2px solid #2F855A;color:#2F855A;font-weight:700;padding:3px 14px;transform:rotate(-4deg);letter-spacing:.2em}" +
    ".ft{text-align:center;font-size:11px;color:#888;margin-top:8px}.miss{text-align:center;color:#555;font-size:14px}" +
    ".pr{display:block;margin:16px auto 0;background:" + DARK + ";color:#fff;border:0;border-radius:8px;padding:10px 22px;font:600 14px system-ui;cursor:pointer}" +
    "@media print{body{background:#fff;padding:0}.paper{box-shadow:none}.pr{display:none}}";
  return HtmlService.createHtmlOutput("<!doctype html><html><head><meta name='viewport' content='width=device-width,initial-scale=1'><style>" + css + "</style></head><body>" + body + "</body></html>")
    .setTitle("Receipt · Coastal Biryani")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/* ---------- sheet helpers ---------- */
function monthSheet_(ss, when) {
  const name = Utilities.formatDate(when, TZ, "MMMM yyyy");
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name, 0);
  style_(sh);
  const def = ss.getSheetByName("Sheet1");
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  return sh;
}

function style_(sh) {
  if (sh.getMaxColumns() > 3) sh.deleteColumns(4, sh.getMaxColumns() - 3);
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 3, 260);
  const all = sh.getRange(1, 1, sh.getMaxRows(), 3);
  all.setFontFamily("Roboto").setFontSize(11).setVerticalAlignment("middle").setFontColor("#2B2622");
  // column lines so the three lists read clearly
  all.setBorder(null, true, null, true, true, null, "#E6DCCB", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, 1, 3).setValues([HEAD]).setFontWeight("bold").setFontColor(GOLD).setBackground(DARK)
    .setHorizontalAlignment("center").setFontSize(12).setFontFamily("Georgia")
    .setBorder(null, null, true, null, null, null, GOLD, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(1, 40);
  sh.setRowHeightsForced(2, sh.getMaxRows() - 1, 26);
  sh.setFrozenRows(1);
  sh.setTabColor(GOLD);
}

/* run once from the editor: makes this month's tab right away */
function setupSheet() {
  monthSheet_(SpreadsheetApp.getActive(), new Date());
}

function dataSheet_(ss) {
  let sh = ss.getSheetByName("_data");
  if (!sh) {
    sh = ss.insertSheet("_data");
    sh.appendRow(["Code", "Saved", "Column", "Name", "Receipt data"]);
    sh.hideSheet();
  }
  return sh;
}

function lastRowCol_(sh, col) {
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const v = sh.getRange(1, col, n, 1).getValues();
  for (let i = n - 1; i >= 0; i--) if (v[i][0] !== "") return i + 1;
  return 1;
}
function lastRowAll_(sh) { return Math.max(sh.getLastRow(), 1); }

function money_(n) { n = Number(n) || 0; return n.toLocaleString("en-US", { minimumFractionDigits: n % 1 ? 2 : 0, maximumFractionDigits: 2 }); }
function clean_(s) { return String(s || "").replace(/^[=+\-@]+/, "").slice(0, 80); }
function esc_(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
function out_(t) { return ContentService.createTextOutput(t); }

/* ---------- run once from the editor to try it ---------- */
function testSale() {
  save_({ code: "ORD-TEST" + Math.floor(Math.random() * 90 + 10), col: "online", kind: "order", at: Date.now(), name: "Test Customer", mobile: "0912 345 6789",
    type: "delivery", address: "Apalit, Pampanga", when: "ASAP", items: [["Bangus Sisig with 2 Cups of Rice", 1, 279], ["Beef Kare-Kare with 2 Cups of Rice", 1, 297]],
    sub: 576, fee: 60, total: 636, pay: { method: "GCash/Maya", ref: "" } });
}
