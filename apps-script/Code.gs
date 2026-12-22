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
const GOLD = "#D9A24E", DARK = "#1E1B18", CREAM = "#F6EBD6", LINE = "#E6DCCB";
const PHOTO = "https://cthrnjycee005.github.io/hapag-kitchen/sheet/photo.jpg";
const TOP = 3;        // row of the column titles; names start below it
const CAL = 5;        // calendar starts in column E (D is a gap)

/* ---------- the counter sends a sale ---------- */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_("bad"); }
  if (!d || d.token !== TOKEN) return out_("no");
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.kind === "bookings") saveBookings_(d.list || []);
    else if (/^[A-Z]{3}-[A-Z0-9]{4,8}$/.test(String(d.code || "")) && COLS[d.col]) save_(d);
    else return out_("no");
  } finally { lock.releaseLock(); }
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
    const last = lastRowList_(sh);
    dayRow = last + (last > TOP ? 2 : 1);
    const r = sh.getRange(dayRow, 1, 1, 3);
    r.merge().setValue("📅  " + dayLabel).setFontWeight("bold").setFontColor(DARK).setFontFamily("Georgia")
      .setBackground(CREAM).setHorizontalAlignment("left").setFontSize(11)
      .setBorder(true, true, true, true, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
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
  style_(sh, when);
  const def = ss.getSheetByName("Sheet1");
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  return sh;
}

function style_(sh, when) {
  if (sh.getMaxColumns() < 11) sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
  if (sh.getMaxColumns() > 11) sh.deleteColumns(12, sh.getMaxColumns() - 11);
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 3, 260);
  sh.setColumnWidth(4, 30);
  sh.setColumnWidths(CAL, 7, 110);
  const n = sh.getMaxRows();
  sh.getRange(1, 1, n, 11).setFontFamily("Roboto").setFontSize(10).setVerticalAlignment("middle").setFontColor("#2B2622");
  // banner: the name as real text (sharp) + the food photo
  const t = "Coastal Biryani\nSales & bookings  ·  Macabebe, Pampanga";
  sh.getRange(1, 1, 1, 11).breakApart();
  const title = SpreadsheetApp.newRichTextValue().setText(t)
    .setTextStyle(0, 15, SpreadsheetApp.newTextStyle().setFontFamily("Georgia").setFontSize(26).setBold(true).setForegroundColor("#F2C879").build())
    .setTextStyle(15, t.length, SpreadsheetApp.newTextStyle().setFontFamily("Georgia").setFontSize(11).setItalic(true).setForegroundColor("#E7DFD2").build())
    .build();
  sh.getRange(1, 1, 1, 3).merge().setRichTextValue(title).setBackground("#151413").setHorizontalAlignment("center").setWrap(true);
  sh.getRange(1, 4, 1, 8).merge().setFormula('=IMAGE("' + PHOTO + '",2)').setBackground("#151413");
  sh.setRowHeight(1, 120);
  sh.getRange(2, 1, 1, 11).setBackground("#151413");
  sh.setRowHeight(2, 10);
  // list titles
  sh.getRange(TOP, 1, 1, 3).setValues([HEAD]);
  sh.getRange(TOP, CAL, 1, 7).merge().setValue("Upcoming bookings");
  [sh.getRange(TOP, 1, 1, 3), sh.getRange(TOP, CAL, 1, 7)].forEach(function (r) {
    r.setFontWeight("bold").setFontColor(GOLD).setBackground(DARK).setHorizontalAlignment("center").setFontSize(11).setFontFamily("Georgia")
      .setBorder(null, null, true, null, null, null, GOLD, SpreadsheetApp.BorderStyle.SOLID_THICK);
  });
  sh.setRowHeight(TOP, 36);
  sh.setRowHeightsForced(TOP + 1, n - TOP, 30);
  sh.getRange(TOP + 1, 1, n - TOP, 3).setBorder(null, true, null, true, true, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
  sh.setFrozenRows(TOP);
  sh.setTabColor(GOLD);
  drawCalendar_(sh, when, bookingsFor_(when));
}

/* ---------- calendar of pending bookings ---------- */
function saveBookings_(list) {
  const ss = SpreadsheetApp.getActive();
  const bk = bookSheet_(ss);
  const old = bk.getLastRow() > 1 ? bk.getRange(2, 1, bk.getLastRow() - 1, 6).getValues() : [];
  const months = {};
  old.forEach(function (r) { months[String(r[1]).slice(0, 7)] = 1; });
  if (bk.getLastRow() > 1) bk.getRange(2, 1, bk.getLastRow() - 1, 6).clearContent();
  const rows = list.filter(function (b) { return /^RSV-/.test(b.code) && /^\d{4}-\d{2}-\d{2}$/.test(b.date); })
    .slice(0, 500).map(function (b) { months[b.date.slice(0, 7)] = 1; return [b.code, b.date, String(b.time || ""), clean_(b.name), Number(b.pax) || 0, b.status === "verify" ? "verify" : "confirmed"]; });
  if (rows.length) bk.getRange(2, 1, rows.length, 6).setNumberFormat("@").setValues(rows);
  months[Utilities.formatDate(new Date(), TZ, "yyyy-MM")] = 1;
  Object.keys(months).forEach(function (ym) {
    const when = new Date(ym + "-15T12:00:00+08:00");
    if (when < new Date(Utilities.formatDate(new Date(), TZ, "yyyy-MM") + "-01T00:00:00+08:00")) return; // past months stay as they were
    const sh = monthSheet_(ss, when);
    drawCalendar_(sh, when, bookingsFor_(when));
  });
}

function bookingsFor_(when) {
  const ym = Utilities.formatDate(when, TZ, "yyyy-MM");
  const bk = bookSheet_(SpreadsheetApp.getActive());
  if (bk.getLastRow() < 2) return [];
  return bk.getRange(2, 1, bk.getLastRow() - 1, 6).getDisplayValues()
    .filter(function (r) { return r[0] && String(r[1]).slice(0, 7) === ym; })
    .map(function (r) { return { code: r[0], date: r[1], time: r[2], name: r[3], pax: r[4], status: r[5] }; })
    .sort(function (a, b) { return a.date === b.date ? mins_(a.time) - mins_(b.time) : a.date < b.date ? -1 : 1; });
}

function drawCalendar_(sh, when, list) {
  const r0 = TOP + 1, rows = sh.getMaxRows() - TOP;
  const area = sh.getRange(r0, CAL, rows, 7);
  area.breakApart().clear();
  area.setFontFamily("Roboto").setFontSize(11).setVerticalAlignment("middle").setFontColor("#2B2622");
  const y = Number(Utilities.formatDate(when, TZ, "yyyy")), m = Number(Utilities.formatDate(when, TZ, "M"));
  const first = new Date(Date.UTC(y, m - 1, 1)), days = new Date(Date.UTC(y, m, 0)).getUTCDate(), start = first.getUTCDay();
  const today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  const per = {};
  list.forEach(function (b) { per[b.date] = (per[b.date] || 0) + 1; });

  sh.getRange(r0, CAL, 1, 7).merge().setValue(Utilities.formatDate(when, TZ, "MMMM yyyy"))
    .setFontFamily("Georgia").setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center").setBackground(CREAM).setFontColor(DARK);
  sh.getRange(r0 + 1, CAL, 1, 7).setValues([["Su", "Mo", "Tu", "We", "Th", "Fr", "Sa"]])
    .setFontWeight("bold").setFontColor("#8A7F70").setHorizontalAlignment("center").setFontSize(10);
  const grid = [], bgs = [], fonts = [], weights = [];
  for (let w = 0; w < 6; w++) {
    const g = [], bg = [], fc = [], fw = [];
    for (let k = 0; k < 7; k++) {
      const day = w * 7 + k - start + 1;
      if (day < 1 || day > days) { g.push(""); bg.push("#FFFFFF"); fc.push("#2B2622"); fw.push("normal"); continue; }
      const iso = y + "-" + ("0" + m).slice(-2) + "-" + ("0" + day).slice(-2);
      const c = per[iso] || 0;
      g.push(c ? day + " · " + c : String(day));
      bg.push(c ? GOLD : "#FFFFFF");
      fc.push(c ? DARK : (iso < today ? "#B8AFA3" : "#2B2622"));
      fw.push(c || iso === today ? "bold" : "normal");
    }
    grid.push(g); bgs.push(bg); fonts.push(fc); weights.push(fw);
  }
  sh.getRange(r0 + 2, CAL, 6, 7).setValues(grid).setBackgrounds(bgs).setFontColors(fonts).setFontWeights(weights)
    .setHorizontalAlignment("center").setNumberFormat("@").setFontSize(12)
    .setBorder(true, true, true, true, true, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
  const tIdx = (Number(today.slice(8)) + start - 1);
  if (today.slice(0, 7) === y + "-" + ("0" + m).slice(-2)) {
    sh.getRange(r0 + 2 + Math.floor(tIdx / 7), CAL + (tIdx % 7)).setBorder(true, true, true, true, null, null, DARK, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  sh.getRange(r0 + 8, CAL, 1, 7).merge().setValue("Gold = has bookings · number = how many")
    .setFontSize(9).setFontColor("#8A7F70").setHorizontalAlignment("center");

  // list under the calendar
  const L = r0 + 10;
  sh.getRange(L, CAL, 1, 7).merge().setValue("Pending bookings (" + list.length + ")")
    .setFontFamily("Georgia").setFontWeight("bold").setBackground(DARK).setFontColor(GOLD).setHorizontalAlignment("center");
  if (!list.length) {
    sh.getRange(L + 1, CAL, 1, 7).merge().setValue("No pending bookings this month").setFontColor("#8A7F70").setHorizontalAlignment("center");
    return;
  }
  list.slice(0, rows - 12).forEach(function (b, i) {
    const d = new Date(b.date + "T12:00:00+08:00");
    const txt = Utilities.formatDate(d, TZ, "EEE, MMM d") + "  ·  " + b.time + "  ·  " + b.name + "  ·  " + b.pax + (Number(b.pax) === 1 ? " guest" : " guests") + (b.status === "verify" ? "  ·  ⏳ checking payment" : "");
    sh.getRange(L + 1 + i, CAL, 1, 7).merge().setValue(txt).setHorizontalAlignment("left").setFontSize(10)
      .setBackground(i % 2 ? "#FBF6EC" : "#FFFFFF").setNote(b.code)
      .setBorder(null, true, true, true, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
  });
}

function bookSheet_(ss) {
  let sh = ss.getSheetByName("_bookings");
  if (!sh) {
    sh = ss.insertSheet("_bookings");
    sh.appendRow(["Code", "Date", "Time", "Name", "Guests", "Status"]);
    sh.hideSheet();
  }
  return sh;
}

function mins_(t) {
  const m = String(t).match(/(\d{1,2}):(\d{2})\s*([AP]M)?/i);
  if (!m) return 0;
  let h = Number(m[1]) % 12;
  if (m[3] && m[3].toUpperCase() === "PM") h += 12;
  if (!m[3] && Number(m[1]) === 12) h = 12;
  return h * 60 + Number(m[2]);
}

/* run once from the editor: builds this month's tab with the design */
function setupSheet() {
  const ss = SpreadsheetApp.getActive();
  const when = new Date();
  const sh = ss.getSheetByName(Utilities.formatDate(when, TZ, "MMMM yyyy"));
  if (sh) style_(sh, when); else monthSheet_(ss, when);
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
  if (n <= TOP) return TOP;
  const v = sh.getRange(TOP + 1, col, n - TOP, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== "") return TOP + 1 + i;
  return TOP;
}
function lastRowList_(sh) { return Math.max(lastRowCol_(sh, 1), lastRowCol_(sh, 2), lastRowCol_(sh, 3), TOP); }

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
