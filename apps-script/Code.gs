/**
 * Coastal Biryani · Sales backup (Google Sheets)
 *
 * Every finished sale from the counter lands here:
 *   Column A  Walk-in            (orders at the counter)
 *   Column B  Delivery / Pick-up (online orders)
 *   Column C  Reservation        (closed bills and no-shows)
 * One tab per month, with a date row for each day.
 * Click a customer's name to open their receipt.
 * The bookings calendar opens in a panel on the right (menu: Coastal Biryani).
 *
 * Setup: see SETUP.md beside this file.
 */

const TOKEN = "cb-7Kq2xV9";          // must match SHEET_TOKEN in the counter
const TZ = "Asia/Manila";
const COLS = { dinein: 1, online: 2, reservation: 3 };
const HEAD = ["🍽️  Walk-in", "🛵  Delivery / Pick-up", "📅  Reservation"];
const KEYS = ["dinein", "online", "reservation"];
const GOLD = "#D9A24E", DARK = "#1E1B18", CREAM = "#F6EBD6", LINE = "#E6DCCB";
const PHOTO = "https://cthrnjycee005.github.io/hapag-kitchen/sheet/photo-wide.jpg";
const TOP = 4;        // rows 1-4: banner, gap, column titles, month totals; names start below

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
  // payment screenshot: keep it as a file in the owner's Drive, not inside the sheet
  if (d.pay && d.pay.proof) {
    try { d.pay.proofId = saveProof_(d.pay.proof, d.code, when); } catch (err) { console.error(err); }
    delete d.pay.proof;
  }
  data.appendRow([d.code, Utilities.formatDate(when, TZ, "yyyy-MM-dd HH:mm"), d.col, clean_(d.name), JSON.stringify(d), Number(d.total) || 0, Utilities.formatDate(when, TZ, "yyyy-MM")]);

  const sh = monthSheet_(ss, when);
  const dayLabel = Utilities.formatDate(when, TZ, "EEEE, MMMM d");
  const props = PropertiesService.getDocumentProperties();
  const key = "day_" + sh.getSheetId();
  let dayRow = Number(props.getProperty(key + "_row") || 0);
  // the date row may have been deleted by hand: check it's still there
  if (dayRow && String(sh.getRange(dayRow, 1).getValue()).indexOf(dayLabel) < 0) dayRow = 0;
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
  const label = clean_(d.name) || d.code;
  const rich = SpreadsheetApp.newRichTextValue().setText(label).build();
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
  if (p.proofId) {
    try {
      const b = DriveApp.getFileById(p.proofId).getBlob();
      h += "<hr><div class='ln'><span>Payment screenshot</span><b>tap to enlarge</b></div><img class='proof' alt='Payment screenshot' onclick='this.classList.toggle(\"big\")' src='data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes()) + "'>";
    } catch (err) { h += "<p class='miss'>Payment screenshot was moved or deleted from Drive.</p>"; }
  }
  h += "<div class='paid'>PAID</div><div class='ft'>Sales record copy · not an official receipt</div></div>";
  h += "<button class='pr' onclick='window.print()'>Print</button>";
  return h;
}

const RECEIPT_CSS = "body{margin:0;background:#EFEAE2;font-family:'Courier New',ui-monospace,monospace;color:#222;padding:28px 12px}" +
    ".paper{max-width:340px;margin:0 auto;background:#fff;padding:22px 20px 18px;box-shadow:0 6px 24px rgba(0,0,0,.12);border-top:6px solid " + GOLD + "}" +
    ".hd{text-align:center;margin-bottom:8px}.nm{font-family:Georgia,serif;font-size:22px;font-weight:700}.sub{font-size:12px;color:#666}" +
    ".kind{text-align:center;font-weight:700;font-size:13px;margin:6px 0 10px;letter-spacing:.04em}" +
    ".ln,.it,.tot{display:flex;justify-content:space-between;gap:12px;font-size:13px;margin:4px 0}.ln b,.it b{font-weight:600;text-align:right}" +
    ".ln.col{flex-direction:column;gap:2px}.ln.col b{text-align:left}" +
    ".tot{font-size:17px;font-weight:700;margin-top:8px}hr{border:0;border-top:1px dashed #999;margin:10px 0}" +
    ".paid{margin:14px auto 4px;width:max-content;border:2px solid #2F855A;color:#2F855A;font-weight:700;padding:3px 14px;transform:rotate(-4deg);letter-spacing:.2em}" +
    ".proof{display:block;width:100%;margin-top:8px;border:1px solid #ddd;border-radius:6px;cursor:zoom-in}" +
    ".proof.big{position:fixed;inset:0;width:100%;height:100%;object-fit:contain;background:rgba(0,0,0,.88);margin:0;border:0;border-radius:0;z-index:9;cursor:zoom-out}" +
    ".ft{text-align:center;font-size:11px;color:#888;margin-top:8px}.miss{text-align:center;color:#555;font-size:14px}" +
    ".pr{display:block;margin:16px auto 0;background:" + DARK + ";color:#fff;border:0;border-radius:8px;padding:10px 22px;font:600 14px system-ui;cursor:pointer}" +
    "@media print{body{background:#fff;padding:0}.paper{box-shadow:none}.pr{display:none}}";
function page_(body) {
  const css = RECEIPT_CSS;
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
  if (sh.getMaxColumns() > 3) sh.deleteColumns(4, sh.getMaxColumns() - 3);
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 3, 450);
  const n = sh.getMaxRows();
  sh.getRange(1, 1, n, 3).setFontFamily("Roboto").setFontSize(10).setVerticalAlignment("middle").setFontColor("#2B2622");
  // banner: the name as real text (sharp) + the food photo
  const t = "Coastal Biryani\nSales & bookings  ·  Macabebe, Pampanga";
  sh.getRange(1, 1, 1, 3).breakApart();
  const title = SpreadsheetApp.newRichTextValue().setText(t)
    .setTextStyle(0, 15, SpreadsheetApp.newTextStyle().setFontFamily("Georgia").setFontSize(24).setBold(true).setForegroundColor("#F2C879").build())
    .setTextStyle(15, t.length, SpreadsheetApp.newTextStyle().setFontFamily("Georgia").setFontSize(10).setItalic(true).setForegroundColor("#E7DFD2").build())
    .build();
  sh.getRange(1, 1, 1, 2).merge().setRichTextValue(title).setBackground("#151413").setHorizontalAlignment("center").setWrap(true);
  sh.getRange(1, 3).setFormula('=IMAGE("' + PHOTO + '",2)').setBackground("#151413");
  sh.setRowHeight(1, 120);
  sh.getRange(2, 1, 1, 3).setBackground("#151413");
  sh.setRowHeight(2, 8);
  dataSheet_(sh.getParent());
  sh.getRange(3, 1, 1, 3).setValues([HEAD]).setFontWeight("bold").setFontColor(GOLD).setBackground(DARK)
    .setHorizontalAlignment("center").setFontSize(11).setFontFamily("Georgia");
  sh.setRowHeight(3, 36);
  // this month's count and total under each title
  const ym = Utilities.formatDate(when || new Date(), TZ, "yyyy-MM");
  sh.getRange(TOP, 1, 1, 3).setFormulas([KEYS.map(function (k) {
    const c = 'COUNTIFS(_data!C:C,"' + k + '",_data!G:G,"' + ym + '")';
    return '=' + c + '&IF(' + c + '=1," sale"," sales")&"  ·  ₱"&TEXT(SUMIFS(_data!F:F,_data!C:C,"' + k + '",_data!G:G,"' + ym + '"),"#,##0")&" this month"';
  })]).setBackground(CREAM).setFontColor("#6B5A3E").setFontFamily("Georgia").setFontStyle("italic").setFontSize(10)
    .setHorizontalAlignment("center").setFontWeight("normal")
    .setBorder(null, null, true, null, null, null, GOLD, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(TOP, 30);
  sh.setRowHeightsForced(TOP + 1, n - TOP, 30);
  sh.getRange(TOP + 1, 1, n - TOP, 3).setBorder(null, true, null, true, true, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
  sh.setFrozenRows(TOP);
  sh.setTabColor(GOLD);
}

/* ---------- bookings calendar (side panel) ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Coastal Biryani").addItem("🧾 Open receipts & bookings panel", "openCalendar").addToUi();
}

function openCalendar() {
  const html = HtmlService.createHtmlOutput(CAL_HTML.replace("/*RECEIPT_CSS*/", RECEIPT_CSS)).setTitle("Coastal Biryani");
  SpreadsheetApp.getUi().showSidebar(html);
}

/* the side panel asks every second which cell is selected; a name shows its receipt */
function getSelected(last) {
  const r = SpreadsheetApp.getActiveRange();
  if (!r || r.getNumRows() !== 1 || r.getNumColumns() !== 1) return { code: "" };
  const m = String(r.getNote() || "").match(/^([A-Z]{3}-[A-Z0-9]{4,8})\b/);
  if (!m) return { code: "" };
  if (m[1] === last) return { code: last, same: true };
  const hit = dataSheet_(SpreadsheetApp.getActive()).getRange("A:A").createTextFinder(m[1]).matchEntireCell(true).findNext();
  if (!hit) return { code: m[1], html: "<p class='miss'>No receipt found for " + esc_(m[1]) + ".</p>" };
  return { code: m[1], html: receipt_(JSON.parse(hit.offset(0, 4).getValue())) };
}

function getBookings() {
  const bk = bookSheet_(SpreadsheetApp.getActive());
  if (bk.getLastRow() < 2) return { today: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"), list: [] };
  const list = bk.getRange(2, 1, bk.getLastRow() - 1, 6).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { code: r[0], date: r[1], time: r[2], name: r[3], pax: r[4], status: r[5], m: mins_(r[2]) }; });
  return { today: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"), list: list };
}

function saveBookings_(list) {
  const bk = bookSheet_(SpreadsheetApp.getActive());
  if (bk.getLastRow() > 1) bk.getRange(2, 1, bk.getLastRow() - 1, 6).clearContent();
  const rows = list.filter(function (b) { return /^RSV-/.test(b.code) && /^\d{4}-\d{2}-\d{2}$/.test(b.date); })
    .slice(0, 500).map(function (b) { return [b.code, b.date, String(b.time || ""), clean_(b.name), Number(b.pax) || 0, b.status === "verify" ? "verify" : "confirmed"]; });
  if (rows.length) bk.getRange(2, 1, rows.length, 6).setNumberFormat("@").setValues(rows);
}

const CAL_HTML = `<!doctype html><html><head><base target="_top"><style>
*{box-sizing:border-box}body{margin:0;font:13px Roboto,Arial,sans-serif;color:#2B2622;background:#fff}
.top{background:#1E1B18;color:#D9A24E;padding:12px 10px;display:flex;align-items:center;justify-content:space-between;border-bottom:3px solid #D9A24E}
.top b{font:700 16px Georgia,serif}.nav{background:none;border:1px solid #5a4a30;color:#F2C879;border-radius:6px;width:32px;height:30px;font-size:16px;cursor:pointer}
.nav:hover{background:#2c2620}
table{width:100%;border-collapse:collapse;table-layout:fixed;margin:8px 0 4px}th{font-size:11px;color:#8A7F70;padding:4px 0}
td{border:1px solid #E6DCCB;height:40px;text-align:center;vertical-align:middle;font-size:13px;cursor:default;padding:0}
td.d{cursor:pointer}td.past{color:#C2B9AD}td.has{background:#D9A24E;color:#1E1B18;font-weight:700}td.has small{display:block;font-size:10px;font-weight:600}
td.today{outline:2px solid #1E1B18;outline-offset:-2px;font-weight:700}td.sel{box-shadow:inset 0 0 0 3px #9C5B12}
.key{font-size:11px;color:#8A7F70;text-align:center;margin-bottom:10px}
h3{font:700 14px Georgia,serif;margin:12px 0 6px;padding:8px;background:#F6EBD6;border-radius:6px;text-align:center}
.b{border:1px solid #E6DCCB;border-left:4px solid #D9A24E;border-radius:6px;padding:8px 10px;margin:6px 0}
.b .t{font-weight:700}.b .s{color:#6b6157;font-size:12px;margin-top:2px}.b.v{border-left-color:#C0A060;background:#FFFBF2}
.none{color:#8A7F70;text-align:center;padding:10px}.wrap{padding:0 10px 14px}
.re{display:block;margin:10px auto 0;background:none;border:1px solid #E6DCCB;border-radius:6px;padding:6px 12px;cursor:pointer;color:#6b6157}
.tabs{display:flex;background:#151413}.tabs button{flex:1;border:0;background:none;color:#B8AFA3;padding:11px 4px;font:600 13px Roboto,Arial,sans-serif;cursor:pointer;border-bottom:3px solid transparent}
.tabs button.on{color:#F2C879;border-bottom-color:#D9A24E}
#rec{padding:12px 8px 16px;background:#EFEAE2;min-height:calc(100vh - 44px)}#rec .paper{max-width:none;padding:16px 14px 14px}
.hint{text-align:center;color:#6b6157;padding:40px 16px;font-size:13px;line-height:1.5}.hint b{display:block;font:700 15px Georgia,serif;color:#2B2622;margin-bottom:6px}
/*RECEIPT_CSS*/
body{padding:0!important;background:#fff!important;font-family:Roboto,Arial,sans-serif!important}
</style></head><body>
<div class="tabs"><button id="tR" class="on">🧾 Receipt</button><button id="tB">📅 Bookings</button></div>
<div id="rec"><div class="hint"><b>Click a customer's name</b>Their receipt shows up here, with the payment screenshot.</div></div>
<div id="bk" hidden>
<div class="top"><button class="nav" id="p" title="Previous month">‹</button><b id="m">Loading…</b><button class="nav" id="n" title="Next month">›</button></div>
<div class="wrap"><table><thead><tr><th>Su</th><th>Mo</th><th>Tu</th><th>We</th><th>Th</th><th>Fr</th><th>Sa</th></tr></thead><tbody id="g"></tbody></table>
<div class="key">Gold = has bookings · tap a day to see them</div>
<div id="err" hidden style="margin:8px 0;padding:8px 10px;border-radius:6px;background:#FBE9E7;color:#8A2A12;font-size:12px"></div><h3 id="lt">Bookings</h3><div id="l"></div><button class="re" id="r">↻ Refresh</button></div>
</div>
<script>
const tab=t=>{document.getElementById("tR").classList.toggle("on",t==="r");document.getElementById("tB").classList.toggle("on",t==="b");document.getElementById("rec").hidden=t!=="r";document.getElementById("bk").hidden=t!=="b"};
document.getElementById("tR").onclick=()=>tab("r");document.getElementById("tB").onclick=()=>tab("b");
let LAST="",busy=false;
function poll(){if(busy||document.hidden)return;busy=true;google.script.run.withFailureHandler(()=>{busy=false}).withSuccessHandler(r=>{busy=false;
  if(r.code&&!r.same&&r.html){LAST=r.code;document.getElementById("rec").innerHTML=r.html;tab("r")}}).getSelected(LAST)}
setInterval(poll,1200);
let D={today:"",list:[]},Y,M,SEL=null;const MN=["January","February","March","April","May","June","July","August","September","October","November","December"];
const pad=n=>String(n).padStart(2,"0"),iso=(y,m,d)=>y+"-"+pad(m+1)+"-"+pad(d),esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
(()=>{const t=new Date();Y=t.getFullYear();M=t.getMonth();D.today=iso(Y,M,t.getDate())})();
function load(){document.getElementById("err").hidden=true;google.script.run.withFailureHandler(e=>{const x=document.getElementById("err");x.hidden=false;x.textContent="Couldn't load bookings. Tap Refresh. ("+String(e&&e.message||e).slice(0,120)+")"}).withSuccessHandler(d=>{if(d&&d.today){D=d}draw()}).getBookings()}
function draw(){document.getElementById("m").textContent=MN[M]+" "+Y;const start=new Date(Y,M,1).getDay(),days=new Date(Y,M+1,0).getDate();
 const per={};D.list.forEach(b=>{(per[b.date]=per[b.date]||[]).push(b)});let h="";
 for(let w=0;w<6;w++){h+="<tr>";for(let k=0;k<7;k++){const day=w*7+k-start+1;if(day<1||day>days){h+="<td></td>";continue}
  const i=iso(Y,M,day),c=(per[i]||[]).length,cl=["d",c?"has":"",i<D.today?"past":"",i===D.today?"today":"",i===SEL?"sel":""].join(" ");
  h+='<td class="'+cl+'" data-d="'+i+'">'+day+(c?"<small>"+c+(c>1?" bookings":" booking")+"</small>":"")+"</td>"}h+="</tr>"}
 document.getElementById("g").innerHTML=h;
 const ym=Y+"-"+pad(M+1),show=D.list.filter(b=>SEL?b.date===SEL:b.date.slice(0,7)===ym).sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:a.m-b.m);
 document.getElementById("lt").textContent=SEL?new Date(SEL+"T12:00").toLocaleDateString("en-US",{weekday:"long",month:"long",day:"numeric"}):"All bookings in "+MN[M]+" ("+show.length+")";
 document.getElementById("l").innerHTML=show.length?show.map(b=>'<div class="b'+(b.status==="verify"?" v":"")+'"><div class="t">'+esc(b.name)+" · "+esc(b.pax)+(b.pax==1?" guest":" guests")+'</div><div class="s">'+new Date(b.date+"T12:00").toLocaleDateString("en-US",{weekday:"short",month:"short",day:"numeric"})+" · "+esc(b.time)+" · "+esc(b.code)+(b.status==="verify"?" · ⏳ checking payment":"")+"</div></div>").join(""):'<div class="none">No bookings'+(SEL?" on this day":" this month")+"</div>"}
document.getElementById("g").onclick=e=>{const t=e.target.closest("td[data-d]");if(!t)return;SEL=SEL===t.dataset.d?null:t.dataset.d;draw()};
document.getElementById("p").onclick=()=>{M--;if(M<0){M=11;Y--}SEL=null;draw()};document.getElementById("n").onclick=()=>{M++;if(M>11){M=0;Y++}SEL=null;draw()};
document.getElementById("r").onclick=load;draw();load();setInterval(load,60000);
</script></body></html>`;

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

/* run once from the editor: designs this month's tab and opens the calendar each time the Sheet opens */
function setupSheet() {
  const ss = SpreadsheetApp.getActive();
  const when = new Date();
  const sh = ss.getSheetByName(Utilities.formatDate(when, TZ, "MMMM yyyy"));
  if (sh) style_(sh, when); else monthSheet_(ss, when);
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "openCalendar"; }))
    ScriptApp.newTrigger("openCalendar").forSpreadsheet(ss).onOpen().create();
  openCalendar();
}

function saveProof_(dataUrl, code, when) {
  const m = String(dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
  if (!m) return "";
  const props = PropertiesService.getDocumentProperties();
  let folder = null;
  const fid = props.getProperty("proofFolder");
  if (fid) { try { folder = DriveApp.getFolderById(fid); if (folder.isTrashed()) folder = null; } catch (e) { folder = null; } }
  if (!folder) { folder = DriveApp.createFolder("Coastal Biryani · payment screenshots"); props.setProperty("proofFolder", folder.getId()); }
  const ext = m[1] === "image/png" ? "png" : m[1] === "image/webp" ? "webp" : "jpg";
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], Utilities.formatDate(when, TZ, "yyyy-MM-dd") + " " + code + "." + ext);
  return folder.createFile(blob).getId();
}

function dataSheet_(ss) {
  let sh = ss.getSheetByName("_data");
  if (!sh) {
    sh = ss.insertSheet("_data");
    sh.appendRow(["Code", "Saved", "Column", "Name", "Receipt data", "Total", "Month"]);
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
