var DB = { month: "", cib: 0, bm: 0, sites: {}, base: null, cash: {}, custodyTx: [] };
var rawWorkbookBuf = null, currentModalKey = "";
var SITE_AR = {
  "sum": "ملخص الرواتب", "10th of ramadan": "العاشر من رمضان", "maadi": "المعادي",
  "zamalek": "الزمالك", "nasr city": "مدينة نصر", "october": "6 أكتوبر",
  "alex": "الإسكندرية", "alexandria": "الإسكندرية", "tagamoa": "التجمع",
  "new cairo": "القاهرة الجديدة", "dokki": "الدقي", "mohandessin": "المهندسين",
  "heliopolis": "مصر الجديدة", "giza": "الجيزة", "admin": "الإدارة", "head office": "المركز الرئيسي"
};
function siteLabel(n) { var k = String(n || "").trim().toLowerCase(); return SITE_AR[k] ? SITE_AR[k] + " (" + n + ")" : n; }
function isSystemSheet(n) {
  var k = String(n || "").trim().toLowerCase();
  return k === "sum" || k === "summary" || k === "sheet1" || k === "total" || k === "الإجمالي" || k === "ملخص" || k.indexOf("بنك") !== -1 || k.indexOf("bank") !== -1 || k.indexOf("cib") !== -1 || k.indexOf("bm") !== -1;
}
function fmt(n) { return (Math.round((Number(n) || 0) * 100) / 100).toLocaleString("en-US"); }
function num(v) { if (typeof v === "number") return isNaN(v) ? 0 : v; var n = parseFloat(String(v || "").replace(/,/g, "").trim()); return isNaN(n) ? 0 : n; }

function idbOpen(cb) {
  var req = indexedDB.open("ElNourPayrollIDB", 1);
  req.onupgradeneeded = function(e) { e.target.result.createObjectStore("kv"); };
  req.onsuccess = function(e) { cb(e.target.result); };
  req.onerror = function() { cb(null); };
}
function saveDB() {
  idbOpen(function(db) {
    if (!db) return;
    var tx = db.transaction("kv", "readwrite");
    tx.objectStore("kv").put(DB, "db_data");
    if (rawWorkbookBuf) tx.objectStore("kv").put(rawWorkbookBuf, "raw_wb");
  });
}
function loadDB(done) {
  try { localStorage.removeItem("ELNOUR_PAY_V5"); localStorage.removeItem("ELNOUR_WB_V5"); } catch (e) {}
  idbOpen(function(db) {
    if (!db) { done(); return; }
    var tx = db.transaction("kv", "readonly"), st = tx.objectStore("kv");
    var r1 = st.get("db_data"), r2 = st.get("raw_wb");
    tx.oncomplete = function() {
      if (r1.result) DB = Object.assign(DB, r1.result);
      if (r2.result) rawWorkbookBuf = r2.result;
      done();
    };
    tx.onerror = function() { done(); };
  });
}
function calcEmp(e) {
  var basic = num(e.basic), shift = num(e.shift) || 30, dayRate = shift > 0 ? basic / shift : 0, hrRate = dayRate / 8;
  e.totalAdd = Math.round((num(e.bonus) + num(e.prize) + num(e.eid) + num(e.vac)) * 100) / 100;
  var d1 = Math.round(num(e.d1x) * dayRate * 100) / 100, d2 = Math.round(num(e.d2x) * dayRate * 2 * 100) / 100, h = Math.round(num(e.hrs) * hrRate * 100) / 100;
  e.totalDed = Math.round((d1 + d2 + num(e.late) + h + num(e.pen) + num(e.uni) + num(e.ins)) * 100) / 100;
  e.netBefore = Math.round((basic + e.totalAdd - e.totalDed) * 100) / 100;
  e.netFinal = Math.round((e.netBefore - num(e.loans)) * 100) / 100;
  return e;
}

function parseWorkbook(wb, fileName) {
  var sites = {}, det = fileName.replace(/\.[^/.]+$/, "");
  wb.SheetNames.forEach(function(sn) {
    var rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
    if (isSystemSheet(sn)) {
      rows.forEach(function(r) { var s = r.join(" "); if (s.indexOf("202") !== -1 && det === fileName.replace(/\.[^/.]+$/, "")) det = s.trim().slice(0, 30); });
      return;
    }
    var hIdx = -1;
    for (var i = 0; i < Math.min(rows.length, 15); i++) {
      var rl = rows[i].map(function(c) { return String(c).toLowerCase().trim(); });
      if (rl.indexOf("code") !== -1 || rl.indexOf("name") !== -1 || rl.indexOf("الكود") !== -1 || rl.indexOf("الاسم") !== -1) { hIdx = i; break; }
    }
    if (hIdx === -1) return;
    var list = [];
    for (var r = hIdx + 1; r < rows.length; r++) {
      var row = rows[r]; if (!row || row.length < 4) continue;
      var code = String(row[1] || "").trim(), name = String(row[2] || "").trim();
      if (!name || name.indexOf("الإجمالي") !== -1 || name.toLowerCase().indexOf("total") !== -1 || (!code && !num(row[4]))) continue;
      list.push(calcEmp({
        site: sn, code: code, name: name, role: String(row[3] || "").trim(), basic: num(row[4]), shift: num(row[5]) || 30,
        bonus: num(row[7]), prize: num(row[8]), eid: num(row[9]), vac: num(row[10]), d1x: num(row[12]), d2x: num(row[13]),
        late: num(row[14]), hrs: num(row[15]), pen: num(row[16]), uni: num(row[17]), ins: num(row[18]), loans: num(row[21]), bank: String(row[23] || row[24] || "").trim()
      }));
    }
    if (list.length) sites[sn] = list;
  });
  DB.month = det; DB.sites = sites; DB.base = JSON.parse(JSON.stringify(sites));
}
function getEmpRecs(key) {
  var res = [];
  Object.keys(DB.sites).forEach(function(sn) {
    if (!isSystemSheet(sn)) DB.sites[sn].forEach(function(e, i) { if ((e.code ? "C:" + e.code : "N:" + e.name) === key) res.push({ site: sn, index: i, emp: e }); });
  });
  return res;
}
function openEmpModal(key) {
  currentModalKey = key; var recs = getEmpRecs(key); if (!recs.length) return;
  document.getElementById("mTitle").textContent = recs[0].emp.name;
  document.getElementById("mSub").textContent = (recs[0].emp.code ? "كود: " + recs[0].emp.code + " | " : "") + "المواقع: " + recs.length;
  var body = document.getElementById("mBody"); body.innerHTML = "";
  var flds = [
    ["searn", "أولاً: المستحقات والإضافات", [["الراتب الأساسي","basic"],["أيام الشيفت","shift"],["حافز (Bonus)","bonus"],["جائزة (Prize)","prize"],["عيدية (Eid)","eid"],["بدل إجازات (Vac)","vac"]]],
    ["sded", "ثانياً: الاستقطاعات والسلف", [["غياب 1x (أيام)","d1x"],["غياب 2x (أيام)","d2x"],["تأخيرات (قيمة)","late"],["ساعات خصم","hrs"],["جزاءات (Pen)","pen"],["يونيفورم (Uni)","uni"],["تأمينات (Ins)","ins"],["السلف (Loans)","loans"]]]
  ];
  recs.forEach(function(r, idx) {
    var e = calcEmp(r.emp), card = document.createElement("div"); card.className = "scard";
    var html = '<div class="shead"><span>الموقع: ' + siteLabel(r.site) + '</span><span>' + (e.role || '') + '</span></div>';
    flds.forEach(function(sec) {
      html += '<div class="' + sec[0] + '"><h4>' + sec[1] + '</h4>';
      sec[2].forEach(function(f) { html += '<div class="vf"><span>' + f[0] + '</span><input type="number" step="any" data-s="' + r.site + '" data-i="' + r.index + '" data-p="' + f[1] + '" value="' + (e[f[1]] || 0) + '"></div>'; });
      html += '</div>';
    });
    html += '<div class="snet"><span>صافي الموقع:</span><span id="snet_' + idx + '">' + fmt(e.netFinal) + ' ج.م</span></div>';
    card.innerHTML = html; body.appendChild(card);
  });
  body.querySelectorAll("input").forEach(function(inp) {
    inp.oninput = function() {
      var e = DB.sites[this.dataset.s][Number(this.dataset.i)]; e[this.dataset.p] = num(this.value); calcEmp(e); saveDB();
      var g = 0; getEmpRecs(currentModalKey).forEach(function(x, i) { calcEmp(x.emp); g += x.emp.netFinal; var el = document.getElementById("snet_" + i); if (el) el.textContent = fmt(x.emp.netFinal) + " ج.م"; });
      document.getElementById("mGrandNet").textContent = fmt(g);
    };
  });
  var g0 = 0; recs.forEach(function(x) { g0 += x.emp.netFinal; }); document.getElementById("mGrandNet").textContent = fmt(g0);
  document.getElementById("empModal").classList.add("open");
}

function renderAll() {
  document.getElementById("hdrMonth").textContent = "الشهر: " + (DB.month || "-");
  document.getElementById("inCib").value = DB.cib || ""; document.getElementById("inBm").value = DB.bm || "";
  var snames = Object.keys(DB.sites).filter(function(s) { return !isSystemSheet(s); }), totR = 0;
  snames.forEach(function(s) { totR += DB.sites[s].length; });
  var sSel = document.getElementById("siteSelect"), cSel = document.getElementById("cashSiteSelect"), curS = sSel.value || "__ALL__", curC = cSel.value || "__ALL__";
  sSel.innerHTML = '<option value="__ALL__">-- كافة المواقع (' + totR + ') --</option>'; cSel.innerHTML = '<option value="__ALL__">-- كافة المواقع --</option>';
  var emap = new Map();
  snames.forEach(function(sn) {
    sSel.innerHTML += '<option value="' + sn + '">' + siteLabel(sn) + ' (' + DB.sites[sn].length + ')</option>';
    cSel.innerHTML += '<option value="' + sn + '">' + siteLabel(sn) + '</option>';
    DB.sites[sn].forEach(function(e) {
      var k = e.code ? "C:" + e.code : "N:" + e.name;
      if (!emap.has(k)) emap.set(k, { key: k, name: e.name, code: e.code, sites: [siteLabel(sn)] });
      else if (emap.get(k).sites.indexOf(siteLabel(sn)) === -1) emap.get(k).sites.push(siteLabel(sn));
    });
  });
  if (DB.sites[curS]) sSel.value = curS; if (DB.sites[curC]) cSel.value = curC;
  var aSel = document.getElementById("alphaEmpSelect"), sorted = Array.from(emap.values()).sort(function(a, b) { return a.name.localeCompare(b.name, "ar"); });
  aSel.innerHTML = '<option value="">-- اختر موظفاً (' + sorted.length + ') مرتب أبجدياً --</option>';
  sorted.forEach(function(it) { aSel.innerHTML += '<option value="' + it.key + '">' + it.name + (it.code ? ' (#' + it.code + ')' : '') + ' — [' + it.sites.join(' + ') + ']</option>'; });
  renderList(); renderCash(); renderCustody(); renderAudit();
}
function renderList() {
  var sel = document.getElementById("siteSelect").value, q = document.getElementById("searchInput").value.trim().toLowerCase();
  var box = document.getElementById("empList"); box.innerHTML = ""; var cnt = 0, sb = 0, sl = 0, snTot = 0;
  Object.keys(DB.sites).forEach(function(sn) {
    if (isSystemSheet(sn) || (sel !== "__ALL__" && sel !== sn)) return;
    DB.sites[sn].forEach(function(e) {
      calcEmp(e); if (q && e.name.toLowerCase().indexOf(q) === -1 && String(e.code).indexOf(q) === -1) return;
      cnt++; sb += e.netBefore; sl += num(e.loans); snTot += e.netFinal;
      var k = e.code ? "C:" + e.code : "N:" + e.name, d = document.createElement("div"); d.className = "ecard";
      d.onclick = function() { openEmpModal(k); };
      d.innerHTML = '<div><div style="font-weight:800">' + e.name + '</div><div style="font-size:13px;color:#64748b"><span class="tag">' + siteLabel(sn) + '</span> #' + e.code + '</div></div><div style="font-weight:800;color:#059669">' + fmt(e.netFinal) + ' ج.م</div>';
      box.appendChild(d);
    });
  });
  document.getElementById("kCount").textContent = cnt; document.getElementById("kBefore").textContent = fmt(sb);
  document.getElementById("kLoans").textContent = fmt(sl); document.getElementById("kNet").textContent = fmt(snTot);
}
function renderCash() {
  var sel = document.getElementById("cashSiteSelect").value, flt = document.getElementById("cashFilter").value, q = document.getElementById("cashSearch").value.trim().toLowerCase();
  var box = document.getElementById("cashList"); box.innerHTML = ""; var tot = 0, paid = 0, rem = 0;
  Object.keys(DB.sites).forEach(function(sn) {
    if (isSystemSheet(sn) || (sel !== "__ALL__" && sel !== sn)) return;
    DB.sites[sn].forEach(function(e, i) {
      calcEmp(e); var b = String(e.bank || "").toUpperCase(); if (b.indexOf("CIB") !== -1 || b.indexOf("BM") !== -1 || e.netFinal <= 0) return;
      var k = sn + "|" + e.code + "|" + i, st = DB.cash[k] || "لم يقبض", isP = st === "تم القبض";
      tot += e.netFinal; if (isP) paid += e.netFinal; else rem += e.netFinal;
      if ((flt === "PAID" && !isP) || (flt === "UNPAID" && isP) || (q && e.name.toLowerCase().indexOf(q) === -1 && String(e.code).indexOf(q) === -1)) return;
      var r = document.createElement("div"); r.className = "crow";
      r.innerHTML = '<div><b>' + e.name + '</b> <small>(' + siteLabel(sn) + ')</small><br><b style="color:#059669">' + fmt(e.netFinal) + ' ج.م</b></div><button class="' + (isP ? "spaid" : "sunpaid") + '">' + st + '</button>';
      r.querySelector("button").onclick = function() { DB.cash[k] = isP ? "لم يقبض" : "تم القبض"; saveDB(); renderCash(); renderCustody(); };
      box.appendChild(r);
    });
  });
  document.getElementById("cashKpis").innerHTML = '<div class="kpi"><span>النقدي</span><strong>' + fmt(tot) + '</strong></div><div class="kpi"><span>تم الصرف</span><strong>' + fmt(paid) + '</strong></div><div class="kpi"><span>المتبقي</span><strong>' + fmt(rem) + '</strong></div>';
}
function renderCustody() {
  var tot = 0, paid = 0, ein = 0, eout = 0;
  Object.keys(DB.sites).forEach(function(sn) { if (!isSystemSheet(sn)) DB.sites[sn].forEach(function(e, i) { calcEmp(e); tot += e.netFinal; var b = String(e.bank || "").toUpperCase(); if (b.indexOf("CIB") === -1 && b.indexOf("BM") === -1 && e.netFinal > 0 && DB.cash[sn + "|" + e.code + "|" + i] === "تم القبض") paid += e.netFinal; }); });
  DB.custodyTx.forEach(function(x) { if (x.type === "in") ein += x.amount; else eout += x.amount; });
  var av = ((DB.cib + DB.bm) - tot) + ein - paid - eout;
  document.getElementById("custodySummary").innerHTML = '<div class="kpi"><span>تحويل CIB/BM</span><strong>' + fmt(DB.cib + DB.bm) + '</strong></div><div class="kpi"><span>عهدة (+)</span><strong>+' + fmt(ein) + '</strong></div><div class="kpi"><span>منصرف (-)</span><strong>' + fmt(paid + eout) + '</strong></div><div class="kpi"><span>المتاح</span><strong>' + fmt(av) + '</strong></div>';
  var lb = document.getElementById("custodyTxList"); lb.innerHTML = "";
  DB.custodyTx.forEach(function(x) {
    var r = document.createElement("div"); r.className = "crow";
    r.innerHTML = '<div><b>' + x.note + '</b><br><small>' + x.date + '</small></div><div><b>' + (x.type === "in" ? "+" : "-") + fmt(x.amount) + '</b> <button class="btn br" style="padding:4px 8px">X</button></div>';
    r.querySelector("button").onclick = function() { DB.custodyTx = DB.custodyTx.filter(function(z) { return z.id !== x.id; }); saveDB(); renderCustody(); };
    lb.appendChild(r);
  });
}
function renderAudit() {
  if (!DB.base) return; var ops = 0, diff = 0, box = document.getElementById("auditList"); box.innerHTML = "";
  Object.keys(DB.sites).forEach(function(sn) {
    if (isSystemSheet(sn)) return;
    var bm = new Map((DB.base[sn] || []).map(function(x) { return [x.code + "|" + x.role, x]; }));
    DB.sites[sn].forEach(function(c) { calcEmp(c); var o = bm.get(c.code + "|" + c.role); if (o && calcEmp(o).netFinal !== c.netFinal) { ops++; var d = c.netFinal - o.netFinal; diff += d; var it = document.createElement("div"); it.className = "card"; it.innerHTML = '<b>[' + siteLabel(sn) + '] ' + c.name + '</b><br>الأصلي: ' + fmt(o.netFinal) + ' | الحالي: ' + fmt(c.netFinal) + ' | الفرق: <b>' + (d >= 0 ? "+" : "") + fmt(d) + '</b>'; box.appendChild(it); } });
  });
  document.getElementById("cntBadge").textContent = ops; document.getElementById("aOps").textContent = ops; document.getElementById("aDiff").textContent = fmt(diff);
}
document.querySelectorAll(".tab").forEach(function(t) { t.onclick = function() { document.querySelectorAll(".tab").forEach(function(x) { x.classList.remove("active"); }); document.querySelectorAll(".panel").forEach(function(x) { x.classList.remove("active"); }); this.classList.add("active"); document.getElementById("tab-" + this.dataset.tab).classList.add("active"); }; });
document.getElementById("siteSelect").onchange = renderList; document.getElementById("searchInput").oninput = renderList;
document.getElementById("alphaEmpSelect").onchange = function() { if (this.value) { openEmpModal(this.value); this.value = ""; } };
document.getElementById("cashSiteSelect").onchange = renderCash; document.getElementById("cashFilter").onchange = renderCash; document.getElementById("cashSearch").oninput = renderCash;
document.getElementById("inCib").oninput = function() { DB.cib = num(this.value); saveDB(); renderCustody(); };
document.getElementById("inBm").oninput = function() { DB.bm = num(this.value); saveDB(); renderCustody(); };
document.getElementById("btnAddCus").onclick = function() { var a = num(document.getElementById("cusAmount").value); if (a <= 0) return; DB.custodyTx.unshift({ id: Date.now(), type: document.getElementById("cusType").value, amount: a, note: document.getElementById("cusNote").value || "حركة عهدة", date: new Date().toLocaleDateString("ar-EG") }); document.getElementById("cusAmount").value = ""; document.getElementById("cusNote").value = ""; saveDB(); renderCustody(); };
document.getElementById("btnBaseline").onclick = function() { DB.base = JSON.parse(JSON.stringify(DB.sites)); saveDB(); renderAudit(); };
function closeM() { document.getElementById("empModal").classList.remove("open"); renderAll(); }
document.getElementById("btnCloseModal").onclick = closeM; document.getElementById("btnSaveModal").onclick = closeM;
document.getElementById("btnPrintSlip").onclick = function() { var recs = getEmpRecs(currentModalKey); if (!recs.length) return; var g = 0, h = ""; recs.forEach(function(r) { var e = calcEmp(r.emp); g += e.netFinal; h += "<p><b>" + siteLabel(r.site) + ":</b> صافي " + fmt(e.netFinal) + " ج.م</p>"; }); document.getElementById("printZone").innerHTML = "<div style='direction:rtl;padding:20px'><h2>" + recs[0].emp.name + "</h2>" + h + "<h3>الإجمالي: " + fmt(g) + " ج.م</h3></div>"; window.print(); };

document.getElementById("btnExportFinal").onclick = function() {
  if (typeof XLSX === "undefined") { alert("مكتبة الإكسيل غير محملة"); return; }
  var wb = rawWorkbookBuf ? XLSX.read(new Uint8Array(rawWorkbookBuf), { type: "array" }) : XLSX.utils.book_new();
  wb.SheetNames = wb.SheetNames.filter(function(sn) {
    if (isSystemSheet(sn) && sn.toLowerCase() !== "sum") { delete wb.Sheets[sn]; return false; }
    return true;
  });
  var borderAll = { top: { style: "thin", color: { rgb: "000000" } }, bottom: { style: "thin", color: { rgb: "000000" } }, left: { style: "thin", color: { rgb: "000000" } }, right: { style: "thin", color: { rgb: "000000" } } };
  var headerStyle = { font: { name: "Tahoma", sz: 11, bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: "1E3A8A" } }, alignment: { horizontal: "center", vertical: "center" }, border: borderAll };
  var cellStyle = { font: { name: "Tahoma", sz: 10 }, alignment: { horizontal: "center", vertical: "center" }, border: borderAll };
  var nameStyle = { font: { name: "Tahoma", sz: 10, bold: true }, alignment: { horizontal: "right", vertical: "center" }, border: borderAll };
  var totalStyle = { font: { name: "Tahoma", sz: 11, bold: true, color: { rgb: "0F172A" } }, fill: { fgColor: { rgb: "FEF3C7" } }, alignment: { horizontal: "center", vertical: "center" }, border: borderAll };

  Object.keys(DB.sites).forEach(function(sn) {
    if (isSystemSheet(sn)) return;
    var valid = DB.sites[sn].filter(function(e) { return String(e.code).trim() !== "13609"; });
    var ws = wb.Sheets[sn];
    var orig = ws ? XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }) : [];
    var headerRows = orig.length >= 8 ? orig.slice(0, 8) : [["م","Code","Name","Role","Salary","Shift","","Bonus","Prize","Eid","Vac","Add","1x","2x","Late","Hrs","Pen","Uni","Ins","Ded","NetB4","Loans","Net"]];
    var sumBasic = 0, sumBonus = 0, sumAdd = 0, sumDed = 0, sumBefore = 0, sumLoans = 0, sumNet = 0;
    var body = valid.map(function(e, idx) {
      calcEmp(e);
      sumBasic += num(e.basic); sumBonus += num(e.bonus); sumAdd += e.totalAdd; sumDed += e.totalDed;
      sumBefore += e.netBefore; sumLoans += num(e.loans); sumNet += e.netFinal;
      return [idx + 1, e.code, e.name, e.role, e.basic, e.shift, "", e.bonus, e.prize, e.eid, e.vac, e.totalAdd, e.d1x, e.d2x, e.late, e.hrs, e.pen, e.uni, e.ins, e.totalDed, e.netBefore, e.loans, e.netFinal];
    });
    var totalRow = ["", "", "الإجمالي (" + valid.length + ")", "", sumBasic, "", "", sumBonus, "", "", "", sumAdd, "", "", "", "", "", "", "", sumDed, sumBefore, sumLoans, sumNet];
    var allRows = headerRows.concat(body).concat([totalRow]);
    var newWs = XLSX.utils.aoa_to_sheet(allRows);
    var hRowIdx = headerRows.length - 1, tRowIdx = allRows.length - 1;
    for (var r = hRowIdx; r <= tRowIdx; r++) {
      for (var c = 0; c < 23; c++) {
        var addr = XLSX.utils.encode_cell({ r: r, c: c });
        if (!newWs[addr]) newWs[addr] = { t: "s", v: "" };
        if (r === hRowIdx) newWs[addr].s = headerStyle;
        else if (r === tRowIdx) newWs[addr].s = totalStyle;
        else newWs[addr].s = (c === 2) ? nameStyle : cellStyle;
        if (typeof newWs[addr].v === "number" && r > hRowIdx) newWs[addr].z = "#,##0";
      }
    }
    newWs["!cols"] = [{ wch: 5 }, { wch: 10 }, { wch: 32 }, { wch: 14 }, { wch: 11 }, { wch: 7 }, { wch: 4 }, { wch: 10 }, { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 11 }, { wch: 8 }, { wch: 8 }, { wch: 9 }, { wch: 8 }, { wch: 9 }, { wch: 9 }, { wch: 9 }, { wch: 11 }, { wch: 12 }, { wch: 11 }, { wch: 13 }];
    newWs["!views"] = [{ rightToLeft: true }];
    if (ws) wb.Sheets[sn] = newWs; else XLSX.utils.book_append_sheet(wb, newWs, sn);
  });
  wb.SheetNames.forEach(function(sn) { if (wb.Sheets[sn]) wb.Sheets[sn]["!views"] = [{ rightToLeft: true }]; });
  XLSX.writeFile(wb, "رواتب_نهائي_" + (DB.month || "الشهر") + ".xlsx");
};

document.getElementById("excelFile").onchange = function(ev) {
  var files = ev.target.files;
  if (!files || !files.length) return;
  var f = files.item(0);
  if (typeof XLSX === "undefined") { alert("مكتبة الإكسيل غير محملة!"); return; }
  var rd = new FileReader();
  rd.onload = function(e) {
    setTimeout(function() {
      try {
        rawWorkbookBuf = e.target.result;
        var wb = XLSX.read(new Uint8Array(rawWorkbookBuf), { type: "array" });
        parseWorkbook(wb, f.name);
        saveDB();
        renderAll();
        alert("تم الاستيراد بنجاح!");
      } catch (err) { alert("خطأ: " + err.message); }
    }, 50);
  };
  rd.readAsArrayBuffer(f);
  ev.target.value = "";
};

loadDB(function() { renderAll(); });

