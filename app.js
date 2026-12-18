/* Packing Material Dashboard — Malpani Products Pvt Ltd
   Works with: (1) embedded sample data, (2) data/stock.xlsx + data/po.xlsx in this repo (GitHub Pages),
   (3) files the user picks / drags in the browser. Parsing is done locally with SheetJS. */
(function () {
  "use strict";

  var state = {
    stock: [], pos: [], meta: {},
    stockFileName: "", poFileName: "", source: "sample",
    asOf: new Date(), asOfManual: false, userUploaded: false
  };
  var mailQueue = [];

  /* ---------------- helpers ---------------- */
  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function toNum(v) {
    if (v == null || v === "") return 0;
    if (v instanceof Date) return 0;
    if (typeof v === "number") return isFinite(v) ? v : 0;
    var n = parseFloat(String(v).replace(/,/g, "").replace(/^\s+|\s+$/g, ""));
    return isNaN(n) ? 0 : n;
  }
  function fmtNum(v) {
    var n = toNum(v);
    var r = Math.round(n * 100) / 100;
    var s = (r % 1 === 0 ? String(Math.round(r)) : r.toLocaleString("en-IN", { maximumFractionDigits: 2 }));
    if (r % 1 === 0) s = Math.round(r).toLocaleString("en-IN");
    return s;
  }
  function fmtINR(v) {
    var n = toNum(v);
    if (Math.abs(n) >= 1e7) return "₹" + (n / 1e7).toFixed(2) + " Cr";
    if (Math.abs(n) >= 1e5) return "₹" + (n / 1e5).toFixed(2) + " Lakh";
    if (Math.abs(n) >= 1e3) return "₹" + (n / 1e3).toFixed(1) + "k";
    return "₹" + fmtNum(n);
  }
  function fmtINRFull(v) { return "₹" + fmtNum(v); }
  function excelLocalDate(d) {
    if (!(d instanceof Date)) return d;
    // SheetJS cellDates returns date-only Excel cells as UTC midnight; reading them
    // with local getters shifts the day in negative-offset timezones. Normalise to a local date.
    if (d.getUTCHours() === 0 && d.getUTCMinutes() === 0 && d.getUTCSeconds() === 0)
      return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    var local = new Date(d.getFullYear(), d.getMonth(), d.getDate());
    // Excel serial rounding can land a date-only cell at 23:59:5x on the previous day — snap to midnight.
    if (d.getHours() === 23 && d.getMinutes() >= 55) local.setDate(local.getDate() + 1);
    return local;
  }
  function parseISODate(s) {
    if (!s) return null;
    if (s instanceof Date) return excelLocalDate(s);
    var m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    var m2 = String(s).match(/^(\d{2})\.(\d{2})\.(\d{4})/);
    if (m2) return new Date(+m2[3], +m2[2] - 1, +m2[1]);
    var d = new Date(s);
    return isNaN(d) ? null : d;
  }
  function pad2(n) { return (n < 10 ? "0" : "") + n; }
  function fmtDate(d) {
    if (!d) return "—";
    var dt = d instanceof Date ? d : parseISODate(d);
    if (!dt) return String(d);
    return pad2(dt.getDate()) + "." + pad2(dt.getMonth() + 1) + "." + dt.getFullYear();
  }
  function toISODateInput(d) {
    if (!d) return "";
    var dt = d instanceof Date ? d : parseISODate(d);
    if (!dt) return "";
    return dt.getFullYear() + "-" + pad2(dt.getMonth() + 1) + "-" + pad2(dt.getDate());
  }
  function daysBetween(a, b) { // b - a in whole days
    var ms = Date.UTC(b.getFullYear(), b.getMonth(), b.getDate()) - Date.UTC(a.getFullYear(), a.getMonth(), a.getDate());
    return Math.round(ms / 86400000);
  }
  function toast(msg) {
    var t = $("toast"); t.textContent = msg; t.hidden = false;
    clearTimeout(t._h); t._h = setTimeout(function () { t.hidden = true; }, 4500);
  }
  function truncate(s, n) { s = String(s || ""); return s.length > n ? s.slice(0, n - 1) + "…" : s; }

  var CATEGORY_RULES = [
    ["Non-Woven Bags", ["non woven", "non-woven"]],
    ["Hand / Cotton Bags", ["hand bag", "handbag", "cotton (canvas)", "canvas thaili"]],
    ["HDPE Bags", ["hdpe"]],
    ["Poly Films", ["poly film", "polyester film", "polyster film", "polyester"]],
    ["Standi Pouches", ["standi pouch", "standi pouche", "standup pouch"]],
    ["Paper Labels", ["paper label", "paper packet label"]],
    ["Cartons & Duplex Boxes", ["carton", "duplex box"]],
    ["Aluminium Foil", ["aluminium foil", "aluminum foil"]],
    ["Polythene Bags", ["polythene"]],
    ["Adv. Material", ["poster", "toran", "shelf strip"]]
  ];
  function classify(name) {
    var n = String(name || "").toLowerCase(), i, j;
    for (i = 0; i < CATEGORY_RULES.length; i++)
      for (j = 0; j < CATEGORY_RULES[i][1].length; j++)
        if (n.indexOf(CATEGORY_RULES[i][1][j]) >= 0) return CATEGORY_RULES[i][0];
    if (n.indexOf("bag") >= 0) return "Bags (Other)";
    if (n.indexOf("pouch") >= 0) return "Pouches";
    if (n.indexOf("film") >= 0) return "Films (Other)";
    return "Other Packing";
  }

  /* ---------------- status logic ---------------- */
  function stockStatus(s) {
    var months = (s.months == null ? null : toNum(s.months));
    if (toNum(s.qty) === 0) return { key: "zero", label: "Zero Stock", pill: "pill-red" };
    if (months != null) {
      if (months === 0 && toNum(s.monthlyAvg) === 0) return { key: "nocons", label: "No consumption tracked", pill: "pill-grey" };
      if (months < 1) return { key: "critical", label: "Critical <1 mo", pill: "pill-red" };
      if (months < 2) return { key: "low", label: "Low <2 mo", pill: "pill-amber" };
      if (months < 3) return { key: "watch", label: "Watch 2–3 mo", pill: "pill-amber" };
      if (months > 6) return { key: "slow", label: "Slow / Excess >6 mo", pill: "pill-navy" };
      return { key: "ok", label: "Healthy 3–6 mo", pill: "pill-green" };
    }
    return { key: "ok", label: "In Stock", pill: "pill-green" };
  }
  function enrichPO(p) {
    var deliv = parseISODate(p.delivDate);
    var daysLate = deliv ? daysBetween(deliv, state.asOf) : null; // +ve = overdue
    var statusKey, statusLabel, pill;
    if (toNum(p.toDeliver) <= 0) { statusKey = "delivered"; statusLabel = "Fully Delivered"; pill = "pill-green"; }
    else if (deliv && daysLate > 0) {
      if (toNum(p.grQty) === 0) { statusKey = "late-nosupply"; statusLabel = "Late · No Supply · " + daysLate + "d overdue"; pill = "pill-red"; }
      else { statusKey = "late-part"; statusLabel = "Late · Part Supplied · " + daysLate + "d overdue"; pill = "pill-amber"; }
    } else if (deliv && daysLate >= -7) { statusKey = "due7"; statusLabel = "Due in " + (-daysLate) + "d"; pill = "pill-navy"; }
    else if (deliv && daysLate >= -30) { statusKey = "due30"; statusLabel = "Due in " + (-daysLate) + "d"; pill = "pill-grey"; }
    else if (deliv) { statusKey = "upcoming"; statusLabel = "Upcoming · in " + (-daysLate) + "d"; pill = "pill-grey"; }
    else { statusKey = "unknown"; statusLabel = "Date missing"; pill = "pill-grey"; }
    p._deliv = deliv; p._daysLate = daysLate; p._statusKey = statusKey; p._statusLabel = statusLabel; p._pill = pill;
    p._pct = toNum(p.qty) > 0 ? Math.min(100, Math.round(toNum(p.grQty) / toNum(p.qty) * 100)) : 0;
    p._balValue = toNum(p.toDeliver) * toNum(p.price);
    p._poValue = toNum(p.qty) * toNum(p.price);
    if (!p.category) p.category = classify(p.item);
    return p;
  }
  function isLate(p) { return p._statusKey === "late-nosupply" || p._statusKey === "late-part"; }

  /* ---------------- Excel parsing (SheetJS) ---------------- */
  function sheetRows(ws) { return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }); }
  function findHeader(rows, test) {
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i] || [];
      for (var j = 0; j < r.length; j++) {
        var c = r[j] == null ? "" : String(r[j]).trim().toLowerCase();
        if (test(c)) return i;
      }
    }
    return -1;
  }
  function colIndex(headerRow, test) {
    for (var j = 0; j < headerRow.length; j++) {
      var c = headerRow[j] == null ? "" : String(headerRow[j]).trim().toLowerCase();
      if (test(c)) return j;
    }
    return -1;
  }
  function cellDate(v) {
    if (v == null) return null;
    if (v instanceof Date) return excelLocalDate(v);
    if (typeof v === "number" && v > 20000 && v < 80000) {
      var d = new Date(Math.round((v - 25569) * 86400000));
      return isNaN(d) ? null : excelLocalDate(d);
    }
    return parseISODate(v);
  }
  function cellStr(v) { return v == null ? "" : String(v).trim(); }

  function parseStockWorkbook(wb) {
    var names = wb.SheetNames, ws = null, i;
    for (i = 0; i < names.length; i++) if (/current stock/i.test(names[i])) { ws = wb.Sheets[names[i]]; break; }
    if (!ws) {
      for (i = 0; i < names.length; i++) {
        var r = sheetRows(wb.Sheets[names[i]]);
        if (findHeader(r, function (c) { return c === "item code"; }) >= 0 && findHeader(r, function (c) { return c.indexOf("stock qty") >= 0; }) >= 0) { ws = wb.Sheets[names[i]]; break; }
      }
    }
    if (!ws) return null;
    var rows = sheetRows(ws);
    var hi = findHeader(rows, function (c) { return c === "item code"; });
    if (hi < 0) return null;
    var hdr = rows[hi];
    var cCode = colIndex(hdr, function (c) { return c === "item code"; });
    var cName = colIndex(hdr, function (c) { return c === "item name"; });
    var cQty = colIndex(hdr, function (c) { return c.indexOf("stock qty") >= 0; });
    var cPend = colIndex(hdr, function (c) { return c.indexOf("pending") >= 0; });
    var cTot = colIndex(hdr, function (c) { return c === "total"; });
    var stockDate = null;
    for (i = 0; i < Math.min(6, rows.length) && !stockDate; i++)
      for (var j = 0; j < (rows[i] || []).length; j++)
        if (rows[i][j] instanceof Date) { stockDate = excelLocalDate(rows[i][j]); break; }

    var byCode = {}, stock = [];
    rows.slice(hi + 1).forEach(function (r) {
      if (!r) return;
      var code = cellStr(r[cCode]), name = cellStr(r[cName]);
      if (!code || code === "0" || !name || name === "0") return;
      var qty = toNum(r[cQty]), pend = toNum(r[cPend]);
      var rec = {
        code: code, name: name, qty: qty, pending: pend,
        total: cTot >= 0 ? toNum(r[cTot]) : qty + pend,
        monthlyAvg: null, months: null, remark: null, perBagQty: null, consumptionAvg: null,
        category: classify(name)
      };
      if (!rec.total && (qty || pend)) rec.total = qty + pend;
      stock.push(rec); byCode[code] = rec;
    });

    // merge "No Of Month Stock" sheet
    names.forEach(function (sn) {
      if (!/month stock/i.test(sn)) return;
      var r2 = sheetRows(wb.Sheets[sn]);
      var h2 = findHeader(r2, function (c) { return c === "item code"; });
      if (h2 < 0) return;
      var hd2 = r2[h2];
      var cc = colIndex(hd2, function (c) { return c === "item code"; });
      var cMA = colIndex(hd2, function (c) { return c.indexOf("monthly avg") >= 0; });
      var cMO = colIndex(hd2, function (c) { return c.indexOf("month stock") >= 0; });
      var cPB = colIndex(hd2, function (c) { return c.indexOf("per bag") >= 0; });
      var cRM = colIndex(hd2, function (c) { return c === "remark"; });
      r2.slice(h2 + 1).forEach(function (r) {
        var rec = byCode[cellStr(r[cc])];
        if (!rec) return;
        rec.monthlyAvg = cMA >= 0 ? toNum(r[cMA]) : null;
        rec.months = cMO >= 0 && typeof r[cMO] === "number" ? r[cMO] : (cMO >= 0 ? toNum(r[cMO]) : null);
        rec.perBagQty = cPB >= 0 ? toNum(r[cPB]) : null;
        rec.remark = cRM >= 0 && cellStr(r[cRM]) ? cellStr(r[cRM]) : null;
      });
    });
    // merge consumption sheet
    names.forEach(function (sn) {
      if (!/cusump|consum/i.test(sn)) return;
      var r3 = sheetRows(wb.Sheets[sn]);
      var h3 = findHeader(r3, function (c) { return c === "item code"; });
      if (h3 < 0) return;
      var hd3 = r3[h3];
      var cc = colIndex(hd3, function (c) { return c === "item code"; });
      var cAvg = -1;
      hd3.forEach(function (h, idx) { if (h != null && /monthly avg|avg cons/i.test(String(h))) cAvg = idx; });
      r3.slice(h3 + 1).forEach(function (r) {
        var rec = byCode[cellStr(r[cc])];
        if (rec && cAvg >= 0) rec.consumptionAvg = toNum(r[cAvg]);
      });
    });

    return { stock: stock, stockDate: stockDate };
  }

  function parsePOWorkbook(wb) {
    var names = wb.SheetNames, ws = null, i;
    for (i = 0; i < names.length; i++) if (names[i] === "Data") { ws = wb.Sheets[names[i]]; break; }
    if (!ws) {
      for (i = 0; i < names.length && !ws; i++) {
        var r = sheetRows(wb.Sheets[names[i]]);
        if (findHeader(r, function (c) { return c.indexOf("pur. doc") >= 0; }) >= 0) ws = wb.Sheets[names[i]];
      }
    }
    if (!ws) return null;
    var rows = sheetRows(ws);
    var hi = findHeader(rows, function (c) { return c.indexOf("pur. doc") >= 0 || c === "name of supplier"; });
    if (hi < 0) return null;
    var hdr = rows[hi];
    var c = {
      sup: colIndex(hdr, function (x) { return x === "name of supplier" || x === "supplier"; }),
      po: colIndex(hdr, function (x) { return x.indexOf("pur. doc") >= 0; }),
      doc: colIndex(hdr, function (x) { return x.indexOf("doc. date") >= 0 || x === "doc date"; }),
      deliv: colIndex(hdr, function (x) { return x.indexOf("deliv") >= 0; }),
      mat: colIndex(hdr, function (x) { return x === "material"; }),
      item: colIndex(hdr, function (x) { return x.indexOf("short text") >= 0; }),
      qty: colIndex(hdr, function (x) { return x === "quantity"; }),
      uom: colIndex(hdr, function (x) { return x === "oun" || x === "uom"; }),
      gr: colIndex(hdr, function (x) { return x.indexOf("gr qty") >= 0; }),
      todel: colIndex(hdr, function (x) { return x.indexOf("to be del") >= 0; }),
      toinv: colIndex(hdr, function (x) { return x.indexOf("to be inv") >= 0; }),
      price: colIndex(hdr, function (x) { return x.indexOf("net price") >= 0; }),
      remark: colIndex(hdr, function (x) { return x === "remark"; })
    };
    var pos = [];
    rows.slice(hi + 1).forEach(function (r) {
      if (!r) return;
      var sup = cellStr(r[c.sup]);
      if (!sup || sup.toLowerCase() === "name of supplier") return;
      var parts = sup.split(/\s+/);
      pos.push({
        supplier: sup, supplierCode: parts[0] || "", supplierName: parts.slice(1).join(" ") || sup,
        po: cellStr(r[c.po]),
        docDate: toISODateInput(cellDate(r[c.doc])), delivDate: toISODateInput(cellDate(r[c.deliv])),
        material: cellStr(r[c.mat]), item: cellStr(r[c.item]),
        qty: toNum(r[c.qty]), uom: cellStr(r[c.uom]),
        grQty: toNum(r[c.gr]), toDeliver: toNum(r[c.todel]), toInvoice: toNum(r[c.toinv]),
        price: toNum(r[c.price]), remark: c.remark >= 0 && cellStr(r[c.remark]) ? cellStr(r[c.remark]) : null,
        category: classify(cellStr(r[c.item]))
      });
    });
    return pos.length ? pos : null;
  }

  function loadWorkbookFile(file) {
    return file.arrayBuffer().then(function (ab) {
      if (typeof XLSX === "undefined") throw new Error("Excel reader library could not be loaded. Check your internet connection and try again.");
      return XLSX.read(ab, { type: "array", cellDates: true });
    });
  }

  /* ---------------- state / render ---------------- */
  function setAsOf(d) {
    if (!d) return;
    var dt = d instanceof Date ? d : parseISODate(d);
    if (!dt) return;
    state.asOf = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
    $("asOfDate").value = toISODateInput(state.asOf);
  }
  function renderFileChips() {
    var chips = [];
    if (state.stockFileName) chips.push('<span class="chip">📦 ' + esc(state.stockFileName) + " · " + state.stock.length + " items</span>");
    if (state.poFileName) chips.push('<span class="chip">🧾 ' + esc(state.poFileName) + " · " + state.pos.length + " PO lines</span>");
    if (!chips.length) chips.push('<span class="chip warn">Sample data loaded — upload fresh files above to refresh</span>');
    $("fileChips").innerHTML = chips.join("");
  }
  function populateFilterOptions() {
    var supSel = $("poSupplierFilter"), cur = supSel.value;
    var sups = {}; state.pos.forEach(function (p) { sups[p.supplier] = 1; });
    supSel.innerHTML = '<option value="">All suppliers</option>' +
      Object.keys(sups).sort().map(function (s) { return '<option value="' + esc(s) + '"' + (s === cur ? " selected" : "") + ">" + esc(truncate(s, 46)) + "</option>"; }).join("");
    var catSel = $("stockCategoryFilter"), curC = catSel.value;
    var cats = {}; state.stock.forEach(function (s) { cats[s.category || classify(s.name)] = 1; });
    catSel.innerHTML = '<option value="">All categories</option>' +
      Object.keys(cats).sort().map(function (s) { return '<option value="' + esc(s) + '"' + (s === curC ? " selected" : "") + ">" + esc(s) + "</option>"; }).join("");
  }
  function renderAll() {
    state.pos.forEach(enrichPO);
    state.stock.forEach(function (s) { if (!s.category) s.category = classify(s.name); });
    renderFileChips(); populateFilterOptions();
    renderKPIs(); renderInsights(); renderCharts(); renderSupplierTable();
    renderPOTable(); renderStockTable();
  }

  function renderKPIs() {
    var st = state.stock, pos = state.pos;
    var zero = st.filter(function (s) { return toNum(s.qty) === 0; }).length;
    var withPend = st.filter(function (s) { return toNum(s.pending) > 0; }).length;
    var low = st.filter(function (s) { var k = stockStatus(s).key; return k === "low" || k === "critical"; }).length;
    var crit = st.filter(function (s) { return stockStatus(s).key === "critical"; }).length;
    var slow = st.filter(function (s) { return stockStatus(s).key === "slow"; }).length;
    var open = pos.filter(function (p) { return toNum(p.toDeliver) > 0; });
    var late = pos.filter(isLate);
    var lateNo = pos.filter(function (p) { return p._statusKey === "late-nosupply"; });
    var latePart = pos.filter(function (p) { return p._statusKey === "late-part"; });
    var due7 = pos.filter(function (p) { return p._statusKey === "due7"; });
    var lateVal = late.reduce(function (a, p) { return a + p._balValue; }, 0);
    var pendVal = open.reduce(function (a, p) { return a + p._balValue; }, 0);
    var poSet = {}; open.forEach(function (p) { poSet[p.po] = 1; });
    var supSet = {}; pos.forEach(function (p) { supSet[p.supplier] = 1; });
    var oldest = late.slice().sort(function (a, b) { return b._daysLate - a._daysLate; })[0];

    $("overviewMeta").textContent = "As on " + fmtDate(state.asOf) +
      (state.meta.stockDate ? " · Stock report dated " + fmtDate(state.meta.stockDate) : "") +
      " · " + st.length + " stock items · " + pos.length + " PO lines · " + Object.keys(supSet).length + " suppliers";

    var cards = [
      { label: "Items tracked", value: fmtNum(st.length), sub: (st.length - zero) + " in stock · " + withPend + " with pending order", cls: "navy" },
      { label: "Zero stock items", value: fmtNum(zero), sub: Math.round(zero / Math.max(st.length, 1) * 100) + "% of all items have no stock", cls: "red" },
      { label: "Low cover (<2 months)", value: fmtNum(low), sub: crit + " critical (<1 month) · in-stock items with cover data", cls: "amber" },
      { label: "Slow / excess (>6 mo)", value: fmtNum(slow), sub: "In-stock items — review blocked stock", cls: "navy" },
      { label: "Open PO lines", value: fmtNum(open.length), sub: Object.keys(poSet).length + " POs · " + Object.keys(supSet).length + " suppliers", cls: "navy" },
      { label: "Late PO lines", value: fmtNum(late.length), sub: lateNo.length + " no supply · " + latePart.length + " part supplied", cls: "red" },
      { label: "Late balance value", value: fmtINR(lateVal), sub: "of total pending " + fmtINR(pendVal), cls: "orange" },
      { label: "Due in next 7 days", value: fmtNum(due7.length), sub: oldest ? "Oldest overdue: " + oldest._daysLate + "d (" + truncate(oldest.supplierName || oldest.supplier, 26) + ")" : "POs needing dispatch confirmation", cls: "amber" }
    ];
    $("kpiGrid").innerHTML = cards.map(function (k) {
      return '<div class="kpi ' + k.cls + '"><div class="kpi-label">' + esc(k.label) + '</div><div class="kpi-value">' + esc(k.value) + '</div><div class="kpi-sub">' + esc(k.sub) + "</div></div>";
    }).join("");
  }

  function renderInsights() {
    var st = state.stock, pos = state.pos, out = [];
    var zeroWithCons = st.filter(function (s) { return toNum(s.qty) === 0 && toNum(s.consumptionAvg || s.monthlyAvg) > 0; })
      .sort(function (a, b) { return toNum(b.consumptionAvg || b.monthlyAvg) - toNum(a.consumptionAvg || a.monthlyAvg); });
    if (zeroWithCons.length)
      out.push("<b>Immediate purchase needed:</b> " + zeroWithCons.length + " zero-stock items were consumed regularly (monthly avg &gt; 0) — top: " +
        zeroWithCons.slice(0, 3).map(function (s) { return "<b>" + esc(truncate(s.name, 44)) + "</b> (" + fmtNum(s.consumptionAvg || s.monthlyAvg) + "/mo)" }).join(", ") + ".");

    var poByMat = {};
    pos.filter(isLate).forEach(function (p) { (poByMat[p.material] = poByMat[p.material] || []).push(p); });
    var cross = st.filter(function (s) { return (toNum(s.qty) === 0 || stockStatus(s).key === "critical" || stockStatus(s).key === "low") && poByMat[s.code]; });
    if (cross.length)
      out.push("<b>Chase these suppliers first:</b> " + cross.length + " low/zero-stock items also have a <b>late PO</b> against them — " +
        cross.slice(0, 4).map(function (s) { var p = poByMat[s.code][0]; return "<b>" + esc(truncate(s.name, 36)) + "</b> (PO " + esc(p.po) + ", " + esc(truncate(p.supplierName || p.supplier, 24)) + ", " + p._daysLate + "d overdue)"; }).join("; ") + ".");

    var late = pos.filter(isLate);
    if (late.length) {
      var bySup = {};
      late.forEach(function (p) { bySup[p.supplier] = (bySup[p.supplier] || { n: 0, v: 0 }); bySup[p.supplier].n++; bySup[p.supplier].v += p._balValue; });
      var worst = Object.keys(bySup).sort(function (a, b) { return bySup[b].n - bySup[a].n; })[0];
      var oldest = late.slice().sort(function (a, b) { return b._daysLate - a._daysLate; })[0];
      out.push("<b>Late deliveries:</b> " + late.length + " PO lines are overdue — worst supplier <b>" + esc(truncate(worst, 48)) + "</b> (" + bySup[worst].n + " lines, " + fmtINR(bySup[worst].v) + "). Oldest: PO <b>" + esc(oldest.po) + "</b> for " + esc(truncate(oldest.item, 40)) + ", due " + fmtDate(oldest._deliv) + " (" + oldest._daysLate + " days overdue).");
    }
    var due7 = pos.filter(function (p) { return p._statusKey === "due7"; }).sort(function (a, b) { return a._daysLate - b._daysLate; });
    if (due7.length)
      out.push("<b>Due within 7 days:</b> " + due7.length + " PO lines worth " + fmtINR(due7.reduce(function (a, p) { return a + p._balValue; }, 0)) + " fall due — next: PO <b>" + esc(due7[0].po) + "</b> (" + esc(truncate(due7[0].item, 36)) + ") due " + fmtDate(due7[0]._deliv) + ". Confirm dispatch now to avoid them turning late.");

    var slow = st.filter(function (s) { return stockStatus(s).key === "slow"; }).sort(function (a, b) { return toNum(b.months) - toNum(a.months); });
    if (slow.length)
      out.push("<b>Slow-moving blockage:</b> " + slow.length + " items hold over 6 months of cover (highest: <b>" + esc(truncate(slow[0].name, 44)) + "</b> — " + Number(toNum(slow[0].months)).toFixed(1) + " months). Consider stopping reorders on these until stock normalises.");

    var lowCover = st.filter(function (s) { var k = stockStatus(s).key; return k === "low" || k === "critical"; });
    if (lowCover.length)
      out.push("<b>Production risk:</b> " + lowCover.length + " items have under 2 months of cover at current consumption. Expedite their open POs (see PO table, filter “All late”) and place fresh orders for the rest.");

    var pendVal = pos.filter(function (p) { return toNum(p.toDeliver) > 0; }).reduce(function (a, p) { return a + p._balValue; }, 0);
    if (pos.length)
      out.push("<b>Total pending PO exposure:</b> " + fmtINR(pendVal) + " (" + fmtINRFull(pendVal) + ") of material is still awaited against open POs — use the supplier summary below to send one follow-up mail per supplier.");

    $("insightsList").innerHTML = out.length ? out.map(function (x) { return "<li>" + x + "</li>"; }).join("") : "<li>No urgent issues detected in the loaded data.</li>";
  }

  function renderBars(el, items, cls) {
    if (!items.length) { el.innerHTML = '<p class="hint">No data.</p>'; return; }
    var max = Math.max.apply(null, items.map(function (i) { return i.value; }).concat([1]));
    el.innerHTML = items.map(function (i) {
      var pct = Math.max(2, Math.round(i.value / max * 100));
      return '<div class="bar-row"><span class="bar-label" title="' + esc(i.label) + '">' + esc(i.label) + '</span>' +
        '<span class="bar-track"><span class="bar-fill ' + (cls || "") + '" style="display:block;width:' + pct + '%"></span></span>' +
        '<span class="bar-val">' + esc(i.display) + "</span></div>";
    }).join("");
  }
  function countBy(arr, keyFn) {
    var m = {};
    arr.forEach(function (x) { var k = keyFn(x); m[k] = (m[k] || 0) + 1; });
    return m;
  }

  function renderCharts() {
    // donut: stock health
    var groups = { zero: 0, critical: 0, low: 0, watch: 0, ok: 0, slow: 0, nocons: 0 };
    state.stock.forEach(function (s) { var k = stockStatus(s).key; groups[k] = (groups[k] || 0) + 1; });
    var segs = [
      ["Zero Stock", groups.zero, "#c0272d"], ["Critical <1 mo", groups.critical, "#e07a1f"],
      ["Low <2 mo", groups.low, "#f0b429"], ["Watch 2–3 mo", groups.watch, "#7fb3d5"],
      ["Healthy 3–6 mo", groups.ok, "#1e7d32"], ["Slow >6 mo", groups.slow, "#16395c"],
      ["No consumption tracked", groups.nocons, "#95a5b6"]
    ].filter(function (s) { return s[1] > 0; });
    var total = segs.reduce(function (a, s) { return a + s[1]; }, 0) || 1;
    var acc = 0, grad = segs.map(function (s) {
      var a0 = acc / total * 360; acc += s[1];
      return s[2] + " " + a0.toFixed(1) + "deg " + (acc / total * 360).toFixed(1) + "deg";
    }).join(",");
    $("stockDonut").style.background = "conic-gradient(" + grad + ")";
    $("stockDonutCenter").innerHTML = fmtNum(state.stock.length) + "<br><small>items</small>";
    $("stockLegend").innerHTML = segs.map(function (s) {
      return '<li><span class="dot" style="background:' + s[2] + '"></span>' + esc(s[0]) + " — <b>" + s[1] + "</b> (" + Math.round(s[1] / total * 100) + "%)</li>";
    }).join("");

    // late by supplier
    var lateBySup = countBy(state.pos.filter(isLate), function (p) { return p.supplierName || p.supplier; });
    renderBars($("lateBySupplierChart"),
      Object.keys(lateBySup).sort(function (a, b) { return lateBySup[b] - lateBySup[a]; }).slice(0, 8)
        .map(function (k) { return { label: k, value: lateBySup[k], display: String(lateBySup[k]) }; }), "red");

    // ageing
    var buckets = [["1–30 days", 0], ["31–90 days", 0], ["91–180 days", 0], ["181–365 days", 0], [">365 days", 0]];
    state.pos.filter(isLate).forEach(function (p) {
      var d = p._daysLate;
      if (d <= 30) buckets[0][1]++; else if (d <= 90) buckets[1][1]++; else if (d <= 180) buckets[2][1]++;
      else if (d <= 365) buckets[3][1]++; else buckets[4][1]++;
    });
    renderBars($("ageingChart"), buckets.map(function (b) { return { label: b[0] + " overdue", value: b[1], display: String(b[1]) }; }), "amber");

    // consumption top
    var topCons = state.stock.filter(function (s) { return toNum(s.consumptionAvg || s.monthlyAvg) > 0; })
      .sort(function (a, b) { return toNum(b.consumptionAvg || b.monthlyAvg) - toNum(a.consumptionAvg || a.monthlyAvg); }).slice(0, 8);
    renderBars($("consumptionChart"), topCons.map(function (s) {
      var v = toNum(s.consumptionAvg || s.monthlyAvg);
      return { label: s.name, value: v, display: fmtNum(v) };
    }), "navy");

    // category
    var catCount = countBy(state.stock, function (s) { return s.category; });
    var catZero = countBy(state.stock.filter(function (s) { return toNum(s.qty) === 0; }), function (s) { return s.category; });
    renderBars($("categoryChart"),
      Object.keys(catCount).sort(function (a, b) { return catCount[b] - catCount[a]; }).slice(0, 8)
        .map(function (k) { return { label: k + " (" + (catZero[k] || 0) + " zero)", value: catCount[k], display: String(catCount[k]) }; }), "");

    // pending value by supplier
    var valBySup = {};
    state.pos.forEach(function (p) { if (toNum(p.toDeliver) > 0) valBySup[p.supplierName || p.supplier] = (valBySup[p.supplierName || p.supplier] || 0) + p._balValue; });
    renderBars($("poValueChart"),
      Object.keys(valBySup).sort(function (a, b) { return valBySup[b] - valBySup[a]; }).slice(0, 8)
        .map(function (k) { return { label: k, value: valBySup[k], display: fmtINR(valBySup[k]) }; }), "orange");
  }

  function supplierLateGroups() {
    var g = {};
    state.pos.filter(isLate).forEach(function (p) {
      var key = p.supplier;
      if (!g[key]) g[key] = { supplier: key, name: p.supplierName || key, lines: [], noSupply: 0, part: 0, value: 0, oldest: null, maxDays: 0 };
      var grp = g[key];
      grp.lines.push(p); grp.value += p._balValue;
      if (p._statusKey === "late-nosupply") grp.noSupply++; else grp.part++;
      if (!grp.oldest || p._deliv < grp.oldest) grp.oldest = p._deliv;
      if (p._daysLate > grp.maxDays) grp.maxDays = p._daysLate;
    });
    return Object.keys(g).map(function (k) { return g[k]; })
      .sort(function (a, b) { return b.lines.length - a.lines.length || b.value - a.value; });
  }
  function renderSupplierTable() {
    var groups = supplierLateGroups();
    $("supplierTableBody").innerHTML = groups.length ? groups.map(function (g, i) {
      return "<tr><td><b>" + esc(g.name) + "</b><br><small class='muted'>" + esc(g.supplier.split(/\s+/)[0]) + "</small></td>" +
        "<td class='num'>" + g.lines.length + "</td><td class='num'>" + g.noSupply + "</td><td class='num'>" + g.part + "</td>" +
        "<td>" + fmtDate(g.oldest) + "</td><td>" + g.maxDays + "d</td><td class='num'>" + fmtINR(g.value) + "</td>" +
        '<td><button type="button" class="btn btn-danger btn-sm" data-mail-supplier="' + i + '">✉ Mail Supplier</button></td></tr>';
    }).join("") : '<tr class="empty-row"><td colspan="8">No late PO lines as on the report date. 🎉</td></tr>';
    document.querySelectorAll("[data-mail-supplier]").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var g = supplierLateGroups()[+btn.getAttribute("data-mail-supplier")];
        if (g) openMailModal(groupedMail(g));
      });
    });
  }

  function sortedPOs(list) {
    return list.slice().sort(function (a, b) {
      var la = isLate(a) ? 0 : 1, lb = isLate(b) ? 0 : 1;
      if (la !== lb) return la - lb;
      var da = a._deliv ? a._deliv.getTime() : Infinity, db = b._deliv ? b._deliv.getTime() : Infinity;
      return da - db;
    });
  }
  function renderPOTable() {
    var q = $("poSearch").value.trim().toLowerCase();
    var sf = $("poStatusFilter").value, sup = $("poSupplierFilter").value;
    var list = state.pos.filter(function (p) {
      if (sup && p.supplier !== sup) return false;
      if (sf === "late-all" && !isLate(p)) return false;
      if (sf === "late-nosupply" && p._statusKey !== "late-nosupply") return false;
      if (sf === "late-part" && p._statusKey !== "late-part") return false;
      if (sf === "due7" && p._statusKey !== "due7") return false;
      if (sf === "due30" && !(p._statusKey === "due7" || p._statusKey === "due30")) return false;
      if (sf === "upcoming" && p._statusKey !== "upcoming") return false;
      if (sf === "delivered" && p._statusKey !== "delivered") return false;
      if (q) {
        var hay = (p.po + " " + p.supplier + " " + p.item + " " + p.material).toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    });
    list = sortedPOs(list);
    $("poCount").textContent = "Showing " + list.length + " of " + state.pos.length + " PO lines";
    var show = list.slice(0, 500);
    $("poTableBody").innerHTML = show.length ? show.map(function (p, idx) {
      var canMail = toNum(p.toDeliver) > 0;
      return '<tr class="' + (p._statusKey === "late-nosupply" ? "row-late-nosupply" : p._statusKey === "late-part" ? "row-late-part" : "") + '">' +
        "<td><b>" + esc(p.po) + "</b></td>" +
        "<td>" + esc(p.supplierName || p.supplier) + "</td>" +
        "<td>" + fmtDate(p.docDate) + "</td>" +
        "<td>" + fmtDate(p._deliv) + "</td>" +
        "<td>" + esc(p.material) + "</td>" +
        "<td>" + esc(p.item) + "</td>" +
        '<td class="num">' + fmtNum(p.qty) + " " + esc(p.uom) + "</td>" +
        '<td class="num">' + fmtNum(p.grQty) + "</td>" +
        '<td class="num"><b>' + fmtNum(p.toDeliver) + "</b></td>" +
        '<td><div class="progress"><div class="' + (p._pct < 50 ? "crit" : p._pct < 100 ? "low" : "") + '" style="width:' + p._pct + '%"></div></div><small>' + p._pct + "%</small></td>" +
        '<td class="num">' + fmtINR(p._balValue) + "</td>" +
        '<td><span class="pill ' + p._pill + '">' + esc(p._statusLabel) + "</span></td>" +
        "<td>" + (canMail ? '<button type="button" class="btn btn-danger btn-sm" data-mail-po="' + esc(p.po) + "|" + esc(p.material) + "|" + idx + '">✉ Draft Mail</button>' : "") + "</td></tr>";
    }).join("") : '<tr class="empty-row"><td colspan="13">No PO lines match these filters.</td></tr>';
    document.querySelectorAll("[data-mail-po]").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var p = show[+btn.getAttribute("data-mail-po").split("|")[2]];
        if (p) openMailModal(singleMail(p));
      });
    });
    state._poShown = show;
  }

  function renderStockTable() {
    var q = $("stockSearch").value.trim().toLowerCase();
    var sf = $("stockStatusFilter").value, cat = $("stockCategoryFilter").value;
    var list = state.stock.filter(function (s) {
      var st = stockStatus(s);
      if (cat && s.category !== cat) return false;
      if (sf === "zero" && st.key !== "zero") return false;
      if (sf === "critical" && !(st.key === "critical")) return false;
      if (sf === "low" && !(st.key === "low" || st.key === "critical")) return false;
      if (sf === "watch" && st.key !== "watch") return false;
      if (sf === "slow" && st.key !== "slow") return false;
      if (sf === "ok" && !(st.key === "ok")) return false;
      if (q && (s.code + " " + s.name).toLowerCase().indexOf(q) < 0) return false;
      return true;
    });
    var sev = { zero: 0, critical: 1, low: 2, watch: 3, ok: 4, nocons: 5, slow: 6 };
    list.sort(function (a, b) {
      var d = sev[stockStatus(a).key] - sev[stockStatus(b).key];
      if (d) return d;
      var ma = a.months == null ? 999 : toNum(a.months), mb = b.months == null ? 999 : toNum(b.months);
      return ma - mb;
    });
    $("stockCount").textContent = "Showing " + list.length + " of " + state.stock.length + " items";
    var show = list.slice(0, 500);
    $("stockTableBody").innerHTML = show.length ? show.map(function (s) {
      var st = stockStatus(s);
      return "<tr><td>" + esc(s.code) + "</td><td>" + esc(s.name) + "</td><td>" + esc(s.category) + "</td>" +
        '<td class="num">' + fmtNum(s.qty) + "</td>" +
        '<td class="num">' + (toNum(s.pending) ? fmtNum(s.pending) : "—") + "</td>" +
        '<td class="num">' + fmtNum(s.total) + "</td>" +
        '<td class="num">' + (s.monthlyAvg == null ? "—" : fmtNum(s.monthlyAvg)) + "</td>" +
        '<td class="num">' + (s.months == null ? "—" : Number(toNum(s.months)).toFixed(1)) + "</td>" +
        '<td><span class="pill ' + st.pill + '">' + esc(st.label) + "</span></td>" +
        "<td>" + esc(s.remark || "") + "</td></tr>";
    }).join("") : '<tr class="empty-row"><td colspan="10">No items match these filters.</td></tr>';
  }

  /* ---------------- mail drafting ---------------- */
  function sender() {
    var name = $("senderName").value.trim(), role = $("senderRole").value.trim(), phone = $("senderPhone").value.trim();
    return { name: name || "Purchase Department", role: role, phone: phone };
  }
  function signOff() {
    var s = sender(), lines = ["Thanking you,", "", "Warm regards,", s.name];
    if (s.role) lines.push(s.role);
    lines.push("Malpani Products Pvt Ltd");
    if (s.phone) lines.push("Phone: " + s.phone);
    return lines.join("\n");
  }
  function singleMail(p) {
    var late = isLate(p), dueSoon = p._statusKey === "due7" || p._statusKey === "due30";
    var subject = late
      ? "Follow-up: Pending Delivery Against PO " + p.po + " — " + truncate(p.item, 50) + " (" + p._daysLate + " days overdue)"
      : "Follow-up: Delivery Status Against PO " + p.po + " — " + truncate(p.item, 50);
    var situation;
    if (toNum(p.grQty) === 0 && late) situation = "No quantity has been received against this PO till date, and the material is urgently required for our production planning.";
    else if (toNum(p.grQty) > 0 && late) situation = "We have received a part quantity against the above PO (" + fmtNum(p.grQty) + " " + p.uom + "); however, the balance quantity is yet to be supplied.";
    else if (dueSoon) situation = "The delivery is falling due shortly, and we would like to confirm that the material will be dispatched in time.";
    else situation = "We would like to take this opportunity to confirm the delivery schedule against the above PO.";
    var body = [
      "Dear Sir/Madam,",
      "",
      "Greetings from Malpani Products Pvt Ltd.",
      "",
      "This is with reference to Purchase Order No. " + p.po + " dated " + fmtDate(p.docDate) + " placed on " + (p.supplierName || p.supplier) + " for the following material:",
      "",
      "Item                : " + p.item,
      "Material Code       : " + p.material,
      "Order Quantity      : " + fmtNum(p.qty) + " " + p.uom,
      "Quantity Received   : " + fmtNum(p.grQty) + " " + p.uom,
      "Balance Quantity    : " + fmtNum(p.toDeliver) + " " + p.uom + " (pending)",
      "Balance Value       : " + fmtINRFull(p._balValue),
      "Delivery Date as per PO : " + fmtDate(p._deliv) + (late ? "  (" + p._daysLate + " days overdue as on " + fmtDate(state.asOf) + ")" : ""),
      "",
      situation,
      "",
      late
        ? "We therefore request you to kindly treat this matter on priority and let us have the confirmed dispatch date for the balance quantity at the earliest. Please also share the transporter details / LR number once dispatched, so that we can plan our goods receipt and production schedule accordingly."
        : "Werequest you to kindly confirm the dispatch date at the earliest, and share the transporter details / LR number once the material is dispatched, so that we can plan our goods receipt accordingly.",
      "",
      "In case the material has already been dispatched, please share the dispatch details so that we can reconcile the same at our end and avoid any duplication in follow-up.",
      "",
      "We look forward to your confirmation today itself.",
      "",
      signOff()
    ].join("\n");
    // fix accidental missing space guard
    body = body.replace("Werequest", "We request");
    return { to: "", subject: subject, body: body, label: "PO " + p.po };
  }
  function groupedMail(g) {
    var lines = g.lines.slice().sort(function (a, b) { return (a._deliv || 0) - (b._deliv || 0); });
    var subject = "Follow-up: Pending Deliveries Against " + lines.length + " PO line(s) — " + truncate(g.name, 42) + " — Request for Dispatch Confirmation";
    var wPO = 10, wItem = 40;
    var header = pad("PO No.", wPO) + "  " + pad("PO Date", 10) + "  " + pad("Due Date", 10) + "  " + pad("Item (Material Code)", wItem) + "  " + padR("Balance", 12) + "  UOM  " + padR("Overdue", 8);
    var sep = "-".repeat(header.length);
    var rows = lines.map(function (p, i) {
      return pad(p.po, wPO) + "  " + pad(fmtDate(p.docDate), 10) + "  " + pad(fmtDate(p._deliv), 10) + "  " +
        pad(truncate(p.item + " (" + p.material + ")", wItem), wItem) + "  " + padR(fmtNum(p.toDeliver), 12) + "  " + pad(p.uom, 3) + "  " + padR(p._daysLate + "d", 8);
    });
    function pad(s, n) { s = String(s == null ? "" : s); return s.length >= n ? s.slice(0, n) : s + " ".repeat(n - s.length); }
    function padR(s, n) { s = String(s == null ? "" : s); return s.length >= n ? s : " ".repeat(n - s.length) + s; }
    var body = [
      "Dear Sir/Madam,",
      "",
      "Greetings from Malpani Products Pvt Ltd.",
      "",
      "This is with reference to the following Purchase Orders placed on " + g.name + ", against which the deliveries are pending beyond the agreed delivery dates as on " + fmtDate(state.asOf) + ":",
      "",
      header, sep
    ].concat(rows).concat([
      sep,
      "",
      "Total pending lines : " + lines.length + "  (No supply yet: " + g.noSupply + " | Part supplied: " + g.part + ")",
      "Total balance value : " + fmtINRFull(g.value),
      "",
      "We request you to kindly treat this matter on priority and confirm, PO-wise, the exact dispatch date for the balance quantities at the earliest. Please also share the transporter details / LR numbers once the materials are dispatched, so that we can plan our goods receipt and production schedules accordingly.",
      "",
      "In case any of the above materials have already been dispatched, please share the dispatch details so that we can reconcile the same at our end and avoid any duplication in follow-up.",
      "",
      "We look forward to your confirmation today itself.",
      "",
      signOff()
    ]).join("\n");
    return { to: "", subject: subject, body: body, label: g.name };
  }
  function openMailModal(draft) {
    $("mailTo").value = draft.to || "";
    $("mailSubject").value = draft.subject;
    $("mailBody").value = draft.body;
    $("mailStatus").textContent = mailQueue.length ? (mailQueue.length + " more supplier draft(s) queued after this one") : "";
    $("mailModal").hidden = false;
    $("mailTo").focus();
  }
  function closeMailModal() { $("mailModal").hidden = true; }
  function fireMailto() {
    var to = $("mailTo").value.trim(), subject = $("mailSubject").value, body = $("mailBody").value;
    var url = "mailto:" + encodeURIComponent(to) + "?subject=" + encodeURIComponent(subject) + "&body=" + encodeURIComponent(body);
    window.location.href = url;
    $("mailStatus").textContent = "Draft opened in your default mail app. Review it there and press Send.";
    if (mailQueue.length) {
      var next = mailQueue.shift();
      setTimeout(function () { openMailModal(next); toast("Next supplier draft ready: " + next.label); }, 600);
    } else {
      setTimeout(closeMailModal, 800);
    }
  }

  /* ---------------- CSV export ---------------- */
  function downloadCSV(filename, header, rows) {
    var escCsv = function (v) { v = String(v == null ? "" : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
    var csv = [header.map(escCsv).join(",")].concat(rows.map(function (r) { return r.map(escCsv).join(","); })).join("\n");
    var blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 400);
  }
  function poCSVRows(list) {
    return list.map(function (p) {
      return [p.supplier, p.po, fmtDate(p.docDate), fmtDate(p._deliv), p.material, p.item, p.category, p.qty, p.uom, p.grQty, p.toDeliver, p.price, Math.round(p._balValue * 100) / 100, p._statusLabel];
    });
  }
  var PO_CSV_HEADER = ["Supplier", "PONumber", "PODate", "DeliveryDate", "MaterialCode", "Item", "Category", "OrderQty", "UOM", "ReceivedQty", "BalanceToDeliver", "NetPrice", "BalanceValue", "Status"];

  /* ---------------- file loading ---------------- */
  function applyStock(parsed, fileName) {
    state.stock = parsed.stock; state.stockFileName = fileName;
    if (parsed.stockDate && !state.asOfManual) setAsOf(parsed.stockDate);
    renderAll();
  }
  function applyPOs(pos, fileName) {
    state.pos = pos; state.poFileName = fileName;
    renderAll();
  }
  function handleFile(file, kind) {
    if (!file) return;
    state.userUploaded = true;
    toast("Reading " + file.name + " …");
    loadWorkbookFile(file).then(function (wb) {
      var stockParsed = parseStockWorkbook(wb);
      var posParsed = parsePOWorkbook(wb);
      var done = false;
      if ((kind === "stock" || kind === "auto") && stockParsed && stockParsed.stock.length) { applyStock(stockParsed, file.name); done = true; }
      if ((kind === "po" || kind === "auto") && posParsed && posParsed.length) { applyPOs(posParsed, file.name); done = true; }
      if (!done) toast("Could not find the expected tables in " + file.name + ". For stock use the Daily Stock Report file; for POs use the daily PO list (17.12.2026.xlsx type).");
      else toast("Dashboard updated from " + file.name);
    }).catch(function (err) {
      toast("Error reading file: " + err.message);
    });
  }
  function tryAutoLoadRepoFiles() {
    if (state.userUploaded) return;
    Promise.all([
      fetch("data/stock.xlsx", { cache: "no-store" }).then(function (r) { return r.ok ? r.arrayBuffer() : null; }).catch(function () { return null; }),
      fetch("data/po.xlsx", { cache: "no-store" }).then(function (r) { return r.ok ? r.arrayBuffer() : null; }).catch(function () { return null; })
    ]).then(function (res) {
      if (state.userUploaded || typeof XLSX === "undefined") return;
      var abStock = res[0], abPO = res[1], changed = false;
      try {
        if (abStock && abStock.byteLength > 1000) {
          var wb1 = XLSX.read(abStock, { type: "array", cellDates: true });
          var sp = parseStockWorkbook(wb1);
          if (sp && sp.stock.length) { state.stock = sp.stock; state.stockFileName = "data/stock.xlsx (from GitHub repo)"; if (sp.stockDate && !state.asOfManual) setAsOf(sp.stockDate); changed = true; }
        }
        if (abPO && abPO.byteLength > 1000) {
          var wb2 = XLSX.read(abPO, { type: "array", cellDates: true });
          var pp = parsePOWorkbook(wb2);
          if (pp && pp.length) { state.pos = pp; state.poFileName = "data/po.xlsx (from GitHub repo)"; changed = true; }
        }
      } catch (e) { /* keep sample data */ }
      if (changed && !state.userUploaded) renderAll();
    });
  }

  /* ---------------- tabs ---------------- */
  var TAB_NAMES = ["overview", "charts", "suppliers", "pos", "stock"];
  function tabFromHash() {
    var h = (location.hash || "").replace(/^#/, "");
    if (h === "actions") return "overview";
    return TAB_NAMES.indexOf(h) >= 0 ? h : "overview";
  }
  function switchTab(name, opts) {
    if (TAB_NAMES.indexOf(name) < 0) name = "overview";
    TAB_NAMES.forEach(function (t) {
      var panel = document.getElementById("panel-" + t);
      var btn = document.getElementById("tabbtn-" + t);
      if (panel) panel.hidden = t !== name;
      if (btn) { btn.setAttribute("aria-selected", t === name ? "true" : "false"); btn.tabIndex = t === name ? 0 : -1; }
    });
    state.activeTab = name;
    if (!opts || !opts.skipHash) {
      try { history.replaceState(null, "", "#" + name); } catch (e) { location.hash = name; }
    }
    window.scrollTo(0, 0);
  }

  /* ---------------- init & events ---------------- */
  function loadSample() {
    if (!window.SAMPLE_DATA) return false;
    state.stock = window.SAMPLE_DATA.stock || [];
    state.pos = window.SAMPLE_DATA.pos || [];
    state.meta = window.SAMPLE_DATA.meta || {};
    state.stockFileName = state.meta.stockFile ? state.meta.stockFile + " (sample)" : "";
    state.poFileName = state.meta.poFile ? state.meta.poFile + " (sample)" : "";
    state.source = "sample";
    if (state.meta.stockDate) setAsOf(state.meta.stockDate);
    return true;
  }
  function init() {
    // sender settings (local)
    try {
      var saved = JSON.parse(localStorage.getItem("pm.sender") || "{}");
      if (saved.name) $("senderName").value = saved.name;
      if (saved.role) $("senderRole").value = saved.role;
      if (saved.phone) $("senderPhone").value = saved.phone;
    } catch (e) { /* ignore */ }
    ["senderName", "senderRole", "senderPhone"].forEach(function (id) {
      $(id).addEventListener("input", function () {
        try { localStorage.setItem("pm.sender", JSON.stringify({ name: $("senderName").value, role: $("senderRole").value, phone: $("senderPhone").value })); } catch (e) { }
      });
    });

    // tab bar
    document.querySelectorAll("[data-set-tab]").forEach(function (btn) {
      btn.addEventListener("click", function () { switchTab(btn.getAttribute("data-set-tab")); });
    });
    var tabbarEl = document.querySelector(".tabbar");
    if (tabbarEl) tabbarEl.addEventListener("keydown", function (e) {
      if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
      var btns = Array.prototype.slice.call(document.querySelectorAll("[data-set-tab]"));
      var i = btns.indexOf(document.activeElement);
      if (i < 0) return;
      var n = (i + (e.key === "ArrowRight" ? 1 : -1) + btns.length) % btns.length;
      btns[n].focus(); switchTab(btns[n].getAttribute("data-set-tab"));
    });
    window.addEventListener("hashchange", function () { switchTab(tabFromHash(), { skipHash: true }); });
    switchTab(tabFromHash(), { skipHash: true });

    if (!loadSample()) { setAsOf(new Date()); }
    renderAll();
    tryAutoLoadRepoFiles();

    $("stockFile").addEventListener("change", function (e) { handleFile(e.target.files[0], "stock"); e.target.value = ""; });
    $("poFile").addEventListener("change", function (e) { handleFile(e.target.files[0], "po"); e.target.value = ""; });
    $("resetSampleBtn").addEventListener("click", function () {
      state.userUploaded = false; state.asOfManual = false;
      if (loadSample()) { renderAll(); toast("Sample data restored."); }
    });
    $("asOfDate").addEventListener("change", function (e) {
      var d = parseISODate(e.target.value);
      if (d) { state.asOfManual = true; setAsOf(d); renderAll(); }
    });

    ["poSearch", "stockSearch"].forEach(function (id) { $(id).addEventListener("input", function () { id === "poSearch" ? renderPOTable() : renderStockTable(); }); });
    $("poStatusFilter").addEventListener("change", renderPOTable);
    $("poSupplierFilter").addEventListener("change", renderPOTable);
    $("stockStatusFilter").addEventListener("change", renderStockTable);
    $("stockCategoryFilter").addEventListener("change", renderStockTable);

    $("exportLateBtn").addEventListener("click", function () {
      downloadCSV("late-pos-" + toISODateInput(state.asOf) + ".csv", PO_CSV_HEADER, poCSVRows(sortedPOs(state.pos.filter(isLate))));
      toast("Late PO list exported (" + state.pos.filter(isLate).length + " lines).");
    });
    $("exportPoBtn").addEventListener("click", function () {
      downloadCSV("purchase-orders-" + toISODateInput(state.asOf) + ".csv", PO_CSV_HEADER, poCSVRows(state._poShown || state.pos));
      toast("PO list exported.");
    });

    $("mailAllLateBtn").addEventListener("click", function () {
      var groups = supplierLateGroups();
      if (!groups.length) { toast("No late suppliers to mail as on " + fmtDate(state.asOf) + "."); return; }
      mailQueue = groups.slice(1).map(groupedMail);
      openMailModal(groupedMail(groups[0]));
      toast(groups.length + " supplier draft(s) queued — use “Open in my mail app”, then the next draft appears here automatically.");
    });
    $("mailOpenBtn").addEventListener("click", fireMailto);
    $("mailCopyBtn").addEventListener("click", function () {
      var text = "To: " + $("mailTo").value.trim() + "\nSubject: " + $("mailSubject").value + "\n\n" + $("mailBody").value;
      function done() { $("mailStatus").textContent = "Draft copied — paste it into any mail app."; }
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done).catch(function () { fallbackCopy(text, done); });
      else fallbackCopy(text, done);
    });
    $("mailCloseBtn").addEventListener("click", function () { mailQueue = []; closeMailModal(); });
    $("mailModal").addEventListener("click", function (e) { if (e.target === this) { mailQueue = []; closeMailModal(); } });
    document.addEventListener("keydown", function (e) { if (e.key === "Escape") { mailQueue = []; closeMailModal(); } });

    // drag & drop files anywhere
    ["dragenter", "dragover"].forEach(function (ev) {
      document.addEventListener(ev, function (e) { e.preventDefault(); document.body.classList.add("drag-over"); });
    });
    ["dragleave", "drop"].forEach(function (ev) {
      document.addEventListener(ev, function (e) {
        e.preventDefault();
        if (ev === "dragleave" && e.relatedTarget) return;
        document.body.classList.remove("drag-over");
      });
    });
    document.addEventListener("drop", function (e) {
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) for (var i = 0; i < files.length; i++) handleFile(files[i], "auto");
    });
  }
  function fallbackCopy(text, done) {
    var ta = document.createElement("textarea");
    ta.value = text; ta.style.position = "fixed"; ta.style.opacity = "0";
    document.body.appendChild(ta); ta.select();
    try { document.execCommand("copy"); done(); } catch (e) { $("mailStatus").textContent = "Copy failed — select the body text and copy manually (Ctrl+C)."; }
    ta.remove();
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
