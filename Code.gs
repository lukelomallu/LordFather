// THE LORDFATHER GROUP ERP - Google Apps Script backend (fixed)
// One fixed column layout per tab, upsert by id (no duplicates), text-safe dates/phones, locking.
var TZ = "Africa/Dar_es_Salaam";
var NUM = {defaultPrice:1,stock:1,opeStock:1,addStock:1,qtySold:1,closStock:1,unitPrice:1,totalSales:1,paidAmount:1,creditBalance:1,cashPaid:1,lipaPaid:1,bank:1,expAmount:1,balance:1,amount:1,quantity:1,reorderLevel:1,cost:1};
var DATECOL = {date:1,createdAt:1,expiryDate:1,purchaseDate:1,lastServiceDate:1,nextServiceDate:1,resolvedDate:1};
var H = {
  PRODUCTS: ["id","name","defaultPrice","stock"],
  USERS: ["id","fullName","username","password","role"],
  CUSTOMERS: ["id","name","phone","location","notes","createdAt"],
  PAYMENTS_LOG: ["id","saleId","date","customer","productName","amount","method","staffUsername","staffName"],
  CHANGE_REQUESTS: ["id","date","saleId","saleSnapshot","reason","staffUsername","staffName","status","adminNote"],
  MASTER_LEDGER: ["id","date","productId","productName","type","opeStock","addStock","qtySold","closStock","unitPrice","totalSales","paidAmount","creditBalance","paymentMethod","cashPaid","lipaPaid","bank","expDescr","expAmount","balance","customer","customerPhone","staffUsername","staffName"],
  SALES: ["id","date","productName","opeStock","qtySold","closStock","unitPrice","totalSales","paidAmount","creditBalance","paymentMethod","cashPaid","lipaPaid","bank","customer","customerPhone","staffUsername","staffName"],
  EXPENSES: ["id","date","productName","expDescr","expAmount","staffUsername","staffName"],
  RAW_MATERIALS: ["id","name","category","unit","quantity","reorderLevel","expiryDate","supplier","notes","updatedAt"],
  ASSETS: ["id","name","tag","category","location","serial","purchaseDate","status","lastServiceDate","nextServiceDate","notes"],
  ASSET_REQUESTS: ["id","date","assetId","assetName","type","description","staffUsername","staffName","status","cost","managerNote","resolvedDate","expenseId"],
  META: ["id","value"]
};

function getMeta(ss) {
  var m = {};
  readTab(ss, "META", H.META).forEach(function (r) { m[r.id] = r.value; });
  return m;
}

function fixPhone(v) {
  var s = String(v === null || v === undefined ? "" : v).trim();
  if (/^[67][0-9]{8}$/.test(s)) s = "0" + s;
  return s;
}

function clean(h, v) {
  if (v === undefined || v === null) return NUM[h] ? 0 : "";
  if (NUM[h]) { var n = Number(v); return isNaN(n) ? 0 : n; }
  if (v instanceof Date) return Utilities.formatDate(v, TZ, "yyyy-MM-dd");
  var s = String(v);
  if (DATECOL[h] && s.length > 10 && s.indexOf("T") === 10) {
    var d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, TZ, "yyyy-MM-dd");
  }
  if (h === "phone" || h === "customerPhone") return fixPhone(s);
  return s;
}

function safeName(n) {
  var s = String(n);
  ["[", "]", "*", "?", ":", "/"].forEach(function (c) { s = s.split(c).join("-"); });
  return s.toUpperCase().slice(0, 60);
}

// Returns a tab with the exact expected header. A tab with an old/wrong layout is
// renamed to NAME_OLD_<time> (kept as backup) and a fresh correct tab is created.
function ensureTab(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  var n = headers.length;
  if (sh) {
    var ok = sh.getLastColumn() === n && sh.getRange(1, 1, 1, n).getValues()[0].join("|") === headers.join("|");
    if (!ok) {
      if (sh.getLastRow() > 1) {
        sh.setName((name + "_OLD_" + Utilities.formatDate(new Date(), TZ, "yyMMdd_HHmmss")).slice(0, 99));
        sh = null;
      } else { sh.clear(); }
    }
  }
  if (!sh || sh.getLastRow() === 0) {
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, n).setValues([headers]).setFontWeight("bold");
    sh.setFrozenRows(1);
    headers.forEach(function (h, i) {
      if (!NUM[h]) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat("@");
    });
  }
  return sh;
}

function writeTab(ss, name, headers, rows) {
  var sh = ensureTab(ss, name, headers);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
  if (!rows || !rows.length) return;
  var body = rows.map(function (r) { return headers.map(function (h) { return clean(h, r[h]); }); });
  sh.getRange(2, 1, body.length, headers.length).setValues(body);
}

function upsertRow(ss, name, headers, obj) {
  var sh = ensureTab(ss, name, headers);
  var row = headers.map(function (h) { return clean(h, obj[h]); });
  var last = sh.getLastRow();
  var target = last + 1;
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(obj.id)) { target = i + 2; break; }
    }
  }
  sh.getRange(target, 1, 1, headers.length).setValues([row]);
}

function readTab(ss, name, headers) {
  var sh = ensureTab(ss, name, headers);
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    if (vals[r][0] === "" || vals[r][0] === null) continue;
    var o = {};
    headers.forEach(function (h, i) { o[h] = clean(h, vals[r][i]); });
    out.push(o);
  }
  return out;
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ledger = readTab(ss, "MASTER_LEDGER", H.MASTER_LEDGER).filter(function (r) { return String(r.id).indexOf("L-") === 0; });
  return ContentService.createTextOutput(JSON.stringify({
    status: "ok",
    products: readTab(ss, "PRODUCTS", H.PRODUCTS),
    ledger: ledger,
    payments: readTab(ss, "PAYMENTS_LOG", H.PAYMENTS_LOG),
    customers: readTab(ss, "CUSTOMERS", H.CUSTOMERS),
    users: readTab(ss, "USERS", H.USERS),
    changeRequests: readTab(ss, "CHANGE_REQUESTS", H.CHANGE_REQUESTS),
    rawMaterials: readTab(ss, "RAW_MATERIALS", H.RAW_MATERIALS),
    assets: readTab(ss, "ASSETS", H.ASSETS),
    assetRequests: readTab(ss, "ASSET_REQUESTS", H.ASSET_REQUESTS),
    meta: getMeta(ss)
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var p = JSON.parse(e.postData.contents);

    // "Start Fresh" protection: devices still holding pre-reset data are ignored until they refresh
    var meta = getMeta(ss);
    var stored = Number(meta.resetId || 0);
    var incoming = Number(p.resetId || 0);
    if (incoming < stored) {
      return ContentService.createTextOutput(JSON.stringify({ status: "stale" })).setMimeType(ContentService.MimeType.JSON);
    }
    if (incoming > stored) upsertRow(ss, "META", H.META, { id: "resetId", value: String(incoming) });

    if (p.action === "append_entry" && p.entry) {
      var r = p.entry;
      upsertRow(ss, "MASTER_LEDGER", H.MASTER_LEDGER, r);
      if (r.type === "SALE") {
        upsertRow(ss, "SALES", H.SALES, r);
        if (r.productName) upsertRow(ss, safeName(r.productName), H.SALES, r);
      } else if (r.type === "EXPENSE") {
        upsertRow(ss, "EXPENSES", H.EXPENSES, r);
      }
    }
    if (p.action === "append_payment" && p.payment) upsertRow(ss, "PAYMENTS_LOG", H.PAYMENTS_LOG, p.payment);
    if (p.action === "append_customer" && p.customer) upsertRow(ss, "CUSTOMERS", H.CUSTOMERS, p.customer);

    if (p.action === "full_sync") {
      if (p.products) writeTab(ss, "PRODUCTS", H.PRODUCTS, p.products);
      if (p.users) writeTab(ss, "USERS", H.USERS, p.users);
      if (p.customers) writeTab(ss, "CUSTOMERS", H.CUSTOMERS, p.customers);
      if (p.payments) writeTab(ss, "PAYMENTS_LOG", H.PAYMENTS_LOG, p.payments);
      if (p.changeRequests) writeTab(ss, "CHANGE_REQUESTS", H.CHANGE_REQUESTS, p.changeRequests);
      if (p.rawMaterials) writeTab(ss, "RAW_MATERIALS", H.RAW_MATERIALS, p.rawMaterials);
      if (p.assets) writeTab(ss, "ASSETS", H.ASSETS, p.assets);
      if (p.assetRequests) writeTab(ss, "ASSET_REQUESTS", H.ASSET_REQUESTS, p.assetRequests);
      if (p.ledger) {
        var led = p.ledger.filter(function (x) { return String(x.id).indexOf("L-") === 0; });
        var sales = led.filter(function (x) { return x.type === "SALE"; });
        writeTab(ss, "MASTER_LEDGER", H.MASTER_LEDGER, led);
        writeTab(ss, "SALES", H.SALES, sales);
        writeTab(ss, "EXPENSES", H.EXPENSES, led.filter(function (x) { return x.type === "EXPENSE"; }));
        var names = {};
        (p.products || []).forEach(function (pr) { names[pr.name] = 1; });
        sales.forEach(function (s) { names[s.productName] = 1; });
        Object.keys(names).forEach(function (n) {
          writeTab(ss, safeName(n), H.SALES, sales.filter(function (s) { return s.productName === n; }));
        });
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "ok" })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
