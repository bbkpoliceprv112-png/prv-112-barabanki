/************************************************************************
 *  PRV 112 रात्रि चेकिंग एवं ड्यूटी रोस्टर (सरल संस्करण) — Google Apps Script Backend
 *  जनपद बाराबंकी पुलिस | ज़ीरो-लागत (Google Sheet = डेटाबेस, Drive = फोटो)
 *  लॉगिन: कंट्रोल रूम + 112 प्रभारी (users) · PRV कर्मी (staff, पहली लॉगिन पर फ़ोन-लॉक)
 *  चेकिंग = PRV कर्मी द्वारा रात में व्यक्ति/वाहन की चेकिंग — व्यक्ति के साथ लाइव फोटो + GPS
 *
 *  सेटअप (एक बार):
 *   1. नई Google Sheet बनाएँ (नाम: PRV 112 Night Checking Barabanki) → Extensions → Apps Script
 *   2. यह पूरा कोड पेस्ट करें (Save)
 *   3. function सूची से  setup  चुनकर Run करें → अनुमति (Authorize) दें
 *   4. Deploy → New deployment → Web app → Execute as: Me, Access: Anyone → /exec URL कॉपी करें
 *   5. PWA → लॉगिन स्क्रीन → "बैकएंड सेटअप" → वही URL पेस्ट करें
 *
 *  कोड बदलने के बाद: Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy
 ************************************************************************/

const TOKEN = "";                                    // वैकल्पिक गुप्त टोकन (खाली = बंद)
const PHOTO_FOLDER = "PRV 112 Night Checking Photos"; // Drive फ़ोल्डर
const PHOTO_TTL_DAYS = 60;                            // इतने दिन बाद फोटो स्वतः हटेगी
const MAX_PHOTOS = 3;
const TABS = ["config", "users", "staff", "prvs", "roster", "checkins"];
const DATE_TABS = { roster: true, checkins: true };   // इनमें कॉलम C = तिथि (तिथि-सीमा से तेज़ खोज)

const RESULT_NAME = { ok: "सामान्य — छोड़ा गया", susp: "संदिग्ध — पूछताछ", chal: "चालान / MV Act कार्यवाही", thana: "थाने लाया गया / हिरासत", other: "अन्य" };
const ROLE_NAME = { commander: "कमांडर", driver: "चालक", constable: "आरक्षी/गनर" };
const HEAD = {
  checkins: ["id", "data", "तिथि", "शिफ्ट", "समय", "व्यक्ति का नाम", "पिता/पति", "आयु", "लिंग", "मोबाइल", "पता", "पहचान पत्र", "साथ में अन्य",
             "वाहन", "कहाँ से → कहाँ", "उद्देश्य", "चेकिंग स्थान", "परिणाम", "रिमार्क", "चेकिंगकर्ता", "चेकिंगकर्ता PNO", "चेकिंगकर्ता मोबाइल",
             "PRV", "थाना", "PRV पर साथी", "रोस्टर से बाहर", "GPS", "नक्शा", "फोटो लिंक", "डिवाइस"],
  roster:   ["id", "data", "तिथि", "शिफ्ट", "PRV", "थाना", "बेस/बीट", "शुरू", "समाप्त", "कमांडर", "चालक", "आरक्षी/गनर", "भरने वाला"],
  prvs:     ["id", "data", "PRV", "थाना", "बेस/बीट", "सक्रिय", "अलग शिफ्ट समय"],
  staff:    ["id", "data", "PNO", "नाम", "पद", "मोबाइल", "थाना", "सक्रिय", "फ़ोन-लॉक"],
  users:    ["id", "data", "PNO", "नाम", "पद", "भूमिका", "थाना", "सक्रिय"]
};
function headFor(name) { return HEAD[name] || ["id", "data"]; }

/** एक बार चलाएँ — टैब बनाता है + रोज़ाना फोटो-सफ़ाई trigger लगाता है */
function setup() {
  TABS.forEach(function (t) { sheetFor(t); });
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === "purgePhotos") ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger("purgePhotos").timeBased().everyDays(1).atHour(5).create();
  photoFolder();
  return "setup done — tabs ready + daily photo purge (" + PHOTO_TTL_DAYS + " days)";
}

function sheetFor(name) {
  if (TABS.indexOf(name) === -1) throw new Error("unknown store: " + name);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    const h = headFor(name);
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight("bold");
    sh.setFrozenRows(1);
    if (h.length > 2) {
      sh.hideColumns(2);                                   // JSON कॉलम छिपा
      sh.getRange(2, 3, sh.getMaxRows() - 1, h.length - 2).setNumberFormat("@"); // तिथि/समय टेक्स्ट ही रहें
    }
  }
  return sh;
}

/* ---------- Drive photo helpers ---------- */
function photoFolder() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}
function savePhoto(dataUrl, name) {
  const m = String(dataUrl).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) return null;
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + ".jpg");
  return "drive:" + photoFolder().createFile(blob).getId();
}
function storePhotos(obj) {
  if (!obj || !Array.isArray(obj.photos)) return obj;
  const out = [];
  obj.photos.slice(0, MAX_PHOTOS).forEach(function (p, i) {
    if (typeof p === "string" && p.indexOf("data:image") === 0) {
      const lbl = (obj.prv || "PRV") + "_" + (obj.date || "") + "_" + (obj.time || "") + "_" + (obj.by || "") + "_" + obj.id + "_" + (i + 1);
      const ref = savePhoto(p, lbl.replace(/[^\w\-]+/g, "_"));
      if (ref) out.push(ref);
    } else if (typeof p === "string" && p) out.push(p);
  });
  obj.photos = out;
  if (!obj.photoTs) obj.photoTs = obj.created || Date.now();
  return obj;
}

/* ---------- पढ़ने योग्य कॉलम ---------- */
function shiftName(k) {
  try {
    const c = listAll("config").filter(function (x) { return x.id === "config"; })[0];
    const s = c && c.shifts ? c.shifts.filter(function (x) { return x.k === k; })[0] : null;
    if (s) return s.n;
  } catch (e) {}
  return k === "night" ? "रात्रि" : k === "day" ? "दिवस" : (k || "");
}
let _shCache = null;
function shN(k) { if (!_shCache) _shCache = {}; if (!(k in _shCache)) _shCache[k] = shiftName(k); return _shCache[k]; }
function staffTxt(list, onlyAbsent) {
  return (list || []).filter(function (x) { return x && x.name && (!onlyAbsent || x.present === false); })
    .map(function (x) { return (ROLE_NAME[x.role] || x.role || "") + ": " + x.name + (x.pno ? " (" + x.pno + ")" : ""); }).join("\n");
}
function one(list, role) {
  const x = (list || []).filter(function (s) { return s.role === role; })[0];
  return x ? x.name + (x.pno ? " (" + x.pno + ")" : "") : "";
}
function flatCols(store, o) {
  if (store === "checkins") {
    const p = o.person || {}, v = o.vehicle || {}, k = o.checker || {};
    const links = (o.photos || []).map(function (r, i) {
      const lb = (o.photoLabels || [])[i] || ("फोटो " + (i + 1));
      return r.indexOf("drive:") === 0 ? lb + ": https://drive.google.com/file/d/" + r.slice(6) + "/view" : r === "expired" ? lb + ": हटाई गई (60 दिन)" : "";
    }).join("\n");
    return [o.date || "", shN(o.sh), o.time || "", p.name || "", p.father || "", p.age || "", p.gender || "", p.mobile || "", p.address || "",
      [p.idType, p.idNo].filter(function (x) { return x; }).join(" — "), o.others || "", [v.type, v.no].filter(function (x) { return x; }).join(" — "), [v.from, v.to].filter(function (x) { return x; }).join(" → "), v.purpose || "",
      o.place || "", RESULT_NAME[o.result] || o.result || "", o.remark || "", k.name || o.byName || "", k.pno || o.by || "", k.mobile || "",
      o.prv || "", o.thana || "", staffTxt(o.crew).replace(/\n/g, " · "), o.offRoster ? "हाँ" : "",
      o.lat != null ? o.lat + "," + o.lng + " (±" + (o.acc || 0) + "m)" + (o.manual ? " हाथ से" : "") : "",
      o.lat != null ? "https://www.google.com/maps?q=" + o.lat + "," + o.lng : "", links, o.device || ""];
  }
  if (store === "roster") return [o.date || "", shN(o.sh), o.prv || "", o.thana || "", o.base || "", o.start || "", o.end || "",
    one(o.staff, "commander"), one(o.staff, "driver"), one(o.staff, "constable"), (o.byName || "") + " (" + (o.by || "") + ")"];
  if (store === "prvs") {
    const t = o.times || {};
    const tt = Object.keys(t).map(function (k) { return shN(k) + " " + t[k].start + "-" + t[k].end; }).join(", ");
    return [o.prv || "", o.thana || "", o.base || "", o.active === false ? "नहीं" : "हाँ", tt];
  }
  if (store === "staff") return [o.pno || "", o.name || "", o.rank || "", o.mobile || "", o.thana || "", o.active === false ? "नहीं" : "हाँ", o.device ? "हाँ" : ""];
  if (store === "users") return [o.pno || "", o.name || "", o.rank || "", o.role === "control" ? "कंट्रोल रूम" : "112 प्रभारी", o.thana || "पूरा जनपद", o.active ? "हाँ" : "नहीं"];
  return [];
}
function rowFor(store, obj) {
  const row = [obj.id, JSON.stringify(obj)].concat(flatCols(store, obj));
  const n = headFor(store).length;
  while (row.length < n) row.push("");
  return row.slice(0, Math.max(n, 2));
}

/* ---------- data access ---------- */
function normD(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone() || "Asia/Kolkata", "yyyy-MM-dd");
  return String(v || "").slice(0, 10);
}
function listAll(store, from, to) {
  const sh = sheetFor(store), last = sh.getLastRow();
  if (last < 2) return [];
  const useD = DATE_TABS[store] && (from || to);
  const vals = sh.getRange(2, 1, last - 1, useD ? 3 : 2).getValues(), out = [];
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][0] === "" || vals[i][0] == null) continue;
    if (useD) {
      const d = normD(vals[i][2]);
      if (from && d < from) continue;
      if (to && d > to) continue;
    }
    try { out.push(JSON.parse(vals[i][1])); } catch (e) {}
  }
  return out;
}
function writeRows(store, objs) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = sheetFor(store), last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
    const idx = {}; ids.forEach(function (id, i) { idx[id] = i + 2; });
    const append = [];
    objs.forEach(function (o) {
      const row = rowFor(store, o);
      if (idx[o.id] > 0) sh.getRange(idx[o.id], 1, 1, row.length).setValues([row]);
      else if (idx[o.id] === -1) { for (let j = 0; j < append.length; j++) if (append[j][0] === o.id) append[j] = row; }
      else { append.push(row); idx[o.id] = -1; }
    });
    if (append.length) sh.getRange(sh.getLastRow() + 1, 1, append.length, append[0].length).setValues(append);
    return objs;
  } finally { lock.releaseLock(); }
}
function putRec(store, obj) {
  if (!obj || !obj.id) throw new Error("id आवश्यक");
  if (store === "checkins") storePhotos(obj);           // Drive सेव lock के बाहर
  writeRows(store, [obj]);
  return obj;
}
function putMany(store, objs) {
  objs = (objs || []).filter(function (o) { return o && o.id; });
  if (store === "checkins") objs.forEach(storePhotos);
  writeRows(store, objs);
  return objs.length;
}
function delMany(store, idList) {
  const want = {}; (idList || []).forEach(function (id) { want[id] = true; });
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = sheetFor(store), last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    let n = 0;
    for (let i = ids.length - 1; i >= 0; i--) if (want[ids[i][0]]) { sh.deleteRow(i + 2); n++; }
    return n;
  } finally { lock.releaseLock(); }
}
function getPhoto(id) {
  const b = DriveApp.getFileById(id).getBlob();
  return "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes());
}

/* ---------- 60-दिन फोटो auto-delete (रोज़ाना trigger + manual) ---------- */
function purgePhotos() {
  const cutoff = Date.now() - PHOTO_TTL_DAYS * 24 * 3600 * 1000;
  let n = 0;
  const changed = [];
  listAll("checkins").forEach(function (c) {
    if (!Array.isArray(c.photos) || (c.photoTs || c.created || c.ts || 0) >= cutoff) return;
    let hit = false;
    c.photos = c.photos.map(function (p) {
      if (typeof p === "string" && p.indexOf("drive:") === 0) {
        try { DriveApp.getFileById(p.slice(6)).setTrashed(true); } catch (e) {}
        hit = true; n++; return "expired";
      }
      return p;
    });
    if (hit) changed.push(c);
  });
  if (changed.length) writeRows("checkins", changed);
  const files = photoFolder().getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getDateCreated().getTime() < cutoff) { try { f.setTrashed(true); } catch (e) {} }
  }
  return PHOTO_TTL_DAYS + " दिन से पुरानी फोटो हटाई गईं: " + n;
}

/* ---------- web endpoints ---------- */
function doGet(e) { return json({ ok: true, msg: "PRV 112 Night Checking (simple) backend live — Barabanki Police", time: new Date().toISOString() }); }
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (TOKEN && req.token !== TOKEN) return json({ error: "unauthorized" });
    switch (req.action) {
      case "ping":    return json({ data: { ok: true, app: "prv112-simple" } });
      case "list":    return json({ data: listAll(req.store, req.from, req.to) });
      case "put":     return json({ data: putRec(req.store, req.obj) });
      case "bulkPut": return json({ data: putMany(req.store, req.objs) });
      case "del":     return json({ data: delMany(req.store, [req.id]) });
      case "bulkDel": return json({ data: delMany(req.store, req.ids) });
      case "photo":   return json({ data: { dataUrl: getPhoto(req.id) } });
      case "purge":   return json({ data: purgePhotos() });
      default:        return json({ error: "unknown action: " + req.action });
    }
  } catch (err) { return json({ error: String(err) }); }
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
