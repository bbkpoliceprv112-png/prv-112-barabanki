/************************************************************************
 *  112 PRV निगरानी ऐप — Google Apps Script Backend
 *  जनपद बाराबंकी पुलिस | ज़ीरो-लागत (Google Sheet = डेटाबेस, Drive = फोटो)
 *
 *  सेटअप (एक बार):
 *   1. एक नई Google Sheet बनाएँ (नाम: "PRV 112 Data") → Extensions → Apps Script
 *   2. यह पूरा कोड पेस्ट करें (Save)
 *   3. function सूची से  setup  चुनकर Run करें → अनुमति (Authorize) दें
 *   4. Deploy → New deployment → Web app → Execute as: Me, Access: Anyone
 *      → /exec URL कॉपी करें
 *   5. ऐप → लॉगिन → "बैकएंड सेटअप" → वही URL पेस्ट करें
 *
 *  फोटो: Drive फ़ोल्डर "PRV112 Photos" में सेव (एक चेक-इन की एक से अधिक फोटो),
 *        60 दिन बाद रोज़ाना trigger से स्वतः Trash।
 *  कोड बदलने के बाद: Deploy → Manage deployments → ✏️ Edit → Version: New → Deploy
 ************************************************************************/

const TOKEN = "";                        // वैकल्पिक गुप्त टोकन (खाली = बंद)
const PHOTO_FOLDER = "PRV112 Photos";    // Drive फ़ोल्डर जहाँ फोटो रहेंगी
const PHOTO_TTL_DAYS = 60;               // इतने दिन बाद फोटो स्वतः हट जाएगी
const TABS = ["config", "users", "points", "checkins", "duty", "archive"];

/** एक बार चलाएँ — टैब बनाता है + रोज़ाना फोटो-सफ़ाई trigger लगाता है */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  TABS.forEach(function (t) {
    let sh = ss.getSheetByName(t);
    if (!sh) sh = ss.insertSheet(t);
    if (sh.getLastRow() === 0) sh.appendRow(["id", "data"]);
  });
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === "purgePhotos") ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger("purgePhotos").timeBased().everyDays(1).atHour(5).create();
  return "setup done — tabs ready + daily photo purge (" + PHOTO_TTL_DAYS + "d) scheduled";
}

function sheetFor(name) {
  if (TABS.indexOf(name) === -1) throw new Error("unknown store: " + name);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(["id", "data"]); }
  return sh;
}

/* ---------- Drive photo helpers ---------- */
function photoFolder() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}
function savePhoto(dataUrl, id) {
  const m = String(dataUrl).match(/^data:(image\/\w+);base64,(.+)$/);
  if (!m) return dataUrl;
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + ".jpg");
  const f = photoFolder().createFile(blob);
  return "drive:" + f.getId();
}

/* ---------- data access ---------- */
function listAll(store) {
  const sh = sheetFor(store), last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, 2).getValues(), out = [];
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][0] === "" || vals[i][0] == null) continue;
    try { out.push(JSON.parse(vals[i][1])); } catch (e) {}
  }
  return out;
}
function putRec(store, obj) {
  // एक से अधिक फोटो (base64 सूची) आएँ तो हर एक Drive में सेव कर, सिर्फ़ संदर्भ Sheet में रखो
  if (obj && Array.isArray(obj.photos) && obj.photos.length) {
    let any = false;
    obj.photos = obj.photos.map(function (p, i) {
      if (typeof p === "string" && p.indexOf("data:image") === 0) { any = true; return savePhoto(p, obj.id + "_" + (i + 1)); }
      return p;
    });
    if (any && !obj.photoTs) obj.photoTs = obj.ts || Date.now();
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheetFor(store), last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === obj.id) { sh.getRange(i + 2, 2).setValue(JSON.stringify(obj)); return { id: obj.id, photos: obj.photos || [] }; }
    }
    sh.appendRow([obj.id, JSON.stringify(obj)]);
    return { id: obj.id, photos: obj.photos || [] };
  } finally { lock.releaseLock(); }
}
function delRec(store, id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheetFor(store), last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) sh.deleteRow(i + 2);
    return true;
  } finally { lock.releaseLock(); }
}
function getPhoto(id) {
  const f = DriveApp.getFileById(id), b = f.getBlob();
  return "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes());
}

/* ---------- 60-दिन फोटो auto-delete (रोज़ाना trigger + manual) ---------- */
function purgePhotos() {
  const cutoff = Date.now() - PHOTO_TTL_DAYS * 24 * 3600 * 1000;
  let n = 0;
  ["checkins", "archive"].forEach(function (store) {
    listAll(store).forEach(function (c) {
      const ph = Array.isArray(c.photos) ? c.photos : [];
      const hasDrive = ph.some(function (p) { return String(p).indexOf("drive:") === 0; });
      if (hasDrive && (c.photoTs || c.ts || 0) < cutoff) {
        ph.forEach(function (p) {
          if (String(p).indexOf("drive:") === 0) { try { DriveApp.getFileById(String(p).slice(6)).setTrashed(true); } catch (e) {} }
        });
        c.photos = ["expired"]; putRec(store, c); n++;
      }
    });
  });
  // अनाथ (orphan) फ़ाइलें भी हटाओ
  const files = photoFolder().getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getDateCreated().getTime() < cutoff) { try { f.setTrashed(true); } catch (e) {} }
  }
  return "purged photos older than " + PHOTO_TTL_DAYS + " days: " + n;
}

/* ---------- 15-दिन पुराने checkins → archive (वैकल्पिक) ---------- */
function autoArchive() {
  const cutoff = Date.now() - 15 * 24 * 3600 * 1000;
  const rows = listAll("checkins").filter(function (c) { return c.ts < cutoff; });
  rows.forEach(function (c) { putRec("archive", c); delRec("checkins", c.id); });
  return "archived: " + rows.length;
}

/* ---------- web endpoints ---------- */
function doGet(e) { return json({ ok: true, msg: "PRV 112 backend live", time: new Date().toISOString() }); }
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || "{}");
    if (TOKEN && req.token !== TOKEN) return json({ error: "unauthorized" });
    switch (req.action) {
      case "ping":    return json({ data: { ok: true } });
      case "list":    return json({ data: listAll(req.store) });
      case "put":     return json({ data: putRec(req.store, req.obj) });
      case "del":     delRec(req.store, req.id); return json({ data: true });
      case "photo":   return json({ data: { dataUrl: getPhoto(req.id) } });
      case "archive": return json({ data: autoArchive() });
      case "purge":   return json({ data: purgePhotos() });
      default:        return json({ error: "unknown action: " + req.action });
    }
  } catch (err) { return json({ error: String(err) }); }
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
