// ============================================================
// Google Apps Script - ระบบ Location คลังยา v2
// ============================================================
// โครงสร้าง DRUGS Sheet (12 คอลัมน์):
// A=BARCODE  B=DRUG_CODE  C=DRUG_NAME  D=DOSAGE_FORM
// E=UNIT (หน่วยคลัง เช่น กล่อง/ขวด)  F=LOCATION
// G=MIN_STOCK  H=MAX_STOCK  I=CURRENT_STOCK  J=LAST_UPDATED
// K=ROOM_UNIT  (หน่วยห้องยา เช่น เม็ด/แผง — เว้นว่างได้)
// L=PACK_SIZE  (1 หน่วยคลัง = กี่หน่วยห้องยา — ว่าง/0 = 1)
// M=IMAGE_ID   (File ID รูปยาใน Google Drive โฟลเดอร์ "คลังยา-Images")
//
// ** ยอด MIN / MAX / CURRENT_STOCK เก็บเป็น "หน่วยคลัง" (UNIT) เสมอ **
//    เวลารับ/โอนเป็นหน่วยห้องยา ระบบจะหารด้วย PACK_SIZE ให้อัตโนมัติ
//
// โครงสร้าง TRANSACTIONS Sheet (11 คอลัมน์):
// A=DATETIME B=BARCODE C=DRUG_NAME D=TYPE E=QTY(หน่วยคลัง)
// F=BEFORE G=AFTER H=NOTE I=USER J=INPUT_QTY K=INPUT_UNIT
//
// อัปเกรดจากเวอร์ชันเก่า: รัน setupUnitColumns() และ setupImages() 1 ครั้งใน Apps Script Editor
//
// Sheet เพิ่มใหม่:
// DOSAGE_FORMS : col A = DOSAGE_FORM (หัว), แถว 2 เป็นต้นไป = ข้อมูล
// UNITS        : col A = UNIT (หัว), แถว 2 เป็นต้นไป = ข้อมูล
// USERS        : A=USER_NAME B=EMP_ID C=ROLE(ADMIN/USER) D=ACTIVE E=MUST_CHANGE
//                F=PASSWORD_HASH G=SALT H=LAST_LOGIN
//                (PASSWORD_HASH ว่าง = ใช้รหัสเริ่มต้น 12345678 และต้องเปลี่ยนหลังเข้าระบบ)
//                ติดตั้งครั้งแรก: รัน setupAccounts() 1 ครั้ง
// ============================================================

function doGet(e) {
  var action = e.parameter.action;
  var result;
  try {
    var sess = requireSession(e.parameter.token, action);
    if (sess.error) return jsonOut(sess.error);
    switch (action) {
      case "me":                result = { status: "ok", user: publicUser(sess) }; break;
      case "listUsers":         result = sess.role === "ADMIN" ? listUsers() : denied(); break;
      case "search":            result = searchDrug(e.parameter.barcode); break;
      case "getAll":            result = getAllDrugs(); break;
      case "getLists":          result = getLists(); break;
      case "getTransactions":   result = getTransactions(e.parameter.barcode); break;
      case "getAllTransactions": result = getAllTransactions(); break;
      default: result = { status: "error", message: "Unknown action: " + action };
    }
  } catch (err) {
    result = { status: "error", message: err.toString() };
  }
  return jsonOut(result);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var action = data.action;
  var result;
  try {
    if (action === "login") return jsonOut(login(data));
    var sess = requireSession(data.token, action);
    if (sess.error) return jsonOut(sess.error);
    data.user = sess.name;   // ผู้ดำเนินการ = ผู้ที่ล็อกอินอยู่เสมอ
    switch (action) {
      case "logout":         result = logout(data.token); break;
      case "changePassword": result = changePassword(data, sess); break;
      case "saveUser":       result = sess.role === "ADMIN" ? saveUser(data) : denied(); break;
      case "resetPassword":  result = sess.role === "ADMIN" ? resetPassword(data) : denied(); break;
      case "receive":        result = receiveStock(data); break;
      case "transfer":       result = transferStock(data); break;
      case "updateLocation": result = updateLocation(data); break;
      case "addDrug":        result = addDrug(data); break;
      case "updateMinMax":   result = updateMinMax(data); break;
      case "updateDrug":     result = updateDrug(data); break;
      case "uploadImage":    result = uploadImage(data); break;
      case "removeImage":    result = removeImage(data); break;
      default: result = { status: "error", message: "Unknown action: " + action };
    }
  } catch (err) {
    result = { status: "error", message: err.toString() };
  }
  return jsonOut(result);
}

// ============================================================
// ระบบเข้าใช้งาน (รหัสพนักงาน + รหัสผ่าน)
// ============================================================
var DEFAULT_PASSWORD = "12345678";
var SESSION_SECONDS  = 6 * 60 * 60;   // ไม่ได้ใช้งานเกิน 6 ชม. ต้องเข้าระบบใหม่
var MAX_FAILS        = 5;             // ใส่ผิดเกิน 5 ครั้ง ล็อก 5 นาที

function denied() { return { status: "error", message: "สิทธิ์ไม่เพียงพอ (เฉพาะผู้ดูแลระบบ)" }; }

function hashPassword(pw, salt) {
  var h = salt + "|" + pw;
  for (var i = 0; i < 500; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + "|" + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function usersSheet() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName("USERS"); }

function readAccounts() {
  var vals = usersSheet().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (String(r[0]).trim() === "" && String(r[1]).trim() === "") continue;
    out.push({
      row:         i + 1,
      name:        String(r[0]).trim(),
      emp_id:      String(r[1]).trim(),
      role:        String(r[2] || "USER").trim().toUpperCase() === "ADMIN" ? "ADMIN" : "USER",
      active:      !(r[3] === false || String(r[3]).toUpperCase() === "FALSE"),
      must_change: r[4] === true || String(r[4]).toUpperCase() === "TRUE" || String(r[5]).trim() === "",
      hash:        String(r[5] || "").trim(),
      salt:        String(r[6] || "").trim(),
      last_login:  r[7] ? formatDate(r[7]) : ""
    });
  }
  return out;
}

function findAccount(empId) {
  empId = String(empId || "").trim().toLowerCase();
  if (!empId) return null;
  var list = readAccounts();
  for (var i = 0; i < list.length; i++) if (list[i].emp_id.toLowerCase() === empId) return list[i];
  return null;
}

function checkPassword(acc, pw) {
  if (!acc.hash) return pw === DEFAULT_PASSWORD;
  return hashPassword(pw, acc.salt) === acc.hash;
}

function publicUser(s) { return { name: s.name, emp_id: s.emp_id, role: s.role, must_change: !!s.must_change }; }

function login(data) {
  var empId = String(data.emp_id || "").trim();
  var pw    = String(data.password || "");
  if (!empId || !pw) return { status: "error", message: "กรุณากรอกรหัสพนักงานและรหัสผ่าน" };

  var cache   = CacheService.getScriptCache();
  var failKey = "fail_" + empId.toLowerCase();
  var fails   = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILS) return { status: "error", message: "ใส่รหัสผิดหลายครั้ง กรุณารอ 5 นาทีแล้วลองใหม่" };

  var acc = findAccount(empId);
  if (!acc || !acc.active || !checkPassword(acc, pw)) {
    cache.put(failKey, String(fails + 1), 300);
    return { status: "error", message: "รหัสพนักงานหรือรหัสผ่านไม่ถูกต้อง" };
  }
  cache.remove(failKey);

  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, "");
  var sess  = { name: acc.name, emp_id: acc.emp_id, role: acc.role, must_change: acc.must_change };
  cache.put("sess_" + token, JSON.stringify(sess), SESSION_SECONDS);
  usersSheet().getRange(acc.row, 8).setValue(formatDate(new Date()));
  return { status: "ok", token: token, user: publicUser(sess) };
}

// ตรวจ token ทุกคำขอ (ต่ออายุอัตโนมัติเมื่อมีการใช้งาน)
function requireSession(token, action) {
  if (!token) return { error: { status: "auth", message: "กรุณาเข้าสู่ระบบ" } };
  var cache = CacheService.getScriptCache();
  var raw   = cache.get("sess_" + token);
  if (!raw) return { error: { status: "auth", message: "หมดเวลาการใช้งาน กรุณาเข้าสู่ระบบใหม่" } };
  cache.put("sess_" + token, raw, SESSION_SECONDS);
  var sess = JSON.parse(raw);
  if (sess.must_change && ["me", "changePassword", "logout"].indexOf(action) < 0) {
    return { error: { status: "must_change", message: "กรุณาเปลี่ยนรหัสผ่านก่อนใช้งาน" } };
  }
  sess.token = token;
  return sess;
}

function logout(token) {
  CacheService.getScriptCache().remove("sess_" + token);
  return { status: "ok" };
}

function changePassword(data, sess) {
  var oldPw = String(data.old_password || "");
  var newPw = String(data.new_password || "");
  if (newPw.length < 8)          return { status: "error", message: "รหัสผ่านใหม่ต้องมีอย่างน้อย 8 ตัวอักษร" };
  if (newPw === DEFAULT_PASSWORD) return { status: "error", message: "ห้ามใช้รหัสผ่านเริ่มต้น กรุณาตั้งรหัสใหม่" };
  if (newPw === oldPw)            return { status: "error", message: "รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสเดิม" };

  var acc = findAccount(sess.emp_id);
  if (!acc || !checkPassword(acc, oldPw)) return { status: "error", message: "รหัสผ่านเดิมไม่ถูกต้อง" };

  var salt = Utilities.getUuid();
  usersSheet().getRange(acc.row, 5, 1, 3).setValues([[false, hashPassword(newPw, salt), salt]]); // E,F,G
  sess.must_change = false;
  var token = sess.token; delete sess.token;
  CacheService.getScriptCache().put("sess_" + token, JSON.stringify(sess), SESSION_SECONDS);
  return { status: "ok", message: "เปลี่ยนรหัสผ่านสำเร็จ", user: publicUser(sess) };
}

// ---------- ผู้ดูแลระบบ ----------
function listUsers() {
  return { status: "ok", users: readAccounts().map(function(a) {
    return { name: a.name, emp_id: a.emp_id, role: a.role, active: a.active, must_change: a.must_change, last_login: a.last_login };
  }) };
}

function saveUser(data) {
  var name  = String(data.name || "").trim();
  var empId = String(data.emp_id || "").trim();
  var orig  = String(data.orig_emp_id || "").trim();
  var role  = String(data.role || "USER").toUpperCase() === "ADMIN" ? "ADMIN" : "USER";
  var active = data.active !== false;
  if (!name || !empId) return { status: "error", message: "กรุณากรอกชื่อและรหัสพนักงาน" };

  var list = readAccounts();
  var dup = list.filter(function(a) { return a.emp_id.toLowerCase() === empId.toLowerCase() && a.emp_id.toLowerCase() !== orig.toLowerCase(); });
  if (dup.length) return { status: "error", message: "รหัสพนักงานนี้มีอยู่แล้ว (" + dup[0].name + ")" };

  var sh = usersSheet();
  var target = null;
  if (orig) target = list.filter(function(a) { return a.emp_id.toLowerCase() === orig.toLowerCase(); })[0];
  if (!target && data.orig_name) target = list.filter(function(a) { return !a.emp_id && a.name === String(data.orig_name).trim(); })[0];
  if (target) {
    sh.getRange(target.row, 1, 1, 4).setValues([[name, empId, role, active]]);
  } else {
    sh.appendRow([name, empId, role, active, true, "", "", ""]);
  }
  return { status: "ok", message: "บันทึกผู้ใช้สำเร็จ" };
}

function resetPassword(data) {
  var acc = findAccount(data.emp_id);
  if (!acc) return { status: "error", message: "ไม่พบผู้ใช้" };
  usersSheet().getRange(acc.row, 5, 1, 3).setValues([[true, "", ""]]);
  return { status: "ok", message: "รีเซ็ตรหัสผ่านเป็น " + DEFAULT_PASSWORD + " แล้ว (ต้องเปลี่ยนเมื่อเข้าระบบ)" };
}

// รันครั้งเดียวจาก Apps Script Editor: เพิ่มคอลัมน์บัญชีผู้ใช้ในชีต USERS
function setupAccounts() {
  var sh = usersSheet();
  sh.getRange(1, 1, 1, 8).setValues([["USER_NAME", "EMP_ID", "ROLE", "ACTIVE", "MUST_CHANGE", "PASSWORD_HASH", "SALT", "LAST_LOGIN"]]);
  var last = sh.getLastRow();
  if (last >= 2) {
    var rng = sh.getRange(2, 3, last - 1, 3);
    var v = rng.getValues().map(function(r) {
      return [r[0] || "USER", r[1] === "" ? true : r[1], r[2] === "" ? true : r[2]];
    });
    rng.setValues(v);
  }
  Logger.log("ตั้งค่าบัญชีผู้ใช้สำเร็จ — กรอก EMP_ID ในคอลัมน์ B และตั้ง ROLE = ADMIN ให้ผู้ดูแลระบบ");
}

// ============================================================
// ดึง Lists จาก Sheet ต่างๆ (DOSAGE_FORMS, UNITS, USERS)
// ============================================================
function getLists() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  function readList(sheetName) {
    var s = ss.getSheetByName(sheetName);
    if (!s) return [];
    var vals = s.getDataRange().getValues();
    var out = [];
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][0] !== "") out.push(String(vals[i][0]));
    }
    return out;
  }

  return {
    status: "ok",
    dosageForms: readList("DOSAGE_FORMS"),
    units:       readList("UNITS"),
    users:       readList("USERS")
  };
}

// ============================================================
// ค้นหายาจากบาร์โค้ด
// ============================================================
// แปลงแถวใน DRUGS เป็น object
function rowToDrug(r) {
  var pack = Number(r[11]);
  if (!(pack > 0)) pack = 1;
  var d = {
    barcode:       r[0],
    drug_code:     r[1],
    drug_name:     r[2],
    dosage_form:   r[3],
    unit:          r[4],
    location:      r[5],
    min_stock:     Number(r[6]),
    max_stock:     Number(r[7]),
    current_stock: Number(r[8]),
    last_updated:  r[9],
    room_unit:     String(r[10] || "").trim(),
    pack_size:     pack,
    image_id:      String(r[12] || "").trim()
  };
  d.stock_status = getStockStatus(d.current_stock, d.min_stock, d.max_stock);
  return d;
}

// แปลงจำนวนที่กรอกเป็นหน่วยคลัง (ปัดทศนิยม 4 ตำแหน่ง)
function toStoreQty(drug, qty, qtyUnit) {
  if (qtyUnit === "room" && drug.room_unit && drug.pack_size > 1) {
    return { qty: round4(qty / drug.pack_size), inputUnit: drug.room_unit };
  }
  return { qty: qty, inputUnit: drug.unit };
}

function round4(n) { return Math.round(Number(n) * 10000) / 10000; }

function searchDrug(barcode) {
  if (!barcode) return { status: "error", message: "ไม่มีบาร์โค้ด" };

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DRUGS");
  var data  = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(barcode).trim()) {
      var drug = rowToDrug(data[i]);
      drug.row_index = i + 1;
      return { status: "ok", drug: drug };
    }
  }
  return { status: "notfound", message: "ไม่พบยา (barcode: " + barcode + ")" };
}

// ============================================================
// ดึงยาทั้งหมด
// ============================================================
function getAllDrugs() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DRUGS");
  var data  = sheet.getDataRange().getValues();
  var drugs = [];

  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === "") continue;
    drugs.push(rowToDrug(data[i]));
  }
  return { status: "ok", drugs: drugs };
}

// ============================================================
// รับยาเข้า (USER บังคับ)
// ============================================================
function receiveStock(data) {
  var barcode = String(data.barcode || "").trim();
  var qty     = parseFloat(data.qty);
  var user    = String(data.user || "").trim();

  if (!barcode || !(qty > 0)) return { status: "error", message: "ข้อมูลไม่ครบ (barcode/qty)" };
  if (!user)                   return { status: "error", message: "กรุณาเลือกผู้ดำเนินการ" };

  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return sr;

  var drug        = sr.drug;
  var conv        = toStoreQty(drug, qty, data.qty_unit);
  var beforeStock = drug.current_stock;
  var afterStock  = round4(beforeStock + conv.qty);

  updateDrugStock(drug.row_index, afterStock);
  logTransaction({ barcode, drug_name: drug.drug_name, type: "รับเข้า", qty: conv.qty, before: beforeStock, after: afterStock, note: data.note || "", user, input_qty: qty, input_unit: conv.inputUnit });

  return { status: "ok", message: "รับยาเข้าสำเร็จ", drug_name: drug.drug_name, qty: conv.qty, before_stock: beforeStock, after_stock: afterStock };
}

// ============================================================
// โอนยาออก (USER บังคับ)
// ============================================================
function transferStock(data) {
  var barcode = String(data.barcode || "").trim();
  var qty     = parseFloat(data.qty);
  var user    = String(data.user || "").trim();

  if (!barcode || !(qty > 0)) return { status: "error", message: "ข้อมูลไม่ครบ (barcode/qty)" };
  if (!user)                   return { status: "error", message: "กรุณาเลือกผู้ดำเนินการ" };

  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return sr;

  var drug        = sr.drug;
  var conv        = toStoreQty(drug, qty, data.qty_unit);
  var beforeStock = drug.current_stock;

  if (conv.qty > beforeStock + 0.00001) return { status: "error", message: "จำนวนที่โอน (" + conv.qty + " " + drug.unit + ") มากกว่าคงเหลือ (คงเหลือ: " + beforeStock + " " + drug.unit + ")" };

  var afterStock = Math.max(0, round4(beforeStock - conv.qty));
  updateDrugStock(drug.row_index, afterStock);
  logTransaction({ barcode, drug_name: drug.drug_name, type: "โอนออก", qty: conv.qty, before: beforeStock, after: afterStock, note: data.note || "", user, input_qty: qty, input_unit: conv.inputUnit });

  return { status: "ok", message: "โอนยาออกสำเร็จ", drug_name: drug.drug_name, qty: conv.qty, before_stock: beforeStock, after_stock: afterStock };
}

// ============================================================
// อัปเดตตำแหน่ง
// ============================================================
function updateLocation(data) {
  if (!data.barcode || !data.location) return { status: "error", message: "ข้อมูลไม่ครบ" };
  var sr = searchDrug(data.barcode);
  if (sr.status !== "ok") return sr;

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(sr.drug.row_index, 6).setValue(data.location);       // col F
  sheet.getRange(sr.drug.row_index, 10).setValue(formatDate(new Date())); // col J
  return { status: "ok", message: "อัปเดตตำแหน่งสำเร็จ" };
}

// ============================================================
// เพิ่มยาใหม่
// ============================================================
function addDrug(data) {
  var barcode     = String(data.barcode     || "").trim();
  var drug_code   = String(data.drug_code   || "").trim();
  var drug_name   = String(data.drug_name   || "").trim();
  var dosage_form = String(data.dosage_form || "").trim();
  var unit        = String(data.unit        || "").trim();
  var location    = String(data.location    || "").trim();

  var missing = [];
  if (!barcode)     missing.push("บาร์โค้ด");
  if (!drug_code)   missing.push("รหัสยา");
  if (!drug_name)   missing.push("ชื่อยา");
  if (!dosage_form) missing.push("ลักษณะยา");
  if (!unit)        missing.push("หน่วยคลัง");
  if (!location)    missing.push("ตำแหน่งเก็บ");
  if (missing.length > 0) return { status: "error", message: "กรุณากรอก: " + missing.join(", ") };

  var existing = searchDrug(barcode);
  if (existing.status === "ok") return { status: "error", message: "บาร์โค้ดนี้มีในระบบแล้ว" };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.appendRow([
    barcode, drug_code, drug_name, dosage_form, unit, location,
    parseFloat(data.min_stock)     || 0,
    parseFloat(data.max_stock)     || 0,
    parseFloat(data.current_stock) || 0,
    formatDate(new Date()),
    String(data.room_unit || "").trim(),
    Number(data.pack_size) > 0 ? Number(data.pack_size) : 1
  ]);
  return { status: "ok", message: "เพิ่มยาสำเร็จ" };
}

// ============================================================
// แก้ไขข้อมูลยา (ทุกฟิลด์ ยกเว้น barcode และ current_stock)
// ============================================================
function updateDrug(data) {
  var barcode = String(data.barcode || "").trim();
  if (!barcode) return { status: "error", message: "ไม่มีบาร์โค้ด" };

  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return { status: "error", message: "ไม่พบยาในระบบ" };

  var drug  = sr.drug;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  var row   = drug.row_index;

  sheet.getRange(row, 2).setValue(String(data.drug_code   || drug.drug_code).trim());   // B
  sheet.getRange(row, 3).setValue(String(data.drug_name   || drug.drug_name).trim());   // C
  sheet.getRange(row, 4).setValue(String(data.dosage_form || drug.dosage_form).trim()); // D
  sheet.getRange(row, 5).setValue(String(data.unit        || drug.unit).trim());        // E
  sheet.getRange(row, 6).setValue(String(data.location    || drug.location).trim());    // F
  sheet.getRange(row, 7).setValue(parseFloat(data.min_stock));                            // G
  sheet.getRange(row, 8).setValue(parseFloat(data.max_stock));                            // H
  // I = current_stock ไม่แก้ (ต้องใช้รับเข้า/โอนออกเท่านั้น)
  sheet.getRange(row, 10).setValue(formatDate(new Date()));                             // J
  if (data.room_unit  !== undefined) sheet.getRange(row, 11).setValue(String(data.room_unit || "").trim()); // K
  if (data.pack_size  !== undefined) sheet.getRange(row, 12).setValue(Number(data.pack_size) > 0 ? Number(data.pack_size) : 1); // L

  return { status: "ok", message: "แก้ไขข้อมูลยาสำเร็จ" };
}

// ============================================================
// อัปเดต Min-Max
// ============================================================
function updateMinMax(data) {
  var sr = searchDrug(data.barcode);
  if (sr.status !== "ok") return sr;

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(sr.drug.row_index, 7).setValue(parseFloat(data.min_stock));  // col G
  sheet.getRange(sr.drug.row_index, 8).setValue(parseFloat(data.max_stock));  // col H
  sheet.getRange(sr.drug.row_index, 10).setValue(formatDate(new Date()));    // col J
  return { status: "ok", message: "อัปเดต Min-Max สำเร็จ" };
}

// ============================================================
// ประวัติการเคลื่อนไหว
// ============================================================
function getTransactions(barcode) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("TRANSACTIONS");
  var data  = sheet.getDataRange().getValues();
  var txns  = [];

  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === "") continue;
    if (barcode && String(data[i][1]).trim() !== String(barcode).trim()) continue;
    txns.push({
      datetime:     data[i][0],
      barcode:      data[i][1],
      drug_name:    data[i][2],
      type:         data[i][3],
      qty:          data[i][4],
      before_stock: data[i][5],
      after_stock:  data[i][6],
      note:         data[i][7],
      user:         data[i][8],
      input_qty:    data[i][9]  !== undefined ? data[i][9]  : "",
      input_unit:   data[i][10] !== undefined ? data[i][10] : ""
    });
    if (txns.length >= 100) break;
  }
  return { status: "ok", transactions: txns };
}

function getAllTransactions() { return getTransactions(null); }

// ============================================================
// ตั้งค่า Dropdown ใน Google Sheets (รันครั้งเดียวจาก Apps Script)
// วิธีใช้: ใน Apps Script Editor คลิก Run > setupSheetValidation
// ============================================================
function setupSheetValidation() {
  var ss         = SpreadsheetApp.getActiveSpreadsheet();
  var drugsSheet = ss.getSheetByName("DRUGS");
  var txnSheet   = ss.getSheetByName("TRANSACTIONS");
  var dfSheet    = ss.getSheetByName("DOSAGE_FORMS");
  var unitSheet  = ss.getSheetByName("UNITS");
  var userSheet  = ss.getSheetByName("USERS");
  var rows       = 500;

  if (dfSheet) {
    var dfRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(dfSheet.getRange("A2:A200"), true)
      .setAllowInvalid(true).build();
    drugsSheet.getRange(2, 4, rows).setDataValidation(dfRule); // col D
  }
  if (unitSheet) {
    var unitRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(unitSheet.getRange("A2:A200"), true)
      .setAllowInvalid(true).build();
    drugsSheet.getRange(2, 5, rows).setDataValidation(unitRule); // col E
    drugsSheet.getRange(2, 11, rows).setDataValidation(unitRule); // col K (หน่วยห้องยา)
  }
  if (userSheet) {
    var userRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(userSheet.getRange("A2:A200"), true)
      .setAllowInvalid(true).build();
    txnSheet.getRange(2, 9, 2000).setDataValidation(userRule); // col I
  }
  Logger.log("ตั้งค่า Dropdown ใน Sheet สำเร็จ!");
}

// ============================================================
// รูปยา — เก็บไฟล์ใน Google Drive โฟลเดอร์ "คลังยา-Images" (แชร์แบบดูได้ทุกคนที่มีลิงก์)
// ============================================================
function getImageFolder() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("IMAGE_FOLDER_ID");
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  var folder = DriveApp.createFolder("คลังยา-Images");
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  props.setProperty("IMAGE_FOLDER_ID", folder.getId());
  return folder;
}

function uploadImage(data) {
  var barcode = String(data.barcode || "").trim();
  if (!barcode || !data.image) return { status: "error", message: "ข้อมูลไม่ครบ (barcode/image)" };
  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return sr;

  var b64  = String(data.image).replace(/^data:[^,]+,/, "");
  var mime = data.mime || "image/jpeg";
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, barcode + "_" + Date.now() + ".jpg");
  var file = getImageFolder().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  // ย้ายรูปเก่าลงถังขยะ
  if (sr.drug.image_id) {
    try { DriveApp.getFileById(sr.drug.image_id).setTrashed(true); } catch (e) {}
  }
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(sr.drug.row_index, 13).setValue(file.getId());          // col M
  sheet.getRange(sr.drug.row_index, 10).setValue(formatDate(new Date())); // col J
  return { status: "ok", message: "บันทึกรูปสำเร็จ", image_id: file.getId() };
}

function removeImage(data) {
  var sr = searchDrug(data.barcode);
  if (sr.status !== "ok") return sr;
  if (sr.drug.image_id) {
    try { DriveApp.getFileById(sr.drug.image_id).setTrashed(true); } catch (e) {}
  }
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(sr.drug.row_index, 13).setValue("");
  return { status: "ok", message: "ลบรูปสำเร็จ" };
}

// รันครั้งเดียวจาก Apps Script Editor: ใส่หัวคอลัมน์ M และสร้างโฟลเดอร์รูป (จะขออนุญาตใช้ Drive)
function setupImages() {
  var drugs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  drugs.getRange(1, 13).setValue("IMAGE_ID");
  var folder = getImageFolder();
  Logger.log("พร้อมใช้รูปยา — โฟลเดอร์: " + folder.getUrl());
}

// ============================================================
// อัปเกรด Sheet เพิ่มคอลัมน์หน่วยห้องยา (รันครั้งเดียวจาก Apps Script)
// วิธีใช้: ใน Apps Script Editor เลือก setupUnitColumns แล้วกด Run
// - DRUGS: K1=ROOM_UNIT, L1=PACK_SIZE (แถวที่ว่างใส่ PACK_SIZE = 1)
// - TRANSACTIONS: J1=INPUT_QTY, K1=INPUT_UNIT
// ============================================================
function setupUnitColumns() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var drugs = ss.getSheetByName("DRUGS");
  drugs.getRange(1, 11, 1, 2).setValues([["ROOM_UNIT", "PACK_SIZE"]]);
  var last = drugs.getLastRow();
  if (last >= 2) {
    var rng = drugs.getRange(2, 12, last - 1, 1);
    var vals = rng.getValues().map(function(r) { return [Number(r[0]) > 0 ? r[0] : 1]; });
    rng.setValues(vals);
  }
  var txn = ss.getSheetByName("TRANSACTIONS");
  if (txn) txn.getRange(1, 10, 1, 2).setValues([["INPUT_QTY", "INPUT_UNIT"]]);
  Logger.log("เพิ่มคอลัมน์หน่วยห้องยาสำเร็จ!");
}

// ============================================================
// Helper Functions
// ============================================================
function updateDrugStock(rowIndex, newStock) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(rowIndex, 9).setValue(newStock);               // col I
  sheet.getRange(rowIndex, 10).setValue(formatDate(new Date())); // col J
}

function logTransaction(t) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("TRANSACTIONS");
  sheet.appendRow([formatDate(new Date()), t.barcode, t.drug_name, t.type, t.qty, t.before, t.after, t.note, t.user,
                   t.input_qty !== undefined ? t.input_qty : t.qty, t.input_unit || ""]);
}

function getStockStatus(current, min, max) {
  current = Number(current); min = Number(min); max = Number(max);
  if (current <= 0)   return "หมด";
  if (current <= min) return "ต่ำกว่า Min";
  if (current > max)  return "เกิน Max";
  return "ปกติ";
}

function formatDate(date) {
  return Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
}
