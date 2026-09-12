// ============================================================
// Google Apps Script - ระบบ Location คลังยา v2
// ============================================================
// โครงสร้าง DRUGS Sheet (10 คอลัมน์):
// A=BARCODE  B=DRUG_CODE  C=DRUG_NAME  D=DOSAGE_FORM
// E=UNIT  F=LOCATION  G=MIN_STOCK  H=MAX_STOCK
// I=CURRENT_STOCK  J=LAST_UPDATED
//
// Sheet เพิ่มใหม่:
// DOSAGE_FORMS : col A = DOSAGE_FORM (หัว), แถว 2 เป็นต้นไป = ข้อมูล
// UNITS        : col A = UNIT (หัว), แถว 2 เป็นต้นไป = ข้อมูล
// USERS        : col A = USER_NAME (หัว), แถว 2 เป็นต้นไป = ข้อมูล
// ============================================================

function doGet(e) {
  var action = e.parameter.action;
  var result;
  try {
    switch (action) {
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
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var action = data.action;
  var result;
  try {
    switch (action) {
      case "receive":        result = receiveStock(data); break;
      case "transfer":       result = transferStock(data); break;
      case "updateLocation": result = updateLocation(data); break;
      case "addDrug":        result = addDrug(data); break;
      case "updateMinMax":   result = updateMinMax(data); break;
      case "updateDrug":     result = updateDrug(data); break;
      default: result = { status: "error", message: "Unknown action: " + action };
    }
  } catch (err) {
    result = { status: "error", message: err.toString() };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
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
function searchDrug(barcode) {
  if (!barcode) return { status: "error", message: "ไม่มีบาร์โค้ด" };

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DRUGS");
  var data  = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(barcode).trim()) {
      var drug = {
        barcode:       data[i][0],
        drug_code:     data[i][1],
        drug_name:     data[i][2],
        dosage_form:   data[i][3],
        unit:          data[i][4],
        location:      data[i][5],
        min_stock:     Number(data[i][6]),
        max_stock:     Number(data[i][7]),
        current_stock: Number(data[i][8]),
        last_updated:  data[i][9],
        row_index:     i + 1
      };
      drug.stock_status = getStockStatus(drug.current_stock, drug.min_stock, drug.max_stock);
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
    drugs.push({
      barcode:       data[i][0],
      drug_code:     data[i][1],
      drug_name:     data[i][2],
      dosage_form:   data[i][3],
      unit:          data[i][4],
      location:      data[i][5],
      min_stock:     Number(data[i][6]),
      max_stock:     Number(data[i][7]),
      current_stock: Number(data[i][8]),
      last_updated:  data[i][9],
      stock_status:  getStockStatus(data[i][8], data[i][6], data[i][7])
    });
  }
  return { status: "ok", drugs: drugs };
}

// ============================================================
// รับยาเข้า (USER บังคับ)
// ============================================================
function receiveStock(data) {
  var barcode = String(data.barcode || "").trim();
  var qty     = parseInt(data.qty);
  var user    = String(data.user || "").trim();

  if (!barcode || !(qty > 0)) return { status: "error", message: "ข้อมูลไม่ครบ (barcode/qty)" };
  if (!user)                   return { status: "error", message: "กรุณาเลือกผู้ดำเนินการ" };

  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return sr;

  var drug        = sr.drug;
  var beforeStock = drug.current_stock;
  var afterStock  = beforeStock + qty;

  updateDrugStock(drug.row_index, afterStock);
  logTransaction({ barcode, drug_name: drug.drug_name, type: "รับเข้า", qty, before: beforeStock, after: afterStock, note: data.note || "", user });

  return { status: "ok", message: "รับยาเข้าสำเร็จ", drug_name: drug.drug_name, before_stock: beforeStock, after_stock: afterStock };
}

// ============================================================
// โอนยาออก (USER บังคับ)
// ============================================================
function transferStock(data) {
  var barcode = String(data.barcode || "").trim();
  var qty     = parseInt(data.qty);
  var user    = String(data.user || "").trim();

  if (!barcode || !(qty > 0)) return { status: "error", message: "ข้อมูลไม่ครบ (barcode/qty)" };
  if (!user)                   return { status: "error", message: "กรุณาเลือกผู้ดำเนินการ" };

  var sr = searchDrug(barcode);
  if (sr.status !== "ok") return sr;

  var drug        = sr.drug;
  var beforeStock = drug.current_stock;

  if (qty > beforeStock) return { status: "error", message: "จำนวนที่โอนมากกว่าคงเหลือ (คงเหลือ: " + beforeStock + ")" };

  var afterStock = beforeStock - qty;
  updateDrugStock(drug.row_index, afterStock);
  logTransaction({ barcode, drug_name: drug.drug_name, type: "โอนออก", qty, before: beforeStock, after: afterStock, note: data.note || "", user });

  return { status: "ok", message: "โอนยาออกสำเร็จ", drug_name: drug.drug_name, before_stock: beforeStock, after_stock: afterStock };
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
  if (!unit)        missing.push("หน่วยนับ");
  if (!location)    missing.push("ตำแหน่งเก็บ");
  if (missing.length > 0) return { status: "error", message: "กรุณากรอก: " + missing.join(", ") };

  var existing = searchDrug(barcode);
  if (existing.status === "ok") return { status: "error", message: "บาร์โค้ดนี้มีในระบบแล้ว" };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.appendRow([
    barcode, drug_code, drug_name, dosage_form, unit, location,
    parseInt(data.min_stock)     || 0,
    parseInt(data.max_stock)     || 0,
    parseInt(data.current_stock) || 0,
    formatDate(new Date())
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
  sheet.getRange(row, 7).setValue(parseInt(data.min_stock));                            // G
  sheet.getRange(row, 8).setValue(parseInt(data.max_stock));                            // H
  // I = current_stock ไม่แก้ (ต้องใช้รับเข้า/โอนออกเท่านั้น)
  sheet.getRange(row, 10).setValue(formatDate(new Date()));                             // J

  return { status: "ok", message: "แก้ไขข้อมูลยาสำเร็จ" };
}

// ============================================================
// อัปเดต Min-Max
// ============================================================
function updateMinMax(data) {
  var sr = searchDrug(data.barcode);
  if (sr.status !== "ok") return sr;

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(sr.drug.row_index, 7).setValue(parseInt(data.min_stock));  // col G
  sheet.getRange(sr.drug.row_index, 8).setValue(parseInt(data.max_stock));  // col H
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
      user:         data[i][8]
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
// Helper Functions
// ============================================================
function updateDrugStock(rowIndex, newStock) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DRUGS");
  sheet.getRange(rowIndex, 9).setValue(newStock);               // col I
  sheet.getRange(rowIndex, 10).setValue(formatDate(new Date())); // col J
}

function logTransaction(t) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("TRANSACTIONS");
  sheet.appendRow([formatDate(new Date()), t.barcode, t.drug_name, t.type, t.qty, t.before, t.after, t.note, t.user]);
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
