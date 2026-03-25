// ============================================================
//  ร้าน อ๊อด อิเลคทรอนิกส์ — Code.gs
// ============================================================

var SPREADSHEET_ID = "1_yn-V__-90gWnCvchwDC5gH1I8wA9AnKVD5U1sQwuQM";
var SHEET_NAME     = "Data";
var HEADERS = ["ID","วันที่","ประเภท","หมวดหมู่","จำนวนเงิน","วิธีชำระ","สาขา","เบอร์โทร","หมายเหตุ","ผู้บันทึก"];

// ── 🔑 รหัสผู้บันทึก (เก็บในฝั่ง Server — ปลอดภัย) ────────
// แก้ไขรหัสและชื่อได้ที่นี่เท่านั้น ไม่มีในหน้าเว็บ
var PIN_MAP = {
  "5350": "จ๊อบ",
  "1602": "เอ็ม",
  "0001": "เจ้าของ"
  // เพิ่ม PIN ได้: "รหัส4หลัก": "ชื่อ"
};

// ── ตรวจ PIN จาก Web App ──────────────────────────────────
// คืนค่า { valid: true, name: "ชื่อ" } หรือ { valid: false }
function verifyPin(pin) {
  if (!pin) return { valid: false };
  var name = PIN_MAP[pin.toString().trim()];
  if (name) return { valid: true, name: name };
  return { valid: false };
}

// ── เปิด Spreadsheet ──────────────────────────────────────
function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ── หา Sheet "Data" — ถ้าไม่มีให้สร้างใหม่ ───────────────
function getSheet() {
  var ss = getSpreadsheet();
  var ws = null;

  // วนหาทุก Sheet
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getName() === SHEET_NAME) {
      ws = all[i];
      break;
    }
  }

  // ถ้าไม่เจอเลย — สร้าง Sheet ใหม่ชื่อ Data
  if (ws === null) {
    ws = ss.insertSheet(SHEET_NAME);
    if (ws === null || ws === undefined) {
      // fallback: เปลี่ยนชื่อ Sheet แรก
      ws = ss.getSheets()[0];
      ws.setName(SHEET_NAME);
    }
    setupSheetHeader(ws);
    Logger.log("สร้าง Sheet Data สำเร็จ");
  }

  return ws;
}

// ── ตั้งค่า Header ─────────────────────────────────────────
function setupSheetHeader(ws) {
  if (!ws) {
    Logger.log("ERROR: ws is null in setupSheetHeader");
    return;
  }

  ws.setFrozenRows(1);

  var hdr = ws.getRange(1, 1, 1, HEADERS.length);
  hdr.setValues([HEADERS]);
  hdr.setBackground("#1558C0");
  hdr.setFontColor("#FFFFFF");
  hdr.setFontFamily("Tahoma");
  hdr.setFontSize(11);
  hdr.setFontWeight("bold");
  hdr.setHorizontalAlignment("center");
  hdr.setVerticalAlignment("middle");
  ws.setRowHeight(1, 32);

  var widths = [80, 90, 80, 130, 110, 100, 80, 110, 200, 90];
  for (var i = 0; i < widths.length; i++) {
    ws.setColumnWidth(i + 1, widths[i]);
  }
}

// ── SERVE WEB APP ──────────────────────────────────────────
function doGet(e) {
  getSheet();
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("อ๊อด อิเลคทรอนิกส์")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── GET ALL DATA ───────────────────────────────────────────
function getInitialData() {
  try {
    var ws   = getSheet();
    var last = ws.getLastRow();
    if (last < 2) return [];

    // ✅ FIX: ใช้ getValues() เพื่อได้ตัวเลขจริง (ไม่ใช่ "1,500.00" แบบ String)
    var rows    = ws.getRange(2, 1, last - 1, HEADERS.length).getValues();
    var result  = [];

    for (var i = rows.length - 1; i >= 0; i--) {
      var r = rows[i];
      if (r[0] === "" || r[0] === null) continue;

      // แปลงวันที่ให้เป็น YYYY-MM-DD
      var dateVal = r[1];
      var dateStr = "";
      if (dateVal instanceof Date) {
        var yy = dateVal.getFullYear();
        var mm = String(dateVal.getMonth()+1).padStart(2,'0');
        var dd = String(dateVal.getDate()).padStart(2,'0');
        dateStr = yy + "-" + mm + "-" + dd;
      } else {
        dateStr = String(dateVal);
      }

      result.push({
        ID:        String(r[0]),
        Date:      dateStr,
        Type:      String(r[2] || ""),
        Category:  String(r[3] || ""),
        Amount:    Number(r[4]) || 0,   // ✅ ได้ตัวเลขจริง ไม่มีจุลภาค
        PayMethod: String(r[5] || ""),
        Branch:    String(r[6] || ""),
        Phone:     String(r[7] || ""),
        Note:      String(r[8] || ""),
        Staff:     String(r[9] || "")
      });
    }

    return result;
  } catch (e) {
    Logger.log("getInitialData error: " + e.message);
    throw new Error("ดึงข้อมูลไม่ได้: " + e.message);
  }
}

// ── ADD ────────────────────────────────────────────────────
function addTransaction(d) {
  try {
    var ws  = getSheet();
    var id  = "ID-" + new Date().getTime();
    var amt = parseFloat(d.amount) || 0;

    // ✅ แยก note และ staff คนละคอลัมน์
    var noteInSheet  = d.note  || "";
    var staffInSheet = d.staff || "";

    ws.appendRow([
      id,
      d.date        || "",
      d.type        || "",
      d.category    || "",
      amt,
      d.payMethod   || "เงินสด",
      d.branch      || "สาขา 1",
      d.phone       || "",
      noteInSheet,
      staffInSheet
    ]);

    var row = ws.getLastRow();
    var bg  = (d.type === "Income") ? "#E8F5E9" : "#FFEBEE";
    ws.getRange(row, 1, 1, HEADERS.length).setBackground(bg).setFontFamily("Tahoma").setFontSize(10);
    ws.getRange(row, 5).setNumberFormat("#,##0.00");

    SpreadsheetApp.flush();
    Logger.log("addTransaction OK: " + d.type + " " + amt + " by " + (d.staff||"?"));
    return { success: true };

  } catch (e) {
    Logger.log("addTransaction error: " + e.message);
    return { success: false, message: e.message };
  }
}

// ── UPDATE ─────────────────────────────────────────────────
function updateTransaction(d) {
  try {
    var ws   = getSheet();
    var last = ws.getLastRow();
    if (last < 2) return { success: false, message: "ไม่พบข้อมูล" };

    var ids      = ws.getRange(2, 1, last - 1, 1).getDisplayValues();
    var rowIndex = -1;

    for (var i = 0; i < ids.length; i++) {
      if (ids[i][0].toString().trim() === d.id.toString().trim()) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) return { success: false, message: "ไม่พบรายการ" };

    var amt = parseFloat(d.amount) || 0;
    ws.getRange(rowIndex, 2, 1, 9).setValues([[
      d.date      || "",
      d.type      || "",
      d.category  || "",
      amt,
      d.payMethod || "เงินสด",
      d.branch    || "สาขา 1",
      d.phone     || "",
      d.note      || "",
      d.staff     || ""
    ]]);

    var bg = (d.type === "Income") ? "#E8F5E9" : "#FFEBEE";
    ws.getRange(rowIndex, 1, 1, HEADERS.length).setBackground(bg);
    ws.getRange(rowIndex, 5).setNumberFormat("#,##0.00");

    SpreadsheetApp.flush();
    return { success: true };

  } catch (e) {
    Logger.log("updateTransaction error: " + e.message);
    return { success: false, message: e.message };
  }
}

// ── DELETE ─────────────────────────────────────────────────
function deleteTransaction(id) {
  try {
    var ws   = getSheet();
    var last = ws.getLastRow();
    if (last < 2) return { success: false, message: "ไม่พบข้อมูล" };

    var ids      = ws.getRange(2, 1, last - 1, 1).getDisplayValues();
    var rowIndex = -1;

    for (var i = 0; i < ids.length; i++) {
      if (ids[i][0].toString().trim() === id.toString().trim()) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) return { success: false, message: "ไม่พบรายการ" };

    ws.deleteRow(rowIndex);
    SpreadsheetApp.flush();
    Logger.log("deleteTransaction OK: " + id);
    return { success: true };

  } catch (e) {
    Logger.log("deleteTransaction error: " + e.message);
    return { success: false, message: e.message };
  }
}

// ── MENU ───────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("อ๊อด อิเลคทรอนิกส์")
    .addItem("ตั้งค่า Sheet",        "initSheet")
    .addItem("เปิด Web App",          "openWebApp")
    .addItem("ล้างข้อมูลทั้งหมด",    "clearAllData")
    .addToUi();
}

function initSheet() {
  var ws = getSheet();
  // เขียน Header ใหม่เสมอ (อัปเดตเมื่อเพิ่มคอลัมน์)
  setupSheetHeader(ws);
  Logger.log("✅ Sheet พร้อมใช้งาน: " + ws.getName());
  Logger.log("✅ Header: " + HEADERS.join(" | "));
  Logger.log("✅ URL: " + getSpreadsheet().getUrl());
  return "✅ Done";
}

function openWebApp() {
  var url = ScriptApp.getService().getUrl();
  Logger.log("🌐 Web App URL: " + url);
  try {
    var html = HtmlService
      .createHtmlOutput('<p style="font-family:Tahoma;padding:12px;font-size:13px">URL: <a href="' + url + '" target="_blank">' + url + '</a></p>')
      .setWidth(680).setHeight(90);
    SpreadsheetApp.getUi().showModelessDialog(html, "Web App URL");
  } catch(e) {
    // ถ้าเรียกจาก Script Editor จะ error — ดู URL ใน Execution Log แทน
    Logger.log("กรุณาเปิด URL ข้างบนในเบราว์เซอร์");
  }
}

function clearAllData() {
  try {
    var ui  = SpreadsheetApp.getUi();
    var res = ui.alert("ยืนยัน","ลบข้อมูลทั้งหมดใช่หรือไม่?",ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;
    var ws   = getSheet();
    var last = ws.getLastRow();
    if (last >= 2) ws.deleteRows(2, last - 1);
    ui.alert("ล้างข้อมูลเรียบร้อย");
  } catch(e) {
    Logger.log("clearAllData: " + e.message);
  }
}
