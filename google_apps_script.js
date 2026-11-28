/**
 * =========================================================================
 * Yearly Planner 2570 (Year 2027) - Google Sheets Cloud Database Backend
 * =========================================================================
 * คำแนะนำการติดตั้ง (เพียง 1 นาที):
 * 1. สร้าง Google Sheet หรือเปิดชีตเดิม:
 *    https://docs.google.com/spreadsheets/d/1SHhNfmNrE9Kp1Tmj7MpT92W6SpcqSkHymksEyGMyl70/edit
 * 2. ไปที่เมนู "ส่วนขยาย" (Extensions) > "Apps Script"
 * 3. ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดไฟล์นี้ลงไป
 * 4. กดปุ่มสีน้ำเงิน "การทำให้ใช้งานได้" (Deploy) > "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 * 5. คลิกไอคอนฟันเฟือง เลือกประเภทเป็น "เว็บแอป" (Web app)
 * 6. ตั้งค่าดังนี้:
 *    - คำอธิบาย (Description): Yearly Planner Database
 *    - ดำเนินการในฐานะ (Execute as): "ฉัน" (Me - sirithapeschool@gmail.com)
 *    - ผู้มีสิทธิ์เข้าถึง (Who has access): "ทุกคน" (Anyone) **สำคัญมาก**
 * 7. กด "การทำให้ใช้งานได้" (Deploy) และให้สิทธิ์เข้าถึง (Authorize access)
 * 8. คัดลอก "URL ของเว็บแอป" (https://script.google.com/macros/s/.../exec)
 *    นำไปใช้งานกับระบบปฏิทินวางแผนงานประจำปีได้ทันทีครับ!
 * =========================================================================
 */

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rawSheet = getOrCreateSheet(ss, "Database_JSON");
  var rawJson = rawSheet.getRange("A1").getValue();

  if (!rawJson) {
    rawJson = JSON.stringify({
      version: "2.1_GoogleCalendarEdition",
      year: "70",
      departments: [],
      data: {}
    });
  }

  return ContentService.createTextOutput(rawJson)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var contents = e.postData.contents;
    if (!contents) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "No data received" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var parsed = JSON.parse(contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. บันทึก Raw JSON ลงใน Database_JSON Tab เพื่อความแม่นยำ 100%
    var rawSheet = getOrCreateSheet(ss, "Database_JSON");
    rawSheet.getRange("A1").setValue(contents);
    rawSheet.getRange("B1").setValue(new Date().toISOString());

    // 2. ซิงค์ลง Sheet แผนก (Departments) ให้คนอ่านได้ง่าย
    if (parsed.departments && Array.isArray(parsed.departments)) {
      syncDepartmentsSheet(ss, parsed.departments);
    }

    // 3. ซิงค์ลง Sheet รายการกิจกรรม (Events) แยกตามเดือน
    if (parsed.data) {
      syncEventsSheet(ss, parsed.data, parsed.departments || []);
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "ok",
      message: "Data synchronized to Google Sheets successfully",
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function syncDepartmentsSheet(ss, depts) {
  var sheet = getOrCreateSheet(ss, "แผนก (Departments)");
  sheet.clear();
  sheet.appendRow(["รหัส (ID)", "ชื่อแผนก/ฝ่าย", "โค้ดสี (Color)", "ไอคอน (Icon)"]);
  sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#e8f0fe");

  depts.forEach(function(d) {
    sheet.appendRow([d.id, d.name, d.color, d.icon || ""]);
  });
}

function syncEventsSheet(ss, dataObj, depts) {
  var sheet = getOrCreateSheet(ss, "ปฏิทินกิจกรรม (Events)");
  sheet.clear();
  sheet.appendRow(["เดือนที่", "ชื่อเดือน", "วันที่", "รหัสแผนก", "ชื่อแผนก", "รายละเอียดกิจกรรม"]);
  sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#e6f4ea");

  var monthNames = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน",
    "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม",
    "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"
  ];

  var deptMap = {};
  depts.forEach(function(d) {
    deptMap[d.id] = d.name;
  });

  for (var m = 1; m <= 12; m++) {
    var monthList = dataObj[m] || dataObj[String(m)];
    if (monthList && Array.isArray(monthList)) {
      monthList.forEach(function(group) {
        var dId = group.deptId;
        var dName = deptMap[dId] || ("แผนก " + dId);
        if (group.items && Array.isArray(group.items)) {
          group.items.forEach(function(item) {
            var text = typeof item === "object" ? (item.text || item.title || "") : String(item);
            var day = (typeof item === "object" && item.day) ? item.day : "";
            sheet.appendRow([m, monthNames[m] || ("เดือน " + m), day, dId, dName, text]);
          });
        }
      });
    }
  }
}
