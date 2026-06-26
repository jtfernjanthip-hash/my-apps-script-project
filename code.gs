const DATABASE_SHEET_ID = '1O6YvrKaCL5mmKijiBps7kcQg0wW2HlmsJ96Gx0XBsvI'; 

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Green hospital Hub')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 1. บันทึกข้อมูลทรัพยากรหลัก
function saveResourceData(payload) {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    let sheet = ss.getSheetByName('Data');
    
    if (!sheet) {
      sheet = ss.insertSheet('Data');
      sheet.appendRow(['วันที่บันทึก', 'หมวดหมู่หลัก', 'รหัสรายการ', 'ปริมาณ/ผลลัพธ์รวม', 'หน่วย', 'ข้อมูลเพิ่มเติม/ค่าคำนวณ', 'ผู้บันทึก']);
      sheet.getRange("A1:G1").setBackground("#15b371").setFontColor("white").setFontWeight("bold");
    }
    
    sheet.appendRow([
      payload.date,
      payload.mainCategory,
      payload.subCategory,
      parseFloat(payload.value) || 0,
      payload.unit,
      payload.extraInfo || '',
      payload.username
    ]);
    
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// 2. ดึงข้อมูลแดชบอร์ด
function getDashboardData() {
  return {
    pieData: [40, 20, 15, 25],
    barDataElec: [15000, 14500, 16000, 15500],
    barDataSolar: [2000, 2200, 2100, 2500]
  };
}

// 🌟 3. เพิ่มฟังก์ชันนี้เพื่อรองรับการกดให้คะแนน (แก้ปัญหาหมุนค้าง)
function saveAppSatisfactionSurvey(payload) {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    let sheet = ss.getSheetByName('App_Satisfaction_Surveys');
    
    // ถ้ายังไม่มีแผ่นงานสำหรับเก็บคะแนน ให้ระบบสร้างหัวตารางให้อัตโนมัติ
    if (!sheet) {
      sheet = ss.insertSheet('App_Satisfaction_Surveys');
      sheet.appendRow(["วันที่บันทึก", "ชื่อผู้ใช้งาน", "ข้อ 1 (บันทึกง่าย)", "ข้อ 2 (หน้าจอเข้าใจง่าย)", "ข้อ 3 (ภาพรวมความพึงพอใจ)"]);
      sheet.getRange("A1:E1").setBackground("#15b371").setFontColor("white").setFontWeight("bold");
    }
    
    // บันทึกคะแนนลงในตาราง
    sheet.appendRow([
      payload.date,
      payload.username,
      parseInt(payload.q1) || 0,
      parseInt(payload.q2) || 0,
      parseInt(payload.q3) || 0
    ]);
    
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
} 
// 🔍 4. ฟังก์ชันใหม่: ดึงข้อมูลของจริงจาก Sheets เพื่อส่งไปโชว์ที่หน้าบ้าน (UI)
function getRealDataForUI() {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    const sheet = ss.getSheetByName('Data');
    
    // ถ้ายังไม่มีชีต 'Data' หรือมีแค่หัวตาราง (แถว 1) ให้ส่งข้อมูลว่างกลับไป
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: true, data: [] }; 
    }
    
    // กวาดข้อมูลตั้งแต่แถวที่ 2 (ข้ามหัวตาราง) ไปจนถึงแถวและคอลัมน์สุดท้าย
    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const rawData = dataRange.getValues();
    
    // ส่งข้อมูลกลับไปให้หน้าบ้านแบบเต็มๆ
    return { success: true, data: rawData };
    
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}
