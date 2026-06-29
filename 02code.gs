const DATABASE_SHEET_ID = '1O6YvrKaCL5mmKijiBps7kcQg0wW2HlmsJ96Gx0XBsvI'; 

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('ECOCARE Hospital - Dashboard System')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 📌 1. ตรวจสอบล็อกอิน
function checkUserLogin(username, password, hospital) {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    const sheet = ss.getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase() === String(username).toLowerCase() && String(data[i][1]) === String(password)) {
        return { success: true, user: data[i][0], name: data[i][2], role: data[i][3], email: data[i][5], hospital: hospital };
      }
    }
    return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง (โปรดตรวจสอบ Sheet "Users")' };
  } catch(e) { return { success: false, message: e.message }; }
}

// 📌 2. บันทึกข้อมูล (โค้ดเดิม 100% เพิ่มเก็บชื่อโรงพยาบาล)
function saveResourceData(payload) {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    let sheet = ss.getSheetByName('Data');
    if (!sheet) {
      sheet = ss.insertSheet('Data');
      sheet.appendRow(['Timestamp', 'วันที่บันทึก', 'รหัสพนักงาน', 'ชื่อผู้บันทึก', 'หมวดหมู่ฟอร์ม', 'รายการที่กรอกเข้ามา', 'Raw Data (For Charts)', 'โรงพยาบาล']);
      sheet.getRange("A1:H1").setBackground("#15b371").setFontColor("white").setFontWeight("bold");
    }
    
    let detailString = '';
    for(let k in payload.values) { detailString += payload.values[k].label + ' : ' + payload.values[k].value + ' | '; }
    
    sheet.appendRow([ new Date(), payload.date, payload.username, payload.name, payload.formId, detailString, JSON.stringify(payload.logs), payload.hospital ]);
    
    const usersSheet = ss.getSheetByName('Users');
    if(usersSheet) {
      const usersData = usersSheet.getDataRange().getValues();
      for (let i = 1; i < usersData.length; i++) {
        if (String(usersData[i][0]).toLowerCase() === String(payload.username).toLowerCase()) {
          let score = parseFloat(usersData[i][4]) || 0;
          usersSheet.getRange(i + 1, 5).setValue(score + 1);
          break;
        }
      }
    }
    return { success: true };
  } catch (error) { return { success: false, message: error.toString() }; }
}

// 📌 3. ดึงข้อมูลกราฟ (แยกข้อมูล SuperAdmin และ Admin รพ.)
function fetchDashboardData(userHospital, userRole) {
  try {
    const sheet = SpreadsheetApp.openById(DATABASE_SHEET_ID).getSheetByName('Data');
    if(!sheet) return [];
    const data = sheet.getDataRange().getValues();
    let allLogs = [];
    
    let isSuperAdmin = (String(userRole).toLowerCase() === 'superadmin' || String(userRole) === 'ส่วนกลาง');

    for(let i=1; i<data.length; i++) {
      let recordHospital = data[i][7] || "ไม่ระบุ"; 
      // ถ้าเป็น SuperAdmin ดึงข้อมูลทั้งหมด แต่ถ้าเป็น Admin ดึงเฉพาะรพ.ตัวเอง
      if (isSuperAdmin || recordHospital === userHospital) { 
        let rawJson = data[i][6]; 
        if(rawJson) {
          try { 
            let parsed = JSON.parse(rawJson);
            // แนบชื่อรพ. เข้าไปใน log แต่ละตัวเพื่อนำไปจัดกลุ่มหน้าเว็บ
            parsed.forEach(p => p.hospital = recordHospital);
            allLogs = allLogs.concat(parsed); 
          } catch(e) {}
        }
      }
    }
    return allLogs;
  } catch(e) { return []; }
}

// 📌 4. ดึงข้อมูล Leaderboard
function getUsersLeaderboard(userHospital, userRole) {
  try {
    const sheet = SpreadsheetApp.openById(DATABASE_SHEET_ID).getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    let usersList = [];
    let isSuperAdmin = (String(userRole).toLowerCase() === 'superadmin' || String(userRole) === 'ส่วนกลาง');

    for (let i = 1; i < data.length; i++) { 
        // สำหรับ SuperAdmin โชว์ทั้งหมด, สำหรับทั่วไปโชว์เฉพาะคนในรพ.เดียวกัน (ไม่ได้เก็บรพ.ใน user sheet เลยโชว์หมดชั่วคราว)
        usersList.push({ name: data[i][2], score: parseInt(data[i][4]) || 0 }); 
    }
    return usersList.sort((a,b) => b.score - a.score); 
  } catch(e) { return []; }
}

function saveAppSatisfactionSurvey(payload) {
  try {
    const ss = SpreadsheetApp.openById(DATABASE_SHEET_ID);
    let sheet = ss.getSheetByName('App_Satisfaction');
    if (!sheet) {
      sheet = ss.insertSheet('App_Satisfaction');
      sheet.appendRow(["วันที่", "ผู้บันทึก", "ข้อ 1(รวดเร็ว)", "ข้อ 2(เมนูง่าย)", "ข้อ 3(รอไม่นาน)", "ข้อ 4(พอใจรวม)", "แนะเพิ่มเติม", "โรงพยาบาล"]);
    }
    sheet.appendRow([ new Date(), payload.name, payload.q1, payload.q2, payload.q3, payload.q4, payload.suggestion, payload.hospital ]);
    return { success: true };
  } catch (error) { return { success: false, message: error.toString() }; }
}

// ==========================================
// 📌 ส่วนระบบ Email OTP
// ==========================================
function requestOTP(emailInput) {
  const sheet = SpreadsheetApp.openById(DATABASE_SHEET_ID).getSheetByName('Users');
  if(!sheet) return { success: false, message: "ไม่พบฐานข้อมูลผู้ใช้" };
  const data = sheet.getDataRange().getValues();
  let targetRow = -1; let targetEmail = "";
  for(let i=1; i<data.length; i++) {
    if(String(data[i][5]).toLowerCase() === String(emailInput).toLowerCase()) { targetRow = i + 1; targetEmail = data[i][5]; break; }
  }
  if(targetRow === -1 || !targetEmail) return { success: false, message: "ไม่พบอีเมลนี้ในระบบ" };

  const otp = Math.floor(100000 + Math.random() * 900000).toString(); 
  sheet.getRange(targetRow, 7).setValue(otp); 

  try {
    MailApp.sendEmail({ to: targetEmail, subject: "รหัส OTP รีเซ็ตรหัสผ่าน - JVL ECOCARE", body: "รหัส OTP ของคุณคือ: " + otp });
    let emailParts = targetEmail.split("@");
    return { success: true, emailMasked: emailParts[0].substring(0, 3) + "***@" + emailParts[1] };
  } catch(e) { return { success: false, message: "ส่งอีเมลไม่สำเร็จ: " + e.message }; }
}

function verifyOTP(emailInput, otpInput) {
  const sheet = SpreadsheetApp.openById(DATABASE_SHEET_ID).getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(String(data[i][5]).toLowerCase() === String(emailInput).toLowerCase() && String(data[i][6]) === String(otpInput) && otpInput !== "") {
      return { success: true, username: data[i][0] }; 
    }
  }
  return { success: false, message: "รหัส OTP ไม่ถูกต้อง" };
}

function resetPassword(emailInput, newPass) {
  const sheet = SpreadsheetApp.openById(DATABASE_SHEET_ID).getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(String(data[i][5]).toLowerCase() === String(emailInput).toLowerCase()) {
      sheet.getRange(i + 1, 2).setValue(newPass); sheet.getRange(i + 1, 7).setValue(""); return { success: true };
    }
  }
  return { success: false };
}
