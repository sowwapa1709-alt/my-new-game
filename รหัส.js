/**
 * ระบบลงทะเบียนและยืนยันตัวตนด้วย Google Sheets (SPA Version)
 * ไฟล์: Code.gs
 */

const USER_SHEET_NAME = "Users";
const PENDING_SHEET_NAME = "Pending_Registrations";

/**
 * 1. ฟังก์ชันดักจับการเข้าถึง URL (Routing)
 * ดึงค่าพารามิเตอร์จากเบราว์เซอร์แล้วฝังลงไปในหน้า HTML Template เพื่อแก้ปัญหา iframe Sandbox
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('index');
  
  // ส่งค่าจาก URL ข้ามไปยังฝั่ง HTML 
  template.page = e.parameter.page || '';
  template.token = e.parameter.token || '';
  
  return template.evaluate()
    .setTitle('ระบบสมาชิกและการยืนยันตัวตน')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * ฟังก์ชันดึง URL ของ Web App ปัจจุบันอัตโนมัติ
 */
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

/**
 * 2. ฟังก์ชันรับข้อมูลลงทะเบียนจากหน้าเว็บ
 */
function registerUser(userData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let userSheet = ss.getSheetByName(USER_SHEET_NAME);
    let pendingSheet = ss.getSheetByName(PENDING_SHEET_NAME);
    
    if (!userSheet) userSheet = ss.insertSheet(USER_SHEET_NAME);
    if (!pendingSheet) pendingSheet = ss.insertSheet(PENDING_SHEET_NAME);
    
    if (userSheet.getLastRow() === 0) userSheet.appendRow(["ID", "Email", "Password", "Name", "Created_At"]);
    if (pendingSheet.getLastRow() === 0) pendingSheet.appendRow(["Email", "Password", "Name", "Token", "Expire_At"]);
    
    const email = userData.email.trim().toLowerCase();
    const name = userData.name.trim();
    const password = userData.password;
    
    // ตรวจสอบว่าเคยยืนยันตัวตนเป็นสมาชิกถาวรแล้วหรือยัง
    const usersData = userSheet.getDataRange().getValues();
    for (let i = 1; i < usersData.length; i++) {
      if (usersData[i][1] === email) {
        return { success: false, message: "อีเมลนี้ถูกใช้งานในระบบแล้ว" };
      }
    }
    
    // สร้าง Token และตั้งเวลาหมดอายุ 24 ชม.
    const token = Utilities.getUuid(); 
    const expireAt = new Date();
    expireAt.setHours(expireAt.getHours() + 24);
    
    pendingSheet.appendRow([email, password, name, token, expireAt]);
    sendVerificationEmail(email, name, token);
    
    return { 
      success: true, 
      message: "ลงทะเบียนเบื้องต้นสำเร็จ! โปรดตรวจสอบอีเมลของคุณเพื่อกดลิงก์ยืนยันตัวตนภายใน 24 ชม." 
    };
    
  } catch (error) {
    return { success: false, message: "เกิดข้อผิดพลาด: " + error.toString() };
  }
}

/**
 * ฟังก์ชันส่งอีเมลยืนยันตัวตน
 */
function sendVerificationEmail(email, name, token) {
  const webAppUrl = getWebAppUrl();
  const verifyLink = `${webAppUrl}?page=verify&token=${token}`;
  
  const subject = "โปรดยืนยันการลงทะเบียนเข้าสู่ระบบ";
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: auto; padding: 30px; border: 1px solid #e5e7eb; border-radius: 12px; background-color: #ffffff;">
      <h2 style="color: #1e40af; text-align: center;">สวัสดีคุณ ${name}</h2>
      <p style="font-size: 16px; color: #374151; text-align: center;">โปรดคลิกปุ่มด้านล่างเพื่อยืนยันตัวตนและเปิดใช้งานบัญชีของคุณภายใน 24 ชั่วโมง:</p>
      <div style="text-align: center; margin: 35px 0;">
        <a href="${verifyLink}" target="_blank" style="background-color: #2563eb; color: white; padding: 14px 28px; text-decoration: none; border-radius: 6px; font-weight: bold; display: inline-block;">เปิดใช้งานบัญชีสมาชิก</a>
      </div>
      <p style="font-size: 12px; color: #6b7280;">หากปุ่มใช้งานไม่ได้ คุณสามารถคัดลอกลิงก์ด้านล่างไปวางที่เบราว์เซอร์ได้โดยตรง:<br>
      <a href="${verifyLink}">${verifyLink}</a></p>
    </div>
  `;
  
  MailApp.sendEmail({ to: email, subject: subject, htmlBody: htmlBody });
}

/**
 * 3. ฟังก์ชันตรวจสอบ Token และย้ายข้อมูลแผ่นงาน (แก้ไขปีกกาและลูปถูกต้อง 100%)
 */
function verifyUserToken(token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pendingSheet = ss.getSheetByName(PENDING_SHEET_NAME);
  const userSheet = ss.getSheetByName(USER_SHEET_NAME);

  if (!pendingSheet || !userSheet) return false;

  const pendingData = pendingSheet.getDataRange().getValues();
  const now = new Date();

  for (let i = 1; i < pendingData.length; i++) {
    const rowToken = pendingData[i][3]; // คอลัมน์ D
    const expireAt = new Date(pendingData[i][4]); // คอลัมน์ E

    if (rowToken === token) {
      // ตรวจสอบสถานะการหมดอายุของโทเคน
      if (now > expireAt) {
        pendingSheet.deleteRow(i + 1); // ลบ Token หมดอายุออกจากระบบเพื่อจัดการความสะอาดข้อมูล
        return false;
      }

      // ดึงข้อมูลจากตารางสมัครสมาชิกชั่วคราว (ย้ายกลับเข้ามาอยู่ในกลุ่มปีกกาที่ถูกต้อง)
      const email = pendingData[i][0];
      const password = pendingData[i][1];
      const name = pendingData[i][2];

      // สร้างรหัสประจำตัวผู้ใช้ (Unique User ID) ด้วย timestamp
      const userID = "USR" + new Date().getTime();

      // ย้ายสิทธิ์ผู้ใช้ไปยังตารางหลัก (Users ตัวจริง)
      userSheet.appendRow([userID, email, password, name, new Date()]);

      // ล้างข้อมูลจากตารางสมัครสมาชิกชั่วคราว
      pendingSheet.deleteRow(i + 1);
      return true;
    }
  }

  Logger.log("5. ผลลัพธ์สุดท้าย: วนลูปจนจบตารางแล้ว ไม่เจอ Token ที่ตรงกันเลย");
  return false; // ไม่พบโทเคนในตาราง หรือโทเคนไม่ถูกต้อง
}

/**
 * 4. ฟังก์ชันสำหรับการเข้าสู่ระบบ (Login)
 */
function loginUser(email, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName(USER_SHEET_NAME);
    
    if (!userSheet) return { success: false, message: "ไม่พบฐานข้อมูลผู้ใช้งานในระบบ" };
    
    const usersData = userSheet.getDataRange().getValues();
    const targetEmail = email.trim().toLowerCase();
    
    for (let i = 1; i < usersData.length; i++) {
      if (usersData[i][1] === targetEmail) {
        if (usersData[i][2] === password) {
          return { success: true, message: "เข้าสู่ระบบเสร็จสิ้น!", user: { name: usersData[i][3], email: usersData[i][1] } };
        } else {
          return { success: false, message: "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง" };
        }
      }
    }
    return { success: false, message: "ไม่พบอีเมลนี้ในตารางสมาชิก หรือบัญชีของคุณยังไม่ได้รับการยืนยันผ่านอีเมล" };
  } catch (error) {
    return { success: false, message: "ระบบขัดข้อง: " + error.toString() };
  }
}