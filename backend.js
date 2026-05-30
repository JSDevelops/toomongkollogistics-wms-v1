/**
 * Google Apps Script - REST API Web App Engine
 * สำหรับระบบติดตามรถขนส่ง บริษัท โตมงคล จำกัด (หนองคาย)
 * 
 * วิธีการใช้งาน:
 * 1. เปิด Google Sheets ของคุณ
 * 2. ไปที่ Extensions > Apps Script
 * 3. คัดลอกโค้ดทั้งหมดในไฟล์นี้ไปวางแทนที่โค้ดเดิมใน Apps Script
 * 4. บันทึกโครงการ และคลิก "Deploy" > "New Deployment" 
 * 5. เลือกประเภทเป็น "Web App"
 * 6. ตั้งค่า "Execute as: Me" และ "Who has access: Anyone"
 * 7. กด Deploy และคัดลอก Web App URL เพื่อไปใส่ในไฟล์ HTML ส่วนหน้าบ้าน (Frontend)
 */

// รหัส Google Sheets จากลิงก์ที่คุณส่งมา
const SPREADSHEET_ID = "1SrnijA-JXlEqawf0LaENR4W3r3Es_BB7e7Rm0EENIl0";

/**
 * รองรับการดึงข้อมูลจัดส่งทั้งหมด (GET Request)
 * URL Parameter: ?action=getDeliveries
 */
function doGet(e) {
  const action = e.parameter.action;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  if (action === "getDeliveries") {
    const sheet = ss.getSheetByName("Deliveries");
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Sheet 'Deliveries' not found." }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const jsonOutput = [];
    
    for (let i = 1; i < data.length; i++) {
      let rowObject = {};
      for (let j = 0; j < headers.length; j++) {
        rowObject[headers[j]] = data[i][j];
      }
      jsonOutput.push(rowObject);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ status: "success", data: jsonOutput }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Invalid action." }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * รองรับการอัปเดตสถานะและพิกัด GPS (POST Request)
 * Payload JSON: { action: "updateLocation", tracking_id: "...", status: "...", lat: ..., lng: ... }
 */
function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    
    if (action === "updateLocation") {
      const sheet = ss.getSheetByName("Deliveries");
      if (!sheet) {
        return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Sheet 'Deliveries' not found." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      
      const data = sheet.getDataRange().getValues();
      const trackingId = params.tracking_id;
      const newLocation = params.lat + "," + params.lng;
      const newStatus = params.status;
      const timestamp = new Date().toISOString(); // บันทึกเวลาแบบมาตรฐาน ISO 8601
      let found = false;
      
      // วนลูปค้นหา tracking_id (คอลัมน์แรก index 0)
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === trackingId) {
          sheet.getRange(i + 1, 5).setValue(newStatus);     // คอลัมน์ E (ดัชนี 5): Status
          sheet.getRange(i + 1, 6).setValue(newLocation);   // คอลัมน์ F (ดัชนี 6): Last Location
          sheet.getRange(i + 1, 7).setValue(timestamp);      // คอลัมน์ G (ดัชนี 7): Updated At
          found = true;
          break;
        }
      }
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: found ? "success" : "error", 
        message: found ? "Location updated successfully." : "Tracking ID not found in system." 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Unsupported action." }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
