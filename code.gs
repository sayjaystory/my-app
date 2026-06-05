// ฟังก์ชันสำหรับจัดการ HTTP POST Request จากหน้าเว็บ
function doPost(e) {
  // รหัส Google Sheet ของคุณ
  var sheetId = '17bBQ_4N4LnXGpTmK-Y5V0krJn4Hbqtbm41r5YcxU9NE'; 
  
  try {
    var doc = SpreadsheetApp.openById(sheetId);
    var sheet = doc.getSheets()[0]; // เลือก Sheet แรกสุด
    
    // แปลงข้อมูลที่ส่งมาจาก Frontend (ในรูปแบบ JSON Text)
    var parsedData = JSON.parse(e.postData.contents);
    
    // อ่าน Header ของ Sheet ในแถวแรก
    var lastColumn = sheet.getLastColumn() || 1;
    var headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    
    // ถ้ายืนยันว่า Sheet ยังว่างเปล่า ให้สร้าง Header อัตโนมัติจาก Key ของข้อมูลที่ส่งมา
    if(!headers || headers[0] === "") {
      headers = Object.keys(parsedData);
      headers.unshift("Timestamp"); // เพิ่มคอลัมน์เวลา
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    
    // จัดเรียงข้อมูลให้ตรงกับคอลัมน์
    var rowData = [new Date()]; // ใส่เวลาปัจจุบันลงไปในช่อง Timestamp
    for(var i = 1; i < headers.length; i++) {
      var header = headers[i];
      rowData.push(parsedData[header] || "");
    }
    
    // บันทึกข้อมูลลงแถวใหม่
    sheet.appendRow(rowData);
    
    // ส่งค่ากลับว่าทำงานสำเร็จ
    return ContentService.createTextOutput(JSON.stringify({"status": "success", "message": "บันทึกข้อมูลเรียบร้อยแล้ว"}))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    // หากเกิดข้อผิดพลาด
    return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": error.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ฟังก์ชันสำหรับตอบกลับ OPTIONS request เพื่อหลีกเลี่ยงปัญหา CORS
function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.JSON);
}
