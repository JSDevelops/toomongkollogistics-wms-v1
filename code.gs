/**
 * Google Apps Script - REST API Web App Engine
 * สำหรับระบบคลังสินค้าและจัดส่ง บริษัท โตมงคล จำกัด (หนองคาย)
 */

// 1. ระบุรหัส Google Sheets ที่เชื่อมโยงกับฐานข้อมูล (หรือปล่อยว่างไว้เพื่อให้ดึง Active Spreadsheet ของโปรเจกต์โดยอัตโนมัติ)
const SPREADSHEET_ID = "1SrnijA-JXlEqawf0LaENR4W3r3Es_BB7e7Rm0EENIl0";

// 2. กำหนด LINE Notify Access Token สำหรับแจ้งเตือนอัตโนมัติ (ใส่แทนที่ค่าว่างได้ทันที)
const LINE_NOTIFY_TOKEN = ""; 

/**
 * ฟังก์ชันหลักช่วยดึงหน้าต่างสเปรดชีตที่ถูกต้อง (พร้อมระบบดึงอัตโนมัติสำรอง)
 */
function getSpreadsheet() {
  if (typeof SPREADSHEET_ID !== 'undefined' && SPREADSHEET_ID && SPREADSHEET_ID.trim() !== "" && SPREADSHEET_ID !== "ใส่_ID_ตรงนี้") {
    try {
      return SpreadsheetApp.openById(SPREADSHEET_ID);
    } catch (e) {
      Logger.log("⚠️ ไม่สามารถเปิดด้วย ID ได้ พยายามใช้ Active Spreadsheet ทดแทน: " + e.toString());
    }
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * ฟังก์ชันดึงชีท (หากไม่พบลบไป จะสร้างขึ้นมาใหม่พร้อมคอลัมน์มาตรฐานอัตโนมัติ ป้องกันข้อมูลพัง)
 */
function getOrCreateSheet(ss, name, defaultHeaders) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (defaultHeaders && defaultHeaders.length > 0) {
      sheet.appendRow(defaultHeaders);
    }
    Logger.log(`✨ ระบบกู้คืนอัตโนมัติ: สร้างแผ่นงาน "${name}" ใหม่สำเร็จแล้ว`);
  }
  return sheet;
}

/**
 * ฟังก์ชันหลักรับคำขอประเภท GET (Read-Only)
 */
function doGet(e) {
  try {
    const action = e.parameter.action;
    const ss = getSpreadsheet();
    
    // ดึงข้อมูลภาพรวมแดชบอร์ดทั้งหมด
    if (action === "getDashboardData") {
      const inventoryData = getSheetDataAsJson(ss, "Inventory");
      const ordersData = getSheetDataAsJson(ss, "Orders");
      const logisticsData = getSheetDataAsJson(ss, "Logistics");
      const usersData = getSheetDataAsJson(ss, "Users");
      const approvalsData = getSheetDataAsJson(ss, "Approvals");
      
      const payload = {
        status: "success",
        inventory: inventoryData,
        orders: ordersData,
        logistics: logisticsData,
        users: usersData,
        approvals: approvalsData
      };
      
      return createJsonResponse(payload);
    }
    
    return createJsonResponse({ status: "error", message: "ไม่พบ Action ที่เรียกใช้งาน" });
  } catch (error) {
    return createJsonResponse({ status: "error", message: error.toString() });
  }
}

/**
 * ฟังก์ชันหลักรับคำขอประเภท POST (Write / Update)
 */
function doPost(e) {
  // นำ Script Lock เข้ามาควบคุมเพื่อป้องกันปัญหาเบิกของชนกัน (Race Condition)
  const lock = LockService.getScriptLock();
  try {
    // รอคิว Lock นานสูงสุด 30 วินาที
    lock.waitLock(30000);
  } catch (lockError) {
    return createJsonResponse({ status: "error", message: "ระเบบคิวชนกันหนาแน่นในขณะนี้ กรุณากดส่งรายการใหม่อีกครั้ง" });
  }

  try {
    const ss = getSpreadsheet();
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    
    // 1. การตัดสต็อกสินค้าในโกดัง (Warehouse Staff)
    if (action === "updateStock") {
      const productId = params.product_id;
      const qtyToCut = parseInt(params.qty_to_cut);
      const sheet = getOrCreateSheet(ss, "Inventory", ["product_id", "product_name", "stock_qty", "reorder_point", "price", "warehouse_location"]);
      const data = sheet.getDataRange().getValues();
      let found = false;
      let newQty = 0;
      let prodName = "";
      let reorderPt = 0;
      
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === productId) {
          prodName = data[i][1];
          const currentQty = parseInt(data[i][2]);
          reorderPt = parseInt(data[i][3]);
          newQty = currentQty - qtyToCut;
          
          if (newQty < 0) {
            lock.releaseLock(); // ปลด Lock
            return createJsonResponse({ status: "error", message: "สินค้าในคลังไม่เพียงพอสำหรับตัดสต็อก" });
          }
          
          // ทำการเขียนทับยอดคงคลังใหม่ในคอลัมน์ C (ดัชนี 2)
          sheet.getRange(i + 1, 3).setValue(newQty);
          found = true;
          break;
        }
      }
      
      if (!found) {
        lock.releaseLock(); // ปลด Lock
        return createJsonResponse({ status: "error", message: "ไม่พบรหัสสินค้าในคลัง" });
      }
      
      // แจ้งเตือนเมื่อสต็อกเหลือน้อยกว่าจุดสั่งซื้อขั้นต่ำ
      if (newQty <= reorderPt) {
        sendLineNotify(`⚠️ [แจ้งเตือนคลังสินค้า] สินค้า "${prodName}" (${productId}) มีจำนวนสต็อกคงเหลือต่ำกว่าเกณฑ์! คงเหลือขณะนี้: ${newQty} ชิ้น (จุดเตือนขั้นต่ำ: ${reorderPt} ชิ้น)`);
      }
      
      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ 
        status: "success", 
        message: `ตัดสต็อกสำเร็จ คงเหลือขณะนี้ ${newQty} ชิ้น`,
        new_qty: newQty
      });
    }
    
    // 2. การสร้างใบจัดส่งสินค้า/ออเดอร์ใหม่ (Admin & Warehouse Direct)
    if (action === "createOrder") {
      const customerName = params.customer_name;
      const deliveryAddress = params.delivery_address;
      const productId = params.product_id;
      const orderQty = parseInt(params.order_qty);
      const instantShip = params.instant_ship || false;

      const sheet = getOrCreateSheet(ss, "Orders", ["order_id", "order_date", "customer_name", "delivery_address", "product_id", "order_qty", "driver_id", "status", "last_location", "updated_at", "photo_url", "signature_url"]);
      const invSheet = getOrCreateSheet(ss, "Inventory", ["product_id", "product_name", "stock_qty", "reorder_point", "price", "warehouse_location"]);

      let initialStatus = "Pending";

      // หากเป็นการออกออเดอร์หน้าโกดังและต้องการตัดสต็อกทันที (Instant Ship)
      if (instantShip) {
        const invData = invSheet.getDataRange().getValues();
        let found = false;
        let newQty = 0;
        let prodName = "";
        let reorderPt = 0;

        for (let i = 1; i < invData.length; i++) {
          if (invData[i][0] === productId) {
            prodName = invData[i][1];
            const currentQty = parseInt(invData[i][2]);
            reorderPt = parseInt(invData[i][3]);
            newQty = currentQty - orderQty;

            if (newQty < 0) {
              lock.releaseLock(); // ปลด Lock
              return createJsonResponse({ status: "error", message: "สินค้าในคลังไม่เพียงพอสำหรับการตัดสต็อกทันที" });
            }

            // เขียนทับค่ายอดสต็อกใหม่
            invSheet.getRange(i + 1, 3).setValue(newQty);
            found = true;

            // แจ้งเตือนถ้าระดับสต็อกต่ำ
            if (newQty <= reorderPt) {
              sendLineNotify(`⚠️ [แจ้งเตือนคลังสินค้า] สินค้า "${prodName}" (${productId}) มีจำนวนสต็อกคงเหลือต่ำกว่าเกณฑ์จากการสั่งจ่ายหน้าคลัง! คงเหลือขณะนี้: ${newQty} ชิ้น`);
            }
            break;
          }
        }

        if (!found) {
          lock.releaseLock(); // ปลด Lock
          return createJsonResponse({ status: "error", message: "ไม่พบรหัสสินค้าที่ระบุในการตัดคลัง" });
        }

        initialStatus = "Shipping"; // ปล่อยงานส่งขึ้นรถทันที
      }

      // สุ่มรหัส Tracking ID / Order ID (TMK-YYMMDD-Random)
      const dateStr = Utilities.formatDate(new Date(), "GMT+7", "yyMMdd");
      const randomNum = Math.floor(1000 + Math.random() * 9000);
      const orderId = `TMK-${dateStr}-${randomNum}`;
      const orderDate = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

      sheet.appendRow([
        orderId, 
        orderDate, 
        customerName, 
        deliveryAddress, 
        productId, 
        orderQty, 
        "", // driver_id
        initialStatus, 
        "", // last_location
        new Date().toISOString(), // updated_at
        "", // photo_url
        ""  // signature_url
      ]);

      if (instantShip) {
        sendLineNotify(`⚡ [จัดของสำเร็จทันที] ออเดอร์คลังสินค้าสำเร็จรูป: ${orderId}\n👤 ลูกค้า: ${customerName}\n📦 ตัดสต็อกรหัส ${productId} จำนวน ${orderQty} ชิ้น`);
      } else {
        sendLineNotify(`📦 [คำสั่งซื้อใหม่] มีคำสั่งซื้อเข้ามาใหม่ในระบบ! รหัสออเดอร์: ${orderId}\n👤 ลูกค้า: ${customerName}\n📦 รายการ: ${productId} จำนวน ${orderQty} ชิ้น`);
      }

      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ status: "success", order_id: orderId, message: "สร้างออเดอร์สำเร็จ" });
    }
    
    // 3. การมอบหมายงาน หรืออัปเดตความคืบหน้ารถขนส่ง (Admin & Driver)
    if (action === "updateOrderStatus") {
      const orderId = params.order_id;
      const newStatus = params.status;
      const driverId = params.driver_id || "";
      const lat = params.lat;
      const lng = params.lng;
      const photoUrl = params.photo_url || "";
      const signatureBase64 = params.signature_base64 || "";
      
      const sheet = getOrCreateSheet(ss, "Orders", ["order_id", "order_date", "customer_name", "delivery_address", "product_id", "order_qty", "driver_id", "status", "last_location", "updated_at", "photo_url", "signature_url"]);
      const data = sheet.getDataRange().getValues();
      let found = false;
      let customerName = "";
      
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === orderId) {
          customerName = data[i][2];
          
          // เขียนทับคอลัมน์สถานะและข้อมูลอื่นๆ
          if (newStatus) sheet.getRange(i + 1, 8).setValue(newStatus); // คอลัมน์ H (Index 7)
          if (driverId) sheet.getRange(i + 1, 7).setValue(driverId);  // คอลัมน์ G (Index 6)
          if (photoUrl) sheet.getRange(i + 1, 11).setValue(photoUrl); // คอลัมน์ K (Index 10)
          
          // บันทึกลายเซ็นดิจิทัลในคอลัมน์ L (Index 11, คอลัมน์ที่ 12)
          if (signatureBase64) {
            try {
              let folders = DriveApp.getFoldersByName("Toomongkol Signatures");
              let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder("Toomongkol Signatures");
              const base64Data = signatureBase64.split(",")[1];
              const decoded = Utilities.base64Decode(base64Data);
              const blob = Utilities.newBlob(decoded, "image/png", `sig-${orderId}.png`);
              const file = folder.createFile(blob);
              file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
              sheet.getRange(i + 1, 12).setValue(file.getUrl());
            } catch (e) {
              sheet.getRange(i + 1, 12).setValue("Signed (Error Drive: " + e.toString() + ")");
            }
          }

          // บันทึกตำแหน่ง GPS (ละติจูด,ลองจิจูด)
          if (lat && lng) {
            sheet.getRange(i + 1, 9).setValue(`${lat},${lng}`); // คอลัมน์ I (Index 8)
          }
          
          // บันทึกวันเวลาอัปเดตล่าสุด
          sheet.getRange(i + 1, 10).setValue(new Date().toISOString()); // คอลัมน์ J (Index 9)
          found = true;
          break;
        }
      }
      
      if (!found) {
        lock.releaseLock(); // ปลด Lock
        return createJsonResponse({ status: "error", message: "ไม่พบรหัสสั่งซื้อนี้ในฐานข้อมูล" });
      }
      
      // แจ้งเตือนเมื่อพนักงานจัดส่งเรียบร้อย
      if (newStatus === "Delivered") {
        sendLineNotify(`🚚 [จัดส่งสำเร็จ] ออเดอร์ ${orderId} ส่งถึงมือลูกค้าเรียบร้อยแล้ว!\n👤 ปลายทาง: คุณ ${customerName}\nสถานะ: ส่งมอบสมบูรณ์`);
      } else if (newStatus === "Shipping") {
        sendLineNotify(`🚛 [เริ่มนำส่ง] ออเดอร์ ${orderId} กำลังออกจากคลังสินค้า เพื่อมุ่งหน้าไปส่งที่ลูกค้า: ${customerName}`);
      }
      
      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ status: "success", message: "อัปเดตสถานะการส่งสำเร็จ" });
    }

    // 4. การเพิ่มบทบาทผู้ใช้งานใหม่ (Admin)
    if (action === "createUser") {
      const userId = params.user_id;
      const userName = params.user_name;
      const role = params.role;
      const vehiclePlate = params.vehicle_plate || "";

      const sheet = getOrCreateSheet(ss, "Users", ["user_id", "user_name", "role"]);
      const data = sheet.getDataRange().getValues();

      // ตรวจสอบว่ารหัสผู้ใช้งานมีอยู่ซ้ำแล้วหรือไม่
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(userId).trim()) {
          lock.releaseLock(); // ปลด Lock
          return createJsonResponse({ status: "error", message: "รหัสพนักงานนี้มีอยู่แล้วในระบบ" });
        }
      }

      // บันทึกลงตาราง Users
      sheet.appendRow([userId, userName, role]);

      // หากสิทธิ์เป็นคนขับรถ ให้ไปสร้างแถวเพิ่มในชีท Logistics ด้วย
      if (role === "Driver") {
        const logSheet = getOrCreateSheet(ss, "Logistics", ["driver_id", "driver_name", "vehicle_plate", "status"]);
        logSheet.appendRow([userId, userName, vehiclePlate || "ยังไม่ระบุ", "Available"]);
      }

      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ status: "success", message: "เพิ่มบัญชีผู้ปฏิบัติงานใหม่สำเร็จ" });
    }

    // 5. การสร้างคำขออนุมัติเกี่ยวกับสินค้า (Warehouse)
    if (action === "createApprovalRequest") {
      const requestType = params.request_type;
      const productId = params.product_id;
      const details = params.details;
      const requestedBy = params.requested_by;

      const sheet = getOrCreateSheet(ss, "Approvals", ["request_id", "request_type", "product_id", "details", "requested_by", "status", "approver_id", "updated_at"]);
      
      const dateStr = Utilities.formatDate(new Date(), "GMT+7", "yyMMdd");
      const randomNum = Math.floor(1000 + Math.random() * 9000);
      const requestId = `APR-${dateStr}-${randomNum}`;
      
      sheet.appendRow([
        requestId,
        requestType,
        productId,
        typeof details === "string" ? details : JSON.stringify(details),
        requestedBy,
        "Pending",
        "",
        new Date().toISOString()
      ]);

      sendLineNotify(`⚖️ [คำขออนุมัติคลังสินค้า] คำขอ "${requestType}" รหัสสินค้า: ${productId}\n👤 ผู้ยื่น: ${requestedBy}\nกรุณาเข้าแผงควบคุมอนุมัติเพื่อพิจารณาอนุมัติ`);

      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ status: "success", request_id: requestId, message: "ยื่นคำขออนุมัติจัดเตรียมสินค้าสำเร็จ" });
    }

    // 6. การตอบรับการพิจารณาคำขออนุมัติสินค้า (Approver)
    if (action === "respondToApprovalRequest") {
      const requestId = params.request_id;
      const responseStatus = params.status;
      const approverId = params.approver_id;

      const approvalsSheet = getOrCreateSheet(ss, "Approvals", ["request_id", "request_type", "product_id", "details", "requested_by", "status", "approver_id", "updated_at"]);
      const approvalsData = approvalsSheet.getDataRange().getValues();
      let foundRequest = false;
      let requestType = "";
      let productId = "";
      let detailsStr = "";
      let rowIndex = -1;

      for (let i = 1; i < approvalsData.length; i++) {
        if (approvalsData[i][0] === requestId) {
          requestType = approvalsData[i][1];
          productId = approvalsData[i][2];
          detailsStr = approvalsData[i][3];
          rowIndex = i + 1;
          foundRequest = true;
          break;
        }
      }

      if (!foundRequest) {
        lock.releaseLock(); // ปลด Lock
        return createJsonResponse({ status: "error", message: "ไม่พบข้อมูลคำขอนี้ในประวัติ" });
      }

      if (approvalsData[rowIndex - 1][5] !== "Pending") {
        lock.releaseLock(); // ปลด Lock
        return createJsonResponse({ status: "error", message: "คำขอนี้เคยผ่านการตัดสินใจไปแล้ว" });
      }

      // บันทึกผลการอนุมัติในชีท Approvals
      approvalsSheet.getRange(rowIndex, 6).setValue(responseStatus);
      approvalsSheet.getRange(rowIndex, 7).setValue(approverId);
      approvalsSheet.getRange(rowIndex, 8).setValue(new Date().toISOString());

      // สะท้อนผลไปยังชีท Inventory จริง
      if (responseStatus === "Approved") {
        const details = JSON.parse(detailsStr);
        const invSheet = getOrCreateSheet(ss, "Inventory", ["product_id", "product_name", "stock_qty", "reorder_point", "price", "warehouse_location"]);
        const invData = invSheet.getDataRange().getValues();

        if (requestType === "Add Product") {
          let exists = false;
          for (let i = 1; i < invData.length; i++) {
            if (invData[i][0] === productId) {
              exists = true;
              break;
            }
          }
          if (exists) {
            lock.releaseLock(); // ปลด Lock
            return createJsonResponse({ status: "error", message: "อนุมัติไม่สำเร็จเนื่องจากรหัสสินค้าซ้ำ" });
          }
          invSheet.appendRow([
            productId,
            details.product_name,
            parseInt(details.stock_qty) || 0,
            parseInt(details.reorder_point) || 0,
            parseFloat(details.price) || 0,
            details.warehouse_location
          ]);
        } else if (requestType === "Edit Product") {
          let foundProd = false;
          for (let i = 1; i < invData.length; i++) {
            if (invData[i][0] === productId) {
              invSheet.getRange(i + 1, 2).setValue(details.product_name);
              invSheet.getRange(i + 1, 3).setValue(parseInt(details.stock_qty) || 0);
              invSheet.getRange(i + 1, 4).setValue(parseInt(details.reorder_point) || 0);
              invSheet.getRange(i + 1, 5).setValue(parseFloat(details.price) || 0);
              invSheet.getRange(i + 1, 6).setValue(details.warehouse_location);
              foundProd = true;
              break;
            }
          }
          if (!foundProd) {
            lock.releaseLock(); // ปลด Lock
            return createJsonResponse({ status: "error", message: "ไม่พบข้อมูลรายการสินค้านี้เพื่อแก้ไข" });
          }
        } else if (requestType === "Delete Product") {
          let foundProd = false;
          for (let i = 1; i < invData.length; i++) {
            if (invData[i][0] === productId) {
              invSheet.deleteRow(i + 1);
              foundProd = true;
              break;
            }
          }
          if (!foundProd) {
            lock.releaseLock(); // ปลด Lock
            return createJsonResponse({ status: "error", message: "ไม่พบรายการสินค้านี้เพื่อลบ" });
          }
        }
      }

      sendLineNotify(`⚖️ [ดำเนินการพิจารณาเรียบร้อย] ผลอนุมัติคำขอ ${requestId} (${requestType}): "${responseStatus === 'Approved' ? '✅ ผ่านการอนุมัติ' : '❌ ไม่อนุมัติ'}" โดย: ${approverId}`);

      lock.releaseLock(); // ปลด Lock
      return createJsonResponse({ status: "success", message: `ดำเนินการบันทึกสถานะการตัดสินใจเรียบร้อยแล้ว` });
    }
    
    lock.releaseLock(); // ปลด Lock
    return createJsonResponse({ status: "error", message: "ไม่สนับสนุนคำขอที่คุณเรียกใช้งาน" });
  } catch (error) {
    lock.releaseLock(); // ปลด Lock ปล่อยความปลอดภัยเมื่อโปรแกรม Error
    return createJsonResponse({ status: "error", message: error.toString() });
  }
}

/**
 * ฟังก์ชันเสริมช่วยอ่านตารางในชีทและส่งกลับเป็น JSON Object Array
 */
function getSheetDataAsJson(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const headers = data[0];
  const results = [];
  
  for (let i = 1; i < data.length; i++) {
    let rowObj = {};
    for (let j = 0; j < headers.length; j++) {
      rowObj[headers[j]] = data[i][j];
    }
    results.push(rowObj);
  }
  return results;
}

/**
 * สร้าง HTTP Response สำหรับส่งข้อมูลกลับเป็น JSON
 */
function createJsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ส่งข้อความแจ้งเตือนผ่าน API ของ LINE Notify
 */
function sendLineNotify(message) {
  if (!LINE_NOTIFY_TOKEN || LINE_NOTIFY_TOKEN === "ใส่_TOKEN_ตรงนี้" || LINE_NOTIFY_TOKEN === "") {
    Logger.log("ข้ามการแจ้งเตือน LINE: ยังไม่มีการเชื่อมต่อ Token");
    return;
  }
  
  const url = "https://notify-api.line.me/api/notify";
  const options = {
    method: "post",
    headers: {
      "Authorization": "Bearer " + LINE_NOTIFY_TOKEN
    },
    payload: {
      message: message
    },
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    Logger.log("LINE Notify Response: " + response.getContentText());
  } catch (error) {
    Logger.log("Error sending LINE Notify: " + error.toString());
  }
}

/**
 * ฟังก์ชันช่วยสร้างข้อมูลตัวอย่างสำหรับการทดสอบระบบทันที
 * วิธีใช้: ในหน้า Apps Script ให้เลือกฟังก์ชัน "setupSampleData" แล้วกด "Run"
 */
function setupSampleData() {
  const ss = getSpreadsheet();
  
  // 1. สร้างข้อมูลทดสอบในชีท Inventory
  let sheet = getOrCreateSheet(ss, "Inventory", ["product_id", "product_name", "stock_qty", "reorder_point", "price", "warehouse_location"]);
  sheet.clear();
  sheet.appendRow(["product_id", "product_name", "stock_qty", "reorder_point", "price", "warehouse_location"]);
  sheet.appendRow(["PRD-001", "อาหารหมู โตมงคลสูตร 1", 150, 20, 450, "Zone A1"]);
  sheet.appendRow(["PRD-002", "หัวอาหารไก่ไข่ ไฮเกรด", 80, 15, 580, "Zone B2"]);
  sheet.appendRow(["PRD-003", "ปุ๋ยยูเรีย ตราโตมงคล", 12, 15, 850, "Zone C1"]); // สต็อก 12 จะน้อยกว่า Reorder Point 15 (จะขึ้นสถานะเตือน)

  // 2. สร้างข้อมูลทดสอบในชีท Orders
  sheet = getOrCreateSheet(ss, "Orders", ["order_id", "order_date", "customer_name", "delivery_address", "product_id", "order_qty", "driver_id", "status", "last_location", "updated_at", "photo_url", "signature_url"]);
  sheet.clear();
  sheet.appendRow(["order_id", "order_date", "customer_name", "delivery_address", "product_id", "order_qty", "driver_id", "status", "last_location", "updated_at", "photo_url", "signature_url"]);
  sheet.appendRow(["TMK-260530-9999", "2026-05-30", "คุณมานี มีสุข (หนองคาย)", "456 ต.ในเมือง อ.เมือง จ.หนองคาย", "PRD-001", 10, "DRV-01", "Pending", "", new Date().toISOString(), "", ""]);

  // 3. สร้างข้อมูลทดสอบในชีท Logistics
  sheet = getOrCreateSheet(ss, "Logistics", ["driver_id", "driver_name", "vehicle_plate", "status"]);
  sheet.clear();
  sheet.appendRow(["driver_id", "driver_name", "vehicle_plate", "status"]);
  sheet.appendRow(["DRV-01", "นายสมชาย นำทาง", "บก-1111 หนองคาย", "Available"]);
  sheet.appendRow(["DRV-02", "นายสมพร ยอดคนรถ", "บก-2222 หนองคาย", "Available"]);
  sheet.appendRow(["DRV-03", "นายโตมงคล รักบริการ", "บก-3333 หนองคาย", "Maintenance"]);

  // 4. สร้างข้อมูลทดสอบในชีท Users
  sheet = getOrCreateSheet(ss, "Users", ["user_id", "user_name", "role"]);
  sheet.clear();
  sheet.appendRow(["user_id", "user_name", "role"]);
  sheet.appendRow(["123456", "แอดมิน สมเจต", "Admin"]);
  sheet.appendRow(["usr-warehouse", "พนักงานคลัง สมศักดิ์", "Warehouse"]);
  sheet.appendRow(["usr-driver", "คนรถ สมชาย", "Driver"]);
  sheet.appendRow(["usr-approver", "ผู้อนุมัติ วิชัย", "Approver"]);

  // 5. สร้างข้อมูลทดสอบในชีท Approvals
  sheet = getOrCreateSheet(ss, "Approvals", ["request_id", "request_type", "product_id", "details", "requested_by", "status", "approver_id", "updated_at"]);
  sheet.clear();
  sheet.appendRow(["request_id", "request_type", "product_id", "details", "requested_by", "status", "approver_id", "updated_at"]);
  sheet.appendRow([
    "APR-260530-1111", 
    "Add Product", 
    "PRD-004", 
    JSON.stringify({product_name: "แกลบดิบ บรรจุกระสอบ", stock_qty: 200, reorder_point: 30, price: 80, warehouse_location: "Zone D1"}), 
    "usr-warehouse", 
    "Pending", 
    "", 
    new Date().toISOString()
  ]);
  
  Logger.log("สร้างข้อมูลทดสอบจำลองเสร็จสมบูรณ์เรียบร้อยแล้ว!");
}
