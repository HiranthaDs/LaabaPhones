// LAABA PHONES SHOP - උසස් පසුබිම් කේතය (ADVANCED BACKEND)
const INVENTORY_SHEET_ID = '1DLrgwPog53QtE6-jNh9RR02WaEcIEq5eEYL2xiasGWQ';
const CLIENT_SHEET_ID = '1qJaJNjNB7EML6GQqvAGEblRiAGMfevKaTG6bVYMrh-0';

const INV_HEADERS = ["Select Phone or item", "IMEI or Item Code", "Brand", "Model", "Specs", "Color", "Price", "Category", "Status", "Quantity", "Notes"];

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    
    // ---------------------------------------------------------
    // 1. පිටවීම (ඉන්වොයිසි උත්පාදනය) - CHECKOUT
    // ---------------------------------------------------------
    if (action === 'checkout') {
      const { items, client, invoiceId, paymentMethod, total, totalQty } = payload;
      const soldDate = new Date().toLocaleString(); 
      
      const inventoryDoc = SpreadsheetApp.openById(INVENTORY_SHEET_ID);
      const inventorySheet = inventoryDoc.getSheets()[0];
      const inventoryData = inventorySheet.getDataRange().getValues();
      
      // දෝෂ වළක්වා ගැනීම සඳහා ශීර්ෂවල ඇති හිස්තැන් ඉවත් කිරීම (Fix for starting column error)
      const headers = inventoryData[0].map(h => String(h).trim());
      
      const imeiColIdx = headers.indexOf("IMEI or Item Code");
      const statusColIdx = headers.indexOf("Status");
      const qtyColIdx = headers.indexOf("Quantity");
      const notesColIdx = headers.indexOf("Notes");
      
      // තොග ප්‍රමාණ යාවත්කාලීන කිරීම
      items.forEach(cartItem => {
        for (let i = 1; i < inventoryData.length; i++) {
          let rowImei = String(inventoryData[i][imeiColIdx]).trim();
          if (rowImei === String(cartItem["IMEI or Item Code"]).trim()) {
            
            let currentQty = parseInt(inventoryData[i][qtyColIdx]) || 0;
            let newQty = currentQty - cartItem.cartQty;
            if (newQty < 0) newQty = 0;
            
            // තීරු දර්ශකය 0 ට වඩා විශාල බව තහවුරු කිරීම
            if (qtyColIdx >= 0) inventorySheet.getRange(i + 1, qtyColIdx + 1).setValue(newQty);
            
            if (newQty === 0 && statusColIdx >= 0) {
              inventorySheet.getRange(i + 1, statusColIdx + 1).setValue("sold");
            }
            
            // පේළි බිඳීම් නොමැතිව නව සටහන දැඩි ලෙස හැඩතල ගැන්වීම
            let newNote = `Sold on: ${soldDate} | Inv: ${invoiceId} | P2P: ${cartItem.warranty.p2p} | Bat: ${cartItem.warranty.battery} | SW: ${cartItem.warranty.software}`;
            
            let currentNotes = notesColIdx >= 0 ? (inventoryData[i][notesColIdx] || "").toString().replace(/\r?\n|\r/g, ' ') : "";
            let updatedNotes = currentNotes ? currentNotes + " | " + newNote : newNote;
            
            if (notesColIdx >= 0) inventorySheet.getRange(i + 1, notesColIdx + 1).setValue(updatedNotes);
            break; 
          }
        }
      });
      
      // ගනුදෙනුකරු පත්‍රය යාවත්කාලීන කිරීම
      const clientDoc = SpreadsheetApp.openById(CLIENT_SHEET_ID);
      const clientSheet = clientDoc.getSheets()[0];
      
      client.invoiceId = invoiceId;
      client.date = soldDate;
      client.paymentMethod = paymentMethod;
      client.totalPrice = total;
      client.totalQuantity = totalQty;
      client.purchasedItems = items; 
      
      // JSON වෙතින් පේළි බිඳීම් සම්පූර්ණයෙන්ම ඉවත් කිරීම
      const jsonString = JSON.stringify(client).replace(/\r?\n|\r/g, '');
      clientSheet.appendRow([jsonString]);
      
      return successResponse("ඉන්වොයිසිය ජනනය කර දත්ත ගබඩාව යාවත්කාලීන කරන ලදී.");
    }
    
    // ---------------------------------------------------------
    // 2. තොග අයිතමයක් එක් කිරීම - ADD INVENTORY ITEM
    // ---------------------------------------------------------
    else if (action === 'add_item') {
      const item = payload.item;
      const inventoryDoc = SpreadsheetApp.openById(INVENTORY_SHEET_ID);
      const inventorySheet = inventoryDoc.getSheets()[0];
      
      const safeNotes = (item["Notes"] || "").toString().replace(/\r?\n|\r/g, ' ');
      const rowData = [
        item["Select Phone or item"] || "",
        item["IMEI or Item Code"] || "",
        item["Brand"] || "",
        item["Model"] || "",
        item["Specs"] || "",
        item["Color"] || "",
        item["Price"] || "",
        item["Category"] || "",
        item["Status"] || "available",
        item["Quantity"] || "1",
        safeNotes
      ];
      
      inventorySheet.appendRow(rowData);
      return successResponse("අයිතමය සාර්ථකව එක් කරන ලදී.");
    }
    
    // ---------------------------------------------------------
    // 3. තොග අයිතමයක් යාවත්කාලීන කිරීම - UPDATE INVENTORY ITEM
    // ---------------------------------------------------------
    else if (action === 'update_item') {
      const item = payload.item;
      const targetImei = String(item["IMEI or Item Code"]).trim();
      
      const inventoryDoc = SpreadsheetApp.openById(INVENTORY_SHEET_ID);
      const inventorySheet = inventoryDoc.getSheets()[0];
      const inventoryData = inventorySheet.getDataRange().getValues();
      const headers = inventoryData[0].map(h => String(h).trim());
      const imeiColIdx = headers.indexOf("IMEI or Item Code");
      
      if (imeiColIdx === -1) throw new Error("IMEI තීරුව සොයාගත නොහැක.");
      
      for (let i = 1; i < inventoryData.length; i++) {
        if (String(inventoryData[i][imeiColIdx]).trim() === targetImei) {
          headers.forEach((header, index) => {
             let val = item[header] || "";
             if (header === "Notes") val = val.toString().replace(/\r?\n|\r/g, ' '); 
             inventorySheet.getRange(i + 1, index + 1).setValue(val);
          });
          return successResponse("අයිතමය සාර්ථකව යාවත්කාලීන කරන ලදී.");
        }
      }
      throw new Error("යාවත්කාලීන කිරීමට අයිතමය සොයාගත නොහැක.");
    }

    // ---------------------------------------------------------
    // 4. තොග අයිතමයක් මකා දැමීම - DELETE INVENTORY ITEM
    // ---------------------------------------------------------
    else if (action === 'delete_item') {
      const targetImei = String(payload.imei).trim();
      
      const inventoryDoc = SpreadsheetApp.openById(INVENTORY_SHEET_ID);
      const inventorySheet = inventoryDoc.getSheets()[0];
      const inventoryData = inventorySheet.getDataRange().getValues();
      const headers = inventoryData[0].map(h => String(h).trim());
      const imeiColIdx = headers.indexOf("IMEI or Item Code");
      
      if (imeiColIdx === -1) throw new Error("IMEI තීරුව සොයාගත නොහැක.");
      
      for (let i = 1; i < inventoryData.length; i++) {
        if (String(inventoryData[i][imeiColIdx]).trim() === targetImei) {
          inventorySheet.deleteRow(i + 1);
          return successResponse("අයිතමය සාර්ථකව මකා දමන ලදී.");
        }
      }
      throw new Error("මකා දැමීමට අයිතමය සොයාගත නොහැක.");
    }
    
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: "නොදන්නා ක්‍රියාවකි" })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: error.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function successResponse(msg) {
    return ContentService.createTextOutput(JSON.stringify({ success: true, message: msg })).setMimeType(ContentService.MimeType.JSON);
}

function doOptions(e) {
  return ContentService.createTextOutput("").setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*")
    .setHeader("Access-Control-Allow-Methods", "POST, GET, OPTIONS")
    .setHeader("Access-Control-Allow-Headers", "Content-Type");
}