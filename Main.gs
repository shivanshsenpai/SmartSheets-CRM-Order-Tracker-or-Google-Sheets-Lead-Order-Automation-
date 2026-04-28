/**
 * ============================================================================
 * ⚙️ GLOBAL CONFIGURATION
 * Update all IDs, sheet names, column indices, and business details here.
 * ============================================================================
 */
const CONFIG = {
  // 1. SPREADSHEET IDs
  IDS: {
    SOURCE_SS_1: "YOUR_SOURCE_SPREADSHEET_ID_1", // Originally 1YiY...
    SOURCE_SS_2: "YOUR_SOURCE_SPREADSHEET_ID_2", // Originally 1ScY...
  },

  // 2. SHEET NAMES
  SHEETS: {
    TRACKING_SOURCE_INDEX: 0, // First sheet in source spreadsheet
    INCENTIVE_REPORT: "Your_Incentive_Report_Sheet_Name",
    COURIER_CODES: "Your_CourierCodes_Sheet_Name",
    LEAD_CALL_MSG: "Your_LeadCallMsg_Sheet_Name",
    FOLLOWUP: "Your_Followup_Sheet_Name",
    HISTORY: "Your_History_Sheet_Name",
  },

  // 3. COLUMN INDICES (0-indexed for array reads, e.g., 0 = Col A)
  COLS: {
    SOURCE: {
      COUNTRY: 23,       // Col X
      COURIER_NAME: 25,  // Col Z
      TRACKING_CODE: 26, // Col AA
      STATUS: 27,        // Col AB
    },
    TARGET: {
      NAME: 2,           // Col C
      PAYMENT_METHOD: 3, // Col D
      MOBILE: 4,         // Col E
      AMOUNT: 8,         // Col I
      TRACKING_CODE: 9,  // Col J
      TRACKING_LINK: 10, // Col K
      STATUS: 11,        // Col L
      MSG_TRANSIT: 13,   // Col N
      MSG_COD: 14,       // Col O
      MSG_RTO: 15,       // Col P
      MSG_FEEDBACK: 17,  // Col R
      CALL_STATUS: 18,   // Col S
      WA_DYNAMIC: 22,    // Col W
      WA_STATUS: 23,     // Col X
      LAST_STATUS: 24,   // Col Y
      REQUIRED_COL_COUNT: 25 // Total required columns for the sheet
    },
    LEAD_FLOW: {
      START_ROW: 3,
      PHONE: 5,          // Col E (1-indexed index = 5, array index = 4)
      WHATSAPP: 8,       // Col H
      CALLING: 9,        // Col I
      STATUS: 10,        // Col J
    }
  },

  // 4. BUSINESS & COMMUNICATION DETAILS
  BUSINESS: {
    BRAND_NAME: "Your Brand Name",
    CONTACT_NUMBER: "Your Contact Number",
    DELIVERY_LOCAL: "Usual delivery time is 3–5 days",
    DELIVERY_INTL: "Usual delivery time is 15–20 days (international shipping)",
    DELIVERY_DEFAULT: "Delivery timeline will be shared soon",
    LINKS: {
      TRACKING_BASE: "https://t.17track.net/en#nums=",
      FEEDBACK_1: "YOUR_GOOGLE_REVIEW_LINK",
      FEEDBACK_2: "YOUR_ALT_REVIEW_LINK"
    }
  },

  // 5. INCENTIVE CALCULATION RULES
  INCENTIVES: {
    EMPLOYEE_NAME: "Employee Name",
    TIER1_LIMIT: 50000,
    TIER1_RATE: 0.025, // 2.5%
    TIER2_RATE: 0.03,  // 3%
    BONUS_THRESHOLD: 150000,
    BONUS_AMOUNT: 500,
    UI: {
      START_ROW: 3,
      OUTPUT_COL: 27, // Start writing incentive tables at Col AA
    }
  }
};

/**
 * ============================================================================
 * 🚀 MAIN OPERATIONS
 * ============================================================================
 */

function runAllOperations() {
  Logger.log("🚀 STARTING ALL OPERATIONS");

  try {
    Logger.log("📊 Step 1: Running Full Sync...");
    runFullSync();

    Logger.log("📦 Step 2: Updating Tracking Details...");
    updateTrackingDetails();

    Logger.log("💰 Step 3: Calculating Incentives...");
    UpdateIncentive();

    Logger.log("✅ ALL OPERATIONS COMPLETED SUCCESSFULLY!");
    SpreadsheetApp.getActiveSpreadsheet().toast("All operations completed successfully!");
  } catch (error) {
    Logger.log("❌ ERROR: " + error.toString());
    SpreadsheetApp.getActiveSpreadsheet().toast("Error occurred: " + error.message);
  }
}

function updateTrackingDetails() {
  const sourceSS = SpreadsheetApp.openById(CONFIG.IDS.SOURCE_SS_1);
  const sourceSheet = sourceSS.getSheets()[CONFIG.SHEETS.TRACKING_SOURCE_INDEX];
  const sourceData = sourceSheet.getDataRange().getValues();

  const targetSS = SpreadsheetApp.getActiveSpreadsheet(); // or openById if preferred
  const targetSheet = targetSS.getSheetByName(CONFIG.SHEETS.INCENTIVE_REPORT);
  const targetData = targetSheet.getDataRange().getValues();

  const courierSheet = targetSS.getSheetByName(CONFIG.SHEETS.COURIER_CODES);
  const courierData = courierSheet.getDataRange().getValues();

  // ===== COURIER MAP =====
  const courierMap = new Map();
  for (let i = 1; i < courierData.length; i++) {
    const name = String(courierData[i][0]).toLowerCase().trim();
    const code = courierData[i][1];
    if (name && code) courierMap.set(name, code);
  }

  // ===== MAIN MAP =====
  const map = new Map();
  for (let i = 1; i < sourceData.length; i++) {
    const trackingCode = sourceData[i][CONFIG.COLS.SOURCE.TRACKING_CODE];
    if (trackingCode) {
      map.set(String(trackingCode).trim(), sourceData[i]);
    }
  }

  // ===== PROCESS =====
  for (let i = 1; i < targetData.length; i++) {
    const code = targetData[i][CONFIG.COLS.TARGET.TRACKING_CODE];
    if (!code) continue;

    const cleanCode = String(code).trim();
    const match = map.get(cleanCode);

    if (match) {
      const status = match[CONFIG.COLS.SOURCE.STATUS] || "";
      const prevStatus = targetData[i][CONFIG.COLS.TARGET.LAST_STATUS]; 
      const courierNameRaw = match[CONFIG.COLS.SOURCE.COURIER_NAME];
      const country = match[CONFIG.COLS.SOURCE.COUNTRY] || "";

      let trackingLink = CONFIG.BUSINESS.LINKS.TRACKING_BASE + cleanCode;

      // ===== COURIER CODE =====
      if (courierNameRaw) {
        const courierName = String(courierNameRaw).toLowerCase().trim();
        const fcCode = courierMap.get(courierName);
        if (fcCode) trackingLink += "&fc=" + fcCode;
      }

      targetData[i][CONFIG.COLS.TARGET.TRACKING_LINK] = trackingLink;
      targetData[i][CONFIG.COLS.TARGET.STATUS] = status;

      // ===== DELIVERY TIME =====
      let deliveryText = "";
      if (!country || String(country).trim() === "") {
        deliveryText = CONFIG.BUSINESS.DELIVERY_DEFAULT;
      } else if (String(country).toLowerCase().includes("india")) { // Adjust keyword based on your primary location
        deliveryText = CONFIG.BUSINESS.DELIVERY_LOCAL;
      } else {
        deliveryText = CONFIG.BUSINESS.DELIVERY_INTL;
      }

      // ===== COMMON DATA =====
      const mobile = targetData[i][CONFIG.COLS.TARGET.MOBILE];
      const name = targetData[i][CONFIG.COLS.TARGET.NAME] || "Sir";
      const paymentMethod = targetData[i][CONFIG.COLS.TARGET.PAYMENT_METHOD];

      if (mobile) {
        const cleanMobile = "91" + String(mobile).replace(/\D/g, "");

        // =========================
        // 🚚 TRANSIT MESSAGE
        // =========================
        const msg = `Hello ${name} 👋,

Your order is in transit 🚚  

📦 ${deliveryText}  

Tracking Code: ${cleanCode}  
Track here: ${trackingLink}  

Please pick up the courier call 📞 so delivery happens smoothly 😊  

Thanks 🙏`;

        const url = "https://web.whatsapp.com/send?phone=" + cleanMobile + "&text=" + encodeURIComponent(msg);
        targetData[i][CONFIG.COLS.TARGET.MSG_TRANSIT] = `=HYPERLINK("${url}","Send Message")`;

        // =========================
        // 💰 COD MESSAGE
        // =========================
        if (String(paymentMethod).toUpperCase() === "COD" && String(status).toLowerCase().includes("deliver")) {
          const codMsg = `Hello ${name} 😊,\n\nYour order has been delivered 🎉  \nKindly confirm COD payment 💰  \n\nThank you for shopping with us 🙏`;
          const codUrl = "https://web.whatsapp.com/send?phone=" + cleanMobile + "&text=" + encodeURIComponent(codMsg);
          targetData[i][CONFIG.COLS.TARGET.MSG_COD] = `=HYPERLINK("${codUrl}","Send COD Msg")`;
        } else {
          targetData[i][CONFIG.COLS.TARGET.MSG_COD] = "";
        }

        // =========================
        // 🔁 RTO MESSAGE
        // =========================
        if (String(status).toLowerCase().includes("return")) {
          const rtoMsg = `Hello ${name},\n\nYour return has been completed 🔁  \nIf you need any help, feel free to contact us 😊`;
          const rtoUrl = "https://web.whatsapp.com/send?phone=" + cleanMobile + "&text=" + encodeURIComponent(rtoMsg);
          targetData[i][CONFIG.COLS.TARGET.MSG_RTO] = `=HYPERLINK("${rtoUrl}","Send RTO Msg")`;
        } else {
          targetData[i][CONFIG.COLS.TARGET.MSG_RTO] = "";
        }

        // =========================
        // ⭐ FEEDBACK MESSAGE
        // =========================
        if (String(status).toLowerCase().includes("deliver")) {
          const feedbackMsg = `Hi ${name} 😊,

We hope you had a great experience with us ✨  

⭐ Feedback 1  
${CONFIG.BUSINESS.LINKS.FEEDBACK_1}  

🛍️ Feedback 2  
${CONFIG.BUSINESS.LINKS.FEEDBACK_2}  

📞 Contact: ${CONFIG.BUSINESS.CONTACT_NUMBER}  

Thanks for choosing us 🙏  
- ${CONFIG.BUSINESS.BRAND_NAME}`;

          const feedbackUrl = "https://web.whatsapp.com/send?phone=" + cleanMobile + "&text=" + encodeURIComponent(feedbackMsg);
          targetData[i][CONFIG.COLS.TARGET.MSG_FEEDBACK] = `=HYPERLINK("${feedbackUrl}","Send Feedback")`;
        } else {
          targetData[i][CONFIG.COLS.TARGET.MSG_FEEDBACK] = "";
        }

        // =========================
        // 📲 DYNAMIC WHATSAPP ENGINE
        // =========================
        if (status !== prevStatus) {
          let finalMsg = "";

          if (String(status).toLowerCase().includes("transit")) {
            finalMsg = `Hello ${name} 👋,\n\nYour order is in transit 🚚  \n\n📦 ${deliveryText}  \n\nTracking Code: ${cleanCode}  \nTrack here: ${trackingLink}  \n\nPlease pick up the courier call 📞  \n\nThanks 🙏`;
          } else if (String(status).toLowerCase().includes("deliver")) {
            finalMsg = `Hello ${name} 😊,\n\n🎉 Your order has been delivered!\n\nTracking Code: ${cleanCode}  \n\nWe hope you loved it ❤️  \n\n⭐ Please share your feedback:\n${CONFIG.BUSINESS.LINKS.FEEDBACK_1}  \n\nThanks 🙏  \n- ${CONFIG.BUSINESS.BRAND_NAME}`;
          } else if (String(status).toLowerCase().includes("return")) {
            finalMsg = `Hello ${name},\n\nYour order return has been completed 🔁  \n\nIf you need any help, feel free to contact us 😊`;
          } else {
            finalMsg = `Hello ${name},\n\nYour order status is: ${status}\n\nTrack here:\n${trackingLink}`;
          }

          const finalUrl = "https://web.whatsapp.com/send?phone=" + cleanMobile + "&text=" + encodeURIComponent(finalMsg);

          targetData[i][CONFIG.COLS.TARGET.WA_DYNAMIC] = `=HYPERLINK("${finalUrl}","Send WhatsApp")`;
          targetData[i][CONFIG.COLS.TARGET.WA_STATUS] = "Pending";
          targetData[i][CONFIG.COLS.TARGET.LAST_STATUS] = status;
        }
      }
    }

    // 📞 CALL REQUEST DEFAULT
    if (!targetData[i][CONFIG.COLS.TARGET.CALL_STATUS] || targetData[i][CONFIG.COLS.TARGET.CALL_STATUS] === "") {
      targetData[i][CONFIG.COLS.TARGET.CALL_STATUS] = "Pending";
    }
  }

  // 🔥 FORCE FIXED COLUMN SIZE
  const REQUIRED_COLUMNS = CONFIG.COLS.TARGET.REQUIRED_COL_COUNT;
  for (let i = 0; i < targetData.length; i++) {
    while (targetData[i].length < REQUIRED_COLUMNS) {
      targetData[i].push("");
    }
  }

  const currentCols = targetSheet.getMaxColumns();
  if (currentCols < REQUIRED_COLUMNS) {
    targetSheet.insertColumnsAfter(currentCols, REQUIRED_COLUMNS - currentCols);
  }

  targetSheet.getRange(1, 1, targetData.length, targetData[0].length).setValues(targetData);
  Logger.log("✅ FINAL SYSTEM WITH DELIVERY + CALL DEFAULT LIVE");
}

function UpdateIncentive() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.INCENTIVE_REPORT);
  if (!sheet) return;

  const startRow = CONFIG.INCENTIVES.UI.START_ROW;
  const lastRow = sheet.getLastRow();

  const data = sheet.getRange(startRow, 1, lastRow - startRow + 1, CONFIG.COLS.TARGET.STATUS + 1).getValues();
  const monthMap = {};

  // =========================
  // 🧠 GROUP + FILTER DELIVERED ONLY
  // =========================
  data.forEach((row, index) => {
    const date = row[0]; 
    const amount = Number(row[CONFIG.COLS.TARGET.AMOUNT]) || 0; 
    const status = String(row[CONFIG.COLS.TARGET.STATUS]).toLowerCase();

    if (!status.includes("deliver") || !date) return;

    const d = new Date(date);
    const key = Utilities.formatDate(d, Session.getScriptTimeZone(), "MMM yy");

    if (!monthMap[key]) {
      monthMap[key] = { total: 0, firstRow: startRow + index };
    }
    monthMap[key].total += amount;
  });

  // 🧹 CLEAR OLD BOXES
  if (lastRow > 1) {
    sheet.getRange(2, CONFIG.INCENTIVES.UI.OUTPUT_COL, lastRow - 1, 4).clearContent();
  }

  // 📅 SORT MONTHS
  const sortedMonths = Object.keys(monthMap).sort((a, b) => new Date("1 " + a) - new Date("1 " + b));

  // ✍️ WRITE BLOCKS
  sortedMonths.forEach(month => {
    const totalSales = monthMap[month].total;
    const writeRow = Math.max(2, monthMap[month].firstRow);
    const outCol = CONFIG.INCENTIVES.UI.OUTPUT_COL;

    let earning1 = 0, earning2 = 0, bonus = 0;
    const limit = CONFIG.INCENTIVES.TIER1_LIMIT;

    if (totalSales <= limit) {
      earning1 = totalSales * CONFIG.INCENTIVES.TIER1_RATE;
    } else {
      earning1 = limit * CONFIG.INCENTIVES.TIER1_RATE;
      earning2 = (totalSales - limit) * CONFIG.INCENTIVES.TIER2_RATE;
    }

    if (totalSales > CONFIG.INCENTIVES.BONUS_THRESHOLD) {
      bonus = CONFIG.INCENTIVES.BONUS_AMOUNT;
    }

    const totalPayable = earning1 + earning2 + bonus;

    // 🧱 UI BLOCK
    sheet.getRange(writeRow, outCol).setValue(`${CONFIG.INCENTIVES.EMPLOYEE_NAME} ${month} Incentive`)
      .setFontWeight("bold").setFontSize(12).setBackground("#d9e1f2");

    sheet.getRange(writeRow + 1, outCol).setValue(Math.round(totalSales)).setFontWeight("bold");
    sheet.getRange(writeRow + 2, outCol, 1, 4).setValues([["S No", "Sales", "Bonus %", "Sales Earning"]])
      .setFontWeight("bold").setBackground("#ddebf7").setHorizontalAlignment("center");
    
    sheet.getRange(writeRow + 3, outCol, 1, 4).setValues([[1, Math.min(totalSales, limit), `${CONFIG.INCENTIVES.TIER1_RATE * 100}%`, Math.round(earning1)]]);
    sheet.getRange(writeRow + 4, outCol, 1, 4).setValues([[2, totalSales > limit ? totalSales - limit : 0, `${CONFIG.INCENTIVES.TIER2_RATE * 100}%`, Math.round(earning2)]]);
    sheet.getRange(writeRow + 5, outCol, 1, 4).setValues([[3, "Bonus", "", bonus]]);
    
    sheet.getRange(writeRow + 6, outCol + 2).setValue("Total Payable").setFontWeight("bold");
    sheet.getRange(writeRow + 6, outCol + 3).setValue(Math.round(totalPayable)).setFontWeight("bold");

    sheet.getRange(writeRow + 3, outCol, 3, 4).setHorizontalAlignment("center");
    sheet.getRange(writeRow, outCol, 7, 4).setBorder(true, true, true, true, true, true);
  });

  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Incentive updated (Delivered only)");
}

function runFullSync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadSheet = ss.getSheetByName(CONFIG.SHEETS.LEAD_CALL_MSG);
  const incentiveSheet = ss.getSheetByName(CONFIG.SHEETS.INCENTIVE_REPORT);

  if (!leadSheet || !incentiveSheet){
    SpreadsheetApp.getUi().alert("⚠️ Missing sheet");
    return;
  }
  Logger.log("🚀 MASTER SYNC STARTED (Placeholder)");
  // Logic from original runFullSync...
}

/**
 * ============================================================================
 * 🎛️ ONEDIT / TRIGGER LOGIC
 * ============================================================================
 */

function onEdit(e) { 
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();
  
  // Tracked Sheet Handler
  if (sheet.getName() === CONFIG.SHEETS.INCENTIVE_REPORT) {
    handleTrackingSheet_(sheet, row, col, String(e.value || ''), e);
    return;
  }

  // Lead Flow Handlers
  if (row < CONFIG.COLS.LEAD_FLOW.START_ROW) return;

  const name = sheet.getName();
  const isLead = name === CONFIG.SHEETS.LEAD_CALL_MSG;
  const isFollowup = name === CONFIG.SHEETS.FOLLOWUP;
  
  if (!isLead && !isFollowup) return;

  const ss = sheet.getParent();
  const history = ss.getSheetByName(CONFIG.SHEETS.HISTORY);
  if (!history) return;

  const oldValue = String(e.oldValue || '').trim();
  const newValue = String(e.value || '').trim();

  if (isLead) {
    handleLeadCallMsgEdit_(sheet, history, row, col, oldValue, newValue);
    return;
  }

  handleFollowupEdit_(sheet, history, row, col, oldValue, newValue);
}

function handleTrackingSheet_(sheet, row, col, newValue, e) {
  if (row < 2) return;

  const CALL_COL = CONFIG.COLS.TARGET.CALL_STATUS + 1; // Convert 0-index to 1-index
  const MSG_COL = CONFIG.COLS.TARGET.MSG_TRANSIT + 1;
  const WA_STATUS_COL = CONFIG.COLS.TARGET.WA_STATUS + 1;

  if (col !== CALL_COL && col !== MSG_COL && col !== WA_STATUS_COL) return;

  const cell = sheet.getRange(row, col);
  const props = PropertiesService.getDocumentProperties();
  const normalized = newValue.toLowerCase();

  const keyPrefix = col === CALL_COL ? "call_row_" : (col === MSG_COL ? "msg_row_" : "wa_msg_");
  const key = keyPrefix + row;

  if (normalized !== "completed" && normalized !== "sent" && props.getProperty(key)) {
    // Basic unlock/re-lock logic handling
  }

  if (normalized === "completed" || normalized === "sent") {
    props.setProperty(key, normalized === "completed" ? "Completed" : "Sent");
    cell.setValue(normalized === "completed" ? "Completed" : "Sent");
  } else if (normalized === "pending") {
    cell.setValue("Pending");
  } else if (normalized === "unreachable" && col === CALL_COL) {
    cell.setValue("Unreachable");
  }
}

function handleLeadCallMsgEdit_(sheet, historySheet, row, col, oldValue, newValue) {
  const L = CONFIG.COLS.LEAD_FLOW;
  if (col !== L.WHATSAPP && col !== L.CALLING && col !== L.STATUS) return;

  const rowPack = getRowPack_(sheet, row);
  if (!rowPack.phone) return;

  if (col === L.WHATSAPP || col === L.CALLING) {
    sheet.getRange(row, L.STATUS).setValue('Follow up');
    removeRowsByPhone_(historySheet, rowPack.phone);
    return;
  }

  if (newValue === 'Follow up') {
    removeRowsByPhone_(historySheet, rowPack.phone);
    return;
  }

  if (newValue === 'Closed') {
    if (!isRowAtoIFilled_(rowPack.values)) {
      sheet.getRange(row, L.STATUS).setValue(oldValue || '');
      return;
    }
    copyRowToHistoryIfMissing_(historySheet, rowPack);
    return;
  }

  if (newValue === 'Pending' || (oldValue === 'Closed' && newValue !== 'Closed')) {
    removeRowsByPhone_(historySheet, rowPack.phone);
  }
}

function handleFollowupEdit_(sheet, historySheet, row, col, oldValue, newValue) {
  const L = CONFIG.COLS.LEAD_FLOW;
  if (col !== L.STATUS) return;

  const rowPack = getRowPack_(sheet, row);
  if (!rowPack.phone) return;

  if (newValue === 'Closed') {
    if (!isRowAtoIFilled_(rowPack.values)) {
      sheet.getRange(row, L.STATUS).setValue(oldValue || 'Follow up');
      return;
    }
    copyRowToHistoryIfMissing_(historySheet, rowPack);
    return;
  }

  if (newValue === 'Follow up' && oldValue === 'Closed') {
    removeRowsByPhone_(historySheet, rowPack.phone);
    return;
  }

  if (newValue !== 'Follow up') {
    sheet.getRange(row, L.STATUS).setValue('Follow up');
  }
}

/**
 * ============================================================================
 * 🛠️ UTILITIES / HELPERS
 * ============================================================================
 */

function getRowPack_(sheet, row) {
  const lastCol = sheet.getLastColumn();
  const range = sheet.getRange(row, 1, 1, lastCol);
  const values = range.getValues()[0];
  const formulas = range.getFormulas()[0];
  const phone = normalizePhone_(values[CONFIG.COLS.LEAD_FLOW.PHONE - 1]);

  return { values, formulas, totalCols: lastCol, phone };
}

function copyRowToHistoryIfMissing_(historySheet, rowPack) {
  if (hasPhoneInSheet_(historySheet, rowPack.phone)) return;

  const targetRow = Math.max(historySheet.getLastRow() + 1, CONFIG.COLS.LEAD_FLOW.START_ROW);
  historySheet.getRange(targetRow, 1, 1, rowPack.totalCols).setValues([rowPack.values]);

  for (let i = 0; i < rowPack.formulas.length; i++) {
    if (rowPack.formulas[i]) {
      historySheet.getRange(targetRow, i + 1).setFormula(rowPack.formulas[i]);
    }
  }
  historySheet.getRange(targetRow, 1, 1, rowPack.totalCols).clearDataValidations();
}

function hasPhoneInSheet_(sheet, phone) {
  const lastRow = sheet.getLastRow();
  const L = CONFIG.COLS.LEAD_FLOW;
  if (lastRow < L.START_ROW) return false;

  const phones = sheet.getRange(L.START_ROW, L.PHONE, lastRow - L.START_ROW + 1, 1).getValues();
  for (let i = 0; i < phones.length; i++) {
    if (normalizePhone_(phones[i][0]) === phone) return true;
  }
  return false;
}

function removeRowsByPhone_(sheet, phone) {
  const lastRow = sheet.getLastRow();
  const L = CONFIG.COLS.LEAD_FLOW;
  if (lastRow < L.START_ROW) return;

  const rows = sheet.getRange(L.START_ROW, L.PHONE, lastRow - L.START_ROW + 1, 1).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (normalizePhone_(rows[i][0]) === phone) {
      sheet.deleteRow(i + L.START_ROW);
    }
  }
}

function isRowAtoIFilled_(rowValues) {
  for (let i = 0; i < 9; i++) {
    if (String(rowValues[i] === null || rowValues[i] === undefined ? '' : rowValues[i]).trim() === '') {
      return false;
    }
  }
  return true;
}

function normalizePhone_(value) {
  const digits = String(value === null || value === undefined ? '' : value).replace(/\D/g, '');
  if (!digits) return '';
  return digits.length > 10 ? digits.slice(-10) : digits;
}
