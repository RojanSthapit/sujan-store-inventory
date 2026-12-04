/**
 * Revision History:
 * - 2026-12-04: Added Journal Voucher support (Journal sheet, mode=journal, mode=report_data,
 *               add_journal, delete_journal), Auto JV generation inside add_sale + sync_sold_jvs,
 *               Cash / Bank / Receivable (with Party Details in Sold Cols R:S -> Cash in Hand,
 *               Bank Account, Accounts Receivable — Party), included SettleDate (Col Q),
 *               fixed add_sale Profit formula (=H-F*D) for multi-quantity sales, and made
 *               add_sale/update_sale and add_journal/update_journal edit existing rows in place.
 */
const INV_ACCESS_PIN = "";
const INV_SHEET_NAME = "Sheet1";
const INV_SOLD_SHEET_NAME = "Sold";
const INV_JOURNAL_SHEET_NAME = "Journal";
const INV_DRIVE_FOLDER_ID = "1-4hk_FmRbfv6MCCA2LWbcdBhT7dkduq8";

function invCheckPin_(pin) {
  if (!INV_ACCESS_PIN) return true;
  return String(pin || "") === String(INV_ACCESS_PIN);
}

function invJsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function invFindDriveImageForCode_(pdtCode) {
  try {
    const root = DriveApp.getFolderById(INV_DRIVE_FOLDER_ID);
    const folders = root.getFoldersByName(pdtCode);
    if (!folders.hasNext()) return { inDrive: false, imageUrl: "" };
    const folder = folders.next();
    const files = folder.getFiles();
    const imgNames = [];
    while (files.hasNext()) {
      const f = files.next();
      const name = f.getName().toLowerCase();
      if (/\.(jpg|jpeg|png|webp|gif)$/.test(name)) {
        imgNames.push({ name: f.getName(), id: f.getId() });
      }
    }
    if (!imgNames.length) return { inDrive: true, imageUrl: "" };
    imgNames.sort((a, b) => a.name.localeCompare(b.name));
    return {
      inDrive: true,
      imageUrl: "https://drive.google.com/thumbnail?id=" + imgNames[0].id + "&sz=w800",
    };
  } catch (err) {
    return { inDrive: false, imageUrl: "" };
  }
}

function invNormalizeDriveUrl_(url) {
  const s = String(url || "").trim();
  if (!s) return "";
  const m = s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/) || s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m && s.indexOf("drive.google.com") !== -1) {
    return "https://drive.google.com/thumbnail?id=" + m[1] + "&sz=w800";
  }
  return s;
}

function invFormatDateCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val || "").trim();
}

function invGetOrCreateJournalSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let jSheet = ss.getSheetByName(INV_JOURNAL_SHEET_NAME);
  if (!jSheet) {
    jSheet = ss.insertSheet(INV_JOURNAL_SHEET_NAME);
    jSheet.getRange(1, 1, 1, 10).setValues([[
      "JV No", "Date", "Account Head", "Account Type", "Debit", "Credit",
      "Narration", "Ref No", "Line Remarks", "Created At"
    ]]);
    jSheet.setFrozenRows(1);
    jSheet.getRange(1, 1, 1, 10).setFontWeight("bold");
  }
  return jSheet;
}

function invReadSales_() {
  const soldSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INV_SOLD_SHEET_NAME);
  if (!soldSheet) return { sales: [], next_bill_no: 1 };
  const lastRow = soldSheet.getLastRow();
  if (lastRow < 2) return { sales: [], next_bill_no: 1 };
  const vals = soldSheet.getRange(2, 1, lastRow - 1, 19).getValues();
  const sales = [];
  let maxBill = 0;
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const billNo = Number(r[0]) || 0;
    const code = String(r[1] || "").trim();
    const name = String(r[2] || "").trim();
    if (!code && !name) continue;
    if (billNo > maxBill) maxBill = billNo;
    sales.push({
      row: i + 2,
      bill_no: billNo || String(r[0] || ""),
      code: code,
      name: name,
      qty: Number(r[3]) || 1,
      daraz: Number(r[4]) || 0,
      cp: Number(r[5]) || 0,
      es_prof: Number(r[6]) || 0,
      sp: Number(r[7]) || 0,
      profit: Number(r[8]) || 0,
      sold_date: invFormatDateCell_(r[9]),
      platform: String(r[10] || "").trim(),
      daraz_code: String(r[11] || "").trim(),
      customer_name: String(r[12] || "").trim(),
      customer_address: String(r[13] || "").trim(),
      pan_vat: String(r[14] || "").trim(),
      mobile_no: String(r[15] || "").trim(),
      settle_date: invFormatDateCell_(r[16]),
      payment_mode: String(r[17] || "").trim(),
      party_details: String(r[18] || "").trim(),
    });
  }
  return { sales: sales.reverse(), next_bill_no: maxBill + 1 };
}

function invFindNextJournalRow_(jSheet) {
  const lastRow = Math.max(1, jSheet.getLastRow());
  const colA = lastRow > 1 ? jSheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  const colC = lastRow > 1 ? jSheet.getRange(2, 3, lastRow - 1, 1).getValues() : [];
  let startRow = 2;
  let maxJv = 0;
  for (let i = 0; i < colA.length; i++) {
    const hasVal = String(colA[i][0] || "").trim() || String(colC[i][0] || "").trim();
    if (hasVal) {
      startRow = i + 3;
      const jNum = Number(colA[i][0]);
      if (!isNaN(jNum) && jNum > maxJv) maxJv = jNum;
    }
  }
  return { startRow: startRow, nextJvNo: maxJv + 1 };
}

function invBuildAutoSaleLines_(jvNo, dateVal, refLabel, partyName, partyDetailsStr, settleDateStr, platform, custName, itemSummaries, cashSp, bankSp, receivableSp, totalCp, createdAt) {
  const cSp = Math.round((Number(cashSp) || 0) * 100) / 100;
  const bSp = Math.round((Number(bankSp) || 0) * 100) / 100;
  const rSp = Math.round((Number(receivableSp) || 0) * 100) / 100;
  const cp = Math.round((Number(totalCp) || 0) * 100) / 100;
  const profit = Math.round((cSp + bSp + rSp - cp) * 100) / 100;
  if (cSp === 0 && bSp === 0 && rSp === 0 && cp === 0) return [];

  const custPart = custName ? (" — " + custName) : "";
  const itemsTxt = (itemSummaries || []).join(", ");
  const narration = "Auto JV — Sale " + refLabel + " (" + (platform || "Office") + ")" + custPart + (itemsTxt ? ": " + itemsTxt : "");
  const rows = [];

  if (cSp > 0) {
    rows.push([jvNo, dateVal, "Cash in Hand", "Asset", cSp, 0, narration, refLabel, partyDetailsStr || (settleDateStr ? "Cash settled " + settleDateStr : "Cash sale"), createdAt]);
  }
  if (bSp > 0) {
    rows.push([jvNo, dateVal, "Bank Account", "Asset", bSp, 0, narration, refLabel, partyDetailsStr || (settleDateStr ? "Bank settled " + settleDateStr : "Bank sale"), createdAt]);
  }
  if (rSp > 0) {
    const arAcct = partyName ? ("Accounts Receivable — " + partyName) : "Accounts Receivable";
    rows.push([jvNo, dateVal, arAcct, "Asset", rSp, 0, narration, refLabel, partyDetailsStr || "Receivable (Credit)", createdAt]);
  }
  if (cp > 0) {
    rows.push([jvNo, dateVal, "Cost Payable (CP — Sold)", "Liability", 0, cp, narration, refLabel, "CP Payable on sale", createdAt]);
  }
  if (Math.abs(profit) > 0) {
    if (profit > 0) {
      rows.push([jvNo, dateVal, "Sales Profit", "Income", 0, profit, narration, refLabel, "Profit on sale", createdAt]);
    } else {
      rows.push([jvNo, dateVal, "Sales Profit", "Income", Math.abs(profit), 0, narration, refLabel, "Loss on sale", createdAt]);
    }
  }
  return rows;
}

function invUpsertSaleAutoJv_(jSheet, refLabel, soldDateVal, paymentMode, partyName, partyDetailsStr, settleDateStr, platform, custName, itemSummaries, cashSp, bankSp, receivableSp, totalCp) {
  const createdAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  const lastRow = jSheet.getLastRow();
  let existingRowNums = [];
  let existingJvNo = 0;

  if (lastRow >= 2 && refLabel) {
    const vals = jSheet.getRange(2, 1, lastRow - 1, 8).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (String(vals[i][7] || "").trim() === refLabel) {
        if (!existingJvNo) existingJvNo = Number(vals[i][0]) || 0;
        existingRowNums.push(i + 2);
      }
    }
  }

  if (existingRowNums.length > 0) {
    const firstJvRow = existingRowNums[0];
    const posFallback = invFindNextJournalRow_(jSheet);
    const jvNoToUse = existingJvNo || posFallback.nextJvNo;
    for (let i = existingRowNums.length - 1; i >= 0; i--) {
      jSheet.deleteRow(existingRowNums[i]);
    }
    const newRows = invBuildAutoSaleLines_(jvNoToUse, soldDateVal, refLabel, partyName, partyDetailsStr, settleDateStr, platform, custName, itemSummaries, cashSp, bankSp, receivableSp, totalCp, createdAt);
    if (newRows.length > 0) {
      if (firstJvRow <= jSheet.getLastRow()) {
        jSheet.insertRowsBefore(firstJvRow, newRows.length);
      }
      jSheet.getRange(firstJvRow, 1, newRows.length, 10).setValues(newRows);
    }
    return { jvNo: newRows.length > 0 ? jvNoToUse : 0, updated: true };
  }

  const pos = invFindNextJournalRow_(jSheet);
  const rows = invBuildAutoSaleLines_(pos.nextJvNo, soldDateVal, refLabel, partyName, partyDetailsStr, settleDateStr, platform, custName, itemSummaries, cashSp, bankSp, receivableSp, totalCp, createdAt);
  if (!rows.length) return { jvNo: 0, updated: false };
  jSheet.getRange(pos.startRow, 1, rows.length, 10).setValues(rows);
  return { jvNo: pos.nextJvNo, updated: false };
}

function invReadJournals_() {
  const jSheet = invGetOrCreateJournalSheet_();
  const lastRow = jSheet.getLastRow();
  if (lastRow < 2) return { journals: [], next_jv_no: 1 };
  const vals = jSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const journals = [];
  let maxJv = 0;
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const jvNo = Number(r[0]) || 0;
    const account = String(r[2] || "").trim();
    if (!jvNo && !account) continue;
    if (jvNo > maxJv) maxJv = jvNo;
    let createdStr = "";
    if (r[9] instanceof Date) {
      createdStr = Utilities.formatDate(r[9], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    } else {
      createdStr = String(r[9] || "").trim();
    }
    journals.push({
      row: i + 2,
      jv_no: jvNo || String(r[0] || ""),
      date: invFormatDateCell_(r[1]),
      account: account,
      account_type: String(r[3] || "").trim(),
      debit: Number(r[4]) || 0,
      credit: Number(r[5]) || 0,
      narration: String(r[6] || "").trim(),
      ref_no: String(r[7] || "").trim(),
      remarks: String(r[8] || "").trim(),
      created_at: createdStr,
    });
  }
  return { journals: journals, next_jv_no: maxJv + 1 };
}

function doGet(e) {
  const pin = (e && e.parameter && e.parameter.pin) || "";
  if (!invCheckPin_(pin)) {
    return invJsonOut_({ ok: false, error: "Invalid PIN" });
  }

  const mode = (e && e.parameter && e.parameter.mode) || "products";
  if (mode === "sales") {
    const salesData = invReadSales_();
    return invJsonOut_({ ok: true, sales: salesData.sales, next_bill_no: salesData.next_bill_no });
  }

  if (mode === "journal") {
    const jData = invReadJournals_();
    return invJsonOut_({ ok: true, journals: jData.journals, next_jv_no: jData.next_jv_no });
  }

  if (mode === "report_data") {
    const salesData = invReadSales_();
    const jData = invReadJournals_();
    return invJsonOut_({
      ok: true,
      sales: salesData.sales,
      next_bill_no: salesData.next_bill_no,
      journals: jData.journals,
      next_jv_no: jData.next_jv_no,
    });
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INV_SHEET_NAME);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return invJsonOut_({ ok: true, products: [] });

  const values = sheet.getRange(2, 1, lastRow - 1, 16).getValues();
  const products = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const code = String(r[1] || "").trim();
    if (!code) continue;

    const rawStatus = String(r[11] || "").trim();
    let normStatus = rawStatus;
    const low = rawStatus.toLowerCase();
    if (["not avilable", "not available", "unavailable", "no"].includes(low)) {
      normStatus = "Not Available";
    } else if (["available", "avilable", "yes"].includes(low)) {
      normStatus = "Available";
    }

    products.push({
      row: i + 2,
      sn: String(r[0] || "").trim(),
      code: code,
      cost: String(r[2] || "").trim(),
      daraz_sp: String(r[3] || "").trim(),
      net_profit: String(r[7] || "").trim(),
      group: String(r[8] || "").trim(),
      name: String(r[9] || "").trim(),
      price: String(r[10] || "").trim(),
      status: normStatus,
      in_drive: r[12] === true || String(r[12]).toUpperCase() === "TRUE",
      image_url: String(r[13] || "").trim(),
      daraz_name: String(r[14] || "").trim(),
      highlight: r[15] === true || String(r[15]).toUpperCase() === "TRUE",
    });
  }

  return invJsonOut_({ ok: true, products: products });
}

function doPost(e) {
  const payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  if (!invCheckPin_(payload.pin)) {
    return invJsonOut_({ ok: false, error: "Invalid PIN" });
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INV_SHEET_NAME);
  const action = payload.action;

  if (action === "update_status") {
    const row = Number(payload.row);
    if (!row || row < 2) return invJsonOut_({ ok: false, error: "Invalid row" });
    sheet.getRange(row, 12).setValue(payload.status || "");
    return invJsonOut_({ ok: true, row: row, status: payload.status || "" });
  }

  if (action === "update_in_drive") {
    const row = Number(payload.row);
    if (!row || row < 2) return invJsonOut_({ ok: false, error: "Invalid row" });
    sheet.getRange(row, 13).setValue(Boolean(payload.in_drive));
    return invJsonOut_({ ok: true, row: row, in_drive: Boolean(payload.in_drive) });
  }

  if (action === "update_highlight") {
    const row = Number(payload.row);
    if (!row || row < 2) return invJsonOut_({ ok: false, error: "Invalid row" });
    if (!sheet.getRange(1, 16).getValue()) {
      sheet.getRange(1, 16).setValue("Highlight");
    }
    sheet.getRange(row, 16).setValue(Boolean(payload.highlight));
    return invJsonOut_({ ok: true, row: row, highlight: Boolean(payload.highlight) });
  }

  if (action === "add_product") {
    const lastRow = Math.max(1, sheet.getLastRow());
    const colB = lastRow > 1 ? sheet.getRange(2, 2, lastRow - 1, 1).getValues() : [];
    const colA = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
    let targetRow = 2;
    let maxSn = 0;
    let maxCodeNum = 0;
    let codePrefix = "SS25-";
    for (let i = 0; i < colB.length; i++) {
      const codeStr = String(colB[i][0] || "").trim();
      if (codeStr) {
        targetRow = i + 3;
        const m = codeStr.match(/^(.*?)(\d+)$/);
        if (m) {
          const n = parseInt(m[2], 10);
          if (n > maxCodeNum) {
            maxCodeNum = n;
            codePrefix = m[1];
          }
        }
      }
      const snVal = Number(colA[i][0]);
      if (!isNaN(snVal) && snVal > maxSn) maxSn = snVal;
    }

    const pdtCode = String(payload.code || "").trim() || (codePrefix + String((maxCodeNum > 0 ? maxCodeNum + 2 : 1)).padStart(3, "0"));
    const cost = Number(payload.cost) || 0;
    const darazSp = Number(payload.daraz_sp) || 0;
    const commRate = payload.daraz_comm !== undefined && payload.daraz_comm !== "" ? Number(payload.daraz_comm) : 0.3;

    let imageUrl = invNormalizeDriveUrl_(payload.image_url);
    let inDrive = Boolean(payload.in_drive);
    if (!imageUrl) {
      const driveInfo = invFindDriveImageForCode_(pdtCode);
      if (driveInfo.inDrive) inDrive = true;
      if (driveInfo.imageUrl) imageUrl = driveInfo.imageUrl;
    }

    sheet.getRange(targetRow, 1, 1, 14).setValues([[
      maxSn + 1,
      pdtCode,
      cost,
      darazSp,
      commRate,
      `=D${targetRow}*E${targetRow}`,
      `=D${targetRow}-F${targetRow}`,
      `=G${targetRow}-C${targetRow}`,
      String(payload.group || "").trim(),
      String(payload.name || "").trim(),
      "",
      String(payload.status || "").trim(),
      inDrive,
      imageUrl,
    ]]);
    sheet.getRange(targetRow, 13).insertCheckboxes();
    return invJsonOut_({ ok: true, row: targetRow, code: pdtCode, image_url: imageUrl, in_drive: inDrive });
  }

  if (action === "edit_product") {
    const row = Number(payload.row);
    if (!row || row < 2) return invJsonOut_({ ok: false, error: "Invalid row" });
    const pdtCode = String(payload.code || "").trim();
    let imageUrl = invNormalizeDriveUrl_(payload.image_url);
    let inDrive = Boolean(payload.in_drive);
    if (!imageUrl && pdtCode) {
      const driveInfo = invFindDriveImageForCode_(pdtCode);
      if (driveInfo.inDrive) inDrive = true;
      if (driveInfo.imageUrl) imageUrl = driveInfo.imageUrl;
    }

    sheet.getRange(row, 2).setValue(pdtCode);
    sheet.getRange(row, 3).setValue(Number(payload.cost) || 0);
    sheet.getRange(row, 4).setValue(Number(payload.daraz_sp) || 0);
    sheet.getRange(row, 9).setValue(String(payload.group || "").trim());
    sheet.getRange(row, 10).setValue(String(payload.name || "").trim());
    sheet.getRange(row, 12).setValue(String(payload.status || "").trim());
    sheet.getRange(row, 13).setValue(inDrive);
    sheet.getRange(row, 14).setValue(imageUrl);
    return invJsonOut_({ ok: true, row: row, image_url: imageUrl, in_drive: inDrive });
  }

  if (action === "sync_drive_images") {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return invJsonOut_({ ok: true, updated: 0 });
    const root = DriveApp.getFolderById(INV_DRIVE_FOLDER_ID);
    const sub = root.getFolders();
    const driveMap = {};
    while (sub.hasNext()) {
      const f = sub.next();
      driveMap[f.getName().trim()] = f;
    }
    const vals = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    let updated = 0;
    for (let i = 0; i < vals.length; i++) {
      const code = String(vals[i][1] || "").trim();
      if (!code || !driveMap[code]) continue;
      const hasImg = String(vals[i][13] || "").trim();
      const inDrive = vals[i][12] === true || String(vals[i][12]).toUpperCase() === "TRUE";
      if (!inDrive) {
        sheet.getRange(i + 2, 13).setValue(true);
      }
      if (!hasImg) {
        const files = driveMap[code].getFiles();
        const imgs = [];
        while (files.hasNext()) {
          const file = files.next();
          if (/\.(jpg|jpeg|png|webp|gif)$/i.test(file.getName())) {
            imgs.push({ name: file.getName(), id: file.getId() });
          }
        }
        if (imgs.length) {
          imgs.sort((a, b) => a.name.localeCompare(b.name));
          sheet.getRange(i + 2, 14).setValue("https://drive.google.com/thumbnail?id=" + imgs[0].id + "&sz=w800");
          updated++;
        }
      }
    }
    return invJsonOut_({ ok: true, updated: updated });
  }

  if (action === "delete_product") {
    const row = Number(payload.row);
    if (!row || row < 2) return invJsonOut_({ ok: false, error: "Invalid row" });
    sheet.deleteRow(row);
    return invJsonOut_({ ok: true, deleted_row: row });
  }

  if (action === "add_sale" || action === "update_sale") {
    const soldSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INV_SOLD_SHEET_NAME);
    const items = Array.isArray(payload.items) ? payload.items : [];
    if (!items.length) return invJsonOut_({ ok: false, error: "No items" });

    const lastRow = Math.max(1, soldSheet.getLastRow());
    const abcVals = lastRow > 1 ? soldSheet.getRange(2, 1, lastRow - 1, 3).getValues() : [];
    let targetRow = 2;
    let maxBill = 0;
    for (let i = 0; i < abcVals.length; i++) {
      if (String(abcVals[i][1] || "").trim() || String(abcVals[i][2] || "").trim()) {
        targetRow = i + 3;
        const b = Number(abcVals[i][0]);
        if (!isNaN(b) && b > maxBill) maxBill = b;
      }
    }

    const origRowsInput = Array.isArray(payload.original_rows)
      ? Array.from(new Set(payload.original_rows.map(r => Number(r)).filter(r => r >= 2 && r <= lastRow))).sort((a, b) => a - b)
      : [];
    const hasBillZeroOrig = payload.bill_no !== undefined && payload.bill_no !== null && payload.bill_no !== "" && Number(payload.bill_no) === 0 && origRowsInput.length > 0;
    const billNo = hasBillZeroOrig ? 0 : (Number(payload.bill_no) || (maxBill + 1));

    let existingSoldRows = [];
    if (billNo > 0) {
      for (let i = 0; i < abcVals.length; i++) {
        if (Number(abcVals[i][0]) === billNo && (String(abcVals[i][1] || "").trim() || String(abcVals[i][2] || "").trim())) {
          existingSoldRows.push(i + 2);
        }
      }
    } else if (origRowsInput.length > 0) {
      existingSoldRows = origRowsInput;
    }

    const soldDate = payload.sold_date ? new Date(payload.sold_date + "T00:00:00") : new Date();
    const settleDateStr = String(payload.settle_date || "").trim();
    const settleDateVal = settleDateStr ? new Date(settleDateStr + "T00:00:00") : "";
    const platform = String(payload.platform || "Office").trim();
    const darazCode = String(payload.daraz_code || "").trim();
    const custName = String(payload.customer_name || "").trim();
    const custAddr = String(payload.customer_address || "").trim();
    const panVat = String(payload.pan_vat || "").trim();
    const mobileNo = String(payload.mobile_no || "").trim();

    let paymentMode = String(payload.payment_mode || "").trim();
    if (!["Cash", "Bank", "Receivable"].includes(paymentMode)) {
      if (!settleDateStr) paymentMode = "Receivable";
      else if (platform.toLowerCase() === "office" || darazCode.toLowerCase().indexOf("cash") !== -1) paymentMode = "Cash";
      else paymentMode = "Bank";
    }
    const partyName = String(payload.party_name || custName || (platform === "Daraz" ? "Daraz" : "Customer")).trim();
    const paymentRef = String(payload.payment_ref || "").trim();
    const detailParts = [
      partyName,
      mobileNo ? ("Mob: " + mobileNo) : "",
      custAddr,
      panVat ? ("PAN: " + panVat) : "",
      paymentRef || darazCode,
    ].filter(Boolean);
    const partyDetailsStr = detailParts.join(" | ");

    let isUpdate = false;
    let writeStartRow = targetRow;
    if (existingSoldRows.length > 0) {
      isUpdate = true;
      writeStartRow = existingSoldRows[0];
      for (let i = existingSoldRows.length - 1; i >= 0; i--) {
        soldSheet.deleteRow(existingSoldRows[i]);
      }
      if (writeStartRow <= soldSheet.getLastRow()) {
        soldSheet.insertRowsBefore(writeStartRow, items.length);
      }
    }

    let totalSp = 0;
    let totalCp = 0;
    const itemSummaries = [];

    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const r = writeStartRow + i;
      const code = String(it.code || "").trim();
      const name = String(it.name || "").trim();
      const qty = Number(it.qty) || 1;
      const darazPrice = Number(it.daraz) || 0;
      const cp = Number(it.cp) || 0;
      const sp = Number(it.sp) || 0;

      totalSp += sp;
      totalCp += Math.round(cp * qty * 100) / 100;
      itemSummaries.push(((code ? code + " " : "") + name + " x" + qty).trim());

      soldSheet.getRange(r, 1, 1, 19).setValues([[
        billNo,
        code,
        name,
        qty,
        darazPrice,
        cp,
        `=E${r}-F${r}`,
        sp,
        `=H${r}-F${r}*D${r}`,
        soldDate,
        platform,
        darazCode,
        custName,
        custAddr,
        panVat,
        mobileNo,
        settleDateVal,
        paymentMode,
        partyDetailsStr,
      ]]);
    }

    const jSheet = invGetOrCreateJournalSheet_();
    const refLabel = billNo > 0 ? ("Bill #" + billNo) : ("Sold Row #" + writeStartRow);
    const cashSp = paymentMode === "Cash" ? totalSp : 0;
    const bankSp = paymentMode === "Bank" ? totalSp : 0;
    const receivableSp = paymentMode === "Receivable" ? totalSp : 0;
    const debitAcctUsed = paymentMode === "Cash"
      ? "Cash in Hand"
      : (paymentMode === "Bank" ? "Bank Account" : ("Accounts Receivable — " + partyName));
    const jvRes = invUpsertSaleAutoJv_(
      jSheet, refLabel, soldDate, paymentMode, partyName, partyDetailsStr,
      settleDateStr, platform, custName, itemSummaries, cashSp, bankSp, receivableSp, totalCp
    );

    return invJsonOut_({
      ok: true,
      bill_no: billNo,
      jv_no: jvRes.jvNo,
      updated: isUpdate,
      payment_mode: paymentMode,
      debit_account: debitAcctUsed,
      start_row: writeStartRow,
      count: items.length,
    });
  }

  if (action === "sync_sold_jvs") {
    const soldSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INV_SOLD_SHEET_NAME);
    const jSheet = invGetOrCreateJournalSheet_();
    const jData = invReadJournals_();
    const existingRefs = {};
    for (let i = 0; i < jData.journals.length; i++) {
      if (jData.journals[i].ref_no) existingRefs[jData.journals[i].ref_no] = true;
    }

    const lastSoldRow = soldSheet ? soldSheet.getLastRow() : 1;
    if (lastSoldRow < 2) return invJsonOut_({ ok: true, created_jvs: 0, created_rows: 0 });
    const vals = soldSheet.getRange(2, 1, lastSoldRow - 1, 19).getValues();
    const groupsMap = {};
    const groupKeys = [];

    for (let i = 0; i < vals.length; i++) {
      const r = vals[i];
      const code = String(r[1] || "").trim();
      const name = String(r[2] || "").trim();
      if (!code && !name) continue;
      const billNo = Number(r[0]) || 0;
      const refLabel = billNo > 0 ? ("Bill #" + billNo) : ("Sold Row #" + (i + 2));
      if (existingRefs[refLabel]) continue;

      const qty = Number(r[3]) || 1;
      const cp = Math.round((Number(r[5]) || 0) * qty * 100) / 100;
      const sp = Math.round((Number(r[7]) || 0) * 100) / 100;
      if (sp === 0 && cp === 0) continue;

      const sDateStr = invFormatDateCell_(r[9]);
      const settleStr = invFormatDateCell_(r[16]);
      const plat = String(r[10] || "").trim() || "Office";
      const darazCode = String(r[11] || "").trim();
      const cust = String(r[12] || "").trim();
      const addr = String(r[13] || "").trim();
      const pan = String(r[14] || "").trim();
      const mob = String(r[15] || "").trim();
      let pMode = String(r[17] || "").trim();
      if (!["Cash", "Bank", "Receivable"].includes(pMode)) {
        if (!settleStr) pMode = "Receivable";
        else if (plat.toLowerCase() === "office" || darazCode.toLowerCase().indexOf("cash") !== -1) pMode = "Cash";
        else pMode = "Bank";
      }
      const pName = cust || plat || "Customer";
      const pDetails = String(r[18] || "").trim() || [pName, mob ? ("Mob: " + mob) : "", addr, pan ? ("PAN: " + pan) : "", darazCode].filter(Boolean).join(" | ");
      const itemLbl = ((code ? code + " " : "") + name + " x" + qty).trim();

      if (!groupsMap[refLabel]) {
        groupsMap[refLabel] = {
          ref: refLabel,
          dateStr: sDateStr,
          dateVal: sDateStr ? new Date(sDateStr + "T00:00:00") : new Date(),
          platform: plat,
          custName: cust,
          partyName: pName,
          partyDetails: pDetails,
          cashSp: 0,
          bankSp: 0,
          receivableSp: 0,
          totalCp: 0,
          items: [],
          settleDates: {},
        };
        groupKeys.push(refLabel);
      }
      const g = groupsMap[refLabel];
      if (settleStr) g.settleDates[settleStr] = true;
      if (pMode === "Cash") g.cashSp = Math.round((g.cashSp + sp) * 100) / 100;
      else if (pMode === "Bank") g.bankSp = Math.round((g.bankSp + sp) * 100) / 100;
      else g.receivableSp = Math.round((g.receivableSp + sp) * 100) / 100;
      g.totalCp = Math.round((g.totalCp + cp) * 100) / 100;
      g.items.push(itemLbl);
    }

    const sortedGroups = groupKeys.map(k => groupsMap[k]).sort((a, b) => {
      const da = a.dateStr || "9999-99-99";
      const db = b.dateStr || "9999-99-99";
      if (da !== db) return da.localeCompare(db);
      return a.ref.localeCompare(b.ref);
    });

    if (!sortedGroups.length) return invJsonOut_({ ok: true, created_jvs: 0, created_rows: 0 });

    const pos = invFindNextJournalRow_(jSheet);
    let nextJv = pos.nextJvNo;
    const createdAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    let batchRows = [];
    for (let i = 0; i < sortedGroups.length; i++) {
      const g = sortedGroups[i];
      const sdKeys = Object.keys(g.settleDates).sort();
      const settleStr = sdKeys.join(", ");
      const jRows = invBuildAutoSaleLines_(nextJv, g.dateVal, g.ref, g.partyName, g.partyDetails, settleStr, g.platform, g.custName, g.items, g.cashSp, g.bankSp, g.receivableSp, g.totalCp, createdAt);
      if (jRows.length) {
        batchRows = batchRows.concat(jRows);
        nextJv++;
      }
    }

    if (batchRows.length) {
      jSheet.getRange(pos.startRow, 1, batchRows.length, 10).setValues(batchRows);
    }
    return invJsonOut_({ ok: true, created_jvs: nextJv - pos.nextJvNo, created_rows: batchRows.length });
  }

  if (action === "add_journal" || action === "update_journal") {
    const jSheet = invGetOrCreateJournalSheet_();
    const rawLines = Array.isArray(payload.lines) ? payload.lines : [];
    const validLines = [];
    let totalDr = 0;
    let totalCr = 0;

    for (let i = 0; i < rawLines.length; i++) {
      const ln = rawLines[i] || {};
      const account = String(ln.account || "").trim();
      const dr = Math.round((Number(ln.debit) || 0) * 100) / 100;
      const cr = Math.round((Number(ln.credit) || 0) * 100) / 100;
      if (dr < 0 || cr < 0) {
        return invJsonOut_({ ok: false, error: "Debit and Credit amounts cannot be negative" });
      }
      if (!account) continue;
      if (dr === 0 && cr === 0) continue;
      totalDr += dr;
      totalCr += cr;
      validLines.push({
        account: account,
        account_type: String(ln.account_type || "Expense").trim() || "Expense",
        debit: dr,
        credit: cr,
        remarks: String(ln.remarks || "").trim(),
      });
    }

    if (validLines.length < 2) {
      return invJsonOut_({ ok: false, error: "Journal voucher needs at least 2 valid lines (Debit and Credit)" });
    }
    if (totalDr <= 0 || Math.abs(totalDr - totalCr) > 0.01) {
      return invJsonOut_({ ok: false, error: "Journal voucher is not balanced (Total Debit must equal Total Credit)" });
    }

    const editTargetJv = Number(payload.original_jv_no) || Number(payload.jv_no) || 0;
    const lastRow = Math.max(1, jSheet.getLastRow());
    const colA = lastRow > 1 ? jSheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
    const colC = lastRow > 1 ? jSheet.getRange(2, 3, lastRow - 1, 1).getValues() : [];
    let startRow = 2;
    let maxJv = 0;
    const existingRowNums = [];
    for (let i = 0; i < colA.length; i++) {
      const hasVal = String(colA[i][0] || "").trim() || String(colC[i][0] || "").trim();
      if (hasVal) {
        startRow = i + 3;
        const jNum = Number(colA[i][0]);
        if (!isNaN(jNum) && jNum > maxJv) maxJv = jNum;
        if (editTargetJv > 0 && jNum === editTargetJv) {
          existingRowNums.push(i + 2);
        }
      }
    }

    const jvDate = payload.date ? new Date(String(payload.date) + "T00:00:00") : new Date();
    const narration = String(payload.narration || "").trim();
    const refNo = String(payload.ref_no || "").trim();
    const createdAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");

    let isUpdate = false;
    let writeStartRow = startRow;
    let jvNo = Number(payload.jv_no) || (maxJv + 1);

    if (existingRowNums.length > 0) {
      isUpdate = true;
      writeStartRow = existingRowNums[0];
      jvNo = Number(payload.jv_no) || editTargetJv;
      for (let i = existingRowNums.length - 1; i >= 0; i--) {
        jSheet.deleteRow(existingRowNums[i]);
      }
    }

    const rows = validLines.map(ln => [
      jvNo,
      jvDate,
      ln.account,
      ln.account_type,
      ln.debit,
      ln.credit,
      narration,
      refNo,
      ln.remarks,
      createdAt,
    ]);

    if (isUpdate && writeStartRow <= jSheet.getLastRow()) {
      jSheet.insertRowsBefore(writeStartRow, rows.length);
    }

    jSheet.getRange(writeStartRow, 1, rows.length, 10).setValues(rows);
    return invJsonOut_({ ok: true, jv_no: jvNo, updated: isUpdate, start_row: writeStartRow, count: rows.length });
  }

  if (action === "delete_journal") {
    const jvNo = Number(payload.jv_no);
    if (!jvNo) return invJsonOut_({ ok: false, error: "Invalid JV No" });
    const jSheet = invGetOrCreateJournalSheet_();
    const lastRow = jSheet.getLastRow();
    if (lastRow < 2) return invJsonOut_({ ok: true, jv_no: jvNo, deleted_rows: 0 });
    const colA = jSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let deletedRows = 0;
    for (let i = colA.length - 1; i >= 0; i--) {
      if (Number(colA[i][0]) === jvNo) {
        jSheet.deleteRow(i + 2);
        deletedRows++;
      }
    }
    return invJsonOut_({ ok: true, jv_no: jvNo, deleted_rows: deletedRows });
  }

  return invJsonOut_({ ok: false, error: "Unknown action" });
}
