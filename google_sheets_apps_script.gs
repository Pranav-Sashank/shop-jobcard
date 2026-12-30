/**
 * Google Apps Script Web App bridge for Lakshmi Sahasra Tyre Zone
 * Paste into Extensions -> Apps Script in your Google Sheet, then Deploy -> New deployment -> Web app
 * (Execute as: Me, Who has access: Anyone).
 */

const API_SECRET = ""; // Optional: set a shared password here and enter the same in the app's Google Sheet settings.
const PRIMARY_SHEET = "Sheet1";
const MATCHED_SHEET = "JAN-15 Visits (Matched)";
const QUOTATIONS_SHEET = "Qotations";

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkToken(token) {
  if (!API_SECRET) return true;
  return String(token || "") === API_SECRET;
}

function serializeCell(val, tz) {
  if (val === null || val === undefined || val === "") return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd");
  }
  return val;
}

function serializeJnoCell(val, tz) {
  if (val === null || val === undefined || val === "") return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    const iso = Utilities.formatDate(val, tz, "yyyy-MM-dd");
    const m = iso.match(/^(\d{4})-(\d{2})-01$/);
    if (m && Number(m[1]) >= 2030) {
      return Number(m[2]) + "-" + m[1];
    }
    return iso;
  }
  return String(val).trim();
}

function parseDateValue(str, tz) {
  const s = String(str || "").trim();
  if (!s) return "";
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    // Pass "dd-MMM-yyyy" text so Google Sheets parses the calendar date directly
    // in the sheet's own timezone without UTC/PST midnight date shifts.
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const mon = months[Number(m[2]) - 1];
    if (mon) {
      return Number(m[3]) + "-" + mon + "-" + m[1];
    }
  }
  return s.toUpperCase();
}

function parseNumOrText(val) {
  const s = String(val === null || val === undefined ? "" : val).trim();
  if (!s) return "";
  if (/^-?\d+(\.\d+)?$/.test(s)) {
    return Number(s);
  }
  return s.toUpperCase();
}

function readSheetValues(sheet, startRow, tz) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < startRow || lastCol < 1) return [];
  const raw = sheet.getRange(startRow, 1, lastRow - startRow + 1, lastCol).getValues();
  return raw.map(function (row) {
    return row.map(function (cell) {
      return serializeCell(cell, tz);
    });
  });
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!checkToken(params.token)) {
      return jsonOut({ ok: false, error: "Invalid token" });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Kolkata";
    const s1 = ss.getSheetByName(PRIMARY_SHEET);
    if (!s1) {
      return jsonOut({ ok: false, error: "Sheet1 not found in this Google Sheet" });
    }
    if (params.action === "tail") {
      const tailCount = Math.max(10, Math.min(300, Number(params.rows || 120)));
      const lastRow = s1.getLastRow();
      const startRow = Math.max(2, lastRow - tailCount + 1);
      const count = lastRow >= startRow ? lastRow - startRow + 1 : 0;
      if (params.fields === "jno") {
        const jnos = count > 0
          ? s1.getRange(startRow, 18, count, 1).getValues().map(function (row) {
              return serializeJnoCell(row[0], tz);
            })
          : [];
        return jsonOut({
          ok: true,
          mode: "last_jno",
          sheet_name: ss.getName(),
          sheet_url: ss.getUrl(),
          last_row: lastRow,
          start_row: startRow,
          jnos: jnos
        });
      }
      const tailRows = count > 0 ? s1.getRange(startRow, 1, count, Math.max(20, s1.getLastColumn())).getValues().map(function (row) {
        return row.map(function (cell) { return serializeCell(cell, tz); });
      }) : [];
      for (var i = 0; i < tailRows.length; i++) {
        if (tailRows[i].length > 17) {
          tailRows[i][17] = serializeJnoCell(tailRows[i][17], tz);
        }
      }
      return jsonOut({
        ok: true,
        mode: "tail",
        sheet_name: ss.getName(),
        sheet_url: ss.getUrl(),
        last_row: lastRow,
        start_row: startRow,
        tail: tailRows
      });
    }
    if (params.action === "quotationsTail") {
      const qws = ss.getSheetByName(QUOTATIONS_SHEET) || ss.getSheetByName("Quotations");
      if (!qws) {
        return jsonOut({
          ok: true,
          mode: "quotations_tail",
          sheet: QUOTATIONS_SHEET,
          last_row: 1,
          quotation_nos: []
        });
      }
      const qLast = qws.getLastRow();
      const qNos = qLast >= 2
        ? qws.getRange(2, 2, qLast - 1, 1).getValues().map(function (row) {
            return String(row[0] === null || row[0] === undefined ? "" : row[0]).trim();
          }).filter(function (v) { return v !== ""; })
        : [];
      return jsonOut({
        ok: true,
        mode: "quotations_tail",
        sheet: qws.getName(),
        last_row: qLast,
        quotation_nos: qNos
      });
    }
    const s2 = ss.getSheetByName(MATCHED_SHEET);
    return jsonOut({
      ok: true,
      sheet_name: ss.getName(),
      sheet_url: ss.getUrl(),
      sheet1: readSheetValues(s1, 2, tz),
      matched: readSheetValues(s2, 1, tz)
    });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!checkToken(body.token)) {
      return jsonOut({ ok: false, error: "Invalid token" });
    }
    const action = body.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Kolkata";

    if (action === "upsert") {
      return jsonOut(handleUpsert(ss, tz, body.payload || {}));
    }
    if (action === "delete") {
      return jsonOut(handleDelete(ss, tz, body));
    }
    if (action === "saveQuotation") {
      return jsonOut(handleSaveQuotation(ss, tz, body.payload || {}));
    }
    if (action === "deleteQuotation") {
      return jsonOut(handleDeleteQuotation(ss, body.payload || body));
    }
    return jsonOut({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function normalizeIsoDateForMatch(str, tz) {
  const s = String(str || "").trim();
  if (!s) return Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})$/);
  if (m) {
    const months = { jan: "01", feb: "02", mar: "03", apr: "04", may: "05", jun: "06", jul: "07", aug: "08", sep: "09", oct: "10", nov: "11", dec: "12" };
    const mo = months[m[2].toLowerCase()];
    if (mo) return m[3] + "-" + mo + "-" + ("0" + Number(m[1])).slice(-2);
  }
  return s;
}

function handleUpsert(ss, tz, p) {
  const ws = ss.getSheetByName(PRIMARY_SHEET);
  if (!ws) throw new Error("Sheet1 not found");

  const jNo = String(p.j_no || "").trim();
  if (!jNo) throw new Error("Job Card No. (J.NO) is required");

  const dateIso = normalizeIsoDateForMatch(p.date_iso, tz);
  const regnNo = String(p.regn_no || "").trim().toUpperCase();
  const lastRow = Math.max(ws.getLastRow(), 2);

  let targetRow = null;
  let existingRow = null;
  let actualLastFilled = 2;
  if (lastRow >= 3) {
    const data = ws.getRange(3, 1, lastRow - 2, 20).getValues();
    for (let i = data.length - 1; i >= 0; i--) {
      if (data[i].slice(1).some(function (v) { return v !== "" && v !== null; })) {
        actualLastFilled = i + 3;
        break;
      }
    }
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const rJno = serializeJnoCell(row[17], tz);
      const rDate = serializeCell(row[1], tz);
      const rReg = String(row[5] || "").trim().toUpperCase();
      if (rJno === jNo && rDate === dateIso) {
        if (rReg && regnNo && rReg !== regnNo) {
          throw new Error("Job number already belongs to another vehicle on this date");
        }
        targetRow = i + 3;
        existingRow = i + 3;
        break;
      }
    }
    if (!targetRow && p.excel_row && Number(p.excel_row) >= 3 && Number(p.excel_row) <= lastRow) {
      const rIdx = Number(p.excel_row) - 3;
      const rJno = serializeJnoCell(data[rIdx][17], tz);
      const rReg = String(data[rIdx][5] || "").trim().toUpperCase();
      if ((!rJno || rJno === jNo) && (!rReg || !regnNo || rReg === regnNo)) {
        targetRow = Number(p.excel_row);
        existingRow = targetRow;
      }
    }
  }

  if (!targetRow) {
    targetRow = actualLastFilled + 1;
    ws.getRange(targetRow, 1).setValue(targetRow - 2);
  }

  const mobileDigits = String(p.mobile || "").replace(/\D/g, "");
  const mobileVal = mobileDigits.length >= 10 ? Number(mobileDigits.slice(-10)) : String(p.mobile || "").trim();
  const jNoVal = /^\d+$/.test(jNo) ? Number(jNo) : jNo;

  const colMap = {
    2: parseDateValue(dateIso, tz),
    3: String(p.name || "").trim().toUpperCase(),
    4: mobileVal,
    5: String(p.vehicle || "").trim().toUpperCase(),
    6: regnNo,
    7: parseDateValue(p.vehicle_purchase_date, tz),
    8: String(p.current_tyre_size || "").trim().toUpperCase(),
    9: String(p.current_fitted_brand || "").trim().toUpperCase(),
    10: parseDateValue(p.current_fitment_date, tz),
    11: parseNumOrText(p.odometer_at_fitment),
    12: parseNumOrText(p.kms),
    14: parseDateValue(p.new_fitment_date, tz),
    15: String(p.new_tyre_size || "").trim().toUpperCase(),
    16: String(p.new_brand_fitted || "").trim().toUpperCase(),
    17: parseNumOrText(p.tyres),
    18: jNoVal,
    19: String(p.company || "").trim().toUpperCase(),
    20: String(p.area || "").trim().toUpperCase()
  };

  Object.keys(colMap).forEach(function (colStr) {
    const col = Number(colStr);
    const val = colMap[col];
    if (val === "" || val === null || val === undefined) return;
    const cell = ws.getRange(targetRow, col);
    if (col === 18 && typeof val === "string") {
      cell.setNumberFormat("@");
    }
    cell.setValue(val);
    if (val instanceof Date || /^\d{1,2}-[A-Za-z]{3}-\d{4}$/.test(String(val))) {
      cell.setNumberFormat("dd-mmm-yyyy");
    }
  });

  const explicitKmsCovered = parseNumOrText(p.kms_covered);
  if (explicitKmsCovered !== "" && parseNumOrText(p.odometer_at_fitment) === "") {
    ws.getRange(targetRow, 13).setValue(explicitKmsCovered);
  } else if (explicitKmsCovered !== "" && parseNumOrText(p.kms) !== "" && parseNumOrText(p.odometer_at_fitment) !== "" && Number(explicitKmsCovered) !== (Number(parseNumOrText(p.kms)) - Number(parseNumOrText(p.odometer_at_fitment)))) {
    ws.getRange(targetRow, 13).setValue(explicitKmsCovered);
  } else {
    ws.getRange(targetRow, 13).setFormula(
      '=IF(AND(ISNUMBER(L' + targetRow + '),ISNUMBER(K' + targetRow + ')),L' + targetRow + '-K' + targetRow + ',"")'
    );
  }

  return {
    ok: true,
    action: existingRow ? "updated_existing" : "appended",
    row_num: targetRow,
    j_no: jNo,
    sheet_name: ss.getName()
  };
}

function handleDelete(ss, tz, body) {
  const sheetName = body.sheet || PRIMARY_SHEET;
  const ws = ss.getSheetByName(sheetName);
  if (!ws) throw new Error("Sheet not found: " + sheetName);
  const rowNum = Number(body.row_num);
  const lastRow = ws.getLastRow();
  if (!rowNum || rowNum < 2 || rowNum > lastRow) {
    throw new Error("Row " + rowNum + " not found in " + sheetName);
  }

  if (sheetName === PRIMARY_SHEET) {
    const rowVals = ws.getRange(rowNum, 1, 1, 20).getValues()[0];
    const rReg = String(rowVals[5] || "").trim().toUpperCase();
    const rJno = serializeJnoCell(rowVals[17], tz);
    const rDate = serializeCell(rowVals[1], tz);
    if (body.regn_no && rReg && rReg !== String(body.regn_no).trim().toUpperCase()) {
      throw new Error("Row mismatch (registration number changed). Please sync first.");
    }
    if (body.j_no && rJno && rJno !== String(body.j_no).trim()) {
      throw new Error("Row mismatch (J.No changed). Please sync first.");
    }
    if (body.date_iso && rDate && rDate !== String(body.date_iso).trim()) {
      throw new Error("Row mismatch (date changed). Please sync first.");
    }
  }

  ws.deleteRow(rowNum);

  if (sheetName === PRIMARY_SHEET) {
    const newLast = ws.getLastRow();
    if (newLast >= rowNum) {
      const count = newLast - rowNum + 1;
      const tailVals = ws.getRange(rowNum, 1, count, 20).getValues();
      const srArr = [];
      const kmsArr = [];
      for (let i = 0; i < count; i++) {
        const r = rowNum + i;
        const rowNonEmpty = tailVals[i].slice(1).some(function (v) { return v !== "" && v !== null; });
        srArr.push([rowNonEmpty ? r - 2 : tailVals[i][0]]);
        kmsArr.push([rowNonEmpty ? '=IF(AND(ISNUMBER(L' + r + '),ISNUMBER(K' + r + ')),L' + r + '-K' + r + ',"")' : ""]);
      }
      ws.getRange(rowNum, 1, count, 1).setValues(srArr);
      ws.getRange(rowNum, 13, count, 1).setFormulas(kmsArr);
    }
  }

  return { ok: true, deleted_row: rowNum, sheet: sheetName };
}

function getOrCreateQuotationsSheet(ss) {
  let ws = ss.getSheetByName(QUOTATIONS_SHEET) || ss.getSheetByName("Quotations");
  if (!ws) {
    ws = ss.insertSheet(QUOTATIONS_SHEET);
    ws.setFrozenRows(1);
    const headers = [
      "Sr. No.", "Quotation No", "Date", "Customer Name", "Vehicle Number", "Address",
      "Product Description", "Package", "Qty", "Rate (Incl. GST)", "GST %",
      "Rate (Excl. GST)", "Amount", "SGST", "CGST", "Rounded", "Total",
      "Amount In Words", "Items Breakdown", "Action"
    ];
    const hdrRange = ws.getRange(1, 1, 1, headers.length);
    hdrRange.setValues([headers]);
    hdrRange.setFontWeight("bold");
    hdrRange.setBackground("#8b1313");
    hdrRange.setFontColor("#ffffff");
  }
  return ws;
}

function handleSaveQuotation(ss, tz, p) {
  const ws = getOrCreateQuotationsSheet(ss);
  const qNo = String(p.quotation_no || "").trim();
  const lastRow = Math.max(ws.getLastRow(), 1);
  let targetRow = null;
  if (qNo && lastRow >= 2) {
    const qCol = ws.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = 0; i < qCol.length; i++) {
      if (String(qCol[i][0] || "").trim() === qNo) {
        targetRow = i + 2;
        break;
      }
    }
  }
  if (!targetRow) {
    targetRow = lastRow + 1;
  }

  const rowValues = [
    targetRow - 1,
    qNo,
    parseDateValue(p.date_iso, tz),
    String(p.name || "").trim().toUpperCase(),
    String(p.vehicle_no || "").trim().toUpperCase(),
    String(p.address || p.care_of || "").trim().toUpperCase(),
    String(p.description_summary || "").trim().toUpperCase(),
    String(p.package_summary || "").trim().toUpperCase(),
    parseNumOrText(p.total_qty),
    parseNumOrText(p.rate_incl_summary),
    String(p.gst_pct_summary || (p.gst_pct !== undefined && p.gst_pct !== null ? p.gst_pct + "%" : "18%")),
    parseNumOrText(p.rate_excl_summary),
    parseNumOrText(p.subtotal_amount),
    parseNumOrText(p.sgst_total),
    parseNumOrText(p.cgst_total),
    parseNumOrText(p.rounded),
    parseNumOrText(p.grand_total),
    String(p.amount_words || "").trim(),
    String(p.items_breakdown || "").trim(),
    String(p.action_type || "PRINT").trim().toUpperCase()
  ];

  const rowRange = ws.getRange(targetRow, 1, 1, rowValues.length);
  ws.getRange(targetRow, 2).setNumberFormat("@");
  rowRange.setValues([rowValues]);
  rowRange.setFontFamily("Calibri").setFontSize(10).setVerticalAlignment("middle");
  rowRange.setBorder(true, true, true, true, true, true, "#e0e0e4", SpreadsheetApp.BorderStyle.SOLID);
  ws.setRowHeight(targetRow, 28);

  ws.getRange(targetRow, 1, 1, 3).setHorizontalAlignment("center");
  ws.getRange(targetRow, 2).setFontWeight("bold");
  ws.getRange(targetRow, 3).setNumberFormat("dd-mmm-yyyy");
  ws.getRange(targetRow, 4).setFontWeight("bold");
  ws.getRange(targetRow, 5).setHorizontalAlignment("center");
  ws.getRange(targetRow, 7).setWrap(true);
  ws.getRange(targetRow, 8, 1, 2).setHorizontalAlignment("center");
  ws.getRange(targetRow, 10).setHorizontalAlignment("right").setNumberFormat("#,##0.00");
  ws.getRange(targetRow, 11).setHorizontalAlignment("center");
  ws.getRange(targetRow, 12, 1, 6).setHorizontalAlignment("right").setNumberFormat("#,##0.00");
  ws.getRange(targetRow, 17).setFontWeight("bold").setFontColor("#8b1313");
  ws.getRange(targetRow, 18, 1, 2).setWrap(true);
  ws.getRange(targetRow, 20).setHorizontalAlignment("center").setFontWeight("bold");

  return {
    ok: true,
    action: "saved_quotation",
    row_num: targetRow,
    quotation_no: qNo,
    sheet: ws.getName()
  };
}

function handleDeleteQuotation(ss, p) {
  const ws = ss.getSheetByName(QUOTATIONS_SHEET) || ss.getSheetByName("Quotations");
  if (!ws) {
    return { ok: true, already_absent: true, deleted_row: null, sheet: QUOTATIONS_SHEET };
  }
  const qNo = String(p.quotation_no || "").trim();
  const reqRow = Number(p.row_num || 0);
  const lastRow = ws.getLastRow();
  let targetRow = null;

  if (qNo && lastRow >= 2) {
    const qCol = ws.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = 0; i < qCol.length; i++) {
      if (String(qCol[i][0] || "").trim() === qNo) {
        targetRow = i + 2;
        break;
      }
    }
  } else if (reqRow >= 2 && reqRow <= lastRow) {
    targetRow = reqRow;
  }

  if (!targetRow) {
    return { ok: true, already_absent: true, deleted_row: null, quotation_no: qNo, sheet: ws.getName() };
  }

  ws.deleteRow(targetRow);
  const newLast = ws.getLastRow();
  if (newLast >= targetRow) {
    const count = newLast - targetRow + 1;
    const srArr = [];
    for (let i = 0; i < count; i++) {
      srArr.push([(targetRow + i) - 1]);
    }
    ws.getRange(targetRow, 1, count, 1).setValues(srArr);
  }

  return {
    ok: true,
    action: "deleted_quotation",
    deleted_row: targetRow,
    quotation_no: qNo,
    sheet: ws.getName()
  };
}
