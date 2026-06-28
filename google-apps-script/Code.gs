const SPREADSHEET_ID = "1wfnkDGz8KABGxCx4njkNX0cR3H2hvarSn0bFh5VtQFI";
const SHEET_NAME = "Database";
const TOTAL_COLUMNS = 107;
const PRODUCT_ROW_COUNT = 10;

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || "{}");
    const result = handleAction(payload.action, payload);
    return jsonResponse({ ok: true, ...result });
  } catch (error) {
    return jsonResponse({ ok: false, error: error.message });
  }
}

function handleAction(action, payload) {
  setupDatabaseSheet();

  switch (action) {
    case "list":
      return { records: listRecords() };
    case "search":
      return { record: findRecordBySof(payload.sofNo) };
    case "nextSofNumber":
      return { sofNo: nextSofNumber() };
    case "save":
      return { record: saveRecord(payload.record) };
    case "edit":
      return { record: editRecord(payload.record) };
    case "delete":
      deleteRecord(payload.sofNo);
      return {};
    case "submit":
      return { record: submitRecord(payload.sofNo) };
    default:
      throw new Error("Unknown action: " + action);
  }
}

function setupDatabaseSheet() {
  const sheet = getSheet();
  const headers = databaseHeaders();
  const currentHeaders = sheet.getRange(1, 1, 1, TOTAL_COLUMNS).getValues()[0];
  const hasHeaders = currentHeaders.some(String);

  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, TOTAL_COLUMNS).setValues([headers]);
    sheet.setFrozenRows(1);
  }
}

function getSheet() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }

  if (sheet.getMaxColumns() < TOTAL_COLUMNS) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), TOTAL_COLUMNS - sheet.getMaxColumns());
  }

  return sheet;
}

function listRecords() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  return sheet
    .getRange(2, 1, lastRow - 1, TOTAL_COLUMNS)
    .getValues()
    .filter((row) => row[2])
    .map((row) => rowToRecord(row));
}

function findRecordBySof(sofNo) {
  const location = findRowBySof(sofNo);
  return location ? rowToRecord(location.values) : null;
}

function saveRecord(record) {
  if (!record || !record.sofNo) {
    throw new Error("SOF number is required.");
  }

  if (findRowBySof(record.sofNo)) {
    throw new Error("The SOF number already exists.");
  }

  const sheet = getSheet();
  const rowNumber = nextRunningNumber();
  const savedRecord = {
    ...record,
    status: "PENDING",
    rowNumber,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
  };
  const row = recordToRow(savedRecord, rowNumber);

  sheet.appendRow(row);
  return savedRecord;
}

function editRecord(record) {
  if (!record || !record.sofNo) {
    throw new Error("SOF number is required.");
  }

  const location = findRowBySof(record.sofNo);
  if (!location) {
    throw new Error("No matching record was found.");
  }

  const existingRecord = rowToRecord(location.values);
  const savedRecord = {
    ...existingRecord,
    ...record,
    sofNo: existingRecord.sofNo,
    rowNumber: existingRecord.rowNumber,
    status: existingRecord.status === "DRAFT" ? "PENDING" : existingRecord.status,
    updatedAt: new Date().toISOString(),
  };

  getSheet().getRange(location.rowIndex, 1, 1, TOTAL_COLUMNS).setValues([recordToRow(savedRecord, savedRecord.rowNumber)]);
  return savedRecord;
}

function deleteRecord(sofNo) {
  const location = findRowBySof(sofNo);
  if (!location) {
    throw new Error("No matching record was found.");
  }

  getSheet().deleteRow(location.rowIndex);
}

function submitRecord(sofNo) {
  const location = findRowBySof(sofNo);
  if (!location) {
    throw new Error("Please save this SOF before submitting for approval.");
  }

  const record = rowToRecord(location.values);
  if (record.status === "APPROVED" || record.status === "DISAPPROVED") {
    throw new Error("The SOF No. " + sofNo + " is already " + record.status + ".");
  }

  record.status = "SUBMITTED";
  record.submittedAt = new Date().toISOString();
  getSheet().getRange(location.rowIndex, 2).setValue(record.status);
  return record;
}

function findRowBySof(sofNo) {
  if (!sofNo) {
    return null;
  }

  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return null;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLUMNS).getValues();
  const matchIndex = values.findIndex((row) => String(row[2]).trim() === String(sofNo).trim());

  if (matchIndex === -1) {
    return null;
  }

  return {
    rowIndex: matchIndex + 2,
    values: values[matchIndex],
  };
}

function nextRunningNumber() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return 1;
  }

  return sheet.getRange(2, 1, lastRow - 1, 1).getValues().filter((row) => row[0]).length + 1;
}

function nextSofNumber() {
  const year = new Date().getFullYear().toString();
  return "SOF" + year + String(nextRunningNumber()).padStart(4, "0");
}

function recordToRow(record, rowNumber) {
  const row = Array(TOTAL_COLUMNS).fill("");
  const products = record.products || [];

  row[0] = rowNumber;
  row[1] = record.status || "PENDING";
  row[2] = record.sofNo || "";
  row[3] = record.companyName || "";
  row[4] = record.poNumber || "";
  row[5] = record.poDate || "";
  row[6] = record.salesType || "";
  row[7] = record.accountManager || "";
  row[8] = record.currency || "";
  row[9] = toNumber(record.grandTotal);

  for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
    row[10 + index] = products[index]?.type || "";
  }

  for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
    const product = products[index] || {};
    const startColumn = 20 + index * 6;
    row[startColumn] = product.name || "";
    row[startColumn + 1] = product.description || "";
    row[startColumn + 2] = product.code || "";
    row[startColumn + 3] = toNumber(product.quantity);
    row[startColumn + 4] = toNumber(product.unitPrice);
    row[startColumn + 5] = toNumber(product.totalPrice);
  }

  row[80] = toNumber(record.subtotal);
  row[81] = toNumber(record.vat);
  row[82] = record.address || "";
  row[83] = record.tin || "";
  row[84] = record.endUserName || "";
  row[85] = record.endUserEmail || "";
  row[86] = record.endUserContact || "";
  row[87] = record.billingName || "";
  row[88] = record.billingEmail || "";
  row[89] = record.billingContact || "";
  row[90] = record.purchaseOrderUrl || "";
  row[91] = record.contractUrl || "";
  row[92] = record.bomSowUrl || "";
  row[93] = record.birUrl || "";
  row[94] = record.sofDate || "";
  row[95] = record.preSales || "";
  row[96] = record.taxType || "";
  row[97] = record.paymentTerms || "";
  row[98] = record.salesOthers || "";
  row[106] = record.remarks || "";

  return row;
}

function rowToRecord(row) {
  const products = [];

  for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
    const startColumn = 20 + index * 6;
    products.push({
      type: row[10 + index] || "",
      name: row[startColumn] || "",
      description: row[startColumn + 1] || "",
      code: row[startColumn + 2] || "",
      quantity: toNumber(row[startColumn + 3]),
      unitPrice: toNumber(row[startColumn + 4]),
      totalPrice: toNumber(row[startColumn + 5]),
    });
  }

  return {
    rowNumber: row[0],
    status: row[1] || "PENDING",
    sofNo: row[2] || "",
    companyName: row[3] || "",
    poNumber: row[4] || "",
    poDate: dateToInputValue(row[5]),
    salesType: row[6] || "",
    accountManager: row[7] || "",
    currency: row[8] || "",
    grandTotal: toNumber(row[9]),
    products,
    subtotal: toNumber(row[80]),
    vat: toNumber(row[81]),
    address: row[82] || "",
    tin: row[83] || "",
    endUserName: row[84] || "",
    endUserEmail: row[85] || "",
    endUserContact: row[86] || "",
    billingName: row[87] || "",
    billingEmail: row[88] || "",
    billingContact: row[89] || "",
    purchaseOrderUrl: row[90] || "",
    contractUrl: row[91] || "",
    bomSowUrl: row[92] || "",
    birUrl: row[93] || "",
    sofDate: dateToInputValue(row[94]),
    preSales: row[95] || "",
    taxType: row[96] || "",
    paymentTerms: row[97] || "",
    salesOthers: row[98] || "",
    remarks: row[106] || "",
  };
}

function databaseHeaders() {
  const headers = Array(TOTAL_COLUMNS).fill("");

  headers[0] = "Running No.";
  headers[1] = "Status";
  headers[2] = "SOF Number";
  headers[3] = "Company Name";
  headers[4] = "PO Number";
  headers[5] = "PO Date";
  headers[6] = "Sales Type";
  headers[7] = "Account Manager";
  headers[8] = "Currency";
  headers[9] = "Grand Total";

  for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
    headers[10 + index] = "Product " + (index + 1) + " Type";
  }

  for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
    const startColumn = 20 + index * 6;
    const productNumber = index + 1;
    headers[startColumn] = "Product " + productNumber + " Name";
    headers[startColumn + 1] = "Product " + productNumber + " Description";
    headers[startColumn + 2] = "Product " + productNumber + " Code";
    headers[startColumn + 3] = "Product " + productNumber + " Qty";
    headers[startColumn + 4] = "Product " + productNumber + " Unit Price";
    headers[startColumn + 5] = "Product " + productNumber + " Total Price";
  }

  headers[80] = "Subtotal";
  headers[81] = "VAT 12%";
  headers[82] = "Address";
  headers[83] = "TIN";
  headers[84] = "End User Name";
  headers[85] = "End User Email";
  headers[86] = "End User Contact";
  headers[87] = "Billing Name";
  headers[88] = "Billing Email";
  headers[89] = "Billing Contact";
  headers[90] = "Purchase Order URL";
  headers[91] = "Contract / Proposal URL";
  headers[92] = "BOM & SOW URL";
  headers[93] = "BIR Form 2303 URL";
  headers[94] = "SOF Date";
  headers[95] = "Pre-Sales";
  headers[96] = "Tax Type";
  headers[97] = "Payment Terms";
  headers[98] = "Others / specify here";

  for (let index = 99; index <= 105; index += 1) {
    headers[index] = "Reserved " + (index - 98);
  }

  headers[106] = "Remarks";

  return headers;
}

function toNumber(value) {
  const number = Number(value || 0);
  return Number.isFinite(number) ? number : 0;
}

function dateToInputValue(value) {
  if (!value) {
    return "";
  }

  if (Object.prototype.toString.call(value) === "[object Date]") {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }

  return String(value);
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
