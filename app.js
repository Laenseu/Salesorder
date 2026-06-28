(function () {
  const STORAGE_KEY = "salesOrderRecords.v1";
  const PRODUCT_ROW_COUNT = 10;
  const VAT_RATE = 0.12;
  const CONFIG = window.SALES_ORDER_CONFIG || {};

  const productTypes = ["", "LICENSE", "HARDWARE", "SOFTWARE", "SERVICES", "SUBSCRIPTION"];
  const productNames = ["", "Splashtop", "Microsoft", "Fortinet", "Sophos", "Hardware", "Professional Services"];

  const form = document.querySelector("#salesOrderForm");
  const productRows = document.querySelector("#productRows");
  const statusPill = document.querySelector("#recordStatus");
  const searchSof = document.querySelector("#searchSof");

  const dialog = document.querySelector("#messageDialog");
  const dialogTitle = document.querySelector("#dialogTitle");
  const dialogMessage = document.querySelector("#dialogMessage");
  let eventsBound = false;

  const money = new Intl.NumberFormat("en-PH", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

  function hasSheetBackend() {
    return Boolean(CONFIG.appsScriptWebAppUrl);
  }

  async function apiRequest(action, payload = {}) {
    if (!hasSheetBackend()) {
      throw new Error("Apps Script Web App URL is not configured yet.");
    }

    const response = await fetch(CONFIG.appsScriptWebAppUrl, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ action, ...payload }),
    });
    const result = await response.json();

    if (!result.ok) {
      throw new Error(result.error || "Google Sheet request failed.");
    }

    return result;
  }

  function getLocalRecords() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY)) || [];
    } catch {
      return [];
    }
  }

  function setLocalRecords(records) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
  }

  async function listRecords() {
    if (hasSheetBackend()) {
      const result = await apiRequest("list");
      return result.records || [];
    }
    return getLocalRecords();
  }

  async function findRecord(sofNo) {
    if (hasSheetBackend()) {
      const result = await apiRequest("search", { sofNo });
      return result.record || null;
    }
    return getLocalRecords().find((record) => record.sofNo === sofNo) || null;
  }

  async function nextSofNumber() {
    if (hasSheetBackend()) {
      const result = await apiRequest("nextSofNumber");
      return result.sofNo;
    }

    const year = new Date().getFullYear();
    const recordsThisYear = getLocalRecords().filter((record) => record.sofNo?.startsWith(`SOF${year}`));
    return `SOF${year}${String(recordsThisYear.length + 1).padStart(4, "0")}`;
  }

  async function createRecord(record) {
    if (hasSheetBackend()) {
      const result = await apiRequest("save", { record });
      return result.record;
    }

    const records = getLocalRecords();
    const savedRecord = {
      ...record,
      status: "PENDING",
      createdAt: new Date().toISOString(),
      rowNumber: records.length + 1,
    };

    records.push(savedRecord);
    setLocalRecords(records);
    return savedRecord;
  }

  async function updateRecord(record) {
    if (hasSheetBackend()) {
      const result = await apiRequest("edit", { record });
      return result.record;
    }

    const records = getLocalRecords();
    const index = records.findIndex((item) => item.sofNo === record.sofNo);
    if (index === -1) {
      throw new Error("No matching record was found.");
    }

    records[index] = {
      ...records[index],
      ...record,
      status: records[index].status === "DRAFT" ? "PENDING" : records[index].status,
      updatedAt: new Date().toISOString(),
    };
    setLocalRecords(records);
    return records[index];
  }

  async function removeRecord(sofNo) {
    if (hasSheetBackend()) {
      await apiRequest("delete", { sofNo });
      return;
    }

    const records = getLocalRecords();
    const filtered = records.filter((record) => record.sofNo !== sofNo);
    if (records.length === filtered.length) {
      throw new Error("No matching record was found.");
    }
    setLocalRecords(filtered);
  }

  async function submitRecord(sofNo) {
    if (hasSheetBackend()) {
      const result = await apiRequest("submit", { sofNo });
      return result.record;
    }

    const records = getLocalRecords();
    const index = records.findIndex((record) => record.sofNo === sofNo);
    if (index === -1) {
      throw new Error("Please save this SOF before submitting for approval.");
    }

    if (records[index].status === "APPROVED" || records[index].status === "DISAPPROVED") {
      throw new Error(`The SOF No. ${sofNo} is already ${records[index].status}.`);
    }

    records[index].status = "SUBMITTED";
    records[index].submittedAt = new Date().toISOString();
    setLocalRecords(records);
    return records[index];
  }

  function showMessage(title, message) {
    dialogTitle.textContent = title;
    dialogMessage.textContent = message;
    if (typeof dialog.showModal === "function") {
      dialog.showModal();
      return;
    }
    alert(`${title}\n\n${message}`);
  }

  function todayAsInputDate() {
    return new Date().toISOString().slice(0, 10);
  }

  function optionHtml(values) {
    return values.map((value) => `<option>${value}</option>`).join("");
  }

  function buildProductRows() {
    productRows.innerHTML = "";

    for (let index = 0; index < PRODUCT_ROW_COUNT; index += 1) {
      const row = document.createElement("tr");
      row.innerHTML = `
        <td><select data-product-field="type" data-index="${index}">${optionHtml(productTypes)}</select></td>
        <td><select data-product-field="name" data-index="${index}">${optionHtml(productNames)}</select></td>
        <td><textarea data-product-field="description" data-index="${index}" class="uppercase"></textarea></td>
        <td><input data-product-field="code" data-index="${index}" class="uppercase" /></td>
        <td><input data-product-field="quantity" data-index="${index}" type="number" min="0" step="1" /></td>
        <td><input data-product-field="unitPrice" data-index="${index}" type="number" min="0" step="0.01" /></td>
        <td class="numeric" data-line-total="${index}">0.00</td>
      `;
      productRows.appendChild(row);
    }
  }

  function field(name) {
    return form.querySelector(`[data-field="${name}"]`);
  }

  function fields() {
    return Array.from(form.querySelectorAll("[data-field]"));
  }

  function productInputs() {
    return Array.from(form.querySelectorAll("[data-product-field]"));
  }

  function setStatus(status) {
    statusPill.textContent = (status || "DRAFT").toUpperCase();
  }

  function calculateTotals() {
    const products = getProductsFromForm();
    const subtotal = products.reduce((sum, product) => sum + product.totalPrice, 0);
    const taxType = field("taxType").value;
    const vat = taxType === "VAT" ? subtotal * VAT_RATE : 0;
    const grandTotal = subtotal + vat;

    products.forEach((product, index) => {
      const totalCell = document.querySelector(`[data-line-total="${index}"]`);
      totalCell.textContent = money.format(product.totalPrice);
    });

    document.querySelector("#subtotal").textContent = money.format(subtotal);
    document.querySelector("#vat").textContent = money.format(vat);
    document.querySelector("#grandTotal").textContent = money.format(grandTotal);

    return { subtotal, vat, grandTotal };
  }

  function getProductsFromForm() {
    const products = Array.from({ length: PRODUCT_ROW_COUNT }, () => ({
      type: "",
      name: "",
      description: "",
      code: "",
      quantity: 0,
      unitPrice: 0,
      totalPrice: 0,
    }));

    productInputs().forEach((input) => {
      const index = Number(input.dataset.index);
      const key = input.dataset.productField;
      const isNumeric = key === "quantity" || key === "unitPrice";
      products[index][key] = isNumeric ? Number(input.value || 0) : input.value.trim();
    });

    products.forEach((product) => {
      product.totalPrice = product.quantity * product.unitPrice;
    });

    return products;
  }

  function setProducts(products = []) {
    productInputs().forEach((input) => {
      const product = products[Number(input.dataset.index)] || {};
      input.value = product[input.dataset.productField] ?? "";
    });
    calculateTotals();
  }

  function collectRecord() {
    const totals = calculateTotals();
    const data = {};
    fields().forEach((input) => {
      data[input.dataset.field] = input.value.trim();
    });

    return {
      ...data,
      id: data.sofNo,
      status: statusPill.textContent === "DRAFT" ? "PENDING" : statusPill.textContent,
      products: getProductsFromForm(),
      subtotal: totals.subtotal,
      vat: totals.vat,
      grandTotal: totals.grandTotal,
      updatedAt: new Date().toISOString(),
    };
  }

  function populateForm(record) {
    fields().forEach((input) => {
      input.value = record[input.dataset.field] ?? "";
    });
    setProducts(record.products);
    setStatus(record.status || "PENDING");
  }

  function clearValidation() {
    fields().forEach((input) => input.classList.remove("invalid"));
    productInputs().forEach((input) => input.classList.remove("invalid"));
  }

  function requireInput(input) {
    if (input.value.trim()) {
      return true;
    }
    input.classList.add("invalid");
    return false;
  }

  async function validateRecord({ allowExisting = false } = {}) {
    clearValidation();
    const requiredFields = [
      "companyName",
      "address",
      "tin",
      "sofNo",
      "sofDate",
      "accountManager",
      "preSales",
      "poNumber",
      "poDate",
      "currency",
      "salesType",
      "taxType",
      "paymentTerms",
      "endUserName",
      "billingName",
      "endUserEmail",
      "billingEmail",
      "endUserContact",
      "billingContact",
    ];

    const missingFields = requiredFields.filter((name) => !requireInput(field(name)));
    const products = getProductsFromForm();
    const completedLines = products.filter(
      (product) => product.type && product.name && product.description && product.quantity > 0 && product.unitPrice > 0,
    );
    const partialLines = products.filter((product) => {
      const values = [product.type, product.name, product.description, product.code, product.quantity, product.unitPrice];
      return values.some(Boolean) && !(product.type && product.name && product.description && product.quantity > 0 && product.unitPrice > 0);
    });

    partialLines.forEach((partialProduct) => {
      const index = products.indexOf(partialProduct);
      productInputs()
        .filter((input) => Number(input.dataset.index) === index)
        .forEach((input) => input.classList.add("invalid"));
    });

    if (!completedLines.length) {
      productInputs()
        .filter((input) => Number(input.dataset.index) === 0)
        .forEach((input) => input.classList.add("invalid"));
    }

    const duplicate = await findRecord(field("sofNo").value.trim());
    if (duplicate && !allowExisting) {
      field("sofNo").classList.add("invalid");
      showMessage("Duplicate SOF", "The SOF number already exists. Use Edit for existing records or click New.");
      return false;
    }

    if (missingFields.length || partialLines.length || !completedLines.length) {
      showMessage("Missing Details", "Please complete the highlighted fields before saving.");
      return false;
    }

    return true;
  }

  async function resetFormForNewRecord() {
    form.reset();
    clearValidation();
    setProducts([]);
    field("sofNo").value = await nextSofNumber();
    field("sofDate").value = todayAsInputDate();
    field("poDate").value = todayAsInputDate();
    field("currency").value = "PHP";
    field("taxType").value = "VAT";
    field("paymentTerms").value = "15 DAYS";
    searchSof.value = "";
    setStatus("DRAFT");
    calculateTotals();
  }

  async function newRecord() {
    if (!confirm("Do you want to add a new record?")) {
      return;
    }
    await resetFormForNewRecord();
  }

  async function saveRecord() {
    if (!confirm("Do you want to save the data?")) {
      return;
    }
    if (!(await validateRecord())) {
      return;
    }

    const record = await createRecord({
      ...collectRecord(),
      status: "PENDING",
    });
    populateForm(record);
    showMessage("Saved", hasSheetBackend() ? "Data has been saved to the Google Sheet." : "Data has been saved locally.");
  }

  async function editRecord() {
    if (!confirm("Do you want to edit the record?")) {
      return;
    }
    const sofNo = field("sofNo").value.trim() || searchSof.value.trim();
    if (!sofNo) {
      showMessage("No SOF ID", "No SOF ID entered.");
      return;
    }

    const existingRecord = await findRecord(sofNo);
    if (!existingRecord) {
      showMessage("No Record Found", "Search for an existing SOF number before editing.");
      return;
    }

    if (!(await validateRecord({ allowExisting: true }))) {
      return;
    }

    const record = await updateRecord({
      ...existingRecord,
      ...collectRecord(),
      sofNo: existingRecord.sofNo,
    });
    populateForm(record);
    showMessage("Updated", hasSheetBackend() ? "Data updated in the Google Sheet." : "Data updated locally.");
  }

  async function searchRecord() {
    const sofNo = searchSof.value.trim();
    if (!sofNo) {
      showMessage("Blank Search", "The SOF number is blank. Please enter a value.");
      return;
    }

    const record = await findRecord(sofNo);
    if (!record) {
      clearValidation();
      showMessage("Not Found", `SOF No. "${sofNo}" cannot be found.`);
      return;
    }

    populateForm(record);
    showMessage("Record Loaded", `${sofNo} has been loaded.`);
  }

  async function deleteRecord() {
    const sofNo = field("sofNo").value.trim() || searchSof.value.trim();
    if (!sofNo) {
      showMessage("No SOF ID", "No SOF ID entered.");
      return;
    }
    if (!confirm(`Do you want to delete ${sofNo}?`)) {
      return;
    }

    await removeRecord(sofNo);
    await resetFormForNewRecord();
    showMessage("Deleted", hasSheetBackend() ? "Record is deleted from the Google Sheet." : "Record is deleted locally.");
  }

  async function submitApproval() {
    const sofNo = field("sofNo").value.trim();
    if (!sofNo) {
      showMessage("No SOF ID", "No SOF ID entered.");
      return;
    }

    const record = await submitRecord(sofNo);
    populateForm(record);

    const subject = encodeURIComponent(`Approval Request for SOF No: ${sofNo}`);
    const body = encodeURIComponent(
      [
        "Dear Approver,",
        "",
        "Good Day!",
        "A new Sales Order requires your approval.",
        "",
        `SOF NO: ${sofNo}`,
        `Company Name: ${field("companyName").value}`,
        `Account Manager: ${field("accountManager").value}`,
        `Sales Type: ${field("salesType").value}`,
        `Currency: ${field("currency").value}`,
        `Grand Total: ${document.querySelector("#grandTotal").textContent}`,
      ].join("\n"),
    );

    showMessage(
      "Approval Submitted",
      `Status changed to SUBMITTED. Mail draft link: mailto:peachy.fuentes@serviceitplus.com?subject=${subject}&body=${body}`,
    );
  }

  async function exportJson() {
    const blob = new Blob([JSON.stringify(await listRecords(), null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `sales-order-records-${Date.now()}.json`;
    link.click();
    URL.revokeObjectURL(url);
  }

  function uppercaseHandler(event) {
    if (!event.target.classList.contains("uppercase")) {
      return;
    }
    const start = event.target.selectionStart;
    const end = event.target.selectionEnd;
    event.target.value = event.target.value.toUpperCase();
    if (typeof start === "number") {
      event.target.setSelectionRange(start, end);
    }
  }

  function runAction(action) {
    action().catch((error) => {
      showMessage("Error", error.message);
    });
  }

  function bindEvents() {
    if (eventsBound) {
      return;
    }

    eventsBound = true;
    document.querySelector("#newBtn").addEventListener("click", () => runAction(newRecord));
    document.querySelector("#saveBtn").addEventListener("click", () => runAction(saveRecord));
    document.querySelector("#editBtn").addEventListener("click", () => runAction(editRecord));
    document.querySelector("#searchBtn").addEventListener("click", () => runAction(searchRecord));
    document.querySelector("#submitBtn").addEventListener("click", () => runAction(submitApproval));
    document.querySelector("#deleteBtn").addEventListener("click", () => runAction(deleteRecord));
    document.querySelector("#exportBtn").addEventListener("click", () => runAction(exportJson));
    document.querySelector("#dialogClose").addEventListener("click", () => dialog.close());
    form.addEventListener("input", (event) => {
      uppercaseHandler(event);
      calculateTotals();
    });
    form.addEventListener("change", calculateTotals);
    searchSof.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        runAction(searchRecord);
      }
    });
  }

  async function init() {
    buildProductRows();
    bindEvents();
    await resetFormForNewRecord();
  }

  init().catch((error) => {
    buildProductRows();
    bindEvents();
    field("sofNo").value = `SOF${new Date().getFullYear()}0001`;
    field("sofDate").value = todayAsInputDate();
    field("poDate").value = todayAsInputDate();
    calculateTotals();
    showMessage("Setup Needed", error.message);
  });
})();
