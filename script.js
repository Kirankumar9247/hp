"use strict";

const DEFAULT_BRANDS = [
  { name: "J", price: 68 }, { name: "H", price: 61 },
  { name: "T", price: 60 }, { name: "HF", price: 81 },
  { name: "C", price: 42 }, { name: "10Rs. curd", price: 40 }
];
const money = value => `Rs ${value.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
const liters = value => value.toLocaleString("en-IN", { maximumFractionDigits: 6 });
const normalizeBrand = name => String(name).trim().replace(/\./g, "").replace(/[\s,;:!?]+$/g, "").replace(/\s+/g, " ").toLowerCase();
function today() {
  const date = new Date();
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

function readPrice(value) {
  const text = String(value).trim();
  if (!/^\d+(?:\.\d{1,2})?$/.test(text) || !Number.isSafeInteger(Math.round(Number(text) * 100))) {
    throw new Error("Enter a valid non-negative price with at most 2 decimal places.");
  }
  return Number(text);
}

function validateBrands(brands) {
  const seen = new Set();
  return brands.map(brand => {
    const name = String(brand.name ?? "").trim();
    const key = normalizeBrand(name);
    if (!key || name.length > 80 || /[\r\n]/.test(name)) throw new Error("Brand names must be 1–80 characters on one line.");
    if (seen.has(key)) throw new Error(`Duplicate brand name: ${name}. Use a unique name.`);
    seen.add(key);
    return { name, price: readPrice(brand.price) };
  });
}

function parseOrder(input, brands) {
  const errors = [];
  const combined = new Map();
  const priceTable = new Map(brands.map(brand => [normalizeBrand(brand.name), brand]));
  input.split(/\r?\n/).forEach((text, index) => {
    if (!text.trim()) return;
    // Anchor to the last number; embedded digits stay part of the brand name.
    const match = text.trim().match(/^(.*?)\s+([+-]?(?:\d+(?:\.\d+)?|\.\d+))\.*$/);
    const error = message => errors.push({ line: index + 1, text, message });
    if (!match) return error("Use a brand followed by a valid quantity, for example J 1.5.");
    const quantity = Number(match[2]);
    if (!(quantity > 0) || !Number.isFinite(quantity) || !Number.isSafeInteger(Math.round(quantity * 1e6)) || (match[2].split(".")[1] || "").length > 6) {
      return error("Quantity must be greater than zero, with at most 6 decimal places, and within the supported range.");
    }
    const key = normalizeBrand(match[1]);
    const brand = priceTable.get(key);
    if (!brand) return error(`Unknown brand “${match[1].trim()}”. Add it to Brand prices or correct this line.`);
    const previous = combined.get(key);
    const units = (previous ? previous.units : 0) + Math.round(quantity * 1e6);
    if (!Number.isSafeInteger(units)) return error("Combined quantity is too large.");
    combined.set(key, { name: brand.name, rate: brand.price, units });
  });
  if (!input.trim()) errors.push({ line: null, text: "", message: "Paste an order before calculating a bill." });
  const items = Array.from(combined.values(), item => ({
    name: item.name, rate: item.rate, quantity: item.units / 1e6,
    // Round each brand's amount to paise before summing money.
    cents: Math.round(item.units * Math.round(item.rate * 100) / 1e6)
  }));
  const totalUnits = Array.from(combined.values()).reduce((sum, item) => sum + item.units, 0);
  const totalCents = items.reduce((sum, item) => sum + item.cents, 0);
  if (!Number.isSafeInteger(totalUnits) || !Number.isSafeInteger(totalCents)) errors.push({ line: null, text: "", message: "This bill is too large to calculate safely." });
  return { items, totalLiters: totalUnits / 1e6, totalCents, errors };
}

function readBrands(workbook) {
  const sheet = workbook.Sheets["Milk Billing"];
  if (!sheet) throw new Error('The workbook needs one sheet named "Milk Billing".');
  if (sheet["!ref"] && XLSX.utils.decode_range(sheet["!ref"]).e.r > 10000) throw new Error("The Brands sheet is too large to open on this device.");
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", blankrows: false });
  const column = rows[0]?.findIndex((value, index) => value === "Brand" && rows[0][index + 1] === "PricePerLiter");
  if (column < 0 || rows[0]?.[column] !== "Brand" || rows[0]?.[column + 1] !== "PricePerLiter") throw new Error('The brand table needs columns "Brand" and "PricePerLiter".');
  const entries = rows.slice(1).map(row => ({ name: row[column], price: row[column + 1] }));
  while (entries.length && entries[entries.length - 1].name === "" && entries[entries.length - 1].price === "") entries.pop();
  return validateBrands(entries);
}

function readBills(workbook) {
  const sheet = workbook.Sheets["Milk Billing"];
  if (!sheet) throw new Error('The workbook needs one sheet named "Milk Billing".');
  if (!sheet["!ref"]) return [];
  const range = XLSX.utils.decode_range(sheet["!ref"]);
  if (range.e.r > 100000 || range.e.c > 1000) throw new Error("The Bills sheet is too large to open on this device.");
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, blankrows: true, range: 0 });
  const brandColumn = rows[0]?.findIndex((value, index) => value === "Brand" && rows[0][index + 1] === "PricePerLiter");
  if (brandColumn < 4) throw new Error("The Milk Billing sheet has no brand table in the expected columns.");
  rows.forEach(row => { row.length = brandColumn - 1; });
  while (rows.length && rows[rows.length - 1].every(cell => cell === null || cell === "")) rows.pop();
  for (let i = 0; i < rows.length; i += 2) {
    while (rows[i].length && rows[i][rows[i].length - 1] === null) rows[i].pop();
    const header = rows[i];
    const values = rows[i + 1];
    if (header.length < 4 || header[0] !== "Date" || header[header.length - 2] !== "Total Liters" || header[header.length - 1] !== "Total Amount" || !values || !/^\d{4}-\d{2}-\d{2}$/.test(values[0])) {
      throw new Error(`Bills rows ${i + 1}–${i + 2} do not use the expected two-row format. Open a workbook created by this app.`);
    }
    if (values.slice(header.length).some(value => value !== null && value !== "")) throw new Error(`Unexpected data after Bills row ${i + 2}. The file has not been changed.`);
    values.length = header.length;
    if (header.slice(1, -2).some(name => typeof name !== "string" || !normalizeBrand(name)) || values.slice(1).some(value => typeof value !== "number" || !Number.isFinite(value) || value < 0)) {
      throw new Error(`Bills rows ${i + 1}–${i + 2} contain an invalid brand, quantity or total. The file has not been changed.`);
    }
  }
  return rows;
}

function billRows(bill, date) {
  return [
    ["Date", ...bill.items.map(item => item.name), "Total Liters", "Total Amount"],
    [date, ...bill.items.map(item => item.quantity), bill.totalLiters, bill.totalCents / 100]
  ];
}

function makeWorkbook(workbook, brands, rows) {
  // Place the price table after the widest bill, leaving one blank column.
  const brandColumn = Math.max(3, ...rows.map(row => row.length)) + 1;
  const grid = Array.from({ length: Math.max(rows.length, brands.length + 1) }, (_, index) => {
    const line = [...(rows[index] || [])];
    line[brandColumn] = index ? brands[index - 1]?.name : "Brand";
    line[brandColumn + 1] = index ? brands[index - 1]?.price : "PricePerLiter";
    return line;
  });
  const sheet = XLSX.utils.aoa_to_sheet(grid);
  sheet["!ref"] = `A1:${XLSX.utils.encode_cell({ r: grid.length - 1, c: brandColumn + 1 })}`;
  const headingStyle = { font: { bold: true, color: { rgb: "17352E" } }, fill: { fgColor: { rgb: "E5F0E8" } } };
  [brandColumn, brandColumn + 1].forEach(column => { sheet[XLSX.utils.encode_cell({ r: 0, c: column })].s = headingStyle; });
  brands.forEach((_, index) => { sheet[XLSX.utils.encode_cell({ r: index + 1, c: brandColumn + 1 })].z = "0.00"; });
  rows.forEach((row, index) => row.forEach((_, column) => {
    const cell = sheet[XLSX.utils.encode_cell({ r: index, c: column })];
    if (!cell) return;
    if (index % 2 === 0) cell.s = headingStyle;
    else if (column === row.length - 1) { cell.s = { font: { bold: true } }; cell.z = "#,##0.00"; }
    else if (column > 0) cell.z = "0.######";
  }));
  sheet["!cols"] = Array.from({ length: brandColumn + 2 }, (_, index) => ({ wch: index === brandColumn ? 24 : index === 0 ? 15 : 18 }));
  return { ...workbook, SheetNames: ["Milk Billing"], Sheets: { "Milk Billing": sheet } };
}

function startApp() {
  const $ = id => document.getElementById(id);
  let workbook = null;
  let brands = [];
  let rows = [];
  const filename = "Milk Billing - tested.xlsx";
  let dirty = false;
  let calculated = null;
  let importing = false;
  let sheetPage = 0;
  let editingRow = null;
  const message = (text, error = false) => { $("message").textContent = text; $("message").classList.toggle("error", error); };
  const requireFile = () => {
    if (importing) { message("Please wait for the Excel file to finish opening.", true); return false; }
    if (!globalThis.XLSX) { message("The Excel library could not load. Connect to the internet and reload the app.", true); return false; }
    if (!workbook) { message("No workbook loaded. Open the latest Milk Billing - tested.xlsx file first.", true); $("file-heading").scrollIntoView({ block: "start" }); return false; }
    return true;
  };
  function invalidate() {
    calculated = null;
    $("result").hidden = true;
    $("errors").hidden = true;
    $("order").removeAttribute("aria-invalid");
  }
  function changed() {
    dirty = true;
    $("file-state").textContent = "Changes in memory — download the updated Excel file.";
    invalidate();
    renderSheet();
  }
  function renderSheet() {
    if (!workbook || $("sheet-view").hidden) return;
    try {
      const sheet = makeWorkbook(workbook, brands, rows).Sheets["Milk Billing"];
      const range = XLSX.utils.decode_range(sheet["!ref"]);
      const pageSize = 20;
      sheetPage = Math.min(sheetPage, Math.floor(range.e.r / pageSize));
      const start = sheetPage * pageSize;
      const end = Math.min(start + pageSize, range.e.r + 1);
      const header = document.createElement("tr");
      const corner = document.createElement("th");
      corner.textContent = "Row";
      header.append(corner);
      for (let column = 0; column <= range.e.c; column++) {
        const cell = document.createElement("th");
        cell.textContent = XLSX.utils.encode_col(column);
        header.append(cell);
      }
      $("sheet-columns").replaceChildren(header);
      $("sheet-rows").replaceChildren();
      for (let row = start; row < end; row++) {
        const line = document.createElement("tr");
        const number = document.createElement("th");
        number.scope = "row";
        number.textContent = row + 1;
        if (row % 2 === 0 && row < rows.length) {
          const actions = document.createElement("div");
          actions.className = "sheet-actions";
          for (const [label, action] of [["Edit bill", () => editBill(row)], ["Delete bill", () => deleteBill(row)]]) {
            const button = document.createElement("button");
            button.type = "button";
            button.className = "secondary";
            button.textContent = label;
            button.setAttribute("aria-label", `${label} for ${rows[row + 1][0]}, Excel rows ${row + 1}–${row + 2}`);
            button.addEventListener("click", action);
            actions.append(button);
          }
          number.append(actions);
        }
        line.append(number);
        for (let column = 0; column <= range.e.c; column++) {
          const cell = document.createElement("td");
          const value = sheet[XLSX.utils.encode_cell({ r: row, c: column })];
          cell.textContent = value ? XLSX.utils.format_cell(value) : "";
          line.append(cell);
        }
        $("sheet-rows").append(line);
      }
      $("sheet-position").textContent = `Rows ${start + 1}–${end} of ${range.e.r + 1}. Swipe the table sideways to see all columns.`;
      $("sheet-prev").disabled = sheetPage === 0;
      $("sheet-next").disabled = end > range.e.r;
    } catch (error) { message(`Could not show the sheet: ${error.message}`, true); }
  }
  function clearEdit() {
    editingRow = null;
    $("editing-status").hidden = true;
    $("cancel-edit").hidden = true;
    $("save-bill").textContent = "Save Bill & Download Excel";
    $("today").textContent = today();
  }
  function editBill(index) {
    if (!requireFile()) return;
    if ($("order").value.trim() && !confirm("Replace the current order with this saved bill?")) return;
    editingRow = index;
    $("order").value = rows[index].slice(1, -2).map((name, column) => `${name} ${rows[index + 1][column + 1]}`).join("\n");
    invalidate();
    const date = rows[index + 1][0];
    $("today").textContent = date;
    $("editing-status").textContent = `Editing the saved bill for ${date}. Amounts will use current brand prices.`;
    $("editing-status").hidden = false;
    $("cancel-edit").hidden = false;
    $("save-bill").textContent = "Update Bill & Download Excel";
    $("order").scrollIntoView({ block: "center", behavior: "smooth" });
  }
  function deleteBill(index) {
    if (!requireFile()) return;
    const date = rows[index + 1][0];
    if (!confirm(`Delete the saved bill for ${date} in Excel rows ${index + 1}–${index + 2}?`)) return;
    const nextRows = rows.map(row => [...row]);
    nextRows.splice(index, 2);
    try {
      const next = makeWorkbook(workbook, brands, nextRows);
      download(next);
      workbook = next; rows = nextRows;
      if (editingRow !== null) { clearEdit(); $("order").value = ""; invalidate(); }
      renderSheet();
      message(`Bill for ${date} deleted; download requested. Replace the old Excel file with the updated copy.`);
    } catch (error) { message(`Could not delete bill: ${error.message}. No bill was removed; please retry.`, true); }
  }
  function renderBrands() {
    $("brand-rows").replaceChildren();
    brands.forEach((brand, index) => {
      const row = document.createElement("tr");
      const name = row.insertCell();
      name.textContent = brand.name;
      const input = document.createElement("input");
      input.type = "text";
      input.inputMode = "decimal";
      input.value = brand.price.toFixed(2);
      input.setAttribute("aria-label", `Price per liter for ${brand.name}`);
      input.addEventListener("change", () => {
        if (!requireFile()) { input.value = brand.price.toFixed(2); return; }
        try {
          brand.price = readPrice(input.value);
          input.value = brand.price.toFixed(2);
          input.removeAttribute("aria-invalid");
          changed();
          message(`Price updated for ${brand.name}. Download the updated Excel file.`);
        } catch (error) {
          input.value = brand.price.toFixed(2);
          message(`${error.message} The previous price was kept.`, true);
        }
      });
      row.insertCell().append(input);
      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "delete";
      remove.textContent = "Delete";
      remove.setAttribute("aria-label", `Delete ${brand.name}`);
      remove.addEventListener("click", () => {
        if (!requireFile() || !confirm(`Delete brand “${brand.name}”? Earlier bills will not change.`)) return;
        brands.splice(index, 1);
        changed(); renderBrands();
        message("Brand deleted. Download the updated Excel file.");
      });
      row.insertCell().append(remove);
      $("brand-rows").append(row);
    });
  }
  function canSwitch() {
    return !(dirty || $("order").value.trim()) || confirm("Open another workbook? Changes that have not been downloaded and the current order will be lost.");
  }
  function connect(next, loadedBrands, loadedRows) {
    workbook = next; brands = loadedBrands; rows = loadedRows; dirty = false;
    $("file-name").textContent = filename;
    $("file-state").textContent = `${rows.length / 2} saved bill(s). Ready for today's order.`;
    $("download").disabled = false;
    $("view-sheet").disabled = false;
    $("order").value = "";
    clearEdit();
    invalidate(); renderBrands();
    sheetPage = 0;
    renderSheet();
  }
  function loadWorkbook(data) {
    const next = XLSX.read(new Uint8Array(data), { type: "array", cellStyles: true });
    if (next.SheetNames.length !== 1 || next.SheetNames[0] !== "Milk Billing") throw new Error('Choose the one-sheet "Milk Billing - tested.xlsx" workbook.');
    const loadedBrands = readBrands(next);
    const loadedRows = readBills(next);
    connect(next, loadedBrands, loadedRows);
    message("Workbook opened. You're ready to calculate a bill.");
  }
  $("file-input").addEventListener("change", async event => {
    const file = event.target.files[0];
    event.target.value = "";
    if (!file || importing || !canSwitch()) return;
    if (!globalThis.XLSX) { message("The Excel library could not load. Connect and reload.", true); return; }
    if (!/\.xlsx$/i.test(file.name) || file.size > 10 * 1024 * 1024) { message("Choose an .xlsx file smaller than 10 MB.", true); return; }
    importing = true;
    message("Opening Excel file…");
    try {
      const data = await file.arrayBuffer();
      loadWorkbook(data);
    } catch (error) { message(`Could not open this workbook. ${error.message} Your current workbook has not changed.`, true); }
    finally { importing = false; }
  });
  $("add-brand").addEventListener("submit", event => {
    event.preventDefault();
    if (!requireFile()) return;
    try {
      brands = validateBrands([...brands, { name: $("brand-name").value, price: $("brand-price").value }]);
      changed(); renderBrands(); $("add-brand").reset();
      message("Brand added. Download the updated Excel file.");
    } catch (error) { message(error.message, true); }
  });
  $("order").addEventListener("input", invalidate);
  $("calculate").addEventListener("click", () => {
    invalidate();
    if (!requireFile()) return;
    const bill = parseOrder($("order").value, brands);
    if (bill.errors.length) {
      $("errors").replaceChildren();
      bill.errors.forEach(error => {
        const line = document.createElement("p");
        line.textContent = `${error.line ? `Line ${error.line}: ${error.text.trim()} — ` : ""}${error.message}`;
        $("errors").append(line);
      });
      $("errors").hidden = false;
      $("order").setAttribute("aria-invalid", "true");
      return;
    }
    calculated = bill;
    $("result-rows").replaceChildren();
    bill.items.forEach(item => {
      const row = document.createElement("tr");
      [item.name, liters(item.quantity), item.rate.toFixed(2), (item.cents / 100).toFixed(2)].forEach(value => { row.insertCell().textContent = value; });
      $("result-rows").append(row);
    });
    $("total-liters").textContent = liters(bill.totalLiters);
    $("total-amount").textContent = money(bill.totalCents / 100);
    $("today").textContent = editingRow === null ? today() : rows[editingRow + 1][0];
    $("result").hidden = false;
    $("result").scrollIntoView({ block: "start", behavior: "smooth" });
  });
  function download(next) {
    // Browsers cannot confirm that the user accepted a download or replaced a file.
    XLSX.writeFile(next, filename, { bookType: "xlsx", compression: true });
    $("file-state").textContent = "Download requested — keep the downloaded copy before closing.";
    dirty = false;
  }
  $("download").addEventListener("click", () => {
    if (!requireFile()) return;
    try {
      const next = makeWorkbook(workbook, brands, rows);
      download(next); workbook = next;
      message("Download the updated Excel file and replace the old one. If the download was cancelled, tap Download Updated Excel again.");
    } catch (error) { message(`Could not download Excel: ${error.message}. Your changes are still in memory; please retry.`, true); }
  });
  $("view-sheet").addEventListener("click", () => {
    if (!requireFile()) return;
    $("sheet-view").hidden = !$("sheet-view").hidden;
    $("view-sheet").setAttribute("aria-expanded", String(!$("sheet-view").hidden));
    $("view-sheet").textContent = $("sheet-view").hidden ? "View Excel Sheet" : "Close Sheet View";
    renderSheet();
    if (!$("sheet-view").hidden) $("sheet-view").scrollIntoView({ block: "start", behavior: "smooth" });
  });
  $("sheet-prev").addEventListener("click", () => { sheetPage--; renderSheet(); });
  $("sheet-next").addEventListener("click", () => { sheetPage++; renderSheet(); });
  $("cancel-edit").addEventListener("click", () => { clearEdit(); $("order").value = ""; invalidate(); });
  function saveBill(replace = false) {
    $("duplicate-dialog").close();
    if (!requireFile() || !calculated) return;
    const date = editingRow === null ? today() : rows[editingRow + 1][0];
    const nextRows = rows.map(row => [...row]);
    let previous = -1;
    for (let i = 1; i < nextRows.length; i += 2) if (nextRows[i][0] === date) previous = i - 1;
    const block = billRows(calculated, date);
    if (editingRow !== null) nextRows.splice(editingRow, 2, ...block);
    else if (replace && previous >= 0) nextRows.splice(previous, 2, ...block);
    else nextRows.push(...block);
    try {
      const next = makeWorkbook(workbook, brands, nextRows);
      download(next);
      workbook = next; rows = nextRows;
      renderSheet();
      $("order").value = "";
      const edited = editingRow !== null;
      clearEdit();
      invalidate();
      message(`Bill ${edited || replace && previous >= 0 ? "updated" : "saved"} for ${date}; download requested. Download the updated Excel file and replace the old one. If cancelled, use Download Updated Excel to retry.`);
      $("message").scrollIntoView({ block: "center", behavior: "smooth" });
    } catch (error) { message(`Could not save the bill: ${error.message}. The order is still here; please retry.`, true); }
  }
  $("save-bill").addEventListener("click", () => {
    if (!requireFile() || !calculated) return;
    if (editingRow !== null) { saveBill(true); return; }
    if (rows.some((row, index) => index % 2 === 1 && row[0] === today())) $("duplicate-dialog").showModal();
    else saveBill();
  });
  $("replace-bill").addEventListener("click", () => saveBill(true));
  $("append-bill").addEventListener("click", () => saveBill());
  $("cancel-save").addEventListener("click", () => $("duplicate-dialog").close());
  window.addEventListener("beforeunload", event => {
    if (dirty || $("order").value.trim()) { event.preventDefault(); event.returnValue = ""; }
  });
  $("today").textContent = today();
  renderBrands();
  if (!globalThis.XLSX) message("Excel support could not load. Connect to the internet and reload before opening a file.", true);
  if (globalThis.XLSX && location.protocol !== "file:") {
    importing = true;
    fetch("./Milk Billing - tested.xlsx", { cache: "no-store" }).then(response => {
      if (!response.ok) throw new Error(`HTTP ${response.status}`);
      return response.arrayBuffer();
    }).then(data => {
      if (!workbook && !dirty && !$("order").value.trim()) loadWorkbook(data);
      else $("file-state").textContent = "Open your latest workbook before saving.";
    }).catch(error => { $("file-state").textContent = "Open your latest downloaded workbook to continue."; message(`Could not load the supplied workbook: ${error.message}. Use Open Latest Excel File.`, true); })
      .finally(() => { importing = false; });
  } else if (location.protocol === "file:") $("file-state").textContent = "Use Open Latest Excel File to select the workbook.";
  if ("serviceWorker" in navigator && ["https:", "http:"].includes(location.protocol)) {
    navigator.serviceWorker.register("./sw.js").then(registration => {
      const ready = () => { $("offline-status").textContent = "Ready offline · Your Excel file stays on your device"; };
      if (registration.active) ready();
      else {
        const worker = registration.installing || registration.waiting;
        worker?.addEventListener("statechange", () => {
          if (worker.state === "activated") ready();
          if (worker.state === "redundant") $("offline-status").textContent = "Offline setup failed. Connect to the internet and reload to retry.";
        });
      }
    }).catch(() => { $("offline-status").textContent = "Offline setup unavailable. Use HTTPS or localhost and reload online."; });
  } else $("offline-status").textContent = "For installation and offline use, open this app from HTTPS or localhost.";
}

// Run `node script.js --self-test` for the small dependency-free logic check.
function selfTest() {
  const assert = require("node:assert/strict");
  const sample = parseOrder("J. 10.\nH. 2.\nT 2\nHF 2\nC. 5\n10Rs. curd 5", DEFAULT_BRANDS);
  assert.equal(sample.errors.length, 0);
  assert.equal(sample.totalLiters, 26);
  assert.equal(sample.totalCents, 149400);
  const decimals = parseOrder(" j.\t1.5\nJ 0.5\n\n10rs curd .5", DEFAULT_BRANDS);
  assert.deepEqual(decimals.items.map(item => [item.name, item.quantity]), [["J", 2], ["10Rs. curd", .5]]);
  for (const input of ["", "J -1", "J 0", "J 1.2.3", "J two", "Unknown 2", "J 2 liters", "J 1e3"]) assert.ok(parseOrder(input, DEFAULT_BRANDS).errors.length, input);
  assert.throws(() => validateBrands([{ name: "J", price: 1 }, { name: "j.", price: 2 }]), /Duplicate/);
  assert.throws(() => readPrice(""));
  assert.throws(() => readPrice("-1"));
  assert.throws(() => readPrice("1.001"));
  assert.equal(billRows(sample, "2026-12-02").length, 2);
  assert.equal(billRows(sample, "2026-12-02")[1][8], 1494);
  console.log("Logic self-check passed: parsing, duplicate brands, validation, totals and bill rows.");
}
if (typeof document !== "undefined") startApp();
if (typeof module !== "undefined") {
  module.exports = { parseOrder, validateBrands, readBrands, readBills, makeWorkbook, billRows, DEFAULT_BRANDS, today };
  if (require.main === module && process.argv.includes("--self-test")) selfTest();
}
