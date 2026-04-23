"use strict";

const REQUIRED_COLUMNS = [
  "Supplier Name",
  "GSTIN",
  "Invoice Number",
  "Invoice Date",
  "Taxable Value",
  "CGST Amount",
  "SGST Amount",
  "IGST Amount",
  "Total Amount",
];

const GST_STATE_MAP = {
  "01": "Jammu & Kashmir",
  "02": "Himachal Pradesh",
  "03": "Punjab",
  "04": "Chandigarh",
  "05": "Uttarakhand",
  "06": "Haryana",
  "07": "Delhi",
  "08": "Rajasthan",
  "09": "Uttar Pradesh",
  "10": "Bihar",
  "11": "Sikkim",
  "12": "Arunachal Pradesh",
  "13": "Nagaland",
  "14": "Manipur",
  "15": "Mizoram",
  "16": "Tripura",
  "17": "Meghalaya",
  "18": "Assam",
  "19": "West Bengal",
  "20": "Jharkhand",
  "21": "Odisha",
  "22": "Chhattisgarh",
  "23": "Madhya Pradesh",
  "24": "Gujarat",
  "26": "Dadra & Nagar Haveli and Daman & Diu",
  "27": "Maharashtra",
  "29": "Karnataka",
  "30": "Goa",
  "31": "Lakshadweep",
  "32": "Kerala",
  "33": "Tamil Nadu",
  "34": "Puducherry",
  "35": "Andaman & Nicobar Islands",
  "36": "Telangana",
  "37": "Andhra Pradesh",
  "38": "Ladakh",
  "97": "Other Territory",
};

const state = {
  file: null,
  result: null,
};

const elements = {
  fileInput: document.getElementById("excel-file"),
  processButton: document.getElementById("process-file"),
  downloadTemplateButton: document.getElementById("download-template"),
  downloadZipButton: document.getElementById("download-zip"),
  downloadLedgersButton: document.getElementById("download-ledgers"),
  downloadVouchersButton: document.getElementById("download-vouchers"),
  downloadReportButton: document.getElementById("download-report"),
  statusBanner: document.getElementById("status-banner"),
  issuesTableBody: document.getElementById("issues-table-body"),
  previewTableBody: document.getElementById("preview-table-body"),
  summaryCards: Array.from(document.querySelectorAll("#summary-cards strong")),
  companyName: document.getElementById("company-name"),
  purchaseLedgerName: document.getElementById("purchase-ledger-name"),
  cgstLedgerName: document.getElementById("cgst-ledger-name"),
  sgstLedgerName: document.getElementById("sgst-ledger-name"),
  igstLedgerName: document.getElementById("igst-ledger-name"),
  roundoffLedgerName: document.getElementById("roundoff-ledger-name"),
  supplierParentGroup: document.getElementById("supplier-parent-group"),
  billAllocationType: document.getElementById("bill-allocation-type"),
};

wireEvents();

function wireEvents() {
  elements.fileInput.addEventListener("change", (event) => {
    state.file = event.target.files?.[0] ?? null;
    if (!state.file) {
      setStatus("Upload a workbook to begin.", "muted");
      return;
    }

    setStatus(`Selected file: ${state.file.name}`, "warning");
  });

  elements.processButton.addEventListener("click", processWorkbook);
  elements.downloadTemplateButton.addEventListener("click", downloadTemplate);
  elements.downloadZipButton.addEventListener("click", downloadZip);
  elements.downloadLedgersButton.addEventListener("click", () => {
    if (!state.result) {
      return;
    }
    downloadTextFile("supplier-ledgers.xml", state.result.ledgerXml, "application/xml");
  });
  elements.downloadVouchersButton.addEventListener("click", () => {
    if (!state.result) {
      return;
    }
    downloadTextFile(
      "purchase-vouchers.xml",
      state.result.voucherXml,
      "application/xml",
    );
  });
  elements.downloadReportButton.addEventListener("click", () => {
    if (!state.result) {
      return;
    }
    downloadBlob("review-report.xlsx", state.result.reportBlob);
  });
}

async function processWorkbook() {
  if (!state.file) {
    setStatus("Select an Excel file before generating output.", "error");
    return;
  }

  if (typeof XLSX === "undefined" || typeof JSZip === "undefined") {
    setStatus("Required browser libraries are still loading. Try again in a moment.", "error");
    return;
  }

  try {
    setBusy(true);
    setStatus("Reading workbook and validating rows...", "warning");

    const settings = getSettings();
    const buffer = await state.file.arrayBuffer();
    const workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      raw: false,
    });

    const extraction = extractRowsFromWorkbook(workbook);
    const validation = validateAndTransform(extraction.rows, extraction.headerMap, settings);
    const ledgerXml = buildSupplierLedgerXml(validation.suppliers, settings);
    const voucherXml = buildVoucherXml(validation.validRows, settings);
    const reportBlob = buildReviewWorkbook(validation, settings);
    const zipBlob = await buildZipBundle({
      ledgerXml,
      voucherXml,
      reportBlob,
      validation,
    });

    state.result = {
      ledgerXml,
      voucherXml,
      reportBlob,
      zipBlob,
      validation,
    };

    renderSummary(validation);
    renderIssues(validation.issues);
    renderPreview(validation.validRows);
    setDownloadAvailability(true);

    if (validation.validRows.length === 0) {
      setStatus(
        `No valid rows were found. Review the issues table and the generated workbook before importing anything into Tally.`,
        "error",
      );
      return;
    }

    const statusTone = validation.errorCount > 0 || validation.warningCount > 0 ? "warning" : "success";
    setStatus(
      `Generated ${validation.validRows.length} purchase vouchers and ${validation.suppliers.length} supplier ledgers. Import ledgers first, then vouchers.`,
      statusTone,
    );
  } catch (error) {
    console.error(error);
    setDownloadAvailability(false);
    renderIssues([]);
    renderPreview([]);
    renderSummary(null);
    setStatus(error.message || "Unable to process this workbook.", "error");
  } finally {
    setBusy(false);
  }
}

function getSettings() {
  return {
    companyName: elements.companyName.value.trim(),
    purchaseLedgerName: elements.purchaseLedgerName.value.trim() || "Purchase A/c",
    cgstLedgerName: elements.cgstLedgerName.value.trim() || "Input CGST",
    sgstLedgerName: elements.sgstLedgerName.value.trim() || "Input SGST",
    igstLedgerName: elements.igstLedgerName.value.trim() || "Input IGST",
    roundoffLedgerName: elements.roundoffLedgerName.value.trim() || "Round Off",
    supplierParentGroup: elements.supplierParentGroup.value.trim() || "Sundry Creditors",
    billAllocationType: elements.billAllocationType.value,
  };
}

function extractRowsFromWorkbook(workbook) {
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error("The workbook does not contain any worksheets.");
  }

  const worksheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    defval: "",
    blankrows: false,
    raw: true,
  });

  if (!rows.length) {
    throw new Error("The first worksheet is empty.");
  }

  const headerRowIndex = findHeaderRow(rows);
  if (headerRowIndex === -1) {
    throw new Error(
      "Could not find the required header row. Make sure the worksheet contains the expected GSTR-2B style column names.",
    );
  }

  const headerValues = rows[headerRowIndex];
  const headerMap = buildHeaderMap(headerValues);
  const missingColumns = REQUIRED_COLUMNS.filter((column) => !(normalizeHeader(column) in headerMap));
  if (missingColumns.length) {
    throw new Error(`Missing required columns: ${missingColumns.join(", ")}`);
  }

  const dataRows = rows.slice(headerRowIndex + 1).map((cells, index) => ({
    sheetRowNumber: headerRowIndex + index + 2,
    cells,
  }));

  return { rows: dataRows, headerMap };
}

function findHeaderRow(rows) {
  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 20); rowIndex += 1) {
    const headerMap = buildHeaderMap(rows[rowIndex]);
    const matches = REQUIRED_COLUMNS.filter((column) => normalizeHeader(column) in headerMap).length;
    if (matches >= REQUIRED_COLUMNS.length - 1) {
      return rowIndex;
    }
  }
  return -1;
}

function buildHeaderMap(headerRow) {
  return headerRow.reduce((map, value, index) => {
    const key = normalizeHeader(value);
    if (key) {
      map[key] = index;
    }
    return map;
  }, {});
}

function normalizeHeader(value) {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function validateAndTransform(rawRows, headerMap, settings) {
  const issues = [];
  const validRows = [];
  const suppliersByGstin = new Map();
  const usedLedgerNames = new Map();
  const seenInvoiceKeys = new Set();

  for (const row of rawRows) {
    const rawRecord = pickRowValues(row.cells, headerMap);
    if (isRowCompletelyEmpty(rawRecord)) {
      continue;
    }

    const rowIssues = [];
    const supplierName = cleanText(rawRecord["Supplier Name"]);
    const gstin = cleanGstin(rawRecord.GSTIN);
    const invoiceNumber = cleanText(rawRecord["Invoice Number"]);
    const invoiceDate = parseInvoiceDate(rawRecord["Invoice Date"]);
    const taxableValue = parseAmount(rawRecord["Taxable Value"]);
    const cgstAmount = parseAmount(rawRecord["CGST Amount"]);
    const sgstAmount = parseAmount(rawRecord["SGST Amount"]);
    const igstAmount = parseAmount(rawRecord["IGST Amount"]);
    const totalAmount = parseAmount(rawRecord["Total Amount"]);

    requireField(rowIssues, row.sheetRowNumber, supplierName, "MISSING_SUPPLIER", "Supplier name is missing.");
    requireField(rowIssues, row.sheetRowNumber, gstin, "MISSING_GSTIN", "GSTIN is missing.");
    requireField(
      rowIssues,
      row.sheetRowNumber,
      invoiceNumber,
      "MISSING_INVOICE_NUMBER",
      "Invoice number is missing.",
    );
    requireField(
      rowIssues,
      row.sheetRowNumber,
      invoiceDate,
      "INVALID_INVOICE_DATE",
      "Invoice date is missing or has an unsupported format.",
    );

    if (gstin && !/^[0-9A-Z]{15}$/.test(gstin)) {
      addIssue(rowIssues, row.sheetRowNumber, "error", "INVALID_GSTIN", "GSTIN must be 15 alphanumeric characters.");
    }

    if (!Number.isFinite(taxableValue) || taxableValue <= 0) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "error",
        "INVALID_TAXABLE_VALUE",
        "Taxable Value must be a positive number.",
      );
    }

    if (!Number.isFinite(totalAmount) || totalAmount <= 0) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "error",
        "INVALID_TOTAL_AMOUNT",
        "Total Amount must be a positive number.",
      );
    }

    const taxComponents = {
      cgstAmount: Number.isFinite(cgstAmount) ? cgstAmount : 0,
      sgstAmount: Number.isFinite(sgstAmount) ? sgstAmount : 0,
      igstAmount: Number.isFinite(igstAmount) ? igstAmount : 0,
    };
    const totalTax = taxComponents.cgstAmount + taxComponents.sgstAmount + taxComponents.igstAmount;

    if (taxComponents.igstAmount > 0 && (taxComponents.cgstAmount > 0 || taxComponents.sgstAmount > 0)) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "error",
        "MIXED_GST_STRUCTURE",
        "IGST cannot be used together with CGST or SGST in the same row.",
      );
    }

    if ((taxComponents.cgstAmount > 0 && taxComponents.sgstAmount === 0) || (taxComponents.cgstAmount === 0 && taxComponents.sgstAmount > 0)) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "error",
        "INCOMPLETE_INTRASTATE_GST",
        "CGST and SGST must both be present for intrastate tax breakup.",
      );
    }

    const expectedTotal = roundTo2((Number.isFinite(taxableValue) ? taxableValue : 0) + totalTax);
    let roundOffAmount = 0;

    if (Number.isFinite(totalAmount) && Number.isFinite(taxableValue)) {
      const diff = roundTo2(totalAmount - expectedTotal);
      if (diff !== 0) {
        if (totalTax === 0 && roundTo2(totalAmount - taxableValue) !== 0) {
          addIssue(
            rowIssues,
            row.sheetRowNumber,
            "error",
            "MISSING_GST_BREAKUP",
            `GST breakup is missing or incomplete. Total differs from taxable value by ${formatAmount(diff)}.`,
          );
        } else if (Math.abs(diff) <= 2) {
          roundOffAmount = diff;
          addIssue(
            rowIssues,
            row.sheetRowNumber,
            "warning",
            "ROUND_OFF_APPLIED",
            `Round off of ${formatAmount(diff)} will be posted to ${settings.roundoffLedgerName}.`,
          );
        } else {
          addIssue(
            rowIssues,
            row.sheetRowNumber,
            "error",
            "TOTAL_MISMATCH",
            `Total Amount does not match Taxable + GST. Difference: ${formatAmount(diff)}.`,
          );
        }
      }
    }

    const reverseChargeCandidate = totalTax === 0 && Number.isFinite(taxableValue) && Number.isFinite(totalAmount) && roundTo2(totalAmount - taxableValue) === 0;
    if (reverseChargeCandidate) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "warning",
        "REVERSE_CHARGE_CANDIDATE",
        "GST is zero. Row exported as a reverse-charge candidate and should be reviewed in Tally.",
      );
    }

    const invoiceKey = buildInvoiceKey(gstin, invoiceNumber, invoiceDate?.tallyDate);
    if (invoiceKey && seenInvoiceKeys.has(invoiceKey)) {
      addIssue(
        rowIssues,
        row.sheetRowNumber,
        "error",
        "DUPLICATE_INVOICE",
        "Duplicate invoice detected for the same GSTIN, invoice number, and invoice date.",
      );
    }

    if (rowIssues.some((issue) => issue.severity === "error")) {
      issues.push(...rowIssues.map((issue) => ({ ...issue, invoiceKey })));
      continue;
    }

    seenInvoiceKeys.add(invoiceKey);

    const supplierStateCode = gstin.slice(0, 2);
    const supplierStateName = GST_STATE_MAP[supplierStateCode] || "";
    const ledgerResolution = resolveLedgerName({
      supplierName,
      gstin,
      suppliersByGstin,
      usedLedgerNames,
      rowNumber: row.sheetRowNumber,
    });

    if (ledgerResolution.warning) {
      issues.push({
        rowNumber: row.sheetRowNumber,
        severity: "warning",
        code: ledgerResolution.warning.code,
        message: ledgerResolution.warning.message,
        invoiceKey,
      });
    }

    issues.push(...rowIssues.map((issue) => ({ ...issue, invoiceKey })));

    const normalizedRow = {
      rowNumber: row.sheetRowNumber,
      invoiceKey,
      supplierName,
      gstin,
      supplierStateCode,
      supplierStateName,
      ledgerName: ledgerResolution.ledgerName,
      invoiceNumber,
      invoiceDate,
      taxableValue: roundTo2(taxableValue),
      cgstAmount: roundTo2(taxComponents.cgstAmount),
      sgstAmount: roundTo2(taxComponents.sgstAmount),
      igstAmount: roundTo2(taxComponents.igstAmount),
      totalAmount: roundTo2(totalAmount),
      roundOffAmount,
      reverseChargeCandidate,
      flags: rowIssues.filter((issue) => issue.severity !== "error").map((issue) => issue.code),
    };

    validRows.push(normalizedRow);
  }

  const suppliers = Array.from(suppliersByGstin.values()).sort((a, b) => a.ledgerName.localeCompare(b.ledgerName));
  const errorCount = issues.filter((issue) => issue.severity === "error").length;
  const warningCount = issues.filter((issue) => issue.severity === "warning").length;

  return {
    issues,
    validRows,
    suppliers,
    errorCount,
    warningCount,
    totalRows: rawRows.filter((row) => !isRowCompletelyEmpty(pickRowValues(row.cells, headerMap))).length,
  };
}

function pickRowValues(cells, headerMap) {
  return REQUIRED_COLUMNS.reduce((record, column) => {
    const index = headerMap[normalizeHeader(column)];
    record[column] = index === undefined ? "" : cells[index];
    return record;
  }, {});
}

function isRowCompletelyEmpty(record) {
  return Object.values(record).every((value) => cleanText(value) === "");
}

function cleanText(value) {
  return String(value ?? "")
    .replace(/\s+/g, " ")
    .trim();
}

function cleanGstin(value) {
  return cleanText(value).replace(/\s+/g, "").toUpperCase();
}

function parseAmount(value) {
  if (value === null || value === undefined || value === "") {
    return 0;
  }

  if (typeof value === "number") {
    return roundTo2(value);
  }

  const normalized = String(value)
    .trim()
    .replace(/,/g, "")
    .replace(/\((.*)\)/, "-$1");

  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? roundTo2(parsed) : Number.NaN;
}

function parseInvoiceDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatDateParts(value);
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) {
      return formatDateParts(new Date(parsed.y, parsed.m - 1, parsed.d));
    }
  }

  const raw = cleanText(value);
  if (!raw) {
    return null;
  }

  const ddmmyyyy = raw.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
  if (ddmmyyyy) {
    const day = Number(ddmmyyyy[1]);
    const month = Number(ddmmyyyy[2]);
    const year = expandYear(ddmmyyyy[3]);
    return buildDateIfValid(year, month, day);
  }

  const yyyymmdd = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (yyyymmdd) {
    return buildDateIfValid(Number(yyyymmdd[1]), Number(yyyymmdd[2]), Number(yyyymmdd[3]));
  }

  const fallback = new Date(raw);
  if (!Number.isNaN(fallback.getTime())) {
    return formatDateParts(fallback);
  }

  return null;
}

function expandYear(fragment) {
  const value = Number(fragment);
  if (fragment.length === 2) {
    return value >= 50 ? 1900 + value : 2000 + value;
  }
  return value;
}

function buildDateIfValid(year, month, day) {
  const candidate = new Date(year, month - 1, day);
  if (
    candidate.getFullYear() !== year ||
    candidate.getMonth() !== month - 1 ||
    candidate.getDate() !== day
  ) {
    return null;
  }
  return formatDateParts(candidate);
}

function formatDateParts(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return {
    display: `${day}/${month}/${year}`,
    iso: `${year}-${month}-${day}`,
    tallyDate: `${year}${month}${day}`,
  };
}

function resolveLedgerName({ supplierName, gstin, suppliersByGstin, usedLedgerNames, rowNumber }) {
  const existingSupplier = suppliersByGstin.get(gstin);
  if (existingSupplier) {
    if (existingSupplier.sourceSupplierName !== supplierName) {
      return {
        ledgerName: existingSupplier.ledgerName,
        warning: {
          code: "SUPPLIER_NAME_CONFLICT",
          message: `GSTIN ${gstin} appears with multiple supplier names. Using existing ledger name "${existingSupplier.ledgerName}".`,
        },
      };
    }

    return { ledgerName: existingSupplier.ledgerName, warning: null };
  }

  let ledgerName = supplierName;
  const normalizedName = supplierName.toLowerCase();

  if (usedLedgerNames.has(normalizedName) && usedLedgerNames.get(normalizedName) !== gstin) {
    ledgerName = `${supplierName} - ${gstin.slice(-4)}`;
  }

  suppliersByGstin.set(gstin, {
    ledgerName,
    sourceSupplierName: supplierName,
    gstin,
    stateName: GST_STATE_MAP[gstin.slice(0, 2)] || "",
    rowNumber,
  });
  usedLedgerNames.set(ledgerName.toLowerCase(), gstin);

  return {
    ledgerName,
    warning:
      ledgerName !== supplierName
        ? {
            code: "LEDGER_NAME_ADJUSTED",
            message: `Supplier name already exists against another GSTIN. Ledger renamed to "${ledgerName}" to keep names unique.`,
          }
        : null,
  };
}

function buildInvoiceKey(gstin, invoiceNumber, tallyDate) {
  return [gstin, cleanText(invoiceNumber).toUpperCase(), tallyDate].join("|");
}

function requireField(collection, rowNumber, value, code, message) {
  if (!value) {
    addIssue(collection, rowNumber, "error", code, message);
  }
}

function addIssue(collection, rowNumber, severity, code, message) {
  collection.push({ rowNumber, severity, code, message });
}

function buildSupplierLedgerXml(suppliers, settings) {
  const lines = [
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    "<ENVELOPE>",
    "  <HEADER>",
    "    <TALLYREQUEST>Import Data</TALLYREQUEST>",
    "  </HEADER>",
    "  <BODY>",
    "    <IMPORTDATA>",
    "      <REQUESTDESC>",
    "        <REPORTNAME>All Masters</REPORTNAME>",
    "      </REQUESTDESC>",
    "      <REQUESTDATA>",
  ];

  for (const supplier of suppliers) {
    lines.push("        <TALLYMESSAGE xmlns:UDF=\"TallyUDF\">");
    lines.push(`          <LEDGER ACTION=\"Create\">`);
    lines.push(`            <NAME>${escapeXml(supplier.ledgerName)}</NAME>`);
    lines.push(`            <PARENT>${escapeXml(settings.supplierParentGroup)}</PARENT>`);
    lines.push(`            <ISBILLWISEON>Yes</ISBILLWISEON>`);
    lines.push(`            <AFFECTSSTOCK>No</AFFECTSSTOCK>`);
    lines.push(`            <GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>`);
    lines.push(`            <PARTYGSTIN>${escapeXml(supplier.gstin)}</PARTYGSTIN>`);
    if (supplier.stateName) {
      lines.push(`            <LEDSTATENAME>${escapeXml(supplier.stateName)}</LEDSTATENAME>`);
    }
    lines.push(`            <COUNTRYNAME>India</COUNTRYNAME>`);
    lines.push(`            <MAILINGNAME.LIST TYPE="String">`);
    lines.push(`              <MAILINGNAME>${escapeXml(supplier.sourceSupplierName)}</MAILINGNAME>`);
    lines.push(`            </MAILINGNAME.LIST>`);
    lines.push("          </LEDGER>");
    lines.push("        </TALLYMESSAGE>");
  }

  lines.push("      </REQUESTDATA>");
  lines.push("    </IMPORTDATA>");
  lines.push("  </BODY>");
  lines.push("</ENVELOPE>");
  return lines.join("\n");
}

function buildVoucherXml(rows, settings) {
  const lines = [
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    "<ENVELOPE>",
    "  <HEADER>",
    "    <TALLYREQUEST>Import Data</TALLYREQUEST>",
    "  </HEADER>",
    "  <BODY>",
    "    <IMPORTDATA>",
    "      <REQUESTDESC>",
    "        <REPORTNAME>Vouchers</REPORTNAME>",
  ];

  if (settings.companyName) {
    lines.push("        <STATICVARIABLES>");
    lines.push(`          <SVCURRENTCOMPANY>${escapeXml(settings.companyName)}</SVCURRENTCOMPANY>`);
    lines.push("        </STATICVARIABLES>");
  }

  lines.push("      </REQUESTDESC>");
  lines.push("      <REQUESTDATA>");

  for (const row of rows) {
    const narration = buildNarration(row);
    lines.push("        <TALLYMESSAGE xmlns:UDF=\"TallyUDF\">");
    lines.push("          <VOUCHER VCHTYPE=\"Purchase\" ACTION=\"Create\" OBJVIEW=\"Accounting Voucher View\">");
    lines.push(`            <DATE>${row.invoiceDate.tallyDate}</DATE>`);
    lines.push("            <VOUCHERTYPENAME>Purchase</VOUCHERTYPENAME>");
    lines.push(`            <VOUCHERNUMBER>${escapeXml(row.invoiceNumber)}</VOUCHERNUMBER>`);
    lines.push("            <PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW>");
    lines.push("            <ISINVOICE>No</ISINVOICE>");
    lines.push(`            <REFERENCE>${escapeXml(row.invoiceNumber)}</REFERENCE>`);
    lines.push(`            <PARTYLEDGERNAME>${escapeXml(row.ledgerName)}</PARTYLEDGERNAME>`);
    lines.push(`            <PARTYNAME>${escapeXml(row.ledgerName)}</PARTYNAME>`);
    lines.push(`            <PARTYGSTIN>${escapeXml(row.gstin)}</PARTYGSTIN>`);
    lines.push("            <GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>");
    if (row.supplierStateName) {
      lines.push(`            <STATENAME>${escapeXml(row.supplierStateName)}</STATENAME>`);
    }
    lines.push(`            <NARRATION>${escapeXml(narration)}</NARRATION>`);

    lines.push(createLedgerEntryXml({
      ledgerName: row.ledgerName,
      amount: row.totalAmount,
      entryNature: "credit",
      isPartyLedger: true,
      billReference: row.invoiceNumber,
      billType: settings.billAllocationType,
    }));

    lines.push(createLedgerEntryXml({
      ledgerName: settings.purchaseLedgerName,
      amount: row.taxableValue,
      entryNature: "debit",
    }));

    if (row.cgstAmount > 0) {
      lines.push(createLedgerEntryXml({
        ledgerName: settings.cgstLedgerName,
        amount: row.cgstAmount,
        entryNature: "debit",
      }));
    }

    if (row.sgstAmount > 0) {
      lines.push(createLedgerEntryXml({
        ledgerName: settings.sgstLedgerName,
        amount: row.sgstAmount,
        entryNature: "debit",
      }));
    }

    if (row.igstAmount > 0) {
      lines.push(createLedgerEntryXml({
        ledgerName: settings.igstLedgerName,
        amount: row.igstAmount,
        entryNature: "debit",
      }));
    }

    if (row.roundOffAmount !== 0) {
      lines.push(createLedgerEntryXml({
        ledgerName: settings.roundoffLedgerName,
        amount: Math.abs(row.roundOffAmount),
        entryNature: row.roundOffAmount > 0 ? "debit" : "credit",
      }));
    }

    lines.push("          </VOUCHER>");
    lines.push("        </TALLYMESSAGE>");
  }

  lines.push("      </REQUESTDATA>");
  lines.push("    </IMPORTDATA>");
  lines.push("  </BODY>");
  lines.push("</ENVELOPE>");
  return lines.join("\n");
}

function createLedgerEntryXml({
  ledgerName,
  amount,
  entryNature = "debit",
  isPartyLedger = false,
  billReference = "",
  billType = "New Ref",
}) {
  const normalizedAmount = Math.abs(amount);
  const isDebit = entryNature === "debit";
  const tallyAmount = isDebit ? -normalizedAmount : normalizedAmount;
  const lines = [
    "            <LEDGERENTRIES.LIST>",
    `              <LEDGERNAME>${escapeXml(ledgerName)}</LEDGERNAME>`,
    `              <ISDEEMEDPOSITIVE>${isDebit ? "Yes" : "No"}</ISDEEMEDPOSITIVE>`,
  ];

  if (isPartyLedger) {
    lines.push("              <ISPARTYLEDGER>Yes</ISPARTYLEDGER>");
    lines.push(`              <ISLASTDEEMEDPOSITIVE>${isDebit ? "Yes" : "No"}</ISLASTDEEMEDPOSITIVE>`);
  }

  lines.push(`              <AMOUNT>${formatAmount(tallyAmount)}</AMOUNT>`);

  if (isPartyLedger && billType !== "On Account") {
    lines.push("              <BILLALLOCATIONS.LIST>");
    lines.push(`                <NAME>${escapeXml(billReference)}</NAME>`);
    lines.push(`                <BILLTYPE>${escapeXml(billType)}</BILLTYPE>`);
    lines.push(`                <AMOUNT>${formatAmount(tallyAmount)}</AMOUNT>`);
    lines.push("              </BILLALLOCATIONS.LIST>");
  }

  lines.push("            </LEDGERENTRIES.LIST>");
  return lines.join("\n");
}

function buildNarration(row) {
  const parts = [
    `Imported from GSTR-2B converter`,
    `Invoice ${row.invoiceNumber}`,
    `GSTIN ${row.gstin}`,
  ];
  if (row.reverseChargeCandidate) {
    parts.push("Reverse charge candidate");
  }
  return parts.join(" | ");
}

function buildReviewWorkbook(validation, settings) {
  const workbook = XLSX.utils.book_new();

  const summaryRows = [
    ["Metric", "Value"],
    ["Processed Rows", validation.totalRows],
    ["Valid Rows", validation.validRows.length],
    ["Suppliers", validation.suppliers.length],
    ["Errors", validation.errorCount],
    ["Warnings", validation.warningCount],
    ["Purchase Ledger", settings.purchaseLedgerName],
    ["CGST Ledger", settings.cgstLedgerName],
    ["SGST Ledger", settings.sgstLedgerName],
    ["IGST Ledger", settings.igstLedgerName],
    ["Round Off Ledger", settings.roundoffLedgerName],
    ["Supplier Group", settings.supplierParentGroup],
  ];

  const validRowsSheet = validation.validRows.map((row) => ({
    Row: row.rowNumber,
    "Supplier Ledger": row.ledgerName,
    "Supplier Name": row.supplierName,
    GSTIN: row.gstin,
    State: row.supplierStateName,
    "Invoice Number": row.invoiceNumber,
    "Invoice Date": row.invoiceDate.display,
    "Taxable Value": row.taxableValue,
    "CGST Amount": row.cgstAmount,
    "SGST Amount": row.sgstAmount,
    "IGST Amount": row.igstAmount,
    "Round Off Amount": row.roundOffAmount,
    "Total Amount": row.totalAmount,
    "Reverse Charge Candidate": row.reverseChargeCandidate ? "Yes" : "No",
    Flags: row.flags.join(", "),
    "Invoice Key": row.invoiceKey,
  }));

  const issuesSheet = validation.issues.map((issue) => ({
    Row: issue.rowNumber,
    Severity: issue.severity,
    Code: issue.code,
    Message: issue.message,
    "Invoice Key": issue.invoiceKey || "",
  }));

  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(summaryRows), "Summary");
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(validRowsSheet.length ? validRowsSheet : [{ Note: "No valid rows" }]),
    "Valid Rows",
  );
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(issuesSheet.length ? issuesSheet : [{ Note: "No issues" }]),
    "Issues",
  );

  const workbookArray = XLSX.write(workbook, {
    type: "array",
    bookType: "xlsx",
  });
  return new Blob([workbookArray], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

async function buildZipBundle({ ledgerXml, voucherXml, reportBlob, validation }) {
  const zip = new JSZip();
  zip.file("01_supplier-ledgers.xml", ledgerXml);
  zip.file("02_purchase-vouchers.xml", voucherXml);
  zip.file("03_review-report.xlsx", reportBlob);
  zip.file(
    "04_summary.json",
    JSON.stringify(
      {
        processedRows: validation.totalRows,
        validRows: validation.validRows.length,
        suppliers: validation.suppliers.length,
        errors: validation.errorCount,
        warnings: validation.warningCount,
      },
      null,
      2,
    ),
  );

  return zip.generateAsync({ type: "blob" });
}

function renderSummary(validation) {
  const values = validation
    ? [validation.totalRows, validation.validRows.length, validation.suppliers.length, validation.issues.length]
    : [0, 0, 0, 0];

  elements.summaryCards.forEach((node, index) => {
    node.textContent = String(values[index]);
  });
}

function renderIssues(issues) {
  if (!issues.length) {
    elements.issuesTableBody.innerHTML =
      '<tr><td colspan="5" class="empty-state">No issues yet.</td></tr>';
    return;
  }

  elements.issuesTableBody.innerHTML = issues
    .slice(0, 100)
    .map(
      (issue) => `
        <tr>
          <td>${issue.rowNumber}</td>
          <td><span class="severity ${issue.severity}">${escapeHtml(issue.severity)}</span></td>
          <td>${escapeHtml(issue.code)}</td>
          <td>${escapeHtml(issue.message)}</td>
          <td>${escapeHtml(issue.invoiceKey || "-")}</td>
        </tr>
      `,
    )
    .join("");
}

function renderPreview(rows) {
  if (!rows.length) {
    elements.previewTableBody.innerHTML =
      '<tr><td colspan="8" class="empty-state">No processed rows yet.</td></tr>';
    return;
  }

  elements.previewTableBody.innerHTML = rows
    .slice(0, 50)
    .map((row) => {
      const flags = [
        ...row.flags,
        row.reverseChargeCandidate ? "REVERSE_CHARGE_CANDIDATE" : "",
        row.roundOffAmount !== 0 ? "ROUND_OFF_APPLIED" : "",
      ].filter(Boolean);

      return `
        <tr>
          <td>${row.rowNumber}</td>
          <td>${escapeHtml(row.ledgerName)}</td>
          <td>${escapeHtml(row.supplierName)}</td>
          <td>${escapeHtml(row.gstin)}</td>
          <td>${escapeHtml(row.invoiceNumber)}</td>
          <td>${escapeHtml(row.invoiceDate.display)}</td>
          <td>${formatAmount(row.totalAmount)}</td>
          <td>
            <div class="flag-list">
              ${flags.length ? flags.map((flag) => `<span class="flag">${escapeHtml(flag)}</span>`).join("") : '<span class="flag">OK</span>'}
            </div>
          </td>
        </tr>
      `;
    })
    .join("");
}

function setDownloadAvailability(isEnabled) {
  elements.downloadZipButton.disabled = !isEnabled;
  elements.downloadLedgersButton.disabled = !isEnabled;
  elements.downloadVouchersButton.disabled = !isEnabled;
  elements.downloadReportButton.disabled = !isEnabled;
}

function setBusy(isBusy) {
  elements.processButton.disabled = isBusy;
  elements.processButton.textContent = isBusy ? "Processing..." : "Generate Tally Import Files";
}

function setStatus(message, tone) {
  elements.statusBanner.className = `status-banner ${tone}`;
  elements.statusBanner.textContent = message;
}

async function downloadZip() {
  if (!state.result) {
    return;
  }
  downloadBlob("tally-import-bundle.zip", state.result.zipBlob);
}

function downloadTemplate() {
  if (typeof XLSX === "undefined") {
    setStatus("Template generator is still loading. Try again in a moment.", "error");
    return;
  }

  const workbook = XLSX.utils.book_new();
  const rows = [
    REQUIRED_COLUMNS,
    [
      "ABC Traders Pvt Ltd",
      "27ABCDE1234F1Z5",
      "PUR-1001",
      "15/04/2026",
      10000,
      900,
      900,
      0,
      11800,
    ],
  ];

  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "Purchases");
  const arrayBuffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  downloadBlob(
    "gstr2b-purchase-template.xlsx",
    new Blob([arrayBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }),
  );
}

function downloadTextFile(fileName, content, type) {
  downloadBlob(fileName, new Blob([content], { type }));
}

function downloadBlob(fileName, blob) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

function roundTo2(value) {
  return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
}

function formatAmount(value) {
  return roundTo2(value).toFixed(2);
}

function escapeXml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function escapeHtml(value) {
  return escapeXml(value);
}
