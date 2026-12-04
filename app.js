(function () {
  "use strict";

  const TAX_FIELDS = ["taxable", "igst", "cgst", "sgst"];
  const LABELS = {
    taxable: "Taxable value",
    igst: "IGST",
    cgst: "CGST",
    sgst: "SGST"
  };
  const HEADER_ALIASES = {
    gstin: ["gstin", "suppliergstin", "gstinofsupplier", "gstinuinofsupplier", "suppliergstinuin"],
    invoice: ["invoiceno", "invoicenumber", "documentnumber", "documentno", "billno", "billnumber"],
    date: ["invoicedate", "documentdate", "billdate", "postingdate", "date"],
    period: ["period", "taxperiod", "returnperiod", "month", "financialperiod"],
    taxable: ["taxablevalue", "totaltaxablevalue", "taxableamount", "assessablevalue", "taxbaseamount"],
    igst: ["igst", "integratedtax", "integratedtaxamount"],
    cgst: ["cgst", "centraltax", "centraltaxamount"],
    sgst: ["sgst", "statetax", "statetaxamount", "stateuttax", "stateuttaxamount", "utgst", "utgstamount"]
  };
  const REPORTS = {};
  let activeReport = "2A";

  function cleanHeader(value) {
    return value.toLowerCase().replace(/[\uFEFF]/g, "").replace(/[^a-z0-9]/g, "");
  }

  function detectDelimiter(text) {
    const firstLine = text.split(/\r?\n/, 1)[0];
    let best = ",";
    let bestCount = -1;
    for (const delimiter of [",", ";", "\t"]) {
      let count = 0;
      let quoted = false;
      for (let i = 0; i < firstLine.length; i += 1) {
        if (firstLine[i] === '"') {
          if (quoted && firstLine[i + 1] === '"') i += 1;
          else quoted = !quoted;
        } else if (firstLine[i] === delimiter && !quoted) {
          count += 1;
        }
      }
      if (count > bestCount) {
        best = delimiter;
        bestCount = count;
      }
    }
    return best;
  }

  function parseCSV(text) {
    const delimiter = detectDelimiter(text);
    const rows = [];
    let row = [];
    let field = "";
    let quoted = false;
    const input = text.replace(/^\uFEFF/, "");
    for (let i = 0; i < input.length; i += 1) {
      const char = input[i];
      if (char === '"') {
        if (quoted && input[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          quoted = !quoted;
        }
      } else if (!quoted && char === delimiter) {
        row.push(field);
        field = "";
      } else if (!quoted && (char === "\n" || char === "\r")) {
        if (char === "\r" && input[i + 1] === "\n") i += 1;
        row.push(field);
        if (row.some((cell) => cell.trim() !== "")) rows.push(row);
        row = [];
        field = "";
      } else {
        field += char;
      }
    }
    if (quoted) throw new Error("The CSV contains an unclosed quoted field.");
    row.push(field);
    if (row.some((cell) => cell.trim() !== "")) rows.push(row);
    if (rows.length < 2) throw new Error("The CSV must contain a header and at least one data row.");
    const headers = rows[0].map(cleanHeader);
    return rows.slice(1).map((cells, index) => {
      const record = {};
      headers.forEach((header, column) => {
        record[header] = (cells[column] || "").trim();
      });
      record._row = index + 2;
      return record;
    });
  }

  function findColumn(record, key) {
    const names = HEADER_ALIASES[key];
    return names.find((name) => Object.prototype.hasOwnProperty.call(record, name));
  }

  function readAmount(value, field, rowNumber) {
    const text = String(value || "").trim();
    if (!text) return 0;
    const negative = /^\(.*\)$/.test(text);
    const normalized = text.replace(/[₹,\s()]/g, "").replace(/[^0-9.+-]/g, "");
    const amount = Number(normalized);
    if (!Number.isFinite(amount)) {
      throw new Error(`Invalid ${field} on CSV row ${rowNumber}: "${text}".`);
    }
    return negative ? -amount : amount;
  }

  function parseDate(value, rowNumber) {
    const text = String(value || "").trim();
    if (!text) return "";
    let match = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
    if (match) return `${match[3]}-${match[2].padStart(2, "0")}-${match[1].padStart(2, "0")}`;
    match = text.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
    if (match) return `${match[1]}-${match[2].padStart(2, "0")}-${match[3].padStart(2, "0")}`;
    const date = new Date(text);
    if (Number.isNaN(date.getTime())) throw new Error(`Invalid invoice date on CSV row ${rowNumber}: "${text}".`);
    return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}-${String(date.getUTCDate()).padStart(2, "0")}`;
  }

  function normalizePeriod(value, invoiceDate, rowNumber) {
    const text = String(value || "").trim();
    if (!text && invoiceDate) return invoiceDate.slice(0, 7);
    if (!text) throw new Error(`A return period or invoice date is required on CSV row ${rowNumber}.`);
    let period;
    let match = text.match(/^(\d{4})[-/ ](\d{1,2})$/);
    if (match) period = `${match[1]}-${match[2].padStart(2, "0")}`;
    else {
      match = text.match(/^(\d{1,2})[-/ ](\d{4})$/);
      if (match) period = `${match[2]}-${match[1].padStart(2, "0")}`;
    }
    if (!period) {
      match = text.match(/^(\d{6})$/);
      if (match) {
        const firstFour = Number(text.slice(0, 4));
        period = firstFour >= 1900
          ? `${text.slice(0, 4)}-${text.slice(4, 6)}`
          : `${text.slice(2, 6)}-${text.slice(0, 2)}`;
      }
    }
    if (!period) {
      const date = new Date(text);
      if (!Number.isNaN(date.getTime())) {
        period = `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}`;
      }
    }
    if (!period || Number(period.slice(5, 7)) < 1 || Number(period.slice(5, 7)) > 12) {
      throw new Error(`Invalid return period on CSV row ${rowNumber}: "${text}". Use YYYY-MM or MM-YYYY.`);
    }
    return period;
  }

  function normalizeRecords(rows, kind, sourceName) {
    const columns = {};
    Object.keys(HEADER_ALIASES).forEach((key) => { columns[key] = findColumn(rows[0], key); });
    const required = kind === "summary"
      ? [...(!columns.period && !columns.date ? ["period"] : []), ...TAX_FIELDS]
      : ["gstin", "invoice", ...TAX_FIELDS];
    const missing = required.filter((key) => !columns[key]);
    if (missing.length) {
      throw new Error(`${sourceName} is missing required column${missing.length > 1 ? "s" : ""}: ${missing.map((key) => LABELS[key] || key.toUpperCase()).join(", ")}.`);
    }
    return rows.map((row) => {
      const rowNumber = row._row;
      const amounts = {};
      TAX_FIELDS.forEach((key) => { amounts[key] = readAmount(row[columns[key]], LABELS[key], rowNumber); });
      const date = columns.date ? parseDate(row[columns.date], rowNumber) : "";
      const record = { source: sourceName, row: rowNumber, date, amounts };
      if (kind === "summary") {
        record.period = normalizePeriod(row[columns.period], date, rowNumber);
      } else {
        record.gstin = row[columns.gstin].replace(/\s/g, "").toUpperCase();
        record.invoice = row[columns.invoice].trim().toUpperCase();
        if (!record.gstin || !record.invoice) {
          throw new Error(`${sourceName} has a blank supplier GSTIN or invoice number on CSV row ${rowNumber}.`);
        }
        record.key = `${record.gstin}|${record.invoice.replace(/[^A-Z0-9]/g, "")}`;
      }
      return record;
    });
  }

  function compareAmounts(left, right) {
    const differences = TAX_FIELDS.filter((field) =>
      Math.abs(Math.round(left[field] * 100) - Math.round(right[field] * 100)) > 1);
    return differences;
  }

  function invoiceReconciliation(gstRecords, sapRecords, source) {
    const sapByKey = new Map();
    sapRecords.forEach((record) => {
      const queue = sapByKey.get(record.key) || [];
      queue.push(record);
      sapByKey.set(record.key, queue);
    });
    const results = [];
    gstRecords.forEach((gst) => {
      const queue = sapByKey.get(gst.key) || [];
      const sap = queue.shift();
      if (!sap) {
        results.push({ source, status: "missing_in_sap", gst, sap: null, differences: [] });
      } else {
        const differences = compareAmounts(gst.amounts, sap.amounts);
        results.push({ source, status: differences.length ? "mismatch" : "matched", gst, sap, differences });
      }
    });
    sapRecords.forEach((sap) => {
      const queue = sapByKey.get(sap.key);
      if (queue && queue.includes(sap)) {
        queue.splice(queue.indexOf(sap), 1);
        results.push({ source, status: "missing_in_gst", gst: null, sap, differences: [] });
      }
    });
    return results;
  }

  function periodReconciliation(gstRecords, sapRecords) {
    const totals = (records) => {
      const grouped = new Map();
      records.forEach((record) => {
        const current = grouped.get(record.period) || { taxable: 0, igst: 0, cgst: 0, sgst: 0 };
        TAX_FIELDS.forEach((field) => { current[field] += record.amounts[field]; });
        grouped.set(record.period, current);
      });
      return grouped;
    };
    const gstTotals = totals(gstRecords);
    const sapTotals = totals(sapRecords);
    const periods = [...new Set([...gstTotals.keys(), ...sapTotals.keys()])].sort();
    return periods.map((period) => {
      const gst = gstTotals.get(period) || null;
      const sap = sapTotals.get(period) || null;
      const differences = gst && sap ? compareAmounts(gst, sap) : [];
      const status = !gst ? "missing_in_gst" : !sap ? "missing_in_sap" : differences.length ? "mismatch" : "matched";
      return { source: "3B", status, period, gst, sap, differences };
    });
  }

  function statusLabel(status) {
    return ({
      matched: "Matched",
      mismatch: "Mismatched",
      missing_in_sap: "Missing in SAP",
      missing_in_gst: "Missing in GST"
    })[status];
  }

  function formatAmount(value) {
    return value == null ? "—" : Number(value).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function invoiceCells(result) {
    const gst = result.gst;
    const sap = result.sap;
    const fields = TAX_FIELDS.map((field) => `<td>${formatAmount(gst && gst.amounts[field])}</td><td>${formatAmount(sap && sap.amounts[field])}</td>`).join("");
    const supplier = gst ? gst.gstin : sap.gstin;
    const invoice = gst ? gst.invoice : sap.invoice;
    return `<td>${escapeHTML(supplier)}</td><td>${escapeHTML(invoice)}</td>${fields}<td>${escapeHTML(result.differences.map((field) => LABELS[field]).join(", ") || "—")}</td>`;
  }

  function escapeHTML(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, (char) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    })[char]);
  }

  function currentRows() {
    return REPORTS[activeReport] || [];
  }

  function render() {
    const rows = currentRows();
    const filter = document.getElementById("status-filter").value;
    const filtered = rows.filter((row) => filter === "all" ||
      (filter === "missing" ? row.status.startsWith("missing") : row.status === filter));
    const isSummary = activeReport === "3B";
    document.getElementById("table-head").innerHTML = isSummary
      ? "<tr><th>Period</th><th>3B taxable</th><th>SAP taxable</th><th>3B IGST</th><th>SAP IGST</th><th>3B CGST</th><th>SAP CGST</th><th>3B SGST</th><th>SAP SGST</th><th>Status</th><th>Differences</th></tr>"
      : "<tr><th>Supplier GSTIN</th><th>Invoice</th><th>GST taxable</th><th>SAP taxable</th><th>GST IGST</th><th>SAP IGST</th><th>GST CGST</th><th>SAP CGST</th><th>GST SGST</th><th>SAP SGST</th><th>Differences</th><th>Status</th></tr>";
    document.getElementById("table-body").innerHTML = filtered.map((row) => {
      const status = `<span class="status ${row.status.startsWith("missing") ? "missing" : row.status}">${statusLabel(row.status)}</span>`;
      if (isSummary) {
        const amounts = TAX_FIELDS.map((field) => `<td>${formatAmount(row.gst && row.gst[field])}</td><td>${formatAmount(row.sap && row.sap[field])}</td>`).join("");
        return `<tr><td>${escapeHTML(row.period)}</td>${amounts}<td>${status}</td><td>${escapeHTML(row.differences.map((field) => LABELS[field]).join(", ") || "—")}</td></tr>`;
      }
      return `<tr>${invoiceCells(row)}<td>${status}</td></tr>`;
    }).join("");
    document.getElementById("empty-results").hidden = filtered.length !== 0;
  }

  function renderSummary() {
    const labels = ["2A", "2B", "3B"];
    document.getElementById("summary").innerHTML = labels.map((label) => {
      const rows = REPORTS[label] || [];
      const matched = rows.filter((row) => row.status === "matched").length;
      const exceptions = rows.length - matched;
      return `<div class="summary-card"><span>GSTR-${label} · ${rows.length} records</span><strong>${exceptions} exceptions</strong><span>${matched} matched</span></div>`;
    }).join("");
    document.getElementById("tabs").innerHTML = labels.map((label) =>
      `<button class="tab${label === activeReport ? " active" : ""}" type="button" role="tab" aria-selected="${label === activeReport}" data-report="${label}">GSTR-${label}</button>`
    ).join("");
    document.querySelectorAll(".tab").forEach((tab) => tab.addEventListener("click", () => {
      activeReport = tab.dataset.report;
      renderSummary();
      render();
    }));
    render();
  }

  function csvEscape(value) {
    const text = String(value == null ? "" : value);
    return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }

  function exportReport() {
    const rows = currentRows();
    const headers = activeReport === "3B"
      ? ["Period", "Status", "Differences", ...TAX_FIELDS.flatMap((field) => [`GSTR-3B ${LABELS[field]}`, `SAP ${LABELS[field]}`])]
      : ["Supplier GSTIN", "Invoice", "Status", "Differences", ...TAX_FIELDS.flatMap((field) => [`GSTR-${activeReport} ${LABELS[field]}`, `SAP ${LABELS[field]}`])];
    const data = rows.map((row) => activeReport === "3B"
      ? [row.period, statusLabel(row.status), row.differences.map((field) => LABELS[field]).join("; "), ...TAX_FIELDS.flatMap((field) => [row.gst && row.gst[field], row.sap && row.sap[field]])]
      : [row.gst ? row.gst.gstin : row.sap.gstin, row.gst ? row.gst.invoice : row.sap.invoice, statusLabel(row.status), row.differences.map((field) => LABELS[field]).join("; "), ...TAX_FIELDS.flatMap((field) => [row.gst && row.gst.amounts[field], row.sap && row.sap.amounts[field]])]);
    const csv = [headers, ...data].map((line) => line.map(csvEscape).join(",")).join("\r\n");
    const url = URL.createObjectURL(new Blob([`\uFEFF${csv}`], { type: "text/csv;charset=utf-8" }));
    const link = document.createElement("a");
    link.href = url;
    link.download = `gstr-${activeReport.toLowerCase()}-reconciliation.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  async function readInput(id, kind, name) {
    const input = document.getElementById(id);
    const file = input.files[0];
    if (!file) throw new Error(`Select the ${name} CSV file.`);
    const csvRows = parseCSV(await file.text());
    return normalizeRecords(csvRows, kind, name);
  }

  function setMessage(text, isError) {
    const element = document.getElementById("message");
    element.textContent = text;
    element.classList.toggle("error", Boolean(isError));
  }

  if (typeof document !== "undefined") {
    ["gstr2a", "gstr2b", "gstr3b", "sap"].forEach((id) => {
      document.getElementById(id).addEventListener("change", (event) => {
        document.getElementById(`${id}-name`).textContent = event.target.files[0]
          ? event.target.files[0].name
          : "Choose CSV";
      });
    });
    document.getElementById("reconcile").addEventListener("click", async () => {
      const button = document.getElementById("reconcile");
      button.disabled = true;
      setMessage("Reading files and comparing records…", false);
      try {
        const [gstr2a, gstr2b, gstr3b, sapInvoices] = await Promise.all([
          readInput("gstr2a", "invoice", "GSTR-2A"),
          readInput("gstr2b", "invoice", "GSTR-2B"),
          readInput("gstr3b", "summary", "GSTR-3B"),
          readInput("sap", "invoice", "SAP")
        ]);
        REPORTS["2A"] = invoiceReconciliation(gstr2a, sapInvoices, "2A");
        REPORTS["2B"] = invoiceReconciliation(gstr2b, sapInvoices, "2B");
        const sapForPeriods = sapInvoices.map((record) => {
          const date = record.date || "";
          const period = date ? date.slice(0, 7) : "";
          if (!period) throw new Error(`SAP invoice CSV row ${record.row} needs an invoice date to compare with GSTR-3B.`);
          return { ...record, period };
        });
        REPORTS["3B"] = periodReconciliation(gstr3b, sapForPeriods);
        activeReport = "2A";
        document.getElementById("results").hidden = false;
        renderSummary();
        setMessage("Reconciliation complete. Review the exceptions and export each report as needed.", false);
      } catch (error) {
        setMessage(error.message || "Unable to reconcile these files.", true);
      } finally {
        button.disabled = false;
      }
    });
    document.getElementById("status-filter").addEventListener("change", render);
    document.getElementById("export").addEventListener("click", exportReport);
  }

  if (typeof module !== "undefined" && module.exports) {
    module.exports = {
      parseCSV,
      normalizeRecords,
      invoiceReconciliation,
      periodReconciliation,
      normalizePeriod
    };
  }
})();
