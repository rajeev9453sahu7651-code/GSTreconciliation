"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const {
  parseCSV,
  normalizeRecords,
  invoiceReconciliation,
  periodReconciliation,
  normalizePeriod
} = require("./app.js");

test("parses quoted CSV fields and escaped quotes", () => {
  const rows = parseCSV('GSTIN,Invoice No.,Note\r\n29AA,INV-1,"Vendor, ""A"""\r\n');
  assert.equal(rows[0].note, 'Vendor, "A"');
});

test("matches invoice identifiers irrespective of case and punctuation", () => {
  const gst = normalizeRecords(parseCSV(
    "GSTIN of supplier,Invoice No.,Taxable Value,Integrated Tax,Central Tax,State/UT Tax\n29AA,ab-01,100,18,0,0"
  ), "invoice", "GSTR-2A");
  const sap = normalizeRecords(parseCSV(
    "Supplier GSTIN,Document Number,Taxable Value,IGST,CGST,SGST\n29AA,AB01,100.01,18,0,0"
  ), "invoice", "SAP");
  const [result] = invoiceReconciliation(gst, sap, "2A");
  assert.equal(result.status, "matched");
});

test("reports amount mismatches and records missing from either source", () => {
  const gst = normalizeRecords(parseCSV(
    "GSTIN,Invoice No.,Taxable Value,IGST,CGST,SGST\n29AA,A,100,18,0,0\n29AA,B,50,0,4.5,4.5"
  ), "invoice", "GSTR-2B");
  const sap = normalizeRecords(parseCSV(
    "GSTIN,Invoice No.,Taxable Value,IGST,CGST,SGST\n29AA,A,101,18,0,0\n29AA,C,25,0,0,4.5"
  ), "invoice", "SAP");
  const results = invoiceReconciliation(gst, sap, "2B");
  assert.deepEqual(results.map((result) => result.status), ["mismatch", "missing_in_sap", "missing_in_gst"]);
  assert.deepEqual(results[0].differences, ["taxable"]);
});

test("aggregates SAP invoices by month and compares them with 3B periods", () => {
  const gstr3b = normalizeRecords(parseCSV(
    "Tax Period,Taxable Value,IGST,CGST,SGST\n2025-04,150,18,4.5,4.5"
  ), "summary", "GSTR-3B");
  const sap = normalizeRecords(parseCSV(
    "Invoice Date,Taxable Value,IGST,CGST,SGST,GSTIN,Invoice No.\n01/04/2025,100,18,0,0,29AA,A\n29/04/2025,50,0,4.5,4.5,29AA,B"
  ), "invoice", "SAP").map((record) => ({ ...record, period: record.date.slice(0, 7) }));
  const [result] = periodReconciliation(gstr3b, sap);
  assert.equal(result.period, "2025-04");
  assert.equal(result.status, "matched");
});

test("supports common Indian period formats and rejects invalid months", () => {
  assert.equal(normalizePeriod("042025", "", 2), "2025-04");
  assert.equal(normalizePeriod("04-2025", "", 2), "2025-04");
  assert.throws(() => normalizePeriod("2025-13", "", 2), /Invalid return period/);
});
