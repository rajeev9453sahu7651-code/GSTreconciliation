# GSTreconciliation

A browser-based tool for comparing GSTR-2A and GSTR-2B invoice data with an SAP purchase export, and comparing GSTR-3B tax-period totals with SAP totals.

## Use

Open `index.html` in a recent browser, select the four CSV exports, and choose **Run reconciliation**. The files are read locally in the browser; they are not uploaded. Select a report tab to inspect it, filter by status, or export that report as CSV.

## CSV columns

The first row must contain headers. Column names are matched without regard to case, spaces, punctuation, or a byte-order mark. Comma-, semicolon-, and tab-delimited files are supported.

| Data | Required columns | Common accepted names |
| --- | --- | --- |
| GSTR-2A, GSTR-2B, SAP invoices | Supplier GSTIN, invoice number, taxable value, IGST, CGST, SGST | `GSTIN of supplier`, `Supplier GSTIN`; `Invoice No.`, `Document Number`; `Taxable Value`; `Integrated Tax`, `Central Tax`, `State/UT Tax` |
| GSTR-3B summary | Period, taxable value, IGST, CGST, SGST | `Tax Period`, `Month`; `Taxable Value`; `IGST`, `CGST`, `SGST` |

Empty tax amount cells are treated as zero. Amounts may include currency symbols and thousands separators. Invoice matching uses supplier GSTIN and invoice number, ignoring punctuation and case. A match is marked mismatched when any taxable/tax amount differs by more than one paise. Invoice dates are used to derive the SAP period for the 3B comparison; SAP rows need a date for that report. Periods can be `YYYY-MM`, `MM-YYYY`, or a parseable month/date.

The 3B report compares each supplied period's totals with the sum of SAP invoices dated in that period. It does not interpret return tables, classify transaction types, or determine GST eligibility. Review exceptions against source records before filing.

## Tests

Run the focused reconciliation tests with:

```sh
node --test
```
