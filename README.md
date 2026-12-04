# GST Reconciliation

An Excel/VBA toolkit for preparing and reconciling Indian GST input-tax-credit data. The repository contains the macro-enabled workbook (`Final Asset ITC Reco - Copy.xlsm`) and the exported VBA modules used for imports, normalization, reconciliation, validation, dashboard controls, and export.

## Requirements

- Desktop Microsoft Excel with VBA and macro execution enabled.
- Source workbooks in the formats supported by the relevant import macro.
- The SAP import workflow uses mapping and settings tables on the `SAP_Mapping` sheet. Review the existing workbook configuration before importing data.

Keep a backup copy of the workbook and source files before running imports or reconciliation macros; these procedures update workbook sheets and data.

## Getting started

1. Download or clone this repository and open `Final Asset ITC Reco - Copy.xlsm` in Excel.
2. Enable macros for the workbook. If working from the exported `.bas` files instead, import the required modules into the VBA project using the Visual Basic Editor.
3. Prepare the source files and confirm that the workbook's expected sheets and configuration tables are present.
4. Run the relevant import macros from Excel's **Developer > Macros** dialog, or use the workbook's configured buttons.

### Import macros

- `Import_SAP_Regular_Invoices` imports regular SAP invoices.
- `Import_SAP_CN_DN` imports SAP credit/debit notes. Both categories are stored in `SAP Dump`; SAP mapping behavior is configured through tables on `SAP_Mapping`.
- `Import_GSTR2A_Portal_Files` and `Import_GSTR2B_Portal_Files` import state-wise portal workbooks into `GSTR2A Dump` and `GSTR2B Dump` respectively.
- `Import_All_Receivable_Ledgers` imports receivable ledgers.

## Reconciliation workflow

The normalization module documents this processing order:

1. Import the SAP and portal data required for the period. `GSTR2A Dump` and `GSTR2B Dump` are optional individually, but at least one must contain data before normalization.
2. Run `Normalize_Source_Dumps` to standardize source data, resolve eligible GSTIN/vendor values, normalize dates and RCM values, and record changes in `Normalization_Log`.
3. Run `TCSION_Correct_Reconciliation`.
4. Optionally run `SAP_Validate_CN_DN_Register`.
5. Run `RunCreditNoteSignFlip`.
6. Run `RunGSTINZeroNetMatch`.

GSTR-2B is the authoritative source for RCM during normalization. Existing SAP Yes/No values are preserved, and ambiguous references are not applied. Review `Normalization_Log` and the reconciliation output sheets after processing.

`RefreshAllAndFixDates` is also available to convert date-like text values, refresh workbook connections, and refresh pivot tables.

## Software-style add-in UI

Use the existing `.xlsm` as the **data workbook**: it retains its sheets and operational VBA macros. Build a separate `.xlam` add-in containing the dashboard UserForm plus `modGSTDashboardInstaller.bas` and `modGSTDashboardRuntime.bas`. The dashboard is modeless, so worksheet tabs remain available while the UI is open. It targets the active open workbook containing `Reconciliation` and `SAP Dump`; activate the intended data workbook before using an action if more than one is open.

To build the add-in in desktop Excel:

1. Create a new blank workbook for the add-in. Import only `modGSTDashboardInstaller.bas` and `modGSTDashboardRuntime.bas` into its VBA project.
2. Create a blank UserForm, set its `(Name)` to `frmGSTDashboard`, and enable **Trust access to the VBA project object model** in Excel's Trust Center.
3. Run `GSTAddinInstallDashboard` once, then save the add-in project as an Excel Add-In (`.xlam`).
4. Install the `.xlam` through **File > Options > Add-ins > Manage Excel Add-ins > Go > Browse**.
5. Open `Final Asset ITC Reco - Copy.xlsm` and run `GSTAddinOpenDashboard` from Excel's macro list. Keep the data workbook open; the floating UI can remain open while you change sheets.

The add-in dispatches import and validation buttons to the existing public macros in the active `.xlsm`. Its reconciliation action runs normalization, TCSION correction, credit-note sign handling, and GSTIN zero-net matching in sequence. The SAP CN/DN validation button is optional. Keep the operational modules in the `.xlsm`; their `ThisWorkbook` references are intended to resolve to that data workbook. Dashboard feature permissions remain demo placeholders, not a server-backed license system.

The repository includes the workbook and VBA source, but not a generated `.xlam` binary. Excel must create and save the add-in project so the UserForm and VBA project are packaged correctly.

## Repository contents

| File or module | Purpose |
| --- | --- |
| `Final Asset ITC Reco - Copy.xlsm` | Macro-enabled Excel workbook. |
| `modSAPDumpImport.bas` | Configurable SAP invoice and CN/DN imports. |
| `modGSTR2APortalImport.bas`, `modGSTR2BPortalImport.bas` | State-wise GSTR-2A and GSTR-2B portal imports. |
| `receivableimporter.bas` | Receivable-ledger import. |
| `modNormaliser.bas`, `modRecoMatchKeys.bas` | Source normalization and shared reconciliation/matching helpers. |
| `modTCSIONReconciliation.bas`, `mod_Reconciliation_Amount.bas` | TCSION reconciliation and amount-pair refresh procedures. |
| `modSAPCNDNValidation.bas`, `modCreditNoteSign.bas`, `modGSTINZeroNetMatch.bas` | CN/DN validation, credit-note sign handling, and GSTIN zero-net matching. |
| `modLocalSourceImportReset.bas`, `Refresh_all_data.bas` | Local-source reset/import helpers and connection/date refresh. |
| `modGSTDashboardInstaller.bas`, `modGSTDashboardRuntime.bas` | Dashboard UserForm installer and `.xlam`-to-workbook macro dispatch. |
| `Install_State_Reco_SAP_btn.bas` | State/location selection and SAP extract helpers. |
| `export.bas` | Creates a macro-free workbook copy. |

## Notes

- Imported data is written to workbook sheets; inspect the import summaries and logs for exceptions or skipped source rows.
- `Export_MacroFree_Copy` creates a macro-free copy for sharing. Keep the `.xlsm` workbook as the working copy if you need to run macros.
- This repository provides Excel/VBA source and a workbook; it does not include a separate command-line application or automated test suite.
