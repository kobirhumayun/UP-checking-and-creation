# Workflows

All run as macros. Most act on `ActiveWorkbook` and expect the source workbooks in the same folder.
In a UP workbook, **worksheet 2 is the UP sheet**; `Consumption` and `Note` are found by name.

## Create a new UP: `main.createNewUp`

1. The user picks the latest UP file. The macro stops unless that UP is recorded as the last one
   used in Import Performance (sheet `Dyes`, column 28).
2. It copies the file as the next UP number, then fills the UP number and clauses 6 and 7 from UP
   Issuing Status.
3. If the user chose a complete UP, it runs, in this order:
   1. `dealWithYarnConsumption`: checks PI quantity and unit against UP Issuing Status, then fills
      `Consumption`.
   2. `afterYarnConsumption`: works out raw material needs, allocates clause 8, fills clauses 9-14.
   3. `dealWithNote`: fills `Note` and marks "Mushak Pending" cells.

The new UP inherits its layout **and clause 8 balances** from the previous UP, so an error in one UP
carries into the next.

**Never run `afterYarnConsumption` twice on the same UP.** It treats the figures in the sheet as the
previous UP's, so a second run counts this UP's own usage as already used, in clauses 8 and 9, with no
message. To redo a UP, create it again from the previous UP and answer No to a complete UP. Then run
`dealWithYarnConsumption`, make any correction in `Consumption`, and run `afterYarnConsumption` and
`dealWithNote` once each.

## Other entry points

| Macro | Purpose |
|---|---|
| `main.checkUpWithIpExpUdMlc` | Check the open UP against the sources and the previous UP; results go to a new sheet |
| `main.updateAfterUpClause8` | Refill clauses 9, 11, 12a, 12b, 13, 14 after clause 8 was edited by hand. Needs the previous UP file for clause 9 |
| `main.totalPeriodBillOfEntryOrMushkUsedCalculationAndPutToImportPerformanceWithJson` | Sum usage over selected UPs and write it to the open Import Performance workbook |
| `readUp.saveUpDataAsJson` | Export selected UPs to JSON, the input of all reports |
| `readUp.loadUpDataFromJsonAndWriteToSheetAsUptoVerify` | Write one UP from JSON to a sheet for checking |
| `main.createExportImportPerformanceAsUp` | Deem and Direct export/import performance reports |
| `main.CreateRawMaterialsGroupReportAsUp` | Raw materials used per UP, by group |
| `main.CreateQuantityOfGoodsUsedInProductionReportAsUp`, `main.CreateQuantityOfGarmentsUsedInProductionReportAsUp` | Quantity reports for fabrics / garments |
| `main.ObjectJsonFileSaveAsArrayOfObjectJson` | Convert the JSON object file to an array |

`main.test` is a scratch procedure, not a test suite.

## Several LC amendments in one commercial file

If two rows in UP Issuing Status have the same `CommercialFileNo`, each row gets all PI lines of that file, so
the quantities do not match and `dealWithYarnConsumption` stops with "May be bellow commercial file include
multiple LC Amnd". Add an extension to the file number so that each row is unique, and make the same change to
the matching lines in `PIReport.xlsx`. This comes from the code and its message.

## Source files

| File | Used for |
|---|---|
| `UP Issuing Status for the Period # ... .xlsx` | LCs per UP. The UP number is in column 24 |
| `Import Performance Statement of PDL-<period>.xlsx` | Sheets `Yarn (Import)`, `Yarn (Local)`, `Dyes`, `Chemicals (Import)`, `Chemicals (Local)`, `St.Wrap.Film (Import)`, `Summary of Grand Total` |
| `Import Yarn Use Details For UD of <period>.xlsx` | Bills of Entry assigned to garments UDs |
| `PIReport.xlsx` | Fabric weight, width, colour, finish, composition, quantity |
| `json-used-percentage-specific-raw-materials/used-percentage-specific-raw-materials.json` | Percentage of each DEDO rate actually applied (100 = full) |
| Previous UP file | Clause 8 and 9 comparison, and clause 9 in `updateAfterUpClause8` |
| `_up-no-and-date.xlsx`, `Import-Export-UP-Performance-Deem-Sample.xlsx`, `...-Direct-Sample.xlsx` | UP dates (the approval dates) and templates for the performance reports |

The previous UP file is found as this UP's number minus one **in the same year**, so the first UP of a
year has no match and is handled by hand (see `docs/known-issues.md`).

## JSON files keep old data

When `saveUpDataAsJson` or the Import Performance usage macro continues from an earlier JSON file, figures
already in that file are kept. This is intended (see `docs/business-rules.md`). If a UP was corrected or
recreated after it was exported, adding it again does **not** correct them: delete the JSON file and
make it again from the UP files.

`main.createExportImportPerformanceAsUp` also skips a UP whose report file already exists. Delete that
file too when the UP has changed.
