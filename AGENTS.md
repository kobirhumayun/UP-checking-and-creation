# AGENTS.md

Instructions for every AI agent working in this repository. This is the only agent instruction
file: do not add `CLAUDE.md` or `GEMINI.md`, update this one.

Business rules below were read from the code. Items marked **[confirm]** are inferred and have not
been confirmed by the project owner: ask before relying on them, and remove the mark once confirmed.

## What this project is

Excel VBA macros that create, check and report on **UP** documents for a denim fabric manufacturer.
Each UP is an Excel workbook with numbered clauses. The macros fill those clauses from several
source workbooks, check a finished UP against the same sources, and build period reports.

It runs in production, and its figures go into official documents. **A wrong number is worse than a
crash.** Never change a calculation, rounding, tolerance or allocation order as a side effect of
other work.

### Glossary

| Term | Meaning |
|---|---|
| UP | Utilization Permission **[confirm]**. Numbered `<no>/<year>`, e.g. `09/2026`; file `UP-09-2026.xlsx` |
| LC / MLC / BTB LC (B2B) | Letter of credit / master LC / back-to-back LC |
| UD, IP, EXP | Export-side documents referenced per LC: Utilization Declaration, Import Permit, export form **[confirm]** |
| Bill of Entry | Import document. Its number starts with `C-` in the data |
| Mushak | Local purchase (VAT) document. "Mushak Pending" = BTB LC quantity with no Mushak yet |
| Import Performance | Workbook listing every raw material receipt and its used/balance quantity |
| UP Issuing Status | Workbook listing the LCs that belong to each UP |
| PI | Proforma invoice; fabric details come from `PIReport.xlsx` |
| DEDO | The authority's standard chemical consumption rates, coded in `dedo_consumption.bas` **[confirm]** |
| Deem / Direct | Deemed export / direct export, used in the performance reports |

## Hard rules

1. **Put nothing except exported VBA modules in `src/`.** `Project.ExportComponentsToSourceFolder`
   deletes every file in that folder before exporting.
2. **Do not edit `src/vs_code_not_supported_text.bas` or `src/NumToBanglaWord.bas` as text.** They
   contain non-UTF-8 bytes that editors and agents corrupt. They must be changed in the Excel VBA
   editor and exported; give the user the exact change to make.
3. **Do not "fix" gibberish strings** such as `` 8|  Avg`vwb Gjwmi weeiY t ``. They are Bengali in a
   legacy (Bijoy-style) font encoding and are matched against worksheet cells. Spaces matter.
4. **Search for string references before renaming or moving anything.** Procedures are called as
   `Application.Run("module.procedure", ...)`, so a wrong name fails only at run time. Search the
   whole of `src/`, ignoring case. Many `Private` procedures are called from other modules this way:
   `Private` does not mean unused.
5. **Do not change dictionary keys, sheet names, column numbers or cell offsets** without tracing
   every reader and writer. They are the contracts between modules.
6. **Do not commit Excel files** or real business data. `*.xl*` is ignored on purpose.
7. Keep `Attribute VB_Name` as the first line of each module, matching the file name.
8. You cannot run or compile this code outside Excel. Never claim a change is tested: say what you
   checked by reading, and list what the user should run in Excel.

## Language policy

### Repository content

- Write everything you author in English: code, identifiers, comments, messages, documentation,
  tests, commit messages, branch names, and pull request titles and descriptions.
- When the user gives instructions in Bengali, put their meaning into clear English. Do not
  transliterate Bengali words, except established domain terms already used here, such as `Mushak`.
- This policy never justifies renaming existing identifiers, sheet names, files or dictionary keys
  (hard rules 4 and 5).

### Exceptions: feature text and business data

- Keep non-English text exactly as it is wherever the code matches, parses, writes or compares it.
  Never translate, transliterate or normalise it beyond what the code already does.
- This covers the Bengali labels in legacy font encoding, which look like random ASCII (hard rules 2
  and 3). Do not report them as policy violations.
- Limit new non-English text to the literal the feature needs, with an English comment giving its
  meaning. New Bengali labels belong in `vs_code_not_supported_text`, which the user edits in the
  VBA editor.
- For any other non-English content, tell the user and suggest English. Change it only with approval.
- If this policy conflicts with a hard rule or with data accuracy, the hard rule or the data wins.

### Talking to the user

- The user may write in Bengali, English or a mix. Reply in simple, clear Bengali, even to English
  messages, unless they ask for another language.
- Keep technical terms (function, commit, branch, workflow), code, commands, paths, identifiers and
  error messages in English, exactly as they appear.
- Show proposed repository content in English, even inside a Bengali explanation.
- If an ambiguity could affect business rules, data or anything irreversible, ask a short question
  in Bengali before that step.
- When a task is done, summarise in Bengali bullets: what changed or was concluded, which files, what
  was checked by reading, what the user must run in Excel, and what remains open.

## Working on the code

- There is no build, linter or automated test. The source of truth for review is `src/*.bas`.
- Setup and import/export are described in `README.md`. The code also needs the
  `Microsoft VBScript Regular Expressions 5.5` reference, because several modules use `New RegExp`.
- After editing `src/`, the user imports with `Project.DangerouslyImportComponentsFromSourceFolder`,
  which replaces the workbook's modules. Unexported work in the workbook is lost.
- Code behind worksheets or `ThisWorkbook` is not in this repository. If a button or event seems to
  be involved, ask the user.
- Keep changes small and match the surrounding style. Use `Option Explicit` and declare everything.
- `Dim a, b As String` makes `a` a `Variant`. This is common here; do not retype it in passing.
- Branch from `main` (`fix/...`, `feat/...`, `docs/...`) and merge by pull request. Commit messages
  use `fix:`, `feat:` or `docs:`.
- When behaviour changes, update this file in the same pull request.

## Module map

| Module | Responsibility |
|---|---|
| `main` | Entry-point macros. Start reading here |
| `createUp` | Fill clauses 6 and 7 (buyer, LC) |
| `yarnConsumption` | Read PI data; fill the `Consumption` sheet; fabric width and yarn percentages |
| `dedo_consumption` | Chemical/dye rates per process, and quantities per raw material group |
| `data_from_imp_performance` | Map raw material names to groups; classify unused receipts |
| `afterConsumption` | Allocate raw materials (clause 8); fill clauses 9, 11, 12a, 12b, 13, 14 |
| `upNote` | Fill the `Note` sheet |
| `helperFunctionGetData` | Read clause values and source workbooks |
| `helperFunctionGetRangeObject` | Locate each clause's range on the UP sheet |
| `helperFunctionCompareData` | Check each clause against the sources |
| `readUp` | UP sheet to dictionary/JSON, and back to a sheet for verification |
| `reportAsUp` | Reports built from the JSON |
| `previousFormatRelatedFun` | Support for the older UP layout |
| `general_utility_functions`, `utilityFunction`, `dictionary_utility_functions` | Shared helpers: files, regex, keys, arrays, dictionaries |
| `utility_formating_fun`, `Sorting_Algorithms`, `JsonUtilityFunction` | Formatting, sorting, JSON files |
| `NumToBanglaWord`, `vs_code_not_supported_text` | Bengali number words and labels (rule 2) |
| `JsonConverter`, `Project` | Third-party JSON library; module export/import tool. Avoid changing |

## Workflows

All run as macros. Most act on `ActiveWorkbook` and expect the source workbooks in the same folder.
In a UP workbook, **worksheet 2 is the UP sheet**; `Consumption` and `Note` are found by name.

### Create a new UP: `main.createNewUp`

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

### Other entry points

| Macro | Purpose |
|---|---|
| `main.checkUpWithIpExpUdMlc` | Check the open UP against the sources and the previous UP; results go to a new sheet |
| `main.updateAfterUpClause8` | Refill clauses 9, 11, 12a, 12b, 13, 14 after clause 8 was edited by hand |
| `main.totalPeriodBillOfEntryOrMushkUsedCalculationAndPutToImportPerformanceWithJson` | Sum usage over selected UPs and write it to the open Import Performance workbook |
| `readUp.saveUpDataAsJson` | Export selected UPs to JSON, the input of all reports |
| `readUp.loadUpDataFromJsonAndWriteToSheetAsUptoVerify` | Write one UP from JSON to a sheet for checking |
| `main.createExportImportPerformanceAsUp` | Deem and Direct export/import performance reports |
| `main.CreateRawMaterialsGroupReportAsUp` | Raw materials used per UP, by group |
| `main.CreateQuantityOfGoodsUsedInProductionReportAsUp`, `main.CreateQuantityOfGarmentsUsedInProductionReportAsUp` | Quantity reports for fabrics / garments |
| `main.ObjectJsonFileSaveAsArrayOfObjectJson` | Convert the JSON object file to an array |

`main.test` is a scratch procedure, not a test suite.

### Source files

| File | Used for |
|---|---|
| `UP Issuing Status for the Period # ... .xlsx` | LCs per UP. The UP number is in column 24 |
| `Import Performance Statement of PDL-<period>.xlsx` | Sheets `Yarn (Import)`, `Yarn (Local)`, `Dyes`, `Chemicals (Import)`, `Chemicals (Local)`, `St.Wrap.Film (Import)`, `Summary of Grand Total` |
| `Import Yarn Use Details For UD of <period>.xlsx` | Bills of Entry assigned to garments UDs |
| `PIReport.xlsx` | Fabric weight, width, colour, finish, composition, quantity |
| `json-used-percentage-specific-raw-materials/used-percentage-specific-raw-materials.json` | Percentage of each DEDO rate actually applied (100 = full) |
| Previous UP file | Clause 8 and 9 comparison |

## UP clauses

| Clause | Content | Source |
|---|---|---|
| 6 | Buyer information | UP Issuing Status |
| 7 | LC, value, quantity, UD/IP/EXP | UP Issuing Status |
| 8 | Raw materials by Bill of Entry/Mushak: received, previously used, used in this UP, balance | Previous UP, Import Performance, consumption |
| 9 | Stock information | Clause 8 totals, Import Performance summary |
| 11 | UD/EXP/IP information | UP Issuing Status, `Consumption` |
| 12(a) | Yarn consumption | `Consumption` |
| 12(b) | Chemical and dye consumption, fabrics and garments parts | Buyer names are filled; the garments cells are cleared |
| 13 | Raw materials used in this UP, by class | Clause 8 totals |
| 14 | UP value and quantity summary | UP Issuing Status |

## Business rules found in the code

**Clause 8 allocation** (`createNewUpClause8Information`, `createNewUpClause8DicGroupByGoods`)

- Raw materials are handled by group. Balances already in the UP are used first. New receipts are
  added, in Import Performance order, only while the group's balance is below the need.
- Only receipts whose used quantity is 0 in Import Performance can be added.
- "Used in this UP" moves to "previously used" when the next UP is made. Rows with a balance of
  0.01 or less are dropped, but each group keeps at least one row.
- Groups come from the **previous UP's** clause 8. A group that is not there is not added
  automatically **[confirm how new groups are first entered]**.
- Local cotton yarn is matched to the BTB LC. If Mushaks do not cover the LC, a "Mushak Pending" row
  holds the difference. If they exceed it, the macro stops.
- A UP is treated as **garments** when its first LC has `GarmentsQty` above 0. It then uses only the
  Bills of Entry assigned to its UDs, and normal fabric yarn is not consumed.
- Bills of Entry with "garments" in their cell comment are kept out of normal allocation.

**Yarn and fabric** (`yarnConsumption`)

- Metres convert to yards at `1.0936132983`, rounded per fabric line; the lost fractions are added
  to the last line of the file.
- Yarn percentages are grouped as cotton, polyester or spandex and must total exactly 100. Tencel,
  viscose and rayon count as polyester here.
- The process (black, indigo, topping/bottoming, mercerised, over-dyed, coated, PFD, ECRU) is
  detected by text patterns in the PI colour and finish. Black plus indigo, or bi-colour, counts as
  topping/bottoming. Over-dyeing implies mercerisation.

**Chemicals** (`dedo_consumption`)

- Quantity = DEDO rate per process x process quantity x the percentage from the JSON file. Item names
  such as `7. Acetic Acid_Sl_8` are lookup keys: keep them exactly as they are, misspellings included.

**Names and errors**

- Names are normalised with `general_utility_functions.RemoveInvalidChars` (spaces and punctuation
  removed) before lookup. Use it for any new name comparison.
- An unknown raw material stops classification with "some raw materials not defined in use group".
- `Err.Raise vbObjectError + 1000` after a `MsgBox` is a deliberate stop on bad source data. Do not
  suppress it.

## Common maintenance tasks

### Add a chemical

Follow commit `258099a`, which updates the report correctly. Do not copy `e074064` or `022e5a5`: they
skipped part of step 4 (see "Known defect"). Update all four places with identical spelling:

1. `data_from_imp_performance.createUseGroupDic`: the group and its names in Import Performance.
2. `main.afterYarnConsumption`: `finalRawMaterialsQtyDicAsGroup` entry, normally 0.
3. `helperFunctionCompareData.upClause8CompareWithSource`: the same entry.
4. `reportAsUp.GroupedDictionaryFormateAsReportWs`: add the header before `Total Chemicals`,
   **and** add its `trimedHeaderArr(n)` value line, then renumber every line after it. The number
   of headers and value lines must be equal.

If the chemical has a DEDO rate, `dedo_consumption` changes too; ask the user for the rate. If it is
only a new name for an existing group, step 1 is enough.

### Change the period or year

Two different periods are in use; do not replace them with one global search:

- **Bond period**, 1 March to end of February: names of the UP Issuing Status, Import Performance and
  Import Yarn Use Details files, and the `UP Issuing Status # <period>` sheet, in `main`.
- **Calendar year**: `D:\Temp\UP Draft\Draft <year>` paths in `main` and `readUp`.

Also check `UP-period-...` in `general_utility_functions` and `Import & Export Performace ...` in
`main` (the folder name really is misspelled). Both currently say `2025-2026` while the file names
say `2026-2027` **[confirm whether this is intended]**.

## Known defect

`reportAsUp.GroupedDictionaryFormateAsReportWs` has 43 headers but only 41 value lines: Soaping Agent
and Pigments Dyes were added to the headers only. In the raw materials group report, everything from
`Soaping Agent` onward is under the wrong heading (for example, vat dyes appear under `Pigments Dyes`).
Remove this section when it is fixed.

## Known weak points

- `upClause8CompareWithSource` is about 1,190 lines and `upClause6And7CompareWithSource` about 590.
- The chemical list is duplicated, and file names and paths are hard-coded, as described above.
- Clause 12(b) has cells for only five buyers, one per LC row; more than five will fail.
- Several macros open, activate and close workbooks and then rely on `ActiveWorkbook`. Changing the
  order of these calls can make code read the wrong file without an error.
- Some macros turn off `ScreenUpdating` or `DisplayAlerts` and do not restore them on every exit.

Refactor only when asked, in small behaviour-preserving steps, and compare output on real UP files
before and after.
