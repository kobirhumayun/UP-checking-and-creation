# Known issues

Defects found but not fixed. Remove an entry in the pull request that fixes it.

## Shifted columns in the raw materials group report

`reportAsUp.GroupedDictionaryFormateAsReportWs` has 43 headers but only 41 value lines: Soaping Agent
and Pigments Dyes were added to the headers only. In the raw materials group report, everything from
`Soaping Agent` onward is under the wrong heading (for example, vat dyes appear under `Pigments Dyes`).

## First UP of a year is not supported

UP numbers start again at `01` each calendar year, but the code always adds or subtracts one within the
same year. Until this is fixed the user does these steps by hand:

- `main.createNewUp`: from the last UP of a year it creates the next number of the **old** year.
- `main.checkUpWithIpExpUdMlc` (`helperFunctionGetData.sourceDataPreviousUp`) and
  `main.updateAfterUpClause8`: for UP `01` they look for `UP-00-<year>.xlsx`, which does not exist.

A fix has to find the last UP of the previous year, for example by letting the user select the file.

## BTB LC value difference is not shown when quantities match

`afterConsumption.createNewUpClause8Information` compares Mushak and LC values only when the quantities
differ by 0.1 kg or more. The owner confirmed that a value difference should be shown as well. Still to
decide with the owner: the accepted value difference, and whether to warn or stop.
`main.checkUpWithIpExpUdMlc` does compare the LC value in a finished UP.

## Folder names still use the previous bond period

`UP-period-2025-2026` (`general_utility_functions`, only the folder first shown in a file picker) and
`Import & Export Performace 2025-2026` (`main.createExportImportPerformanceAsUp`, where templates are
read and reports are written) should say `2026-2027`. Rename or create the real folders at the same
time, otherwise the report macro will not find its files.
