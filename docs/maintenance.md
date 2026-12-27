# Common maintenance tasks

## Add a chemical

Follow commit `258099a`, which updates the report correctly. Do not copy `e074064` or `022e5a5`: they
skipped part of step 4 (see `docs/known-issues.md`). Update all four places with identical spelling:

1. `data_from_imp_performance.createUseGroupDic`: the group and its names in Import Performance.
2. `main.afterYarnConsumption`: `finalRawMaterialsQtyDicAsGroup` entry, normally 0.
3. `helperFunctionCompareData.upClause8CompareWithSource`: the same entry.
4. `reportAsUp.GroupedDictionaryFormateAsReportWs`: add the header before `Total Chemicals`,
   **and** add its `trimedHeaderArr(n)` value line, then renumber every line after it. The number
   of headers and value lines must be equal.

The first UP that uses the chemical also needs its clause 8 row added by hand, because groups are taken
from the previous UP.

If the chemical is in the DEDO recipe, `dedo_consumption` changes too; ask the user for the revised
recipe. If it is only a new name for an existing group, step 1 is enough.

## Change the period or year

Two different periods are in use; do not replace them with one global search:

- **Bond period**, 1 March to end of February, changed in March: names of the UP Issuing Status, Import
  Performance and Import Yarn Use Details files, and the `UP Issuing Status # <period>` sheet, in `main`.
- **Calendar year**, changed in January: `D:\Temp\UP Draft\Draft <year>` paths in `main` and `readUp`.

Also check `UP-period-...` in `general_utility_functions` and `Import & Export Performace ...` in
`main` (the folder name really is misspelled). Both follow the bond period but were missed in the last
change (see `docs/known-issues.md`).

## Change the 6% yarn addition

Only after a DEDO amendment. The 6% is written in three places, which must stay equal:
`yarnConsumption.yarnConsumptionInformationPutToProvidedWs` (once) and the clause 12(a) code in
`afterConsumption` (the shown `6%` and the formula beside it).
