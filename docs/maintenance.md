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

If the chemical has a DEDO rate, `dedo_consumption` changes too; ask the user for the rate. If it is
only a new name for an existing group, step 1 is enough.

## Change the period or year

Two different periods are in use; do not replace them with one global search:

- **Bond period**, 1 March to end of February: names of the UP Issuing Status, Import Performance and
  Import Yarn Use Details files, and the `UP Issuing Status # <period>` sheet, in `main`.
- **Calendar year**: `D:\Temp\UP Draft\Draft <year>` paths in `main` and `readUp`.

Also check `UP-period-...` in `general_utility_functions` and `Import & Export Performace ...` in
`main` (the folder name really is misspelled). Both currently say `2025-2026` while the file names
say `2026-2027` **[confirm whether this is intended]**.
