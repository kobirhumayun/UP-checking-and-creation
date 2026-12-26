# Architecture

Excel VBA modules, exported to `src/`. Macros in `main` and `readUp` call the other modules by name
with `Application.Run`.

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
| `NumToBanglaWord`, `vs_code_not_supported_text` | Bengali number words and labels (`AGENTS.md`, hard rule 2) |
| `JsonConverter`, `Project` | Third-party JSON library; module export/import tool. Avoid changing |

## Known weak points

- `upClause8CompareWithSource` is about 1,190 lines and `upClause6And7CompareWithSource` about 590.
- The chemical list is duplicated, and file names and paths are hard-coded (see `docs/maintenance.md`).
- Clause 12(b) has cells for only five buyers, one per LC row; more than five will fail.
- Several macros open, activate and close workbooks and then rely on `ActiveWorkbook`. Changing the
  order of these calls can make code read the wrong file without an error.
- Some macros turn off `ScreenUpdating` or `DisplayAlerts` and do not restore them on every exit.

Refactor only when asked, in small behaviour-preserving steps, and compare output on real UP files
before and after.
