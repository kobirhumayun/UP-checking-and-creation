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

## An LC split over several UPs is not found

When an LC is split, its row in UP Issuing Status holds several UP numbers in one cell, separated by line
breaks. `helperFunctionGetData.sourceDataAsDicUpIssuingStatus` needs column 24 to equal the UP number
exactly, so it skips such a row with no message. Creating and checking both use this function. This comes
from reading the code and is not tested. Splits are rare and the user handles them by hand, but the format
also causes trouble in reports. The owner wants a better way to record a split some day; how much of the LC
belongs to each UP must still be entered by a person.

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

## Tencel and Lyocell are not counted as cotton everywhere

The owner confirmed that Tencel and Lyocell count as **cotton**. The code does not follow this yet; fix
it during the refactor, after the regression tests exist.

- `yarnConsumption.calculateYarnPercentage` counts Tencel in a fabric composition as polyester, so the
  need is taken from polyester stock. It does not know Lyocell: a composition that names only Lyocell
  does not total 100, and the macro stops. Move `Tencel` to the cotton list and add `Lyocell` there.
- `data_from_imp_performance.createUseGroupDic` already puts `Tencel Yarn` and `LYOCELL YARN` receipts
  in cotton, but `65% Tencel 35% Cotton Yarn` in polyester. Move it to cotton. Local receipts of it
  will then be matched to the BTB LC in UP Issuing Status, like other local cotton.
- After the fix, a clause 8 row whose cell comment says `polyester` still stays in polyester, because
  the comment is read first. Check the comments on existing Tencel rows.

## Yarn becomes 0 when a fabric width cannot be worked out

`yarnConsumption.fabricWidthCalculation` shows "Calculation Error" but does not stop when its result
differs from the largest number by 0.51 inch or more, as with `58/60`. The width cell stays empty, so
that fabric's yarn is 0. Until this is fixed, do not use the UP after this message as it is: create it
again and correct the width before `afterYarnConsumption` runs (see `docs/workflows.md`). Suggested
fix: stop the macro, as other data errors do.

## Finish spellings that are not recognised

`yarnConsumption.addYarnConsumptionInfoSourceDataAsDicUpIssuingStatus` looks for `mercerize` and
`coated` in the PI finish. `Mercerised`, `Mercerization` or `Coating` would be skipped with no message.
PI data does not use these spellings today, but it could.

## DEDO items waiting for a decision

These are deliberate today. Do not change them without the owner's decision:

- **Dyes:** the liquid rate is always used (Sl 6, 26, 46, 48), never the powder rate (Sl 5, 25, 45,
  47). The owner says this is not really right; it will be settled in the next recipe approved by DEDO.
- **Coating:** only Resin (Sl 78) is counted. Binder, pigment, wetting agent, softener, thickener,
  wrinkle resistant agent and Deniart Trinity (Sl 79 to 85) are not.
- **ETP and packing:** Sodium Hydroxide, poly electrolyte and Alum (Sl 106 to 108) and Paper
  Tube (Sl 111) have rates but belong to no group, so they never reach clause 8. The owner will
  decide later, including whether the ETP Sodium Hydroxide belongs in Caustic Soda.

## Gaps in the check macro

All in `main.checkUpWithIpExpUdMlc` and `helperFunctionCompareData`. The owner wants them settled during
the refactor.

Not checked yet, to be added:

- Width, weight, composition and process in `Consumption` against `PIReport.xlsx`. Today a blank width,
  and so a yarn quantity of 0, is not reported directly.
- Clause 14, and the LC date and amendment in clause 7.

Wrong or inconsistent, to be fixed:

- **Euro LCs:** the UP total in USD is compared with the unconverted euro amount, and the per-LC sum
  reads the text `Euro ...` as a number, which should fail. Euro LCs are rare and this comes from
  reading the code, so test it first.
- **"B2B not use in UP":** the comment is ignored, so these BTB LCs are reported as a mismatch. The
  owner knows this and skips them for now.
- **Accepted differences:** 0.1 for balances and clause 9 but 0.2 for quantities per group, with no
  known reason. Test on real UPs, then use one consistent limit.
- **Rows left out:** a previous UP row missing from the new UP passes with a balance of up to about 0.5,
  while creation drops a row only at 0.01 or less. Both must use the same limit.

## Two similar receipts can be read as one

The receipt key uses only the whole-number part of the quantity and value. If one Bill of Entry or Mushak has
two rows under the same LC with the same whole-number quantity and value,
`dictionary_utility_functions.CreateMushakOrBillOfEntryDbDict` keeps the first and leaves out the second with
no message, even if they are different materials. This comes from reading the code. It should be rare, and the
key is a contract between many modules (`AGENTS.md`, hard rule 5), so fix it only during the refactor.

## No warning for an unusual value addition

`Note` shows the value addition, but nothing warns when it is low, although a low figure can hold up the UP
(see `docs/business-overview.md`). The owner would like a warning when a UP is created or checked and the figure is
outside a configurable range, with a lowest and a highest value. It must not stop the macro, because the
limit is not strict. Keep the range in a setting, not in the code. The first values are still to be given
by the owner.

## Report improvements for the refactor

The owner accepts today's behaviour as a stopgap and wants these improved:

- **Unknown raw material:** `reportAsUp.GroupedDictionaryFormateAsReportWs` leaves out any material that
  is not in its fixed list, with no message. Show a message that names it.
- **Columns always 0:** calculate the columns listed in `docs/business-rules.md` where possible.
- **Single UP:** `general_utility_functions.upSequenceArrayFromUpRange` needs the start number to be
  smaller than the end number, so the performance report cannot be made for one UP.
- **Limit of 0.8** when usage is written to Import Performance: check by testing whether it is right.
