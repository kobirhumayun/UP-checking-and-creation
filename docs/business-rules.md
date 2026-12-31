# Business rules

Read from the code. Items marked **[confirm]** are inferred from the code and not yet confirmed by the project owner.

## UP clauses

| Clause | Content | Source |
|---|---|---|
| 1 | UP number | Written when the UP is created |
| 2 to 5, 10 | Fixed company information, the same in every UP | Copied with the previous UP; no macro reads or writes it |
| 6 | Buyer information | UP Issuing Status |
| 7 | LC, value, quantity, UD/IP/EXP | UP Issuing Status |
| 8 | Raw materials by Bill of Entry/Mushak: received, previously used, used in this UP, balance | Previous UP, Import Performance, consumption |
| 9 | Stock information | Clause 8 totals, Import Performance summary |
| 11 | UD/EXP/IP information | UP Issuing Status, `Consumption` |
| 12(a) | Yarn consumption | `Consumption` |
| 12(b) | Chemical and dye consumption, fabrics and garments parts | Buyer names are filled; the garments cells are cleared |
| 13 | Raw materials used in this UP, by class | Clause 8 totals |
| 14 | UP value and quantity summary | UP Issuing Status |

## Rules found in the code

**Reading the source workbooks**

- In UP Issuing Status the quantity and LC amount cells hold **plain numbers**. The unit (yard or metre) and
  the currency (USD or euro) are shown only by the **cell number format**, and the code reads them from it: a
  format ending in `"Mtr"` means metres, a euro format means euro, anything else means yards or USD. This is
  intended, so that the cells still work in Excel formulas. The format is data here: changing or clearing it
  changes the result with no message.
- One Bill of Entry or Mushak can have several rows in Import Performance, because it can cover several raw
  materials. A receipt is therefore identified by LC, Bill of Entry/Mushak number, quantity and value together
  (`dictKeyGeneratorWithLcMushakOrBillOfEntryQtyAndValue`), never by the number alone.
- PI lines are matched to an LC by `CommercialFileNo`. The macro stops unless the PI quantity equals the
  quantity in UP Issuing Status exactly and the unit is the same.

**Clause 8 allocation** (`createNewUpClause8Information`, `createNewUpClause8DicGroupByGoods`)

- Raw materials are handled by group. Except for cotton (next point), balances already in
  the UP are used first. New receipts are added, in Import Performance order, only while the group's balance is below the need.
- Cotton in a fabric UP is used in this order: Mushaks of this UP's BTB LCs, balances already in the
  UP, then new imported cotton.
- When there is not enough raw material, the available quantity is used and no message is shown. This
  is intended. The check macro then reports `Used in UP <n>%`.
- A group that DEDO consumption needs but clause 8 does not have is not reported, neither at creation
  nor by the group comparison in the check macro. The owner does not need this for now.
- Only receipts whose used quantity is 0 in Import Performance can be added.
- "Used in this UP" moves to "previously used" when the next UP is made. Rows with a balance of
  0.01 or less are dropped, but each group keeps at least one row.
- Groups come from the **previous UP's** clause 8. A group that is not there is not added
  automatically: the first time a new raw material is used, the user adds its row by hand.
- The yarn type of an existing row (garments, cotton, polyester, spandex) is read from the **cell
  comment** on its "used in this UP" quantity, and only then from Import Performance. Comments are
  data here: do not clear them.
- Local cotton yarn is matched to the BTB LC in UP Issuing Status, unless its cell in column 20 has
  the comment "B2B not use in UP". When to add that comment is the user's decision, case by case.
- In a fabric UP, when Mushak and LC quantities differ by 0.1 kg or more, a "Mushak Pending" row holds
  the shortfall; if the Mushaks exceed the LC in quantity or value, the macro stops.
- "Mushak Pending" only lets the UP be created automatically before the Mushak is in Import
  Performance. A real Mushak must exist, and the user replaces the pending row with it by hand.
- A value difference must also be shown when the quantities match. The code does not do this while
  creating a UP yet (see `docs/known-issues.md`).
- A UP is treated as **garments** when its first LC has `GarmentsQty` above 0. Checking only the first
  LC is enough, because one UP never mixes fabric and garments LCs. Its cotton then comes
  only from the Mushaks of its BTB LCs, without the pending or excess check, and imported yarn only
  from the Bills of Entry assigned to its UDs. Fabric yarn balances are carried forward unused.
- Materials with a fixed need of 0 in `main.afterYarnConsumption` (Detergent, Pumice Stone, Enzyme and
  others) are garments washing materials. In a garments UP the user enters their quantities by hand.
- Bills of Entry with "garments" in their cell comment are kept out of normal allocation.
- The value used is always proportional: total value / total quantity x quantity used.

**Yarn and fabric** (`yarnConsumption`)

- Metres convert to yards at `1.0936132983`, rounded per fabric line; the lost fractions are added
  to the last line of the file.
- Yarn percentages are grouped as cotton, polyester or spandex and must total exactly 100, otherwise
  the macro stops. Viscose and rayon count as polyester.
- Tencel and Lyocell count as cotton, in fabric compositions and in received stock. The code does not
  follow this yet (see `docs/known-issues.md`).
- Yarn weight per yard in kg = weight (oz/yd2) x width (inch) / 36 / 16 / 2.2046, written to the
  sheet as formulas. It is multiplied by the yards, then 6% is added. DEDO sets the 6%, and it is the
  same for every fabric until DEDO amends it.
- Width: for two numbers such as `57/58` the average is used. When a third, larger number is also
  given, such as `57/58` and `60`, the largest is used.
- The process (black, indigo, topping/bottoming, mercerised, over-dyed, coated, PFD, ECRU) is
  detected by text patterns in the PI colour and finish. Black plus indigo, or bi-colour, counts as
  topping/bottoming. Over-dyeing implies mercerisation. A fabric with no recognised colour is counted
  as both PFD and ECRU; this is intended, because it is assumed to be white. Its mercerisation is not
  counted. The owner sees room for improvement here.
- Colour names: `black` or `vanta` means black; `indigo` or `blue` means indigo.
- When over-dyeing is found but no colour is recognised, the macro asks whether to calculate without a colour.
  "No" stops it. "Yes" counts the fabric as over-dyed, PFD and ECRU. The comment in the code says this
  should not happen and that the colour name must be added to the patterns. **[confirm]** whether "Yes" is ever
  right.
- `bleach` or `pfd` in the finish adds PFD even when the colour is black or indigo; this is intended.

**Chemicals** (`dedo_consumption`)

- The rates are set by DEDO, not by the company. Adding or removing a chemical in the recipe, or
  changing a rate, first needs a full revised recipe from DEDO. Never change a rate in the code
  without it. The latest approved recipe is dated 8 January 2024. The
  approving officer checks the quantities when a UP is submitted.
- Quantity = DEDO rate (%) x process quantity x the percentage from the JSON file. The process quantity
  is yarn in kg. ETP/WTP uses the total yarn, and packing uses the total fabric in yards.
- The JSON percentage depends on which raw materials are available. The user changes it often, after
  the other calculations, which is why it is in a file and not in the code. The check macro uses the
  current percentages, so an older UP can show differences; the owner accepts this.
- Sulphur black and vat dyes always use the liquid rate, never the powder rate. This is deliberate for
  now (see `docs/known-issues.md`).
- For coated fabric only Resin is counted. This is deliberate for now (see `docs/known-issues.md`).
- `Vat Dyes (Indigo Granular)` is a separate group in Import Performance but has no DEDO need of its
  own. Its use is shown as `Vat Dyes`.
- Two groupings are not obvious from the DEDO names: "Rope opening chemical" is counted as `Softener`, and
  "Wetting agent and Detergent" entirely as `Wetting Agent`. **[confirm]** both.
- Item names such as `7. Acetic Acid_Sl_8` are lookup keys: keep them exactly as they are, misspellings
  included.

**Other clauses** (`createUp`, `afterConsumption`)

- An LC is in USD or euro, never another currency. Euro is converted at a fixed 1.05 and rounded to a
  whole dollar. This is an assumed rate that only shows an equivalent value, not a bank payment. The
  owner would like it to be configurable some day.
- One UP has at most 5 LCs. Clause 12(b) relies on this: it has 5 buyer cells.
- The last cell of each LC in clause 7 shows: the master LC for a deemed export, the EXP for fabric sent
  abroad, the EXP and IP for an EPZ, and the LC or sales contract's own number for the company's garments.
- Clauses 9 and 13 have six classes, chosen by the name of the goods: `yarn`, `dyes`, `Stretch Wrapping Film`,
  and everything else is a chemical. Yarn and chemicals are split into imported (number starts with `C-`) and
  local (starts with `M`). Every dye, including Pigments Dyes and Reactive Dyes, belongs to dyes, not chemicals.
- Clause 9 takes total imports from `Summary of Grand Total` in Import Performance, counted from the
  start of the bond period in March. The balance from the earlier period is worked out and entered by
  hand. This stays manual.
- In a garments UP the user enters the garments figures of clauses 12(a) and 12(b) by hand.
- After any manual change in clause 8, `updateAfterUpClause8` must be run. Otherwise clauses 9 and 13
  keep the old figures.

**UP checking** (`main.checkUpWithIpExpUdMlc`, `helperFunctionCompareData`)

| Clause | Compared with | Accepted difference |
|---|---|---|
| 6, 7 | UP Issuing Status | None; total quantity to a whole yard |
| 8, each receipt | Import Performance | None, at two decimals |
| 8, balance brought forward | Previous UP | Below 0.1 |
| 8, BTB LC | UP Issuing Status | Per LC none, at two decimals; total to a whole number |
| 8, quantity per group | DEDO need | Below 0.2 |
| 9 | Clause 8, previous UP, `Summary of Grand Total` | Below 0.1 |
| 11, 12(a), 12(b), 13 | Clauses 6, 7 and 8, `Consumption` | None, at two decimals |

The owner no longer remembers why 0.1 and 0.2 differ, and wants one consistent limit, chosen after
testing. The checks still missing are listed in `docs/known-issues.md`.

**Reports and JSON files** (`readUp`, `reportAsUp`, `general_utility_functions`)

- Every report reads the JSON made by `readUp.saveUpDataAsJson`, not the UP files.
- A UP already in a JSON file is never replaced by adding it again. This is intended: recorded figures
  must stay as they were. If a UP is recreated, delete the JSON and make it again
  (see `docs/workflows.md`).
- When usage is written to Import Performance, a total within 0.8 (kg or USD) of the received figure
  is replaced by the received figure. This is intended; the size of the limit may be reviewed by
  testing.
- In the raw materials group report, foreign yarn, local yarn, total chemicals, `Vat Dyes (Indigo
  Granular)` and granular sulphur dyes are always written as 0. This is a deliberate stopgap, to be
  improved during the refactor.

**Names and errors**

- Names are normalised with `general_utility_functions.RemoveInvalidChars` (spaces and punctuation
  removed) before lookup. Use it for any new name comparison.
- An unknown raw material stops classification with "some raw materials not defined in use group".
- `Err.Raise vbObjectError + 1000` after a `MsgBox` is a deliberate stop on bad source data. Do not
  suppress it.
