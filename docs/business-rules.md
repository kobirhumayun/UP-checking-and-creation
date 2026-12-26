# Business rules

Read from the code. Items marked **[confirm]** are inferred from the code and not yet confirmed by the project owner.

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

## Rules found in the code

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
