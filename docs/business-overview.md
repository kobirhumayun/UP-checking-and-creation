# Business overview

What a UP is for, who is involved, and the path from an order to an approved UP. Read this first if you
are new to the project. Everything here was confirmed by the project owner unless it says "from the code".

## Why UPs exist

The company makes denim fabric and holds a bonded warehouse licence, so it brings in raw materials
(yarn, dyes, chemicals, wrapping film) without paying duty. In return, the material may only be used for
exports. A **UP (Utilization Permission)** is the government permission to use a stated quantity of that
material for stated export LCs. The Customs Bond Commissionerate approves it, and it must be approved
**before production starts**.

- **Deemed export:** the fabric is sold to garment factories in Bangladesh outside the EPZs, which export the
  clothes.
- **Direct export**, any of these:
  - the company makes garments itself; these are always exported abroad;
  - the fabric is exported straight to a foreign country; the LC always has an EXP but no IP;
  - the fabric is supplied to a factory in an EPZ (Export Processing Zone) inside Bangladesh; the LC always
    has both an IP and an EXP.

A UD does **not** tell the two apart. BGMEA issues UDs both to the local factories that buy the fabric
(deemed) and to the company's own garment factory (direct). That is why own garments are recognised from the
LC itself, by its garments quantity. Never decide Deem or Direct from the UD.

Raw material stock is accounted for by **bond period**: 1 March to the last day of February. UP numbers follow
the calendar year instead, so the two do not start together.

There are close to 1,000 UPs a year (more than 900 in 2026). The number depends on orders.

## Why a wrong number is so serious

The closing balance of each UP is the opening balance of the next, so UPs form one chain.

| When a calculation error is found | What can be done |
|---|---|
| Before submission | Correct it, or make the UP again |
| After submission, before approval | Make that UP again, **and every UP after it** in the same batch |
| After approval | Nothing. It cannot be corrected, and it cannot be adjusted in a later UP |

An error in an approved UP can lead to a fine, or to paying the duty on the raw materials. Mistakes that
do not touch consumption or any other calculation can sometimes be corrected after approval, but this is
restricted.

## From order to approved UP

1. The export LC arrives, then its UD, IP or EXP.
2. The BTB LC arrives, or it is settled that there will be none. A UP is not made before this.
3. The office enters the LC in UP Issuing Status. **A person decides which LCs go into which UP**; it
   depends on too many things to automate.
4. An operator creates the UP with `main.createNewUp`.
5. The owner checks it with `main.checkUpWithIpExpUdMlc`. This is the last check before submission.
6. The UP is printed with its `Note` sheet and submitted. The officer reviews the **paper**, not the Excel
   file, so the printed layout matters too.
7. The approval date becomes the date of the UP.

The usage of **every** UP must also be written to Import Performance: otherwise a Bill of Entry or Mushak
that is already used could be used again. There is no fixed moment for this, before or after submission, as
long as it is done before the next UP is made. `createNewUp` stops if the last UP is not recorded there.

Several UPs can be made one after another and submitted together on the same day. UPs for a new day are
made only after all earlier ones are approved.

## People and data

| Who | Does |
|---|---|
| Operator | Runs the macros and creates the UPs |
| Project owner | Checks every UP, maintains the code |
| Office staff | Keep UP Issuing Status and Import Performance up to date |
| Bond officer | Checks and approves the printed UP |

`PIReport.xlsx` is downloaded from the company's own ERP.

## Work done by hand

- **A whole UP:** only when a new problem stops the macros and the UP is urgent. This is rare, and the UP is
  still checked with the check macro.
- **Clause 8:** the part most often corrected by hand, though not often. In a garments UP the garments
  chemicals and materials are always entered by hand. Run `updateAfterUpClause8` afterwards.
- **An LC split over several UPs:** rare, for a very large LC or one that will not be exported at once. The
  user decides the split; it cannot be automated (see `docs/known-issues.md`).
- **Closing the bond period:** the final balances move to the next period only after the whole year's use
  has been checked for mismatches.

## Value addition

`Note` shows the value addition: (export value - value of raw materials used) / value of raw materials
used x 100 (formula from the code). The officer looks at it, and a low figure can hold up the UP. There
is an expected minimum, but it is not strict: it depends on many things, and officers often allow less.
The macros do not check it today.

## Reports

At the end of each audit period, usually once a year, the officer asks for reports on the use of raw
materials. The existing reports serve this purpose, but the officer often asks for new kinds. That is why
`readUp.saveUpDataAsJson` stores complete UPs as JSON: a new report can be built from it without
opening the UP files. Keep the JSON complete and general, not tied to one report.
