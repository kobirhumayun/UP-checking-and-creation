# Glossary

| Term | Meaning |
|---|---|
| UP | Utilization Permission, given by the Customs Bond Commissionerate (see `docs/business-overview.md`). Numbered `<no>/<year>`, starting again at `01` each calendar year, e.g. `09/2026`; file `UP-09-2026.xlsx` |
| LC / MLC / BTB LC (B2B) | Letter of credit / master LC / back-to-back LC |
| UD, IP, EXP | Export-side documents referenced per LC: Utilization Declaration (issued by BGMEA, for deemed exports and for the company's own garments), Import Permit, export form |
| Bill of Entry | Import document. Its number starts with `C-` in the data |
| Mushak | Local purchase (VAT) document. "Mushak Pending" = BTB LC quantity with no Mushak yet |
| Import Performance | Workbook listing every raw material receipt and its used/balance quantity |
| UP Issuing Status | Workbook listing the LCs that belong to each UP |
| PI | Proforma invoice; fabric details come from `PIReport.xlsx`, downloaded from the company's ERP |
| EPZ | Export Processing Zone inside Bangladesh. Supplying fabric to a factory there is a direct export |
| Bond period | 1 March to the last day of February. Import Performance and UP Issuing Status cover one bond period |
| Value addition | How much the export value exceeds the raw material value, in %. Shown on the `Note` sheet |
| Note | Summary sheet of a UP, printed and submitted with it |
| DEDO | Duty Exemption and Drawback Office, the government office that sets the chemical consumption rates (the "recipe"). The rates are coded in `dedo_consumption.bas` |
| Deem / Direct | Deemed export / direct export (see `docs/business-overview.md`), used in the performance reports. Direct is not only garments: fabric sent abroad or to an EPZ factory also counts. A UP is Direct when its first LC is garments or has an IP or EXP, otherwise Deem; the owner confirmed that this covers every direct export |
