# Excel for Accountants — Companion Close Pack (`Acc_Northstar_Close_Pack.zip`)

Companion workbooks, VBA source modules, consolidation templates, and AI governance prompts for ***Excel for Accountants: Automated Month-End Close, Reconciliations, Financial Statements & Audit-Ready Reporting*** (*The Practical Excel Workplace Series*).

## Direct Download

Download the complete verified archive from Releases:
**[Acc_Northstar_Close_Pack.zip](https://github.com/HKChannel/excel-for-accountants/releases/latest/download/Acc_Northstar_Close_Pack.zip)**

## Included Assets (FY 2026 Double-Entry, `11/11 PASS` at `$0.00` Variance)

- `starter/ACC_01_Messy_ERP_GL_And_COA.xlsx` — Messy ERP export, `3,600` balanced GL lines, `20` GAAP accounts
- `starter/ACC_02_Bank_Rec_And_Aging.xlsx` — Bank CSV, GL cash subledger, `60` AR invoices, `45` AP bills
- `starter/ACC_03_Close_Schedules_And_Audit.xlsx` — Prepaids (`12` contracts), Fixed Assets (`15`), Debt/Lease, `1,248` AP audit rows
- `starter/ACC_04_MultiEntity_Consol_Kit/` — `US_TB.xlsx`, `CA_TB.xlsx`, `UK_TB.xlsx`, `FX_Rates.xlsx`, `Northstar_Vendor_Statement.pdf` (`$148,650.00`), `CPA_AI_Prompt_Library.md`
- `starter/ACC_05_Close_Binder_Tools.xlsm` — BD1–BD5 Close Calendar, `Entity_Summary`, `modCloseBinder.bas`
- `solution/ACC_06_Northstar_Accounting_AddIn.xlam` — Compiled Excel Add-in (`IsAddin=True`)
- `solution/ACC_07_Completed_Close_Master.xlsx` — Master `$0.00` Control Sheet (`11/11 PASS`), 3-Statement Model, Bank Rec, AR/AP Aging, Close Schedules, PQ Consolidated TB, Benford's Law Combo Chart, Controller Dashboard
- `vba_src/` — `modCloseBinder.bas` and `modAccountingUtils.bas` (`Option Explicit`)

## Verified Key Checkpoints (`seed=2026`)

| Metric | Verified Value |
| :--- | ---: |
| GL Lines (`Dr - Cr = $0.00`) | `3,600` |
| FY 2026 Revenue | `$2,019,920.00` |
| Net Income | `$387,450.16` |
| Total Assets == Liab + Equity | `$1,253,186.24` |
| Ending Cash (`GL 1010` == CF == Bank Rec) | `$346,346.24` |
| AR Aging (`GL 1100`) / AP Aging (`GL 2000`) | `$199,802.00` / `$119,603.00` |
| Prepaids / Fixed Asset NBV / Debt | `$27,200.00` / `$406,900.00` / `$201,133.08` |
| Benford Digit 4 (`1,248` AP, `48` splits) | `12.98%` vs `9.69%` (`ANOMALY`) |
| Multi-Entity IC Eliminations | `$0.00` |
| Vendor Statement PDF | `$148,650.00` |

## Security Note

On Windows, right-click `ACC_05_Close_Binder_Tools.xlsm` and `ACC_06_Northstar_Accounting_AddIn.xlam`, choose **Properties**, and check **Unblock** before opening. Inspect `vba_src/` before enabling macros.

Report issues or errata in [GitHub Issues](https://github.com/HKChannel/excel-for-accountants/issues).