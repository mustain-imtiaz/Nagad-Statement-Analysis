# Nagad statement analysis in R

Analyse incoming and outgoing principal for one Nagad wallet. The script reads an Excel statement, checks transaction quality and produces tables and charts for reviewing counterparties, payment sizes, night-time activity and bursts of mobile payments.

[View the R script](Nagad_Statement_Analysis.R) · [Compare the classroom version](https://github.com/mustain-imtiaz/Nagad) · [Explore district maps](https://github.com/mustain-imtiaz/MFS_Money_Destination_Flow)

## Two ways to measure a burst

Both reports use **calendar minutes in Asia/Dhaka**. They count eligible transactions with a known time and a counterparty matching the Bangladesh mobile number format. Multiple payments to the same number count separately.

| Report | Default rule | Excel output |
| --- | --- | --- |
| 19D · Busy minutes | At least 3 payments across either direction | `19D_busy_minutes_report.xlsx` |
| 19E · Outgoing bursts | At least 2 outgoing payments | `19E_outgoing_burst_report.xlsx` |

For example, two outgoing mobile payments at **10:14:08** and **10:14:57** qualify for 19E. If the next receipt arrives at **10:15:02**, the 10:14 minute still has only two events and falls below the 19D threshold. An incoming payment at **10:14:59** instead would qualify that minute for both reports.

## Quick start

1. Download [Nagad_Statement_Analysis.R](Nagad_Statement_Analysis.R) and open its folder in RStudio. Start a fresh session with **R 4.1 or later**.
2. Prepare a compatible Excel statement and a private output directory. Keep both outside the repository.
3. From the directory containing the script, run the following command and select the workbook and output folder when prompted.

```r
source("Nagad_Statement_Analysis.R", encoding = "UTF-8")
```

Section 00 installs missing packages from CRAN. It uses `readxl`, `dplyr` (1.0.0+), `tidyr`, `ggplot2` (3.4.0+), `lubridate`, `stringr`, `scales` and `openxlsx`. The importer also uses `cellranger`, a dependency of `readxl`.

### Input format

The script scans **A1:L40** for the following header in this order. Capitalisation, spaces and punctuation may vary.

| Columns | Headings |
| --- | --- |
| A–D | `SL`, `Txn Date`, `Txn Time`, `Txn ID` |
| E–H | `Txn Type`, `Txn With`, `Channel`, `Reference` |
| I–L | `Dr/Cr`, `Amount (BDT)`, `Balance (BDT)`, `Status` |

Keep identifiers as text to preserve leading zeros. If several worksheets match, set `sheet_name` in section 01. If the lines above the header do not identify a single wallet, set `subject_wallet` in your private copy. Confirm that it matches the account under review.

### Run selected sections

Run **00–04** first to import, validate and classify the ledger. Run section **08** before **17**, and **19D.1** before any other 19D block. Section **20** combines plots already generated in the session.

| Question | Sections | Setting to review |
| --- | --- | --- |
| How much entered and left the wallet by day or month? | 05–08, 17 | `similar_flow_tolerance` |
| Which counterparties and payment sizes recur? | 09–12, 15–16, 19, 19A–19B | `top_n`, `small_value_limit_bdt`, `minimum_repeat_records` |
| When does activity peak, and how does the balance change? | 13–14, 19C | `coverage_intervals`, `night_amounts` |
| How quickly does a debit follow a receipt? | 18 | `fast_window_minutes` defaults to 30 |
| Which minutes meet the mobile payment thresholds? | 19D, 19E | `min_per_minute` in 01 and `outgoing_min_per_minute` in 19E |

## Check the results

The script creates a `Nagad_outputs_…` folder in the selected directory or beside the workbook. It reads the original statement without modifying it.

1. **Reconcile the ledger.** Compare the in-memory `ledger` with `03_excluded_review.xlsx`. The current Excel writer skips the full ledger export. Eligible principal requires an approved, positive payment with a valid date, transaction ID and recognised credit or debit direction. The script separates commissions and fees, and flags ambiguous principal IDs and ID-linked reversals.
2. **Verify the burst.** In the 19E workbook, match a **Burst minutes** window number to **Transactions**. Check the source sheet and row, then compare event count with distinct mobile numbers.
3. **Preserve the analysis settings.** Retain `Run_Information.xlsx`, `R_session_information.txt` and the script revision. Record the source worksheet and thresholds separately, since the 19E export reuses `sheet_name` for its output tabs. Check `Plot_Error_Log.xlsx` if a chart is missing from `Nagad_class_graphs.pdf`.

## Interpretation and privacy

Section 18 pairs a receipt with the first strictly later outgoing payment within the time limit. Several receipts can point to the same debit. This timing relationship cannot show which funds paid for that debit.

Night-time averages assume continuous coverage between the first and last known timestamps unless you specify verified coverage. Check gaps before comparing periods. Treat unusual patterns as leads for review and corroborate them with independent evidence.

Use synthetic examples in public discussions. The in-memory ledger and detailed exports can contain wallet numbers, transaction identifiers and source filenames even when charts use coded labels.
