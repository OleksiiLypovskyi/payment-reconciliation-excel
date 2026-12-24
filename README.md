# Payment Reconciliation & Exception Tracker (Excel)

Automated payment reconciliation workbook built in **Microsoft Excel** to match internal ledger invoices against bank statement transactions, handle split payments and bank fees, and isolate exceptions for review.

![Dashboard](05_Dashboard.png)

## Key Features
- **Normalized Key Matching (`Clean_Key` / `Clean_Ref`):** Extracts and standardizes invoice IDs from raw bank references so inconsistent text formats still match accurately.
- **Split-Payment Aggregation:** Automatically sums multiple bank tranches tied to the same invoice (e.g., `FV-2026-004` / `Delta Studio` with `Tx_Count = 2` and total `600.00`).
- **Fee vs. Short-Payment Separation:** Tracks `Bank_Received`, `Bank_Fees`, and `Gross_Settled` (`Bank_Received + Bank_Fees`) separately so bank charges are not mistaken for customer underpayments.
- **Dynamic Exception Queue (`04_Exceptions_Queue`):** Automatically pulls all non-matched records (`FILTER`) into a review queue with a data-validation dropdown (`Resolution_Status`: *Open*, *In Review*, *Resolved*).
- **Excel-Native Formulas:** Migrated from Google Sheets to stable Excel 365 formulas (`BYROW`, `LAMBDA`, `SUMIFS`, `COUNTIF`, `FILTER`) with explicit range anchoring.

## Workbook Structure
1. **`01_Internal_Ledger`** — Source list of issued invoices (`Invoice_No`, customer, due date, expected amount, `Clean_Key`).
2. **`02_Bank_Statement`** — Imported bank transactions with amounts, currencies, dates, and extracted `Clean_Ref`.
3. **`03_Reconciliation`** — Core reconciliation engine calculating `Bank_Received`, `Bank_Fees`, `Tx_Count`, `Gross_Settled`, net variance, and match status.
4. **`04_Exceptions_Queue`** — Filtered view of unmatched, partially paid, or overpaid items requiring manual follow-up.
5. **`05_Dashboard`** — Summary KPIs and reconciliation overview.

## Edge Cases Handled
- **Split payments:** Multiple bank transactions referencing the same invoice ID are aggregated into a single reconciled row.
- **Bank fees:** Cases where `Bank_Received < Expected_Amount` but `Gross_Settled = Expected_Amount` (e.g., `FV-2026-003` / `Gamma Logistics`, `FV-2026-017` / `Vah Transport`) are flagged separately as fee-adjusted matches.
- **Unmatched bank transactions:** Payments with no matching invoice in `01_Internal_Ledger` are isolated for investigation.

## Technical Notes
- **File format:** `.xlsx` (Microsoft Excel 365 / 2021+ recommended for dynamic array formulas like `FILTER` and `BYROW`).
- **Locale:** Built using `;` as the formula argument separator (automatically converted by Excel when opened in other regional settings).
