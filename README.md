# Invoice & Payment Reconciliation Tracker

Excel tracker for a **point-of-sale (PoS) partner program**. It matches channel-partner invoices against the **price list**, the partners' **reported PoS sales** and **payments received**, flags every exception, tracks each one to resolution, and decides which invoices can be settled. A formula-driven **weekly status summary** gives stakeholders the current position at a glance.

> **Data:** sample data generated for this project, with fictional partners and products, for Jul–Sep 2026 program periods. Exceptions were deliberately included so every check can be tested.

## What's in this repo

| File | What it is |
|---|---|
| `Invoice_Payment_Reconciliation_Tracker.xlsx` | The tracker (10 sheets, about 2,300 formulas) |

## Workbook walkthrough

| Sheet | Purpose |
|---|---|
| **Summary** | Overview, exceptions by type, settlement position, position by partner, and 2 charts |
| **Reconciliation** | One row per invoice with 18 formula columns: lookups, checks, payment status, settlement action. Exception rows are highlighted in red |
| **Exception_Log** | One row per exception, with likely cause, owner and status (dropdowns), date raised and resolution notes |
| **Status_Update** | Weekly status text built from formulas, ready to paste into a stakeholder email |
| **Invoices / Payments / Sales_Reported / Price_List** | Input sheets (blue tabs). Paste new data here |
| **Settings** | As-of date, payment terms, price tolerance |

## Reconciliation checks

| Check | How it works | Excel functions |
|---|---|---|
| Unknown SKU | SKU not found in the price list | INDEX/MATCH, IFERROR |
| Price mismatch | Billed unit price ≠ list price (beyond tolerance) | INDEX/MATCH, ABS |
| Possible duplicate | More than one invoice for the same partner, SKU and period | COUNTIFS |
| Qty exceeds reported sales | Total units billed > units the partner reported selling | SUMIFS |
| Missing documentation | Supporting PoS report not attached | IF, data validation |
| Overpayment | Payments received > invoice amount | SUMIF |
| Overdue | Balance still open after the due date | Date arithmetic, MAX |

**Settlement rule:** an invoice with any pricing, duplicate, quantity or documentation exception goes on **Hold**. Clean unpaid invoices are **Released for payment**, fully paid clean invoices are **Settled**, and overpaid invoices are marked for **Recovery**.

## Results on the sample data (as of 15-Oct-2026)

- **127 invoices** worth **1,406,650.50** reconciled against **97 payments** and **144 partner sales records**.
- **38 exceptions** found on **30 invoices (23.6%)**: 11 quantity-over-sales, 8 overdue, 6 price mismatches, 6 possible duplicates, 5 missing documents, 1 unknown SKU and 1 overpayment.
- **92,155.50** in outstanding balances put **on hold** until the exceptions are resolved. **256,394.75** is clean and released for payment.
- The settlement position reconciles to total invoiced, with a built-in check.

## How to use

1. Paste new data into the input sheets, keeping the same columns.
2. Update the **As-of date** in Settings. Use `=TODAY()` for live tracking.
3. Review the red rows on **Reconciliation**, then record follow-up in **Exception_Log**.
4. Check **Summary**, then copy the **Status_Update** text into the weekly stakeholder email.

## Skills demonstrated

Invoice processing · reconciliation of sales, pricing and payments · exception management and root-cause analysis · settlement decisions · Excel (INDEX/MATCH, SUMIFS, COUNTIFS, IFERROR, data validation, conditional formatting, tables, charts) · stakeholder reporting
