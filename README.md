[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# Bank Statement & Invoice Reconciler

[![CI](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml)
[![Portfolio](https://img.shields.io/badge/Portfolio-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

> **Automatically reconcile bank clearing CSV exports against vendor invoices by reference ID or counterparty + `±3 day` clearing window—exporting a color-coded 3-tab Excel audit workbook (`Matched`, `Amount Mismatch`, `Unmatched`).**

---

## Live Execution & Deliverable Preview

![Live Execution Demo](assets/demo.gif)

### Before (Separate Bank & Invoice CSVs) → After (3-Tab Audit Workbook)

![Before and After Preview](assets/preview.png)

> **NDA Privacy Notice:** Account numbers (`****48**`), transaction IDs (`TXN-90**`), and vendor names are masked with `**`. Real client financial records are never exposed.

---

## Who Needs This & Client Pain Points

| Client Profile | Manual Bottleneck | Automated Outcome |
| :--- | :--- | :--- |
| **Bookkeepers & CPAs** | Spending 4–8 hours at month-end matching bank clearing dates (`+1–3 days` lag) against invoice dates | Matches both exact invoice refs and counterparty + `±3 day` date tolerance automatically |
| **Founders & Controllers** | Missing short-payments (`-$15.00` bank fee/deduction) buried inside 500+ rows | Isolates every penny discrepancy inside the `Amount Mismatch` tab with exact `Delta ($)` |
| **Accounts Payable Teams** | Losing track of unpaid vendor invoices vs unbilled merchant fees | Separates both sides cleanly inside the `Unmatched` tab with `Audit Note` explanations |

---

## Features & Pipeline Architecture

```mermaid
flowchart LR
    A["Bank Statement CSV"] --> C["Reference & ±3d Date Matcher"]
    B["Vendor Invoices CSV"] --> C
    C --> D{"Match Found?"}
    D -- "No" --> E["Tab 3: Unmatched (Unpaid / No Invoice)"]
    D -- "Yes & Exact $" --> F["Tab 1: Matched"]
    D -- "Yes & Delta != 0" --> G["Tab 2: Amount Mismatch"]
    E & F & G --> H["3-Tab Styled .xlsx + reconciliation_summary.json"]
```

- **Two-Stage Matching:** Matches by explicit `invoice_ref` first, falling back to normalized counterparty name + configurable `±3 day` clearing window.
- **3-Tab Color-Coded Excel Workbook:** Green `Matched`, Amber `Amount Mismatch`, Red `Unmatched`—all with frozen headers and `$#,##0.00` formatting.
- **Machine-Readable Audit JSON:** Exports `reconciliation_summary.json` with counts and line-level details.

---

## Core Code Highlights

```python
def reconcile(bank_rows: list[dict], invoice_rows: list[dict], max_day_diff: int = 3) -> dict[str, list[dict]]:
    matched, mismatches, unmatched, used_invoices = [], [], [], set()

    for b in bank_rows:
        b_amt = round(float(b["amount_usd"]), 2)
        b_party, b_ref = b["counterparty"].strip().lower(), b.get("invoice_ref", "").strip()

        candidate_idx = None
        for idx, inv in enumerate(invoice_rows):
            if idx in used_invoices:
                continue
            if b_ref and inv["invoice_id"].strip() == b_ref:
                candidate_idx = idx
                break
            if inv["vendor"].strip().lower() == b_party and days_apart(b["date"], inv["date"]) <= max_day_diff:
                candidate_idx = idx
                break

        if candidate_idx is None:
            unmatched.append({"source": "Bank Statement", "ref": b["txn_id"], "party": b["counterparty"], "date": b["date"], "bank_usd": b_amt, "invoice_usd": None, "note": "No matching invoice"})
            continue

        used_invoices.add(candidate_idx)
        inv = invoice_rows[candidate_idx]
        diff = round(b_amt - round(float(inv["amount_usd"]), 2), 2)
        if abs(diff) < 0.01:
            matched.append({"txn_id": b["txn_id"], "invoice_id": inv["invoice_id"], "party": inv["vendor"], "bank_date": b["date"], "invoice_date": inv["date"], "amount_usd": b_amt})
        else:
            mismatches.append({"txn_id": b["txn_id"], "invoice_id": inv["invoice_id"], "party": inv["vendor"], "bank_usd": b_amt, "invoice_usd": round(float(inv["amount_usd"]), 2), "delta_usd": diff})
    return {"matched": matched, "mismatches": mismatches, "unmatched": unmatched}
```

---

## Quick Start & Automated Tests

```bash
pip install -r requirements.txt
python reconcile.py
python -m unittest discover -s tests -v
```

---

## Test With 20 Masked Rows From Your Ledger

Send 20 anonymized rows of your bank CSV and invoice table via [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) for a **free sample 3-tab Excel reconciliation report**.
