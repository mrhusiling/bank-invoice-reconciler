"""Reconcile bank statement CSV rows against vendor invoices into a 3-tab styled Excel workbook."""

from __future__ import annotations

import argparse
import csv
import json
from datetime import date
from pathlib import Path


def load_csv(path: Path) -> list[dict]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def days_apart(d1: str, d2: str) -> int:
    return abs((date.fromisoformat(d1) - date.fromisoformat(d2)).days)


def reconcile(bank_rows: list[dict], invoice_rows: list[dict], max_day_diff: int = 3) -> dict[str, list[dict]]:
    matched: list[dict] = []
    mismatches: list[dict] = []
    unmatched: list[dict] = []
    used_invoices: set[int] = set()

    for b in bank_rows:
        b_amt = round(float(b["amount_usd"]), 2)
        b_party = b["counterparty"].strip().lower()
        b_ref = b.get("invoice_ref", "").strip()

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
        inv_amt = round(float(inv["amount_usd"]), 2)
        diff = round(b_amt - inv_amt, 2)

        if abs(diff) < 0.01:
            matched.append({"txn_id": b["txn_id"], "invoice_id": inv["invoice_id"], "party": inv["vendor"], "bank_date": b["date"], "invoice_date": inv["date"], "amount_usd": b_amt})
        else:
            mismatches.append({"txn_id": b["txn_id"], "invoice_id": inv["invoice_id"], "party": inv["vendor"], "bank_usd": b_amt, "invoice_usd": inv_amt, "delta_usd": diff})

    for idx, inv in enumerate(invoice_rows):
        if idx not in used_invoices:
            unmatched.append({"source": "Vendor Invoice", "ref": inv["invoice_id"], "party": inv["vendor"], "date": inv["date"], "bank_usd": None, "invoice_usd": round(float(inv["amount_usd"]), 2), "note": "Unpaid / Missing bank clearing"})

    return {"matched": matched, "mismatches": mismatches, "unmatched": unmatched}


def export_reconciliation(result: dict[str, list[dict]], out_xlsx: Path, out_json: Path) -> None:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    hdr_font = Font(bold=True, color="FFFFFF")

    ws_m = wb.active
    ws_m.title = "Matched"
    ws_m.append(["Bank TXN", "Invoice ID", "Counterparty", "Bank Date", "Invoice Date", "Amount (USD)"])
    for c in ws_m[1]:
        c.fill = PatternFill("solid", fgColor="059669")
        c.font = hdr_font
    for r in result["matched"]:
        ws_m.append([r["txn_id"], r["invoice_id"], r["party"], r["bank_date"], r["invoice_date"], r["amount_usd"]])
        ws_m.cell(row=ws_m.max_row, column=6).number_format = "$#,##0.00"

    ws_mm = wb.create_sheet("Amount Mismatch")
    ws_mm.append(["Bank TXN", "Invoice ID", "Counterparty", "Bank (USD)", "Invoice (USD)", "Delta (USD)"])
    for c in ws_mm[1]:
        c.fill = PatternFill("solid", fgColor="D97706")
        c.font = hdr_font
    for r in result["mismatches"]:
        ws_mm.append([r["txn_id"], r["invoice_id"], r["party"], r["bank_usd"], r["invoice_usd"], r["delta_usd"]])
        for col_i in (4, 5, 6):
            ws_mm.cell(row=ws_mm.max_row, column=col_i).number_format = "$#,##0.00"

    ws_u = wb.create_sheet("Unmatched")
    ws_u.append(["Source", "Ref ID", "Counterparty", "Date", "Bank (USD)", "Invoice (USD)", "Audit Note"])
    for c in ws_u[1]:
        c.fill = PatternFill("solid", fgColor="991B1B")
        c.font = hdr_font
    for r in result["unmatched"]:
        ws_u.append([r["source"], r["ref"], r["party"], r["date"], r["bank_usd"], r["invoice_usd"], r["note"]])
        for col_i in (5, 6):
            if ws_u.cell(row=ws_u.max_row, column=col_i).value is not None:
                ws_u.cell(row=ws_u.max_row, column=col_i).number_format = "$#,##0.00"

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 4, 42)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)
    summary = {k: len(v) for k, v in result.items()}
    out_json.write_text(json.dumps({"counts": summary, **result}, indent=2), encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser(description="Reconcile bank statement CSV against vendor invoices.")
    ap.add_argument("--bank", type=Path, default=Path("sample_data/bank_statement.csv"))
    ap.add_argument("--invoices", type=Path, default=Path("sample_data/vendor_invoices.csv"))
    ap.add_argument("--xlsx", type=Path, default=Path("sample_data/reconciliation_report.xlsx"))
    ap.add_argument("--json", type=Path, default=Path("sample_data/reconciliation_summary.json"))
    args = ap.parse_args()

    res = reconcile(load_csv(args.bank), load_csv(args.invoices))
    export_reconciliation(res, args.xlsx, args.json)
    print(f"[DONE] Matched={len(res['matched'])}, Mismatch={len(res['mismatches'])}, Unmatched={len(res['unmatched'])} -> {args.xlsx}")


if __name__ == "__main__":
    main()
