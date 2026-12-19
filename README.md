# Bank Statement & Invoice Reconciler

[![CI](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml)

**Author:** Raymond Hu ([github.com/mrhusiling](https://github.com/mrhusiling)) | **Portfolio:** [mrhusiling.github.io](https://mrhusiling.github.io)

Automated Python bookkeeping reconciler that matches bank clearing CSV exports against vendor invoices by reference ID or counterparty + date tolerance (`±3 days`), producing a 3-sheet styled Excel workbook (`Matched`, `Amount Mismatch`, `Unmatched`) and a JSON audit summary.

> Note: Sample account numbers (`****48**`), transaction IDs, and counterparties are masked with `**` for NDA-grade privacy demonstration.

## Quick Start

```bash
pip install -r requirements.txt
python reconcile.py
python -m unittest discover -s tests -v
```
