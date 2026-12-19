[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

<div dir="rtl">

# أداة مطابقة كشف الحساب البنكي مع فواتير الموردين

</div>

[![CI](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml)
[![Portfolio](https://img.shields.io/badge/Portfolio-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)

<div dir="rtl">

> **طابق كشوف الحسابات البنكية (CSV) مع فواتير الموردين تلقائياً حسب رقم الفاتورة أو اسم المورد ضمن نطاق زمني `±3 أيام`، مع تصدير تقرير Excel منسق من 3 أوراق عمل (`Matched`, `Amount Mismatch`, `Unmatched`).**

---

## عرض التنفيذ الحي ومعاينة النتائج

</div>

![Live Execution Demo](assets/demo.gif)

<div dir="rtl">

### قبل المعالجة (كشف بنكي وفواتير متفرقة) ← بعد المعالجة (تقرير تدقيق من 3 أوراق)

</div>

![Before and After Preview](assets/preview.png)

<div dir="rtl">

> **ملاحظة الخصوصية:** تم إخفاء أرقام الحسابات (`****48**`) وأرقام المعاملات وأسماء الشركات بالرمز `**` التزاماً بمعايير سرية البيانات المالية.

---

## لمن هذا الحل وما المشكلات التي يعالجها؟

| الفئة المستهدفة | المشكلة اليدوية | النتيجة المؤتمتة |
| :--- | :--- | :--- |
| **المحاسبون ومكاتب التدقيق** | قضاء 4–8 ساعات نهاية الشهر في مطابقة تواريخ المقاصة البنكية مع الفواتير | مطابقة تلقائية برقم المرجع أو اسم الجهة مع سماحية `±3 أيام` |
| **المؤسسون والمديرون الماليون** | ضياع فروقات المبالغ الصغيرة أو الرسوم البنكية وسط مئات الصفوف | عزل كل فرق مالي في ورقة `Amount Mismatch` مع عمود `Delta ($)` |
| **فرق المدفوعات (AP)** | صعوبة فصل الفواتير غير المدفوعة عن الرسوم البنكية دون فاتورة | تجميع الحالتين بوضوح في ورقة `Unmatched` مع ملاحظات التدقيق |

---

## المزايا ومخطط سير العمل

</div>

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

<div dir="rtl">

- **مطابقة على مرحلتين:** المطابقة برقم الفاتورة أولاً ثم بالاسم ونطاق `±3 أيام`.
- **ملف Excel من 3 أوراق ملونة:** أخضر للمطابق، كهرماني لفروقات المبالغ، أحمر لغير المطابق.
- **ملخص JSON:** تصدير `reconciliation_summary.json` لسهولة الدمج مع الأنظمة المحاسبية.

---

## مقتطف من الكود الأساسي

</div>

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

<div dir="rtl">

---

## التشغيل السريع والاختبارات

</div>

```bash
pip install -r requirements.txt
python reconcile.py
python -m unittest discover -s tests -v
```

<div dir="rtl">

---

## جرّب مطابقة 20 صفاً من بياناتك مجاناً

أرسل 20 صفاً مخفي الهوية من كشفك البنكي وفواتيرك عبر [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) لتحصل على **تقرير مطابقة تجريبي مجاني**.

</div>
