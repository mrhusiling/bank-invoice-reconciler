[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# 银行流水与供应商发票自动对账工具

[![CI](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/bank-invoice-reconciler/actions/workflows/ci.yml)
[![Portfolio](https://img.shields.io/badge/作品集官网-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)

> **自动将银行导出流水 CSV 与供应商发票表按参考单号或“交易方 + ±3 天到账窗口”精准对账，一键输出 3 页签彩色稽核 Excel（`Matched` / `Amount Mismatch` / `Unmatched`）。**

---

## 执行过程演示与成品预览

![Live Execution Demo](assets/demo.gif)

### 对账前后对比（银行流水与发票表 → 3 页签成品对账簿）

![Before and After Preview](assets/preview.png)

> **隐私脱敏说明**：账号（`****48**`）、流水号（`TXN-90**`）及供应商名称均使用 `**` 脱敏，真实财务数据绝不公开。

---

## 适用客户与业务痛点

| 客户角色 | 人工痛点 | 自动化收益 |
| :--- | :--- | :--- |
| **会计师与财务记账** | 月底花 4~8 小时把有 1~3 天入账延迟的银行流水与发票逐笔勾对 | 同时支持发票号精确匹配与“对方名称 + ±3 天容差”智能匹配 |
| **企业主与财务总监** | 几百行流水里漏掉银行手续费或少付 `$15.00` 的差额款项 | 在 `Amount Mismatch` 页签直接算出每笔差额 `Delta ($)` |
| **应付账款团队（AP）** | 分不清哪些是未付发票、哪些是没有对应发票的平台扣费 | 在 `Unmatched` 页签自动归类并给出清晰 `Audit Note` 说明 |

---

## 核心功能与流程图

```mermaid
flowchart LR
    A["银行流水 CSV"] --> C["单号与 ±3天容差匹配引擎"]
    B["供应商发票 CSV"] --> C
    C --> D{"是否匹配?"}
    D -- "未匹配" --> E["Sheet 3: Unmatched（未付/无发票）"]
    D -- "匹配且金额一致" --> F["Sheet 1: Matched"]
    D -- "匹配但金额有差额" --> G["Sheet 2: Amount Mismatch"]
    E & F & G --> H["3 页签成品 .xlsx + reconciliation_summary.json"]
```

- **双阶段匹配策略**：优先匹配明确 `invoice_ref`，若银行备注缺失单号则自动按交易方 + `±3 天` 窗口匹配。
- **三色页签成品 Excel**：绿标 `Matched`、橙标 `Amount Mismatch`、红标 `Unmatched`，冻结表头并格式化 `$#,##0.00`。
- **结构化 JSON 摘要**：同步生成 `reconciliation_summary.json` 供上游系统直接读取统计结果。

---

## 核心代码片段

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

## 快速运行与单元测试

```bash
pip install -r requirements.txt
python reconcile.py
python -m unittest discover -s tests -v
```

---

## 免费用 20 行脱敏账单试对账

通过 [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) 发送 20 行脱敏银行流水与发票表，即可免费体验 **3 页签 Excel 对账报告**。
