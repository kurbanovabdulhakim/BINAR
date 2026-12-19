# Project handoff

This repo holds the processed procurement reconciliation workbook, reproducible Python scripts, and the full chat history from the initial session so work can continue on another computer without starting over.

## Current state of `data/account.xlsx`

Original unmodified file: `data/account_backup_original.xlsx`.

Working file: `data/account.xlsx` with four sheets:

1. `Sheet1`: Internal records (1,167 product rows populated in column B `normalized_name`, 362 unique normalized names). Row 2 is a section header (`Дуня буня (315)`) and is left blank. Date range is 2026-01-08 to 2026-12-04. Total sum is 1,907,684,447.
2. `Sheet2`: Supplier order records in Uzbek/Latin with `[code]` prefixes (1,079 rows populated in column I `normalized_name`, 318 unique normalized names). Row 1080 is the summary row (`1078 ta qator`) and is left blank. Rounding rows (`Yaxlitlash`) are normalized as `Округление`. Date range is March through October 2026. Total sum is 1,058,692,841.
3. `Order_Match`: Order-by-order matching sheet (1,209 rows, 19 columns) covering all `Sheet2` orders and `Sheet1` rows in Mar-Oct 2026 (plus late-Feb and early-Nov buffer rows when matched).
4. `Reconciliation`: Product-level summary sheet (403 product rows, 28 columns) with live Excel formulas (`SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`), unit checks, average prices, date ranges, shared dates, `Sheet2` order numbers, and raw original names from both sheets.

## Key matching numbers

Product-level (`Reconciliation`):
- 277 common `normalized_name` categories
- `Sheet1` (Mar-Oct 2026) matched value: 1,083,069,266 / 1,106,776,875 (97.9%)
- `Sheet2` matched value: 1,052,343,645 / 1,058,692,841 (99.4%)
- Status counts: 134 Exact Match, 32 Close (<5%), 105 Review Diff, 121 matched items with exact shared dates

Order-level (`Order_Match`):
- 492 `Matched (Exact)`
- 78 `Matched (Date Shift)`
- 12 `Matched (Close)`
- 43 `Review Diff`
- 76 `S2 Rounding`
- 352 `S2 Only`
- 156 `S1 Only (M-O)`
- Total `Sheet2` accounted for: 1,058,692,841.28 (951,023,638.34 or 89.8% matched directly to `Sheet1`)
- Total `Sheet1` (Mar-Oct) accounted for: 1,106,776,874.78
- 6 grouped `Sheet2` order-lines matched to single `Sheet1` rows (example: in order `S00511`, two axes `Bolta Lit` + `Bolta EPA` total 100,000 on 2026-03-03 and match `Sheet1` row 946 `Топор` for 100,000 on 2026-03-05)

## Business rules confirmed during the session

1. `Sheet2` date is the order date. `Sheet1` date is the income date after delivery, usually 0 to 4 days later.
2. When multiple `Sheet2` rows in the same order share the same `normalized_name` (such as different colors, brands, or sizes), they are grouped into one line on `Order_Match` because the accountant often recorded them as a single row on `Sheet1`.
3. In several orders, `Sheet2` records `Delivery` and `Yaxlitlash` (rounding) as separate lines, while `Sheet1` folds them into another item's total (seen in `S00352` and `S00511`).
4. Cyrillic `х` and Latin `x` must only be unified as dimension separators between digits (`60х27` -> `60x27`). Replacing `х` globally breaks words like `химический`, `хомут`, `х/б`, and `двухкомпонентный`.

## How to rebuild `data/account.xlsx`

Requires Python with `openpyxl`:

```powershell
python scripts/run_all.py
```

The script reads `data/account_backup_original.xlsx` and runs `apply_normalization.py`, `update_reconciliation.py`, and `build_order_match.py` in sequence.

## Suggested next steps

- Review the 43 `Review Diff` lines on `Order_Match` to check where delivery or rounding was folded into a product total.
- Check the top `S2 Only` and `S1 Only (M-O)` items for any remaining synonym pairs worth adding to `scripts/apply_normalization.py`.
- Decide whether to split grouped categories like `Цемент` (M450 vs M500) or merge `Минвата рулон 19.2м²` with `Минвата 50мм`.
