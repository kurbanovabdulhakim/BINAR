# Project handoff

This repo holds the processed procurement reconciliation workbook, reproducible Python scripts, and the full chat history so work can continue on another computer without starting over.

## Current state of `data/account.xlsx` (Updated 2026-12-21)

Original unmodified file: `data/account_backup_original.xlsx` (untouched).

Working file: `data/account.xlsx` — updated with **all 1,392 supplier rows** from `DUNYABUNYA_Buyurtmalar_2026.xlsx` (`Tovarlar` sheet, covering 11 PDFs / 362 pages, including the 3 newly added Oct/Nov/Dec 2026 PDFs: `105255.012.pdf`, `105352.271.pdf`, `105636.904.pdf`).

Four sheets:

1. `Sheet1`: Internal records (1,167 product rows populated in column B `normalized_name`; row 2 `Дуня буня (315)` left blank). Date range: **2026-01-08 to 2026-12-04**. Total sum (All Time): **1,907,684,446.72**. Core period (Mar–Dec 2026): **1,621,480,737.97**.
2. `Sheet2`: Supplier order records (`A1:W1394`, **1,392 rows** populated in column I `normalized_name`, **0 unmapped**; `JAMI` summary row at row 1394). Added **+314 new rows (+707,633,172.75)** for `2026-10-24` – `2026-12-14` and mapped **53 new unique raw `Tovar nomi` values** to canonical names. Date range: **2026-03-03 to 2026-12-14**. Total sum: **1,766,326,014.03**.
3. `Order_Match`: Order-by-order matching sheet (`A1:T1459`, **1,457 data lines**, **20 columns**) covering Mar–Dec 2026 (buffer from 2026-02-25). Pass 2 exact-amount date-shift window widened to `-5..+25` days. Added column **`T` (`Audit Note`)** automatically annotating `Review Diff` lines where the difference matches an unmatched `Доставка`, `Yaxlitlash` rounding, or supplier % discount (`26 / 50` flagged).
4. `Reconciliation`: Product-level summary sheet (`A1:AB411`, **409 product rows**, 28 columns) with live Excel formulas (`SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`) updated to `Sheet1!$2:$2169`, `Sheet2!$2:$1393`, and the **Mar–Dec 2026** window (`>=2026-03-01`, `<=2026-12-31`). All formula cached values are precomputed.

## Key matching numbers (2026-12-21, Mar–Dec 2026)

Product-level (`Reconciliation`):
- **409** unique `normalized_name` categories (**299** common, **47** `S2 Only`, **18** `S1 Only (M-D)`, **49** `Outside Mar-Dec`)
- Status counts: **148** `Exact Match`, **37** `Close (<5%)`, **110** `Review Diff`
- `Sheet1` (Mar–Dec 2026) matched value: **1,617,662,558.47 / 1,621,480,737.97 (99.8%)**
- `Sheet2` matched value: **1,716,561,797.54 / 1,766,326,014.03 (97.2%)**

Order-level (`Order_Match`):
- **703** `Matched (Exact)` (`S2 = 1,019,625,802.93`, `S1 = 1,019,608,300.32`)
- **80** `Matched (Date Shift)` (`S2 = 72,674,860.80`, `S1 = 72,677,045.79`)
- **12** `Matched (Close)` (`S2 = 129,763,041.60`, `S1 = 131,844,596.35`)
- **50** `Review Diff` (`S2 = 236,040,740.72`, `S1 = 221,763,917.67`; **26** auto-annotated in `Audit Note`)
- **86** `S2 Rounding` (`-499,545.40`)
- **431** `S2 Only` (`308,721,113.38`)
- **95** `S1 Only (M-D)` (`175,586,877.85`)
- Total `Sheet2` accounted for: **1,766,326,014.03** (**1,458,104,446.05** or **82.6%** matched directly to `Sheet1`)
- Total `Sheet1` (Mar–Dec) accounted for: **1,621,480,737.97**
- **9** grouped `Sheet2` order-lines matched to single `Sheet1` rows

## Key audit findings (2026-12-21)

1. **Multi-order nails consolidated in `Sheet1`**:
   - `Гвоздь 100мм`: `S111143` (2,300 kg / 22,540,000) + `S112005` (2,000 kg / 19,600,000) + `S112281` (840 kg / 8,232,000) = **5,140 kg / 50,372,000.00**, recorded as 1 row in `Sheet1` row 58 on `2026-11-20` (exact 0.00 diff).
   - `Гвоздь 70мм`: `S111143` (700 kg / 6,860,000) + `S112005` (500 kg / 4,900,000) + `S112281` (2,160 kg / 21,168,000) = **3,360 kg / 32,928,000.00**, recorded as 1 row in `Sheet1` row 59 on `2026-11-20` (exact 0.00 diff).
2. **Return + replacement on `Фанера ламинированная 18мм`**:
   - `S112153` (`2026-11-16`, `188 шт`, `75,200,000`) minus return `S114397` (`2026-11-21`, `-48 шт`, `-19,200,000`) matches `Sheet1` net `140 шт` (`56,000,000` on `2026-11-17`). Replacement order `S114398` (`2026-11-21`, `+48 шт`, `+19,200,000`) is not yet in `Sheet1`.
3. **Late Nov / Dec orders pending in `Sheet1`** (`Sheet1` ends `2026-12-04`, `Sheet2` ends `2026-12-14`):
   - `S118814` (`2026-11-30`: дренажная мембрана `12.77M`, геотекстиль `6.19M`, праймер `5.16M`)
   - `S120254` (`2026-12-04`: огнестойкий ГКЛ `12.78M`, влагостойкий ГКЛ `9.69M`)
   - `S122494` (`2026-12-09`: праймер `3.01M`, фольгаизол `3.18M`, доставка `0.30M`)
   - `S124578` (`2026-12-14`: гидроизол 3мм `2.15M`)
4. **Prior March–October `Review Diff` patterns**:
   - 16 lines match unmatched `Доставка` folded into product totals (**4,667,368** UZS total).
   - 4 lines match `Yaxlitlash` rounding (`S00511`, `S13986`, `S25229`, `S55958`).
   - 4 lines in `S11524` (`2026-04-07`) reflect 15%–18% supplier discounts booked net in `Sheet1`.
   - Prior missed pairs: `S39651` (`Шпаклевка внутренняя 01` / `Rotband 50 Rotgyps` exact matches missing code/brand in `Sheet1`), `S12712`+`S13575` (`Дюбель-гвоздь 6x40мм` = `2,400,000`), `S05452` (`80x50мм` vs `30x40мм` `2,240,000`), `S00511` (`влаг. 12.5мм` vs `потол. 9.5мм` `5.5M`), `S100588` (`OSB 9мм` `100 шт` vs `50 шт`).

## Business rules confirmed

1. `Sheet2` date is the order date. `Sheet1` date is the income date after delivery, usually 0 to 4 days later.
2. When multiple `Sheet2` rows in the same order share the same `normalized_name`, they are grouped into one line on `Order_Match`.
3. In several orders, `Sheet2` records `Delivery` and `Yaxlitlash` as separate lines while `Sheet1` folds them into another item's total.
4. Cyrillic `х` and Latin `x` are only unified as dimension separators between digits (`60х27` -> `60x27`).

## Important note about scripts (`scripts/*.py`)

The 2026-12-21 rebuild of `data/account.xlsx` was executed via C#/.NET (PowerShell 5.1) because Python was not installed on that workstation. The Python scripts in `scripts/` still reflect the original Mar–Oct 2026 baseline (`account_backup_original.xlsx`, 1,078 `Sheet2` rows) — **do not run `python scripts/run_all.py` over `data/account.xlsx` until `scripts/` are updated** with the 1,392-row `Sheet2` input, the 53 new raw name mappings, the `Mar–Dec 2026` window, Pass 2 `-5..+25` days, and the `Audit Note` column `T`.

## Suggested next steps

- Confirm whether `S114398` (`19.2M`) and late Nov/Dec orders (`S118814`, `S120254`, `S122494`, `S124578`) should be entered into Odoo (`Sheet1`).
- Add optional multi-order (`N orders -> 1 Sheet1 row`) matching pass to catch `Гвоздь 100мм`/`70мм` (Nov 14–20) and `Дюбель-гвоздь 6x40мм` (`S12712`+`S13575`).
- Update `scripts/apply_normalization.py`, `scripts/update_reconciliation.py`, and `scripts/build_order_match.py` on a machine with Python to mirror the 2026-12-21 workbook logic.
- Review the remaining `Review Diff` lines without an automatic `Audit Note` (`24 / 50`).

## Executive management report (`data/account_Total_Report.xlsx`, Updated 2026-12-21)

Created/updated `data/account_Total_Report.xlsx` (`711,367` bytes; also saved at `c:\GitHub\DOC_binar\account_Total_Report.xlsx` and Desktop) alongside `data/account.xlsx` (`Order_Match`: **1,408 data lines**). Added two verified matching passes (**0 false positives**):
- **`Matched (Multi-Order)` (`N-to-1`)**: **29 lines** (10 exact `0.00` groups consolidating multiple `Sheet2` orders into 1 `Sheet1` row, **`98,786,200.00`**, incl. `Гвоздь 100мм` `50.37M`, `Гвоздь 70мм` `32.93M`, `Фанера OSB 9мм` `7.40M`, `Akfix` `2.88M`, `Дюбель 6x40` `2.40M`, `Грунтовка` `1.04M`, `Профиль J 60x27` `0.97M`, `Гвоздь 150мм` `0.20M`, `Коронка 70мм` `0.18M`, `Саморез 30мм` `0.12M`).
- **`Matched (Alt Name)` (`1-to-1`)**: **36 verified cross-name pairs** (`18,979,012.20` vs `18,979,068.00`).
- Updated `Order_Match` direct match rate: **1,575,869,658.25 / 1,766,326,014.03 (89.2%)** (`S2 Only`: `366` lines / `190.96M`; `S1 Only (M-D)`: `46` lines / `57.82M`).
- Updated `Total` sheet: all `Sheet1` formula ranges strictly bounded to **`$3:$1169`** (excluding subtotal row `1170`), control checks **`0.00 / 0.00 / 0.00`**. `341` docs: **`164`** Совпало, **`31`** сдвиг/близко/вкл. доставку, **`82`** Частично / разница, **`44`** Нет в бухг., **`20`** Возврат / Взаимозачёт. Top-10 unassigned `Sheet1` block covers **`48,075,817.85` (83.1% of `57.82M`)**.
