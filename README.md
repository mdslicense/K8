# Trading Meeting Pack – Ladies Fashion (SOP K08)

Browser tool that turns one month of Ladies Fashion SKU × store data into the SOP K08 one-page trading meeting summary. Built from `PRD Trading Operations Platform (from SOP).md`.

## Run it

1. Double-click `index.html` (Chrome or Edge). Nothing to install; the data stays on this PC.
2. Drop the month's CSV or Excel file on the page.
3. Check the column mapping, period and category, then **Run analysis**.
4. Edit the drafted text on the summary (opening summary, 3 insights, Catatan per price band), then **Print / Save as PDF** and/or **Export Excel**.

The summary follows the **Template Ringkasan** from `K08_Konteks_Master_dan_Template.xlsx` (Rentang Harga | Penjualan | Kontribusi | Jumlah SKU | Slow Mover | Margin Rata-rata | Catatan), and every finding shows its source row and the SOP rule (BR-x) that produced it.

**Several months at once:** select or drop several files together (e.g. all four K08 workbooks). The tool sorts them by the month in the file name, re-runs every month with the current rules so the numbers are comparable, and shows a month-on-month page: summary per month, price-band share (chart + table with the change in share points), margin per band, sales per m² per store with how many months each store was below target and the current streak, and data issues per month. Each month's full one-page pack opens from there, and the comparison exports to Excel.

**Interface language:** pick **ID / EN / 中文** in the header (Bahasa Indonesia, English, Simplified Chinese); the choice is remembered in the browser. The one-page meeting summary and the Excel exports stay in Bahasa Indonesia, as SOP K08 requires.

CSV works offline. Excel import/export uses the SheetJS library, loaded from cdnjs when the page opens, so it needs internet access.

## Input

**K08 monthly workbooks** (e.g. `K08_S5_Data_Trading_Nov2026.xlsx`) load as-is: the SKU sheet *SKU Ladies Fashion* (one row per SKU, chain level) and the space sheet *Ruang* (store, floor area, store sales) are picked automatically, and the period is read from the file name. Space productivity then uses the Ruang sheet's store sales ÷ floor area.

Data cleaning applied before the rules:
- `TOTAL` / subtotal rows and blank rows are ignored (a TOTAL row is checked against the sum of SKU rows and reported).
- Exact duplicate rows, including ones that only differ in number format (`Rp 216.000` vs `216000`), are counted once; the extra row is listed as excluded.
- The same SKU appearing twice with different values is excluded entirely and listed for confirmation.
- Renamed headers (e.g. `Sold Qty` instead of `Qty Terjual`) and mixed label spellings are handled; price labels are never used.

Alternatively, one row per SKU × store for the month (store sales are then summed from the rows). Headers in English or Bahasa Indonesia are matched automatically (e.g. `Harga Jual`, `HPP`, `Qty Terjual`, `Penjualan`, `Stok Awal`, `Penerimaan`, `Umur Minggu`, `Clearance`, `Toko`, `Luas m2`). See `sample/sample_ladies_fashion_2026-11.csv`.

| Field | Required | Notes |
| --- | --- | --- |
| SKU | Yes | |
| Store | No | Blank = chain-level SKU data |
| Qty sold, Sales value, Selling price, Opening stock, Receipts | Yes | Rp as `150000`, `150.000` or `Rp150.000` |
| HPP (unit cost) | No | Without it, margin analysis is skipped |
| SKU age (weeks) or first receipt date | No | Without it, slow movers can't be assessed |
| Clearance status | No | `Status = Clearance`, or `Y` / `Ya` / `Yes` / `1` = Clearance |
| Floor area m² | No | Column in the data sheet, or a separate space sheet with store + area (+ store sales) |
| Period, Category | No | Used to filter to one month and to Ladies Fashion |
| System price label | No | Shown for reference only; never used for banding |

## Rules applied (default version v1)

- **Price band (BR-1):** from selling price; lower bound inclusive, upper exclusive. Labels as in the master data: `< Rp150rb`, `Rp150rb - <250rb`, `Rp250rb - <400rb`, `>= Rp400rb`.
- **Sell-through (BR-2):** qty sold ÷ (opening stock + receipts), per row for validation, per SKU across stores for slow movers.
- **Invalid data (BR-4):** rows with sell-through above 100% are removed from every analysis and listed under Data issues. Rows with opening stock + receipts = 0 are treated the same way.
- **Slow mover (BR-3):** sell-through below 20% and age above 8 weeks; 8 weeks or less = "new, not assessed".
- **Margin (BR-5/6):** (selling price − HPP) ÷ selling price. Non-Clearance below 0% is reported; Clearance only below −10%.
- **Space (BR-7):** store sales ÷ floor area vs Rp2.600.000 per m² per month; stores below are listed with gap/m² and the total sales shortfall.

Thresholds can be changed on the **Rules** tab; every change is saved as a new dated version with a reason, and each pack records the version used.

## Decisions on the PRD's open questions (to confirm with the business)

| Question | Current default |
| --- | --- |
| Which price sets the band | Harga Jual field (qty-weighted if it differs across stores); switchable to realised price (sales ÷ qty) on the Rules tab |
| How SKU age is measured | Age column if present; otherwise weeks from first receipt date to the "age as of" date (default: last day of the period) |
| Opening stock + receipts = 0 | Excluded and listed as a data issue |
| Clearance below −10% | Reported like any other negative margin exception |
| Space target per store monthly or rolling | Per store, per month |

## Limitations (v1)

- Rules, column mappings and the audit log are kept in this browser's local storage. Export rules as JSON to share them; another PC or a cleared browser starts from the SOP defaults.
- No real access control for HPP/margin: it's a local file. Use **Hide HPP & margin** before printing or exporting a version for wider sharing.

## Tests

Open `tests.html` in the browser: 108 checks, including the Template Ringkasan columns, opening summary, source rows, month-on-month comparison, covering band boundaries, sell-through edge cases, slow-mover and margin thresholds, space target boundary, parsing, K08 header mapping, duplicates, TOTAL rows, and a hand-calculated reference month.

The four K08 workbooks (Aug–Nov 2026) were also cross-checked against an independent recalculation from the raw cells: band totals, exclusions, slow movers, margin exceptions and stores below target all match exactly.
