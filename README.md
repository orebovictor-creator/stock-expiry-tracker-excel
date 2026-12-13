# Stock and expiry tracker (Excel)

![Dashboard](docs/dashboard.png)

A one-page Excel dashboard that shows a shop owner where the stock money is stuck, what will go out of date before it sells, and what to order today.

**The data is made up.** It is a made-up convenience-store chain with four branches and 52 products, built so the method can be checked. No real company or customer is used.

## The problem it solves

Shops tie up cash in slow stock, lose money on goods that expire, and still run out of fast sellers. The owner usually finds out by walking the shelves. This workbook finds it from three simple lists: products, batches on hand (with expiry dates) and 90 days of sales.

## What you see

- Six numbers at the top: stock value, expired stock to write off now, stock that will expire unsold, slow and dead stock, share of stock still working, lines to reorder now.
- A plain sentence under them that names the branch with the biggest problem.
- Two charts: where the stock money sits by branch, and stock not working by product category.
- Top 10 "act now" lines (money at risk) and top 10 "reorder now" lines (sales at risk each day).
- A branch filter and four yellow settings (stock date, what counts as slow, safety days, review days). Everything follows them.

## Results on the made-up data (default settings)

| Measure | Value |
|---|---|
| Stock value | KES 1,690,886 |
| Expired, write off now | KES 26,306 |
| Will expire unsold | KES 188,050 |
| Slow and dead stock | KES 382,945 |
| Share of stock working | 64.7% |
| Lines to reorder now | 33 |

The planted stories the dashboard finds: Thika Road holds slow household lines (53% of its stock is not working, led by toilet paper at about 180 days of cover), Mombasa Road over-orders short-life dairy and bread (KES 135,816 at risk), Nakuru has expired batches still on the books (KES 26,306), and Kisumu runs short of fast sellers (20 reorder lines, more sales at risk than the other three branches together).

## How the expiry maths works

Stock is sold oldest first (FIFO). For each batch, units sold before expiry = the lower of the batch size and (days to expiry x daily sales rate) minus the units ahead of it in the queue, never below zero. Units that do not sell in time are at risk, valued at cost.

## How it was checked

A separate Python script recalculated every one of the 208 stock lines and every dashboard total from the raw lists. Result: 0 differences. The workbook recalculates with 0 formula errors (9,483 formulas). A branch filter test on a copy (Kisumu) also matched.

## Limits

- Daily sales rate is the 90-day average. It does not model seasons, promotions or price changes.
- Expiry loss assumes oldest-first selling. If staff sell newest first, the real loss will be higher.
- No macros, links or add-ins. Works in Excel 2007 or later and in LibreOffice.

Author: Victor Orebo, data analyst, Nairobi.

## Files

| File | What it is |
|---|---|
| `Stock_and_Expiry_Tracker.xlsx` | The workbook. Open it and change the yellow cells. |
| `data/` | The made-up products, batches and 90-day sales (CSV). |
| `generate_data.py` | Makes the made-up data (fixed random seed, so it is repeatable). |
| `build_xlsx.py` | Builds the workbook with formulas from the CSV files. |
| `verify.py` | Recalculates every line in Python and compares it with the workbook. |
