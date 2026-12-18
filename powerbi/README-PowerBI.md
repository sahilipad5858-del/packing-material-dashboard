# Power BI Desktop — recreate this dashboard in Power BI

The hosted web dashboard (`../index.html`) is the live version. If your team needs a native
`.pbix` report, import the cleaned tables below — they are generated from the same two Excel
files by `../tools/build_sample_data.py`.

## 1. Files to import (Power BI Desktop → Get Data → Text/CSV)

| File | Table name suggestion | Contents |
|---|---|---|
| `../data/cleaned/stock.csv` | `Stock` | 295 items: code, name, category, current qty, pending qty, total, monthly avg, months cover, consumption avg, remark |
| `../data/cleaned/po.csv` | `POs` | 82 PO lines: supplier, PO number/dates, material, item, category, order/received/balance qty, UOM, price, PO & balance value |

## 2. Relationships & date handling

- No key relationship is needed (stock is item-level, POs are supplier-level). If you want
  “zero/low-stock items with a late PO”, relate `Stock[ItemCode]` → `POs[MaterialCode]` (many-to-many off).
- Create a disconnected `AsOf` date table (or a “ReportDate” measure parameter) set to the
  stock-report date (18.12.2026 in the sample). All overdue logic below keys off it.

## 3. Measures (DAX)

```DAX
Report Date = DATE(2026,12,18)  -- replace with MAX(Stock[...]) / your slicer

Items Tracked = COUNTA( Stock[ItemCode] )
Zero Stock Items = CALCULATE( [Items Tracked], Stock[CurrentStockQty] = 0 )
Low Cover Items = CALCULATE( [Items Tracked], Stock[MonthsCover] < 2, Stock[MonthsCover] > 0 )
Slow Items = CALCULATE( [Items Tracked], Stock[MonthsCover] > 6 )

Open PO Lines = CALCULATE( COUNTROWS(POs), POs[BalanceToDeliver] > 0 )
Days Overdue (per line, add calculated column) =
IF( POs[BalanceToDeliver] > 0 && POs[DeliveryDate] < [Report Date],
    DATEDIFF( POs[DeliveryDate], [Report Date], DAY ) )

Late Lines = CALCULATE( [Open PO Lines], POs[DeliveryDate] < [Report Date] )
Late – No Supply = CALCULATE( [Late Lines], POs[ReceivedQty] = 0 )
Late – Part Supplied = CALCULATE( [Late Lines], POs[ReceivedQty] > 0 )
Late Balance Value = SUMX( FILTER(POs, POs[BalanceToDeliver] > 0 && POs[DeliveryDate] < [Report Date]),
                           POs[BalanceToDeliver] * POs[NetPrice] )
Pending PO Value = SUMX( FILTER(POs, POs[BalanceToDeliver] > 0), POs[BalanceToDeliver] * POs[NetPrice] )
Supplied % (column) = DIVIDE( POs[ReceivedQty], POs[OrderQty] )
```

## 4. Suggested report pages (mirrors the web dashboard)

1. **Overview** — KPI cards (measures above) + donut of stock status + bars: late lines by
   `SupplierName`, overdue ageing buckets, top consumption items.
2. **PO Follow-up** — table visual: `PONumber, SupplierName, PODate, DeliveryDate, Item,
   OrderQty, ReceivedQty, BalanceToDeliver, Supplied %, BalanceValue, Days Overdue`;
   slicers on Supplier + a “Late only” visual-level filter (`Days Overdue > 0`).
   Add a button (Insert → Buttons) with *Web URL* action per supplier if you host the web
   dashboard — Power BI buttons cannot compose `mailto:` bodies with tables, which is why
   the hosted dashboard carries the mail-draft feature.
3. **Stock** — table visual with conditional formatting on `MonthsCover` (≤1 red, ≤2 amber,
   >6 navy) and zero-stock highlighting on `CurrentStockQty`.

## 5. Refresh

Re-run `python ../tools/build_sample_data.py` after replacing `../data/stock.xlsx` /
`../data/po.xlsx`, then in Power BI: **Home → Refresh**. The web dashboard needs no refresh —
it re-reads the two Excel files on every load.
