# US E-Commerce Inbound Logistics & 3-Way PO Reconciliation Tracker

A 4-sheet **MS Excel / Google Sheets** supply chain operations system built to simulate end-to-end overseas import workflows for a US home and furniture e-commerce retailer—covering Purchase Order (PO) tracking, ocean container ETD/ETA monitoring, automated 3-way document reconciliation, weekly inventory stock-out alerts, and discrepancy follow-ups.

---

## Business Problem Solved
In cross-border e-commerce imports (sourcing bulky home & furniture SKUs from Vietnam, China, Malaysia, Indonesia, and India into US warehouses), manual spreadsheet tracking leads to:
- **Missed vessel rollovers & delays** causing unexpected stock-outs and port demurrage charges.
- **Unnoticed supplier overbilling & short-shipments** when invoices, packing lists, and US warehouse Goods Receipt Notes (GRNs) are not reconciled before payment.
- **Delayed reordering** due to poor visibility into on-hand stock vs. active inbound ocean shipments.

This tracker automates status flags, discrepancy detection, and Weeks of Supply (WOS) alerts so an operations executive can audit a 30-PO batch in under 2 minutes.

---

## Workbook Architecture (4 Sheets)

| Sheet | Purpose | Core Excel / Sheets Functions Used |
| :--- | :--- | :--- |
| **`1_PO_Shipment_Tracker`** | Tracks 30 overseas POs across 15 SKUs & 8 categories from placement to US warehouse delivery, including Incoterms (`FOB`, `CIF`, `DDP`), container numbers, ETD/ETA, and shipping document readiness. | `IF` (nested delay & delivery status), Date Arithmetic, `SUM`, Conditional Formatting, Auto-Filter |
| **`2_3Way_Reconciliation`** | Reconciles 16 delivered POs across **PO vs. Commercial Invoice vs. Packing List vs. US Warehouse Receipt (GRN)** to catch quantity shortages, unit price overbilling, and wrong-SKU deliveries. | `VLOOKUP`, `XLOOKUP`, `IFERROR`, `IF`, `AND`, `ABS`, `COUNTIF`, Red/Green Conditional Formatting |
| **`3_Inventory_Dashboard`** | Executive KPI strip + SKU-level weekly demand planning monitor tracking On-Hand vs. Inbound stock, **Weeks of Supply (WOS)**, and **Reorder Point (ROP)** with live Pivot Table breakdown. | `SUMIFS`, `COUNTIFS`, `SUMIF`, `COUNTIF`, `COUNTA`, `IFERROR`, `ROUND`, **Pivot Tables** |
| **`4_Discrepancy_FollowUp_Log`** | Action log for open supplier claims, warehouse quarantine checks, vessel rollovers, and pending shipping documents (BOL, CI, PL). | `XLOOKUP`, `VLOOKUP`, `IFERROR`, `COUNTIF`, Data Validation Dropdowns |

---

## Key Operational Findings (Simulated 30-PO Batch)

- **Total Batch Scale:** `30 POs` | `2,515 Units` | `$324,990.00` total PO value across 4 US warehouses (Savannah, Los Angeles, Houston, Newark).
- **Ocean Freight Delays:** `4` active in-transit/production POs delayed (`+7 to +9 days` due to vessel rollover & production slippage) and `5` previously delivered POs arrived late.
- **3-Way Reconciliation Audit (`16 Delivered POs`):**
  - **6 POs Flagged (`MISMATCH - HOLD`)** totaling **`$17,280.00`** in financial exposure caught before invoice settlement:
    - *Quantity Shortages:* `PO-2026-002` (-8 units), `PO-2026-005` (-4 units short-shipped vs. invoice).
    - *Unit Price Overbilling:* `PO-2026-003` (+$18/unit), `PO-2026-008` (+$3.50/unit).
    - *Combined Shortage + Overbilling:* `PO-2026-015` (-5 units & +$10/unit).
    - *SKU Delivery Mismatch:* `PO-2026-012` (received `OJC-STR-013` instead of ordered `OJC-STR-014`).
- **Inventory Stock-Out Monitor (`15 SKUs`):**
  - **5 Critical SKUs (`< 3 Weeks of Supply`):** `OJC-SOFA-001` (1.5 wks), `OJC-BED-003` (1.6 wks), `OJC-DIN-005` (1.3 wks), `OJC-OUT-007` (1.5 wks), `OJC-OFF-011` (1.7 wks).
  - **5 Reorder Now SKUs** (On-Hand <= ROP) and **5 Healthy SKUs**.

---

## Core Supply Chain Formulas Implemented

- **Delay Days:** `=IF(P5="", 0, P5-O5)` *(Actual/Revised ETA minus Planned ETA)*
- **Automated 3-Way Lookup:**
  - `=IFERROR(VLOOKUP(A5, '1_PO_Shipment_Tracker'!$A$5:$J$34, 9, FALSE), 0)`
  - `=IFERROR(XLOOKUP(A5, '1_PO_Shipment_Tracker'!$A$5:$A$34, '1_PO_Shipment_Tracker'!$J$5:$J$34, 0), 0)`
- **Dynamic Inbound Stock Aggregation:**
  - `=SUMIFS('1_PO_Shipment_Tracker'!$I$5:$I$34, '1_PO_Shipment_Tracker'!$B$5:$B$34, A9, '1_PO_Shipment_Tracker'!$L$5:$L$34, "<>Delivered")`
- **Weeks of Supply (WOS):** `=IFERROR(ROUND(On_Hand_Stock / Avg_Weekly_Sales, 1), 0)`
- **Reorder Point (ROP):** `=(Avg_Weekly_Sales * Lead_Time_Weeks) + Safety_Stock`

---
## Dashboard & Tracker Previews
![PO Shipment Tracker](ecommerce-inbound-logistics-po-tracker/01_po_shipment_tracker.jpeg)
![3-Way Reconciliation Engine](screenshots/02_3way_reconciliation.jpeg)
![Inventory Dashboard & Pivot Table](screenshots/03_inventory_dashboard_pivot.jpeg)
![Discrepancy Follow-Up Log](screenshots/04_discrepancy_followup_log.jpeg)
## Files Included
- `E-Commerce_Inbound_Logistics_PO_Reconciliation_Tracker.xlsx` — Complete interactive 4-sheet workbook (compatible with Microsoft Excel 365/2021 and Google Sheets).
- `screenshots/` — Visual previews of the PO Tracker, 3-Way Reconciliation Engine, Inventory Dashboard & Pivot Table, and Discrepancy Follow-Up Log.

---

## Author
**Mohamed Anwar Basha M**  
Final-Year B.E. CSE (Cyber Security) | Aspiring Supply Chain & Logistics Operations Executive  
[LinkedIn](https://linkedin.com/in/anwar-mohamed-anwar-basha-m-2992a1299) | [GitHub](https://github.com/anwarvujji01-sketch)
