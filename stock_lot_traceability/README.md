# Lot / Serial Traceability Tree (Odoo 19)

شجرة تتبع للوط/السيريال: من الخامات للمنتج النهائي، ومن المنتج النهائي للخامات، مع تصدير Excel و PDF.

## What it adds

* **Tree per lot/serial, both directions**
  * *Where it came from*: the receipt / manufacturing order that created the lot, the raw lots it
    consumed, their own receipts or manufacturing orders, and so on up the chain.
  * *Where it went*: the manufacturing orders that consumed the lot, the finished lots they produced,
    the deliveries and the scraps, down the chain.
* **Grouped by document** (Receipt, Manufacturing Order, Delivery, Scrap, Inventory Adjustment,
  Unbuild) with quantity and date on every row.
* **Multi-level**: a finished lot made from a semi-finished lot that was itself produced from raw
  lots is followed level by level.
* **From a manufacturing order**: the "Consumed Lots" button shows the raw lots it consumed with
  quantities, then their origin.
* **Limits instead of a frozen page**: the tree stops at a configurable depth (default 8) and row
  count (default 300) and says so in the tree, in the PDF and in the Excel file.
* **Export**: Excel and PDF. The PDF uses the company header from the company record, the purple
  title bar, the dark table header, a summary block and the three signature blocks.

## How to use

* **Inventory > Reporting > Lot / Serial Traceability** (also under **Manufacturing > Reporting**):
  pick a lot/serial or a manufacturing order, choose the direction, press **Build Tree**.
* Or from a lot/serial form: the **Trace Tree** smart button, or **Action > Traceability Tree**.
* Or from a manufacturing order: the **Consumed Lots** smart button, or
  **Action > Consumed Lots Tree**.
* Every document row has a button to open the document itself.

## Difference from the standard traceability report

Odoo already has **Traceability** (stock moves of a lot, one line per move). This module does not
replace it: it shows the same information as a readable tree grouped by document with quantities,
in both directions, and it follows the chain across several manufacturing orders. Internal location
transfers are not listed here (they are moves inside the warehouse, not documents); use the standard
report for those.

## Notes

* Read only: no new write access on `stock.lot`, `mrp.production` or any other core model. The module
  only adds two transient models (the wizard and its rows) plus buttons.
* Requires `xlsxwriter` for the Excel export (already a dependency of Odoo).
