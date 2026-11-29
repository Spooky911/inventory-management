# Inventory Management

An English-language inventory management system for Microsoft Excel. It tracks stock by SKU, company, and warehouse from a single transaction ledger.

[Download the Excel workbook](./Inventory%20Management.xlsm)

## Features

- Create SKUs and record purchases, sales, opening balances, and stock adjustments from the entry form.
- Review daily activity by date, company, and warehouse.
- Track stock on hand, review reorder alerts, and carry closing balances forward automatically.
- Compare monthly purchases, sales, and adjustments on a dashboard filterable by company, SKU, warehouse, and unit of measure.

## Getting started

1. Open the `.xlsm` workbook in desktop Excel. The entry form buttons use VBA. The **Transactions** and **SKU Catalog** sheets also support direct entry.
2. Follow **Settings → Getting Started** to replace the included demo data and add your companies, warehouses, and units.
3. Create your SKUs, record their opening balances by warehouse, then log daily transactions. Enter quantities as positive numbers and select the transaction type to determine the direction.
4. Use **Daily Report**, **Stock Balances**, and **Dashboard** to review the results.

The workbook is configured for 300 SKUs, 2,000 transactions, and 30 entries per settings list. The entry form VBA is available in [InventoryActions.bas](./src/InventoryActions.bas).
