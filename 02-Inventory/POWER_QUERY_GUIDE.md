# Excel Power Query and Data Model Setup
1. Extract the ZIP to a stable folder.
2. Excel > Data > Get Data > From File > From Folder; select the folder containing the CSV files.
3. Combine/import the CSV tables. Rename queries to match the CSV basenames (without .csv).
4. In Power Query set:
   - date fields to Date
   - identifiers, classes and flags to Text / Whole Number as appropriate
   - quantities to Whole Number; costs and rates to Decimal Number / Fixed Decimal Currency
   - preserve blank exception descriptions; do not replace valid zero-demand rows with nulls.
5. Keep the original raw query names; create reference queries for analysis transformations.
6. Load normalized dimensions and fact tables to the Data Model, not one flattened many-to-many merge.
7. Create relationships:
   - product_and_bom[material_id] 1:* demand_daily[sku] (material rows only; FG row handled by Product dimension)
   - sites_and_locations[location_id] 1:* demand_daily[location_id]
   - sites_and_locations[location_id] 1:* inventory_daily[location_id]
   - suppliers_master[supplier_id] 1:* replenishment_orders[supplier_id]
   - product_and_bom[material_id] 1:* replenishment_orders[material_id]
   - costs_and_policy[sku] 1:* demand_daily[sku] and inventory_daily[sku]
8. Create PivotTables from the Data Model; add slicers for ABC, XYZ, material, supplier, date and location.
9. Do not merge PO line values into daily fact rows before summing: that one-to-many join duplicates daily totals.
10. Reconcile PivotTable totals to CONTROL / validation_report.csv.
11. This package provides Power Query import/relationship instructions and M-code starter; Excel itself must execute the queries when opened in desktop Excel.
