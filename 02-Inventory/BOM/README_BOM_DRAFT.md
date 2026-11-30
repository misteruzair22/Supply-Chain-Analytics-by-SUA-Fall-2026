# Honda Atlas Cars (Pakistan) Limited — Honda City 1.2L
## Portfolio Milestone 2 — BOM v1.0 Draft (approval checkpoint)

**Status:** DRAFT — NOT APPROVED. Do not generate the linked synthetic inventory/procurement transaction dataset until the student reviews and approves this BOM.

### Provenance
- REAL public context: company/product identity; Honda City 1.2L official specification anchors; company manufacturing location and company-wide capacity/production/sales.
- ASSUMED: every component quantity, BOM hierarchy, cost, sourcing classification, lead time, MOQ, scrap allowance, process stage detail, equipment class and MRO link unless explicitly marked REAL.
- This is an academic teaching model, not Honda Atlas's confidential engineering BOM or actual supplier/plant records.

### Product output basis
1 finished Honda City 1.2L vehicle = 1 vehicle.

### Cost roll-up
Illustrative base material cost per vehicle (BOM leaves only, grossed for assumed scrap): PKR 3,176,714.
Low/high scenario bands: PKR 2,602,155 / PKR 3,905,029.
These figures are invented planning assumptions for the teaching model and are not the vehicle's actual manufacturing cost, selling price, or Honda Atlas standard cost.

### Files
- product_master.csv
- bom_header.csv
- bom_lines.csv
- material_master.csv
- routing_process.csv
- equipment_master.csv
- equipment_material_links.csv
- supplier_category_map.csv
- cost_rollup_detail.csv
- requirements_1000_vehicles.csv
- assumptions_register.csv
- ten_verification_items.csv
- process_map.mmd

### 1,000 vehicle example
See `requirements_1000_vehicles.csv`. The file reports net requirement, gross requirement after assumed scrap, and illustrative cost by component.

### Important modelling rule
Equipment and MRO spares are linked through equipment_material_links.csv. They are not included as physical ingredients in the finished vehicle BOM.
