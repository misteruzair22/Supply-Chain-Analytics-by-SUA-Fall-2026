# Validation Note — Milestone 2
## Dataset and model validation

### Dataset design
- Period: 2024-01-01 through 2025-12-31 (731 daily observations per SKU).
- Grain: one record per date × SKU × location.
- Total demand observations: 24,854; 34 SKUs; 1 modeled location.
- Material SKUs: 33; finished-vehicle SKU: 1.
- Random seed: 42.
- Holdout design: 365-day calibration window followed by a 366-day out-of-sample policy simulation.

### Executed validation tests
| test                               | status   | observed                                                             | expected                       | severity   |
|:-----------------------------------|:---------|:---------------------------------------------------------------------|:-------------------------------|:-----------|
| Daily demand observation minimum   | PASS     | 24854                                                                | >= 15,000                      | Critical   |
| Date coverage at least 24 months   | PASS     | (Timestamp('2024-01-01 00:00:00'), Timestamp('2025-12-31 00:00:00')) | >= 730 days                    | Critical   |
| Unique daily SKU-location key      | PASS     | 0                                                                    | 0 duplicates                   | Critical   |
| No negative demand                 | PASS     | 0                                                                    | 0 negative rows                | Critical   |
| No negative closing stock          | PASS     | 0                                                                    | 0 negative rows                | Critical   |
| Stock-flow equation                | PASS     | 0                                                                    | 0 mismatches                   | Critical   |
| Inventory position equation        | PASS     | 0                                                                    | 0 mismatches                   | Critical   |
| Demand foreign keys                | PASS     | 0                                                                    | 0 unmapped SKUs                | Critical   |
| BOM material mapping               | PASS     | 0                                                                    | 0 unmapped BOM materials       | Critical   |
| PO material mapping                | PASS     | 0                                                                    | 0 unmapped PO materials        | Critical   |
| Positive unit costs                | PASS     | 0                                                                    | 0 non-positive material costs  | Critical   |
| BOM version consistency            | PASS     | {'1.0'}                                                              | {1.0}                          | Critical   |
| Supplier foreign keys              | PASS     | 0                                                                    | 0 unmapped suppliers           | Critical   |
| PR-to-PO source linkage            | PASS     | 0                                                                    | all PRs trace to PO            | Critical   |
| RFQ material mapping               | PASS     | 0                                                                    | all RFQ materials map          | Critical   |
| GRN-to-PO linkage                  | PASS     | 0                                                                    | all GRNs trace to PO           | Critical   |
| MRO equipment mapping              | PASS     | 0                                                                    | all MRO POs trace to equipment | Critical   |
| Backtest calibration/holdout split | PASS     | ([365], [366])                                                       | 365 / 366 days                 | Critical   |

All 18 tests passed; 0 failed. The stock-flow equation was tested row-by-row as opening + receipts − issues + adjustments = closing. Inventory position was tested as closing + on-order − backorders.

### Three independent calculation checks
The following checks were recalculated directly from the daily demand and policy inputs rather than copied from the summary output:
| material_id   |   daily_mean_recalculated |   daily_sd_recalculated |   sigma_DLT_recalculated |   safety_stock_at_95pct |   ROP_at_95pct |   EOQ_unrounded | source                                                               |
|:--------------|--------------------------:|------------------------:|-------------------------:|------------------------:|---------------:|----------------:|:---------------------------------------------------------------------|
| MAT-CVT       |                   10.3995 |                 1.80234 |                 150.725  |                     248 |           1184 |         18.4667 | Recomputed independently from generated daily data and policy inputs |
| MAT-BODY      |                   10.3995 |                 1.80234 |                  75.8459 |                     125 |            593 |         17.955  | Recomputed independently from generated daily data and policy inputs |
| MAT-ENG-BLOCK |                   10.3995 |                 1.80234 |                 125.766  |                     207 |            987 |         15.3217 | Recomputed independently from generated daily data and policy inputs |

### Largest stockout-exposure materials (synthetic)
| sku          | material_name                               | ABC_Class   | XYZ_Class   |   stockout_days |   fill_rate |   annual_usage_value_PKR |
|:-------------|:--------------------------------------------|:------------|:------------|----------------:|------------:|-------------------------:|
| MAT-HARNESS  | Vehicle wiring harness set                  | B           | X           |             249 |    0.660747 |                516936000 |
| MAT-ENG-SENS | Engine sensors and control subcomponents    | B           | X           |             228 |    0.687582 |                243264000 |
| MAT-CVT      | CVT transmission assembly                   | A           | X           |             227 |    0.699947 |               2964780000 |
| MAT-DASH     | Dashboard, console and instrument panel set | A           | X           |             216 |    0.719811 |                821016000 |
| MAT-AIRBAG   | Airbag and restraint system set             | A           | Y           |             205 |    0.721652 |                798210000 |

These are model exceptions, not actual Honda Atlas shortages.

### Leakage and holdout controls
- Policy parameters used for the baseline-versus-improved comparison were recalculated from the first 365 days only.
- The final 366 days were used as the test period.
- The same holdout demand sequence was used for both policies.
- No holdout demand values were used to calculate the training reorder points or training EOQ quantities.
- Supplier lead-time samples are synthetic and are not actual historical supplier records; they are disclosed as simulation inputs.

### Limitations
- The approved BOM is an illustrative academic BOM, not a proprietary engineering BOM.
- Unit values, ordering costs, holding rates, shortage costs, supplier identities, lead times, MOQs and service targets are assumptions or synthetic values.
- A single modeled warehouse is used; no claim is made about Honda Atlas's actual warehouse network.
- Aging is a days-of-supply proxy, not a FIFO lot-age calculation.
- Normal safety-stock formulas assume independent demand and lead-time variation. Correlated supplier disruption and intermittent demand require more robust methods.
- Python created normalized CSV outputs and an HTML dashboard. The workbook contains Excel tables and pivot-style aggregate sheets; native Power Query connections, Data Model relationships, PivotTables and slicers still require execution in desktop Excel using the supplied M-code and setup guide.

### Real company data needed to validate the decision
1. Approved engineering BOM with alternates, yield, scrap and unit conversions.
2. SKU-level ERP demand, production orders, goods issues and sales history.
3. Daily stock ledger, cycle counts, backorders, lost sales and lot receipt dates.
4. Purchase requisitions, RFQs, purchase orders, GRNs, invoice prices and actual lead times.
5. Supplier OTIF, partial delivery, rejection and disruption history.
6. Approved standard costs, holding cost, order processing cost and shortage/line-stop cost.
7. Actual plant, warehouse, bin, line-side and equipment/MRO master data.
