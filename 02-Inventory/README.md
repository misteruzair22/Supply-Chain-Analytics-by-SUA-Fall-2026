# MGT-353 Portfolio Milestone 2 — Honda Atlas / Honda City 1.2L
## Phase 2 generated data and analytical package

**Status:** Phase 2 generated and programmatically validated. This is an academic simulation, not Honda Atlas internal data.

### Core scope
- Company: Honda Atlas Cars (Pakistan) Limited (HCAR)
- Product: Honda City 1.2L
- BOM: BOM-HCAR-CITY12L-001, version 1.0 (student-approved illustrative BOM)
- Period: 2024-01-01 to 2025-12-31 (731 calendar days)
- Grain: one row per date x SKU x location
- Demand observations: 24,854
- SKUs: 34 (33 BOM materials + 1 finished vehicle)
- Locations: 1 modeled plant warehouse
- Suppliers: 12 fictional supplier archetypes
- PO lines: 6,953
- Random seed: 42

### Data provenance
REAL: company/product identity and company-level context in the provided Honda Atlas Annual Report 2026.
ASSUMED: illustrative BOM quantities/costs, plant warehouse and bin, policies, service levels, MOQ, order cost, holding rate, shortage cost, lead-time starting values, and equipment/MRO details.
SYNTHETIC: daily demand, production plan, inventory balances, purchase orders, suppliers, lead-time samples, exceptions, returns and disruptions.
DERIVED: stock-flow calculations, inventory position, ROP, safety stock, EOQ, ABC/XYZ, fill rate, inventory value, turns and sensitivity calculations.

Mandatory dashboard label: “Illustrative model built from public information and synthetic data. Not company internal data.”

### Files
Normalized CSVs are provided separately. `MGT353_Milestone2_HondaAtlas_Inventory_Analytics.xlsx` contains auditable analysis and sample rows. `Three_Role_Inventory_Dashboard.html` contains role-specific interactive views. `generator.py` is the fixed-seed generator source. `validation_report.csv` contains executed checks.

### Important caveats
1. The BOM is illustrative, not an approved Honda engineering BOM. Student approval applies to this academic model only.
2. Unit costs are not actual purchase prices or standard costs.
3. Suppliers are fictional archetypes; no actual vendor performance is represented.
4. Material demand is generated from the production plan and gross BOM usage. It is not a claim about actual factory consumption.
5. The backtest is a simulation using synthetic demand and lead-time draws, not a historical test on company ERP data.
6. The model assumes independent daily demand and lead-time variation for the standard safety-stock equation. Correlated disruptions can invalidate this.
7. Daily inventory aging is not an actual lot-level FIFO ledger. Aging is approximated from synthetic stock position and should be replaced by lot receipt dates for operational use.
8. Excel Power Query M starter and setup guide are included. The workbook itself does not contain executed Power Query connections or native slicers; these must be loaded/refreshed in desktop Excel using the provided guide. The HTML dashboard has working filters and role tabs.

### Procurement integration
Added linked purchase requisitions, RFQ quote records, PO lines, goods receipts (GRNs), supplier lead-time observations and separate equipment/MRO purchase records. Supplier identities remain fictional archetypes.
The backtest was recalculated with a strict 365-day calibration window and 366-day holdout. Policy demand and lead-time parameters are estimated from calibration data only. The inventory history itself remains the synthetic baseline simulation.
Aging is reported as a days-of-supply proxy, not lot-level FIFO age.

### Additional deliverables
- `purchase_requisitions.csv`, `rfq_quotes.csv`, `goods_receipts.csv`: linked procurement lifecycle records.
- `mro_purchase_orders.csv`: equipment-linked MRO purchasing, separate from vehicle BOM consumption.
- `monthly_material_requirements.csv`: monthly demand-driven MRP explosion from the production plan and approved BOM.
- `bom_alternates_assumed.csv`: unapproved alternate placeholders; not valid purchase substitutions.
- `BOM_validation.csv`: line-level quantity/yield/provenance checks.
- `scenario_analysis.csv` and `scenario_summary.csv`: lead time +30%, volatility +25%, service targets by class, holding cost +20%, and combined supplier disruption stress.
- `Management_Recommendation.md`: 1–2 page management decision draft.
- `generator.py` and `requirements.txt`: fixed-seed source and dependencies; source inputs are in `reference/`.
- `POWER_QUERY_GUIDE.md` and `PowerQuery_Folder_Import_M_Starter.txt`: import/type/relationship steps and starter M code.
- `KPI_catalogue.csv`: KPI formula, grain, filters, exclusions and double-counting risks.
- `independent_calculation_checks.csv`: three independent calculation checks.
- `inventory_aging_proxy.csv`: aging approximation, not FIFO lot aging.

### Backtest interpretation
The baseline and improved policies are compared on the same 366-day holdout after a 365-day calibration period. The improved policy raises service modestly but increases estimated holding cost. The recommendation is therefore selective, class-based buffering rather than blanket stock increases.

### Excel/Power Query status
The workbook now includes full normalized fact/transaction sheets, Excel filter tables, role-specific summary sheets and auditable pivot-style aggregate tables. The package includes a per-table Power Query M starter and a relationship guide. Native Power Query connections, Data Model relationships, native PivotTables and slicer objects have not been executed by this Python environment; create/refresh them in desktop Excel using the supplied M starter and guide. The HTML dashboard provides working role tabs and ABC/XYZ filters.

### Final management and validation deliverables
- `Management_Recommendation.docx` and `.pdf`: concise executive recommendation.
- `Validation_Note.md`: holdout design, leakage checks, stock-flow reconciliation, top exceptions, independent checks and real-data requirements.
- `Dashboard_Preview_*.png`: static role-specific dashboard previews; use the HTML dashboard for interactive tabs and ABC/XYZ filters.
