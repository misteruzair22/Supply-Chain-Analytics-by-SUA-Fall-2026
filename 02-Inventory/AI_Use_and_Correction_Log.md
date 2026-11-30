# AI Use and Correction Log — Milestone 2
- Used the provided Portfolio Milestone 2 instructions as the governing checklist.
- Reused the student's approved Honda Atlas / Honda City 1.2L selection and BOM v1.0.
- Used the previous milestone's synthetic weekly demand series only as a scale/calibration anchor; it was not treated as actual Honda Atlas data.
- Generated linked daily SKU-location demand, inventory, PO, supplier, lead-time, exception and policy records with NumPy seed 42.
- Generated material requirements from daily production plan x BOM gross usage.
- Corrected the initial conceptual risk of generating independent material demand by deriving component requirements from BOM usage.
- Added foreign-key, stock-flow, inventory-position, date coverage, duplicate key, non-negative quantity and positive cost validation checks.
- Calculated policy outputs and sensitivity from explicit assumptions; no confidential company records were accessed.
- Dashboard and analysis outputs must be checked against real ERP data before any operational use.
