# Management Recommendation — Honda City 1.2L Inventory Analytics
**Honda Atlas Cars (Pakistan) Limited | MGT-353 | Illustrative academic model**

## Decision
Do not raise safety stock uniformly across every material. Adopt a **class-based replenishment policy**: protect high-value/critical A items with service targets up to 98%, use 95% for B items, and maintain approximately 90% for C items, while applying a separate review for intermittent Z items and MRO spares. Recalculate reorder points from demand and lead-time variability and trigger orders using inventory position (on-hand + on-order − backorders), not on-hand stock alone.

## Evidence
The synthetic daily dataset contains 24,854 SKU-location observations across 34 SKUs over 731 days, linked to BOM v1.0 and 6,953 PO lines. The holdout policy simulation used 365 calibration days and 366 test days. The baseline weighted fill rate was 99.44%; the improved class-based policy reached 99.72%, a gain of 0.27 percentage points. Modelled stockout days moved from 77 to 58.

However, the improved policy increased estimated relevant cost from PKR 186,577,466 to PKR 228,184,278 (22.3%). This indicates a service-versus-cash trade-off, not an unconditional cost saving. The recommended action is selective protection of critical A items, not a blanket inventory increase.

## Controls and review triggers
1. Recalculate demand and lead-time statistics monthly from completed transactions.
2. Review A-item exceptions weekly; expedite only where shortage exposure exceeds the incremental holding cost.
3. Reassess if actual lead time rises 30%, demand volatility rises 25%, or supplier disruption occurs.
4. Freeze purchasing on any item with unapproved BOM substitutions or unresolved unit conversions.
5. Reconcile physical stock, open PO balances and backorders before releasing replenishment.

## Risks and limitations
The BOM quantities, unit values, lead times, supplier identities, order costs and inventory policies are assumptions/synthetic. The model uses a single assumed plant warehouse and a days-of-supply aging proxy, not lot-level FIFO age. No actual ERP, supplier contracts, plant routing or internal demand data were available. Real purchase-order history, stock ledgers, engineering BOM, supplier OTIF and approved standard costs are required before operational adoption.

**Mandatory disclosure:** Illustrative model built from public information and synthetic data. Not company internal data.
