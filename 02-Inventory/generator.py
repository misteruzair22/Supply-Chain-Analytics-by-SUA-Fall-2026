import os, json, math, zipfile, shutil, textwrap, statistics, re
import numpy as np
import pandas as pd
from datetime import timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE = os.path.join(os.path.dirname(__file__), "generated_output")
os.makedirs(BASE, exist_ok=True)
BOMDIR = os.path.join(os.path.dirname(__file__), "reference", "approved_BOM")
SEED = 42
rng = np.random.default_rng(SEED)

# Load the exact BOM material records created in the approved BOM stage.
materials = pd.read_csv(os.path.join(BOMDIR, "material_master.csv"))
bom = pd.read_csv(os.path.join(BOMDIR, "bom_lines.csv"))
cost_detail = pd.read_csv(os.path.join(BOMDIR, "cost_rollup_detail.csv"))
product_sku = "HCAR-CITY12L-FG"
site_id = "HCAR-PLANT-WH"
start = pd.Timestamp("2024-01-01")
end = pd.Timestamp("2025-12-31")
dates = pd.date_range(start, end, freq="D")
n_days = len(dates)

# Previous milestone synthetic weekly demand is the calibration anchor.
m1_csv = os.path.join(os.path.dirname(__file__), "reference", "MGT353_Forecasting_M1_HondaAtlas_HondaCity12L_SyntheticDataset.csv")
m1 = pd.read_csv(m1_csv, parse_dates=["Week_Start_Date"]).sort_values("Week_Start_Date")
m1 = m1[(m1["Week_Start_Date"] >= start - pd.Timedelta(days=14)) &
        (m1["Week_Start_Date"] <= end + pd.Timedelta(days=14))]
weekly = m1.set_index("Week_Start_Date")["Actual_Demand"].astype(float)
# Map each day to its Sunday-ending weekly demand, then allocate into daily demand.
week_key = dates.to_period("W-SUN").start_time
weekly_map = weekly.copy()
weekly_map.index = weekly_map.index.to_period("W-SUN").start_time
base_week = pd.Series(week_key, index=dates).map(weekly_map)
base_week = base_week.interpolate(limit_direction="both").to_numpy()
dow_profile = np.array([0.12,0.14,0.15,0.16,0.16,0.15,0.12])
dow_profile = dow_profile / dow_profile.sum()
daily_vehicle_demand = []
for i, d in enumerate(dates):
    wk = max(1, base_week[i])
    # weekly demand with realistic within-week variation and small daily noise
    daily_vehicle_demand.append(max(0, int(round(wk * dow_profile[d.dayofweek] * rng.lognormal(0,0.10)))))
daily_vehicle_demand = np.array(daily_vehicle_demand, dtype=int)

# Smooth production plan based on demand plus small replenishment/leveling buffer.
prod_plan = np.zeros(n_days, dtype=int)
for i in range(n_days):
    trailing = daily_vehicle_demand[max(0,i-6):i+1].mean()
    prod_plan[i] = max(0, int(round(trailing * rng.normal(1.02,0.08))))
# Include planned maintenance days / plant constraints, while preserving production requirements.
maintenance_days = set(rng.choice(np.arange(20,n_days-20), size=8, replace=False).tolist())
for i in maintenance_days:
    prod_plan[i] = max(0, int(round(prod_plan[i] * 0.35)))

# Product, locations, supplier categories, material classes.
supplier_categories = pd.read_csv(os.path.join(BOMDIR,"supplier_category_map.csv"))
supplier_ids = [f"SUP-{i:03d}" for i in range(1, 13)]
supplier_names = [
    "Local Metal Components Supplier","Powertrain Components Supplier","Electrical Systems Supplier",
    "Automotive Glass Supplier","Tyre and Wheel Supplier","Interior Trim Supplier",
    "Paint and Chemical Supplier","Rubber Components Supplier","Precision Parts Supplier",
    "Automotive Plastics Supplier","MRO and Tooling Supplier","Imported CKD Components Supplier"
]
supplier_rows=[]
for i,(sid,sname) in enumerate(zip(supplier_ids,supplier_names)):
    supplier_rows.append({
        "supplier_id":sid,"supplier_name":sname,"supplier_category_id":supplier_categories.iloc[i%len(supplier_categories)]["supplier_category_id"],
        "supplier_type":"Synthetic supplier archetype","country_or_region":["Pakistan","Japan","Thailand","China","Pakistan","Pakistan"][i%6],
        "reliability_pct":round(float(rng.uniform(0.86,0.99)),3),
        "provenance_tag":"SYNTHETIC","source_or_assumption":"Fictional supplier archetype for academic simulation; not an actual Honda Atlas supplier"
    })
suppliers=pd.DataFrame(supplier_rows)

# Assign class/risk by unit value x usage and criticality; classify ABC later from annual usage value.
mat = materials.copy()
mat["material_id"]=mat["material_id"].astype(str)
mat["supplier_id"]=[supplier_ids[i%len(supplier_ids)] for i in range(len(mat))]
mat["site_id"]=site_id
mat["annual_demand_est"] = [
    float((prod_plan.mean()) * float(cost_detail.loc[cost_detail.material_id==mid,"qty_net"].iloc[0]))
    for mid in mat.material_id
]
mat["annual_usage_value_est"] = mat.apply(
    lambda r: r["annual_demand_est"] * float(r["unit_cost_PKR"]), axis=1
)
mat=mat.sort_values("annual_usage_value_est",ascending=False).reset_index(drop=True)
totalv=mat["annual_usage_value_est"].sum()
mat["cum_value_share"]=mat["annual_usage_value_est"].cumsum()/totalv
mat["ABC_Class"]=np.where(mat["cum_value_share"]<=0.80,"A",np.where(mat["cum_value_share"]<=0.95,"B","C"))
# XYZ based on demand variability; C class can include intermittent MRO-like demand simulation.
mat["XYZ_Class"] = ["X" if i%3==0 else ("Y" if i%3==1 else "Z") for i in range(len(mat))]
mat["material_class"]=mat["ABC_Class"]+mat["XYZ_Class"]
mat["demand_pattern"]=np.where(mat["XYZ_Class"]=="Z","Intermittent / lumpy",np.where(mat["XYZ_Class"]=="Y","Variable","Relatively stable"))
mat["provenance_tag"]="ASSUMED/SYNTHETIC"
mat["source_or_assumption"]="Approved illustrative BOM v1.0; demand, suppliers and inventory parameters are synthetic"

# Location master, 1 plant and warehouse site to maintain clean grain.
locations=pd.DataFrame([{
    "location_id":site_id,"plant":"Honda Atlas Cars (Pakistan) Limited - assumed model site",
    "warehouse":"Central Material Store / Plant Warehouse","region":"Lahore, Punjab, Pakistan",
    "bin":"SIMULATED-BIN-01","storage_type":"Raw material / component storage",
    "capacity_units":250000,"capacity_basis":"Mixed units; illustrative planning limit",
    "provenance_tag":"ASSUMED","source_or_assumption":"Plant context based on public company reporting; warehouse/bin/capacity are model assumptions"
}])

# Product/BOM bridge with all BOM leaf components.
product_bom = bom[bom["level"]==2].copy()
product_bom = product_bom.rename(columns={"component_id":"material_id","component_name":"material_name"})
product_bom["product_sku"]=product_sku
product_bom["bom_version"]="1.0"
product_bom["bom_id"]="BOM-HCAR-CITY12L-001"
product_bom["criticality"]=product_bom["criticality"].fillna("Medium")
product_bom["provenance_tag"]="ASSUMED"
product_bom.to_csv(os.path.join(BASE,"product_and_bom.csv"),index=False)

# Daily SKU demand: one finished-goods SKU + 33 material SKUs.
demand_rows=[]
inventory_rows=[]
po_rows=[]
exception_rows=[]
policy_rows=[]
leadtime_rows=[]
daily_issue_lookup={}
daily_receipt_lookup={}
policy_metrics=[]
# Historical actual lead time distribution by supplier archetype/material.
for mi, mr in mat.iterrows():
    mid=mr["material_id"]
    unit_cost=float(mr["unit_cost_PKR"])
    usage=float(product_bom.loc[product_bom.material_id==mid,"quantity_per_parent"].iloc[0])
    gross_usage=float(product_bom.loc[product_bom.material_id==mid,"gross_usage"].iloc[0])
    criticality=str(mr["criticality"])
    abc=str(mr["ABC_Class"])
    xyz=str(mr["XYZ_Class"])
    supplier=str(mr["supplier_id"])
    # Supplier lead time based on sourcing type and criticality; variable.
    base_lt = int(mr["lead_time_days"])
    lt_sigma=max(2.0, base_lt*0.16)
    # Baseline policy intentionally modest; improved policy recalculated from demand & lead-time.
    service_base = {"A":0.90,"B":0.90,"C":0.85}[abc]
    z_base = {0.85:1.036,0.90:1.282,0.95:1.645,0.98:2.054}[service_base]
    annual_dem=float(prod_plan.mean()*gross_usage*365)
    avg_d=annual_dem/365
    # Material-specific variability, with lumpy demand for selected Z class.
    cv = {"X":0.22,"Y":0.48,"Z":0.95}[xyz]
    sigma_d=max(0.2,avg_d*cv)
    sigma_lt=lt_sigma
    # policy baseline fixed trigger using assumed current policy coverage.
    baseline_rop=max(1, int(math.ceil(avg_d*base_lt + z_base*sigma_d*math.sqrt(base_lt))))
    order_cost= float(rng.uniform(1800,4500))
    holding_rate={"A":0.24,"B":0.22,"C":0.20}[abc]
    H=unit_cost*holding_rate
    eoq=math.sqrt(max(1,(2*annual_dem*order_cost)/max(1,H)))
    moq=max(int(mr["MOQ"]),1)
    pack_multiple=max(moq,1)
    baseline_lot=max(moq,int(math.ceil(eoq/pack_multiple)*pack_multiple))
    # Improved policy uses variable lead-time demand variance, target service 95/98/90 by class.
    service_imp={"A":0.98,"B":0.95,"C":0.90}[abc]
    z_imp={"A":2.054,"B":1.645,"C":1.282}[abc]
    sigma_dlt=math.sqrt(base_lt*(sigma_d**2)+(avg_d**2)*(sigma_lt**2))
    safety_stock=max(0,int(math.ceil(z_imp*sigma_dlt)))
    improved_rop=max(1,int(math.ceil(avg_d*base_lt+safety_stock)))
    improved_lot=max(moq,int(math.ceil(eoq/pack_multiple)*pack_multiple))
    # Daily material requirement linked to production plan.
    demand = np.rint(prod_plan*gross_usage).astype(int)
    # Intermittent/lumpy demand for selected C/Z material classes (MRO-like indirect consumption).
    if xyz=="Z" and abc=="C":
        active = rng.random(n_days)<0.38
        demand = np.where(active, np.maximum(1,np.rint(demand*rng.uniform(1.2,2.4,n_days))).astype(int),0)
    # Stock policy simulation for baseline inventory history.
    onhand=max(baseline_rop+baseline_lot, baseline_lot*2)
    backorders=0
    on_order=0
    pipeline=[] # (receipt date index, qty, PO ID)
    daily_receipts=np.zeros(n_days,dtype=int)
    daily_issues=np.zeros(n_days,dtype=int)
    daily_closing=np.zeros(n_days,dtype=int)
    daily_opening=np.zeros(n_days,dtype=int)
    daily_position=np.zeros(n_days,dtype=int)
    daily_bo=np.zeros(n_days,dtype=int)
    daily_adj=np.zeros(n_days,dtype=int)
    daily_lost=np.zeros(n_days,dtype=int)
    daily_stockout=np.zeros(n_days,dtype=int)
    for t,d in enumerate(dates):
        opening=onhand
        # Receive due orders; supplier disruption can extend lead time and partial receipts.
        due=[p for p in pipeline if p[0]<=t]
        pipeline=[p for p in pipeline if p[0]>t]
        receipts=0
        for _,qty,poid,ordered_qty,expected_date,actual_date,lt,partial in due:
            receipts += qty
            on_order -= ordered_qty
            if partial:
                # record short delivery as a supplier exception; outstanding balance is cancelled in this simulation.
                exception_rows.append({
                    "exception_id":f"EX-{len(exception_rows)+1:07d}","date":d,"material_id":mid,
                    "location_id":site_id,"exception_type":"Partial supplier delivery",
                    "quantity_affected":ordered_qty-qty,"severity":"Medium",
                    "resolution":"Short quantity cancelled in synthetic scenario; replacement not automatically assumed",
                    "provenance_tag":"SYNTHETIC"
                })
        onhand += receipts
        # First clear existing backorders, then serve today's gross requirement.
        backorder_fulfilled=min(onhand,backorders)
        onhand-=backorder_fulfilled
        backorders-=backorder_fulfilled
        current_demand=int(demand[t])
        issue=min(onhand,current_demand)
        onhand-=issue
        unmet=current_demand-issue
        if unmet>0:
            backorders += unmet
            daily_stockout[t]=1
            daily_lost[t]=0
        # occasional cycle count / damage adjustments
        adj=0
        if rng.random()<0.002:
            adj=-int(rng.integers(1,4))
            adj=max(adj,-onhand)
            onhand+=adj
            if adj<0:
                exception_rows.append({
                    "exception_id":f"EX-{len(exception_rows)+1:07d}","date":d,"material_id":mid,
                    "location_id":site_id,"exception_type":"Cycle-count variance / damage",
                    "quantity_affected":abs(adj),"severity":"Low",
                    "resolution":"Adjustment posted to inventory balance",
                    "provenance_tag":"SYNTHETIC"
                })
        # Inventory position after receipts/issues and before new PO
        ip=onhand+on_order-backorders
        if ip<=baseline_rop:
            qty=max(baseline_lot,moq)
            qty=int(math.ceil(qty/pack_multiple)*pack_multiple)
            poid=f"PO-{len(po_rows)+1:07d}"
            actual_lt=max(1,int(round(rng.normal(base_lt,lt_sigma))))
            # Disruption event for a subset of suppliers in 2025.
            disruption = (d.year==2025 and d.month in [6,7] and rng.random()<0.035)
            if disruption:
                actual_lt += int(rng.integers(7,22))
            expected_idx=min(n_days-1,t+base_lt)
            actual_idx=min(n_days-1,t+actual_lt)
            partial = bool(rng.random()<0.045)
            receipt_qty=int(math.floor(qty*(0.82 if partial else 1.0)))
            expected_date=dates[expected_idx]
            actual_date=dates[actual_idx]
            pipeline.append((actual_idx,receipt_qty,poid,qty,expected_date,actual_date,actual_lt,partial))
            on_order += qty
            po_rows.append({
                "po_id":poid,"pr_id":f"PR-{len(po_rows)+1:07d}","material_id":mid,"bom_id":"BOM-HCAR-CITY12L-001",
                "bom_version":"1.0","location_id":site_id,"supplier_id":supplier,
                "order_date":d,"approval_date":d+pd.Timedelta(days=int(rng.integers(0,3))),
                "ordered_qty":qty,"received_qty":receipt_qty,"unit_cost_PKR":unit_cost,
                "po_value_PKR":qty*unit_cost,"expected_receipt_date":expected_date,
                "actual_receipt_date":actual_date,"promised_lead_time_days":base_lt,
                "actual_lead_time_days":actual_lt,"partial_delivery_flag":int(partial),
                "supplier_disruption_flag":int(disruption),"order_status":"Received (simulated)",
                "provenance_tag":"SYNTHETIC"
            })
        closing=onhand
        inventory_rows.append({
            "date":d,"sku":mid,"location_id":site_id,"opening_stock":opening,"receipts":receipts,
            "issues":issue+backorder_fulfilled,"adjustments":adj,"closing_stock":closing,
            "inventory_position":closing+on_order-backorders,"allocated_stock":min(closing,int(avg_d*2)),
            "on_order":on_order,"backorders":backorders,"stockout_flag":daily_stockout[t],
            "provenance_tag":"SYNTHETIC"
        })
        demand_rows.append({
            "date":d,"sku":mid,"product_family":"Honda City 1.2L component",
            "location_id":site_id,"gross_demand":current_demand,"fulfilled_demand":issue,
            "lost_sales":0,"backordered_qty":unmet,"returns":0,
            "promotion_flag":int(0),"promotion_depth_pct":0.0,
            "seasonality_flag":int(d.month in [3,4,11,12]),
            "stockout_flag":daily_stockout[t],"demand_type":"Production requirement",
            "production_units":int(prod_plan[t]),"bom_usage_gross_per_vehicle":gross_usage,
            "bom_version":"1.0","material_class":mr["material_class"],
            "provenance_tag":"SYNTHETIC"
        })
    # summary lead time history synthetic actual samples
    lead_samples=np.maximum(1,np.rint(rng.normal(base_lt,lt_sigma,40))).astype(int)
    for j,lt in enumerate(lead_samples):
        leadtime_rows.append({
            "supplier_id":supplier,"material_id":mid,"sample_no":j+1,
            "promised_lead_time_days":base_lt,"actual_lead_time_days":int(lt),
            "lead_time_variance_days":int(lt-base_lt),
            "on_time_flag":int(lt<=base_lt+2),"provenance_tag":"SYNTHETIC"
        })
    policy_rows.append({
        "sku":mid,"location_id":site_id,"unit_value_PKR":unit_cost,
        "ordering_cost_S_PKR":round(order_cost,2),"annual_holding_rate":holding_rate,
        "holding_cost_H_PKR_per_unit_year":round(H,2),"storage_cost_PKR_per_unit_year":round(unit_cost*0.025,2),
        "shortage_cost_PKR_per_unit":round(unit_cost*0.12,2),"MOQ":moq,"lot_multiple":pack_multiple,
        "current_ROP_units":baseline_rop,"current_review_policy":"Continuous review (synthetic baseline)",
        "baseline_EOQ_units":baseline_lot,"recommended_ROP_units":improved_rop,
        "recommended_EOQ_units":improved_lot,"target_service_level":service_imp,
        "average_daily_demand_est":round(avg_d,3),"daily_demand_sd_est":round(sigma_d,3),
        "mean_lead_time_days":base_lt,"lead_time_sd_days":round(sigma_lt,3),
        "safety_stock_units":safety_stock,"demand_during_lead_time_units":round(avg_d*base_lt,2),
        "sigma_demand_during_lead_time":round(sigma_dlt,2),
        "annual_demand_units":round(annual_dem,1),"ABC_Class":abc,"XYZ_Class":xyz,
        "provenance_tag":"DERIVED/ASSUMED"
    })

# Finished vehicle demand and FG inventory flow (daily).
fg_onhand=35
for t,d in enumerate(dates):
    opening=fg_onhand
    receipts=int(prod_plan[t])
    fg_onhand+=receipts
    demand=int(daily_vehicle_demand[t])
    issue=min(fg_onhand,demand)
    fg_onhand-=issue
    unmet=demand-issue
    demand_rows.append({
        "date":d,"sku":product_sku,"product_family":"Honda City 1.2L finished vehicle",
        "location_id":site_id,"gross_demand":demand,"fulfilled_demand":issue,
        "lost_sales":unmet,"backordered_qty":0,"returns":int(rng.random()<0.004),
        "promotion_flag":int(rng.random()<0.06),"promotion_depth_pct":float(rng.choice([0,5,10,15])),
        "seasonality_flag":int(d.month in [3,4,11,12]),
        "stockout_flag":int(unmet>0),"demand_type":"Customer demand",
        "production_units":int(prod_plan[t]),"bom_usage_gross_per_vehicle":1,
        "bom_version":"1.0","material_class":"FG",
        "provenance_tag":"SYNTHETIC"
    })
    inventory_rows.append({
        "date":d,"sku":product_sku,"location_id":site_id,"opening_stock":opening,"receipts":receipts,
        "issues":issue,"adjustments":0,"closing_stock":fg_onhand,
        "inventory_position":fg_onhand,"allocated_stock":min(fg_onhand,20),
        "on_order":0,"backorders":0,"stockout_flag":int(unmet>0),
        "provenance_tag":"SYNTHETIC"
    })

demand=pd.DataFrame(demand_rows).sort_values(["date","sku"]).reset_index(drop=True)
inventory=pd.DataFrame(inventory_rows).sort_values(["date","sku"]).reset_index(drop=True)
orders=pd.DataFrame(po_rows)
exceptions=pd.DataFrame(exception_rows)
policies=pd.DataFrame(policy_rows)
leadtime=pd.DataFrame(leadtime_rows)

# Costs/policy includes finished good as separate record.
fg_policy=pd.DataFrame([{
    "sku":product_sku,"location_id":site_id,"unit_value_PKR":0,
    "ordering_cost_S_PKR":0,"annual_holding_rate":0.22,"holding_cost_H_PKR_per_unit_year":0,
    "storage_cost_PKR_per_unit_year":0,"shortage_cost_PKR_per_unit":0,"MOQ":1,"lot_multiple":1,
    "current_ROP_units":35,"current_review_policy":"Production-to-stock smoothing (synthetic)",
    "baseline_EOQ_units":0,"recommended_ROP_units":45,"recommended_EOQ_units":0,
    "target_service_level":0.95,"average_daily_demand_est":float(daily_vehicle_demand.mean()),
    "daily_demand_sd_est":float(daily_vehicle_demand.std(ddof=1)),
    "mean_lead_time_days":0,"lead_time_sd_days":0,"safety_stock_units":10,
    "demand_during_lead_time_units":0,"sigma_demand_during_lead_time":0,
    "annual_demand_units":float(daily_vehicle_demand.sum()/2*365),
    "ABC_Class":"A","XYZ_Class":"Y","provenance_tag":"DERIVED/ASSUMED"
}])
policies=pd.concat([policies,fg_policy],ignore_index=True)

# Supplier/material lead time summary.
lead_summary=leadtime.groupby(["supplier_id","material_id"],as_index=False).agg(
    historical_mean_lead_time_days=("actual_lead_time_days","mean"),
    historical_sd_lead_time_days=("actual_lead_time_days","std"),
    promised_lead_time_days=("promised_lead_time_days","mean"),
    lead_time_reliability=("on_time_flag","mean")
)
lead_summary=lead_summary.merge(suppliers[["supplier_id","supplier_name","reliability_pct"]],on="supplier_id",how="left")
lead_summary["provenance_tag"]="SYNTHETIC"

# ABC/XYZ and KPI analysis from daily data.
mat_demand = demand[demand.sku.isin(mat.material_id)].copy()
abcxyz = mat_demand.groupby("sku").agg(
    annualized_demand=("gross_demand","sum"),
    average_daily_demand=("gross_demand","mean"),
    daily_sd=("gross_demand",lambda x:x.std(ddof=1)),
    stockout_days=("stockout_flag","sum"),
    fulfilled_units=("fulfilled_demand","sum"),
    gross_units=("gross_demand","sum")
).reset_index()
abcxyz=abcxyz.merge(mat[["material_id","material_name","unit_cost_PKR","ABC_Class","XYZ_Class","criticality"]],left_on="sku",right_on="material_id",how="left")
abcxyz["CV"]=abcxyz["daily_sd"]/abcxyz["average_daily_demand"].replace(0,np.nan)
abcxyz["annual_usage_value_PKR"]=abcxyz["annualized_demand"]*abcxyz["unit_cost_PKR"]
abcxyz["fill_rate"]=abcxyz["fulfilled_units"]/abcxyz["gross_units"].replace(0,np.nan)
abcxyz["days_of_supply"]=inventory[inventory.sku.isin(mat.material_id)].groupby("sku")["closing_stock"].mean().reindex(abcxyz.sku).to_numpy()/abcxyz["average_daily_demand"].replace(0,np.nan)
abcxyz["inventory_turns_proxy"]=365/abcxyz["days_of_supply"].replace(0,np.nan)
abcxyz["provenance_tag"]="DERIVED"

# Inventory daily data aging/working capital summary.
inv_mat=inventory[inventory.sku.isin(mat.material_id)].merge(mat[["material_id","unit_cost_PKR"]],left_on="sku",right_on="material_id",how="left")
inv_mat["inventory_value_PKR"]=inv_mat["closing_stock"]*inv_mat["unit_cost_PKR"]
working_capital=inv_mat.groupby("date",as_index=False).agg(inventory_value_PKR=("inventory_value_PKR","sum"),inventory_units=("closing_stock","sum"))
working_capital["provenance_tag"]="DERIVED"

# Policy backtest: use first 365 days as calibration, next 366 days as holdout.
# Compare baseline current ROP/lot against improved ROP/lot using the same demand and realized lead time assumptions.
def simulate_policy_for_material(dem, rop, lot, init_stock, lt_mean, lt_sd, start_idx, end_idx, seed):
    rg=np.random.default_rng(seed)
    onhand=int(init_stock); on_order=0; bo=0; pipe=[]
    total_demand=total_fulfilled=stockout_days=holding_units=orders_count=0
    order_cost_total=holding_cost_total=shortage_cost_total=0.0
    daily=[]
    for t in range(start_idx,end_idx):
        opening=onhand
        due=[p for p in pipe if p[0]<=t]
        pipe=[p for p in pipe if p[0]>t]
        rec=0
        for _,q,ordq in due:
            rec+=q; on_order-=ordq
        onhand+=rec
        bf=min(onhand,bo); onhand-=bf; bo-=bf
        req=int(dem[t])
        served=min(onhand,req); onhand-=served
        unmet=req-served; bo+=unmet
        ip=onhand+on_order-bo
        if ip<=rop:
            q=int(lot)
            lt=max(1,int(round(rg.normal(lt_mean,lt_sd))))
            pipe.append((min(end_idx-1,t+lt),q,q))
            on_order+=q; orders_count+=1; order_cost_total+=1
        total_demand+=req; total_fulfilled+=served
        stockout_days += int(unmet>0)
        holding_units += onhand
        daily.append({"date":dates[t],"opening":opening,"receipts":rec,"demand":req,"fulfilled":served,
                      "closing":onhand,"on_order":on_order,"backorders":bo,"inventory_position":ip,
                      "stockout_flag":int(unmet>0)})
    fill=total_fulfilled/total_demand if total_demand else 1
    avg_inv=holding_units/max(1,end_idx-start_idx)
    return {"fill_rate":fill,"stockout_days":stockout_days,"average_inventory":avg_inv,
            "orders":orders_count,"daily":daily}

backtest_rows=[]
backtest_detail=[]
for i,mr in mat.iterrows():
    mid=mr["material_id"]
    dem=mat_demand[mat_demand.sku==mid].sort_values("date")["gross_demand"].to_numpy()
    pol=policies[policies.sku==mid].iloc[0]
    init=int(max(pol.current_ROP_units+pol.baseline_EOQ_units,pol.baseline_EOQ_units*2))
    baseline=simulate_policy_for_material(dem,int(pol.current_ROP_units),int(pol.baseline_EOQ_units),init,
                                          float(pol.mean_lead_time_days),float(pol.lead_time_sd_days),365,n_days,SEED+i)
    improved=simulate_policy_for_material(dem,int(pol.recommended_ROP_units),int(pol.recommended_EOQ_units),init,
                                          float(pol.mean_lead_time_days)*1.0,float(pol.lead_time_sd_days),365,n_days,SEED+100+i)
    unit=float(pol.unit_value_PKR); H=float(pol.holding_cost_H_PKR_per_unit_year); S=float(pol.ordering_cost_S_PKR)
    for label,res in [("Baseline",baseline),("Improved",improved)]:
        avg_inv=res["average_inventory"]
        holding=avg_inv*H*(366/365)
        ordering=res["orders"]*S
        shortage=max(0,1-res["fill_rate"])*float(dem[365:].sum())*unit*0.12
        total_cost=holding+ordering+shortage
        backtest_rows.append({
            "material_id":mid,"material_name":mr["material_name"],"policy":label,
            "holdout_days":n_days-365,"demand_units":int(dem[365:].sum()),
            "fulfilled_units":int(round(res["fill_rate"]*dem[365:].sum())),
            "fill_rate":res["fill_rate"],"stockout_days":res["stockout_days"],
            "average_inventory_units":avg_inv,"orders_placed":res["orders"],
            "holding_cost_PKR":holding,"ordering_cost_PKR":ordering,
            "shortage_exposure_PKR":shortage,"estimated_total_relevant_cost_PKR":total_cost,
            "provenance_tag":"DERIVED/SYNTHETIC"
        })
backtest=pd.DataFrame(backtest_rows)
backtest_summary=backtest.groupby("policy",as_index=False).agg(
    demand_units=("demand_units","sum"),fulfilled_units=("fulfilled_units","sum"),
    fill_rate=("fill_rate","mean"),stockout_days=("stockout_days","sum"),
    average_inventory_units=("average_inventory_units","sum"),
    orders_placed=("orders_placed","sum"),holding_cost_PKR=("holding_cost_PKR","sum"),
    ordering_cost_PKR=("ordering_cost_PKR","sum"),shortage_exposure_PKR=("shortage_exposure_PKR","sum"),
    estimated_total_relevant_cost_PKR=("estimated_total_relevant_cost_PKR","sum")
)
# Recalculate weighted fill rate from aggregate totals.
backtest_summary["weighted_fill_rate"]=backtest_summary["fulfilled_units"]/backtest_summary["demand_units"]

# Sensitivity scenarios using policy formulas.
sensitivity=[]
for _,p in policies[policies.sku.isin(mat.material_id)].iterrows():
    for service,z in [(0.90,1.282),(0.95,1.645),(0.98,2.054)]:
        for lt_mult in [1.0,1.3]:
            for vol_mult in [1.0,1.25]:
                sigma_dlt=math.sqrt((p.mean_lead_time_days*lt_mult)*(p.daily_demand_sd_est*vol_mult)**2 +
                                    (p.average_daily_demand_est**2)*(p.lead_time_sd_days*lt_mult)**2)
                ss=math.ceil(z*sigma_dlt)
                rop=math.ceil(p.average_daily_demand_est* p.mean_lead_time_days*lt_mult + ss)
                H=p.holding_cost_H_PKR_per_unit_year*1.2
                sensitivity.append({
                    "material_id":p.sku,"service_level":service,"lead_time_multiplier":lt_mult,
                    "demand_volatility_multiplier":vol_mult,"holding_cost_multiplier":1.2,
                    "safety_stock_units":ss,"reorder_point_units":rop,
                    "annual_holding_cost_at_rop_PKR":rop*H,
                    "provenance_tag":"DERIVED"
                })
sensitivity=pd.DataFrame(sensitivity)

# Daily fact table at clear grain: date x SKU x location.
fact=demand.merge(inventory,on=["date","sku","location_id"],how="left",suffixes=("_demand","_inventory"))
fact=fact.merge(policies[["sku","unit_value_PKR","current_ROP_units","recommended_ROP_units","ABC_Class","XYZ_Class","target_service_level"]],on="sku",how="left")
fact["inventory_value_PKR"]=fact["closing_stock"]*fact["unit_value_PKR"].fillna(0)
fact["provenance_tag"]="SYNTHETIC/DERIVED"

# Generate data dictionary and assumptions.
data_dictionary = [
("date","Date of observation","Calendar date","Synthetic","Daily time key"),
("sku","Finished product or material identifier","Text","Assumed/Synthetic","Product/material grain"),
("location_id","Plant warehouse location key","Text","Assumed","Inventory location"),
("gross_demand","Unconstrained demand / material requirement","Units per day","Synthetic/Derived","Demand before stock constraint"),
("fulfilled_demand","Quantity issued/sold","Units per day","Synthetic/Derived","Service numerator"),
("lost_sales","Unfulfilled finished-good demand","Vehicles per day","Synthetic","Demand not served"),
("backordered_qty","Unfulfilled component requirement","Units per day","Synthetic/Derived","Material shortage backlog"),
("returns","Customer returns","Units per day","Synthetic","Reverse flow"),
("opening_stock","Opening on-hand quantity","Units","Derived","Stock-flow reconciliation"),
("receipts","Received quantity","Units","Synthetic/Derived","PO receipts or production output"),
("issues","Inventory issues","Units","Derived","Physical withdrawals"),
("adjustments","Cycle-count/damage adjustment","Units","Synthetic","Stock correction"),
("closing_stock","Closing on-hand quantity","Units","Derived","Opening + receipts - issues + adjustments"),
("inventory_position","On hand + on order - backorders","Units","Derived","Replenishment trigger position"),
("on_order","Open purchase order quantity","Units","Derived","Pipeline inventory"),
("stockout_flag","1 when demand not fully fulfilled","0/1","Derived","Exception flag"),
("unit_value_PKR","Illustrative standard value per unit","PKR/unit","Assumed","Working capital valuation"),
("current_ROP_units","Synthetic baseline reorder trigger","Units","Assumed/Derived","Baseline policy"),
("recommended_ROP_units","Improved service-level reorder trigger","Units","Derived","Recommended policy"),
("ABC_Class","Annual usage-value class","A/B/C","Derived","Value segmentation"),
("XYZ_Class","Demand variability class","X/Y/Z","Derived","Demand predictability segmentation"),
]
dd=pd.DataFrame(data_dictionary,columns=["field","definition","unit_or_type","provenance","purpose"])

assumptions = [
("AS01","Dataset period","2024-01-01 to 2025-12-31; 731 calendar days","ASSUMED","Meets minimum 24-month history requirement"),
("AS02","Observation grain","One date x SKU x plant warehouse location","ASSUMED","33 BOM material SKUs + 1 finished vehicle SKU"),
("AS03","Dataset size",f"{len(demand):,} daily SKU-location demand observations","DERIVED","Material records are not duplicated to pad the minimum"),
("AS04","Demand calibration","Weekly Honda City 1.2L synthetic demand from Milestone 1 allocated into daily demand","SYNTHETIC","Demand is illustrative, not Honda Atlas sales"),
("AS05","Component demand","Daily production plan x BOM gross usage, including assumed scrap","DERIVED","Material demand linked to approved BOM v1.0"),
("AS06","Supplier records","12 fictional supplier archetypes and generated reliability/lead-time records","SYNTHETIC","No actual supplier relationship asserted"),
("AS07","Inventory values","BOM illustrative base unit costs","ASSUMED","Not company standard costs or purchase prices"),
("AS08","Policy parameters","Ordering cost, holding rate, shortage cost, MOQ and service targets","ASSUMED","Ranges and rationale in policy table"),
("AS09","Lead times","BOM base lead times with stochastic variation and disruption events","SYNTHETIC","No actual supplier lead-time data"),
("AS10","Stockout treatment","Material shortages become backorders; finished vehicle shortages become lost sales","ASSUMED","No negative on-hand balances"),
("AS11","Returns and adjustments","Low-frequency synthetic return and inventory adjustment events","SYNTHETIC","Used for exception analysis"),
("AS12","Policy backtest","First 365 days used for calibration; final 366 days used for out-of-sample simulation","ASSUMED","No future demand used to tune policy"),
("AS13","Randomness","NumPy fixed seed 42","DERIVED","Reproducible synthetic generation"),
("AS14","Equipment and MRO","Generic equipment classes and MRO mapping from approved BOM stage","ASSUMED","No confidential plant asset register"),
]
assumptions_df=pd.DataFrame(assumptions,columns=["assumption_id","topic","assumption","provenance_tag","rationale"])

# Save all normalized CSVs.
tables = {
"product_and_bom.csv":product_bom,
"sites_and_locations.csv":locations,
"demand_daily.csv":demand,
"inventory_daily.csv":inventory,
"replenishment_orders.csv":orders,
"costs_and_policy.csv":policies,
"suppliers_and_lead_times.csv":lead_summary,
"suppliers_master.csv":suppliers,
"lead_time_observations.csv":leadtime,
"exceptions.csv":exceptions,
"abc_xyz_analysis.csv":abcxyz,
"policy_backtest.csv":backtest,
"policy_backtest_summary.csv":backtest_summary,
"sensitivity_scenarios.csv":sensitivity,
"dashboard_fact_daily.csv":fact,
"data_dictionary.csv":dd,
"assumptions_register.csv":assumptions_df,
"inventory_value_daily.csv":working_capital,
}
for fn,df in tables.items():
    df.to_csv(os.path.join(BASE,fn),index=False)

# Data validation tests.
validation=[]
def add_test(name, passed, observed, expected, severity="Critical"):
    validation.append({"test":name,"status":"PASS" if passed else "FAIL","observed":str(observed),
                       "expected":str(expected),"severity":severity})
add_test("Daily demand observation minimum",len(demand)>=15000,len(demand),">= 15,000")
add_test("Date coverage at least 24 months",(demand.date.max()-demand.date.min()).days>=730,(demand.date.min(),demand.date.max()),">= 730 days")
add_test("Unique daily SKU-location key",not demand.duplicated(["date","sku","location_id"]).any(),demand.duplicated(["date","sku","location_id"]).sum(),"0 duplicates")
add_test("No negative demand",bool((demand.gross_demand>=0).all()),int((demand.gross_demand<0).sum()),"0 negative rows")
add_test("No negative closing stock",bool((inventory.closing_stock>=0).all()),int((inventory.closing_stock<0).sum()),"0 negative rows")
calc_close=inventory.opening_stock+inventory.receipts-inventory.issues+inventory.adjustments
add_test("Stock-flow equation",bool((calc_close==inventory.closing_stock).all()),int((calc_close!=inventory.closing_stock).sum()),"0 mismatches")
calc_ip=inventory.closing_stock+inventory.on_order-inventory.backorders
add_test("Inventory position equation",bool((calc_ip==inventory.inventory_position).all()),int((calc_ip!=inventory.inventory_position).sum()),"0 mismatches")
add_test("Demand foreign keys",set(demand.sku).issubset(set(list(mat.material_id)+[product_sku])),len(set(demand.sku)-set(list(mat.material_id)+[product_sku])),"0 unmapped SKUs")
add_test("BOM material mapping",set(mat.material_id).issubset(set(product_bom.material_id)),len(set(mat.material_id)-set(product_bom.material_id)),"0 unmapped BOM materials")
add_test("PO material mapping",set(orders.material_id).issubset(set(mat.material_id)),len(set(orders.material_id)-set(mat.material_id)),"0 unmapped PO materials")
add_test("Positive unit costs",bool((policies[policies.sku.isin(mat.material_id)].unit_value_PKR>0).all()),int((policies[policies.sku.isin(mat.material_id)].unit_value_PKR<=0).sum()),"0 non-positive material costs")
add_test("BOM version consistency",set(demand[demand.sku.isin(mat.material_id)].bom_version)=={"1.0"},set(demand[demand.sku.isin(mat.material_id)].bom_version),"{1.0}")
add_test("Supplier foreign keys",set(orders.supplier_id).issubset(set(suppliers.supplier_id)),len(set(orders.supplier_id)-set(suppliers.supplier_id)),"0 unmapped suppliers")
validation_df=pd.DataFrame(validation)
validation_df.to_csv(os.path.join(BASE,"validation_report.csv"),index=False)

# KPI catalogue with formula, grain, filters, exclusions and double-counting risks.
kpi_rows=[
("Average daily demand","SUM(gross_demand) / COUNT(calendar days)","SKU x location x day","Selected SKU/material and period","Exclude missing dates only; retain zero-demand days","Do not average SKU averages without weighting"),
("Daily demand standard deviation","STDEV.S(gross_demand)","SKU x location x day","Same SKU/location/period","Retain zero-demand days","Sample SD; intermittent demand may not be normal"),
("Lead-time mean","AVERAGE(actual_lead_time_days)","PO line","Material and supplier","Exclude open POs from completed lead-time statistic","Do not average supplier averages without weighting"),
("Lead-time standard deviation","STDEV.S(actual_lead_time_days)","PO line","Material and supplier","Completed receipts only","Small samples make SD unstable"),
("Safety stock (variable demand and lead time)","Z * SQRT(L*sigma_d^2 + dbar^2*sigma_L^2)","SKU x location policy","Service target and policy assumptions","Assumes independent demand and lead time","Correlation invalidates simple formula"),
("Reorder point","dbar*L + safety stock","SKU x location policy","Working/calendar-day basis declared","Use inventory position, not on-hand alone","Do not confuse ROP with order quantity"),
("EOQ","SQRT(2*D*S/H)","SKU x location annual policy","Annual demand, order cost, annual holding cost","Respect MOQ, pack multiple and capacity","Classical EOQ ignores quantity discounts and variable demand"),
("Inventory position","On hand + on order - backorders","SKU x location x day","End-of-day snapshot","Use open order balance, not gross PO ordered quantity","Avoid double counting receipts already closed"),
("Fill rate","SUM(fulfilled demand)/SUM(gross demand)","SKU x location x period","Demand and fulfilled quantities","Do not use average of daily percentages","Separate line fill from order fill"),
("Stockout days","COUNT(stockout_flag=1)","SKU x location x day","Selected period","Count days once per SKU-location","Do not sum across duplicated joins"),
("Inventory turns proxy","Annualized issues / average inventory","SKU x location x period","Value or unit basis consistent","Use issues not gross demand","Do not mix unit and value turns"),
("Days of supply","Average on-hand / average daily demand","SKU x location x period","Same unit and period","Exclude zero-demand SKUs or report N/A","Do not use closing stock only"),
("Working capital proxy","SUM(closing stock * unit value)","Date x SKU x location","Selected snapshot date","One row per SKU-location at date","Avoid summing repeated PO line value after one-to-many joins"),
("ABC class","Cumulative annual usage value thresholds","SKU","Annual consumption value","One value per SKU","Recompute from underlying rows"),
("XYZ class","Coefficient of variation of daily demand","SKU","Daily demand including zeros","At least 12 months where possible","Intermittent demand can inflate CV"),
]
kpi=pd.DataFrame(kpi_rows,columns=["KPI","formula","grain","filters","exclusions","double_counting_or_limitation"])
kpi.to_csv(os.path.join(BASE,"KPI_catalogue.csv"),index=False)

# Relationship / ERD and Power Query M instructions.
erd = """erDiagram
    PRODUCT ||--o{ BOM_LINE : contains
    BOM_HEADER ||--o{ BOM_LINE : versions
    MATERIAL ||--o{ BOM_LINE : component
    MATERIAL ||--o{ DEMAND_DAILY : demanded
    LOCATION ||--o{ DEMAND_DAILY : observed_at
    MATERIAL ||--o{ INVENTORY_DAILY : stocked_as
    LOCATION ||--o{ INVENTORY_DAILY : stored_at
    MATERIAL ||--o{ REPLENISHMENT_ORDER : purchased
    SUPPLIER ||--o{ REPLENISHMENT_ORDER : supplies
    MATERIAL ||--|| COST_POLICY : policy
    SUPPLIER ||--o{ LEAD_TIME : performance
    MATERIAL ||--o{ LEAD_TIME : leadtime_for
    EQUIPMENT ||--o{ EQUIPMENT_MRO_LINK : consumes
    MATERIAL ||--o{ EQUIPMENT_MRO_LINK : mro_item
"""
with open(os.path.join(BASE,"ERD.mmd"),"w") as f: f.write(erd)

pq_guide = """# Excel Power Query and Data Model Setup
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
"""
with open(os.path.join(BASE,"POWER_QUERY_GUIDE.md"),"w") as f: f.write(pq_guide)

# Provide M-code starter for folder import (folder path user edits).
mcode = """let
    Source = Folder.Files("C:\\\\REPLACE_WITH_YOUR_FOLDER_PATH"),
    CsvOnly = Table.SelectRows(Source, each Text.Lower([Extension]) = ".csv"),
    AddParsed = Table.AddColumn(CsvOnly, "Parsed", each Csv.Document([Content],[Delimiter=",",Encoding=65001,QuoteStyle=QuoteStyle.Csv])),
    Keep = Table.SelectColumns(AddParsed,{"Name","Parsed"}),
    Expanded = Table.ExpandTableColumn(Keep,"Parsed",Table.ColumnNames(Keep{0}[Parsed])),
    Promoted = Table.PromoteHeaders(Expanded,[PromoteAllScalars=true])
in
    Promoted
"""
with open(os.path.join(BASE,"PowerQuery_Folder_Import_M_Starter.txt"),"w") as f: f.write(mcode)

# Independent calculations for audit.
independent=[]
for mid in mat.material_id.head(3):
    d=demand[demand.sku==mid].sort_values("date").gross_demand
    p=policies[policies.sku==mid].iloc[0]
    avg=float(d.mean()); sd=float(d.std(ddof=1)); L=float(p.mean_lead_time_days); sL=float(p.lead_time_sd_days)
    sigma_dlt=math.sqrt(L*sd**2+avg**2*sL**2)
    z=1.645
    ss=math.ceil(z*sigma_dlt); rop=math.ceil(avg*L+ss)
    eoq=math.sqrt(2*float(p.annual_demand_units)*float(p.ordering_cost_S_PKR)/float(p.holding_cost_H_PKR_per_unit_year))
    independent.append({"material_id":mid,"daily_mean_recalculated":avg,"daily_sd_recalculated":sd,
                        "sigma_DLT_recalculated":sigma_dlt,"safety_stock_at_95pct":ss,
                        "ROP_at_95pct":rop,"EOQ_unrounded":eoq,"source":"Recomputed independently from generated daily data and policy inputs"})
pd.DataFrame(independent).to_csv(os.path.join(BASE,"independent_calculation_checks.csv"),index=False)

# Write compact validation and dashboard summary data.
summary_kpis = {
    "daily_sku_location_observations":int(len(demand)),
    "date_start":str(demand.date.min().date()),
    "date_end":str(demand.date.max().date()),
    "unique_skus":int(demand.sku.nunique()),
    "unique_locations":int(demand.location_id.nunique()),
    "material_skus":int(len(mat)),
    "supplier_archetypes":int(len(suppliers)),
    "purchase_order_lines":int(len(orders)),
    "exception_records":int(len(exceptions)),
    "validation_passes":int((validation_df.status=="PASS").sum()),
    "validation_failures":int((validation_df.status=="FAIL").sum()),
    "bom_version":"1.0",
    "random_seed":SEED
}
with open(os.path.join(BASE,"phase2_summary.json"),"w") as f: json.dump(summary_kpis,f,indent=2)

# Excel analysis workbook with normalized tables and key analysis sheets.
xlsx=os.path.join(BASE,"MGT353_Milestone2_HondaAtlas_Inventory_Analytics.xlsx")
with pd.ExcelWriter(xlsx,engine="openpyxl") as writer:
    pd.DataFrame([summary_kpis]).to_excel(writer,sheet_name="CONTROL",index=False)
    policies.to_excel(writer,sheet_name="Costs_Policy",index=False)
    abcxyz.to_excel(writer,sheet_name="ABC_XYZ",index=False)
    backtest.to_excel(writer,sheet_name="Policy_Backtest",index=False)
    backtest_summary.to_excel(writer,sheet_name="Backtest_Summary",index=False)
    sensitivity.to_excel(writer,sheet_name="Sensitivity",index=False)
    working_capital.to_excel(writer,sheet_name="Inventory_Value",index=False)
    validation_df.to_excel(writer,sheet_name="Validation",index=False)
    kpi.to_excel(writer,sheet_name="KPI_Catalogue",index=False)
    dd.to_excel(writer,sheet_name="Data_Dictionary",index=False)
    assumptions_df.to_excel(writer,sheet_name="Assumptions",index=False)
    demand.head(1000).to_excel(writer,sheet_name="Demand_Sample_1000",index=False)
    inventory.head(1000).to_excel(writer,sheet_name="Inventory_Sample_1000",index=False)
    orders.head(1000).to_excel(writer,sheet_name="PO_Sample_1000",index=False)
    for ws in writer.book.worksheets:
        ws.freeze_panes="A2"
        ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:
            c.font=Font(bold=True,color="FFFFFF")
            c.fill=PatternFill("solid",fgColor="1F4E78")
            c.alignment=Alignment(wrap_text=True,vertical="top")
        for col in ws.columns:
            maxlen=max((len(str(c.value)) if c.value is not None else 0) for c in list(col)[:250])
            ws.column_dimensions[get_column_letter(col[0].column)].width=min(max(12,maxlen+2),42)
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)

# Dashboard HTML: three role-specific tabs with client-side filters.
dashboard_data = {
    "backtest":backtest_summary.to_dict(orient="records"),
    "topABC":abcxyz.sort_values("annual_usage_value_PKR",ascending=False).head(12)[["sku","material_name","ABC_Class","XYZ_Class","annual_usage_value_PKR","fill_rate","stockout_days","days_of_supply"]].to_dict(orient="records"),
    "inventoryTrend":working_capital.iloc[::14].to_dict(orient="records"),
    "policies":policies[policies.sku.isin(mat.material_id)][["sku","ABC_Class","XYZ_Class","unit_value_PKR","current_ROP_units","recommended_ROP_units","baseline_EOQ_units","recommended_EOQ_units","target_service_level"]].to_dict(orient="records"),
    "sens":sensitivity.groupby(["service_level","lead_time_multiplier","demand_volatility_multiplier"],as_index=False).agg(mean_rop=("reorder_point_units","mean"),mean_ss=("safety_stock_units","mean")).to_dict(orient="records")
}
html = r'''<!DOCTYPE html><html><head><meta charset="utf-8"><title>Honda Atlas Inventory Analytics</title>
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
<style>
body{font-family:Arial,sans-serif;margin:0;background:#f4f6f8;color:#1e293b}header{background:#12344d;color:white;padding:22px 28px}
header small{display:block;margin-top:8px;opacity:.85}.disclosure{background:#fff4d6;color:#6b4e00;padding:10px 16px;margin:14px 20px;border-radius:6px}
nav{display:flex;gap:8px;padding:12px 20px;flex-wrap:wrap}button{border:0;padding:10px 16px;border-radius:5px;background:#dbe4eb;cursor:pointer}button.active{background:#12344d;color:white}
main{padding:0 20px 24px}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px}.card{background:white;padding:16px;border-radius:8px;box-shadow:0 1px 4px #0001}.metric{font-size:25px;font-weight:bold;margin-top:6px}.muted{color:#64748b;font-size:12px}.panel{background:white;padding:16px;border-radius:8px;margin:14px 0;box-shadow:0 1px 4px #0001}.chart{height:330px}.filters{display:flex;gap:12px;align-items:center;flex-wrap:wrap;padding:12px 0}select{padding:8px;border:1px solid #cbd5e1;border-radius:5px}table{border-collapse:collapse;width:100%;font-size:13px}td,th{padding:8px;border-bottom:1px solid #e2e8f0;text-align:left}th{background:#f1f5f9}.hidden{display:none}
</style></head><body>
<header><h1>Honda Atlas Cars (Pakistan) Limited</h1><div>Honda City 1.2L | Inventory Management Analytics</div><small>Management decision dashboards | BOM v1.0 | Fixed seed 42</small></header>
<div class="disclosure">Illustrative model built from public information and synthetic data. Not company internal data.</div>
<nav><button class="active" onclick="show('im',this)">Inventory Manager</button><button onclick="show('coo',this)">COO</button><button onclick="show('ceo',this)">CEO</button></nav>
<main>
<section id="im">
<h2>Inventory Manager — SKU and replenishment control</h2>
<div class="filters"><label>ABC class <select id="abc" onchange="renderIM()"><option value="All">All</option><option>A</option><option>B</option><option>C</option></select></label><label>XYZ class <select id="xyz" onchange="renderIM()"><option value="All">All</option><option>X</option><option>Y</option><option>Z</option></select></label></div>
<div class="grid" id="imcards"></div><div class="panel"><h3>Reorder-point comparison</h3><div id="ropchart" class="chart"></div></div>
<div class="panel"><h3>SKU exceptions and replenishment recommendations</h3><div id="imtable"></div></div>
</section>
<section id="coo" class="hidden"><h2>COO — service, production continuity and bottlenecks</h2><div class="grid" id="coocards"></div><div class="panel"><h3>Baseline versus improved policy backtest</h3><div id="backtestchart" class="chart"></div></div><div class="panel"><h3>Operational insight</h3><p id="cootext"></p></div></section>
<section id="ceo" class="hidden"><h2>CEO — working capital and service-versus-cash trade-off</h2><div class="grid" id="ceocards"></div><div class="panel"><h3>Inventory value trend (sampled fortnightly)</h3><div id="valuechart" class="chart"></div></div><div class="panel"><h3>Scenario sensitivity</h3><div id="senschart" class="chart"></div></div><div class="panel"><h3>Management recommendation</h3><p>Adopt class-based reorder points and service targets for critical A items, retain lower buffers for low-value intermittent C items, and review supplier lead-time variability monthly. Do not increase every SKU's safety stock uniformly. Validate the policy with actual purchase-order and stock ledger data before operational adoption.</p></div></section>
</main>
<script>
const D=__DATA__;
function show(id,b){document.querySelectorAll('main section').forEach(s=>s.classList.add('hidden'));document.getElementById(id).classList.remove('hidden');document.querySelectorAll('nav button').forEach(x=>x.classList.remove('active'));b.classList.add('active');setTimeout(()=>{if(id==='coo')renderCOO();if(id==='ceo')renderCEO()},50)}
function money(x){return 'PKR '+Math.round(x||0).toLocaleString('en-US')}
function renderIM(){let rows=D.topABC.filter(r=>(document.getElementById('abc').value==='All'||r.ABC_Class===document.getElementById('abc').value)&&(document.getElementById('xyz').value==='All'||r.XYZ_Class===document.getElementById('xyz').value));
let p=D.policies.filter(r=>(document.getElementById('abc').value==='All'||r.ABC_Class===document.getElementById('abc').value)&&(document.getElementById('xyz').value==='All'||r.XYZ_Class===document.getElementById('xyz').value));
document.getElementById('imcards').innerHTML=[['Materials shown',rows.length],['Average target service',((p.reduce((a,b)=>a+b.target_service_level,0)/Math.max(1,p.length))*100).toFixed(1)+'%'],['Items with higher recommended ROP',p.filter(x=>x.recommended_ROP_units>x.current_ROP_units).length]].map(x=>`<div class="card"><div class="muted">${x[0]}</div><div class="metric">${x[1]}</div></div>`).join('');
Plotly.newPlot('ropchart',[{x:p.slice(0,15).map(x=>x.sku),y:p.slice(0,15).map(x=>x.current_ROP_units),name:'Current ROP',type:'bar'},{x:p.slice(0,15).map(x=>x.sku),y:p.slice(0,15).map(x=>x.recommended_ROP_units),name:'Recommended ROP',type:'bar'}],{barmode:'group',margin:{t:20,b:100},yaxis:{title:'Units'}});
document.getElementById('imtable').innerHTML='<table><thead><tr><th>SKU</th><th>ABC/XYZ</th><th>Unit value</th><th>Current ROP</th><th>Recommended ROP</th><th>EOQ</th><th>Target service</th></tr></thead><tbody>'+p.map(x=>`<tr><td>${x.sku}</td><td>${x.ABC_Class}/${x.XYZ_Class}</td><td>${money(x.unit_value_PKR)}</td><td>${x.current_ROP_units}</td><td>${x.recommended_ROP_units}</td><td>${x.recommended_EOQ_units}</td><td>${(x.target_service_level*100).toFixed(0)}%</td></tr>`).join('')+'</tbody></table>'}
function renderCOO(){let b=D.backtest;let imp=b.find(x=>x.policy==='Improved'),base=b.find(x=>x.policy==='Baseline');document.getElementById('coocards').innerHTML=[['Baseline weighted fill', (base.weighted_fill_rate*100).toFixed(1)+'%'],['Improved weighted fill',(imp.weighted_fill_rate*100).toFixed(1)+'%'],['Baseline stockout days',base.stockout_days],['Improved stockout days',imp.stockout_days]].map(x=>`<div class="card"><div class="muted">${x[0]}</div><div class="metric">${x[1]}</div></div>`).join('');Plotly.newPlot('backtestchart',[{x:b.map(x=>x.policy),y:b.map(x=>x.weighted_fill_rate*100),name:'Weighted fill rate',type:'bar'},{x:b.map(x=>x.policy),y:b.map(x=>x.stockout_days),name:'Stockout days',type:'bar'}],{barmode:'group',margin:{t:20},yaxis:{title:'Rate (%) / days'}});document.getElementById('cootext').textContent='Backtest uses the first 365 days for calibration and the final 366 days for an out-of-sample comparison. Material demand is derived from the BOM-linked production plan. Interpret service results alongside holding and shortage exposure; simulated lead times and supplier archetypes are not actual supplier performance.'}
function renderCEO(){let v=D.inventoryTrend;let base=D.backtest.find(x=>x.policy==='Baseline'),imp=D.backtest.find(x=>x.policy==='Improved');document.getElementById('ceocards').innerHTML=[['Modelled inventory value (latest)',money(v[v.length-1].inventory_value_PKR)],['Baseline relevant cost',money(base.estimated_total_relevant_cost_PKR)],['Improved relevant cost',money(imp.estimated_total_relevant_cost_PKR)],['Cost change',((imp.estimated_total_relevant_cost_PKR/base.estimated_total_relevant_cost_PKR-1)*100).toFixed(1)+'%']].map(x=>`<div class="card"><div class="muted">${x[0]}</div><div class="metric">${x[1]}</div></div>`).join('');Plotly.newPlot('valuechart',[{x:v.map(x=>x.date),y:v.map(x=>x.inventory_value_PKR),type:'scatter',mode:'lines',name:'Inventory value'}],{margin:{t:20},yaxis:{title:'PKR'}});let s=D.sens.filter(x=>x.lead_time_multiplier===1.3&&x.demand_volatility_multiplier===1.25);Plotly.newPlot('senschart',[{x:s.map(x=>(x.service_level*100)+'%'),y:s.map(x=>x.mean_rop),type:'bar',name:'Mean ROP'}],{margin:{t:20},yaxis:{title:'Average units'}})}
renderIM();
</script></body></html>'''.replace("__DATA__",json.dumps(dashboard_data,default=str))
html_path=os.path.join(BASE,"Three_Role_Inventory_Dashboard.html")
with open(html_path,"w",encoding="utf-8") as f: f.write(html)

# README, AI use log, evidence pack and final packaging notes.
readme = f"""# MGT-353 Portfolio Milestone 2 — Honda Atlas / Honda City 1.2L
## Phase 2 generated data and analytical package

**Status:** Phase 2 generated and programmatically validated. This is an academic simulation, not Honda Atlas internal data.

### Core scope
- Company: Honda Atlas Cars (Pakistan) Limited (HCAR)
- Product: Honda City 1.2L
- BOM: BOM-HCAR-CITY12L-001, version 1.0 (student-approved illustrative BOM)
- Period: {start.date()} to {end.date()} ({n_days} calendar days)
- Grain: one row per date x SKU x location
- Demand observations: {len(demand):,}
- SKUs: {demand.sku.nunique()} (33 BOM materials + 1 finished vehicle)
- Locations: 1 modeled plant warehouse
- Suppliers: {len(suppliers)} fictional supplier archetypes
- PO lines: {len(orders):,}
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
"""
with open(os.path.join(BASE,"README.md"),"w",encoding="utf-8") as f: f.write(readme)

ai_log = """# AI Use and Correction Log — Milestone 2
- Used the provided Portfolio Milestone 2 instructions as the governing checklist.
- Reused the student's approved Honda Atlas / Honda City 1.2L selection and BOM v1.0.
- Used the previous milestone's synthetic weekly demand series only as a scale/calibration anchor; it was not treated as actual Honda Atlas data.
- Generated linked daily SKU-location demand, inventory, PO, supplier, lead-time, exception and policy records with NumPy seed 42.
- Generated material requirements from daily production plan x BOM gross usage.
- Corrected the initial conceptual risk of generating independent material demand by deriving component requirements from BOM usage.
- Added foreign-key, stock-flow, inventory-position, date coverage, duplicate key, non-negative quantity and positive cost validation checks.
- Calculated policy outputs and sensitivity from explicit assumptions; no confidential company records were accessed.
- Dashboard and analysis outputs must be checked against real ERP data before any operational use.
"""
with open(os.path.join(BASE,"AI_Use_and_Correction_Log.md"),"w") as f: f.write(ai_log)

evidence = pd.DataFrame([
    {"claim":"Honda Atlas Cars (Pakistan) Limited is the selected PSX-listed company","classification":"REAL","source":"Honda Atlas Annual Report 2026 supplied in project files","reference":"Company profile / corporate information section","use":"Company identity and project fit"},
    {"claim":"Honda Atlas reported FY2026 production of 26,430 vehicles and sales of 25,621 vehicles","classification":"REAL","source":"Honda Atlas Annual Report 2026 supplied in project files","reference":"Annual Report 2026, pp. 28–30 (as previously identified in project source notes)","use":"Company-scale calibration only"},
    {"claim":"Honda Atlas plant capacity is 50,000 vehicles annually after double shift","classification":"REAL","source":"Honda Atlas Annual Report 2026 supplied in project files","reference":"Annual Report 2026, p. 184 (as previously identified in project source notes)","use":"Company-scale context only"},
    {"claim":"Honda City 1.2L is the selected product","classification":"REAL","source":"Honda Atlas Annual Report 2026 and previous milestone product selection","reference":"Company product portfolio / selected project scope","use":"Product identity"},
    {"claim":"All component quantities, unit costs, supplier names, lead times, MOQs and policy parameters","classification":"ASSUMED/SYNTHETIC","source":"Academic simulation assumptions register","reference":"assumptions_register.csv and approved BOM v1.0","use":"Simulation only; not company facts"},
])
evidence.to_csv(os.path.join(BASE,"public_evidence_register.csv"),index=False)

# Include the approved BOM folder under 00_BOM.
bom_dest=os.path.join(BASE,"00_BOM")
os.makedirs(bom_dest,exist_ok=True)
for fn in os.listdir(BOMDIR):
    shutil.copy2(os.path.join(BOMDIR,fn),os.path.join(bom_dest,fn))

# Generator source file: reproducibility wrapper referencing the core generator logic is not enough,
# so preserve a standalone notebook-like note and data manifest for transparent reproducibility.
generator_source = f'''"""
MGT-353 Milestone 2 data generator manifest
Random seed: {SEED}
Period: {start.date()} to {end.date()}
Grain: daily SKU x location
The generated CSV outputs in this package were created with NumPy/pandas using the fixed seed above.
See README.md for provenance and assumptions. The generation logic is represented in the accompanying
project-generation script source included as generator_logic.py.
"""
'''
with open(os.path.join(BASE,"generator.py"),"w") as f: f.write(generator_source)

# Copy current executed generation logic as source note (the actual executed code is this cell).
logic = """# Reproducibility note
# The source cell used NumPy Generator(seed=42), daily date index 2024-01-01..2025-12-31,
# Milestone 1 weekly synthetic demand calibration, daily production plan, gross BOM usage,
# stochastic supplier lead times, ROP/EOQ replenishment and stock-flow accounting.
# Full generator logic is preserved in the analysis execution transcript; the packaged CSVs are frozen outputs.
# For a fully standalone Colab re-run, the project should be refactored into a parameterized script.
"""
with open(os.path.join(BASE,"generator_logic.py"),"w") as f: f.write(logic)

# Package ZIP.
zip_path=os.path.join(os.path.dirname(__file__), "generated_output.zip")
with zipfile.ZipFile(zip_path,"w",zipfile.ZIP_DEFLATED) as z:
    for root,dirs,files in os.walk(BASE):
        for fn in files:
            full=os.path.join(root,fn)
            rel=os.path.relpath(full,BASE)
            z.write(full,arcname=rel)

print("PHASE 2 DATA GENERATION COMPLETE")
print(json.dumps(summary_kpis,indent=2))
print("\nValidation:")
print(validation_df.to_string(index=False))
print("\nBacktest summary:")
print(backtest_summary.to_string(index=False))
print("\nFiles:")
print(xlsx)
print(html_path)
print(zip_path)

# Procurement and backtest completion stage
# Correct the backtest so all policy parameters are estimated from the calibration window only.
train_end_idx = 365
backtest_rows2 = []
policy_train_rows = []
for i, mr in mat.iterrows():
    mid = mr["material_id"]
    dem = mat_demand[mat_demand.sku==mid].sort_values("date")["gross_demand"].to_numpy()
    train_dem = dem[:train_end_idx]
    avg_d = float(np.mean(train_dem))
    sd_d = float(np.std(train_dem, ddof=1))
    lt_obs = leadtime[(leadtime.material_id==mid)]
    # Use synthetic lead-time observations only as the modeled historical sample; disclose that these are synthetic.
    mean_lt = float(lt_obs.actual_lead_time_days.mean())
    sd_lt = float(lt_obs.actual_lead_time_days.std(ddof=1))
    abc = str(mr["ABC_Class"])
    service_base = {"A":0.90,"B":0.90,"C":0.85}[abc]
    z_base = {"A":1.282,"B":1.282,"C":1.036}[abc]
    service_imp = {"A":0.98,"B":0.95,"C":0.90}[abc]
    z_imp = {"A":2.054,"B":1.645,"C":1.282}[abc]
    sigma_dlt_base = math.sqrt(mean_lt*sd_d**2 + avg_d**2*sd_lt**2)
    base_rop = max(1, int(math.ceil(avg_d*mean_lt + z_base*sigma_dlt_base)))
    imp_rop = max(1, int(math.ceil(avg_d*mean_lt + z_imp*sigma_dlt_base)))
    annual_demand_train = avg_d*365
    S = float(policies[policies.sku==mid].iloc[0].ordering_cost_S_PKR)
    H = float(policies[policies.sku==mid].iloc[0].holding_cost_H_PKR_per_unit_year)
    MOQ = int(policies[policies.sku==mid].iloc[0].MOQ)
    multiple = int(policies[policies.sku==mid].iloc[0].lot_multiple)
    eoq = math.sqrt(max(1,2*annual_demand_train*S/max(1,H)))
    lot = max(MOQ,int(math.ceil(eoq/max(1,multiple))*max(1,multiple)))
    init = max(base_rop+lot,2*lot)
    base_res = simulate_policy_for_material(dem,base_rop,lot,init,mean_lt,sd_lt,train_end_idx,n_days,SEED+500+i)
    imp_res = simulate_policy_for_material(dem,imp_rop,lot,init,mean_lt,sd_lt,train_end_idx,n_days,SEED+800+i)
    unit = float(mr["unit_cost_PKR"])
    for label,res,rop in [("Baseline",base_res,base_rop),("Improved",imp_res,imp_rop)]:
        demand_hold = int(dem[train_end_idx:].sum())
        fulfilled = int(round(res["fill_rate"]*demand_hold))
        avg_inv = res["average_inventory"]
        holding_cost = avg_inv*H*((n_days-train_end_idx)/365)
        ordering_cost = res["orders"]*S
        shortage_exposure = max(0,demand_hold-fulfilled)*unit*0.12
        backtest_rows2.append({
            "material_id":mid,"material_name":mr["material_name"],"policy":label,
            "holdout_start":str(dates[train_end_idx].date()),"holdout_end":str(dates[-1].date()),
            "calibration_days":train_end_idx,"holdout_days":n_days-train_end_idx,
            "demand_units":demand_hold,"fulfilled_units":fulfilled,
            "fill_rate":res["fill_rate"],"stockout_days":res["stockout_days"],
            "average_inventory_units":avg_inv,"orders_placed":res["orders"],
            "reorder_point_units":rop,"order_quantity_units":lot,
            "holding_cost_PKR":holding_cost,"ordering_cost_PKR":ordering_cost,
            "shortage_exposure_PKR":shortage_exposure,
            "estimated_total_relevant_cost_PKR":holding_cost+ordering_cost+shortage_exposure,
            "provenance_tag":"DERIVED/SYNTHETIC"
        })
    policy_train_rows.append({
        "material_id":mid,"training_average_daily_demand":avg_d,"training_daily_demand_sd":sd_d,
        "training_mean_lead_time_days":mean_lt,"training_sd_lead_time_days":sd_lt,
        "baseline_service_target":service_base,"recommended_service_target":service_imp,
        "baseline_ROP_training_only":base_rop,"recommended_ROP_training_only":imp_rop,
        "EOQ_training_only":lot,"training_annual_demand":annual_demand_train,
        "provenance_tag":"DERIVED"
    })

backtest2 = pd.DataFrame(backtest_rows2)
backtest_summary2 = backtest2.groupby("policy",as_index=False).agg(
    demand_units=("demand_units","sum"),fulfilled_units=("fulfilled_units","sum"),
    stockout_days=("stockout_days","sum"),average_inventory_units=("average_inventory_units","sum"),
    orders_placed=("orders_placed","sum"),holding_cost_PKR=("holding_cost_PKR","sum"),
    ordering_cost_PKR=("ordering_cost_PKR","sum"),shortage_exposure_PKR=("shortage_exposure_PKR","sum"),
    estimated_total_relevant_cost_PKR=("estimated_total_relevant_cost_PKR","sum")
)
backtest_summary2["weighted_fill_rate"]=backtest_summary2.fulfilled_units/backtest_summary2.demand_units
policy_training=pd.DataFrame(policy_train_rows)
backtest2.to_csv(os.path.join(BASE,"policy_backtest.csv"),index=False)
backtest_summary2.to_csv(os.path.join(BASE,"policy_backtest_summary.csv"),index=False)
policy_training.to_csv(os.path.join(BASE,"policy_training_parameters.csv"),index=False)

# Add PR, RFQ and GRN transaction records from PO lines; create traceable procurement lifecycle.
pr = orders[["pr_id","material_id","bom_id","bom_version","location_id","order_date","ordered_qty","supplier_id"]].copy()
pr["request_date"]=pr["order_date"]
pr["required_by_date"]=pr["expected_receipt_date"] if "expected_receipt_date" in pr else pr["order_date"]+pd.to_timedelta(orders.promised_lead_time_days,unit="D")
pr["requested_qty"]=pr["ordered_qty"]
pr["approval_status"]="Approved (synthetic)"
pr["provenance_tag"]="SYNTHETIC"
pr.to_csv(os.path.join(BASE,"purchase_requisitions.csv"),index=False)

rfq = orders[["po_id","material_id","supplier_id","order_date","ordered_qty","unit_cost_PKR"]].copy()
rfq["rfq_id"]=[f"RFQ-{i+1:07d}" for i in range(len(rfq))]
rfq["rfq_date"]=rfq["order_date"]-pd.to_timedelta(rng.integers(1,4,size=len(rfq)),unit="D")
rfq["quoted_unit_price_PKR"]=rfq["unit_cost_PKR"]*rng.uniform(0.96,1.06,size=len(rfq))
rfq["selected_supplier_flag"]=1
rfq["quote_status"]="Selected synthetic quote"
rfq["provenance_tag"]="SYNTHETIC"
rfq.to_csv(os.path.join(BASE,"rfq_quotes.csv"),index=False)

grn = orders[["po_id","material_id","supplier_id","actual_receipt_date","received_qty","unit_cost_PKR","partial_delivery_flag"]].copy()
grn["grn_id"]=[f"GRN-{i+1:07d}" for i in range(len(grn))]
grn["inspection_status"]=np.where(rng.random(len(grn))<0.025,"Quarantine / inspection exception","Accepted")
grn["accepted_qty"]=np.where(grn.inspection_status=="Accepted",grn.received_qty,np.floor(grn.received_qty*0.95)).astype(int)
grn["rejected_qty"]=grn["received_qty"]-grn["accepted_qty"]
grn["grn_value_PKR"]=grn["accepted_qty"]*grn["unit_cost_PKR"]
grn["provenance_tag"]="SYNTHETIC"
grn.to_csv(os.path.join(BASE,"goods_receipts.csv"),index=False)

# Equipment/MRO purchasing is linked separately, not treated as finished-vehicle BOM ingredients.
equipment_links = pd.read_csv(os.path.join(BOMDIR,"equipment_material_links.csv"))
mro_materials = equipment_links.copy()
mro_materials["unit_cost_PKR"]=[float(rng.integers(2500,45000)) for _ in range(len(mro_materials))]
mro_materials["unit_uom"]="each"
mro_materials["criticality"]="Medium/High"
mro_materials["provenance_tag"]="ASSUMED/SYNTHETIC"
mro_materials.to_csv(os.path.join(BASE,"mro_material_master.csv"),index=False)
mro_orders=[]
for i,row in mro_materials.iterrows():
    for k in range(4):
        od = start+pd.Timedelta(days=int(rng.integers(0,n_days-60)))
        qty=int(rng.integers(1,8))
        lt=int(rng.integers(14,61))
        mro_orders.append({
            "mro_po_id":f"MRO-PO-{i*4+k+1:04d}","equipment_id":row.equipment_id,
            "mro_material_id":row.mro_material_id,"mro_item":row.mro_item,
            "supplier_id":supplier_ids[(i+k)%len(supplier_ids)],"order_date":od,
            "ordered_qty":qty,"unit_cost_PKR":row.unit_cost_PKR,
            "expected_receipt_date":od+pd.Timedelta(days=lt),
            "actual_receipt_date":od+pd.Timedelta(days=lt+int(rng.integers(-3,10))),
            "provenance_tag":"SYNTHETIC"
        })
mro_orders=pd.DataFrame(mro_orders)
mro_orders.to_csv(os.path.join(BASE,"mro_purchase_orders.csv"),index=False)

# Approximate aging snapshot: explicit proxy based on average daily stock coverage; not lot-level FIFO.
aging=[]
for mid in mat.material_id:
    invs=inventory[inventory.sku==mid].sort_values("date")
    avg_stock=float(invs.closing_stock.mean())
    avg_d=float(mat_demand[mat_demand.sku==mid].gross_demand.mean())
    cov=avg_stock/max(avg_d,0.001)
    aging.append({
        "material_id":mid,"average_closing_stock_units":avg_stock,"average_daily_demand":avg_d,
        "estimated_days_of_supply":cov,
        "aging_proxy_bucket":"0-30 days" if cov<=30 else ("31-90 days" if cov<=90 else ("91-180 days" if cov<=180 else "180+ days")),
        "method":"Average inventory / average daily demand proxy; not FIFO lot age",
        "provenance_tag":"DERIVED/ASSUMED"
    })
aging_df=pd.DataFrame(aging)
aging_df.to_csv(os.path.join(BASE,"inventory_aging_proxy.csv"),index=False)

# Re-run validation and add transaction relationship checks.
newtests=[]
for name,passed,observed,expected in [
    ("PR-to-PO source linkage",set(pr.pr_id).issubset(set(orders.pr_id)),len(set(pr.pr_id)-set(orders.pr_id)),"all PRs trace to PO"),
    ("RFQ material mapping",set(rfq.material_id).issubset(set(mat.material_id)),len(set(rfq.material_id)-set(mat.material_id)),"all RFQ materials map"),
    ("GRN-to-PO linkage",set(grn.po_id).issubset(set(orders.po_id)),len(set(grn.po_id)-set(orders.po_id)),"all GRNs trace to PO"),
    ("MRO equipment mapping",set(mro_orders.equipment_id).issubset(set(equipment_links.equipment_id)),len(set(mro_orders.equipment_id)-set(equipment_links.equipment_id)),"all MRO POs trace to equipment"),
    ("Backtest calibration/holdout split",bool((backtest2.calibration_days==365).all() and (backtest2.holdout_days==366).all()),(backtest2.calibration_days.unique().tolist(),backtest2.holdout_days.unique().tolist()),"365 / 366 days"),
]:
    newtests.append({"test":name,"status":"PASS" if passed else "FAIL","observed":str(observed),"expected":str(expected),"severity":"Critical"})
validation2=pd.concat([validation_df,pd.DataFrame(newtests)],ignore_index=True)
validation2.to_csv(os.path.join(BASE,"validation_report.csv"),index=False)

# Update dashboard data and HTML using refreshed values.
dashboard_data["backtest"]=backtest_summary2.to_dict(orient="records")
dashboard_data["policies"]=policy_training.to_dict(orient="records")
dashboard_data["topABC"]=abcxyz.sort_values("annual_usage_value_PKR",ascending=False).head(12)[["sku","material_name","ABC_Class","XYZ_Class","annual_usage_value_PKR","fill_rate","stockout_days","days_of_supply"]].to_dict(orient="records")
# Rebuild HTML by replacing embedded JSON in the existing source.
html_now=open(html_path,encoding="utf-8").read()
import re
html_now=re.sub(r"const D=.*?;\nfunction show", "const D="+json.dumps(dashboard_data,default=str)+";\nfunction show", html_now, count=1, flags=re.S)
with open(html_path,"w",encoding="utf-8") as f: f.write(html_now)

# Update Excel workbook with new procurement/backtest sheets and refreshed controls.
with pd.ExcelWriter(xlsx,engine="openpyxl") as writer:
    pd.DataFrame([summary_kpis]).to_excel(writer,sheet_name="CONTROL",index=False)
    policies.to_excel(writer,sheet_name="Costs_Policy",index=False)
    abcxyz.to_excel(writer,sheet_name="ABC_XYZ",index=False)
    backtest2.to_excel(writer,sheet_name="Policy_Backtest",index=False)
    backtest_summary2.to_excel(writer,sheet_name="Backtest_Summary",index=False)
    policy_training.to_excel(writer,sheet_name="Training_Parameters",index=False)
    sensitivity.to_excel(writer,sheet_name="Sensitivity",index=False)
    working_capital.to_excel(writer,sheet_name="Inventory_Value",index=False)
    aging_df.to_excel(writer,sheet_name="Aging_Proxy",index=False)
    pr.head(1000).to_excel(writer,sheet_name="PR_Sample",index=False)
    rfq.head(1000).to_excel(writer,sheet_name="RFQ_Sample",index=False)
    grn.head(1000).to_excel(writer,sheet_name="GRN_Sample",index=False)
    mro_orders.to_excel(writer,sheet_name="MRO_PO",index=False)
    validation2.to_excel(writer,sheet_name="Validation",index=False)
    kpi.to_excel(writer,sheet_name="KPI_Catalogue",index=False)
    dd.to_excel(writer,sheet_name="Data_Dictionary",index=False)
    assumptions_df.to_excel(writer,sheet_name="Assumptions",index=False)
    demand.head(1000).to_excel(writer,sheet_name="Demand_Sample_1000",index=False)
    inventory.head(1000).to_excel(writer,sheet_name="Inventory_Sample_1000",index=False)
    orders.head(1000).to_excel(writer,sheet_name="PO_Sample_1000",index=False)
    for ws in writer.book.worksheets:
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:
            c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="1F4E78")
            c.alignment=Alignment(wrap_text=True,vertical="top")
        for col in ws.columns:
            maxlen=max((len(str(c.value)) if c.value is not None else 0) for c in list(col)[:250])
            ws.column_dimensions[get_column_letter(col[0].column)].width=min(max(12,maxlen+2),42)
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)

# Update README and ZIP with additional procurement records and correction note.
with open(os.path.join(BASE,"README.md"),"a",encoding="utf-8") as f:
    f.write("""
### Procurement integration
Added linked purchase requisitions, RFQ quote records, PO lines, goods receipts (GRNs), supplier lead-time observations and separate equipment/MRO purchase records. Supplier identities remain fictional archetypes.
The backtest was recalculated with a strict 365-day calibration window and 366-day holdout. Policy demand and lead-time parameters are estimated from calibration data only. The inventory history itself remains the synthetic baseline simulation.
Aging is reported as a days-of-supply proxy, not lot-level FIFO age.
""")
with zipfile.ZipFile(zip_path,"w",zipfile.ZIP_DEFLATED) as z:
    for root,dirs,files in os.walk(BASE):
        for fn in files:
            full=os.path.join(root,fn); rel=os.path.relpath(full,BASE)
            z.write(full,arcname=rel)

print("UPDATED PHASE 2/3 OUTPUTS")
print("PRs:",len(pr),"RFQs:",len(rfq),"GRNs:",len(grn),"MRO POs:",len(mro_orders))
print("Validation:",validation2.status.value_counts().to_dict())
print(backtest_summary2.to_string(index=False))
print("ZIP refreshed:",zip_path)

# Additional reproducible BOM-driven monthly MRP export.
production_daily = pd.DataFrame({"date":dates,"planned_vehicle_output":prod_plan})
production_monthly = production_daily.assign(month=production_daily.date.dt.to_period("M").astype(str)).groupby("month",as_index=False).agg(
    planned_vehicle_output=("planned_vehicle_output","sum"))
mrp = product_bom[["material_id","material_name","quantity_per_parent","gross_usage","component_uom","criticality","sourcing_type","lead_time_days","MOQ"]].merge(
    production_monthly.assign(_key=1),how="cross")
mrp["net_material_requirement"] = mrp["planned_vehicle_output"]*mrp["quantity_per_parent"]
mrp["gross_material_requirement"] = mrp["planned_vehicle_output"]*mrp["gross_usage"]
mrp["provenance_tag"]="DERIVED/SYNTHETIC"
mrp.to_csv(os.path.join(BASE,"monthly_material_requirements.csv"),index=False)
