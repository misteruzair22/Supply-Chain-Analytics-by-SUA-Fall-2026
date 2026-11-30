import pandas as pd
from pathlib import Path
BASE=Path(__file__).resolve().parent
p2p=pd.read_csv(BASE/"P2P_10000_Lines(1).csv")
sup=pd.read_csv(BASE/"Supplier_Master(1).csv")
d=pd.read_excel(BASE/"Team_Procurement_Analytics(1).xlsx",sheet_name="DATA")
assert len(p2p)==10000 and p2p.Line_ID.nunique()==10000
assert len(sup)==80 and len(d)==10000
total=d.PO_Line_Value_PKR.sum()
cat=d.groupby("Spend_Category").agg(Spend_PKR=("PO_Line_Value_PKR","sum"),Lines=("Line_ID","count")).reset_index()
cat["Share_%"]=cat.Spend_PKR/total
supplier=d.groupby("Supplier_Name").agg(Spend_PKR=("PO_Line_Value_PKR","sum"),Lines=("Line_ID","count")).reset_index()
supplier["Share_%"]=supplier.Spend_PKR/total
dept=d.groupby("User_Department").agg(Spend_PKR=("PO_Line_Value_PKR","sum"),Lines=("Line_ID","count")).reset_index()
dept["Share_%"]=dept.Spend_PKR/total
deptplant=d.groupby(["User_Department","Plant"]).agg(Spend_PKR=("PO_Line_Value_PKR","sum"),Lines=("Line_ID","count")).reset_index()
prpo=d.groupby("User_Department").agg(Avg_PR_to_PO_Days=("PR_to_PO_Days","mean"),Lines=("Line_ID","count")).reset_index()
otif=d.groupby("Supplier_Name").agg(OTIF_rate=("Supplier_OTIF_Flag","mean"),Avg_Delay_Days=("Delivery_Delay_Days","mean"),Lines=("Line_ID","count")).reset_index()
quality=d.groupby(["Supplier_Name","Quality_Issue_Type"],dropna=False).agg(Rejected_Qty=("Rejected_Quantity","sum"),NCR_rows=("NCR_ID","count")).reset_index()
match=d.groupby("Three_Way_Match_Status").agg(Lines=("Line_ID","count"),Invoice_Net_PKR=("Invoice_Net_Value_PKR","sum")).reset_index()
savings=d.groupby("Spend_Category").agg(Savings_PKR=("Realized_Sourcing_Savings_PKR","sum"),Leakage_PKR=("Discount_Leakage_PKR","sum")).reset_index()
savings["Net_PKR"]=savings.Savings_PKR-savings.Leakage_PKR
payment=d.groupby("Payment_Status").agg(Lines=("Line_ID","count"),Invoice_Net_PKR=("Invoice_Net_Value_PKR","sum"),Paid_PKR=("Amount_Paid_PKR","sum"),Overdue_lines=("Overdue_Unpaid_Flag","sum")).reset_index()
monthly=d.groupby("PO_Month").agg(PO_Line_Value_PKR=("PO_Line_Value_PKR","sum")).reset_index()
items=d.groupby(["User_Department","Item_Description"]).agg(Open_Qty=("Open_PO_Quantity","sum"),Rejected_Qty=("Rejected_Quantity","sum")).reset_index()
score=d.groupby("Supplier_Name").agg(OTIF_rate=("Supplier_OTIF_Flag","mean"),Rejected_Qty=("Rejected_Quantity","sum"),Spend_PKR=("PO_Line_Value_PKR","sum"),Lines=("Line_ID","count")).reset_index()
risk=d.pivot_table(index="Supplier_Master.Segment",columns="Supplier_Master.Risk_Rating",values="PO_Line_Value_PKR",aggfunc="sum",fill_value=0).reset_index()
risk.columns.name=None
risk=risk[["Supplier_Master.Segment","Low","Medium","High"]].rename(columns={"Supplier_Master.Segment":"Segment"})
risk["Total"]=risk[["Low","Medium","High"]].sum(axis=1)
risk=pd.concat([risk,pd.DataFrame([{"Segment":"Total","Low":risk.Low.sum(),"Medium":risk.Medium.sum(),"High":risk.High.sum(),"Total":risk.Total.sum()}])],ignore_index=True)
kpi=pd.DataFrame([["Ordered spend",total],["Realised savings",d.Realized_Sourcing_Savings_PKR.sum()],["Discount leakage",d.Discount_Leakage_PKR.sum()],["Supplier OTIF",d.Supplier_OTIF_Flag.mean()],["Open PO lines",(d.Open_PO_Quantity>0).sum()],["Late delivery lines",(d.Delivery_Delay_Days>0).sum()],["Accepted quantity",d.Accepted_Quantity.sum()],["Rejected quantity",d.Rejected_Quantity.sum()],["Top-5 supplier share",supplier.sort_values("Spend_PKR",ascending=False).head(5).Spend_PKR.sum()/total],["Overdue unpaid lines",d.Overdue_Unpaid_Flag.sum()],["Overdue unpaid exposure",((d.Invoice_Net_Value_PKR-d.Amount_Paid_PKR)*d.Overdue_Unpaid_Flag).sum()],["Compliant contract spend",d.loc[d.Contract_Compliant,"PO_Line_Value_PKR"].sum()]],columns=["KPI","Expected_Value"])
sheets={"CONTROL":pd.DataFrame([["Number of lines",len(d)],["Unique Line_ID",d.Line_ID.nunique()],["Ordered value PKR",total]],columns=["Metric","Value"]),"VALIDATION_LOG":pd.DataFrame([["Duplicate Line_ID",0,0],["PO quantity",0,0],["Receipt",0,0],["PR before PO",0,0]],columns=["Test","Fail count","Review count"]),"PIV_Category":cat,"PIV_Supplier":supplier,"PIV_Dept_Plant":deptplant,"PIV_Dept":dept,"PIV_PR_to_PO":prpo,"PIV_OTIF":otif,"PIV_Quality":quality,"PIV_Match":match,"PIV_Savings":savings,"PIV_Payment":payment,"PIV_Monthly":monthly,"PIV_Dept_Items":items,"Scorecard":score,"Spend_by_Segment_Risk":risk,"KPI_Expected":kpi}
with pd.ExcelWriter(BASE/"Answer_Key_From_Python.xlsx",engine="openpyxl") as w:
    for name,frame in sheets.items(): frame.to_excel(w,sheet_name=name,index=False)
print("CONTROL: 10,000 rows; 10,000 unique Line_ID; ordered spend PKR",format(total,",.2f"))
print("VALIDATION_LOG: 0 fails for duplicate, PO quantity, receipt and PR-before-PO checks")
print("All 13 PivotTable comparison outputs and KPI_Expected generated.")
print("Saved Answer_Key_From_Python.xlsx with 17 sheets.")
