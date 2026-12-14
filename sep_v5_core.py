"""SEP V5 simple data model. No corporate data is bundled."""
from io import BytesIO
import pandas as pd
import numpy as np

SCHEMA = {
    "REVENUE": ["Year", "Months_Closed", "Revenue", "COGS", "Notes"],
    "MANPOWER_COST": ["Year", "Department", "Salary", "THR_Bonus", "Overtime", "Employee_Benefits", "Employer_Tax", "Intern_Outsource", "Other_Cost", "Notes"],
    "HEADCOUNT": ["Year", "Department", "Average_HC", "Status", "Notes"],
    "PROJECT": ["Year", "Project", "Revenue", "COGS", "Manpower_Cost", "Average_HC", "Notes"],
    "TARGET": ["KPI", "Target_Value"],
}
REQUIRED = ["REVENUE", "MANPOWER_COST", "HEADCOUNT"]
COST = SCHEMA["MANPOWER_COST"][2:-1]

def empty(name):
    return pd.DataFrame(columns=SCHEMA[name])

def convert_legacy(s):
    """Convert only annual V4 data; don't fabricate monthly or capacity records."""
    d = s.get("DIM_DEPARTMENT", pd.DataFrame())
    names = dict(zip(d.get("Dept_ID", []), d.get("Dept_Name", [])))
    def dept(df):
        return df["Dept_ID"].map(names).fillna(df["Dept_ID"])
    r=s["REVENUE_YR"].dropna(subset=["Year"]).copy()
    cal=s.get("CALENDAR")
    if cal is None or not {"Year","Months_Closed"}.issubset(cal.columns):
        raise ValueError("CALENDAR V4 diperlukan untuk memastikan periode closing.")
    r=r.groupby("Year",as_index=False).agg(Revenue=("Revenue_Recognized","sum"), COGS=("COGS_Direct","sum"))
    r=r.merge(cal[["Year","Months_Closed"]].drop_duplicates("Year"),on="Year",how="left")
    r["Notes"]="Migrasi V4: angka historis belum diverifikasi."
    p=s["PAYROLL_YR"].dropna(subset=["Year"]).copy()
    pay=pd.DataFrame({"Year":p["Year"],"Department":dept(p)})
    for a,b in {"Salary":"Payroll_Gross","THR_Bonus":"Bonus","Overtime":"Overtime","Employee_Benefits":"Benefits","Employer_Tax":"Employer_Tax"}.items():
        pay[a]=pd.to_numeric(p[b],errors="coerce").fillna(0) if b in p else 0
    pay["Intern_Outsource"]=0
    if "Total_Manpower_Cost" in p:
        pay["Other_Cost"]=pd.to_numeric(p["Total_Manpower_Cost"],errors="coerce")-pay[COST[:-1]].sum(axis=1)
    else: pay["Other_Cost"]=0
    pay["Notes"]=p.get("Notes","Migrasi V4; komponen sesuai pembukuan lama.")
    h=s["HEADCOUNT_YR"].dropna(subset=["Year"]).copy()
    hc=pd.DataFrame({"Year":h["Year"],"Department":dept(h),"Average_HC":h["Avg_Headcount"]})
    hc["Notes"]=h.get("Notes","")
    hc["Status"]="UNVERIFIED"
    proj=empty("PROJECT")
    pp=s.get("PROJECT_PRODUCTIVITY")
    if pp is not None and not pp.empty:
        pp=pp.dropna(subset=["Year"]).copy()
        proj=pd.DataFrame({"Year":pp["Year"],"Project":pp["Project_Name"],"Revenue":pp["Revenue"],"COGS":pp["COGS"],"Manpower_Cost":pp.get("Manpower_Cost",np.nan),"Average_HC":pp.get("HC_Allocated",np.nan),"Notes":"Migrasi V4; verifikasi sebelum dipakai."})
    targets=s.get("TARGETS",empty("TARGET"))
    targets=targets[["KPI","Target_Value"]].copy() if {"KPI","Target_Value"}.issubset(targets.columns) else empty("TARGET")
    return {"REVENUE":r,"MANPOWER_COST":pay,"HEADCOUNT":hc,"PROJECT":proj,"TARGET":targets}

def load_excel(raw):
    with pd.ExcelFile(BytesIO(raw)) as xl:
        s={k:pd.read_excel(xl,sheet_name=k) for k in xl.sheet_names}
    for df in s.values(): df.columns=df.columns.astype(str).str.strip()
    legacy=not all(k in s for k in REQUIRED) and all(k in s for k in ["REVENUE_YR","PAYROLL_YR","HEADCOUNT_YR"])
    if legacy: s=convert_legacy(s)
    for name in REQUIRED:
        if name not in s: raise ValueError(f"Sheet wajib tidak ada: {name}")
    out={}
    for name, cols in SCHEMA.items():
        df=s.get(name,empty(name)).dropna(how="all").copy()
        essential={"REVENUE":["Year","Months_Closed","Revenue","COGS"],"MANPOWER_COST":["Year","Department"],"HEADCOUNT":["Year","Department","Average_HC"],"PROJECT":["Year","Project","Revenue","COGS"],"TARGET":["KPI","Target_Value"]}[name]
        if not df.empty and not set(essential).issubset(df.columns):
            raise ValueError(f"{name}: kolom wajib {', '.join(essential)}.")
        if name=="MANPOWER_COST" and not df.empty and not any(c in df for c in COST):
            raise ValueError("MANPOWER_COST: isi minimal satu kolom biaya.")
        for c in cols:
            if c not in df: df[c]=np.nan
        out[name]=df[cols]
    return validate(out), legacy

def validate(s):
    for n in ["REVENUE","MANPOWER_COST","HEADCOUNT","PROJECT"]:
        d=s[n]
        if d.empty: continue
        y=pd.to_numeric(d["Year"],errors="coerce")
        if y.isna().any() or (~y.between(1900,2100)).any() or (y%1!=0).any(): raise ValueError(f"{n}: Year tidak valid.")
        d["Year"]=y.astype(int)
        if n!="REVENUE":
            key="Project" if n=="PROJECT" else "Department"
            if d[key].isna().any() or d[key].astype(str).str.strip().eq("").any(): raise ValueError(f"{n}: {key} kosong.")
            d[key]=d[key].astype(str).str.strip()
        nums={"REVENUE":["Months_Closed","Revenue","COGS"],"MANPOWER_COST":COST,"HEADCOUNT":["Average_HC"],"PROJECT":["Revenue","COGS","Average_HC","Manpower_Cost"]}[n]
        required={"REVENUE":nums,"PROJECT":["Revenue","COGS"],"HEADCOUNT":[],"MANPOWER_COST":[]}[n]
        for c in nums:
            v=pd.to_numeric(d[c],errors="coerce")
            if (d[c].notna() & v.isna()).any() or (v.notna() & ~np.isfinite(v)).any() or (v<0).any(): raise ValueError(f"{n}: {c} harus angka nonnegatif.")
            if c in required and v.isna().any(): raise ValueError(f"{n}: {c} wajib diisi.")
            d[c]=v
        if n=="MANPOWER_COST":
            if d[COST].isna().all(axis=1).any(): raise ValueError("MANPOWER_COST: setiap baris perlu minimal satu nilai biaya.")
            d[COST]=d[COST].fillna(0)
    r=s["REVENUE"]
    if r.empty: raise ValueError("REVENUE kosong. Isi setidaknya satu tahun.")
    if r["Year"].duplicated().any(): raise ValueError("REVENUE: satu baris kumulatif per tahun, bukan bulanan.")
    if (~r["Months_Closed"].between(1,12)).any() or (r["Months_Closed"]%1!=0).any(): raise ValueError("Months_Closed harus bilangan bulat 1–12.")
    for n in ["MANPOWER_COST","HEADCOUNT","PROJECT"]:
        d=s[n]
        if not set(d["Year"]).issubset(set(r["Year"])): raise ValueError(f"{n}: Year tidak terdaftar pada REVENUE.")
        key="Project" if n=="PROJECT" else "Department"
        if d.duplicated(["Year",key]).any(): raise ValueError(f"{n}: duplikat Year dan {key}; gabungkan ke satu baris.")
    return s

def workbook_bytes(s=None):
    buf=BytesIO()
    with pd.ExcelWriter(buf,engine="openpyxl") as w:
        for n,cols in SCHEMA.items():
            df=(s.get(n,empty(n)) if s is not None else empty(n)).reindex(columns=cols)
            df.to_excel(w,sheet_name=n,index=False)
            ws=w.sheets[n]
            ws.freeze_panes="A2"
            from openpyxl.styles import Font, PatternFill
            for cell in ws[1]:
                cell.font=Font(bold=True,color="FFFFFF")
                cell.fill=PatternFill("solid",fgColor="17365D")
                ws.column_dimensions[cell.column_letter].width=max(16,len(str(cell.value))+4)
    return buf.getvalue()

def ratio(a,b):
    return a.div(b.where(b>0))

MANUAL_HC_DEPT = "TOTAL COMPANY (MANUAL)"

def with_headcount_overrides(s, overrides):
    """Add one company-total override per year, retaining original department rows.
    Overrides are session-local, or persist via export/reupload of the workbook.
    """
    out = dict(s)
    h = s["HEADCOUNT"].copy()
    for year, (value, verified) in overrides.items():
        year = int(year)
        if year not in set(s["REVENUE"]["Year"]) or not np.isfinite(value) or value <= 0:
            raise ValueError("Manual headcount must be positive for a valid year.")
        h = h.loc[~(h["Year"].eq(year) & h["Department"].eq(MANUAL_HC_DEPT))]
        row = pd.DataFrame([{"Year": year, "Department": MANUAL_HC_DEPT,
                             "Average_HC": float(value), "Status": "ACTUAL" if verified else "ESTIMATE",
                             "Notes": "Manual company total; overrides department sum for this year."}])
        h = pd.concat([h, row], ignore_index=True)
    out["HEADCOUNT"] = h
    return out

def metrics(s,mode="Actual",comparable_months=None):
    d=s["REVENUE"].copy().sort_values("Year")
    p=s["MANPOWER_COST"].copy()
    p["Manpower_Cost"]=p[COST].sum(axis=1,min_count=1)
    pay=p.groupby("Year")["Manpower_Cost"].sum(min_count=1)
    h=s["HEADCOUNT"].copy()
    # A manual company total takes precedence; never double-count it with departments.
    manual = h["Department"].eq(MANUAL_HC_DEPT)
    manual_years = set(h.loc[manual, "Year"])
    h = h.loc[manual | ~h["Year"].isin(manual_years)].copy()
    # Unknown/incomplete headcount is never a verified headcount.
    verified=h["Status"].fillna("").astype(str).str.upper().str.strip().eq("ACTUAL")
    h["Verified"]=verified & h["Average_HC"].notna()
    hc=h.groupby("Year")["Average_HC"].sum(min_count=1)
    hc_ok=h.groupby("Year")["Verified"].all()
    d["Manpower_Cost"]=d["Year"].map(pay)
    d["Headcount"]=d["Year"].map(hc)
    d["HC_Verified"]=d["Year"].map(hc_ok).eq(True) & d["Headcount"].gt(0)
    d["HC_Manual"]=d["Year"].isin(manual_years)
    d["HC_Status"]=np.select([~d["Headcount"].gt(0),d["HC_Verified"]],["Belum tersedia","Aktual"],default="Estimasi")
    d["Period"]=d["Months_Closed"].astype(int).map(lambda m:f"{m}/12")
    if mode=="Annual Projection": f=12/d["Months_Closed"]
    elif mode=="YTD Comparable":
        m=int(comparable_months or d["Months_Closed"].min())
        f=m/d["Months_Closed"]
    else: f=1
    for col in ["Revenue","COGS","Manpower_Cost"]: d[col]=d[col]*f
    d["Gross_Profit"]=d["Revenue"]-d["COGS"]
    d["Gross_Margin"]=ratio(d["Gross_Profit"],d["Revenue"])
    d["MCR"]=ratio(d["Manpower_Cost"],d["Revenue"])
    d["RPE"]=ratio(d["Revenue"],d["Headcount"])
    d["Cost_per_HC"]=ratio(d["Manpower_Cost"],d["Headcount"])
    d["Revenue_per_Payroll"]=ratio(d["Revenue"],d["Manpower_Cost"])
    consecutive=d["Year"].diff().eq(1)
    if mode=="Actual": consecutive &= d["Months_Closed"].eq(d["Months_Closed"].shift())
    for col in ["Revenue","Manpower_Cost","RPE"]: d[col+"_YoY"]=d[col].pct_change(fill_method=None).where(consecutive)
    return d
