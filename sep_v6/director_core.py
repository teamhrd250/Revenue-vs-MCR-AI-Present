"""Director Performance workbook adapter. All monetary values in Rp juta."""
from io import BytesIO
import math
import pandas as pd
from openpyxl import load_workbook

IS_ROWS = {'Revenue':4,'NETCO':5,'ITSOL':6,'OMG':7,'COGS':8,'Gross Profit':11,'Operating Expenses':12,'Administration':13,'Marketing':14,'R&D':15,'Depreciation':16,'EBIT':17,'Non-operating Net':18,'Profit Before Tax':21,'Income Tax':22,'Net Profit':23,'OCI':24,'Comprehensive Income':25}
BS_ROWS = {'Cash':37,'Trade Receivables':38,'Other Receivables':39,'Inventory':40,'Advances':41,'Prepaid Expenses':42,'Other Current Assets':43,'Current Assets':44,'Net Fixed Assets':48,'Other Non-current Assets':49,'Non-current Assets':50,'Total Assets':51,'Bank Debt ST':53,'Trade Payables':54,'Other Payables ST':55,'Accruals':56,'Tax Payables':57,'Current Liabilities':58,'Bank Debt LT':60,'Other Payables LT':61,'Employee Benefits':62,'Non-current Liabilities':63,'Total Liabilities':64,'Share Capital':66,'Reserves':67,'Retained Earnings':68,'Equity':69}
BUDGET_ROWS={'Revenue':6,'COGS':7,'Gross Profit':9,'EBITDA':13,'Depreciation':14,'EBIT':15,'Profit Before Tax':17,'OCI':19,'Comprehensive Income':20,'NETCO':29,'OMG':30,'ITSOL':31}
SEGMENTS=['NETCO','OMG','ITSOL']
def number(v):
    return float(v) if isinstance(v,(float,int)) and not isinstance(v,bool) and math.isfinite(v) else float('nan')
def div(a,b):
    return a/b if math.isfinite(a) and math.isfinite(b) and b!=0 else float('nan')
def positive_div(a,b):
    return div(a,b) if math.isfinite(b) and b>0 else float('nan')
def delta(a,b):
    # Percentage change has an interpretable base only if the comparator is positive.
    return positive_div(a-b,b)
def contribution_valid(revenues,consolidated,tolerance=1.0):
    return (math.isfinite(consolidated) and consolidated>0
        and all(math.isfinite(v) and v>=0 for v in revenues)
        and sum(revenues)>0
        and abs(sum(revenues)-consolidated)<=min(tolerance,consolidated*0.0001))
def reconcile(d,year,notes,budget=False):
    checks = [
        ("Revenue vs BU",d.get("Revenue",float("nan"))-sum(d.get(k,float("nan")) for k in SEGMENTS)),
        ("Gross Profit",d["Revenue"]-d["COGS"]-d["Gross Profit"]),
        ("EBIT",d["Gross Profit"]-d["Operating Expenses"]-d["EBIT"]),
        ("Profit Before Tax",d["EBIT"]+d["Non-operating Net"]-d["Profit Before Tax"]),
        ("Net Profit",d["Profit Before Tax"]+d["Income Tax"]-d["Net Profit"])]
    if not budget and "Total Assets" in d:
        checks.append(("Neraca",d["Total Assets"]-d["Total Liabilities"]-d["Equity"]))
    for label,v in checks:
        prefix=f"{year} {'RKAP' if budget else 'Aktual'}: {label}"
        if not math.isfinite(v): notes.append(prefix+" — data belum lengkap.")
        elif abs(v)>1: notes.append(prefix+f" — selisih Rp {v:,.2f} juta; verifikasi sumber.")
    if budget:
        for k in ["Revenue",*SEGMENTS]:
            v=d.get(k,float("nan"))
            if math.isfinite(v) and v<=0: notes.append(f"{year} RKAP {k} tidak positif; pencapaian % tidak dihitung.")

def read(s,c,rows,scale):
    return {k:number(s[f'{c}{r}'].value)*scale for k,r in rows.items()}
def derived(d):
    for k in ['Gross Profit','EBITDA','EBIT','Net Profit','COGS']:
        d[k+' Margin' if k!='COGS' else 'COGS Ratio']=100*positive_div(d.get(k,float('nan')),d['Revenue'])
    if 'Current Assets' in d:
        d['Working Capital']=d['Current Assets']-d['Current Liabilities']
        d['Current Ratio']=positive_div(d['Current Assets'],d['Current Liabilities'])
        d['Quick Ratio']=positive_div(d['Cash']+d['Trade Receivables']+d['Other Receivables'],d['Current Liabilities'])
        d['Bank Debt']=d['Bank Debt ST']+d['Bank Debt LT']
        d['Bank Debt / Equity']=100*positive_div(d['Bank Debt'],d['Equity'])
        d['Liabilities / Equity']=100*positive_div(d['Total Liabilities'],d['Equity'])
        d['ROA (ending balance)']=100*positive_div(d['Net Profit'],d['Total Assets'])
        d['ROE (ending balance)']=100*positive_div(d['Net Profit'],d['Equity'])
    return d
def load_director(raw):
    w=load_workbook(BytesIO(raw),data_only=True,read_only=True,keep_links=False)
    try:
        if "FINANCIAL" in w.sheetnames or "PANDUAN" in w.sheetnames:
            return load_unified(w)
        names=['Income Statement Analysis','FS 2023-2025','Audited vs RKAP']
        if not all(n in w.sheetnames for n in names):
            raise ValueError('Format tidak sesuai Director Performance v3; tiga sheet sumber wajib tersedia.')
        s,f,b=[w[n] for n in names]
        if s['A4'].value!='PENDAPATAN USAHA' or b['B6'].value!='PENDAPATAN' or str(f['B51'].value).strip()!='JUMLAH ASET':
            raise ValueError('Struktur baris telah berubah. Gunakan format sumber yang sama.')
        scale=number(s['A1'].value)/1e6
        if not math.isfinite(scale) or scale<=0 or number(b['A1'].value)!=number(s['A1'].value):
            raise ValueError('Satuan rupiah sumber tidak valid atau tidak konsisten.')
        a=[]; p=[]; notes=[]
        for y,ic,fc,bc in zip(range(2020,2026),'BDFHJN','CDEFGH','DGJMPR'):
            expected=f"{'INHOUSE' if y==2025 else 'AUDITED'} DES {str(y)[-2:]}"
            if str(s[f'{ic}2'].value).strip()!=expected or f[f'{fc}4'].value!=y or b[f'{bc}4'].value!=y or str(b[f'{bc}3'].value).strip()!='RKAP':
                raise ValueError(f'Header sumber tahun {y} tidak sesuai.')
            d=read(s,ic,IS_ROWS,scale)
            d.update(read(f,fc,BS_ROWS,scale))
            d['EBITDA']=d['EBIT']+d['Depreciation'] if y>=2023 else float('nan')
            d['Year']=y; d['Status']='In-house' if y==2025 else 'Audited'
            reconcile(d,d["Year"] if d["Year"]!=2026 else "2026 YTD",notes)
            old_gp=number(f[f'{fc}9'].value)*scale
            if abs(old_gp-d['Gross Profit'])>1: notes.append(f'{y}: Gross Profit FS berbeda dari Income Statement Analysis; aplikasi memakai Income Statement Analysis.')
            if not math.isfinite(d['Revenue']) or not math.isfinite(d['Net Profit']):
                raise ValueError(f'Nilai utama {y} tidak tersedia. Hitung ulang dan simpan Excel sebelum upload.')
            a.append(derived(d))
            q=read(b,bc,BUDGET_ROWS,scale)
            tax=abs(number(b[f'{bc}18'].value)*scale)
            q.update({'Income Tax':-tax,'Net Profit':q['Profit Before Tax']-tax,'Operating Expenses':q['Gross Profit']-q['EBIT'],'Non-operating Net':q['Profit Before Tax']-q['EBIT'],'Year':y,'Status':'RKAP'})
            reconcile(q,q["Year"] if q["Year"]!=2026 else "2026 YTD",notes,budget=True)
            p.append(derived(q))
        forecast=read(s,'P',IS_ROWS,scale)
        forecast.update({'Year':2026,'Status':'Forecast','EBITDA':float('nan')})
        if str(s['P2'].value).strip()!='DES 26 (F)' or not math.isfinite(forecast['Revenue']): forecast=None
        else: forecast=derived(forecast)
        return pd.DataFrame(a).set_index('Year'),pd.DataFrame(p).set_index('Year'),forecast,notes
    finally: w.close()

# Simplified single-upload template. Financial amounts are all in Rp juta.
UNIFIED_FIN_KEYS=list(IS_ROWS)+list(BS_ROWS)
UNIFIED_RKAP_KEYS=list(BUDGET_ROWS)+["Income Tax"]
def table_metrics(s, keys, years):
    if s["B6"].value!="Metric": raise ValueError(f"{s.title}: header B6 harus Metric.")
    if [s.cell(6,3+i).value for i in range(len(years))]!=years:
        raise ValueError(f"{s.title}: kolom tahun tidak sesuai template.")
    records={}
    for row in s.iter_rows(min_row=7,max_col=2+len(years),values_only=True):
        key=row[1]
        if key is None or key not in keys: continue
        if key in records: raise ValueError(f"{s.title}: metric ganda {key}")
        values=row[2:]
        for y,v in zip(years,values):
            if v is not None and not math.isfinite(number(v)):
                raise ValueError(f"{s.title}: {key} {y} harus angka atau kosong; simpan ulang jika formula belum dihitung.")
        records[key]=[number(v) for v in values]
    if set(records)!=set(keys): raise ValueError(f"{s.title}: metric hilang: "+", ".join(set(keys)-set(records)))
    return {y:{k:records[k][i] for k in keys} for i,y in enumerate(years)}
def load_unified(w):
    required=["PANDUAN","FINANCIAL","RKAP","SDM","BU_COST","PROJECT","CASH_FLOW","EWS","RKAP_2027","ACTION_PLAN"]
    if not all(n in w.sheetnames for n in required): raise ValueError("Template SEP kurang sheet: "+", ".join(n for n in required if n not in w.sheetnames))
    version=w["PANDUAN"]["B5"].value
    if version not in ["SEP_V6.1_INPUT_V1","SEP_V6.2_INPUT_V2"]: raise ValueError("Versi template tidak dikenali.")
    ytd=version=="SEP_V6.2_INPUT_V2"
    ys=list(range(2020,2027)); fs=w["FINANCIAL"]; ps=w["RKAP"]
    expected=["Audited"]*5+["In-house","Forecast"]
    if [fs.cell(5,3+i).value for i in range(7)]!=expected:
        raise ValueError("Status periode FINANCIAL berubah; gunakan Audited 2020–24, In-house 2025 dan Forecast 2026.")
    if ytd and (fs["J5"].value!="Actual YTD Jan-Okt" or ps["I5"].value!="RKAP YTD Jan-Okt"):
        raise ValueError("Status actual/RKAP 2026 YTD tidak sesuai template.")
    f=table_metrics(fs,UNIFIED_FIN_KEYS,ys+(["2026 YTD"] if ytd else []))
    p=table_metrics(ps,UNIFIED_RKAP_KEYS,ys[:-1]+([2026] if ytd else []))
    a=[]; b=[]; notes=[]
    for y in ys[:-1]:
        d=f[y].copy()
        d.update(Year=y,Status=expected[y-2020],EBITDA=d["EBIT"]+d["Depreciation"] if y>=2023 else float("nan"))
        if not math.isfinite(d["Revenue"]) or not math.isfinite(d["Net Profit"]):
            raise ValueError(f"FINANCIAL: Revenue dan Net Profit {y} wajib diisi.")
        reconcile(d,d["Year"] if d["Year"]!=2026 else "2026 YTD",notes)
        a.append(derived(d))
        q=p[y].copy(); q.update(Year=y,Status="RKAP",**{"Net Profit":q["Profit Before Tax"]+q["Income Tax"],"Operating Expenses":q["Gross Profit"]-q["EBIT"],"Non-operating Net":q["Profit Before Tax"]-q["EBIT"]})
        reconcile(q,q["Year"] if q["Year"]!=2026 else "2026 YTD",notes,budget=True)
        b.append(derived(q))
    if ytd:
        d=f["2026 YTD"].copy()
        if not math.isfinite(d["Revenue"]) or not math.isfinite(d["Net Profit"]):
            raise ValueError("FINANCIAL: Revenue dan Net Profit aktual YTD 2026 wajib diisi.")
        d.update(Year=2026,Status="Actual YTD Jan-Okt",EBITDA=d["EBIT"]+d["Depreciation"])
        reconcile(d,d["Year"] if d["Year"]!=2026 else "2026 YTD",notes)
        a.append(derived(d))
        q=p[2026].copy()
        q.update(Year=2026,Status="RKAP YTD Jan-Okt",**{"Net Profit":q["Profit Before Tax"]+q["Income Tax"],"Operating Expenses":q["Gross Profit"]-q["EBIT"],"Non-operating Net":q["Profit Before Tax"]-q["EBIT"]})
        reconcile(q,q["Year"] if q["Year"]!=2026 else "2026 YTD",notes,budget=True)
        b.append(derived(q))
        notes.append("Actual 2026 = Januari–Oktober (IS per 31 Oktober); FY historis tidak setara periode. RKAP YTD harus diinput sesuai anggaran Januari–Oktober, bukan pro-rata FY atau forecast.")
        notes.append("Sumber awal IS 2026 YTD menggabungkan HPP, diskon penjualan dan overhead dalam COGS. Depresiasi terpisah, OCI, BU, neraca dan arus kas tidak tersedia pada sumber awal; lengkapi dari laporan aktual yang sesuai jika tersedia, bukan forecast.")
    forecast=f[2026].copy()
    forecast={k:forecast[k] for k in IS_ROWS}
    forecast.update(Year=2026,Status="Forecast",EBITDA=float("nan"))
    forecast=derived(forecast) if math.isfinite(forecast["Revenue"]) else None
    notes.append("Template terpadu: sumber awal 2022 Income Statement Analysis berbeda klasifikasi Gross Profit dari FS 2023-2025; historis menggunakan Income Statement Analysis. Forecast 2026 bukan actual.")
    return pd.DataFrame(a).set_index("Year"),pd.DataFrame(b).set_index("Year"),forecast,notes

def bu_performance_matrix(a,b,current,previous):
    """Classify revenue execution without pretending FY vs YTD is like-for-like."""
    comparable=(previous is not None and current in a.index and previous in a.index
                and current!=2026 and previous!=2026 and previous<current)
    rows=[]
    for bu in SEGMENTS:
        actual=number(a.loc[current,bu]) if current in a.index else float("nan")
        target=number(b.loc[current,bu]) if current in b.index else float("nan")
        prior=number(a.loc[previous,bu]) if comparable else float("nan")
        prior_target=number(b.loc[previous,bu]) if comparable and previous in b.index else float("nan")
        ach=100*div(actual,target) if target>0 else float("nan")
        growth=100*div(actual-prior,prior) if prior>0 else float("nan")
        target_change=100*div(target-prior_target,prior_target) if prior_target>0 and target>=0 else float("nan")
        ach_ok=math.isfinite(ach);g_ok=math.isfinite(growth)
        if ach_ok and g_ok:
            if ach>=100 and growth>=0: status="Growth & target tercapai"
            elif ach>=100: status="Target tercapai, revenue menurun"
            elif growth>=0: status="Revenue bertumbuh, target belum tercapai"
            else: status="Revenue menurun, target belum tercapai"
        else: status="Data / periode belum setara"
        rows.append({"BU":bu,"Revenue":actual,"RKAP":target,"Pencapaian %":ach,"Pertumbuhan %":growth,
            "Perubahan RKAP %":target_change,"Klasifikasi":status})
    return pd.DataFrame(rows).set_index("BU")
