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
# Compatibility layer: missing rows/columns/sheets remain unknown, never zero.
UNIFIED_FIN_KEYS=list(IS_ROWS)+list(BS_ROWS)
UNIFIED_RKAP_KEYS=list(BUDGET_ROWS)+["Income Tax"]
NAN=float("nan")
def blank_metrics(keys):
    return {k:NAN for k in keys}
def budget_record(q,y):
    q=q.copy()
    q.update(Year=y,Status="RKAP YTD Jan-Okt" if y==2026 else "RKAP",
        **{"Net Profit":q["Profit Before Tax"]+q["Income Tax"],
        "Operating Expenses":q["Gross Profit"]-q["EBIT"],
        "Non-operating Net":q["Profit Before Tax"]-q["EBIT"]})
    return q
def actual_record(d,y):
    d=d.copy()
    d.update(Year=y,Status="Actual YTD Jan-Okt" if y==2026 else "In-house" if y==2025 else "Audited",
             EBITDA=d["EBIT"]+d["Depreciation"] if y>=2023 else NAN)
    return d
def finalize(fin,budget,forecast,notes,years):
    a=[];b=[]
    for y in years:
        d=actual_record(fin.get(y,blank_metrics(UNIFIED_FIN_KEYS)),y)
        q=budget_record(budget.get(y,blank_metrics(UNIFIED_RKAP_KEYS)),y)
        label="2026 YTD" if y==2026 else y
        reconcile(d,label,notes)
        reconcile(q,label,notes,budget=True)
        a.append(derived(d));b.append(derived(q))
    if forecast is not None:
        forecast=forecast.copy()
        forecast.update(Year=2026,Status="Forecast",EBITDA=forecast["EBIT"]+forecast["Depreciation"])
        forecast=derived(forecast)
    return pd.DataFrame(a).set_index("Year"),pd.DataFrame(b).set_index("Year"),forecast,notes
def numeric_or_missing(v):
    return number(v)
def table_metrics(sheet,keys,statuses,notes):
    """Map verified year/status header and exact metric name; no positional guessing."""
    result={y:blank_metrics(keys) for y in statuses}
    if sheet is None: return result
    # Template values use Rp juta. Reject changed or missing unit label, not data itself.
    if str(sheet["B5"].value or "").strip().casefold()!="status / rp juta" or str(sheet["B6"].value or "").strip()!="Metric":
        notes.append(f"{sheet.title}: header/satuan Rp juta tidak terverifikasi; sheet tidak digunakan.")
        return result
    # Read header rows once, allowing missing/reordered year columns.
    hdr=list(sheet.iter_rows(min_row=5,max_row=6,max_col=min(sheet.max_column or 100,100),values_only=True))
    if len(hdr)<2: return result
    st_row,yr_row=hdr; selected={}
    for y,expected in statuses.items():
        hits=[i for i,(v,status) in enumerate(zip(yr_row,st_row)) if i>=2 and str(v).strip()==str(y) and str(status or "").strip().casefold()==expected.casefold()]
        if len(hits)==1: selected[y]=hits[0]
        else: notes.append(f"{sheet.title}: periode {y} tidak ditemukan atau ganda; nilainya kosong.")
    if not selected: return result
    found={}; duplicates=set(); invalid=[]
    max_col=max(selected.values())+1
    for row in sheet.iter_rows(min_row=7,max_col=max_col,values_only=True):
        key=str(row[1] or "").strip() if len(row)>1 else ""
        if key not in keys: continue
        if key in found: duplicates.add(key);continue
        found[key]={}
        for y,i in selected.items():
            v=row[i] if i<len(row) else None
            n=numeric_or_missing(v)
            if v is not None and str(v).strip()!="" and not math.isfinite(n):
                invalid.append(f"{key} ({y})")
            found[key][y]=n
    missing=[k for k in keys if k not in found]
    if missing: notes.append(f"{sheet.title}: baris metric belum tersedia: "+", ".join(missing)+".")
    if duplicates: notes.append(f"{sheet.title}: metric ganda diabaikan: "+", ".join(sorted(duplicates))+".")
    if invalid: notes.append(f"{sheet.title}: nilai nonnumerik/formula error dianggap kosong: "+", ".join(invalid[:12])+(" …" if len(invalid)>12 else "")+".")
    for k,values in found.items():
        if k not in duplicates:
            for y,v in values.items(): result[y][k]=v
    return result

def load_unified(w):
    notes=[]
    fs=w["FINANCIAL"] if "FINANCIAL" in w.sheetnames else None
    ps=w["RKAP"] if "RKAP" in w.sheetnames else None
    if fs is None: notes.append("FINANCIAL tidak tersedia. Nilai aktual/forecast belum dapat dihitung.")
    if ps is None: notes.append("RKAP tidak tersedia. Pencapaian dan deviasi target belum dapat dihitung.")
    version=w["PANDUAN"]["B5"].value if "PANDUAN" in w.sheetnames else None
    if version not in ["SEP_V6.1_INPUT_V1","SEP_V6.2_INPUT_V2"]:
        notes.append("PANDUAN/versi tidak tersedia atau berbeda. Periode hanya dibaca dari header tahun/status yang terverifikasi.")
    # The version or explicit YTD header identifies the 10-month period.
    def has_ytd(s):
        return s is not None and any(str(v or "").strip() in ("Actual YTD Jan-Okt","RKAP YTD Jan-Okt","2026 YTD")
            for row in s.iter_rows(min_row=5,max_row=6,max_col=100,values_only=True) for v in row)
    ytd=version=="SEP_V6.2_INPUT_V2" or has_ytd(fs) or has_ytd(ps)
    years=list(range(2020,2026))+([2026] if ytd else [])
    fin_status={**{y:"Audited" if y<2025 else "In-house" for y in range(2020,2026)},2026:"Forecast"}
    if ytd: fin_status["2026 YTD"]="Actual YTD Jan-Okt"
    rkap_status={y:"RKAP" if y<2026 else "RKAP YTD Jan-Okt" for y in years}
    metrics=table_metrics(fs,UNIFIED_FIN_KEYS,fin_status,notes)
    budget=table_metrics(ps,UNIFIED_RKAP_KEYS,rkap_status,notes)
    fin={y:metrics["2026 YTD" if y==2026 else y] for y in years}
    forecast={k:metrics[2026][k] for k in IS_ROWS}
    if not any(math.isfinite(v) for v in forecast.values()): forecast=None
    if ytd: notes.append("Actual 2026 dan RKAP 2026 adalah Januari–Oktober. Forecast FY terpisah; data yang belum tersedia tidak diestimasi.")
    notes.append("Template terpadu: sumber awal 2022 memiliki perbedaan klasifikasi Gross Profit; historis memakai Income Statement Analysis.")
    return finalize(fin,budget,forecast,notes,years)

def legacy_column(sheet,row,expected,kind=None):
    if sheet is None:return None
    max_col=min(sheet.max_column or 100,100)
    vals=next(sheet.iter_rows(min_row=row,max_row=row,max_col=max_col,values_only=True))
    kinds=next(sheet.iter_rows(min_row=3,max_row=3,max_col=max_col,values_only=True)) if kind else [None]*len(vals)
    hits=[i+1 for i,(v,k) in enumerate(zip(vals,kinds)) if str(v or "").strip()==str(expected) and (kind is None or str(k or "").strip()==kind)]
    if len(hits)!=1:return None
    from openpyxl.utils import get_column_letter
    return get_column_letter(hits[0])
# Expected labels from the original workbook. A shifted/deleted row must never
# be silently interpreted as a different financial metric.
LEGACY_LABELS={
    "Income Statement Analysis": dict(zip(IS_ROWS,[
        "PENDAPATAN USAHA","Tradding Business Unit (NETCO)","IT Solution Business Unit (ITSOL)",
        "Network Solution Business Unit (OMG)","HARGA POKOK PENDAPATAN","LABA KOTOR","BEBAN USAHA",
        "Biaya Administrasi","Biaya Marketing","Biaya Litbang","Biaya Penyusutan","LABA (RUGI) USAHA (EBIT)",
        "PENDAPATAN (BEBAN) DILUAR USAHA","LABA (RUGI) SEBELUM PAJAK","Pajak Penghasilan",
        "LABA (RUGI) BERSIH","Penghasilan Komprehensif Lain","LABA KOMPREHENSIF"])),
    "FS 2023-2025":dict(zip(BS_ROWS,[
        "Kas dan bank","Piutang usaha","Piutang lain-lain","Persediaan","Uangmuka","Biaya dibayar dimuka",
        "Aset Lancar Lainnya","Jumlah Aset Lancar","Aset tetap - bersih","Aset tidak lancar lainnya",
        "Jumlah Aset Tidak Lancar","JUMLAH ASET","Utang bank","Utang usaha","Utang lain-lain",
        "Beban masih harus dibayar","Utang pajak","Jumlah Liabilitas Jangka Pendek",
        "Utang bank - bagian jangka panjang","Utang lain-lain","Liabilitas imbalan pasca masa kerja",
        "Jumlah Liabilitas Jangka Panjang","JUMLAH LIABILITAS","Modal saham","Cadangan umum","Saldo laba","EKUITAS"])),
    "Audited vs RKAP":dict(zip([*BUDGET_ROWS,"Income Tax"],[
        "PENDAPATAN","BEBAN POKOK PENDAPATAN","Gross Profit","EBITDA","Depresiasi & Amortisasi",
        "EBIT","Pretax Profit","Penghasilan Komprehensif Lain","LABA (RUGI) TAHUN BERJALAN",
        "NETCO (2020 2021 : TRADING)","OMG (2020 2021 : NETSOL)","ITsol","Pajak Bersih"]))
}
def read_legacy(sheet,col,rows,scale,notes,group,year):
    result=blank_metrics(rows)
    if sheet is None or col is None or not math.isfinite(scale) or scale<=0:
        if sheet is not None:notes.append(f"{group} {year}: periode/satuan tidak terverifikasi; nilai dikosongkan.")
        return result
    from openpyxl.utils import column_index_from_string
    c=column_index_from_string(col)-1
    label_col=0 if group=="Income Statement Analysis" else 1
    grid=list(sheet.iter_rows(min_row=1,max_row=max(rows.values()),max_col=c+1,values_only=True))
    invalid=[]
    for k,r in rows.items():
        row=grid[r-1] if r<=len(grid) else ()
        actual_label=str(row[label_col] or "").strip().casefold() if label_col<len(row) else ""
        expected=LEGACY_LABELS[group][k].strip().casefold()
        if actual_label!=expected:
            invalid.append(k);continue
        result[k]=number(row[c])*scale if c<len(row) else NAN
    if invalid:
        # Labels are identical for every year's column, so emit this note only once.
        message=f"{group}: label baris tidak sesuai/hilang; metric dikosongkan: "+", ".join(invalid)+"."
        if message not in notes:notes.append(message)
    return result

def load_director(raw):
    w=load_workbook(BytesIO(raw),data_only=True,read_only=True,keep_links=False)
    try:
        if any(n in w.sheetnames for n in ("FINANCIAL","PANDUAN","RKAP")):
            return load_unified(w)
        names=["Income Statement Analysis","FS 2023-2025","Audited vs RKAP"]
        if not any(n in w.sheetnames for n in names):
            raise ValueError("Format Excel tidak dikenali. Gunakan template SEP Complete atau Director Performance v3.")
        notes=[]
        def section(name,anchor,label):
            if name not in w.sheetnames:
                notes.append(f"{name}: sheet belum tersedia.");return None
            sheet=w[name]
            if str(sheet[anchor].value or "").strip()!=label:
                notes.append(f"{name}: struktur baris tidak terverifikasi; sheet tidak digunakan untuk mencegah angka salah.");return None
            return sheet
        s=section(names[0],"A4","PENDAPATAN USAHA")
        fs=section(names[1],"B51","JUMLAH ASET")
        rp=section(names[2],"B6","PENDAPATAN")
        s_scale=number(s["A1"].value)/1e6 if s is not None else NAN
        p_scale=number(rp["A1"].value)/1e6 if rp is not None else NAN
        fs_scale=s_scale if math.isfinite(s_scale) and s_scale>0 else p_scale
        if math.isfinite(s_scale) and math.isfinite(p_scale) and s_scale!=p_scale:
            notes.append("Satuan Income Statement dan RKAP berbeda; masing-masing dikonversi ke Rp juta, neraca memakai basis Income Statement.")
        fin={};budget={};years=list(range(2020,2026))
        for y in years:
            ic=legacy_column(s,2,f"{'INHOUSE' if y==2025 else 'AUDITED'} DES {str(y)[-2:]}")
            fc=legacy_column(fs,4,y,"Realisasi")
            bc=legacy_column(rp,4,y,"RKAP")
            d=read_legacy(s,ic,IS_ROWS,s_scale,notes,names[0],y)
            d.update(read_legacy(fs,fc,BS_ROWS,fs_scale,notes,names[1],y))
            if fs is not None and fc and math.isfinite(fs_scale):
                old_gp=number(fs[f"{fc}9"].value)*fs_scale
                if abs(old_gp-d["Gross Profit"])>1: notes.append(f"{y}: Gross Profit FS berbeda dari Income Statement Analysis; memakai Income Statement Analysis.")
            fin[y]=d
            q=read_legacy(rp,bc,{**BUDGET_ROWS,"Income Tax":18},p_scale,notes,names[2],y)
            q["Income Tax"]=-abs(q["Income Tax"])
            budget[y]=q
        pc=legacy_column(s,2,"DES 26 (F)")
        forecast=read_legacy(s,pc,IS_ROWS,s_scale,notes,names[0],"Forecast 2026") if pc else None
        if forecast is not None and not any(math.isfinite(v) for v in forecast.values()):forecast=None
        notes.append("Format Director Performance lama dikenali. Forecast 2026 bukan actual; sheet tambahan dapat diisi manual.")
        return finalize(fin,budget,forecast,notes,years)
    finally:w.close()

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
