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
def delta(a,b):
    return div(a-b,abs(b))
def read(s,c,rows,scale):
    return {k:number(s[f'{c}{r}'].value)*scale for k,r in rows.items()}
def derived(d):
    for k in ['Gross Profit','EBITDA','EBIT','Net Profit','COGS']:
        d[k+' Margin' if k!='COGS' else 'COGS Ratio']=100*div(d.get(k,float('nan')),d['Revenue'])
    if 'Current Assets' in d:
        d['Working Capital']=d['Current Assets']-d['Current Liabilities']
        d['Current Ratio']=div(d['Current Assets'],d['Current Liabilities'])
        d['Quick Ratio']=div(d['Cash']+d['Trade Receivables']+d['Other Receivables'],d['Current Liabilities'])
        d['Bank Debt']=d['Bank Debt ST']+d['Bank Debt LT']
        d['Bank Debt / Equity']=100*div(d['Bank Debt'],d['Equity'])
        d['Liabilities / Equity']=100*div(d['Total Liabilities'],d['Equity'])
        d['ROA (ending balance)']=100*div(d['Net Profit'],d['Total Assets'])
        d['ROE (ending balance)']=100*div(d['Net Profit'],d['Equity'])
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
            for label,check in [('Revenue vs segments',d['Revenue']-sum(d[k] for k in SEGMENTS)),('Gross profit',d['Revenue']-d['COGS']-d['Gross Profit']),('Neraca',d['Total Assets']-d['Total Liabilities']-d['Equity']),('Net profit',d['Profit Before Tax']+d['Income Tax']-d['Net Profit'])]:
                if not math.isfinite(check) or abs(check)>1: notes.append(f'{y}: {label} tidak rekonsiliasi / tidak tersedia (Rp juta: {check:.2f}).')
            old_gp=number(f[f'{fc}9'].value)*scale
            if abs(old_gp-d['Gross Profit'])>1: notes.append(f'{y}: Gross Profit FS berbeda dari Income Statement Analysis; aplikasi memakai Income Statement Analysis.')
            if not math.isfinite(d['Revenue']) or not math.isfinite(d['Net Profit']):
                raise ValueError(f'Nilai utama {y} tidak tersedia. Hitung ulang dan simpan Excel sebelum upload.')
            a.append(derived(d))
            q=read(b,bc,BUDGET_ROWS,scale)
            tax=abs(number(b[f'{bc}18'].value)*scale)
            q.update({'Income Tax':-tax,'Net Profit':q['Profit Before Tax']-tax,'Operating Expenses':q['Gross Profit']-q['EBIT'],'Non-operating Net':q['Profit Before Tax']-q['EBIT'],'Year':y,'Status':'RKAP'})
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
        for label,check in [("Revenue vs segments",d["Revenue"]-sum(d[k] for k in SEGMENTS)),("Gross Profit",d["Revenue"]-d["COGS"]-d["Gross Profit"]),("Neraca",d["Total Assets"]-d["Total Liabilities"]-d["Equity"]),("Net Profit",d["Profit Before Tax"]+d["Income Tax"]-d["Net Profit"])]:
            if not math.isfinite(check) or abs(check)>1: notes.append(f"{y}: {label} tidak rekonsiliasi / data tidak lengkap (Rp juta: {check:.2f}).")
        a.append(derived(d))
        q=p[y].copy(); q.update(Year=y,Status="RKAP",**{"Net Profit":q["Profit Before Tax"]+q["Income Tax"],"Operating Expenses":q["Gross Profit"]-q["EBIT"],"Non-operating Net":q["Profit Before Tax"]-q["EBIT"]})
        b.append(derived(q))
    if ytd:
        d=f["2026 YTD"].copy()
        if not math.isfinite(d["Revenue"]) or not math.isfinite(d["Net Profit"]):
            raise ValueError("FINANCIAL: Revenue dan Net Profit aktual YTD 2026 wajib diisi.")
        d.update(Year=2026,Status="Actual YTD Jan-Okt",EBITDA=d["EBIT"]+d["Depreciation"])
        for label,check in [("Revenue vs segments",d["Revenue"]-sum(d[k] for k in SEGMENTS)),("Gross Profit",d["Revenue"]-d["COGS"]-d["Gross Profit"]),("Neraca",d["Total Assets"]-d["Total Liabilities"]-d["Equity"]),("Net Profit",d["Profit Before Tax"]+d["Income Tax"]-d["Net Profit"])]:
            if not math.isfinite(check) or abs(check)>1: notes.append(f"2026 YTD: {label} belum lengkap / selisih (Rp juta: {check:.2f}).")
        a.append(derived(d))
        q=p[2026].copy()
        q.update(Year=2026,Status="RKAP YTD Jan-Okt",**{"Net Profit":q["Profit Before Tax"]+q["Income Tax"],"Operating Expenses":q["Gross Profit"]-q["EBIT"],"Non-operating Net":q["Profit Before Tax"]-q["EBIT"]})
        b.append(derived(q))
        notes.append("Actual 2026 = Januari–Oktober (IS per 31 Oktober); FY historis tidak setara periode. RKAP YTD harus diinput sesuai anggaran Januari–Oktober, bukan pro-rata FY atau forecast.")
        notes.append("COGS 2026 YTD menggabungkan HPP, diskon penjualan dan overhead sesuai IS. Depresiasi terpisah, OCI, BU, neraca dan arus kas tidak tersedia pada IS; jangan gunakan forecast untuk mengisi actual.")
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
            if ach>=100 and growth>=0:
                status="Growth & target tercapai"
                advice="Pertahankan eksekusi kontrak, evaluasi kapasitas untuk ekspansi, dan validasi margin serta arus kas sebelum menambah investasi."
            elif ach>=100 and growth<0:
                status="Target tercapai, revenue menurun"
                advice="Validasi dasar RKAP dan perubahan portofolio pelanggan/proyek; susun rencana pemulihan revenue, ukur pipeline serta margin."
            elif ach<100 and growth>=0:
                status="Revenue bertumbuh, target belum tercapai"
                advice="Review pipeline, conversion rate, pengakuan revenue dan kendala delivery; sesuaikan rencana eksekusi untuk menutup deviasi."
            else:
                status="Revenue menurun, target belum tercapai"
                advice="Lakukan review akar masalah penjualan dan delivery, susun recovery plan terukur, dan evaluasi kelayakan proyek serta kebutuhan biaya."
            analysis=f"Pencapaian RKAP {ach:.2f}%; perubahan revenue vs FY {previous} {growth:+.2f}%."
        else:
            status="Data / periode belum setara"
            if ach_ok:
                analysis=f"Pencapaian RKAP {ach:.2f}%. Pertumbuhan belum bisa dibandingkan pada periode setara atau basis positif."
                advice=("Evaluasi pemenuhan target periode dan lengkapi revenue pembanding yang setara; "
                        "jangan menyimpulkan pertumbuhan dari capaian anggaran.")
            elif g_ok:
                analysis=f"Perubahan revenue vs FY {previous} {growth:+.2f}%; RKAP positif/aktual untuk pencapaian belum tersedia."
                advice="Lengkapi RKAP resmi per BU untuk periode yang sama; evaluasi perubahan revenue dan konfirmasi penyebab berdasarkan data proyek."
            else:
                analysis="Pencapaian dan/atau pertumbuhan belum dapat dihitung secara valid."
                advice="Konfirmasi revenue aktual, anggaran resmi per BU, dan data pembanding dengan periode setara."
            if current==2026:
                analysis+=" FY historis tidak setara dengan Jan–Okt 2026."
        if math.isfinite(target_change):
            analysis+=f" RKAP berubah {target_change:+.2f}% vs FY {previous}."
            if target_change<0:
                advice+=" Konfirmasi penurunan target kepada Finance/Commercial sebelum menilai keberhasilan."
        rows.append({"BU":bu,"Revenue":actual,"RKAP":target,"Pencapaian %":ach,"Pertumbuhan %":growth,
            "Perubahan RKAP %":target_change,"Klasifikasi":status,"Analisa":analysis,"Rekomendasi":advice})
    return pd.DataFrame(rows).set_index("BU")
