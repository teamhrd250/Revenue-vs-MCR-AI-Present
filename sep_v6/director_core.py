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
