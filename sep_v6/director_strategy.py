"""Additional boardroom modules. Money inputs/outputs use Rp juta unless stated."""
import json, math
from io import BytesIO
from datetime import date,datetime
from openpyxl import load_workbook
import pandas as pd
import streamlit as st
import plotly.express as px
from director_core import SEGMENTS, contribution_valid
import director_visuals as viz

MENU=["SDM & productivity","BU & project profitability","Cash flow","Early warning system","RKAP 2027","Strategic recommendation","Management action plan"]
NAN=float("nan")
def num(v):
    try:
        z=float(v)
        return z if math.isfinite(z) else NAN
    except (TypeError,ValueError): return NAN
def safe(n,d): return n/d if math.isfinite(n) and math.isfinite(d) and d>0 else NAN
def pct(n,d): return 100*safe(n,d)
def nonneg(v): return num(v) if num(v)>=0 else NAN
def money(v): return "—" if not math.isfinite(num(v)) else ("Rp "+viz.local_num(num(v)/1000)+" miliar")
def percent(v): return "—" if not math.isfinite(num(v)) else viz.local_num(num(v))+"%"
def ratio(v): return "—" if not math.isfinite(num(v)) else viz.local_num(num(v))+"x"
def per_person(v): return "—" if not math.isfinite(num(v)) else "Rp "+viz.local_num(num(v))+" juta/orang"
def blank(): return NAN

HC_NUM=["Rata-rata HC","Biaya SDM direkt (Rp juta)","Biaya SDM indirect (Rp juta)","Revenue YTD manual (Rp juta)","Gross profit YTD manual (Rp juta)","Bulan YTD"]
HC_COL=["Year"]+HC_NUM
BU_NUM=["HPP (Rp juta)","Beban usaha alokasi (Rp juta)"]
BU_COL=["Year","BU"]+BU_NUM
PROJECT_NUM=["Year","Revenue (Rp juta)","Biaya langsung (Rp juta)","Beban proyek (Rp juta)"]
PROJECT_COL=["Year","BU","Project ID","Nama proyek","Status"]+PROJECT_NUM[1:]
CF_NUM=["Kas operasi neto","Kas investasi neto","Kas pendanaan neto","Efek kurs / lainnya","Capex (positif)","Kas awal manual","Kas akhir manual","Bulan YTD"]
CF_COL=["Year"]+CF_NUM
PLAN_NUM=["Growth NETCO %","Growth OMG %","Growth ITSOL %","Gross margin %","Growth OPEX %","Depresiasi Rp juta","Other net Rp juta","Pajak asumsi %","Rata-rata HC","Biaya SDM Rp juta"]
PLAN_COL=["Skenario"]+PLAN_NUM
ACTION_COL=["Prioritas","Isu / keputusan","Tindakan","PIC","Deadline (YYYY-MM-DD)","KPI / target","Status","Progress %","Catatan"]
RULE_COL=["Indikator","Arah","Warning","Critical"]
RULES=[
 ("Gross margin", "Min",30.,20.),
 ("Net margin", "Min",5.,2.),
 ("Pencapaian revenue RKAP", "Min",95.,80.),
 ("Current ratio", "Min",1.5,1.),
 ("Quick ratio", "Min",1.,.5),
 ("Bank debt / equity", "Max",50.,80.),
 ("Penurunan gross margin (pp)", "Max",3.,8.),
 ("MCR", "Max",20.,25.),
 ("Cash flow operasi (Rp juta)", "Min",0.,-1000.),
]
SCENARIOS=["Conservative","Base","Aggressive"]
def initial(a,forecast):
    years=sorted(set(a.index)|{2026})
    base=forecast or a.loc[2025].to_dict()
    gm=num(base.get("Gross Profit Margin")); other=num(base.get("Non-operating Net"))
    if not math.isfinite(gm): gm=30.
    return {
      "hc":pd.DataFrame([dict(Year=y,**{k:blank() for k in HC_NUM}) for y in years],columns=HC_COL),
      "bu":pd.DataFrame([dict(Year=y,BU=u,**{k:blank() for k in BU_NUM}) for y in a.index for u in SEGMENTS],columns=BU_COL),
      "project":pd.DataFrame(columns=PROJECT_COL),
      "cash":pd.DataFrame([dict(Year=y,**{k:blank() for k in CF_NUM}) for y in years],columns=CF_COL),
      "plan":pd.DataFrame([dict(zip(PLAN_COL,[s,g,g,g,max(0,min(100,gm+m)),g/2,blank(),other,22.,blank(),blank()])) for s,g,m in zip(SCENARIOS,[0.,10.,20.],[-2.,0.,2.])]),
      "action":pd.DataFrame(columns=ACTION_COL),
      "rules":pd.DataFrame(RULES,columns=RULE_COL)
    }
SCHEMAS={"hc":(HC_COL,HC_NUM),"bu":(BU_COL,BU_NUM),"project":(PROJECT_COL,PROJECT_NUM),"cash":(CF_COL,CF_NUM),"plan":(PLAN_COL,PLAN_NUM),"action":(ACTION_COL,["Progress %"]),"rules":(RULE_COL,["Warning","Critical"])}
FIXED={"hc":["Year"],"bu":["Year","BU"],"cash":["Year"],"plan":["Skenario"],"rules":["Indikator","Arah"]}
def normalize_frame(key,frame,template):
    cols,nums=SCHEMAS[key]
    if not set(cols).issubset(frame.columns): raise ValueError("Kolom tidak sesuai: "+key)
    f=frame[cols].copy()
    for c in nums: f[c]=pd.to_numeric(f[c],errors="coerce").replace([float("inf"),float("-inf")],NAN)
    if key in FIXED:
        ids=FIXED[key]
        if f[ids].duplicated().any(): raise ValueError("ID ganda: "+key)
        f=template[ids].merge(f,on=ids,how="left")
    else:
        for c in set(cols)-set(nums): f[c]=f[c].fillna("").astype(str)
    return f[cols]
INPUT_SHEETS={"hc":"SDM","bu":"BU_COST","project":"PROJECT","cash":"CASH_FLOW","rules":"EWS","plan":"RKAP_2027","action":"ACTION_PLAN"}
def empty_input(key,template):
    """Return editable schema with known IDs and unknown values, not fabricated inputs."""
    if key in FIXED:
        out=template[FIXED[key]].copy()
        for c in SCHEMAS[key][0]:
            if c not in out:out[c]=NAN
        return normalize_frame(key,out,template)
    return normalize_frame(key,pd.DataFrame(columns=SCHEMAS[key][0]),template)

def load_excel_inputs(raw,templates,notes=None):
    notes=notes if notes is not None else []
    w=load_workbook(BytesIO(raw),data_only=True,read_only=True,keep_links=False)
    try:
        if not any(n in w.sheetnames for n in ("FINANCIAL","PANDUAN","RKAP")):
            notes.append("Format awal: sheet SDM, biaya BU, proyek, cash flow dan action plan belum tersedia; gunakan input manual. Ambang EWS dan skenario bawaan hanya ilustrasi.")
            return templates
        result={}
        for k,name in INPUT_SHEETS.items():
            cols,nums=SCHEMAS[k]
            template=templates[k]
            result[k]=empty_input(k,template)
            if name not in w.sheetnames:
                notes.append(f"{name}: sheet tidak tersedia; menu tetap bisa diisi manual.")
                continue
            try:
                sheet=w[name]
                header=next(sheet.iter_rows(min_row=6,max_row=6,max_col=min(sheet.max_column or 100,100),values_only=True),())
                positions={c:[i for i,v in enumerate(header) if i>=1 and str(v or "").strip()==c] for c in cols}
                mapping={c:ix[0] for c,ix in positions.items() if len(ix)==1}
                unavailable=[c for c in cols if c not in mapping]
                if unavailable:
                    notes.append(f"{name}: kolom kosong/hilang/ganda: "+", ".join(unavailable)+". Nilai terkait tidak dihitung.")
                required=FIXED.get(k,[])
                if any(c not in mapping for c in required) or not mapping:
                    notes.append(f"{name}: kolom identitas tidak lengkap; disiapkan untuk input manual.")
                    continue
                rows=[]; invalid=0
                for i,row in enumerate(sheet.iter_rows(min_row=7,max_col=max(mapping.values())+1,values_only=True),7):
                    vals=[row[mapping[c]] if c in mapping and mapping[c]<len(row) else None for c in cols]
                    if all(v is None or v=="" for v in vals):continue
                    for j,col in enumerate(cols):
                        v=vals[j]
                        if v is None or v=="": vals[j]=None;continue
                        if col in nums or col=="Year":
                            if isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v):
                                vals[j]=None;invalid+=1
                        elif isinstance(v,(datetime,date)): vals[j]=v.strftime("%Y-%m-%d")
                        else: vals[j]=str(v).strip()
                    rows.append(vals)
                    if len(rows)>=10000:
                        notes.append(f"{name}: batas 10.000 baris tercapai; periksa apakah data selebihnya perlu dipisah.")
                        break
                if invalid:notes.append(f"{name}: {invalid} nilai bukan angka/formula error dikosongkan.")
                frame=pd.DataFrame(rows,columns=cols)
                if k in FIXED:
                    ids=FIXED[k]
                    if "Year" in ids:frame["Year"]=pd.to_numeric(frame["Year"],errors="coerce")
                    dup=frame[ids].duplicated(keep=False)
                    if dup.any():notes.append(f"{name}: {int(dup.sum())} baris ID ganda diabaikan untuk menghindari perhitungan dobel.")
                    frame=frame[~dup].copy()
                    # Explicit inner join: retain accepted identifiers only. Missing IDs are restored as blank input rows.
                    accepted=template[ids].merge(frame,on=ids,how="inner")
                    if len(accepted)<len(template):notes.append(f"{name}: {len(template)-len(accepted)} baris identitas belum tersedia; disiapkan kosong.")
                    if len(accepted)<len(frame):notes.append(f"{name}: {len(frame)-len(accepted)} baris ID di luar template diabaikan.")
                    frame=accepted
                result[k]=normalize_frame(k,frame,template)
            except Exception:
                notes.append(f"{name}: struktur data tidak dapat dibaca; menu disiapkan untuk input manual. Sheet lain tetap diproses.")
        return result
    finally:w.close()

def prepare(a,forecast,token,raw=None):
    templates=initial(a,forecast)
    if st.session_state.get("strategy_token")!=token:
        import_notes=[]
        imported=load_excel_inputs(raw,templates,import_notes) if raw is not None else templates
        st.session_state["strategy_import_notes"]=import_notes
        st.session_state["strategy_token"]=token
        st.session_state["strategy_data"]=imported
        st.session_state["strategy_bases"]={}
        st.session_state["strategy_epoch"]=0
        st.session_state["strategy_last_menu"]=None
    return templates
def snapshot(data):
    return json.dumps({"version":1,"unit":"Rp juta","tables":{k:json.loads(v.to_json(orient="records")) for k,v in data.items()}},ensure_ascii=False,indent=2,allow_nan=False)
def restore(raw,templates):
    payload=json.loads(raw)
    if payload.get("version")!=1 or payload.get("unit")!="Rp juta": raise ValueError("Versi/format backup tidak sesuai")
    result={}
    for k,t in templates.items():
        rows=payload["tables"].get(k)
        if not isinstance(rows,list) or len(rows)>10000: raise ValueError("Tabel backup tidak valid: "+k)
        f=pd.DataFrame(rows,columns=SCHEMAS[k][0])
        result[k]=normalize_frame(k,f,t)
    return result
def controls(templates):
    with st.expander("Backup & restore input tambahan"):
        st.caption("Input manual berada di sesi browser/server saat ini. Unduh backup JSON sebelum keluar; jangan bagikan file berisi informasi rahasia.")
        st.download_button("Unduh backup input V6",snapshot(st.session_state["strategy_data"]),"SEP_V6_management_inputs.json","application/json",key="strategy_download")
        f=st.file_uploader("Restore backup JSON",type=["json"],key="strategy_restore")
        if st.button("Terapkan backup",disabled=f is None):
            try:
                new=restore(f.getvalue(),templates)
                st.session_state["strategy_data"]=new
                st.session_state["strategy_bases"]={}
                st.session_state["strategy_epoch"]+=1
                st.success("Backup diterapkan.")
                st.rerun()
            except Exception as e: st.error(str(e))
def edit(key,template,config=None):
    data=st.session_state["strategy_data"]
    bases=st.session_state["strategy_bases"]
    if key not in bases: bases[key]=data[key].copy()
    columns,nums=SCHEMAS[key]
    cfg={c:st.column_config.NumberColumn(c,format="%.2f") for c in nums if c!="Year"}
    if "Year" in nums: cfg["Year"]=st.column_config.NumberColumn("Year",min_value=2020,max_value=2100,step=1,format="%d")
    cfg.update(config or {})
    f=st.data_editor(bases[key],key=f"strategy_{key}_{st.session_state['strategy_epoch']}",hide_index=True,
      use_container_width=True,num_rows="fixed" if key in FIXED else "dynamic",
      disabled=FIXED.get(key,[]),column_config=cfg)
    data[key]=normalize_frame(key,f,template)
    return data[key]
def nav(menu):
    if st.session_state["strategy_last_menu"]!=menu:
        st.session_state["strategy_bases"]={}
        st.session_state["strategy_epoch"]+=1
        st.session_state["strategy_last_menu"]=menu

def hc_calc(h,a):
    output=[]
    for _,r in h.iterrows():
        y=int(r.Year)
        hc=nonneg(r["Rata-rata HC"])
        direct=nonneg(r[HC_NUM[1]]); indirect=nonneg(r[HC_NUM[2]])
        cost=direct+indirect
        if y in a.index:
            rev=num(a.loc[y,"Revenue"]); gp=num(a.loc[y,"Gross Profit"]); period=10 if y==2026 else 12
            if y==2026 and num(r["Bulan YTD"])!=10: hc=cost=NAN
        else:
            period=num(r["Bulan YTD"]); valid=period==10
            rev=nonneg(r[HC_NUM[3]]) if valid else NAN; gp=num(r[HC_NUM[4]]) if valid else NAN
            if not valid: hc=cost=NAN
        output.append({"Year":y,"Bulan":period,"Basis":("YTD Jan-Okt" if y==2026 else "FY aktual") if y in a.index else "Manual Jan-Okt","Revenue":rev,"Gross Profit":gp,"Rata-rata HC":hc,"Biaya SDM":cost,"RPE":safe(rev,hc),"MCR %":pct(cost,rev),"GP per HC":safe(gp,hc),"Cost per HC":safe(cost,hc)})
    return pd.DataFrame(output).set_index("Year")
def bu_calc(f,a):
    rows=[]
    for _,r in f.iterrows():
        y=int(r.Year); u=r.BU
        rev=num(a.loc[y,u]); cogs=nonneg(r[BU_NUM[0]]); opex=nonneg(r[BU_NUM[1]])
        gp=rev-cogs; contribution=gp-opex
        rows.append({"Year":y,"BU":u,"Revenue":rev,"HPP":cogs,"Gross Profit":gp,"Gross margin %":pct(gp,rev),"Alokasi beban usaha":opex,"Operating contribution":contribution,"Operating margin %":pct(contribution,rev)})
    return pd.DataFrame(rows)
def project_calc(f):
    f=f.copy()
    f=f[f["Project ID"].str.strip().ne("") | f["Nama proyek"].str.strip().ne("")]
    if f.empty: return f.assign(**{"Gross Profit":pd.Series(dtype=float),"Profit":pd.Series(dtype=float),"Margin %":pd.Series(dtype=float)})
    for k in PROJECT_NUM[1:]: f[k]=f[k].map(nonneg)
    f["Gross Profit"]=f[PROJECT_NUM[1]]-f[PROJECT_NUM[2]]
    f["Profit"]=f["Gross Profit"]-f[PROJECT_NUM[3]]
    f["Margin %"]=[pct(n,d) for n,d in zip(f.Profit,f[PROJECT_NUM[1]])]
    return f
def cash_calc(f,a):
    rows=[]
    for _,r in f.iterrows():
        y=int(r.Year)
        opening=num(a.loc[y-1,"Cash"]) if y-1 in a.index else num(r["Kas awal manual"])
        reported=num(a.loc[y,"Cash"]) if y in a.index else num(r["Kas akhir manual"])
        if not math.isfinite(opening): opening=num(r["Kas awal manual"])
        if not math.isfinite(reported): reported=num(r["Kas akhir manual"])
        if y not in a.index and num(r["Bulan YTD"])!=10: reported=NAN
        cfo,cfi,cff,other,capex=[num(r[k]) for k in CF_NUM[:5]]
        if y==2026 and num(r["Bulan YTD"])!=10:
            cfo=cfi=cff=other=capex=NAN; reported=num(a.loc[y,"Cash"]) if y in a.index else NAN
        movement=cfo+cfi+cff+other; calculated=opening+movement
        rows.append({"Year":y,"Basis":("YTD Jan-Okt" if y==2026 else "FY aktual") if y in a.index else "Manual Jan-Okt","Bulan":(10 if y==2026 else 12) if y in a.index else num(r["Bulan YTD"]),"Kas awal":opening,"CFO":cfo,"CFI":cfi,"CFF":cff,"FX / lainnya":other,"Perubahan kas":movement,"Kas akhir hitung":calculated,"Kas akhir FS/manual":reported,"Selisih cek":calculated-reported,"FCF":cfo-nonneg(capex)})
    return pd.DataFrame(rows).set_index("Year")
def scenarios(f,base):
    rows=[]
    base_valid=contribution_valid([num(base.get(u)) for u in SEGMENTS],num(base.get("Revenue")))
    for _,r in f.iterrows():
        growth=[num(r["Growth "+u+" %"]) for u in SEGMENTS]
        revenues={u:num(base.get(u))*(1+g/100) if base_valid and math.isfinite(g) and g>=-100 else NAN for u,g in zip(SEGMENTS,growth)}
        revenue=sum(revenues.values()); margin=num(r["Gross margin %"])
        gp=revenue*margin/100 if 0<=margin<=100 else NAN
        og=num(r["Growth OPEX %"]); opex=num(base.get("Operating Expenses"))*(1+og/100) if og>=-100 else NAN
        dep=nonneg(r["Depresiasi Rp juta"]); ebit=gp-opex; ebitda=ebit+dep if dep<=opex else NAN
        other=num(r["Other net Rp juta"]); pbt=ebit+other; tax=num(r["Pajak asumsi %"])
        net=pbt-max(0,pbt)*tax/100 if 0<=tax<=100 else NAN
        hc=nonneg(r["Rata-rata HC"]); cost=nonneg(r["Biaya SDM Rp juta"])
        rows.append({"Skenario":r.Skenario,**revenues,"Revenue":revenue,"COGS":revenue-gp,"Gross Profit":gp,"Gross margin %":pct(gp,revenue),"OPEX":opex,"EBIT":ebit,"EBITDA":ebitda,"PBT":pbt,"Net Profit":net,"Net margin %":pct(net,revenue),"RPE":safe(revenue,hc),"MCR %":pct(cost,revenue)})
    return pd.DataFrame(rows).set_index("Skenario")
ADVICE={
 "Gross margin":("Margin proyek","Review pricing, HPP, procurement dan project mix.","Finance / Commercial","Gross margin sesuai target"),
 "Net margin":("Profitabilitas","Review OPEX dan beban di luar usaha; tentukan penghematan terukur.","Finance","Net margin sesuai target"),
 "Pencapaian revenue RKAP":("Sales execution","Validasi pipeline, conversion dan jadwal pengakuan pendapatan.","Sales / Business Unit","Revenue vs RKAP"),
 "Current ratio":("Modal kerja","Susun kalender kas dan kewajiban, prioritas collection dan pembayaran.","Finance","Current ratio sesuai target"),
 "Quick ratio":("Likuiditas cepat","Review aging piutang dan likuiditas; identifikasi dana yang terkunci.","Finance","Quick ratio sesuai target"),
 "Bank debt / equity":("Struktur pendanaan","Review tenor, covenant, refinancing dan kebutuhan pendanaan.","Finance / Direksi","Bank debt / equity"),
 "Penurunan gross margin (pp)":("Kualitas pertumbuhan","Rekonsiliasi margin proyek, negosiasi ulang harga/HPP dan evaluasi mix.","Commercial / Operations","Pemulihan margin (pp)"),
 "MCR":("Efisiensi SDM","Review utilisasi, penempatan tenaga kerja dan produktivitas; tidak otomatis mengurangi HC.","HR / Operations","MCR dan RPE"),
 "Cash flow operasi (Rp juta)":("Kualitas kas operasi","Review cash conversion, collection dan termin vendor; siapkan forecast kas.","Finance","CFO positif sesuai target"),
}
def warn_calc(a,b,y,prior,h,cash,rules):
    x=a.loc[y]; prev=a.loc[prior] if prior is not None else None
    values={"Gross margin":num(x["Gross Profit Margin"]),"Net margin":num(x["Net Profit Margin"]),
      "Pencapaian revenue RKAP":pct(num(x.Revenue),num(b.loc[y,"Revenue"])),
      "Current ratio":num(x["Current Ratio"]),"Quick ratio":num(x["Quick Ratio"]),"Bank debt / equity":num(x["Bank Debt / Equity"]),
      "Penurunan gross margin (pp)":num(prev["Gross Profit Margin"])-num(x["Gross Profit Margin"]) if prev is not None else NAN,
      "MCR":num(h.loc[y,"MCR %"]),"Cash flow operasi (Rp juta)":num(cash.loc[y,"CFO"])}
    out=[]
    for _,r in rules.iterrows():
        k=r.Indikator; v=values.get(k,NAN); w=num(r.Warning); c=num(r.Critical)
        valid=r.Arah in ("Min","Max") and math.isfinite(w) and math.isfinite(c) and (c<w if r.Arah=="Min" else c>w)
        if not math.isfinite(v) or not math.isfinite(w) or not math.isfinite(c): status="Data belum tersedia"
        elif not valid: status="Threshold tidak valid"
        elif (v<c if r.Arah=="Min" else v>c): status="Critical"
        elif (v<w if r.Arah=="Min" else v>w): status="Warning"
        else: status="Normal"
        out.append({"Indikator":k,"Actual":v,"Warning":w,"Critical":c,"Arah":r.Arah,"Status":status})
    return pd.DataFrame(out)
def recommendations(risks):
    issues=risks[risks.Status.isin(["Critical","Warning"])].copy()
    issues["order"]=issues.Status.map({"Critical":0,"Warning":1}); issues=issues.sort_values("order")
    items=[]
    for _,r in issues.iterrows():
        title,action,owner,kpi=ADVICE[r.Indikator]
        items.append({"Prioritas":r.Status,"Isu / keputusan":title+" | "+r.Indikator,"Tindakan":action,"PIC":owner,"Deadline (YYYY-MM-DD)":"","KPI / target":kpi,"Status":"Proposed","Progress %":0.,"Catatan":"Usulan berbasis indikator; validasi management."})
    return pd.DataFrame(items,columns=ACTION_COL)
def display(df, money_cols=(), pct_cols=(), person_cols=()):
    f=df.copy()
    for c in money_cols:
        if c in f: f[c]=f[c].map(money)
    for c in pct_cols:
        if c in f: f[c]=f[c].map(percent)
    for c in person_cols:
        if c in f: f[c]=f[c].map(per_person)
    f=f.rename(index=lambda y:viz.period(y) if str(y)=="2026" else y)
    st.dataframe(f,use_container_width=True)
def graph(df,fields,title,unit="Rp miliar",kind="bar"):
    viz.period_chart(df,fields,title,unit,kind)
def render(menu,a,b,forecast,current,previous,templates,presentation=False):
    data=st.session_state["strategy_data"]
    nav(menu)
    if menu=="SDM & productivity":
        st.subheader("Human capital economics")
        st.caption("RPE = revenue/rata-rata HC; MCR = (biaya SDM direct + indirect)/revenue. Masukkan biaya dalam Rp juta, 5.000 = Rp5 miliar secara numerik (ketik 5000). HC dan biaya harus sesuai periode; isi 0 eksplisit untuk biaya nihil. Hindari penghitungan ganda payroll di proyek dan G&A.")
        if not presentation:
            st.markdown("#### Input tahunan")
            edit("hc",templates["hc"])
        h=hc_calc(data["hc"],a); r=h.loc[current]
        for c,k,v in zip(st.columns(4),["RPE","MCR","Rata-rata headcount","Biaya SDM"],[per_person(r.RPE),percent(r["MCR %"]),viz.local_num(r["Rata-rata HC"],1) if math.isfinite(r["Rata-rata HC"]) else "—",money(r["Biaya SDM"])]): c.metric(k,v)
        graph(h.loc[2023:],["RPE","GP per HC","Cost per HC"],"Produktivitas per karyawan",unit="Rp juta/orang",kind="line")
        graph(h.loc[2023:],["MCR %"],"Manpower cost ratio","%",kind="line")
        viz.scatter_hc(h.loc[2023:])
        display(h,["Revenue","Gross Profit","Biaya SDM"],["MCR %"],["RPE","GP per HC","Cost per HC"])
        st.caption("2026 adalah YTD Jan–Okt (10 bulan); HC dan biaya harus sesuai cutoff. Revenue/GP 2026 dari FINANCIAL jika tersedia. Perbandingan RPE nominal dengan FY tidak setara periode.")
    elif menu=="BU & project profitability":
        st.subheader("Business unit profitability")
        st.caption("Revenue BU bersumber dari financial statement. HPP dan alokasi beban usaha diinput manual; profit proyek merupakan kontribusi sebelum pajak/biaya korporat yang tidak dialokasikan.")
        if not presentation: edit("bu",templates["bu"])
        v=bu_calc(data["bu"],a); u=v[v.Year==current].set_index("BU")
        display(u,["Revenue","HPP","Gross Profit","Alokasi beban usaha","Operating contribution"],["Gross margin %","Operating margin %"])
        graph(u,["Revenue","Gross Profit","Operating contribution"],f"BU profitability {viz.period(current)}")
        unit=st.selectbox("Tren profitabilitas BU",SEGMENTS,key="strategy_bu_trend")
        trend=v[(v.BU==unit)&(v.Year>=2023)].set_index("Year")
        graph(trend,["Revenue","Gross Profit","Operating contribution"],f"Tren {unit} (2026 YTD jika tersedia)")
        for col,actual in [("Revenue","Revenue"),("HPP","COGS"),("Alokasi beban usaha","Operating Expenses")]:
            total=u[col].sum(min_count=len(SEGMENTS)); diff=total-num(a.loc[current,actual])
            st.write(f"Rekonsiliasi {col} vs konsolidasi: **{money(diff)}**"+(" (belum lengkap)" if not math.isfinite(diff) else " (selisih alokasi)"))
        st.subheader("Project profitability")
        if not presentation:
            edit("project",templates["project"],{"BU":st.column_config.SelectboxColumn("BU",options=SEGMENTS),"Status":st.column_config.SelectboxColumn("Status",options=["Active","Completed","Pipeline"])})
        p=project_calc(data["project"])
        hist=p[p.Year.isin(a.index)&p.BU.isin(SEGMENTS)&p["Project ID"].str.strip().ne("")&p.Status.isin(["Active","Completed"])].copy()
        hist=hist[~hist.duplicated(["Year","Project ID"],keep=False)]
        if not hist.empty:
            trendp=hist.groupby("Year")[["Revenue (Rp juta)","Gross Profit","Profit"]].agg(lambda v:v.sum(min_count=len(v)))
            graph(trendp,["Revenue (Rp juta)","Gross Profit","Profit"],"Tren proyek terinput (2026 YTD; coverage dapat berbeda)")
        valid=p.Year.eq(current)&p.BU.isin(SEGMENTS)&p["Project ID"].str.strip().ne("")&p.Status.isin(["Active","Completed"])
        if not p.empty:
            dup=p.duplicated(["Year","Project ID"],keep=False)
            if dup.any(): st.warning("Project ID ganda pada tahun yang sama; dikeluarkan dari agregasi.")
            if (~valid & p.Year.eq(current)).any(): st.info("Baris pipeline, tanpa ID, BU/status tidak valid tidak masuk agregasi actual.")
            p=p[valid & ~dup].copy()
        display(p,PROJECT_NUM[1:]+["Gross Profit","Profit"],["Margin %"])
        if not p.empty:
            viz.project_matrix(p)
            q=p.groupby("BU")[["Revenue (Rp juta)","Gross Profit","Profit"]].agg(lambda v:v.sum(min_count=len(v)))
            graph(q,["Revenue (Rp juta)","Gross Profit","Profit"],"Ringkasan proyek yang diinput")
            for k in ["Revenue (Rp juta)","Gross Profit","Profit"]:
                if p[k].isna().any(): st.warning(f"{k}: ada data proyek belum lengkap; agregat terkait tidak dihitung sampai semua proyek yang termasuk lengkap.")
        st.caption("Proyek tidak otomatis dijumlahkan ke laba BU/konsolidasi agar tidak double-count. Masukkan angka aktual periode yang sama.")
    elif menu=="Cash flow":
        st.subheader("Cash flow & liquidity")
        st.caption("Semua input arus kas dalam Rp juta. Input CFO/CFI/CFF neto bertanda (+ masuk, − keluar), efek kurs/lainnya, capex sebagai angka positif. Masukkan 0 bila tidak ada. Kas aktual dari neraca, bukan estimasi arus kas.")
        if not presentation: edit("cash",templates["cash"])
        cf=cash_calc(data["cash"],a); row=cf.loc[current]
        for c,k in zip(st.columns(4),["CFO","FCF","Kas akhir FS/manual","Selisih cek"]): c.metric(k,money(row[k]))
        if math.isfinite(row["Selisih cek"]) and abs(row["Selisih cek"])>1: st.warning("Kas akhir hitung tidak cocok dengan kas neraca; periksa klasifikasi/arus kas lain. Toleransi pemeriksaan Rp1 juta.")
        viz.cash_bridge(row)
        graph(cf.loc[2023:],["CFO","CFI","CFF","FCF"],"Arus kas FY dan 2026 YTD")
        display(cf,[k for k in cf.columns if k not in ["Basis","Bulan"]])
        graph(a.loc[2023:],["Cash","Working Capital","Trade Receivables"],"Indikator modal kerja dari neraca")
        st.caption("FCF = CFO − capex; bukan total cash movement. Untuk 2026 masukkan kas akhir YTD dan bulan cutoff. Tanpa laporan arus kas, CFO/CFI/CFF tetap kosong.")
    elif menu in ["Early warning system","Strategic recommendation","Management action plan"]:
        if menu=="Early warning system" and not presentation:
            st.subheader("Early warning system")
            st.caption("Ambang awal bersifat ilustratif, bukan standar industri atau kebijakan resmi; edit sesuai risk appetite perusahaan. Dalam satuan indikator masing-masing; Min: lebih rendah buruk, Max: lebih tinggi buruk.")
            edit("rules",templates["rules"])
        h=hc_calc(data["hc"],a); cash=cash_calc(data["cash"],a)
        risks=warn_calc(a,b,current,previous,h,cash,data["rules"])
        rec=recommendations(risks)
        if not rec.empty:
            rec["Isu / keputusan"]=rec["Isu / keputusan"].map(lambda z:f"[{viz.period(current)}] "+z)
            rec["Catatan"]=f"Usulan EWS {viz.period(current)}; belum disetujui."
        if menu=="Early warning system":
            counts=risks.Status.value_counts()
            for c,k in zip(st.columns(5),["Critical","Warning","Normal","Data belum tersedia","Threshold tidak valid"]): c.metric(k,int(counts.get(k,0)))
            earlier=None
            if previous is not None:
                older=[y for y in a.index if y<previous]
                earlier=warn_calc(a,b,previous,max(older) if older else None,h,cash,data["rules"])
            viz.heatmap(risks,earlier,[viz.period(previous),viz.period(current)] if earlier is not None else [viz.period(current)])
            colored=risks.copy()
            icons={"Critical":"🔴 Critical","Warning":"🟡 Warning","Normal":"🟢 Normal"}
            colored["Status"]=colored.Status.map(lambda v:icons.get(v,"⚪ "+v))
            st.dataframe(colored,use_container_width=True,hide_index=True,column_config={k:st.column_config.NumberColumn(k,format="%.2f") for k in ["Actual","Warning","Critical"]})
            st.caption("Penurunan margin diukur dalam pp terhadap tahun pembanding. Untuk 2026, RKAP dan CFO berbasis YTD; batas CFO absolut perlu ditinjau sesuai periode. Threshold tidak valid dan data kosong tidak diberi status normal.")
        elif menu=="Strategic recommendation":
            st.subheader("Strategic recommendation")
            st.caption(f"Usulan keputusan berbasis hasil EWS {str(current)+' YTD Jan–Okt' if current==2026 else current}, bukan kesimpulan penyebab yang terverifikasi.")
            if rec.empty: st.info("Tidak ada warning/critical pada indikator yang dapat dihitung. Periksa indikator yang belum memiliki data.")
            for _,r in rec.iterrows():
                (st.error if r.Prioritas=="Critical" else st.warning)(r["Isu / keputusan"])
                st.write(r.Tindakan); st.caption(f"Fungsi yang disarankan: {r.PIC} | KPI: {r['KPI / target']}")
            missing=risks[~risks.Status.isin(["Critical","Warning","Normal"])]
            if not missing.empty: st.info("Perlu melengkapi/validasi: "+", ".join(missing.Indikator))
        else:
            st.subheader("Management action plan")
            st.caption("Action plan merupakan catatan lintas periode. Tambahkan usulan EWS untuk periode terpilih, lalu konfirmasi PIC, deadline, KPI dan status.")
            if not presentation and st.button("Tambahkan rekomendasi EWS ke action plan",disabled=rec.empty):
                current_actions=data["action"]
                additions=rec[~rec["Isu / keputusan"].isin(current_actions["Isu / keputusan"])]
                data["action"]=pd.concat([current_actions,additions],ignore_index=True)
                st.session_state["strategy_bases"].pop("action",None)
                st.session_state["strategy_epoch"]+=1
                st.rerun()
            if not presentation:
                edit("action",templates["action"],{"Prioritas":st.column_config.SelectboxColumn("Prioritas",options=["Critical","Warning","Normal","Strategic"]),"Status":st.column_config.SelectboxColumn("Status",options=["Proposed","Approved","In progress","Done","On hold"]),"Progress %":st.column_config.NumberColumn("Progress %",min_value=0,max_value=100)})
            act=data["action"]; filled=act[act["Isu / keputusan"].str.strip().ne("")]
            statuses=filled.Status.value_counts()
            for c,k,n in zip(st.columns(4),["Total action","Approved","In progress","Done"],[len(filled),statuses.get("Approved",0),statuses.get("In progress",0),statuses.get("Done",0)]): c.metric(k,int(n))
            if presentation: st.dataframe(filled,use_container_width=True,hide_index=True)
            if not filled.empty:
                dates=pd.to_datetime(filled["Deadline (YYYY-MM-DD)"],format="%Y-%m-%d",errors="coerce")
                viz.action_visual(filled,dates)
                invalid=(filled["Deadline (YYYY-MM-DD)"].str.strip().ne("") & dates.isna())
                if invalid.any(): st.warning("Deadline tidak valid; gunakan YYYY-MM-DD.")
                if ((filled["Progress %"]<0)|(filled["Progress %"]>100)).any(): st.warning("Progress harus 0–100.")
            st.download_button("Unduh Action Plan CSV",filled.to_csv(index=False).encode("utf-8-sig"),"SEP_V6_Action_Plan.csv","text/csv")
    elif menu=="RKAP 2027":
        st.subheader("RKAP 2027 — scenario planner")
        base=forecast or a.loc[2025].to_dict()
        if 2026 in a.index:
            st.write("Actual Jan–Okt 2026 (Rp miliar):",money(num(a.loc[2026,"Revenue"])), " | Net Profit:",money(num(a.loc[2026,"Net Profit"])))
        st.caption("Basis: "+("Forecast FY 2026 (bukan realisasi)" if forecast else "Actual 2025 (perubahan kumulatif hingga 2027)")+". Growth per BU, margin, OPEX, other net, pajak dan manpower dapat diubah. Default hanya ilustrasi, bukan target disetujui.")
        if not presentation: edit("plan",templates["plan"])
        if not contribution_valid([num(base.get(u)) for u in SEGMENTS],num(base.get("Revenue"))):
            st.warning("Revenue per BU pada basis skenario belum rekonsiliasi dengan konsolidasi; proyeksi revenue/laba tidak dihitung.")
        t=scenarios(data["plan"],base)
        graph(t,["Revenue","Gross Profit","Net Profit"],"Perbandingan tiga skenario 2027")
        viz.scenario_position(t)
        display(t,["NETCO","OMG","ITSOL","Revenue","COGS","Gross Profit","OPEX","EBIT","EBITDA","PBT","Net Profit"],["Gross margin %","Net margin %","MCR %"],["RPE"])
        st.caption("OPEX termasuk depresiasi, EBITDA = EBIT + depresiasi (opsional; tidak melebihi OPEX). Pajak ilustratif atas laba positif. MCR/RPE membutuhkan input biaya SDM/HC, bukan asumsi otomatis. Cash flow dan neraca 2027 tidak diproyeksikan tanpa asumsi tambahan.")
