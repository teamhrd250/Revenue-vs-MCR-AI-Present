import math
import hashlib
import base64
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from director_core import load_director, delta, positive_div, SEGMENTS, bu_performance_matrix, contribution_valid
import director_strategy as strategy
import director_visuals as viz

st.set_page_config(page_title="STARCOM | Director Performance",layout="wide",initial_sidebar_state="expanded")
st.markdown("""<style>
.block-container {max-width: 1450px; padding-top: 4.75rem; padding-bottom: 3rem;}
[data-testid="stMetric"] {border:1px solid #E0E5EF;border-top:3px solid #30318B;border-radius:12px;padding:15px 18px;background:#FFFFFF;box-shadow:0 2px 8px #23314B0D;}
[data-testid="stMetricValue"] {font-size:clamp(1.15rem, 1.75vw, 1.65rem); overflow-wrap:anywhere;}
[data-testid="stMetricLabel"] {white-space:normal;}
[data-testid="stImage"] img {object-fit:contain; max-width:100%; height:auto;}
h1 {letter-spacing:-.035em;color:#30318B;}
.st-key-starcom_brand h1 {padding-top:0.1rem; padding-bottom:0.15rem; color:#30318B !important;}
.st-key-starcom_brand [data-testid="stVerticalBlock"] {gap:0.45rem;}
    h2,h3 {color:#30318B;}
    [data-testid="stSidebar"] {background:#F5F6FA;}
    [data-testid="stMain"] {background:#F8F9FC;}
    [data-testid="stMetricValue"],[data-testid="stMetricLabel"] {color:#24314B;}
</style>""",unsafe_allow_html=True)
with st.container(key="starcom_brand"):
    logo64=base64.b64encode(viz.LOGO).decode("ascii")
    st.markdown(f'''<div style="display:flex;justify-content:flex-end;width:100%;"><img src="data:image/webp;base64,{logo64}" alt="STARCOM" style="width:210px;max-width:100%;height:auto;object-fit:contain;"/></div>''',unsafe_allow_html=True)
    st.title("Director Performance")
    st.caption("PT STARCOM SOLUSINDO · STRATEGIC EXECUTIVE PRESENTATION | V7.5")
    st.caption("Confidential · Internal Management Only")
with st.sidebar:
    st.header("Data & periode")
    file=st.file_uploader("Upload Excel SEP V6.2 Complete / Director Performance (format awal)",type=["xlsx"])
    st.caption("Data dibaca untuk sesi ini; tidak ditulis ke repository atau database.")
if not file:
    st.info("Dua format didukung: SEP_V6_2_Complete_Input_Template.xlsx dan Director Performance 2023 - 2025 v3.xlsx. Data yang belum tersedia tidak diisi nol.")
    st.markdown("### Agenda management review")
    st.write("Executive overview · Income statement · Actual vs RKAP · Business portfolio · Financial health · Profit bridge · Outlook & scenario · SDM & productivity · BU & project profitability · Cash flow · Early warning system · RKAP 2027 · Strategic recommendation · Management action plan · Data audit")
    st.stop()
try:
    a,b,forecast,notes=load_director(file.getvalue())
except Exception as e:
    st.warning(f"Workbook belum dapat dibuka: {e}. Gunakan salah satu format yang didukung.")
    st.stop()
try:
    templates=strategy.prepare(a,forecast,hashlib.sha256(file.getvalue()).hexdigest(),file.getvalue())
except Exception:
    # Optional modules must not stop access to the validated financial data.
    templates=strategy.prepare(a,forecast,hashlib.sha256(file.getvalue()).hexdigest()+"-optional-fallback",None)
    st.session_state["strategy_import_notes"]=["Input tambahan belum dapat dibaca; disiapkan untuk pengisian manual."]
notes=notes+st.session_state.get("strategy_import_notes",[])
st.success(f"Excel berhasil dibaca: {getattr(file,'name','Workbook Excel')}")
st.caption("Data kosong atau tidak valid ditampilkan —. Lihat Data audit untuk rincian; menu lainnya tetap dapat dibuka.")

def period_label(y): return "2026 YTD Jan–Okt" if y==2026 else str(y)
presentation=st.toggle("Mode presentasi",key="director_presentation")
if presentation:
    st.markdown("""<style>
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {display:none !important;}
    .block-container {max-width: 1800px; padding-top: 4.75rem;}
    [data-testid="stToolbar"] {display:none;}
    .st-key-director_keyboard_triggers, .st-key-director_prev_slide, .st-key-director_next_slide {display:none !important;}
    </style>""",unsafe_allow_html=True)
    st.caption("Mode presentasi: tekan ← / → di keyboard atau pilih agenda langsung. F11 untuk layar penuh.")
menu_options=["Executive overview","Income statement","Actual vs RKAP","Business portfolio","Financial health","Profit bridge","Outlook & scenario"]+strategy.MENU+["Data audit"]
def change_slide(step):
    index=menu_options.index(st.session_state.get("director_menu",menu_options[0]))
    st.session_state["director_menu"]=menu_options[max(0,min(len(menu_options)-1,index+step))]

with (st.container() if presentation else st.sidebar):
    cols=st.columns([1,1,1]) if presentation else [st.container() for _ in range(3)]
    history=cols[0].checkbox("Sertakan historis 2020–2022",value=False,key="director_history")
    years=list(a.index if history else a.index[a.index>=2023])
    populated=[y for y in years if a.loc[y,["Revenue","Net Profit","Gross Profit","Total Assets"]].notna().any()]
    default_year=populated[-1] if populated else years[-1]
    current=cols[1].selectbox("Tahun analisis",years,index=years.index(default_year),key="director_current",format_func=period_label)
    others=[y for y in years if y<current]
    previous=cols[2].selectbox("Tahun pembanding",others,index=len(others)-1,key="director_previous",format_func=period_label) if others else None
    if presentation:
        active=st.session_state.get("director_menu",menu_options[0])
        index=menu_options.index(active) if active in menu_options else 0
        st.caption(f"Agenda Presentasi · Slide {index+1} / {len(menu_options)}")
        menu=st.selectbox("Agenda presentasi",menu_options,key="director_menu",label_visibility="collapsed")
        # Hidden callback widgets are a bridge from the browser keyboard to Streamlit state.
        with st.container(key="director_keyboard_triggers"):
            st.button("←",key="director_prev_slide",disabled=index==0,on_click=change_slide,args=(-1,))
            st.button("→",key="director_next_slide",disabled=index==len(menu_options)-1,on_click=change_slide,args=(1,))
    else:
        menu=st.selectbox("Agenda presentasi",menu_options,key="director_menu")
    st.caption(f"Realisasi {current}: {a.loc[current,'Status']}. Satuan utama Rp miliar; produktivitas per orang dalam Rp juta/orang.")
# Attach the keyboard controller only in presentation mode.
# It activates hidden callback widgets; only the agenda selector is visible.
if presentation:
    components.html("""
<script>
(() => {
    try {
        const host = window.parent;
        const doc = host.document;
        const frame = window.frameElement;
        const slot = "__starcomPresentationKeyboard";
        if (typeof host[slot] === "function") host[slot]();

        const handler = (event) => {
            if (frame && !frame.isConnected) { cleanup(); return; }
            if (event.defaultPrevented || event.repeat || event.ctrlKey ||
                event.altKey || event.metaKey || event.shiftKey || event.isComposing) return;
            if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
            const target = event.target;
            if (target && target.closest && target.closest(
                'input, textarea, select, [contenteditable]:not([contenteditable="false"]), [role="combobox"], [role="listbox"], [role="option"], [role="slider"], [role="spinbutton"], [role="textbox"], [role="grid"]'
            )) return;

            const previous = event.key === "ArrowLeft";
            const key = previous ? "director_prev_slide" : "director_next_slide";
            const label = previous ? "←" : "→";
            const main = doc.querySelector('[data-testid="stMain"]') || doc;
            const button = main.querySelector('.st-key-' + key + ' button') ||
                Array.from(main.querySelectorAll('button')).find(
                    el => el.textContent.trim() === label
                );
            if (!button) return;
            event.preventDefault();
            if (!button.disabled && button.getAttribute("aria-disabled") !== "true") button.click();
        };
        const cleanup = () => {
            doc.removeEventListener("keydown", handler, true);
            if (host[slot] === cleanup) delete host[slot];
        };
        host[slot] = cleanup;
        doc.addEventListener("keydown", handler, true);
        window.addEventListener("pagehide", cleanup, { once: true });
    } catch (error) {
        // In restrictive browser embeds, the agenda dropdown still works.
        console.warn("Presentation keyboard navigation unavailable in this browser embed.", error);
    }
})();
</script>
""", height=0, scrolling=False)
strategy.nav(menu)
st.caption(f"PERIODE {period_label(current)}" + (f"  |  PEMBANDING {period_label(previous)}" if previous else "") + f"  |  {a.loc[current,'Status'].upper()}")
if history: st.warning("2020–2022: klasifikasi berbeda dari 2023–2025. EBITDA lama tidak ditampilkan untuk menghindari perbandingan yang menyesatkan.")
if 2026 in a.index:
    st.caption("FY = 12 bulan | YTD 2026 = Jan–Okt (10 bulan) | — = data belum tersedia / basis tidak valid. Grafik histori menampilkan semua periode yang dipilih.")
    if current==2026: st.info("Aktual Jan–Okt 2026 bukan FY. Pertumbuhan nominal terhadap FY tidak dihitung; forecast FY dan RKAP YTD tetap terpisah.")
x=a.loc[current]; old=a.loc[previous] if previous else None; plan=b.loc[current]
def fmt(n,unit="money"):
    if not math.isfinite(n): return "—"
    if unit=="money": return f"Rp {viz.local_num(n/1000)} miliar"
    if unit=="pct": return f"{viz.local_num(n)}%"
    return f"{viz.local_num(n)}x"
def fmt_signed(n,unit="money"):
    if not math.isfinite(n): return "—"
    return ("+" if n>0 else "−" if n<0 else "")+fmt(abs(n),unit)
def metric(k,unit="money",diff=True,inverse=False):
    z=None
    if old is not None and diff and not (current==2026 and (unit=="money" or k.startswith(("ROA","ROE")))):
        d=x[k]-old[k] if unit!="money" else 100*delta(x[k],old[k])
        if math.isfinite(d): z=f"{viz.local_num(d,signed=True)} "+({"money":"%","pct":"pp","ratio":"x"}[unit])
    st.metric(k,fmt(x[k],unit),z,delta_color="inverse" if inverse else "normal",help="Perubahan terhadap tahun pembanding.")
def chart(data,keys,title,unit="money",kind="line"):
    viz.period_chart(data,keys,title,{"money":"Rp miliar","pct":"%","ratio":"x"}[unit],kind)
def table(keys,unit="money"):
    t=a.loc[years,keys].T
    for col in t.columns: t[col]=t[col].map(lambda z:fmt(z,unit))
    if old is not None and not (current==2026 and unit=="money"):
        def change(k):
            if current==2026 and k.startswith(("ROA","ROE")): return "—"
            d=100*delta(x[k],old[k]) if unit=="money" else x[k]-old[k]
            return (viz.local_num(d,signed=True)+{"money":"%","pct":" pp","ratio":"x"}[unit]) if math.isfinite(d) else "—"
        t[("Perubahan (%)" if unit=="money" else "Selisih (pp)" if unit=="pct" else "Selisih (x)")]=[change(k) for k in keys]
    t=t.rename(columns={y:period_label(y) for y in years})
    st.dataframe(t,use_container_width=True)
def insight():
    if old is not None:
        rev=100*delta(x.Revenue,old.Revenue); gp=100*delta(x["Gross Profit"],old["Gross Profit"]); gm=x["Gross Profit Margin"]-old["Gross Profit Margin"]
        st.markdown("#### Management takeaway")
        if current==2026:
            st.write(f"Revenue kumulatif Jan–Okt setara **{fmt(100*positive_div(x.Revenue,old.Revenue),'pct')}** dari FY {previous}; selisih gross margin **{viz.local_num(gm,signed=True)} pp**. Bukan YoY periode setara.")
            if forecast and math.isfinite(forecast["Revenue"]):
                st.write(f"Revenue terhadap forecast FY 2026: **{fmt(100*positive_div(x.Revenue,forecast['Revenue']),'pct')}** (bukan RKAP YTD).")
            return
        st.write(f"Perubahan revenue **{fmt_signed(rev,'pct')}**, gross profit **{fmt_signed(gp,'pct')}**, dan gross margin **{viz.local_num(gm,signed=True)} pp** dibanding FY {previous}.")
        if rev>0 and gm<0: st.warning("Pertumbuhan belum disertai perbaikan margin. Telaah perubahan harga, HPP dan mix proyek sebelum menetapkan target ekspansi.")
        elif gm>0: st.success("Margin membaik terhadap pembanding. Verifikasi keberlanjutan dari mix proyek dan biaya.")
        if x["Current Ratio"]<old["Current Ratio"]: st.write("Current ratio menurun; evaluasi kebutuhan modal kerja dan kemampuan penagihan.")
if menu=="Executive overview":
    for c,k,u in zip(st.columns(4),["Revenue","Gross Profit Margin","EBITDA","Net Profit"],["money","pct","money","money"]):
        with c: metric(k,u)
    c,d=st.columns(2)
    with c: chart(a.loc[years],["Revenue","Gross Profit","Net Profit"],"Pendapatan & laba per periode",kind="bar")
    with d: chart(a.loc[years],["Gross Profit Margin","EBITDA Margin","Net Profit Margin"],"Kualitas profitabilitas","pct")
    viz.financial_trajectory(a.loc[years])
    if current==2026 and forecast:
        viz.progress("Revenue aktual Jan–Okt / forecast FY 2026",x.Revenue,forecast["Revenue"])
        st.caption("Pencapaian nominal forecast FY; bukan RKAP YTD.")
    insight()
    table(["Revenue","COGS","Gross Profit","EBITDA","EBIT","Net Profit"])
elif menu=="Income statement":
    chart(a.loc[years],["Revenue","COGS","Operating Expenses","Net Profit"],"Pendapatan, biaya dan laba",kind="bar")
    table(["Revenue","COGS","Gross Profit","Operating Expenses","Administration","Marketing","R&D","Depreciation","EBITDA","EBIT","Non-operating Net","Profit Before Tax","Income Tax","Net Profit","OCI","Comprehensive Income"])
    chart(a.loc[years],["Gross Profit Margin","COGS Ratio","Net Profit Margin"],"Common-size income statement","pct")
elif menu=="Actual vs RKAP":
    if current==2026: st.caption("RKAP Januari–Oktober 2026 wajib sesuai anggaran resmi. Jika kosong, deviasi tidak dihitung.")
    keys=["Revenue","COGS","Gross Profit","Operating Expenses","EBITDA","EBIT","Net Profit"]
    t=pd.DataFrame({"Actual":x[keys].astype(float),"RKAP":plan[keys].astype(float)})
    comparison=viz.variance_data(t).rename(columns={"Status":"Interpretasi"})
    viz.rkap_dashboard(t)
    t=comparison
    t["Pencapaian %"]= [fmt(100*positive_div(v,r),"pct") if k not in viz.COST_KEYS else "—" for k,v,r in zip(t.index,t.Actual,t.RKAP)]
    for k in ["Actual","RKAP"]: t[k]=t[k].map(fmt)
    t["Deviasi"]=t["Deviasi"].map(fmt_signed)
    t["Deviasi %"]=t["Deviasi %"].map(lambda n:fmt_signed(n,"pct"))
    st.dataframe(t,use_container_width=True)
    st.caption("Deviasi = aktual − RKAP; deviasi % = deviasi / RKAP positif. Pencapaian = aktual / RKAP positif (indikator pendapatan/laba). Biaya lebih rendah dinilai favorable nominal, belum mempertimbangkan volume penjualan.")
elif menu=="Business portfolio":
    bu_matrix=bu_performance_matrix(a,b,current,previous)
    reconciled=[y for y in years if contribution_valid(a.loc[y,SEGMENTS],a.loc[y,"Revenue"])]
    if reconciled:
        data_bu=a.loc[years,SEGMENTS].copy()
        data_bu.loc[~data_bu.index.isin(reconciled),:]=float("nan")
        viz.period_chart(data_bu,SEGMENTS,"Komposisi revenue BU (terekonsiliasi)",stack=True)
    else: st.info("Komposisi revenue BU belum tersedia.")
    if len(reconciled)<len(years):
        st.caption("Komposisi tidak ditampilkan untuk periode yang belum rekonsiliasi: "+", ".join(map(period_label,[y for y in years if y not in reconciled]))+".")
    viz.bu_treemap(x[SEGMENTS],x.Revenue)
    t=bu_matrix[["Revenue","RKAP"]].copy()
    positive_target=t.RKAP.where(t.RKAP>0)
    t["Kontribusi Revenue %"]=100*t.Revenue/x.Revenue if contribution_valid(x[SEGMENTS],x.Revenue) else float("nan")
    t["Pencapaian RKAP %"]=bu_matrix["Pencapaian %"]
    t["Deviasi RKAP (Rp)"]=t.Revenue-t.RKAP
    t["Deviasi RKAP %"]=100*t["Deviasi RKAP (Rp)"]/positive_target
    if previous is not None:
        t["Pertumbuhan vs FY "+str(previous)+" %"]=bu_matrix["Pertumbuhan %"]
    for k in ["Revenue","RKAP"]: t[k]=t[k].map(fmt)
    t["Deviasi RKAP (Rp)"]=t["Deviasi RKAP (Rp)"].map(lambda n:fmt_signed(n))
    for k in ["Kontribusi Revenue %","Pencapaian RKAP %"]: t[k]=t[k].map(lambda n:fmt(n,"pct"))
    for k in ["Deviasi RKAP %"]+[k for k in t.columns if k.startswith("Pertumbuhan vs FY")]:
        t[k]=t[k].map(lambda n:fmt_signed(n,"pct"))
    st.dataframe(t,use_container_width=True)
    st.caption("Kontribusi = revenue BU / revenue konsolidasi (hanya jika seluruh BU rekonsiliasi). Pencapaian = aktual / RKAP. Deviasi = (aktual − RKAP) / RKAP; tanda negatif berarti di bawah target. RKAP kosong atau tidak positif tidak menghasilkan persentase. Kontribusi bukan profitabilitas; data 2026 harus sesuai Januari–Oktober.")
    viz.bu_growth_matrix(bu_matrix)
    viz.bu_classification(bu_matrix,current,previous)
elif menu=="Financial health":
    for c,k,u in zip(st.columns(4),["Current Ratio","Quick Ratio","Working Capital","Bank Debt / Equity"],["ratio","ratio","money","pct"]):
        with c: metric(k,u,inverse=k=="Bank Debt / Equity")
    c,d=st.columns(2)
    with c: chart(a.loc[years],["Total Assets","Total Liabilities","Equity"],"Struktur neraca",kind="bar")
    with d: chart(a.loc[years],["Current Ratio","Quick Ratio"],"Likuiditas","ratio")
    chart(a.loc[years],["Bank Debt","Working Capital","Other Current Assets"],"Modal kerja & utang bank")
    table(["Cash","Trade Receivables","Other Receivables","Inventory","Other Current Assets","Current Assets","Non-current Assets","Total Assets","Trade Payables","Bank Debt","Current Liabilities","Non-current Liabilities","Total Liabilities","Equity","Working Capital"])
    table(["Bank Debt / Equity","Liabilities / Equity","ROA (ending balance)","ROE (ending balance)"],"pct")
    st.caption("Quick ratio = (kas + piutang usaha + piutang lain) / liabilitas jangka pendek. ROA/ROE memakai saldo akhir, bukan saldo rata-rata. Neraca 2026 harus menggunakan posisi 31 Oktober. ROA/ROE YTD bukan rasio tahunan.")
elif menu=="Profit bridge":
    if old is None: st.info("Pilih periode dengan tahun pembanding.")
    elif current==2026: st.info("Profit bridge perubahan laba memerlukan periode setara. Data Jan–Okt tahun pembanding belum tersedia; gunakan Income statement untuk melihat nilai nominal FY dan YTD.")
    else:
        labels=[period_label(previous)+" Net Profit","Δ Revenue","Δ COGS","Δ OPEX","Δ Non-operating","Δ Tax","Residual",period_label(current)+" Net Profit"]
        vals=[old["Net Profit"],x.Revenue-old.Revenue,-(x.COGS-old.COGS),-(x["Operating Expenses"]-old["Operating Expenses"]),x["Non-operating Net"]-old["Non-operating Net"],x["Income Tax"]-old["Income Tax"]]
        vals.append(x["Net Profit"]-sum(vals)); vals.append(x["Net Profit"])
        if not all(math.isfinite(n) for n in vals):
            st.info("Profit bridge memerlukan seluruh komponen laba pada dua periode.")
        else:
            fig=go.Figure(go.Waterfall(x=labels,y=[n/1000 for n in vals],measure=["absolute"]+["relative"]*6+["total"],text=[viz.local_num(n/1000,signed=(0<i<len(vals)-1)) for i,n in enumerate(vals)],textposition="outside",increasing={"marker":{"color":"#159570"}},decreasing={"marker":{"color":"#dc5656"}},totals={"marker":{"color":viz.NAVY}}))
            fig.update_layout(yaxis_title="Rp miliar",height=500)
            viz.show(fig,"Profit bridge · rekonsiliasi perubahan laba")
        st.caption("Bridge hanya untuk periode FY yang setara. Residual menampilkan selisih rekonsiliasi sumber, bukan dampak teridentifikasi.")
elif menu=="Outlook & scenario":
    st.subheader("Forecast sumber — bukan realisasi")
    if forecast:
        t=pd.DataFrame({"Actual 2025":a.loc[2025,["Revenue","COGS","Gross Profit","EBIT","Net Profit"]],"Forecast 2026":{k:forecast[k] for k in ["Revenue","COGS","Gross Profit","EBIT","Net Profit"]}})
        if 2026 in a.index:
            t.insert(1,"Actual 2026 YTD Jan–Okt",a.loc[2026,t.index].astype(float))
        st.dataframe(t.apply(lambda c:c.map(fmt)),use_container_width=True)
        if 2026 in a.index:
            st.dataframe((100*t["Actual 2026 YTD Jan–Okt"]/t["Forecast 2026"].where(t["Forecast 2026"]>0)).map(lambda n:fmt(n,"pct")).rename("Actual YTD / Forecast FY (%)"),use_container_width=True)
            st.caption("Rasio kumulatif terhadap forecast setahun penuh, bukan pencapaian RKAP YTD.")
        st.caption("Rp miliar. Forecast berasal dari FINANCIAL kolom Forecast atau Income Statement Analysis (DES 26 (F)).")
    else: st.info("Forecast tidak ditemukan.")
    st.subheader("Simulasi target / asumsi management")
    base=forecast if forecast else a.loc[2025 if 2025 in a.index else current].to_dict()
    def base_value(k,scale=1,nonnegative=False):
        v=base.get(k,float("nan"))
        return float(v/scale) if math.isfinite(v) and (not nonnegative or v>=0) else None
    c,d,e=st.columns(3)
    revenue=c.number_input("Revenue – Rp miliar",min_value=0.,value=base_value("Revenue",1000,True),step=1.)
    gm_default=base_value("Gross Profit Margin")
    gm=d.number_input("Gross margin (%)",max_value=100.,value=gm_default if gm_default is not None and gm_default<=100 else None,step=.1)
    opex=e.number_input("Beban usaha – Rp miliar (termasuk depresiasi)",min_value=0.,value=base_value("Operating Expenses",1000,True),step=.5)
    other=st.number_input("Pendapatan / beban di luar usaha neto – Rp miliar",value=base_value("Non-operating Net",1000),step=.5)
    rate=st.slider("Asumsi pajak efektif atas laba positif (%)",0.,50.,22.)
    if all(v is not None and math.isfinite(v) for v in [revenue,gm,opex,other]):
        gp=revenue*gm/100; ebit=gp-opex; pbt=ebit+other; np=pbt-max(0,pbt)*rate/100
        for c,k,v in zip(st.columns(4),["Gross Profit","EBIT","Profit Before Tax","Net Profit"],[gp,ebit,pbt,np]): c.metric(k,fmt(v*1000))
    else:
        st.info("Lengkapi asumsi yang masih kosong untuk menghitung skenario. Tidak ada nilai yang otomatis dianggap nol.")
    st.caption("Skenario ilustratif, bukan target disetujui, bukan perhitungan pajak formal. Tidak memproyeksikan arus kas atau neraca.")
elif menu in strategy.MENU:
    strategy.render(menu,a,b,forecast,current,previous,templates,presentation)
elif menu=="Data audit":
    st.write("**Sumber:** Template terpadu FINANCIAL/RKAP atau Director Performance (Income Statement Analysis, FS 2023-2025, Audited vs RKAP). Input tambahan dari sheet SDM, BU_COST, PROJECT, CASH_FLOW, EWS, RKAP_2027 dan ACTION_PLAN.")
    st.write("Nilai dibaca dari cached Excel. Rasio, perubahan dan profit bridge dihitung ulang. Nilai kosong tidak diganti nol. Persentase dengan basis nol/negatif tidak dihitung. Rp juta dikonversi menjadi Rp miliar pada dashboard; produktivitas per orang tetap Rp juta/orang.")
    st.write("2020–2024 audited berdasarkan label; 2025 in-house, 2026 aktual Jan–Okt dan forecast FY terpisah. Klasifikasi unit dan biaya historis dapat berbeda.")
    for n in notes:
        if any(k in n.lower() for k in ["selisih rp","ganda","tidak terverifikasi","tidak sesuai","formula error","non-numerik","nonnumerik","bukan angka"]):
            st.warning(n)
        else:
            st.info(n)
    if not notes: st.success("Rekonsiliasi utama tidak menemukan selisih material pada pengujian sederhana.")
    st.download_button("Unduh data realisasi (CSV, Rp juta)",a.to_csv().encode("utf-8-sig"),"director_actual.csv","text/csv")
    st.download_button("Unduh RKAP (CSV, Rp juta)",b.to_csv().encode("utf-8-sig"),"director_rkap.csv","text/csv")

if not presentation:
    with st.sidebar:
        strategy.controls(templates)
