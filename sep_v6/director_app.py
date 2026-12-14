import math
import hashlib
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from director_core import load_director, delta, div, SEGMENTS, bu_performance_matrix
import director_strategy as strategy
import director_visuals as viz

st.set_page_config(page_title="STARCOM | Director Performance",layout="wide",initial_sidebar_state="expanded")
st.markdown("""<style>
.block-container {max-width: 1450px; padding-top: 2.0rem;}
[data-testid="stMetric"] {border:1px solid #E0E5EF;border-top:3px solid #30318B;border-radius:12px;padding:15px 18px;background:#FFFFFF;box-shadow:0 2px 8px #23314B0D;}
[data-testid="stMetricValue"] {font-size:1.8rem;}
h1 {letter-spacing:-.035em;color:#30318B;}
    h2,h3 {color:#30318B;}
    [data-testid="stSidebar"] {background:#F5F6FA;}
    [data-testid="stMain"] {background:#F8F9FC;}
    [data-testid="stMetricValue"],[data-testid="stMetricLabel"] {color:#24314B;}
</style>""",unsafe_allow_html=True)
brand,heading=st.columns([1,4])
with brand:
    st.image(viz.LOGO,width=205)
with heading:
    st.title("Director Performance")
    st.caption("PT STARCOM SOLUSINDO · STRATEGIC EXECUTIVE PRESENTATION | V7.3")
st.caption("Confidential · Internal Management Only")
with st.sidebar:
    st.header("Data & periode")
    file=st.file_uploader("Upload Excel SEP V6.2 / Director Performance",type=["xlsx"])
    st.caption("Data dibaca untuk sesi ini; tidak ditulis ke repository atau database.")
if not file:
    st.info("Upload SEP_V6_2_Complete_Input_Template.xlsx (satu file untuk semua menu), atau Director Performance versi lama.")
    st.markdown("### Agenda management review")
    st.write("Executive overview · Income statement · Actual vs RKAP · Business portfolio · Financial health · Profit bridge · Outlook & scenario · SDM & productivity · BU & project profitability · Cash flow · Early warning system · RKAP 2027 · Strategic recommendation · Management action plan · Data audit")
    st.stop()
try:
    a,b,forecast,notes=load_director(file.getvalue())
except Exception as e:
    st.error(f"Excel tidak dapat dibaca: {e}")
    st.stop()
try:
    templates=strategy.prepare(a,forecast,hashlib.sha256(file.getvalue()).hexdigest(),file.getvalue())
except Exception as e:
    st.error(f"Input tambahan tidak dapat dibaca: {e}")
    st.stop()
def period_label(y): return "2026 YTD Jan–Okt" if y==2026 else str(y)
presentation=st.toggle("Mode presentasi",key="director_presentation")
if presentation:
    st.markdown("""<style>
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {display:none !important;}
    .block-container {max-width: 1800px; padding-top: 1rem;}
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
    current=cols[1].selectbox("Tahun analisis",years,index=len(years)-1,key="director_current",format_func=period_label)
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
    st.caption(f"Realisasi {current}: {a.loc[current,'Status']}. Satuan Rp miliar kecuali dinyatakan berbeda.")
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
if 2026 in a.index: st.info("2026 = aktual Januari–Oktober (10 bulan), historis = FY 12 bulan. Nilai nominal bukan pertumbuhan YoY. Forecast FY 2026 tetap terpisah; data yang belum tersedia ditampilkan —.")
x=a.loc[current]; old=a.loc[previous] if previous else None; plan=b.loc[current]
def fmt(n,unit="money"):
    if not math.isfinite(n): return "—"
    if unit=="money": return f"Rp {n/1000:,.2f} M".replace(",","~").replace(".",",").replace("~",".")
    if unit=="pct": return f"{n:.2f}%".replace(".",",")
    return f"{n:.2f}x".replace(".",",")
def fmt_signed(n,unit="money"):
    if not math.isfinite(n): return "—"
    return ("+" if n>0 else "−" if n<0 else "")+fmt(abs(n),unit)
def metric(k,unit="money",diff=True,inverse=False):
    z=None
    if old is not None and diff and not (current==2026 and unit=="money"):
        d=x[k]-old[k] if unit!="money" else 100*delta(x[k],old[k])
        if math.isfinite(d): z=f"{d:+.2f} "+({"money":"%","pct":"pp","ratio":"x"}[unit])
    st.metric(k,fmt(x[k],unit),z,delta_color="inverse" if inverse else "normal",help="Perubahan terhadap tahun pembanding.")
def chart(data,keys,title,unit="money",kind="line"):
    vals=data[keys].copy()
    if unit=="money": vals/=1000
    vals.index=vals.index.map(period_label); vals.index.name="Year"
    long=vals.reset_index().melt(id_vars="Year",var_name="Metric",value_name="Value").dropna()
    if long.empty: st.info("Data belum tersedia untuk grafik ini.");return
    fig=(px.bar(long,x="Year",y="Value",color="Metric",barmode="group",text_auto=".2f",color_discrete_sequence=viz.PALETTE) if kind=="bar" else px.line(long,x="Year",y="Value",color="Metric",markers=True,color_discrete_sequence=viz.PALETTE))
    fig.update_layout(title=title,yaxis_title={"money":"Rp miliar","pct":"%","ratio":"x"}[unit],xaxis_title=None,legend_title=None,height=390,margin=dict(l=20,r=20,t=65,b=20),legend=dict(orientation="h",y=-.18))
    viz.show(fig)
def table(keys,unit="money"):
    t=a.loc[years,keys].T
    for col in t.columns: t[col]=t[col].map(lambda z:fmt(z,unit))
    if old is not None and not (current==2026 and unit=="money"):
        t["Perubahan % / pp"]= [f"{100*delta(x[k],old[k]):+.2f}%" if unit=="money" and math.isfinite(delta(x[k],old[k])) else (f"{x[k]-old[k]:+.2f} {'pp' if unit=='pct' else 'x'}" if unit!="money" and math.isfinite(x[k]-old[k]) else "—") for k in keys]
    t=t.rename(columns={y:period_label(y) for y in years})
    st.dataframe(t,use_container_width=True)
def insight():
    if old is not None:
        rev=100*delta(x.Revenue,old.Revenue); gp=100*delta(x["Gross Profit"],old["Gross Profit"]); gm=x["Gross Profit Margin"]-old["Gross Profit Margin"]
        st.markdown("#### Management takeaway")
        if current==2026:
            st.write(f"Revenue kumulatif Jan–Okt mencapai **{100*div(x.Revenue,old.Revenue):.2f}%** dari FY {previous}; selisih gross margin **{gm:+.2f} pp**. Bukan YoY periode setara.")
            if forecast and math.isfinite(forecast["Revenue"]):
                st.write(f"Pencapaian nominal terhadap forecast FY 2026: **{100*div(x.Revenue,forecast['Revenue']):.2f}%** (bukan RKAP YTD).")
            return
        st.write(f"Revenue berubah **{rev:+.2f}%**, gross profit **{gp:+.2f}%**, dan gross margin **{gm:+.2f} pp** dibanding {previous}.")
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
    for k in ["Actual","RKAP"]: t[k]=t[k].map(fmt)
    t["Deviasi"]=t["Deviasi"].map(fmt_signed)
    t["Deviasi %"]=t["Deviasi %"].map(lambda n:fmt_signed(n,"pct"))
    st.dataframe(t,use_container_width=True)
    st.caption("Deviasi = actual − RKAP; biaya lebih rendah dinilai favorable secara nominal, belum mempertimbangkan volume penjualan.")
elif menu=="Business portfolio":
    v=a.loc[years,SEGMENTS]/1000
    v.index=v.index.map(period_label); v.index.name="Year"
    fig=px.bar(v,barmode="stack",labels={"value":"Rp miliar","Year":"Tahun","variable":"Business unit"},color_discrete_sequence=viz.PALETTE)
    viz.show(fig)
    viz.bu_treemap(x[SEGMENTS],x.Revenue)
    t=pd.DataFrame({"Revenue":pd.to_numeric(x[SEGMENTS],errors="coerce"),"RKAP":pd.to_numeric(plan[SEGMENTS],errors="coerce")})
    positive_target=t.RKAP.where(t.RKAP>0)
    t["Kontribusi Revenue %"]=100*t.Revenue/x.Revenue if math.isfinite(x.Revenue) and x.Revenue>0 else float("nan")
    t["Pencapaian RKAP %"]=100*t.Revenue/positive_target
    t["Deviasi RKAP (Rp)"]=t.Revenue-t.RKAP
    t["Deviasi RKAP %"]=100*t["Deviasi RKAP (Rp)"]/positive_target
    if old is not None and current!=2026:
        t["Pertumbuhan vs FY "+str(previous)+" %"]=[100*delta(x[k],old[k]) for k in SEGMENTS]
    for k in ["Revenue","RKAP"]: t[k]=t[k].map(fmt)
    t["Deviasi RKAP (Rp)"]=t["Deviasi RKAP (Rp)"].map(lambda n:fmt_signed(n))
    for k in ["Kontribusi Revenue %","Pencapaian RKAP %"]: t[k]=t[k].map(lambda n:fmt(n,"pct"))
    for k in ["Deviasi RKAP %"]+[k for k in t.columns if k.startswith("Pertumbuhan vs FY")]:
        t[k]=t[k].map(lambda n:fmt_signed(n,"pct"))
    st.dataframe(t,use_container_width=True)
    st.caption("Kontribusi = revenue BU / revenue konsolidasi. Pencapaian = aktual / RKAP. Deviasi = (aktual − RKAP) / RKAP; tanda negatif berarti di bawah target. RKAP kosong atau tidak positif tidak menghasilkan persentase. Kontribusi bukan profitabilitas; data 2026 harus sesuai Januari–Oktober.")
    bu_matrix=bu_performance_matrix(a,b,current,previous)
    viz.bu_growth_matrix(bu_matrix)
    viz.bu_strategy_cards(bu_matrix,current,previous)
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
    else:
        labels=[period_label(previous)+" Net Profit","Δ Revenue","Δ COGS","Δ OPEX","Δ Non-operating","Δ Tax","Residual",period_label(current)+" Net Profit"]
        vals=[old["Net Profit"],x.Revenue-old.Revenue,-(x.COGS-old.COGS),-(x["Operating Expenses"]-old["Operating Expenses"]),x["Non-operating Net"]-old["Non-operating Net"],x["Income Tax"]-old["Income Tax"]]
        vals.append(x["Net Profit"]-sum(vals)); vals.append(x["Net Profit"])
        if not all(math.isfinite(n) for n in vals):
            st.info("Profit bridge memerlukan seluruh komponen laba pada dua periode.")
        else:
            fig=go.Figure(go.Waterfall(x=labels,y=[n/1000 for n in vals],measure=["absolute"]+["relative"]*6+["total"],text=[f"{n/1000:+.2f}" for n in vals],textposition="outside",increasing={"marker":{"color":"#159570"}},decreasing={"marker":{"color":"#dc5656"}},totals={"marker":{"color":viz.NAVY}}))
            fig.update_layout(yaxis_title="Rp miliar",height=500)
            viz.show(fig,"Profit bridge · rekonsiliasi perubahan laba")
        st.caption("Untuk 2026 bridge membandingkan kumulatif 10 bulan dengan FY, bukan atribusi pertumbuhan YoY. Rekonsiliasi perubahan laba bersih; residual menampilkan selisih sumber, bukan dampak teridentifikasi.")
elif menu=="Outlook & scenario":
    st.subheader("Forecast sumber — bukan realisasi")
    if forecast:
        t=pd.DataFrame({"Actual 2025":a.loc[2025,["Revenue","COGS","Gross Profit","EBIT","Net Profit"]],"Forecast 2026":{k:forecast[k] for k in ["Revenue","COGS","Gross Profit","EBIT","Net Profit"]}})
        if 2026 in a.index:
            t.insert(1,"Actual 2026 YTD Jan–Okt",a.loc[2026,t.index].astype(float))
        st.dataframe(t/1000,use_container_width=True)
        if 2026 in a.index:
            st.dataframe((100*t["Actual 2026 YTD Jan–Okt"]/t["Forecast 2026"].replace(0,float("nan"))).rename("Actual YTD / Forecast FY (%)"),use_container_width=True)
            st.caption("Rasio kumulatif terhadap forecast setahun penuh, bukan pencapaian RKAP YTD.")
        st.caption("Rp miliar. Forecast berasal dari Income Statement Analysis kolom P (DES 26 (F)).")
    else: st.info("Forecast tidak ditemukan.")
    st.subheader("Simulasi target / asumsi management")
    base=forecast if forecast else a.loc[2025 if 2025 in a.index else current].to_dict()
    c,d,e=st.columns(3)
    revenue=c.number_input("Revenue – Rp miliar",min_value=0.,value=float(base["Revenue"]/1000),step=1.)
    gm=d.slider("Gross margin (%)",0.,100.,float(max(0,min(100,base["Gross Profit Margin"]))),.1)
    opex=e.number_input("Beban usaha – Rp miliar (termasuk depresiasi)",min_value=0.,value=float(max(0,base["Operating Expenses"]/1000)),step=.5)
    other=st.number_input("Pendapatan / beban di luar usaha neto – Rp miliar",value=float(base["Non-operating Net"]/1000),step=.5)
    rate=st.slider("Asumsi pajak efektif atas laba positif (%)",0.,50.,22.)
    gp=revenue*gm/100; ebit=gp-opex; pbt=ebit+other; np=pbt-max(0,pbt)*rate/100
    for c,k,v in zip(st.columns(4),["Gross Profit","EBIT","Profit Before Tax","Net Profit"],[gp,ebit,pbt,np]): c.metric(k,fmt(v*1000))
    st.caption("Skenario ilustratif, bukan target disetujui, bukan perhitungan pajak formal. Tidak memproyeksikan arus kas atau neraca.")
elif menu in strategy.MENU:
    strategy.render(menu,a,b,forecast,current,previous,templates,presentation)
elif menu=="Data audit":
    st.write("**Sumber:** Template terpadu FINANCIAL/RKAP atau Director Performance (Income Statement Analysis, FS 2023-2025, Audited vs RKAP). Input tambahan dari sheet SDM, BU_COST, PROJECT, CASH_FLOW, EWS, RKAP_2027 dan ACTION_PLAN.")
    st.write("Nilai dibaca dari cached Excel. Rasio, perubahan dan profit bridge dihitung ulang. Nilai kosong tidak diganti nol. Rp juta dikonversi menjadi Rp miliar pada dashboard.")
    st.write("2020–2024 audited berdasarkan label; 2025 in-house, 2026 aktual Jan–Okt dan forecast FY terpisah. Klasifikasi unit dan biaya historis dapat berbeda.")
    for n in notes: st.warning(n)
    if not notes: st.success("Rekonsiliasi utama tidak menemukan selisih material pada pengujian sederhana.")
    st.download_button("Unduh data realisasi (CSV, Rp juta)",a.to_csv().encode("utf-8-sig"),"director_actual.csv","text/csv")
    st.download_button("Unduh RKAP (CSV, Rp juta)",b.to_csv().encode("utf-8-sig"),"director_rkap.csv","text/csv")

if not presentation:
    with st.sidebar:
        strategy.controls(templates)
