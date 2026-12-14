"""Starcom presentation styling and chart helpers; no financial data stored here."""
import math,base64,logging
from functools import wraps
from director_core import contribution_valid
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

NAVY="#30318B"
ORANGE="#EF8B22"
TEAL="#087F83"
PALETTE=[NAVY,ORANGE,TEAL,"#6377BA","#64748B","#A85554","#8C9BAF"]
RISK={"Critical":("#C43D47",3),"Warning":("#F1AC45",2),"Normal":("#20866E",1),"Data belum tersedia":("#D9E1EB",0),"Threshold tidak valid":("#8C9BAF",0)}
def local_num(n, decimals=2, signed=False):
    if not math.isfinite(n): return "—"
    return (f"{n:+,.{decimals}f}" if signed else f"{n:,.{decimals}f}").replace(",", "~").replace(".", ",").replace("~", ".")
def period(y): return "2026 YTD Jan–Okt" if str(y)=="2026" else str(y)
def style(fig,title=None,height=None):
    fig.update_layout(template="plotly_white",separators=",.",font=dict(family="Arial, sans-serif",size=13,color="#23314B"),colorway=PALETTE,paper_bgcolor="#FFFFFF",plot_bgcolor="#FFFFFF",legend=dict(orientation="h",y=-.22,yanchor="top",x=0),legend_title_text=None,margin=dict(l=40,r=40,t=66,b=100),hoverlabel=dict(bgcolor="#FFFFFF",font=dict(color="#17243B")))
    if title: fig.update_layout(title=dict(text=title,font=dict(size=17,color=NAVY),x=0.02))
    if height: fig.update_layout(height=height)
    fig.update_xaxes(gridcolor="#E9EDF4",zerolinecolor="#AAB6C7",automargin=True)
    fig.update_yaxes(gridcolor="#E9EDF4",zerolinecolor="#AAB6C7",automargin=True)
    return fig
def show(fig,title=None,height=None):
    try:
        st.plotly_chart(style(fig,title,height),use_container_width=True,theme=None)
    except Exception as exc:
        logging.getLogger(__name__).warning("Chart display fallback: %s",type(exc).__name__)
        try:
            fig.update_layout(template="plotly_white")
            st.plotly_chart(fig,use_container_width=True,theme=None)
        except Exception as fallback_exc:
            logging.getLogger(__name__).warning("Chart skipped: %s",type(fallback_exc).__name__)
            st.warning("Grafik ini tidak dapat ditampilkan. Data dan tabel tetap tersedia.")
def safe_visual(fn):
    @wraps(fn)
    def wrapped(*args,**kwargs):
        try:
            return fn(*args,**kwargs)
        except Exception as exc:
            logging.getLogger(__name__).warning("Visual %s unavailable: %s",fn.__name__,type(exc).__name__)
            st.warning("Visualisasi ini tidak dapat ditampilkan. Silakan lanjutkan ke tabel atau menu lainnya.")
            if fn.__name__=="rkap_dashboard":
                try:
                    bullet(args[0])
                except Exception:
                    pass
            return None
    return wrapped
@safe_visual
def period_chart(data,fields,title,unit="Rp miliar",kind="bar",stack=False):
    d=data[fields].apply(pd.to_numeric,errors="coerce").replace([float("inf"),float("-inf")],float("nan"))
    if unit=="Rp miliar": d=d/1000
    if d.dropna(how="all").empty:
        st.info("Data belum tersedia untuk grafik ini."); return
    labels=[period(y) for y in d.index]; ytd=[str(y)=="2026" for y in d.index]
    fig=go.Figure()
    for i,k in enumerate(fields):
        color=BU_COLORS.get(k,PALETTE[i%len(PALETTE)])
        if not d[k].notna().any(): continue
        values=d[k].tolist()
        hover="%{x}<br>"+str(k)+": %{y:,.2f} "+unit+"<extra></extra>"
        if kind=="line":
            if any(not is_ytd and math.isfinite(n) for n,is_ytd in zip(values,ytd)):
                fig.add_trace(go.Scatter(x=labels,y=[None if b or not math.isfinite(n) else n for n,b in zip(values,ytd)],mode="lines+markers",name=k,legendgroup=k,line=dict(color=color,width=2),marker=dict(size=8),connectgaps=False,hovertemplate=hover))
                legend=False
            else: legend=True
            if any(b and math.isfinite(n) for n,b in zip(values,ytd)):
                fig.add_trace(go.Scatter(x=[l for l,b in zip(labels,ytd) if b],y=[n for n,b in zip(values,ytd) if b],mode="markers",name=k,legendgroup=k,showlegend=legend,marker=dict(color=color,size=13,symbol="diamond",line=dict(color="#FFFFFF",width=1)),hovertemplate=hover))
        else:
            texts=[local_num(n) if math.isfinite(n) and (not stack and (len(fields)*len(labels)<=12 or i==0)) else "" for n in values]
            fig.add_trace(go.Bar(x=labels,y=[n if math.isfinite(n) else None for n in values],name=k,marker=dict(color=color,pattern=dict(shape=["/" if b else "" for b in ytd])),text=texts,textposition="auto",hovertemplate=hover))
    fig.update_layout(barmode="relative" if stack else "group",yaxis_title=unit,xaxis_title=None)
    fig.update_xaxes(type="category",categoryorder="array",categoryarray=labels)
    if kind!="line": fig.update_yaxes(rangemode="tozero")
    show(fig,title,430)
    if any(ytd): st.caption("2026 Jan–Okt (YTD): "+("titik berlian terpisah dari garis FY." if kind=="line" else "batang berpola garis, berbeda dari FY 12 bulan."))
@safe_visual
def bullet(t):
    # Percentage of positive approved target; no fabricated zero/negative budget ratios.
    d=t[["Actual","RKAP"]].apply(pd.to_numeric,errors="coerce").dropna()
    d=d[d.RKAP>0].copy()
    if d.empty:
        st.info("Bullet chart belum tersedia: masukkan RKAP positif dan aktual pada periode yang sama.");return
    d["Pencapaian %"]=100*d.Actual/d.RKAP
    fig=go.Figure(go.Bar(y=d.index,x=d["Pencapaian %"],orientation="h",marker_color=NAVY,customdata=d[["Actual","RKAP"]].to_numpy()/1000,text=[f"{local_num(n,1)}%" for n in d["Pencapaian %"]],textposition="auto",hovertemplate="%{y}<br>Aktual Rp %{customdata[0]:.2f} miliar<br>RKAP Rp %{customdata[1]:.2f} miliar<br>%{x:.1f}%<extra></extra>"))
    fig.add_vline(x=100,line_color=ORANGE,line_width=3,line_dash="dash",annotation_text="RKAP 100%",annotation_position="top right")
    fig.update_yaxes(autorange="reversed");fig.update_xaxes(title="Aktual / RKAP (%)")
    show(fig,"Pencapaian actual terhadap RKAP",max(320,70*len(d)+90))
    st.caption("Garis oranye = target 100%. Rasio hanya untuk RKAP positif; tabel tetap menampilkan nominal lain yang tersedia. Untuk biaya, lebih rendah bukan otomatis lebih efisien.")
FAVOR="#13866F"
UNFAVOR="#C43D47"
NEUTRAL="#64748B"
COST_KEYS={"COGS","Operating Expenses"}
def variance_data(t):
    d=t[["Actual","RKAP"]].apply(pd.to_numeric,errors="coerce").copy()
    d=d.replace([float("inf"),float("-inf")],float("nan"))
    d["Deviasi"]=d.Actual-d.RKAP
    d["Deviasi %"]=100*d.Deviasi/d.RKAP.where(d.RKAP>0)
    def status(k,v):
        if not math.isfinite(v): return "Belum tersedia"
        if abs(v)<.01:return "Sesuai"
        return "Favorable" if (v<0 if k in COST_KEYS else v>0) else "Unfavorable"
    d["Status"]=[status(k,v) for k,v in d.Deviasi.items()]
    return d
@safe_visual
def _gauge(actual,target,title):
    if not (math.isfinite(actual) and math.isfinite(target) and target>0):
        st.info("Target revenue positif belum tersedia untuk indikator ini.");return
    ratio=100*actual/target
    low=min(0,ratio*1.1)
    high=max(120,ratio*1.08)
    f=go.Figure(go.Indicator(mode="gauge+number",value=ratio,number=dict(suffix="%",valueformat=".1f",font=dict(color=NAVY,size=42)),
        gauge=dict(axis=dict(range=[low,high],tickwidth=1,tickcolor="#64748B",ticks="outside"),bar=dict(color=NAVY,thickness=.29),bgcolor="#FFFFFF",borderwidth=0,
        steps=[dict(range=[low,100],color="#E5E9F3"),dict(range=[100,high],color="#D8EFE8")],
        threshold=dict(line=dict(color=ORANGE,width=5),thickness=.8,value=100))))
    style(f,title,280)
    f.update_layout(margin=dict(l=36,r=36,t=54,b=5))
    st.plotly_chart(f,use_container_width=True,theme=None)
    st.caption("Penanda oranye = target 100%. Angka di atas 100% tetap ditampilkan apa adanya.")
@safe_visual
def rkap_dashboard(t):
    d=variance_data(t)
    colors={"Favorable":FAVOR,"Unfavorable":UNFAVOR,"Sesuai":NAVY,"Belum tersedia":"#CBD5E1"}
    a,b=st.columns([1.15,1])
    with a:
        if "Revenue" in d.index:
            _gauge(float(d.loc["Revenue","Actual"]),float(d.loc["Revenue","RKAP"]),"Revenue achievement · actual / RKAP")
        else: st.info("Revenue belum tersedia.")
    with b:
        counts=d.Status.value_counts().reindex(list(colors),fill_value=0)
        included=counts[counts>0]
        f=go.Figure(go.Pie(labels=included.index,values=included.values,hole=.70,sort=False,marker=dict(colors=[colors[k] for k in included.index],line=dict(color="white",width=3)),textinfo="none",hovertemplate="%{label}: %{value} indikator<extra></extra>"))
        f.add_annotation(text=f"<b>{int(counts.drop('Belum tersedia').sum())}/{len(d)}</b><br>indikator terukur",x=.5,y=.5,showarrow=False,font=dict(color=NAVY,size=16))
        show(f,"Komposisi status deviasi nominal",280)
        st.caption("Favorable/unfavorable merupakan arah deviasi nominal, bukan skor kesehatan atau keputusan akhir.")
    pairs=d.dropna(subset=["Actual","RKAP"])
    if pairs.empty:
        st.info("Perbandingan belum tersedia: lengkapi RKAP periode yang sesuai. Forecast FY tidak dipakai sebagai RKAP YTD.")
        return
    labels=list(pairs.index)
    fig=go.Figure()
    for k,r in pairs.iterrows():
        fig.add_trace(go.Scatter(x=[r.Actual/1000,r.RKAP/1000],y=[k,k],mode="lines",line=dict(color=colors[r.Status],width=3),hoverinfo="skip",showlegend=False))
    for k,symbol,color in [("Actual","circle",NAVY),("RKAP","diamond-open",ORANGE)]:
        fig.add_trace(go.Scatter(x=pairs[k]/1000,y=labels,mode="markers",name=k,marker=dict(symbol=symbol,size=13,color=color,line=dict(width=2,color=color)),customdata=pairs.Deviasi/1000,hovertemplate="%{y}<br>"+k+" Rp %{x:,.2f} miliar<br>Deviasi Rp %{customdata:+,.2f} miliar<extra></extra>"))
    fig.update_yaxes(categoryorder="array",categoryarray=labels,autorange="reversed")
    fig.update_xaxes(title="Rp miliar",zeroline=True)
    show(fig,"Actual ↔ RKAP · jarak nominal terhadap target",max(350,52*len(pairs)+130))
    gap=pairs.dropna(subset=["Deviasi %"]).copy()
    if not gap.empty:
        # Signed actual-minus-budget; color reverses for cost metrics, not sign.
        f=go.Figure()
        for k,r in gap.iterrows():
            f.add_trace(go.Scatter(x=[0,r["Deviasi %"]],y=[k,k],mode="lines",line=dict(width=2,color=colors[r.Status]),hoverinfo="skip",showlegend=False))
        f.add_trace(go.Scatter(x=gap["Deviasi %"],y=gap.index,mode="markers+text",marker=dict(size=12,color=[colors[s] for s in gap.Status],line=dict(width=1,color="white")),text=[f"{local_num(v,1,True)}%" for v in gap["Deviasi %"]],textposition=["middle right" if v>=0 else "middle left" for v in gap["Deviasi %"]],cliponaxis=False,customdata=gap.Status,hovertemplate="%{y}<br>Deviasi %{x:+.1f}%<br>%{customdata}<extra></extra>",showlegend=False))
        f.add_vline(x=0,line_color="#94A3B8",line_dash="dot")
        lim=max(10,float(gap["Deviasi %"].abs().max())*1.22)
        f.update_xaxes(range=[-lim,lim],title="Deviasi aktual − RKAP (% dari RKAP positif)")
        f.update_yaxes(categoryorder="array",categoryarray=list(gap.index),autorange="reversed")
        show(f,"Deviation map · arah dan besarnya selisih",max(350,52*len(gap)+120))
    st.caption("Hijau = favorable nominal, merah = unfavorable, biru = sesuai. Untuk COGS dan OPEX, biaya lebih rendah dinilai favorable nominal; belum mempertimbangkan volume atau kualitas. Deviasi % tidak dihitung jika RKAP nol atau negatif.")
@safe_visual
def financial_trajectory(a):
    d=a[["Revenue","Gross Profit Margin"]].apply(pd.to_numeric,errors="coerce").dropna().copy()
    if d.empty:return
    d["Revenue Rp miliar"]=d.Revenue/1000
    d["Periode"]=[period(y) for y in d.index]
    fy=d[d.index!=2026];ytd=d[d.index==2026]
    f=go.Figure()
    if not fy.empty:f.add_trace(go.Scatter(x=fy["Revenue Rp miliar"],y=fy["Gross Profit Margin"],mode="lines+markers+text",name="FY aktual",text=fy.Periode,textposition="top center",line=dict(color=NAVY,width=2,shape="linear"),marker=dict(size=11,color=NAVY),hovertemplate="%{text}<br>Revenue Rp %{x:.2f} miliar<br>GM %{y:.2f}%<extra></extra>"))
    if not ytd.empty:f.add_trace(go.Scatter(x=ytd["Revenue Rp miliar"],y=ytd["Gross Profit Margin"],mode="markers+text",name="YTD Jan–Okt",text=ytd.Periode,textposition="bottom center",marker=dict(size=15,color=ORANGE,symbol="diamond",line=dict(color="white",width=1)),hovertemplate="%{text}<br>Revenue Rp %{x:.2f} miliar<br>GM %{y:.2f}%<extra></extra>"))
    f.update_xaxes(title="Revenue (Rp miliar)",rangemode="tozero")
    f.update_yaxes(title="Gross Profit Margin (%)")
    show(f,"Profitability trajectory · revenue vs gross margin",370)
    if not ytd.empty: st.caption("Titik YTD 2026 tidak dihubungkan ke garis FY karena periode berbeda.")
@safe_visual
def cash_bridge(row):
    keys=["Kas awal","CFO","CFI","CFF","FX / lainnya","Kas akhir hitung"]
    values=[pd.to_numeric(row.get(k),errors="coerce") for k in keys]
    if not all(math.isfinite(v) for v in values):
        st.info("Cash flow bridge belum tersedia: lengkapi kas awal dan seluruh komponen arus kas, termasuk nol yang memang nihil.");return
    f=go.Figure(go.Waterfall(x=["Kas awal","Operasi","Investasi","Pendanaan","Kurs / lainnya","Kas akhir hitung"],y=[v/1000 for v in values],measure=["absolute"]+["relative"]*4+["total"],text=[local_num(v/1000,signed=(0<i<len(values)-1)) for i,v in enumerate(values)],textposition="outside",increasing={"marker":{"color":FAVOR}},decreasing={"marker":{"color":UNFAVOR}},totals={"marker":{"color":NAVY}}))
    f.update_yaxes(title="Rp miliar")
    show(f,"Cash bridge · perubahan kas selama periode",420)
    st.caption("Kas akhir hitung merupakan rekonsiliasi arus kas, bukan pengganti saldo akhir neraca.")
@safe_visual
def scenario_position(t):
    d=t[["Revenue","Net Profit","Net margin %"]].apply(pd.to_numeric,errors="coerce").dropna()
    if d.empty: st.info("Peta skenario memerlukan revenue, net profit dan net margin yang terhitung.");return
    f=go.Figure()
    for i,(name,r) in enumerate(d.iterrows()):
        f.add_trace(go.Scatter(x=[r.Revenue/1000],y=[r["Net Profit"]/1000],mode="markers+text",text=[f"{name}<br>{r['Net margin %']:.1f}% margin"],textposition="top center",marker=dict(size=18,color=PALETTE[i%len(PALETTE)],symbol="diamond" if i==1 else "circle",line=dict(color="white",width=1)),name=str(name),showlegend=False,hovertemplate="%{text}<br>Revenue Rp %{x:,.2f} miliar<br>Net Profit Rp %{y:,.2f} miliar<extra></extra>"))
    f.add_hline(y=0,line_color="#94A3B8",line_dash="dot")
    f.update_xaxes(title="Revenue (Rp miliar)");f.update_yaxes(title="Net Profit (Rp miliar)")
    show(f,"Scenario positioning · skala bisnis vs hasil laba",400)
    st.caption("Titik menunjukkan hasil masing-masing asumsi; tidak menunjukkan peluang kejadian atau target yang sudah disetujui.")
BU_MATRIX_COLORS={
    "Growth & target tercapai":"#16866E",
    "Target tercapai, revenue menurun":"#BC650B",
    "Revenue bertumbuh, target belum tercapai":"#30318B",
    "Revenue menurun, target belum tercapai":"#C43D47",
    "Data / periode belum setara":"#64748B",
}
@safe_visual
def bu_growth_matrix(d):
    valid=d.dropna(subset=["Pencapaian %","Pertumbuhan %"])
    if valid.empty:
        st.info("Matrix belum dapat diplot: butuh RKAP positif dan pertumbuhan terhadap periode setara. Periksa tabel untuk data yang tersedia.")
        return
    xx=valid["Pertumbuhan %"];yy=valid["Pencapaian %"]
    xmin=min(-15,float(xx.min())-max(8,abs(float(xx.min()))*.15))
    xmax=max(15,float(xx.max())+max(8,abs(float(xx.max()))*.15))
    ymin=min(70,float(yy.min())-max(8,abs(float(yy.min()))*.1))
    ymax=max(130,float(yy.max())+max(10,abs(float(yy.max()))*.15))
    f=go.Figure()
    for x0,x1,y0,y1,color in [(xmin,0,100,ymax,"rgba(239,139,34,.14)"),
                              (0,xmax,100,ymax,"rgba(22,134,110,.12)"),
                              (xmin,0,ymin,100,"rgba(196,61,71,.12)"),
                              (0,xmax,ymin,100,"rgba(48,49,139,.10)")]:
        f.add_shape(type="rect",x0=x0,x1=x1,y0=y0,y1=y1,line=dict(width=0),fillcolor=color,layer="below")
    f.add_vline(x=0,line_color="#64748B",line_dash="dash")
    f.add_hline(y=100,line_color="#EF8B22",line_dash="dash")
    for bu,r in valid.iterrows():
        status=r["Klasifikasi"]
        f.add_trace(go.Scatter(x=[r["Pertumbuhan %"]],y=[r["Pencapaian %"]],name=str(bu),mode="markers+text",
            marker=dict(size=19,color=BU_MATRIX_COLORS.get(status,NAVY),line=dict(width=2,color="white")),
            text=[f"{bu}<br>{local_num(r['Pencapaian %'])}% | {local_num(r['Pertumbuhan %'],signed=True)}%"],textposition="top center",cliponaxis=False,showlegend=False,
            customdata=[[status,r["Revenue"]/1000,r["RKAP"]/1000]],
            hovertemplate="<b>%{text}</b><br>Growth %{x:+.2f}%<br>Achievement %{y:.2f}%<br>Revenue Rp %{customdata[1]:.2f} miliar<br>RKAP Rp %{customdata[2]:.2f} miliar<br>%{customdata[0]}<extra></extra>"))
    f.update_xaxes(title="Pertumbuhan revenue vs FY pembanding (%)",range=[xmin,xmax])
    f.update_yaxes(title="Pencapaian RKAP (%)",range=[ymin,ymax])
    show(f,"RKAP Achievement vs Revenue Growth Matrix",460)
    st.caption("Label titik: pencapaian | pertumbuhan. Batas vertikal 0% = revenue stabil; batas horizontal 100% = RKAP tercapai. Area hijau: target tercapai & revenue tidak turun; oranye: target tercapai & revenue turun; biru: target belum tercapai & revenue tidak turun; merah: keduanya turun/belum tercapai.")
    if len(valid)<len(d):
        st.caption("BU tanpa data setara tidak diplot; tetap tercantum pada tabel klasifikasi.")
def bu_classification(d,current,previous):
    st.markdown("#### Posisi masing-masing business unit")
    t=d[["Klasifikasi","Perubahan RKAP %"]].copy()
    t["Perubahan RKAP %"]=t["Perubahan RKAP %"].map(lambda n:local_num(n,signed=True)+"%" if math.isfinite(n) else "—")
    if previous is not None and current!=2026:
        t=t.rename(columns={"Perubahan RKAP %":f"Perubahan target vs {previous}"})
    else:
        t=t.drop(columns=["Perubahan RKAP %"])
    st.dataframe(t,use_container_width=True)
    st.caption("Klasifikasi berdasarkan pencapaian RKAP dan pertumbuhan revenue; bukan profitabilitas. Perubahan target membantu membedakan capaian dari perubahan skala anggaran.")
@safe_visual
def progress(label,value,denominator):
    if not (math.isfinite(value) and math.isfinite(denominator) and denominator>0):
        st.caption(f"{label}: data belum tersedia / target tidak positif.");return
    ratio=value/denominator
    st.progress(float(min(1,max(0,ratio))),text=f"{label}: {local_num(ratio*100,1)}%")
    if ratio>1: st.caption("Batang penuh = 100%; nilai aktual melebihi target.")
@safe_visual
def scatter_hc(h):
    d=h[["MCR %","RPE"]].dropna().copy()
    if d.empty: st.info("Scatter SDM memerlukan HC, biaya SDM, dan revenue sesuai periode.");return
    d["RPE Rp juta/orang"]=d.RPE; d["Periode"]=[period(y) for y in d.index]
    d["Basis"]=["YTD" if str(y)=="2026" else "FY" for y in d.index]
    f=px.scatter(d,x="MCR %",y="RPE Rp juta/orang",text="Periode",color="Basis",color_discrete_map={"FY":NAVY,"YTD":ORANGE},hover_name="Periode")
    f.update_traces(marker_size=13,textposition="top center");show(f,"MCR vs RPE per periode",385)
BU_COLORS={"NETCO":NAVY,"OMG":"#BC650B","ITSOL":TEAL}
def _treemap(ids,labels,parents,values,colors,amounts,details,title):
    custom=list(zip(amounts,details))
    f=go.Figure(go.Treemap(ids=ids,labels=labels,parents=parents,values=values,
        branchvalues="total",sort=False,marker=dict(colors=colors,line=dict(width=2,color="#FFFFFF")),
        customdata=custom,texttemplate="%{label}<br>%{customdata[0]}<br>%{customdata[1]}",
        hovertemplate="<b>%{label}</b><br>%{customdata[0]}<br>%{customdata[1]}<extra></extra>",
        textfont=dict(size=15,color="#FFFFFF"),tiling=dict(pad=3)))
    show(f,title,440)
@safe_visual
def bu_treemap(revenues,consolidated=None):
    rev=pd.to_numeric(revenues,errors="coerce")
    if consolidated is None or not contribution_valid(rev,consolidated):
        st.info("Treemap kontribusi belum ditampilkan: revenue seluruh BU harus tersedia, nonnegatif, dan rekonsiliasi dengan revenue konsolidasi.")
        return
    valid=rev[rev>0]
    total=float(valid.sum())
    ids=["total"]+[f"bu:{name}" for name in valid.index]
    labels=["Revenue konsolidasi"]+[str(name) for name in valid.index]
    values=[total]+valid.tolist()
    colors=[NAVY]+[BU_COLORS.get(name,TEAL) for name in valid.index]
    amounts=[f"Rp {local_num(n/1000)} miliar" for n in values]
    details=["100%"]+[f"{local_num(n/consolidated*100)}%" for n in valid]
    _treemap(ids,labels,[""]+["total"]*len(valid),values,colors,amounts,details,"Treemap · kontribusi revenue business unit")
    st.caption("Luas kotak dan persentase = kontribusi terhadap revenue konsolidasi. BU dengan revenue nol tetap ada pada tabel.")
@safe_visual
def project_matrix(p):
    if p.empty:
        st.info("Treemap proyek belum tersedia: isi data proyek pada sheet PROJECT.");return
    d=p.copy()
    d["Revenue (Rp juta)"]=pd.to_numeric(d["Revenue (Rp juta)"],errors="coerce")
    d["Margin %"]=pd.to_numeric(d["Margin %"],errors="coerce")
    d=d[d["Revenue (Rp juta)"].map(lambda n:math.isfinite(n) and n>0)]
    if d.empty:
        st.info("Treemap proyek memerlukan revenue positif; nilai nol, negatif, dan kosong tidak memiliki luas kotak.");return
    total=float(d["Revenue (Rp juta)"].sum())
    ids=["total"]; labels=["Total proyek terinput"]; parents=[""]; values=[total];colors=[NAVY]
    amounts=[f"Rp {local_num(total/1000)} miliar"];details=["100% revenue tampil"]
    for i,(bu,group) in enumerate(d.groupby("BU",sort=False)):
        buid=f"bu:{i}"; btotal=float(group["Revenue (Rp juta)"].sum())
        ids.append(buid);labels.append(str(bu));parents.append("total");values.append(btotal);colors.append(BU_COLORS.get(bu,NAVY))
        amounts.append(f"Rp {local_num(btotal/1000)} miliar");details.append(f"{local_num(btotal/total*100,1)}% revenue tampil")
        for j,(_,r) in enumerate(group.iterrows()):
            amount=float(r["Revenue (Rp juta)"]);m=float(r["Margin %"])
            ids.append(f"project:{i}:{j}");labels.append(str(r["Project ID"]));parents.append(buid);values.append(amount)
            colors.append("#20866E" if math.isfinite(m) and m>0 else "#C43D47" if math.isfinite(m) and m<0 else "#AAB6C7" if math.isfinite(m) else "#64748B")
            amounts.append(f"Rp {local_num(amount/1000)} miliar · {local_num(amount/total*100,1)}%")
            details.append(f"Margin {local_num(m,1)}%" if math.isfinite(m) else "Margin belum tersedia")
    _treemap(ids,labels,parents,values,colors,amounts,details,"Profitability matrix · Treemap proyek per BU")
    st.caption("Luas kotak = revenue proyek positif; hijau = margin positif, merah = negatif, abu-abu muda = margin nol, abu-abu gelap = margin belum tersedia. Kotak BU menggunakan warna identitas unit. Persentase berdasarkan proyek yang ditampilkan, bukan revenue konsolidasi; klik BU untuk memperbesar.")
    if len(d)<len(p): st.info(f"{len(p)-len(d)} proyek tidak memiliki revenue positif dan tetap tercatat pada tabel.")
@safe_visual
def heatmap(current,prior=None,labels=None):
    frames=[current] if prior is None else [prior,current]
    labels=labels or (["Aktual"] if prior is None else ["Pembanding","Aktual"])
    inds=list(dict.fromkeys(k for f in frames for k in f.Indikator))
    if not inds: st.info("Belum ada indikator.");return
    statuses=[];z=[];hover=[]
    for k in inds:
        srow=[];zrow=[];hrow=[]
        for f in frames:
            r=f[f.Indikator==k]
            s=r.iloc[0].Status if not r.empty else "Data belum tersedia"
            v=r.iloc[0].Actual if not r.empty else float("nan")
            srow.append(s);zrow.append(RISK.get(s,RISK["Data belum tersedia"])[1]);hrow.append(f"{s} · Aktual {local_num(v)}" if math.isfinite(v) else s)
        statuses.append(srow);z.append(zrow);hover.append(hrow)
    colors=["#E2E8F0","#A9DDCA","#F9D699","#F4B4B9"]
    scale=[]
    for i,c in enumerate(colors): scale.extend([[i/4,c],[(i+1)/4,c]])
    f=go.Figure(go.Heatmap(z=z,x=labels,y=inds,zmin=-.5,zmax=3.5,colorscale=scale,showscale=False,text=statuses,texttemplate="%{text}",textfont=dict(color="#14233A",size=11),customdata=hover,hovertemplate="%{y}<br>%{x}: %{customdata}<extra></extra>",xgap=5,ygap=4))
    f.update_yaxes(autorange="reversed");show(f,"Status indikator berdasarkan ambang EWS",max(360,40*len(inds)+100))
@safe_visual
def action_visual(filled,dates):
    if filled.empty: return
    t=filled.copy();t["Deadline"]=dates
    t["Action"]=[f"{i+1:02d} · {str(v)[:65]}" for i,v in enumerate(t["Isu / keputusan"])]
    valid=t.dropna(subset=["Deadline"])
    if not valid.empty:
        fig=px.scatter(valid,x="Deadline",y="Action",color="Status",hover_data=["PIC","Prioritas"],color_discrete_sequence=PALETTE)
        fig.update_traces(marker_size=12);fig.update_yaxes(autorange="reversed")
        show(fig,"Timeline tenggat action plan",max(310,min(730,36*len(valid)+140)))
    else: st.info("Timeline belum tersedia: lengkapi deadline action plan.")
    p=t[pd.to_numeric(t["Progress %"],errors="coerce").between(0,100)].copy()
    if not p.empty:
        fig=px.bar(p,x="Progress %",y="Action",orientation="h",color="Status",range_x=[0,100],text_auto=".0f",color_discrete_sequence=PALETTE)
        fig.update_yaxes(autorange="reversed");show(fig,"Progress tracker action plan (%)",max(310,min(730,36*len(p)+140)))
    else: st.info("Progress tracker belum tersedia: masukkan persentase 0–100.")

LOGO = base64.b64decode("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")
