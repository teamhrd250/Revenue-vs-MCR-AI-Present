"""Streamlit entry point for SEP V5. Existing app.py stays unchanged."""
import hashlib
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from sep_v5_core import load_excel, workbook_bytes, metrics, COST, MANUAL_HC_DEPT, with_headcount_overrides

st.set_page_config(page_title="Starcom | SEP V5",page_icon="📊",layout="wide")
st.title("Starcom Executive Platform")
st.caption("SEP V5 · Revenue, manpower cost & productivity")
def money(v):
    return "—" if pd.isna(v) else "Rp "+f"{v:,.0f}".replace(",",".")
def pct(v):
    return "—" if pd.isna(v) else f"{v*100:.2f}%".replace(".",",")
def num(v):
    return "—" if pd.isna(v) else f"{v:,.1f}".replace(",", "_").replace(".",",").replace("_",".")
with st.sidebar:
    st.header("Data perusahaan")
    st.download_button("Unduh template 5 sheet",workbook_bytes(),"SEP_V5_Simple_Template.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    uploaded=st.file_uploader("Upload Excel V5 atau V4",type=["xlsx"])
    st.caption("Data kumulatif per tahun hingga bulan closing. REVENUE, MANPOWER_COST dan HEADCOUNT wajib ada; PROJECT dan TARGET opsional.")
    st.caption("Data diolah dalam sesi ini; jangan commit laporan keuangan ke repository publik.")
if not uploaded:
    st.info("Unduh template, isi data kumulatif tahun/periode, lalu upload. File V4 juga dapat dikonversi tanpa mengisi ulang.")
    st.markdown("**Petunjuk:** isi angka rupiah tanpa simbol; satu baris tiap tahun pada REVENUE, satu baris tiap tahun dan departemen untuk biaya serta headcount. Isi Status = ACTUAL hanya untuk rata-rata headcount yang terverifikasi. Sel biaya kosong berarti komponen tidak dimasukkan dalam total, bukan otomatis bukti nihil.")
    st.stop()
try:
    sheets,legacy=load_excel(uploaded.getvalue())
except Exception as e:
    st.error(f"Data belum dapat dibaca: {e}")
    st.stop()
if legacy:
    st.warning("File V4 dimigrasikan dari sheet tahunan. Headcount dan detail proyek belum dianggap terverifikasi; monthly, capacity dan detail historis lain tetap berada di file V4 asli.")

with st.sidebar:
    mode=st.radio("Basis analisis",["Actual","YTD Comparable","Annual Projection"],index=0)
    target_dict={}
    for _,row in sheets["TARGET"].iterrows():
        try:
            v=float(row["Target_Value"])
            if np.isfinite(v): target_dict[str(row["KPI"])]=v
        except (ValueError,TypeError): pass
    st.subheader("Target KPI")
    use_targets=st.checkbox("Aktifkan target manajemen",value=bool(target_dict))
    target_mcr=st.number_input("MCR maksimum (%)",0.1,100.0,float(np.clip(target_dict.get("MCR_Max",target_dict.get("MCR_Healthy_Max",.10))*100,0.1,100)),step=.5,disabled=not use_targets)/100
    target_gm=st.number_input("Gross margin minimum (%)",0.0,100.0,float(np.clip(target_dict.get("Gross_Margin_Min",target_dict.get("Gross_Margin_Healthy_Min",.20))*100,0,100)),step=1.,disabled=not use_targets)/100
    st.caption("Target adalah kebijakan perusahaan, bukan benchmark industri. Nilai awal dapat diedit.")
    revenue_goal=st.number_input("Target revenue tahunan (Rp)",min_value=0.,value=max(0.,target_dict.get("Revenue_Target",0.)),step=100000000.,disabled=not use_targets)
source_metrics=metrics(sheets)
years=source_metrics["Year"].astype(int).tolist()
file_id=hashlib.sha256(uploaded.getvalue()).hexdigest()[:16]
state_key="hc_overrides_"+file_id
if state_key not in st.session_state:
    st.session_state[state_key]={}
overrides=st.session_state[state_key]
with st.sidebar:
    year=st.selectbox("Tahun analisis",years,index=len(years)-1,key="year_"+file_id)
    st.subheader("Headcount manual")
    src=source_metrics.loc[source_metrics.Year.eq(year)].iloc[0]
    source_hc=0.0 if pd.isna(src.Headcount) else float(src.Headcount)
    saved_hc,saved_actual=overrides.get(year,(source_hc,bool(src.HC_Verified)))
    num_key=f"hc_value_{file_id}_{year}"
    actual_key=f"hc_actual_{file_id}_{year}"
    with st.form(f"hc_form_{file_id}_{year}"):
        new_hc=st.number_input(f"Rata-rata headcount {year}",min_value=0.0,value=saved_hc,step=1.0,format="%.2f",key=num_key)
        verified=st.checkbox("Saya konfirmasi angka aktual",value=saved_actual,key=actual_key)
        apply=st.form_submit_button("Terapkan headcount")
    if apply:
        if new_hc>0:
            overrides[year]=(new_hc,verified)
            st.success("Headcount diterapkan untuk tahun "+str(year))
        else:
            st.error("Masukkan headcount lebih dari 0.")
    def reset_hc():
        overrides.pop(year,None)
        st.session_state.pop(num_key,None)
        st.session_state.pop(actual_key,None)
    st.button("Gunakan kembali angka Excel",key=f"reset_hc_{file_id}_{year}",on_click=reset_hc,disabled=year not in overrides)
    st.caption("Masukkan rata-rata karyawan selama periode closing. Total manual menggantikan jumlah departemen, tanpa menghapus detail. Unduh Excel untuk menyimpan perubahan.")
sheets=with_headcount_overrides(sheets,overrides)
if legacy:
    st.download_button("Unduh hasil konversi 5 sheet",workbook_bytes(sheets),"SEP_V5_Simple_Template.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
d=metrics(sheets,mode)
x=d.loc[d.Year.eq(year)].iloc[0]
actual=metrics(sheets).loc[lambda a:a.Year.eq(year)].iloc[0]
months=int(actual["Months_Closed"])
st.subheader(f"{year} · Periode {months}/12 bulan")
if mode=="YTD Comparable":
    st.warning(f"Perbandingan proksi {int(d.Months_Closed.min())}/12 bulan menggunakan prorata data kumulatif. Bukan realisasi bulanan aktual.")
elif mode=="Annual Projection":
    st.warning("Proyeksi linear 12 / bulan closing; bukan forecast kontrak atau cash flow.")
elif len(set(d.Months_Closed))>1:
    st.info("Actual menampilkan periode closing masing-masing tahun. YoY tidak dihitung bila periode berbeda.")
if pd.isna(x.Manpower_Cost):
    st.warning("Manpower cost belum tersedia; MCR tidak dihitung.")
if x.HC_Status=="Belum tersedia":
    st.warning("Headcount belum tersedia atau nol. Isi headcount positif di sidebar agar RPE dapat dihitung.")
elif not x.HC_Verified:
    st.warning("RPE dan biaya per karyawan menggunakan estimasi headcount (belum terverifikasi). Jika data departemen tidak lengkap, headcount bisa terlalu rendah sehingga RPE terlihat terlalu tinggi.")
if x.HC_Manual:
    st.caption("Headcount perusahaan berasal dari input total manual; tidak dijumlahkan lagi dengan departemen.")
a,b,c=st.columns(3)
a.metric("Revenue",money(x.Revenue)); b.metric("COGS",money(x.COGS)); c.metric("Gross profit",money(x.Gross_Profit))
a,b,c=st.columns(3)
a.metric("Gross margin",pct(x.Gross_Margin)); b.metric("Manpower cost",money(x.Manpower_Cost)); c.metric("MCR",pct(x.MCR))
a,b,c=st.columns(3)
a.metric("Headcount ("+x.HC_Status+")",num(x.Headcount))
b.metric("RPE ("+x.HC_Status+")",money(x.RPE)); c.metric("Cost per employee ("+x.HC_Status+")",money(x.Cost_per_HC))
tabs=st.tabs(["Executive Summary","Revenue & MCR","Workforce","Project","Scenario & Decision","Data"])
with tabs[0]:
    st.subheader("Ringkasan untuk manajemen")
    st.write(f"Revenue {money(x.Revenue)}; gross profit {money(x.Gross_Profit)}; MCR {pct(x.MCR)}. Basis: {mode}.")
    if use_targets:
        if pd.notna(x.MCR):
            st.write("MCR: "+("memenuhi target" if x.MCR<=target_mcr else "di atas target; review komponen biaya dan revenue."))
        if pd.notna(x.Gross_Margin):
            st.write("Margin: "+("memenuhi target" if x.Gross_Margin>=target_gm else "di bawah target; review harga dan COGS."))
        if revenue_goal>0:
            st.write("Target revenue tahunan: "+money(revenue_goal)+" | Proyeksi linear: "+money(actual.Revenue*12/months))
    else:
        st.info("Aktifkan target manajemen pada sidebar untuk mengevaluasi kinerja.")
    st.info("Capacity / delivery risk: belum dinilai (memerlukan data utilization, overtime, backlog dan SLA). Jangan mengambil keputusan pengurangan atau penambahan karyawan dari MCR saja.")
    st.markdown("**Catatan metode:** biaya manpower dapat sudah tercatat dalam COGS. Gross profit tidak dikurangi lagi dengan seluruh manpower cost karena berpotensi menghitung biaya dua kali.")
with tabs[1]:
    st.plotly_chart(px.line(d,x="Year",y=["Revenue","COGS","Manpower_Cost"],markers=True,title="Revenue, COGS dan Manpower Cost"),use_container_width=True)
    f=px.line(d,x="Year",y=["Gross_Margin","MCR"],markers=True,title="Gross Margin vs MCR"); f.update_yaxes(tickformat=".1%")
    st.plotly_chart(f,use_container_width=True)
    st.dataframe(d[["Year","Period","Revenue","COGS","Gross_Profit","Gross_Margin","Manpower_Cost","MCR","Revenue_YoY","Manpower_Cost_YoY"]],hide_index=True,use_container_width=True)
with tabs[2]:
    trend=d.melt(id_vars=["Year","HC_Status"],value_vars=["RPE","Cost_per_HC"],var_name="Indikator",value_name="Rupiah")
    st.plotly_chart(px.line(trend,x="Year",y="Rupiah",color="Indikator",markers=True,hover_data=["HC_Status"],title="Tren RPE & biaya per karyawan"),use_container_width=True)
    st.dataframe(d[["Year","Headcount","HC_Status","RPE","Cost_per_HC","RPE_YoY"]],hide_index=True,use_container_width=True)
    st.caption("Status Aktual/Estimasi mengikuti headcount; mode YTD Comparable dan Annual Projection tetap merupakan proksi atau proyeksi.")
    p=sheets["MANPOWER_COST"].loc[lambda a:a.Year.eq(year)].copy()
    p["Total"]=p[COST].sum(axis=1)
    h=sheets["HEADCOUNT"].loc[lambda a:a.Year.eq(year) & a.Department.ne(MANUAL_HC_DEPT),["Department","Average_HC","Status"]]
    st.caption("Detail departemen memakai nilai input asli, tidak diproyeksikan. Total manual tidak dialokasikan ke departemen. Payroll agregat proyek/G&A tidak dialokasikan otomatis.")
    st.dataframe(p[["Department",*COST,"Total"]].merge(h,on="Department",how="outer"),hide_index=True,use_container_width=True)
    if len(p): st.plotly_chart(px.bar(p,x="Department",y="Total",title="Manpower cost aktual per departemen"),use_container_width=True)
with tabs[3]:
    p=sheets["PROJECT"].loc[lambda a:a.Year.eq(year)].copy()
    if p.empty: st.info("Data proyek opsional belum tersedia untuk tahun ini.")
    else:
        if legacy: st.warning("Data proyek dari V4 belum terverifikasi.")
        p["Gross_Profit"]=p["Revenue"]-p["COGS"]
        p["Gross_Margin"]=p["Gross_Profit"]/p["Revenue"].where(p["Revenue"]>0)
        p["MCR"]=p["Manpower_Cost"]/p["Revenue"].where(p["Revenue"]>0)
        p["Revenue_per_HC"]=p["Revenue"]/p["Average_HC"].where(p["Average_HC"]>0)
        st.caption("Nilai proyek sesuai input aktual; tidak ditambahkan ke revenue perusahaan.")
        st.plotly_chart(px.bar(p,x="Project",y=["Revenue","Gross_Profit"],barmode="group"),use_container_width=True)
        st.dataframe(p,hide_index=True,use_container_width=True)
with tabs[4]:
    st.subheader("Skenario annualisasi dan tambahan personel")
    growth=st.slider("Asumsi perubahan revenue (%)",-50,100,0)/100
    add=st.number_input("Tambahan personel",min_value=0,max_value=500,value=0,disabled=not bool(x.HC_Verified))
    annual_cost=st.number_input("Biaya tambahan per personel per tahun (Rp)",min_value=0.,value=0.,step=1000000.,disabled=not bool(x.HC_Verified))
    ar=actual.Revenue*12/months*(1+growth)
    ac=actual.Manpower_Cost*12/months+add*annual_cost
    a,b,c=st.columns(3); a.metric("Revenue skenario",money(ar)); b.metric("Manpower cost skenario",money(ac)); c.metric("MCR skenario",pct(ac/ar if ar>0 else np.nan))
    if use_targets and pd.notna(ac): st.write("Revenue minimum untuk target MCR: "+money(ac/target_mcr))
    st.caption("Simulasi matematis, bukan rekomendasi hiring. Pertimbangkan workload, SLA, skill dan cash flow.")
with tabs[5]:
    st.download_button("Unduh Excel 5 sheet (termasuk headcount manual)",workbook_bytes(sheets),"SEP_V5_Simple_Template.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    for name,frame in sheets.items():
        with st.expander(name): st.dataframe(frame,hide_index=True,use_container_width=True)
