# =============================================================================
# LOCKHEED MARTIN — DEFENSE CONTRACT INTELLIGENCE DASHBOARD
# =============================================================================
# SETUP: pip install streamlit pandas plotly openpyxl numpy
# RUN:   streamlit run app.py
# FILES: lockheed_martin_defense_dataset.xlsx + lockheed_martin_defense_dataset.svg
# =============================================================================

import os
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Lockheed Martin | Defense Intelligence Dashboard",
                   page_icon="🛡️", layout="wide", initial_sidebar_state="expanded")

C = {
    "app_bg": "rgb(242,242,242)", "sidebar_bg": "rgb(0,51,102)",
    "card_bg": "rgb(255,255,255)", "chart_bg": "rgb(255,255,255)",
    "chart_paper": "rgb(242,242,242)", "kpi_value": "rgb(0,51,102)",
    "kpi_label": "rgb(51,51,51)", "heading_h1": "rgb(0,51,102)",
    "body_text": "rgb(51,51,51)", "axis_text": "rgb(51,51,51)",
    "chart_title": "rgb(0,51,102)", "chart_grid": "rgba(0,51,102,0.08)",
    "active": "rgb(0,153,76)", "completed": "rgb(0,51,102)",
    "testing": "rgb(0,102,153)", "development": "rgb(102,153,204)",
    "navy": "rgb(0,51,102)", "steel": "rgb(0,102,153)",
    "sky": "rgb(102,153,204)", "charcoal": "rgb(51,51,51)",
    "white": "rgb(255,255,255)",
}

CHART_COLORS = ["rgb(0,51,102)","rgb(0,102,153)","rgb(102,153,204)",
                "rgb(0,153,76)","rgb(180,30,30)","rgb(51,51,51)",
                "rgb(0,153,153)","rgb(153,102,0)"]

st.markdown("""
<style>
.stApp{background-color:rgb(242,242,242)!important;}
.main .block-container{background-color:rgb(242,242,242)!important;padding-top:1.5rem;max-width:100%;}
.stApp,.stApp p,.stApp li{color:rgb(51,51,51);}
h1{color:rgb(0,51,102)!important;font-weight:900!important;font-size:1.95rem!important;}
h2,h3,h4{color:rgb(0,102,153)!important;font-weight:700!important;}
section[data-testid="stSidebar"]{background-color:rgb(0,51,102)!important;border-right:3px solid rgb(0,102,153)!important;}
section[data-testid="stSidebar"] *{color:rgb(255,255,255)!important;}
section[data-testid="stSidebar"] .stMultiSelect [data-baseweb="tag"]{background-color:rgb(0,102,153)!important;color:rgb(255,255,255)!important;}
section[data-testid="stSidebar"] hr{border-color:rgba(255,255,255,0.25)!important;}
div[data-testid="metric-container"]{background-color:rgb(255,255,255)!important;border:2px solid rgb(0,51,102)!important;border-top:4px solid rgb(0,102,153)!important;border-radius:8px!important;padding:14px 16px!important;box-shadow:0 2px 8px rgba(0,51,102,0.15)!important;}
div[data-testid="metric-container"] label,div[data-testid="metric-container"] p{color:rgb(51,51,51)!important;font-weight:700!important;font-size:0.75rem!important;text-transform:uppercase!important;letter-spacing:0.06em!important;}
div[data-testid="metric-container"] [data-testid="stMetricValue"]{color:rgb(0,51,102)!important;font-size:1.55rem!important;font-weight:900!important;}
div[data-testid="metric-container"] [data-testid="stMetricValue"] *{color:rgb(0,51,102)!important;}
div[data-testid="metric-container"] > div > div > div > div{color:rgb(0,51,102)!important;}
div[data-testid="metric-container"] > div > div > div{color:rgb(0,51,102)!important;}
div[data-testid="metric-container"] span{color:rgb(0,51,102)!important;}
.section-label{background-color:rgb(0,51,102);color:rgb(255,255,255);padding:5px 16px;border-radius:4px;font-weight:800;font-size:0.80rem;display:inline-block;margin-bottom:12px;letter-spacing:0.08em;border-left:4px solid rgb(102,153,204);}
hr{border-color:rgba(0,51,102,0.2)!important;margin:1.2rem 0!important;}
.stDataFrame{border:1px solid rgba(0,51,102,0.25)!important;border-radius:8px!important;}
.stDataFrame thead tr th{background-color:rgb(0,51,102)!important;color:rgb(255,255,255)!important;font-weight:700!important;font-size:0.78rem!important;}
.stDataFrame tbody tr:nth-child(even) td{background-color:rgba(0,51,102,0.04)!important;}
.stDataFrame tbody tr td{color:rgb(51,51,51)!important;font-size:0.82rem!important;}
details{background-color:rgb(255,255,255)!important;border:1px solid rgb(0,51,102)!important;border-radius:8px!important;padding:4px 10px!important;box-shadow:0 1px 4px rgba(0,51,102,0.1)!important;}
summary{color:rgb(0,51,102)!important;font-weight:700!important;font-size:1rem!important;}
details p,details li,details span{color:rgb(51,51,51)!important;}
details h3{color:rgb(0,102,153)!important;}
details strong{color:rgb(0,51,102)!important;}
.stCaption,small{color:rgb(102,153,204)!important;}
.stPlotlyChart{border:1px solid rgba(0,51,102,0.15)!important;border-radius:10px!important;overflow:hidden!important;background-color:rgb(255,255,255)!important;box-shadow:0 1px 5px rgba(0,51,102,0.1)!important;}
::-webkit-scrollbar{width:6px;height:6px;}
::-webkit-scrollbar-track{background:rgb(242,242,242);}
::-webkit-scrollbar-thumb{background:rgb(0,102,153);border-radius:3px;}
</style>
""", unsafe_allow_html=True)


@st.cache_data
def load_data(path):
    df = pd.read_excel(path)
    sc = df.select_dtypes(include=["object","string"]).columns
    for col in sc: df[col] = df[col].astype(str).str.strip()
    df.replace({"nan": np.nan, "None": np.nan}, inplace=True)
    for d in ["Contract_Start_Date","Contract_End_Date"]:
        df[d] = pd.to_datetime(df[d], errors="coerce")
    df["Contract_Value_USD"] = pd.to_numeric(df["Contract_Value_USD"], errors="coerce")
    df["Duration_Days"] = (df["Contract_End_Date"]-df["Contract_Start_Date"]).dt.days.clip(lower=0)
    v = df["Contract_Start_Date"].notna()
    df.loc[v,"Start_Month"] = df.loc[v,"Contract_Start_Date"].dt.to_period("M").astype(str)
    return df


def apply_brand(fig, title="", height=390):
    fig.update_layout(
        title=dict(text=title, font=dict(color=C["chart_title"],size=13,family="Arial Black, Arial"), x=0.01, xanchor="left"),
        paper_bgcolor=C["chart_paper"], plot_bgcolor=C["chart_bg"],
        font=dict(color=C["axis_text"],family="Arial, sans-serif",size=11),
        height=height, margin=dict(l=20,r=20,t=52,b=20),
        legend=dict(bgcolor="rgba(255,255,255,0.9)",bordercolor="rgba(0,51,102,0.3)",borderwidth=1,font=dict(size=10,color=C["body_text"])),
        xaxis=dict(gridcolor=C["chart_grid"],linecolor="rgba(0,51,102,0.2)",title=dict(font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"]),zerolinecolor="rgba(0,51,102,0.15)"),
        yaxis=dict(gridcolor=C["chart_grid"],linecolor="rgba(0,51,102,0.2)",title=dict(font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"]),zerolinecolor="rgba(0,51,102,0.15)"),
    )
    return fig


def fmt_usd(v):
    if pd.isna(v): return "N/A"
    if v>=1e12: return f"${v/1e12:.2f}T"
    if v>=1e9:  return f"${v/1e9:.2f}B"
    if v>=1e6:  return f"${v/1e6:.1f}M"
    return f"${v:,.0f}"


DATA_FILE = "lockheed_martin_defense_dataset.xlsx"
LOGO_FILE = "lockheed_martin_defense_dataset.svg"

if not os.path.exists(DATA_FILE):
    st.error(f"❌ **{DATA_FILE}** not found. Place it in the same folder as app.py.")
    st.stop()

df_raw = load_data(DATA_FILE)


with st.sidebar:
    if os.path.exists(LOGO_FILE):
        with open(LOGO_FILE,"r",encoding="utf-8") as f: svg = f.read()
        st.markdown(f"<div style='text-align:center;padding:8px 0;'>{svg}</div>", unsafe_allow_html=True)
    else:
        st.markdown("<div style='text-align:center;padding:10px 0;'><span style='color:rgb(102,153,204);font-size:1.3rem;font-weight:900;'>🛡️ LOCKHEED MARTIN</span></div>", unsafe_allow_html=True)
    st.markdown("<h2 style='color:rgb(102,153,204)!important;font-size:0.9rem;text-align:center;letter-spacing:0.06em;'>DEFENSE CONTRACT FILTERS</h2>", unsafe_allow_html=True)
    st.markdown("---")
    sel_status   = st.multiselect("Project Status",     options=sorted(df_raw["Project_Status"].dropna().unique()),    default=sorted(df_raw["Project_Status"].dropna().unique()))
    sel_domain   = st.multiselect("Defense Domain",     options=sorted(df_raw["Defense_Domain"].dropna().unique()),    default=sorted(df_raw["Defense_Domain"].dropna().unique()))
    sel_country  = st.multiselect("Client Country",     options=sorted(df_raw["Client_Country"].dropna().unique()),    default=sorted(df_raw["Client_Country"].dropna().unique()))
    sel_agency   = st.multiselect("Client Agency",      options=sorted(df_raw["Client_Agency"].dropna().unique()),     default=sorted(df_raw["Client_Agency"].dropna().unique()))
    sel_tech     = st.multiselect("Technology Type",    options=sorted(df_raw["Technology_Type"].dropna().unique()),   default=sorted(df_raw["Technology_Type"].dropna().unique()))
    sel_facility = st.multiselect("Facility Location",  options=sorted(df_raw["Facility_Location"].dropna().unique()), default=sorted(df_raw["Facility_Location"].dropna().unique()))
    st.markdown("---")
    min_date = df_raw["Contract_Start_Date"].min().date() if df_raw["Contract_Start_Date"].notna().any() else None
    max_date = df_raw["Contract_Start_Date"].max().date() if df_raw["Contract_Start_Date"].notna().any() else None
    date_range = st.date_input("Contract Start Date Range", value=(min_date,max_date), min_value=min_date, max_value=max_date)
    st.markdown("---")
    st.markdown("<small style='color:rgba(255,255,255,0.55);'>Lockheed Martin Corporation<br/>Defense Intelligence Portal v1.0</small>", unsafe_allow_html=True)


df = df_raw.copy()
if sel_status:   df = df[df["Project_Status"].isin(sel_status)]
if sel_domain:   df = df[df["Defense_Domain"].isin(sel_domain)]
if sel_country:  df = df[df["Client_Country"].isin(sel_country)]
if sel_agency:   df = df[df["Client_Agency"].isin(sel_agency)]
if sel_tech:     df = df[df["Technology_Type"].isin(sel_tech)]
if sel_facility: df = df[df["Facility_Location"].isin(sel_facility)]
if isinstance(date_range,(list,tuple)) and len(date_range)==2:
    s_dt,e_dt = pd.Timestamp(date_range[0]),pd.Timestamp(date_range[1])
    df = df[df["Contract_Start_Date"].isna()|((df["Contract_Start_Date"]>=s_dt)&(df["Contract_Start_Date"]<=e_dt))]


total_contracts  = len(df)
total_value      = df["Contract_Value_USD"].sum()
avg_value        = df["Contract_Value_USD"].mean()
active_c         = int((df["Project_Status"]=="Active").sum())
completed_c      = int((df["Project_Status"]=="Completed").sum())
testing_c        = int((df["Project_Status"]=="Testing Phase").sum())
dev_c            = int((df["Project_Status"]=="Under Development").sum())
avg_dur          = df["Duration_Days"].mean()
top_domain       = df["Defense_Domain"].value_counts().idxmax() if not df.empty else "N/A"
comp_rate        = (completed_c/total_contracts*100) if total_contracts>0 else 0


col_logo, col_title = st.columns([1,9])
with col_logo:
    if os.path.exists(LOGO_FILE):
        with open(LOGO_FILE,"r",encoding="utf-8") as f: svg_h = f.read()
        st.markdown(f"<div style='width:180px;'>{svg_h}</div>", unsafe_allow_html=True)
with col_title:
    st.markdown(
        "<h1 style='margin-bottom:0;padding-bottom:0;color:rgb(0,51,102);'>"
        "Lockheed Martin — Defense Contract Intelligence Dashboard</h1>"
        "<p style='color:rgb(0,102,153);font-weight:600;margin-top:5px;font-size:0.92rem;'>"
        "Enterprise Portfolio Intelligence · Contract Analytics · Global Defense Operations</p>",
        unsafe_allow_html=True)
st.markdown("---")


st.markdown('<span class="section-label"> PORTFOLIO & FINANCIAL KPIs</span>', unsafe_allow_html=True)
k1,k2,k3,k4,k5 = st.columns(5)
k1.metric("Total Contracts",       f"{total_contracts:,}")
k2.metric("Total Portfolio Value", fmt_usd(total_value))
k3.metric("Avg Contract Value",    fmt_usd(avg_value))
k4.metric("Completion Rate (%)",   f"{comp_rate:.1f}%")
k5.metric("Avg Duration",          f"{avg_dur:.0f} days" if pd.notna(avg_dur) else "N/A")
st.markdown("")
st.markdown('<span class="section-label"> PROJECT STATUS KPIs</span>', unsafe_allow_html=True)
k6,k7,k8,k9,k10 = st.columns(5)
k6.metric(" Active",             f"{active_c:,}")
k7.metric(" Completed",          f"{completed_c:,}")
k8.metric(" Testing Phase",      f"{testing_c:,}")
k9.metric(" Under Development",  f"{dev_c:,}")
k10.metric("Top Defense Domain",   top_domain)
st.markdown("---")


st.markdown('<span class="section-label"> CONTRACT STATUS & DEFENSE DOMAIN ANALYSIS</span>', unsafe_allow_html=True)
c1,c2 = st.columns(2)
with c1:
    sc=df["Project_Status"].value_counts().reset_index(); sc.columns=["Status","Count"]
    scm={"Active":C["active"],"Completed":C["navy"],"Testing Phase":C["steel"],"Under Development":C["sky"]}
    fig1=px.bar(sc,x="Status",y="Count",color="Status",color_discrete_map=scm,text="Count")
    fig1.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=12))
    fig1=apply_brand(fig1,"Contract Status Distribution"); fig1.update_layout(showlegend=False)
    fig1.update_xaxes(title=dict(text="")); st.plotly_chart(fig1,use_container_width=True)
with c2:
    dc=df["Defense_Domain"].value_counts().reset_index(); dc.columns=["Defense_Domain","Count"]
    dc=dc.sort_values("Count")
    fig2=px.bar(dc,x="Count",y="Defense_Domain",orientation="h",text="Count",color_discrete_sequence=[C["steel"]])
    fig2.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=11))
    fig2=apply_brand(fig2,"Contracts by Defense Domain"); fig2.update_yaxes(title=dict(text=""))
    st.plotly_chart(fig2,use_container_width=True)


st.markdown('<span class="section-label"> CONTRACT VALUE ANALYSIS</span>', unsafe_allow_html=True)
c3,c4 = st.columns(2)
with c3:
    dv=df.groupby("Defense_Domain")["Contract_Value_USD"].sum().reset_index().sort_values("Contract_Value_USD",ascending=True)
    dv["Value_B"]=dv["Contract_Value_USD"]/1e9
    fig3=px.bar(dv,x="Value_B",y="Defense_Domain",orientation="h",
                text=dv["Value_B"].map(lambda v:f"${v:.1f}B"),color="Value_B",
                color_continuous_scale=["rgb(102,153,204)","rgb(0,102,153)","rgb(0,51,102)"])
    fig3.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=10))
    fig3.update_coloraxes(colorbar=dict(title=dict(text="USD (B)",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"])))
    fig3=apply_brand(fig3,"Total Contract Value by Defense Domain (USD Billion)")
    fig3.update_yaxes(title=dict(text="")); st.plotly_chart(fig3,use_container_width=True)
with c4:
    cv=df.groupby("Client_Country")["Contract_Value_USD"].sum().reset_index().sort_values("Contract_Value_USD",ascending=False).head(8)
    cv["Value_B"]=cv["Contract_Value_USD"]/1e9
    fig4=px.bar(cv,x="Client_Country",y="Value_B",text=cv["Value_B"].map(lambda v:f"${v:.1f}B"),color_discrete_sequence=[C["navy"]])
    fig4.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=10))
    fig4=apply_brand(fig4,"Top Client Countries by Contract Value (USD Billion)")
    fig4.update_xaxes(tickangle=-35,title=dict(text="")); fig4.update_yaxes(title=dict(text="Value (USD B)"))
    st.plotly_chart(fig4,use_container_width=True)


st.markdown('<span class="section-label"> CONTRACT TRENDS & TECHNOLOGY BREAKDOWN</span>', unsafe_allow_html=True)
c5,c6 = st.columns(2)
with c5:
    df_dated=df[df["Contract_Start_Date"].notna()].copy()
    if not df_dated.empty:
        monthly=(df_dated.groupby("Start_Month").agg(Contracts=("Contract_ID","count"),Value=("Contract_Value_USD","sum")).reset_index().sort_values("Start_Month"))
        monthly["Value_B"]=monthly["Value"]/1e9
        fig5=go.Figure()
        fig5.add_trace(go.Scatter(x=monthly["Start_Month"],y=monthly["Contracts"],mode="lines+markers",name="Contract Count",line=dict(color=C["navy"],width=2.5),marker=dict(size=6,color=C["steel"])))
        fig5.add_trace(go.Bar(x=monthly["Start_Month"],y=monthly["Value_B"],name="Value (USD B)",marker_color="rgba(102,153,204,0.35)",yaxis="y2"))
        fig5.update_layout(yaxis=dict(title=dict(text="Contracts",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"]),gridcolor=C["chart_grid"]),yaxis2=dict(title=dict(text="Value (USD B)",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"]),overlaying="y",side="right",showgrid=False))
        fig5=apply_brand(fig5,"Monthly Contract Activity — Count & Value"); fig5.update_xaxes(tickangle=-45,title=dict(text=""))
        st.plotly_chart(fig5,use_container_width=True)
    else:
        st.info("No date data available.")
with c6:
    tc=df["Technology_Type"].value_counts().reset_index(); tc.columns=["Technology_Type","Count"]
    fig6=px.pie(tc,names="Technology_Type",values="Count",hole=0.48,color_discrete_sequence=CHART_COLORS)
    fig6.update_traces(textinfo="label+percent",textfont=dict(size=11,color="rgb(51,51,51)"),marker=dict(line=dict(color="rgb(242,242,242)",width=2)))
    fig6=apply_brand(fig6,"Technology Type Distribution"); st.plotly_chart(fig6,use_container_width=True)


st.markdown('<span class="section-label"> PROJECT MANAGERS & CLIENT AGENCIES</span>', unsafe_allow_html=True)
c7,c8 = st.columns(2)
with c7:
    pm=df.groupby("Project_Manager")["Contract_Value_USD"].sum().reset_index().sort_values("Contract_Value_USD",ascending=False).head(10)
    pm["Value_B"]=pm["Contract_Value_USD"]/1e9; pm=pm.sort_values("Value_B")
    fig7=px.bar(pm,x="Value_B",y="Project_Manager",orientation="h",text=pm["Value_B"].map(lambda v:f"${v:.1f}B"),color_discrete_sequence=[C["active"]])
    fig7.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=10))
    fig7=apply_brand(fig7,"Top 10 Project Managers by Portfolio Value (USD Billion)")
    fig7.update_yaxes(title=dict(text="")); fig7.update_xaxes(title=dict(text="Value (USD B)"))
    st.plotly_chart(fig7,use_container_width=True)
with c8:
    ag=df["Client_Agency"].value_counts().reset_index(); ag.columns=["Client_Agency","Count"]
    fig8=px.bar(ag,x="Count",y="Client_Agency",orientation="h",text="Count",color="Count",color_continuous_scale=["rgb(102,153,204)","rgb(0,102,153)","rgb(0,51,102)"])
    fig8.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=10))
    fig8.update_coloraxes(colorbar=dict(title=dict(text="Contracts",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"])))
    fig8=apply_brand(fig8,"Contracts by Client Agency"); fig8.update_yaxes(title=dict(text=""))
    st.plotly_chart(fig8,use_container_width=True)


st.markdown('<span class="section-label"> PORTFOLIO DISTRIBUTION & FACILITY INTELLIGENCE</span>', unsafe_allow_html=True)
c9,c10 = st.columns(2)
with c9:
    td=df.groupby(["Defense_Domain","Technology_Type"])["Contract_Value_USD"].sum().reset_index()
    td["Value_B"]=td["Contract_Value_USD"]/1e9
    fig9=px.treemap(td,path=["Defense_Domain","Technology_Type"],values="Value_B",color="Value_B",color_continuous_scale=["rgb(102,153,204)","rgb(0,102,153)","rgb(0,51,102)"])
    fig9.update_traces(textinfo="label+value",textfont=dict(size=12,color="rgb(255,255,255)"))
    fig9.update_coloraxes(colorbar=dict(title=dict(text="USD (B)",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"])))
    fig9=apply_brand(fig9,"Portfolio Value by Domain & Technology (Treemap, USD Billion)")
    st.plotly_chart(fig9,use_container_width=True)
with c10:
    fv=df.groupby("Facility_Location")["Contract_Value_USD"].sum().reset_index().sort_values("Contract_Value_USD",ascending=False)
    fv["Value_B"]=fv["Contract_Value_USD"]/1e9
    fig10=px.bar(fv,x="Facility_Location",y="Value_B",text=fv["Value_B"].map(lambda v:f"${v:.1f}B"),color="Value_B",color_continuous_scale=["rgb(102,153,204)","rgb(0,102,153)","rgb(0,51,102)"])
    fig10.update_traces(textposition="outside",textfont=dict(color=C["navy"],size=10))
    fig10.update_coloraxes(colorbar=dict(title=dict(text="USD (B)",font=dict(color=C["axis_text"])),tickfont=dict(color=C["axis_text"])))
    fig10=apply_brand(fig10,"Portfolio Value by Facility Location (USD Billion)")
    fig10.update_xaxes(tickangle=-20,title=dict(text="")); fig10.update_yaxes(title=dict(text="Value (USD B)"))
    st.plotly_chart(fig10,use_container_width=True)


st.markdown('<span class="section-label"> 3D CONTRACT INTELLIGENCE SCATTER — MULTI-VARIABLE VIEW</span>', unsafe_allow_html=True)
df_3d=df.dropna(subset=["Contract_Start_Date","Contract_Value_USD","Duration_Days"]).copy()
if not df_3d.empty:
    df_3d["Start_Ordinal"]=df_3d["Contract_Start_Date"].map(pd.Timestamp.toordinal)
    s3dc={"Active":C["active"],"Completed":C["navy"],"Testing Phase":C["steel"],"Under Development":C["sky"]}
    fig_3d=go.Figure()
    for sv,grp in df_3d.groupby("Project_Status"):
        fig_3d.add_trace(go.Scatter3d(
            x=grp["Start_Ordinal"],y=grp["Contract_Value_USD"]/1e9,z=grp["Duration_Days"],
            mode="markers",name=sv,
            marker=dict(size=5,color=s3dc.get(sv,C["steel"]),opacity=0.80,line=dict(width=0.4,color="rgba(255,255,255,0.5)")),
            customdata=grp[["Contract_ID","Project_Name","Defense_Domain","Client_Country","Project_Manager"]].values,
            hovertemplate="<b>%{customdata[0]}</b><br>Project: %{customdata[1]}<br>Domain: %{customdata[2]}<br>Country: %{customdata[3]}<br>Manager: %{customdata[4]}<br>Value: $%{y:.2f}B<br>Duration: %{z} days<extra></extra>",
        ))
    sax=dict(tickfont=dict(color=C["axis_text"],size=9),gridcolor="rgba(0,51,102,0.12)",backgroundcolor="rgb(242,242,242)",showbackground=True)
    fig_3d.update_layout(
        height=560,paper_bgcolor=C["chart_paper"],
        scene=dict(bgcolor="rgb(242,242,242)",
            xaxis=dict(**sax,title=dict(text="Contract Start Date (Ordinal)",font=dict(color=C["axis_text"],size=10))),
            yaxis=dict(**sax,title=dict(text="Contract Value (USD Billion)",font=dict(color=C["axis_text"],size=10))),
            zaxis=dict(**sax,title=dict(text="Duration (Days)",font=dict(color=C["axis_text"],size=10)))),
        title=dict(text="3D Intelligence Scatter: Contract Date · Value (USD B) · Duration (Days)  —  Color = Project Status",font=dict(color=C["chart_title"],size=13,family="Arial Black, Arial"),x=0.01),
        font=dict(color=C["axis_text"]),
        legend=dict(bgcolor="rgba(255,255,255,0.9)",bordercolor="rgba(0,51,102,0.3)",borderwidth=1,font=dict(size=10,color=C["body_text"])),
        margin=dict(l=0,r=0,t=55,b=0),
    )
    st.plotly_chart(fig_3d,use_container_width=True)
else:
    st.info("Insufficient data for 3D scatter with current filters.")

st.markdown("---")


st.markdown('<span class="section-label"> FILTERED CONTRACT RECORDS</span>', unsafe_allow_html=True)
display_cols=["Contract_ID","Project_Name","Defense_Domain","Client_Country","Client_Agency",
              "Contract_Start_Date","Contract_End_Date","Contract_Value_USD",
              "Project_Manager","Project_Status","Technology_Type","Facility_Location"]
df_display=df[display_cols].copy()
df_display["Contract_Value_USD"]=df_display["Contract_Value_USD"].apply(lambda v: fmt_usd(v) if pd.notna(v) else "N/A")
df_display["Contract_Start_Date"]=df_display["Contract_Start_Date"].dt.strftime("%Y-%m-%d")
df_display["Contract_End_Date"]=df_display["Contract_End_Date"].dt.strftime("%Y-%m-%d")
st.dataframe(df_display.reset_index(drop=True),use_container_width=True,height=300)
st.caption(f"Showing {len(df):,} of {len(df_raw):,} contracts based on current filters.")
st.markdown("---")


with st.expander(" Executive Insight Summary — Lockheed Martin Defense Portfolio"):
    st.markdown("""
    ### Strategic Portfolio Intelligence Overview

    **1. Portfolio Value & Scale — Global Defense Footprint**
    The total contract portfolio represents one of the largest defense procurement programs
    globally. Monitoring average contract value and portfolio growth rate enables executive
    leadership to track market share trajectory and identify emerging high-value domain
    opportunities across Missile Defense, Aerospace, Cybersecurity, Naval, and Space Systems.

    **2. Project Status Distribution — Operational Pipeline Health**
    The distribution across Active, Completed, Testing Phase, and Under Development contracts
    reflects the health of the delivery pipeline. A rising Testing Phase count signals
    pending delivery milestones and requires resource pre-positioning for quality assurance,
    government acceptance testing, and commissioning activities.

    **3. Defense Domain Concentration — Strategic Diversification Risk**
    Concentration risk analysis by Defense Domain highlights over-reliance on any single
    sector. Command leadership should ensure no single domain exceeds 30% of total portfolio
    value, and actively pursue diversification into emerging domains such as AI Defense Systems
    and Space Systems to reduce geopolitical exposure.

    **4. Client Country Distribution — Geopolitical Portfolio Balance**
    The spread of contract value across client nations maps Lockheed Martin's geopolitical
    dependency profile. Business development teams should target underrepresented allied nations
    to reduce exposure to bilateral defense agreement shifts.

    **5. Technology Type Trends — R&D and Capability Investment Signals**
    The distribution of contracts by Technology Type reveals where government procurement
    budgets are concentrating. Rising AI Defense System and Hypersonic Weapons volumes indicate
    shifting defense doctrine priorities requiring accelerated R&D investment.

    **6. Project Manager Portfolio Load — Delivery Risk & Talent Allocation**
    The top 10 Project Manager ranking by portfolio value identifies concentration risk in
    human capital. Managers controlling disproportionately large portfolios present single
    points of failure. HR and Operations leadership should ensure portfolio load balancing.

    **7. Facility Location Analysis — Manufacturing & Operations Capacity**
    Contract value concentration by facility reveals production capacity utilization and
    infrastructure investment requirements. Facilities approaching capacity limits should
    trigger capital expansion planning.

    **8. 3D Intelligence Scatter — Multi-Dimensional Pattern Recognition**
    The 3D scatter plots contract start date, value, and duration simultaneously, enabling
    pattern recognition across time, financial scale, and operational scope.

    ---
    *This dashboard is designed for executive portfolio reviews, program delivery tracking,
    business development strategy, and operational resource planning.*
    """)


st.markdown(
    "<hr><center><small style='color:rgb(102,153,204);'>"
    "Lockheed Martin Corporation &nbsp;·&nbsp; Defense Contract Intelligence Portal v1.0 "
    "&nbsp;·&nbsp; Built with Streamlit &amp; Plotly"
    "</small></center>",
    unsafe_allow_html=True,
)
