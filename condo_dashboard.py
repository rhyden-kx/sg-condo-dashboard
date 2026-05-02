import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import re

st.set_page_config(layout="wide", page_title="SG Condo Intelligence")

# =========================
# STYLE
# =========================
st.markdown("""
<style>
    .block-container { padding-top: 1.5rem; }
    .section-header {
        background: linear-gradient(90deg, #1a1a2e 0%, #16213e 100%);
        color: #e8c97e;
        padding: 0.6rem 1.2rem;
        border-radius: 6px;
        font-size: 1.05rem;
        font-weight: 700;
        letter-spacing: 0.04em;
        margin-bottom: 0.8rem;
        margin-top: 1.5rem;
    }
    .metric-card {
        background: #f9f7f2;
        border-left: 4px solid #e8c97e;
        padding: 0.8rem 1rem;
        border-radius: 4px;
        margin-bottom: 0.5rem;
    }
    div[data-testid="stExpander"] { border: 1px solid #e0ddd5; border-radius: 6px; }
</style>
""", unsafe_allow_html=True)

st.title("🏠 Singapore Condo Intelligence Dashboard")

# =========================
# DISTRICT DATA
# =========================
district_names = {
    1:"Raffles Place",2:"Tanjong Pagar",3:"Queenstown",4:"Telok Blangah",
    5:"Pasir Panjang",6:"High Street",7:"Middle Road",8:"Little India",
    9:"Orchard",10:"Bukit Timah",11:"Novena",12:"Toa Payoh",
    13:"Macpherson",14:"Geylang",15:"Katong",16:"Bedok",
    17:"Changi",18:"Tampines",19:"Punggol",20:"Ang Mo Kio",
    21:"Upper Bukit Timah",22:"Jurong",23:"Bukit Panjang",
    24:"Tengah",25:"Kranji",26:"Upper Thomson",
    27:"Yishun",28:"Seletar"
}

district_coords = {
    1:(1.283,103.851), 2:(1.276,103.843), 3:(1.286,103.825),
    4:(1.268,103.817), 5:(1.315,103.765), 6:(1.290,103.850),
    7:(1.300,103.855), 8:(1.305,103.850), 9:(1.304,103.831),
    10:(1.315,103.805),11:(1.332,103.840),12:(1.335,103.865),
    13:(1.340,103.880),14:(1.320,103.900),15:(1.305,103.910),
    16:(1.320,103.950),17:(1.360,103.970),18:(1.350,103.940),
    19:(1.380,103.890),20:(1.370,103.850),21:(1.340,103.770),
    22:(1.340,103.700),23:(1.380,103.750),24:(1.400,103.720),
    25:(1.420,103.740),26:(1.420,103.820),27:(1.430,103.830),
    28:(1.400,103.870)
}

BEDROOM_BINS   = [0, 600, 900, 1300, 2000, 10000]
BEDROOM_LABELS = ["1-BR (<600)", "2-BR (600-900)", "3-BR (900-1300)", "4-BR (1300-2000)", "5-BR+ (>2000)"]

def clean_tenure(x):
    if pd.isna(x): return np.nan
    x = str(x).lower()
    if "freehold" in x: return "Freehold"
    m = re.search(r"(\d+)", x)
    return f"{m.group(1)}-year" if m else "Other"

# =========================
# LOAD DATA
# =========================
@st.cache_data
def load_data():
    file_1 = "All_URA(2020-2025).xlsx"
    file_2 = "All_URA(2010-2017).xlsx"

    df_new = pd.read_excel(file_1, sheet_name="Sales")
    sheets_old = pd.read_excel(file_2, sheet_name=["Condo", "EC"])
    df_old = pd.concat(sheets_old.values(), ignore_index=True)

    df_new.columns = df_new.columns.str.strip()
    df_old.columns = df_old.columns.str.strip()

    df_old = df_old.rename(columns={
        "Type": "Property Type",
        "No. of Units": "Number of Units",
        "Price ($ '000)": "Transacted Price ($)",
        "Area (Sqft)": "Area (SQFT)",
        "Unit Price ($psf)": "Unit Price ($ PSF)",
        "Date of Option Exercised / Sales Agreement Signed": "Sale Date"
    })
    df_old["Transacted Price ($)"] *= 1000

    df_new["Sale Date"] = pd.to_datetime(
        df_new["Sale Month"].astype(str) + " " + df_new["Sale Year"].astype(str),
        format="%b %y", errors="coerce"
    )
    df_old["Sale Date"] = pd.to_datetime(df_old["Sale Date"], errors="coerce")

    df_old["Source"] = "OLD"
    df_new["Source"] = "NEW"

    common_cols = [
        "Project Name","Street Name","Postal District","Market Segment","Tenure",
        "Property Type","Number of Units","Transacted Price ($)","Area (SQFT)",
        "Unit Price ($ PSF)","Floor Level","Sale Date","Source"
    ]
    for col in common_cols:
        if col not in df_old: df_old[col] = np.nan
        if col not in df_new: df_new[col] = np.nan

    df = pd.concat([df_old[common_cols], df_new[common_cols]], ignore_index=True)

    df["Project Name"]      = df["Project Name"].astype(str).str.upper().str.strip()
    df["Postal District"]   = pd.to_numeric(df["Postal District"], errors="coerce")
    df                      = df.dropna(subset=["Postal District"])
    df["Postal District"]   = df["Postal District"].astype(int)
    df["Unit Price ($ PSF)"]= pd.to_numeric(df["Unit Price ($ PSF)"], errors="coerce")
    df["Area (SQFT)"]       = pd.to_numeric(df["Area (SQFT)"], errors="coerce")
    df                      = df.dropna(subset=["Unit Price ($ PSF)","Area (SQFT)","Sale Date"])

    df["Year"]      = df["Sale Date"].dt.year
    df["Month"]     = df["Sale Date"].dt.to_period("M")
    df["MonthStr"]  = df["Month"].astype(str)

    df["Bedrooms"]  = pd.cut(df["Area (SQFT)"], bins=BEDROOM_BINS, labels=BEDROOM_LABELS)

    df["Floor Level Num"] = pd.to_numeric(df["Floor Level"], errors="coerce")
    df["Floor Group"]     = pd.cut(
        df["Floor Level Num"], bins=[0,5,10,15,20,50],
        labels=["1-5","6-10","11-15","16-20","21+"]
    )

    df["Tenure"]        = df["Tenure"].apply(clean_tenure)
    df["District Name"] = df["Postal District"].map(district_names)
    df["Lat"]           = df["Postal District"].map(lambda x: district_coords.get(x,(np.nan,np.nan))[0])
    df["Lon"]           = df["Postal District"].map(lambda x: district_coords.get(x,(np.nan,np.nan))[1])

    df = df[~((df["Project Name"] == "NORMANTON PARK") & (df["Year"] < 2019))]
    return df


df = load_data()
st.caption(f"📊 Dataset: {len(df):,} transactions | {df['Year'].min()}–{df['Year'].max()}")

def style_fig(fig):
    fig.update_layout(
        plot_bgcolor="#f9f7f2", paper_bgcolor="#f9f7f2",
        font=dict(color="#333", family="Georgia, serif"),
        legend=dict(bgcolor="rgba(255,255,255,0.8)", bordercolor="#ddd", borderwidth=1)
    )
    return fig

# ============================================================
# SECTION 1 — OVERALL PRICE TREND
# ============================================================
st.markdown('<div class="section-header">📈 Overall Market Price Trend</div>', unsafe_allow_html=True)

col_f1a, col_f1b, col_f1c = st.columns(3)
with col_f1a:
    seg_opts = ["All"] + sorted(df["Market Segment"].dropna().unique().tolist())
    trend_seg = st.selectbox("Market Segment", seg_opts, key="trend_seg")
with col_f1b:
    ten_opts = ["All"] + sorted(df["Tenure"].dropna().unique().tolist())
    trend_ten = st.selectbox("Tenure", ten_opts, key="trend_ten")
with col_f1c:
    roll_win = st.slider("Rolling average (months)", 1, 12, 6, key="trend_roll")

trend_df = df.copy()
if trend_seg != "All": trend_df = trend_df[trend_df["Market Segment"] == trend_seg]
if trend_ten != "All": trend_df = trend_df[trend_df["Tenure"] == trend_ten]

ts = trend_df.groupby("Month")["Unit Price ($ PSF)"].mean().reset_index().sort_values("Month")
ts["Rolling"] = ts["Unit Price ($ PSF)"].rolling(roll_win).mean()
ts["Month"]   = ts["Month"].astype(str)

fig_ts = go.Figure()
fig_ts.add_trace(go.Scatter(x=ts["Month"], y=ts["Unit Price ($ PSF)"],
    mode="lines", name="Monthly Avg", line=dict(color="#b0bec5", width=1), opacity=0.7))
fig_ts.add_trace(go.Scatter(x=ts["Month"], y=ts["Rolling"],
    mode="lines", name=f"{roll_win}M Rolling Avg", line=dict(color="#e8c97e", width=2.5)))
fig_ts.update_layout(title="Average $PSF Over Time", xaxis_title="Month", yaxis_title="$PSF")
st.plotly_chart(style_fig(fig_ts), use_container_width=True)

# Year-on-Year heatmap by district
st.markdown("**Year-on-Year Median $PSF by District**")
yoy_pivot = df.groupby(["District Name","Year"])["Unit Price ($ PSF)"].median().reset_index()
yoy_pivot = yoy_pivot.pivot(index="District Name", columns="Year", values="Unit Price ($ PSF)")
fig_heat = px.imshow(yoy_pivot, color_continuous_scale="YlOrRd",
    labels=dict(color="Median $PSF"), aspect="auto")
fig_heat.update_layout(height=500)
st.plotly_chart(style_fig(fig_heat), use_container_width=True)


# ============================================================
# SECTION 2 — CONDO DEEP DIVE
# ============================================================
st.markdown('<div class="section-header">🏢 Condo Price Trends & Deep Dive</div>', unsafe_allow_html=True)

# --- Filters (section-local) ---
col2a, col2b, col2c, col2d = st.columns([3,2,2,2])
with col2a:
    # ALL projects, sorted alphabetically — user can search
    all_projects = sorted(df["Project Name"].unique().tolist())
    default_proj = sorted(df["Project Name"].value_counts().head(5).index.tolist())
    selected_projects = st.multiselect(
        "Select Condos (search by name)", all_projects,
        default=default_proj[:3], key="proj_sel"
    )
with col2b:
    br_opts_proj = ["All"] + BEDROOM_LABELS
    proj_br = st.multiselect("Bedroom Type", BEDROOM_LABELS,
        default=BEDROOM_LABELS, key="proj_br")
with col2c:
    floor_opts = ["All","1-5","6-10","11-15","16-20","21+"]
    proj_floor = st.selectbox("Floor Band", floor_opts, key="proj_floor")
with col2d:
    proj_years = st.slider("Year Range", int(df["Year"].min()), int(df["Year"].max()),
        (int(df["Year"].min()), int(df["Year"].max())), key="proj_yr")

proj_df = df[df["Project Name"].isin(selected_projects)]
if proj_br:       proj_df = proj_df[proj_df["Bedrooms"].isin(proj_br)]
if proj_floor != "All": proj_df = proj_df[proj_df["Floor Group"] == proj_floor]
proj_df = proj_df[(proj_df["Year"] >= proj_years[0]) & (proj_df["Year"] <= proj_years[1])]

if not selected_projects:
    st.info("Select at least one condo above.")
elif proj_df.empty:
    st.warning("No data for current filters.")
else:
    # --- Price trend ---
    proj_ts = proj_df.groupby(["Month","Project Name"])["Unit Price ($ PSF)"].median().reset_index()
    proj_ts["Month"] = proj_ts["Month"].astype(str)
    fig_proj = px.line(proj_ts, x="Month", y="Unit Price ($ PSF)", color="Project Name",
        title="Median $PSF Over Time (selected condos)")
    st.plotly_chart(style_fig(fig_proj), use_container_width=True)

    # --- Volume chart ---
    vol = proj_df.groupby(["Month","Project Name"]).size().reset_index(name="Transactions")
    vol["Month"] = vol["Month"].astype(str)
    fig_vol = px.bar(vol, x="Month", y="Transactions", color="Project Name",
        title="Transaction Volume", barmode="group")
    st.plotly_chart(style_fig(fig_vol), use_container_width=True)

    # --- PSF by bedroom type (box plot) ---
    fig_box = px.box(proj_df, x="Bedrooms", y="Unit Price ($ PSF)", color="Project Name",
        title="$PSF Distribution by Bedroom Type",
        category_orders={"Bedrooms": BEDROOM_LABELS})
    st.plotly_chart(style_fig(fig_box), use_container_width=True)

    # --- Floor premium chart ---
    floor_df = proj_df.dropna(subset=["Floor Group"])
    if not floor_df.empty:
        fp = floor_df.groupby(["Floor Group","Project Name"])["Unit Price ($ PSF)"].median().reset_index()
        fig_fp = px.line(fp, x="Floor Group", y="Unit Price ($ PSF)", color="Project Name",
            markers=True, title="Floor Premium — Median $PSF by Floor Band",
            category_orders={"Floor Group":["1-5","6-10","11-15","16-20","21+"]})
        st.plotly_chart(style_fig(fig_fp), use_container_width=True)

    # --- YoY growth per project ---
    st.markdown("**Year-on-Year Median $PSF**")
    yoy_proj = proj_df.groupby(["Year","Project Name"])["Unit Price ($ PSF)"].median().reset_index()
    fig_yoy = px.bar(yoy_proj, x="Year", y="Unit Price ($ PSF)", color="Project Name",
        barmode="group", title="Annual Median $PSF by Project")
    st.plotly_chart(style_fig(fig_yoy), use_container_width=True)

    # --- Summary stats table ---
    st.markdown("**Summary Stats (filtered)**")
    summary = proj_df.groupby("Project Name").agg(
        Transactions=("Unit Price ($ PSF)","count"),
        Median_PSF=("Unit Price ($ PSF)","median"),
        Min_PSF=("Unit Price ($ PSF)","min"),
        Max_PSF=("Unit Price ($ PSF)","max"),
        Avg_Area=("Area (SQFT)","mean")
    ).round(0).reset_index()
    st.dataframe(summary, use_container_width=True)


# ============================================================
# SECTION 3 — DISTRICT MAP
# ============================================================
st.markdown('<div class="section-header">🗺️ District Price Map</div>', unsafe_allow_html=True)

col3a, col3b, col3c = st.columns(3)
with col3a:
    map_yr = st.slider("Year Range", int(df["Year"].min()), int(df["Year"].max()),
        (2018, int(df["Year"].max())), key="map_yr")
with col3b:
    map_seg = st.selectbox("Market Segment", ["All"] + sorted(df["Market Segment"].dropna().unique()), key="map_seg")
with col3c:
    map_br = st.selectbox("Bedroom Type", ["All"] + BEDROOM_LABELS, key="map_br")

map_df = df[(df["Year"] >= map_yr[0]) & (df["Year"] <= map_yr[1])]
if map_seg != "All": map_df = map_df[map_df["Market Segment"] == map_seg]
if map_br  != "All": map_df = map_df[map_df["Bedrooms"] == map_br]

geo = map_df.groupby(["District Name","Lat","Lon"]).agg(
    PSF=("Unit Price ($ PSF)","median"),
    Transactions=("Unit Price ($ PSF)","count")
).reset_index().dropna(subset=["Lat","Lon"])

fig_map = px.scatter_mapbox(geo, lat="Lat", lon="Lon",
    size="Transactions", color="PSF",
    hover_name="District Name",
    hover_data={"PSF":":.0f","Transactions":True},
    color_continuous_scale="YlOrRd",
    size_max=40, zoom=10,
    center={"lat":1.35,"lon":103.82},
    mapbox_style="carto-positron",
    title="Median $PSF by District (bubble size = transaction volume)")
st.plotly_chart(fig_map, use_container_width=True)


# ============================================================
# SECTION 4 — PROJECT RANKINGS TABLE
# ============================================================
st.markdown('<div class="section-header">📊 Project Rankings</div>', unsafe_allow_html=True)

col4a, col4b, col4c = st.columns(3)
with col4a:
    rank_dates = st.date_input("Date Range",
        [df["Sale Date"].min(), df["Sale Date"].max()], key="rank_dates")
with col4b:
    rank_seg = st.selectbox("Market Segment", ["All"] + sorted(df["Market Segment"].dropna().unique()), key="rank_seg")
with col4c:
    rank_br = st.multiselect("Bedroom Types", BEDROOM_LABELS, default=BEDROOM_LABELS, key="rank_br")

rank_base = df[
    (df["Sale Date"] >= pd.to_datetime(rank_dates[0])) &
    (df["Sale Date"] <= pd.to_datetime(rank_dates[1]))
]
if rank_seg != "All": rank_base = rank_base[rank_base["Market Segment"] == rank_seg]
if rank_br:           rank_base = rank_base[rank_base["Bedrooms"].isin(rank_br)]

rank_df = rank_base.groupby("Project Name").agg(
    Median_PSF=("Unit Price ($ PSF)","median"),
    Avg_PSF=("Unit Price ($ PSF)","mean"),
    Transactions=("Unit Price ($ PSF)","count"),
    District=("District Name","first"),
    Tenure=("Tenure","first")
).round(0).reset_index()

col_t1, col_t2 = st.columns(2)
with col_t1:
    st.write("#### 🔝 Top 10 by Median $PSF")
    st.dataframe(rank_df[rank_df["Transactions"] >= 5]
        .sort_values("Median_PSF", ascending=False).head(10)
        .reset_index(drop=True), use_container_width=True)
with col_t2:
    st.write("#### 🔻 Bottom 10 by Median $PSF")
    st.dataframe(rank_df[rank_df["Transactions"] >= 5]
        .sort_values("Median_PSF", ascending=True).head(10)
        .reset_index(drop=True), use_container_width=True)


# ============================================================
# SECTION 5 — PRICE GROWTH ANALYSIS
# ============================================================
st.markdown('<div class="section-header">📉 Price Growth Analysis (by Bedroom Type)</div>', unsafe_allow_html=True)

st.markdown("""
> Growth is computed as the difference between the **median $PSF of the earliest year** 
> and the **median $PSF of the latest year** with sufficient data, for each bedroom type independently.
""")

col5a, col5b, col5c, col5d = st.columns(4)
with col5a:
    growth_br = st.multiselect("Bedroom Types", BEDROOM_LABELS,
        default=BEDROOM_LABELS, key="growth_br")
with col5b:
    growth_min_tx = st.number_input("Min transactions (per bedroom-year)", 3, 50, 5, key="growth_min")
with col5c:
    growth_yr = st.slider("Year Range", int(df["Year"].min()), int(df["Year"].max()),
        (int(df["Year"].min()), int(df["Year"].max())), key="growth_yr")
with col5d:
    growth_n = st.slider("Show top/bottom N", 5, 30, 10, key="growth_n")

growth_base = df[
    (df["Year"] >= growth_yr[0]) &
    (df["Year"] <= growth_yr[1])
]
if growth_br:
    growth_base = growth_base[growth_base["Bedrooms"].isin(growth_br)]

# Compute growth per project × bedroom type
yearly = growth_base.groupby(["Project Name","Bedrooms","Year"]).agg(
    median_psf=("Unit Price ($ PSF)","median"),
    tx_count=("Unit Price ($ PSF)","count")
).reset_index()

yearly = yearly[yearly["tx_count"] >= growth_min_tx]

# First & last valid year per project × bedroom
def compute_growth(grp):
    grp = grp.sort_values("Year")
    if len(grp) < 2: return None
    first = grp.iloc[0]
    last  = grp.iloc[-1]
    yrs_span = last["Year"] - first["Year"]
    if yrs_span == 0: return None
    abs_chg  = last["median_psf"] - first["median_psf"]
    pct_chg  = abs_chg / first["median_psf"]
    cagr     = (last["median_psf"] / first["median_psf"]) ** (1/yrs_span) - 1
    return pd.Series({
        "First Year": int(first["Year"]),
        "Last Year":  int(last["Year"]),
        "First $PSF": round(first["median_psf"], 0),
        "Last $PSF":  round(last["median_psf"], 0),
        "Abs Change ($PSF)": round(abs_chg, 0),
        "% Change": round(pct_chg * 100, 1),
        "CAGR (%)":  round(cagr * 100, 2),
        "Span (yrs)": yrs_span,
    })

growth_results = yearly.groupby(["Project Name","Bedrooms"]).apply(compute_growth).dropna().reset_index()

if growth_results.empty:
    st.warning("Not enough data with current filters. Try lowering the minimum transactions or expanding the year range.")
else:
    # --- Chart: lowest growth ---
    col_g1, col_g2 = st.columns(2)

    with col_g1:
        st.write(f"#### 🔻 Bottom {growth_n} — Lowest % Change")
        low = growth_results.sort_values("% Change").head(growth_n)
        fig_low = px.bar(low, x="% Change", y="Project Name", color="Bedrooms",
            orientation="h", title=f"Lowest $PSF Growth (%)",
            color_discrete_sequence=px.colors.qualitative.Set2,
            category_orders={"Bedrooms": BEDROOM_LABELS})
        fig_low.update_layout(yaxis=dict(autorange="reversed"))
        st.plotly_chart(style_fig(fig_low), use_container_width=True)

    with col_g2:
        st.write(f"#### 🔝 Top {growth_n} — Highest % Change")
        high = growth_results.sort_values("% Change", ascending=False).head(growth_n)
        fig_high = px.bar(high, x="% Change", y="Project Name", color="Bedrooms",
            orientation="h", title=f"Highest $PSF Growth (%)",
            color_discrete_sequence=px.colors.qualitative.Set2,
            category_orders={"Bedrooms": BEDROOM_LABELS})
        fig_high.update_layout(yaxis=dict(autorange="reversed"))
        st.plotly_chart(style_fig(fig_high), use_container_width=True)

    # --- CAGR chart ---
    st.write(f"#### Annualised Growth (CAGR) — Top & Bottom {growth_n}")
    cagr_low  = growth_results.nsmallest(growth_n, "CAGR (%)")
    cagr_high = growth_results.nlargest(growth_n, "CAGR (%)")
    cagr_both = pd.concat([cagr_low, cagr_high]).drop_duplicates()
    fig_cagr = px.bar(cagr_both.sort_values("CAGR (%)"),
        x="CAGR (%)", y="Project Name", color="Bedrooms",
        orientation="h", title="CAGR by Project & Bedroom Type",
        color_discrete_sequence=px.colors.qualitative.Set2,
        category_orders={"Bedrooms": BEDROOM_LABELS})
    st.plotly_chart(style_fig(fig_cagr), use_container_width=True)

    # --- Scatter: Absolute PSF vs Growth rate ---
    st.write("#### 💡 Value vs Growth — Positioning Chart")
    st.caption("Top-right = high current value + high growth. Bottom-left = lower value, lower growth.")
    fig_sc = px.scatter(growth_results, x="Last $PSF", y="% Change",
        color="Bedrooms", hover_name="Project Name",
        size="Span (yrs)", size_max=18,
        labels={"Last $PSF": "Latest Median $PSF", "% Change": "Total % Change"},
        title="Project Positioning: $PSF vs Growth Rate",
        color_discrete_sequence=px.colors.qualitative.Set2,
        category_orders={"Bedrooms": BEDROOM_LABELS})
    # Add quadrant lines at medians
    med_psf = growth_results["Last $PSF"].median()
    med_chg = growth_results["% Change"].median()
    fig_sc.add_hline(y=med_chg, line_dash="dash", line_color="gray", opacity=0.5)
    fig_sc.add_vline(x=med_psf, line_dash="dash", line_color="gray", opacity=0.5)
    st.plotly_chart(style_fig(fig_sc), use_container_width=True)

    # --- Full table ---
    st.write("#### 📋 Full Growth Table")
    display_cols = ["Project Name","Bedrooms","First Year","Last Year",
                    "First $PSF","Last $PSF","Abs Change ($PSF)","% Change","CAGR (%)","Span (yrs)"]
    st.dataframe(
        growth_results[display_cols].sort_values("% Change", ascending=False).reset_index(drop=True),
        use_container_width=True
    )

    csv = growth_results[display_cols].to_csv(index=False).encode()
    st.download_button("⬇️ Download Growth Table (CSV)", csv, "condo_growth.csv", "text/csv")
