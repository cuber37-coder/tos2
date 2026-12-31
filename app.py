import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import openpyxl

st.set_page_config(
    page_title="Tube Ordering Status Dashboard",
    page_icon="📊",
    layout="wide",
)

SPECS = ["GRC", "T11", "T12", "T22", "T23", "T91", "T92", "347H", "S304H"]
STATUS_COLS = [
    "Tube Requirement",
    "Ordered Weight",
    "Supply Pending Weight",
    "Order to Place",
]


@st.cache_data
def load_data(uploaded_file):
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)

    # Read Clean Matrix (falls back to first sheet if renamed)
    sheet_name = (
        "Option 2 - Clean Matrix"
        if "Option 2 - Clean Matrix" in wb.sheetnames
        else wb.sheetnames[0]
    )
    ws = wb[sheet_name]

    records = []
    # Data rows start at row 4; stop at Grand Total or blank
    for r in range(4, ws.max_row + 1):
        proj = ws.cell(r, 1).value
        if not proj or str(proj).strip().lower() == "grand total":
            break
        proj = str(proj).strip()

        for i, spec in enumerate(SPECS):
            req = ws.cell(r, 2 + i).value or 0
            ord_w = ws.cell(r, 12 + i).value or 0
            sp_w = ws.cell(r, 22 + i).value or 0
            otp_w = ws.cell(r, 32 + i).value or 0
            records.append(
                {
                    "Project": proj,
                    "Specification": spec,
                    "Tube Requirement": float(req),
                    "Ordered Weight": float(ord_w),
                    "Supply Pending Weight": float(sp_w),
                    "Order to Place": float(otp_w),
                }
            )

    df = pd.DataFrame(records)

    # Optional SSTP Breakdown tab
    df_sstp = pd.DataFrame()
    if "SSTP Breakdown" in wb.sheetnames:
        ws_s = wb["SSTP Breakdown"]
        sstp_rows = []
        for r in range(3, ws_s.max_row + 1):
            p = ws_s.cell(r, 1).value
            if not p or str(p).strip().lower().startswith("total"):
                break
            sstp_rows.append(
                {
                    "Project": str(p).strip(),
                    "Specification": str(ws_s.cell(r, 2).value or "").strip(),
                    "Ordered (Non-SSTP)": float(ws_s.cell(r, 3).value or 0),
                    "Ordered (SSTP)": float(ws_s.cell(r, 4).value or 0),
                    "Supply Pending (PO Pend)": float(ws_s.cell(r, 5).value or 0),
                    "Supply Pending (SSTP)": float(ws_s.cell(r, 6).value or 0),
                }
            )
        df_sstp = pd.DataFrame(sstp_rows)

    return df, df_sstp


st.title("Tube Ordering Status — Interactive Dashboard")
st.caption("Upload `Consolidated_Tube_Ordering_Status-v3.xlsx` to explore weights in MT.")

uploaded_file = st.file_uploader(
    "Upload Excel File (.xlsx)",
    type=["xlsx"],
)

if uploaded_file is None:
    st.info("Upload `Consolidated_Tube_Ordering_Status-v3.xlsx` above to load the charts.")
    st.stop()

df, df_sstp = load_data(uploaded_file)

# --- Sidebar Filters ---
st.sidebar.header("Filters")

all_projects = df["Project"].unique().tolist()
selected_projects = st.sidebar.multiselect(
    "Project",
    options=all_projects,
    default=all_projects,
)

selected_specs = st.sidebar.multiselect(
    "Specification",
    options=SPECS,
    default=SPECS,
)

selected_statuses = st.sidebar.multiselect(
    "Status",
    options=STATUS_COLS,
    default=STATUS_COLS,
)

if not selected_projects or not selected_specs or not selected_statuses:
    st.warning("Select at least one Project, Specification, and Status.")
    st.stop()

dff = df[
    df["Project"].isin(selected_projects) & df["Specification"].isin(selected_specs)
].copy()

# Long format for multi-status plotting
df_long = dff.melt(
    id_vars=["Project", "Specification"],
    value_vars=selected_statuses,
    var_name="Status",
    value_name="Weight (MT)",
)

# --- KPI Metrics ---
kpi_cols = st.columns(len(selected_statuses))
for col, status in zip(kpi_cols, selected_statuses):
    total_mt = dff[status].sum()
    col.metric(status, f"{total_mt:,.0f} MT")

st.divider()

# --- Row 1: Grouped Bar by Spec & Overall Status Mix ---
c1, c2 = st.columns([2, 1])

with c1:
    spec_agg = (
        df_long.groupby(["Specification", "Status"], as_index=False)["Weight (MT)"]
        .sum()
    )
    fig_spec = px.bar(
        spec_agg,
        x="Specification",
        y="Weight (MT)",
        color="Status",
        barmode="group",
        category_orders={"Specification": SPECS, "Status": STATUS_COLS},
        title="Weight by Specification & Status (MT)",
        color_discrete_map={
            "Tube Requirement": "#1E3A8A",
            "Ordered Weight": "#2563EB",
            "Supply Pending Weight": "#F59E0B",
            "Order to Place": "#EF4444",
        },
        text_auto=".0s",
    )
    fig_spec.update_layout(height=420, legend_title_text="")
    st.plotly_chart(fig_spec, use_container_width=True)

with c2:
    status_agg = df_long.groupby("Status", as_index=False)["Weight (MT)"].sum()
    fig_pie = px.pie(
        status_agg,
        names="Status",
        values="Weight (MT)",
        hole=0.45,
        title="Selected Status Share (MT)",
        color="Status",
        color_discrete_map={
            "Tube Requirement": "#1E3A8A",
            "Ordered Weight": "#2563EB",
            "Supply Pending Weight": "#F59E0B",
            "Order to Place": "#EF4444",
        },
    )
    fig_pie.update_layout(height=420, legend_title_text="")
    st.plotly_chart(fig_pie, use_container_width=True)

# --- Row 2: Project Stacked Bar & Heatmap ---
c3, c4 = st.columns([1.2, 1])

with c3:
    proj_agg = (
        df_long.groupby(["Project", "Status"], as_index=False)["Weight (MT)"]
        .sum()
    )
    fig_proj = px.bar(
        proj_agg,
        x="Weight (MT)",
        y="Project",
        color="Status",
        orientation="h",
        barmode="stack",
        title="Project-wise Breakdown (MT)",
        color_discrete_map={
            "Tube Requirement": "#1E3A8A",
            "Ordered Weight": "#2563EB",
            "Supply Pending Weight": "#F59E0B",
            "Order to Place": "#EF4444",
        },
    )
    fig_proj.update_layout(
        height=max(480, len(selected_projects) * 20),
        yaxis={"categoryorder": "total ascending"},
        legend_title_text="",
    )
    st.plotly_chart(fig_proj, use_container_width=True)

with c4:
    heat_status = st.selectbox(
        "Heatmap Metric",
        options=selected_statuses,
        index=min(2, len(selected_statuses) - 1),
    )
    heat_pivot = dff.pivot_table(
        index="Project",
        columns="Specification",
        values=heat_status,
        aggfunc="sum",
        fill_value=0,
    )
    ordered_cols = [s for s in SPECS if s in heat_pivot.columns]
    heat_pivot = heat_pivot[ordered_cols]

    fig_heat = px.imshow(
        heat_pivot,
        text_auto=".0f",
        aspect="auto",
        color_continuous_scale="YlOrRd",
        title=f"Heatmap: {heat_status} (MT)",
    )
    fig_heat.update_layout(height=max(480, len(selected_projects) * 20))
    st.plotly_chart(fig_heat, use_container_width=True)

# --- Optional Row 3: SSTP Split ---
if not df_sstp.empty:
    st.divider()
    st.subheader("SSTP vs. Non-SSTP Supply Pending")
    sstp_f = df_sstp[
        df_sstp["Project"].isin(selected_projects)
        & df_sstp["Specification"].isin(selected_specs)
    ]
    if not sstp_f.empty:
        sstp_agg = (
            sstp_f.groupby("Specification", as_index=False)[
                ["Supply Pending (PO Pend)", "Supply Pending (SSTP)"]
            ]
            .sum()
            .melt(id_vars="Specification", var_name="Type", value_name="Weight (MT)")
        )
        fig_sstp = px.bar(
            sstp_agg,
            x="Specification",
            y="Weight (MT)",
            color="Type",
            barmode="stack",
            title="Supply Pending: PO Pending vs. SSTP (MT)",
            color_discrete_map={
                "Supply Pending (PO Pend)": "#F59E0B",
                "Supply Pending (SSTP)": "#EAB308",
            },
        )
        st.plotly_chart(fig_sstp, use_container_width=True)
    else:
        st.caption("No SSTP records match the current filter selection.")

# --- Filtered Data Table ---
with st.expander("View Filtered Data Table"):
    st.dataframe(dff[["Project", "Specification"] + selected_statuses], use_container_width=True)



    req_tot = dff["Tube Requirement"].sum()
ord_tot = dff["Ordered Weight"].sum()
sp_tot = dff["Supply Pending Weight"].sum()
rec_tot = ord_tot - sp_tot
otp_tot = dff["Order to Place"].sum()

fig_wf = go.Figure(
    go.Waterfall(
        orientation="v",
        measure=["absolute", "relative", "relative", "total", "relative"],
        x=[
            "Tube Requirement",
            "Order to Place",
            "Supply Pending",
            "Receipts Complete",
            "Pending + To Place",
        ],
        y=[req_tot, -otp_tot, -sp_tot, rec_tot, sp_tot + otp_tot],
        text=[
            f"{req_tot:,.0f}",
            f"-{otp_tot:,.0f}",
            f"-{sp_tot:,.0f}",
            f"{rec_tot:,.0f}",
            f"{sp_tot + otp_tot:,.0f}",
        ],
        textposition="outside",
        decreasing={"marker": {"color": "#EF4444"}},
        increasing={"marker": {"color": "#2E7D32"}},
        totals={"marker": {"color": "#1E3A8A"}},
    )
)
fig_wf.update_layout(
    title="Procurement Balance Waterfall (MT)",
    yaxis_title="Weight (MT)",
    height=430,
)
st.plotly_chart(fig_wf, use_container_width=True)



df_open = dff.melt(
    id_vars=["Project", "Specification"],
    value_vars=["Supply Pending Weight", "Order to Place"],
    var_name="Open Status",
    value_name="Weight (MT)",
)
df_open = df_open[df_open["Weight (MT)"] > 0]

fig_tree = px.treemap(
    df_open,
    path=[px.Constant("All Open Tonnage"), "Open Status", "Specification", "Project"],
    values="Weight (MT)",
    color="Open Status",
    color_discrete_map={
        "Supply Pending Weight": "#F59E0B",
        "Order to Place": "#EF4444",
    },
    title="Open Tonnage Treemap (Supply Pending + Order to Place)",
)
fig_tree.update_layout(height=480)
st.plotly_chart(fig_tree, use_container_width=True)


sun_metric = st.selectbox("Sunburst Metric", options=STATUS_COLS, index=0)
df_sun = dff[dff[sun_metric] > 0]

fig_sun = px.sunburst(
    df_sun,
    path=["Specification", "Project"],
    values=sun_metric,
    color="Specification",
    title=f"Drill-Down Sunburst: {sun_metric} (MT)",
)
fig_sun.update_layout(height=500)
st.plotly_chart(fig_sun, use_container_width=True)



proj_risk = dff.groupby("Project", as_index=False)[STATUS_COLS].sum()

fig_bubble = px.scatter(
    proj_risk,
    x="Supply Pending Weight",
    y="Order to Place",
    size="Tube Requirement",
    color="Order to Place",
    text="Project",
    color_continuous_scale="Reds",
    size_max=45,
    title="Project Risk Matrix: Supply Pending vs. Order to Place (MT)",
)
fig_bubble.update_traces(textposition="top center", textfont_size=9)
fig_bubble.update_layout(height=500)
st.plotly_chart(fig_bubble, use_container_width=True)



ord_pct = (ord_tot / req_tot * 100) if req_tot > 0 else 0
rec_pct = (rec_tot / req_tot * 100) if req_tot > 0 else 0

g1, g2 = st.columns(2)
with g1:
    fig_g1 = go.Figure(
        go.Indicator(
            mode="gauge+number",
            value=ord_pct,
            number={"suffix": "%", "valueformat": ".1f"},
            title={"text": "Ordering Progress (% of Requirement)"},
            gauge={
                "axis": {"range": [0, 100]},
                "bar": {"color": "#2563EB"},
                "steps": [
                    {"range": [0, 60], "color": "#FEE2E2"},
                    {"range": [60, 85], "color": "#FEF3C7"},
                    {"range": [85, 100], "color": "#DCFCE7"},
                ],
            },
        )
    )
    fig_g1.update_layout(height=300)
    st.plotly_chart(fig_g1, use_container_width=True)

with g2:
    fig_g2 = go.Figure(
        go.Indicator(
            mode="gauge+number",
            value=rec_pct,
            number={"suffix": "%", "valueformat": ".1f"},
            title={"text": "Receipts Progress (% of Requirement)"},
            gauge={
                "axis": {"range": [0, 100]},
                "bar": {"color": "#2E7D32"},
                "steps": [
                    {"range": [0, 50], "color": "#FEE2E2"},
                    {"range": [50, 80], "color": "#FEF3C7"},
                    {"range": [80, 100], "color": "#DCFCE7"},
                ],
            },
        )
    )
    fig_g2.update_layout(height=300)
    st.plotly_chart(fig_g2, use_container_width=True)



    fig_funnel = go.Figure(
    go.Funnel(
        y=["Tube Requirement", "Ordered Weight", "Receipts Complete"],
        x=[req_tot, ord_tot, rec_tot],
        textinfo="value+percent initial",
        marker={"color": ["#1E3A8A", "#2563EB", "#2E7D32"]},
    )
)
fig_funnel.update_layout(title="Procurement Conversion Funnel (MT)", height=360)
st.plotly_chart(fig_funnel, use_container_width=True)




pareto_df = (
    dff.assign(Open=dff["Supply Pending Weight"] + dff["Order to Place"])
    .groupby("Project", as_index=False)["Open"]
    .sum()
    .sort_values("Open", ascending=False)
)
pareto_df = pareto_df[pareto_df["Open"] > 0].copy()
pareto_df["Cum %"] = pareto_df["Open"].cumsum() / pareto_df["Open"].sum() * 100

fig_pareto = go.Figure()
fig_pareto.add_bar(
    x=pareto_df["Project"],
    y=pareto_df["Open"],
    name="Open Weight (MT)",
    marker_color="#EF4444",
)
fig_pareto.add_scatter(
    x=pareto_df["Project"],
    y=pareto_df["Cum %"],
    name="Cumulative %",
    yaxis="y2",
    mode="lines+markers",
    line=dict(color="#1E3A8A", width=2.5),
)
fig_pareto.add_hline(
    y=80,
    yref="y2",
    line_dash="dash",
    line_color="#64748B",
    annotation_text="80% Threshold",
)
fig_pareto.update_layout(
    title="Pareto Chart: Projects Driving 80% of Open Tonnage (MT)",
    yaxis=dict(title="Open Weight (MT)"),
    yaxis2=dict(
        title="Cumulative %",
        overlaying="y",
        side="right",
        range=[0, 105],
    ),
    height=460,
    legend=dict(orientation="h", y=1.12),
)
st.plotly_chart(fig_pareto, use_container_width=True)



spec_gap = dff.groupby("Specification", as_index=False)[STATUS_COLS].sum()
spec_gap["Receipts"] = spec_gap["Ordered Weight"] - spec_gap["Supply Pending Weight"]
spec_gap["Specification"] = pd.Categorical(
    spec_gap["Specification"], categories=SPECS, ordered=True
)
spec_gap = spec_gap.sort_values("Specification")

fig_dumb = go.Figure()
# Connecting gap lines (Receipts -> Requirement)
for _, row in spec_gap.iterrows():
    fig_dumb.add_trace(
        go.Scatter(
            x=[row["Receipts"], row["Tube Requirement"]],
            y=[row["Specification"], row["Specification"]],
            mode="lines",
            line=dict(color="#CBD5E1", width=4),
            showlegend=False,
            hoverinfo="skip",
        )
    )

fig_dumb.add_scatter(
    x=spec_gap["Receipts"],
    y=spec_gap["Specification"],
    mode="markers",
    name="Receipts Complete",
    marker=dict(color="#2E7D32", size=12),
)
fig_dumb.add_scatter(
    x=spec_gap["Ordered Weight"],
    y=spec_gap["Specification"],
    mode="markers",
    name="Ordered Weight",
    marker=dict(color="#2563EB", size=12),
)
fig_dumb.add_scatter(
    x=spec_gap["Tube Requirement"],
    y=spec_gap["Specification"],
    mode="markers",
    name="Tube Requirement",
    marker=dict(color="#1E3A8A", size=12, symbol="diamond"),
)
fig_dumb.update_layout(
    title="Specification Gap Analysis: Receipts vs. Ordered vs. Requirement (MT)",
    xaxis_title="Weight (MT)",
    height=460,
    legend=dict(orientation="h", y=1.12),
)
st.plotly_chart(fig_dumb, use_container_width=True)


radar_df = (
    dff.groupby("Specification", as_index=False)[STATUS_COLS]
    .sum()
    .set_index("Specification")
    .reindex([s for s in SPECS if s in dff["Specification"].unique()])
    .reset_index()
)

fig_radar = go.Figure()
radar_colors = {
    "Tube Requirement": "#1E3A8A",
    "Ordered Weight": "#2563EB",
    "Supply Pending Weight": "#F59E0B",
    "Order to Place": "#EF4444",
}
for status in selected_statuses:
    fig_radar.add_trace(
        go.Scatterpolar(
            r=radar_df[status],
            theta=radar_df["Specification"],
            fill="toself",
            name=status,
            opacity=0.65,
            line=dict(color=radar_colors[status]),
        )
    )
fig_radar.update_layout(
    polar=dict(radialaxis=dict(visible=True)),
    title="Specification Footprint Radar (MT)",
    height=480,
)
st.plotly_chart(fig_radar, use_container_width=True)



if not df_sstp.empty:
    sstp_proj = (
        df_sstp[
            df_sstp["Project"].isin(selected_projects)
            & df_sstp["Specification"].isin(selected_specs)
        ]
        .groupby("Project", as_index=False)["Supply Pending (SSTP)"]
        .sum()
        .sort_values("Supply Pending (SSTP)", ascending=True)
    )
    sstp_proj = sstp_proj[sstp_proj["Supply Pending (SSTP)"] > 0]

    fig_lol = go.Figure()
    for _, row in sstp_proj.iterrows():
        fig_lol.add_trace(
            go.Scatter(
                x=[0, row["Supply Pending (SSTP)"]],
                y=[row["Project"], row["Project"]],
                mode="lines",
                line=dict(color="#EAB308", width=3),
                showlegend=False,
                hoverinfo="skip",
            )
        )
    fig_lol.add_scatter(
        x=sstp_proj["Supply Pending (SSTP)"],
        y=sstp_proj["Project"],
        mode="markers+text",
        text=sstp_proj["Supply Pending (SSTP)"].apply(lambda v: f"{v:,.0f}"),
        textposition="middle right",
        marker=dict(color="#CA8A04", size=11),
        name="SSTP Pending (MT)",
    )
    fig_lol.update_layout(
        title="SSTP Supply Pending by Project (Lollipop View, MT)",
        xaxis_title="SSTP Pending Weight (MT)",
        height=max(420, len(sstp_proj) * 24),
        showlegend=False,
    )
    st.plotly_chart(fig_lol, use_container_width=True)



    par_df = dff.groupby("Project", as_index=False)[STATUS_COLS].sum()
fig_par = px.parallel_coordinates(
    par_df,
    dimensions=STATUS_COLS,
    color="Order to Place",
    color_continuous_scale="Tealrose",
    title="Parallel Coordinates: Project Comparison Across All 4 Statuses",
)
fig_par.update_layout(height=420)
st.plotly_chart(fig_par, use_container_width=True)

