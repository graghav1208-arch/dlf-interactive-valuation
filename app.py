from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook


st.set_page_config(
    page_title="DLF Valuation | SOTP & DCF",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

ROOT = Path(__file__).resolve().parent
MODEL_PATH = ROOT / "DLF_Valuation_Model_LinkedIn_Edition.xlsx"

COLORS = {
    "ink": "#202622",
    "forest": "#285943",
    "sage": "#8DAA91",
    "gold": "#B88A44",
    "cream": "#F6F2E8",
    "paper": "#FCFBF7",
    "rust": "#A55A3A",
    "muted": "#667069",
}

st.markdown(
    f"""
    <style>
      .stApp {{ background: {COLORS['paper']}; color: {COLORS['ink']}; }}
      [data-testid="stSidebar"] {{ background: #EEE9DD; border-right: 1px solid #D8D0C0; }}
      .block-container {{ padding-top: 4.6rem; padding-bottom: 4rem; max-width: 1380px; }}
      h1, h2, h3 {{ color: {COLORS['ink']}; letter-spacing: -0.025em; }}
      h1 {{ font-size: 2.55rem !important; font-weight: 650 !important; }}
      h2 {{ margin-top: 1.2rem !important; }}
      [data-testid="stMetric"] {{
        background: white; border: 1px solid #DDD7CA; border-radius: 4px;
        padding: 1rem 1.1rem; box-shadow: none;
      }}
      [data-testid="stMetricLabel"] {{ color: #4D5851 !important; font-weight: 600; }}
      [data-testid="stMetricValue"] {{ color: {COLORS['ink']}; }}
      .eyebrow {{ color: {COLORS['forest']}; font-size: .78rem; font-weight: 700;
        letter-spacing: .15em; text-transform: uppercase; margin-bottom: .3rem; }}
      .subhead {{ color: {COLORS['muted']}; font-size: 1.02rem; max-width: 880px; margin-bottom: 1.4rem; }}
      .callout {{ border-left: 4px solid {COLORS['gold']}; background: {COLORS['cream']};
        padding: .9rem 1.1rem; margin: .8rem 0 1.2rem; color: {COLORS['ink']}; }}
      .small-note {{ color: {COLORS['muted']}; font-size: .82rem; }}
      .stTabs [data-baseweb="tab-list"] {{ gap: 1.2rem; }}
      .stTabs [data-baseweb="tab"] {{ padding-left: 0; padding-right: 0; }}
      div.stButton > button, div.stDownloadButton > button {{
        border-radius: 3px; border-color: {COLORS['forest']}; color: {COLORS['forest']};
      }}
      [data-testid="stSidebar"] * {{ color: {COLORS['ink']} !important; }}
      [data-testid="stSidebar"] label,
      [data-testid="stSidebar"] p,
      [data-testid="stSidebar"] span {{ color: #354039 !important; }}
      [data-testid="stSidebar"] [role="radiogroup"] label {{ color: #FFFFFF !important; }}
      [data-testid="stSidebar"] button {{ color: {COLORS['ink']} !important; }}
      [data-testid="stSidebar"] [data-testid="stDownloadButton"] button {{
        background: {COLORS['forest']} !important; border-color: {COLORS['forest']} !important;
        color: #FFFFFF !important; font-weight: 650;
      }}
      .driver-card {{ background: #FFFFFF; border: 1px solid #DDD7CA; border-top: 3px solid {COLORS['forest']};
        padding: .9rem 1rem; min-height: 118px; }}
      .driver-title {{ color: {COLORS['muted']}; font-size: .76rem; font-weight: 700;
        letter-spacing: .08em; text-transform: uppercase; }}
      .driver-value {{ color: {COLORS['ink']}; font-size: 1.35rem; font-weight: 700; margin: .25rem 0; }}
      .driver-note {{ color: {COLORS['muted']}; font-size: .82rem; line-height: 1.35; }}
      hr {{ border-color: #DED8CB; }}
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner=False)
def load_model(path: str) -> dict:
    wb = load_workbook(path, data_only=True, read_only=True)
    a = wb["Assumptions & WACC"]
    sc = wb["Scenario Analysis"]
    sotp = wb["SOTP Valuation"]
    hist = wb["Historical Data"]

    years = [sc.cell(26, c).value for c in range(2, 9)]
    scenario_rows = {
        "Bear": {"revenue": 27, "ebitda": 31, "fcff": 38},
        "Base": {"revenue": 54, "ebitda": 58, "fcff": 65},
        "Bull": {"revenue": 81, "ebitda": 85, "fcff": 92},
    }
    scenario_defaults = {
        "Bear": {"wacc": float(a["B48"].value), "growth": float(a["C48"].value), "haircut": float(sotp["F7"].value)},
        "Base": {"wacc": float(a["B49"].value), "growth": float(a["C49"].value), "haircut": float(sotp["G7"].value)},
        "Bull": {"wacc": float(a["B50"].value), "growth": float(a["C50"].value), "haircut": float(sotp["H7"].value)},
    }
    scenarios = {}
    for name, rows in scenario_rows.items():
        revenue = np.array([sc.cell(rows["revenue"], c).value for c in range(2, 9)], dtype=float)
        ebitda = np.array([sc.cell(rows["ebitda"], c).value for c in range(2, 9)], dtype=float)
        fcff = np.array([sc.cell(rows["fcff"], c).value for c in range(2, 9)], dtype=float)
        scenarios[name] = {"revenue": revenue, "ebitda": ebitda, "fcff": fcff}

    historical_years = [hist.cell(62, c).value for c in range(2, 7)]
    historical = {
        "years": historical_years,
        "revenue": [hist.cell(63, c).value for c in range(2, 7)],
        "profit": [hist.cell(73, c).value for c in range(2, 7)],
    }
    return {
        "years": years,
        "scenarios": scenarios,
        "defaults": scenario_defaults,
        "market_price": float(a["B5"].value),
        "shares": float(a["B8"].value),
        "gav": float(sotp["B7"].value),
        "dccdl_net_debt": float(sotp["B17"].value),
        "ownership": float(sotp["B12"].value),
        "cash": float(sotp["C31"].value),
        "investments": float(sotp["C32"].value),
        "debt": float(sotp["C33"].value),
        "historical": historical,
    }


def development_value(fcff: np.ndarray, wacc: float, growth: float) -> tuple[float, float, float]:
    periods = np.arange(1, len(fcff) + 1)
    pv_explicit = float(np.sum(fcff / (1 + wacc) ** periods))
    terminal = float(fcff[-1] * (1 + growth) / (wacc - growth))
    pv_terminal = float(terminal / (1 + wacc) ** len(fcff))
    return pv_explicit, pv_terminal, pv_explicit + pv_terminal


def calculate(model: dict, scenario: str, wacc: float, growth: float, haircut: float) -> dict:
    fcff = model["scenarios"][scenario]["fcff"]
    explicit, terminal, development = development_value(fcff, wacc, growth)
    adjusted_gav = model["gav"] * (1 - haircut)
    dccdl_equity = adjusted_gav - model["dccdl_net_debt"]
    dlf_stake = dccdl_equity * model["ownership"]
    equity = development + dlf_stake + model["cash"] + model["investments"] - model["debt"]
    per_share = equity / model["shares"]
    return {
        "explicit": explicit,
        "terminal": terminal,
        "development": development,
        "dccdl_stake": dlf_stake,
        "equity": equity,
        "per_share": per_share,
        "upside": per_share / model["market_price"] - 1,
        "terminal_share": terminal / development,
    }


def money(value: float, decimals: int = 0) -> str:
    return f"₹{value:,.{decimals}f} Cr"


def chart_layout(fig, height=380):
    fig.update_layout(
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=COLORS["ink"], family="Arial"),
        margin=dict(l=10, r=10, t=48, b=10),
        legend_title_text="",
        legend=dict(font=dict(color=COLORS["ink"], size=12), bgcolor="rgba(0,0,0,0)"),
        hoverlabel=dict(bgcolor="white"),
    )
    fig.update_xaxes(showgrid=False, linecolor="#D8D0C0")
    fig.update_yaxes(gridcolor="#E7E1D5", zerolinecolor="#CFC7B8")
    return fig


model = load_model(str(MODEL_PATH))

with st.sidebar:
    st.markdown("### Valuation controls")
    scenario = st.segmented_control("Operating scenario", ["Bear", "Base", "Bull"], default="Base")
    defaults = model["defaults"][scenario]
    use_defaults = st.toggle("Use scenario assumptions", value=True)
    if use_defaults:
        wacc = defaults["wacc"]
        growth = defaults["growth"]
        haircut = defaults["haircut"]
        st.caption(f"WACC {wacc:.2%}  ·  Terminal growth {growth:.2%}  ·  GAV haircut {haircut:.1%}")
    else:
        wacc = st.slider("WACC", 0.095, 0.155, defaults["wacc"], 0.001, format="%.3f")
        growth = st.slider("Terminal growth", 0.025, 0.065, defaults["growth"], 0.001, format="%.3f")
        haircut = st.slider("DCCDL GAV haircut", 0.0, 0.20, defaults["haircut"], 0.01, format="%.2f")
    if growth >= wacc:
        st.error("Terminal growth must remain below WACC.")
        st.stop()
    st.divider()
    st.markdown("**Model scope**")
    st.caption("Development business DCF plus DLF's 66.67% economic interest in DCCDL. Future land-bank monetisation is not explicitly valued.")
    with open(MODEL_PATH, "rb") as file:
        st.download_button("Download Excel model", file, MODEL_PATH.name, use_container_width=True)

result = calculate(model, scenario, wacc, growth, haircut)

st.markdown('<div class="eyebrow">Equity research project</div>', unsafe_allow_html=True)
st.title("DLF Limited — Interactive Valuation")
st.markdown(
    '<div class="subhead">A scenario-led SOTP framework combining a seven-year development-business DCF with a GAV-based valuation of DLF’s stake in DCCDL.</div>',
    unsafe_allow_html=True,
)

tabs = st.tabs(["Valuation", "Scenario explorer", "Operating forecast", "Sensitivity", "Methodology"])

with tabs[0]:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Modelled value / share", f"₹{result['per_share']:,.2f}")
    c2.metric("Market price", f"₹{model['market_price']:,.2f}")
    c3.metric("Upside / (downside)", f"{result['upside']:.1%}")
    c4.metric("Equity value", money(result["equity"]))

    if result["per_share"] < model["market_price"]:
        st.markdown(
            f'<div class="callout"><b>{scenario} case:</b> the explicit model produces ₹{result["per_share"]:,.2f} per share, below the ₹{model["market_price"]:,.2f} market price. The gap should not be read automatically as mispricing because future launches, land-bank monetisation and other optionality sit outside the explicit forecast.</div>',
            unsafe_allow_html=True,
        )

    st.markdown("### What drives this case")
    forecast = model["scenarios"][scenario]
    fy27_margin = forecast["ebitda"][0] / forecast["revenue"][0]
    market_gap = model["market_price"] - result["per_share"]
    d1, d2, d3, d4 = st.columns(4)
    driver_items = [
        (d1, "FY27E development revenue", f"₹{forecast['revenue'][0]:,.0f} Cr", "Booking-led revenue recognition assumption"),
        (d2, "FY27E EBITDA margin", f"{fy27_margin:.1%}", "Starting development-business operating margin"),
        (d3, "Discount rate / terminal growth", f"{wacc:.1%} / {growth:.1%}", "Primary DCF valuation assumptions"),
        (d4, "Market value above model", f"₹{market_gap:,.2f}/share", "Value not captured by the explicit forecast"),
    ]
    for col, title, value, note in driver_items:
        col.markdown(
            f'<div class="driver-card"><div class="driver-title">{title}</div><div class="driver-value">{value}</div><div class="driver-note">{note}</div></div>',
            unsafe_allow_html=True,
        )

    left, right = st.columns([1.15, 1])
    with left:
        bridge = pd.DataFrame({
            "Component": ["Development DCF", "DLF stake in DCCDL", "Cash", "Investments", "Debt"],
            "Value": [result["development"], result["dccdl_stake"], model["cash"], model["investments"], -model["debt"]],
        })
        fig = px.bar(bridge, x="Component", y="Value", title="Equity value bridge", text_auto=".3s",
                     color="Component", color_discrete_sequence=[COLORS["forest"], COLORS["sage"], COLORS["gold"], "#D2B47A", COLORS["rust"]])
        fig.update_traces(textposition="outside", hovertemplate="%{x}<br>₹%{y:,.0f} Cr<extra></extra>")
        fig.update_yaxes(title="₹ crore")
        st.plotly_chart(chart_layout(fig), use_container_width=True)
    with right:
        dcf = pd.DataFrame({"Component": ["Explicit forecast", "Terminal value"], "Value": [result["explicit"], result["terminal"]]})
        fig = px.pie(dcf, names="Component", values="Value", hole=.57, title="Development DCF composition",
                     color_discrete_sequence=[COLORS["forest"], COLORS["gold"]])
        fig.update_traces(textinfo="label+percent", hovertemplate="%{label}<br>₹%{value:,.0f} Cr<extra></extra>")
        st.plotly_chart(chart_layout(fig), use_container_width=True)

with tabs[1]:
    st.markdown("### Scenario valuation range")
    st.caption("Each case changes the operating forecast, WACC, terminal growth and DCCDL valuation haircut together. These are coherent cases, not isolated sensitivities.")
    scenario_results = []
    for name in ["Bear", "Base", "Bull"]:
        d = model["defaults"][name]
        r = calculate(model, name, d["wacc"], d["growth"], d["haircut"])
        scenario_results.append({"Scenario": name, "Value / share": r["per_share"], "Market price": model["market_price"], "Development EV": r["development"], "DCCDL stake": r["dccdl_stake"]})
    sd = pd.DataFrame(scenario_results)
    fig = go.Figure()
    fig.add_bar(x=sd["Scenario"], y=sd["Value / share"], name="Modelled value", marker_color=[COLORS["rust"], COLORS["forest"], COLORS["sage"]], text=sd["Value / share"].map(lambda x: f"₹{x:,.2f}"), textposition="outside")
    fig.add_scatter(x=sd["Scenario"], y=sd["Market price"], name="Market price", mode="lines+markers", line=dict(color=COLORS["gold"], width=3))
    fig.update_yaxes(title="₹ per share")
    st.plotly_chart(chart_layout(fig, 430), use_container_width=True)
    display = sd.copy()
    display["Value / share"] = display["Value / share"].map(lambda x: f"₹{x:,.2f}")
    display["Market price"] = display["Market price"].map(lambda x: f"₹{x:,.2f}")
    display["Development EV"] = display["Development EV"].map(lambda x: f"₹{x:,.0f} Cr")
    display["DCCDL stake"] = display["DCCDL stake"].map(lambda x: f"₹{x:,.0f} Cr")
    st.dataframe(display, hide_index=True, use_container_width=True)

with tabs[2]:
    st.markdown(f"### {scenario} operating forecast")
    st.caption("Revenue is derived from sales-booking assumptions and recognition rates. EBITDA margins reflect the expected project and delivery mix.")
    data = model["scenarios"][scenario]
    forecast = pd.DataFrame({"Year": model["years"], "Revenue": data["revenue"], "EBITDA": data["ebitda"], "FCFF": data["fcff"]})
    forecast["EBITDA margin"] = forecast["EBITDA"] / forecast["Revenue"]
    left, right = st.columns([1.35, 1])
    with left:
        melted = forecast.melt(id_vars="Year", value_vars=["Revenue", "EBITDA", "FCFF"], var_name="Measure", value_name="₹ Cr")
        fig = px.line(melted, x="Year", y="₹ Cr", color="Measure", markers=True, title=f"{scenario} operating trajectory",
                      color_discrete_map={"Revenue": COLORS["forest"], "EBITDA": COLORS["gold"], "FCFF": COLORS["sage"]})
        st.plotly_chart(chart_layout(fig), use_container_width=True)
    with right:
        fig = px.area(forecast, x="Year", y="EBITDA margin", title="EBITDA margin", markers=True, color_discrete_sequence=[COLORS["forest"]])
        fig.update_yaxes(tickformat=".0%", range=[0, max(forecast["EBITDA margin"]) * 1.25])
        st.plotly_chart(chart_layout(fig), use_container_width=True)
    formatted = forecast.copy()
    for col in ["Revenue", "EBITDA", "FCFF"]:
        formatted[col] = formatted[col].map(lambda x: f"₹{x:,.0f} Cr")
    formatted["EBITDA margin"] = formatted["EBITDA margin"].map(lambda x: f"{x:.1%}")
    st.dataframe(formatted, hide_index=True, use_container_width=True)

with tabs[3]:
    st.markdown("### Development DCF sensitivity")
    st.caption(f"Uses the {scenario.lower()} operating-case FCFF profile. Values are development-business EV per DLF share; DCCDL and balance-sheet items are excluded.")
    wacc_range = np.linspace(max(0.085, wacc - 0.02), wacc + 0.02, 5)
    growth_range = np.linspace(max(0.015, growth - 0.02), growth + 0.02, 5)
    matrix = []
    for wr in wacc_range:
        row = []
        for gr in growth_range:
            if gr >= wr:
                row.append(np.nan)
            else:
                _, _, ev = development_value(model["scenarios"][scenario]["fcff"], wr, gr)
                row.append(ev / model["shares"])
        matrix.append(row)
    fig = px.imshow(
        np.array(matrix),
        x=[f"{x:.1%}" for x in growth_range],
        y=[f"{x:.1%}" for x in wacc_range],
        text_auto=".1f",
        labels={"x": "Terminal growth", "y": "WACC", "color": "₹ / share"},
        color_continuous_scale=[[0, "#EFE5D8"], [.5, COLORS["sage"]], [1, COLORS["forest"]]],
        aspect="auto",
    )
    fig.update_layout(height=470, paper_bgcolor="rgba(0,0,0,0)", font=dict(color=COLORS["ink"]), margin=dict(l=20, r=20, t=25, b=20))
    st.plotly_chart(fig, use_container_width=True)

with tabs[4]:
    left, right = st.columns([1.15, 1])
    with left:
        st.markdown("### Valuation framework")
        st.markdown("""
        **Development business**  
        Seven-year FCFF forecast discounted at the scenario WACC. Terminal value uses the Gordon growth method.

        **DCCDL**  
        Disclosed gross asset value is adjusted by a scenario haircut, reduced by audited net debt and multiplied by DLF's 66.67% ownership.

        **Equity bridge**  
        Development EV + DLF stake in DCCDL + eligible cash + investments − DLF debt.
        """)
    with right:
        st.markdown("### Boundaries")
        st.markdown("""
        - Future land-bank monetisation is not explicitly modelled.
        - Revenue is calibrated to bookings and recognition rates, not individual projects.
        - DCCDL uses disclosed GAV rather than a separate asset-level DCF.
        - The result is a scenario-based valuation, not a price target or investment recommendation.
        """)
    st.divider()
    st.markdown("### Current model conclusion")
    st.markdown(
        f"The explicit {scenario.lower()} case produces **₹{result['per_share']:,.2f} per share** versus a market price of **₹{model['market_price']:,.2f}**. "
        "The difference represents expectations for future launches, land-bank monetisation and optionality that are not explicitly forecast. It is therefore not sufficient, by itself, to conclude that the stock is overvalued."
    )
    st.divider()
    h = model["historical"]
    history = pd.DataFrame({"Year": h["years"], "Revenue": h["revenue"], "Net profit": h["profit"]})
    fig = px.bar(history, x="Year", y=["Revenue", "Net profit"], barmode="group", title="Historical financial context",
                 color_discrete_sequence=[COLORS["forest"], COLORS["gold"]])
    st.plotly_chart(chart_layout(fig), use_container_width=True)

st.divider()
st.markdown('<div class="small-note">Educational valuation project based on publicly available information. Figures are in ₹ crore unless otherwise stated.</div>', unsafe_allow_html=True)
