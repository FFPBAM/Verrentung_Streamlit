"""
Verrentungs_code_streamlit.py

Flexible engine for:
    reading MSCI World + REXP + CPI from an Excel file
    building nominal and real return series with optional fees
    constructing a portfolio return series from configurable weights
    running a constant-withdrawal simulation with configurable rate and horizon
    modelling capital gains tax on realised gains via a cost-basis approach
    producing charts (fan chart, success curve, distribution)
    exporting all historical cohort paths and a cohort summary table

All important scenario parameters are configured once in the SCENARIO SETTINGS
section below.

This file contains both:
    1) The full engine (functions + plotting helpers)
    2) A Streamlit front-end (no separate engine file required)

VARIANTE B (IMPORTIERBAR FÜR TESTS):
    Der komplette Streamlit-Code ist in run_app() gekapselt.
    Beim Import (z.B. durch pytest) wird die UI NICHT ausgeführt.

Run with:
    streamlit run Verrentungs_code_streamlit.py
"""

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Optional

from matplotlib.ticker import FuncFormatter
from matplotlib.figure import Figure
from matplotlib.backends.backend_pdf import PdfPages

import pandas as pd
import matplotlib.pyplot as plt
import numpy as np

import streamlit as st
import io

st.markdown("""
<style>
@media print {
    /* Hide Streamlit chrome */
    [data-testid="stSidebar"],
    header,
    footer,
    .stDeployButton,
    #MainMenu {
        display: none !important;
    }

    html, body {
        margin: 0 !important;
        padding: 0 !important;
        width: 210mm !important;
        height: 297mm !important;
        overflow: hidden !important;
        background: white !important;
        color: black !important;
        font-size: 9pt !important;
    }

    [data-testid="stAppViewContainer"],
    .main,
    .block-container {
        margin: 0 !important;
        padding: 0.2cm 0.4cm !important;
        max-width: 100% !important;
        width: 100% !important;
        overflow: hidden !important;
        background: white !important;
    }

    h1, h2, h3, h4, h5, h6 {
        margin-top: 0.2rem !important;
        margin-bottom: 0.2rem !important;
        line-height: 1.1 !important;
    }

    p, div, label, span {
        margin-top: 0 !important;
        margin-bottom: 0 !important;
        line-height: 1.1 !important;
    }

    [data-testid="stHorizontalBlock"] {
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        gap: 0.4rem !important;
    }

    [data-testid="column"] {
        flex: 1 1 0 !important;
        min-width: 0 !important;
        width: auto !important;
    }

    [data-testid="stMetric"] {
        padding: 0 !important;
        margin: 0 !important;
    }

    [data-testid="stMetricLabel"] {
        font-size: 7pt !important;
        line-height: 1.0 !important;
        margin: 0 !important;
    }

    [data-testid="stMetricValue"] {
        font-size: 10pt !important;
        line-height: 1.0 !important;
        white-space: nowrap !important;
        margin: 0 !important;
    }

    [data-testid="stVerticalBlock"] > div {
        padding-top: 0 !important;
        padding-bottom: 0 !important;
        margin-top: 0 !important;
        margin-bottom: 0 !important;
    }

    button, input, textarea, select {
        display: none !important;
    }

    [role="tablist"] {
        display: none !important;
    }

    canvas, img, svg {
        max-width: 100% !important;
        max-height: 150mm !important;
        height: auto !important;
        page-break-inside: avoid !important;
        break-inside: avoid !important;
    }

    [data-testid="stImage"],
    [data-testid="stPlotlyChart"],
    [data-testid="stVegaLiteChart"],
    iframe,
    figure {
        margin: 0 !important;
        padding: 0 !important;
        page-break-inside: avoid !important;
        break-inside: avoid !important;
        max-height: 150mm !important;
    }

    body {
        zoom: 1 !important;
    }

    @page {
        size: A4 portrait;
        margin: 0.5cm;
    }

    * {
        page-break-before: avoid !important;
        page-break-after: avoid !important;
        page-break-inside: avoid !important;
        break-before: avoid !important;
        break-after: avoid !important;
        break-inside: avoid !important;
        box-sizing: border-box !important;
    }
}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# SCENARIO SETTINGS (ADJUST HERE)
# ---------------------------------------------------------------------------

DATA_FILE = Path("Daten Verrentung_EUR.xlsx")

PORTFOLIO_WEIGHTS = {
    "msci_world": 0.60,
    "rexp": 0.35,
    "Gold": 0.05,
}

ANNUAL_FEE = 0.0184
APPLY_FEES = True

CAPITAL_GAINS_TAX_RATE = 0.25
APPLY_TAX = True

USE_INFLATION = True

WITHDRAWAL_RATE = 0.05
INITIAL_WEALTH = 1_000_000.0
HORIZON_YEARS = 30
PERIODS_PER_YEAR = 12

SUCCESS_RATE_MIN = 0.02
SUCCESS_RATE_MAX = 0.08
SUCCESS_RATE_STEP = 0.0025


# ---------------------------------------------------------------------------
# CONFIGURATION DATACLASSES
# ---------------------------------------------------------------------------

@dataclass
class DataConfig:
    excel_path: Path
    sheet_name: str = "Import_Daten"
    date_column: str = "Dates"
    cpi_column: str = "Inflation DE"
    asset_columns: Dict[str, str] = field(
        default_factory=lambda: {
            "msci_world": "NDDUWI Index",
            "rexp": "REXP Index",
            "Gold": "Gold",
        }
    )


@dataclass
class PortfolioConfig:
    name: str
    weights: Dict[str, float]
    annual_fee: float = 0.0
    use_fees: bool = True
    use_inflation: bool = True


@dataclass
class SimulationConfig:
    annual_withdrawal_rate: float = 0.04
    initial_wealth: float = 100.0
    periods_per_year: int = 12
    horizon_years: Optional[int] = 30


# ---------------------------------------------------------------------------
# DATA LOADING AND NOMINAL RETURNS
# ---------------------------------------------------------------------------

def load_market_data(cfg: DataConfig) -> pd.DataFrame:
    df = pd.read_excel(cfg.excel_path, sheet_name=cfg.sheet_name)
    df[cfg.date_column] = pd.to_datetime(df[cfg.date_column])
    df = df.set_index(cfg.date_column).sort_index()

    cols = {}
    for asset_name, col_name in cfg.asset_columns.items():
        if col_name not in df.columns:
            raise KeyError(f"Column {col_name!r} for asset {asset_name!r} not found")
        cols[asset_name] = df[col_name]

    if cfg.cpi_column not in df.columns:
        raise KeyError(f"CPI column {cfg.cpi_column!r} not found")
    cols["cpi"] = df[cfg.cpi_column]

    panel = pd.DataFrame(cols).dropna()
    return panel


def compute_nominal_returns(panel: pd.DataFrame) -> pd.DataFrame:
    asset_names = [c for c in panel.columns if c != "cpi"]
    asset_levels = panel[asset_names]
    rets = asset_levels.pct_change().dropna()

    cpi = panel["cpi"].pct_change().dropna()
    cpi = cpi.reindex(rets.index)

    result = rets.copy()
    result["inflation"] = cpi
    return result


# ---------------------------------------------------------------------------
# FEES AND REAL RETURNS
# ---------------------------------------------------------------------------

def apply_annual_fee_to_returns(
    rets: pd.DataFrame,
    annual_fee: float,
    asset_cols=None,
) -> pd.DataFrame:
    if asset_cols is None:
        asset_cols = [c for c in rets.columns if c != "inflation"]

    monthly_fee = 1.0 - (1.0 - annual_fee) ** (1.0 / 12.0)
    out = rets.copy()

    for col in asset_cols:
        if col == "inflation":
            continue
        gross = 1.0 + out[col]
        out[col + "_net"] = gross * (1.0 - monthly_fee) - 1.0

    return out


def make_real_returns(rets: pd.DataFrame, use_net: bool = False) -> pd.DataFrame:
    infl = rets["inflation"]
    base_cols = []

    for col in rets.columns:
        if col == "inflation":
            continue
        is_net = col.endswith("_net")
        if use_net and is_net:
            base_cols.append(col)
        elif (not use_net) and (not is_net):
            base_cols.append(col)

    real = {}
    for col in base_cols:
        r = rets[col]
        base_name = col.replace("_net", "")
        suffix = "_real_net" if col.endswith("_net") else "_real"
        real_name = base_name + suffix
        real[real_name] = (1.0 + r) / (1.0 + infl) - 1.0

    return pd.DataFrame(real, index=rets.index)


# ---------------------------------------------------------------------------
# PORTFOLIO CONSTRUCTION
# ---------------------------------------------------------------------------

def build_portfolio_returns(
    rets: pd.DataFrame,
    weights: Dict[str, float],
    use_net: bool,
    use_real: bool,
    portfolio_name: str,
) -> pd.Series:
    columns_to_use: Dict[str, float] = {}

    for asset, w in weights.items():
        if use_real and use_net:
            col = f"{asset}_real_net"
        elif use_real and not use_net:
            col = f"{asset}_real"
        elif (not use_real) and use_net:
            col = f"{asset}_net"
        else:
            col = asset

        if col not in rets.columns:
            raise KeyError(f"Expected column {col!r} for asset {asset!r} not found")
        columns_to_use[col] = w

    port = pd.Series(0.0, index=rets.index, name=portfolio_name)
    for col, w in columns_to_use.items():
        port = port + w * rets[col]

    return port


def prepare_portfolio_returns(
    panel: pd.DataFrame,
    portfolio_cfg: PortfolioConfig,
) -> pd.Series:
    rets = compute_nominal_returns(panel)

    if "cash" not in rets.columns:
        rets["cash"] = 0.0

    if portfolio_cfg.use_fees and portfolio_cfg.annual_fee > 0:
        rets = apply_annual_fee_to_returns(rets, portfolio_cfg.annual_fee)

    real_gross = make_real_returns(rets, use_net=False)
    rets_full = rets.join(real_gross)

    if portfolio_cfg.use_fees and portfolio_cfg.annual_fee > 0:
        real_net = make_real_returns(rets, use_net=True)
        rets_full = rets_full.join(real_net)

    port_rets = build_portfolio_returns(
        rets_full,
        weights=portfolio_cfg.weights,
        use_net=portfolio_cfg.use_fees,
        use_real=portfolio_cfg.use_inflation,
        portfolio_name=portfolio_cfg.name,
    )

    return port_rets


# ---------------------------------------------------------------------------
# WITHDRAWAL SIMULATION WITH COST-BASIS TAX
# ---------------------------------------------------------------------------

def simulate_constant_withdrawal(
    portfolio_returns: pd.Series,
    sim_cfg: SimulationConfig,
    tax_rate: float = 0.0,
) -> pd.DataFrame:
    if sim_cfg.horizon_years is not None:
        max_periods = sim_cfg.horizon_years * sim_cfg.periods_per_year
        returns = portfolio_returns.iloc[:max_periods]
    else:
        returns = portfolio_returns

    withdraw_per_period = (
        sim_cfg.initial_wealth
        * sim_cfg.annual_withdrawal_rate
        / sim_cfg.periods_per_year
    )

    wealth_values = []
    basis_values = []
    withdrawals_net = []
    taxes_paid = []
    gross_sales = []

    wealth = sim_cfg.initial_wealth
    basis = sim_cfg.initial_wealth

    for r in returns:
        if wealth <= 0:
            wealth_values.append(0.0)
            basis_values.append(0.0)
            withdrawals_net.append(0.0)
            taxes_paid.append(0.0)
            gross_sales.append(0.0)
            wealth = 0.0
            basis = 0.0
            continue

        wealth_pre = wealth * (1.0 + r)

        if tax_rate <= 0.0:
            sale = min(withdraw_per_period, wealth_pre)
            tax = 0.0
            net_withdraw = sale
            principal_fraction = (basis / wealth_pre) if wealth_pre > 0 else 0.0
            principal_sold = sale * principal_fraction
            wealth = wealth_pre - sale
            basis = max(basis - principal_sold, 0.0)
        else:
            if wealth_pre > basis:
                total_gain = wealth_pre - basis
                gain_fraction = total_gain / wealth_pre
            else:
                total_gain = 0.0
                gain_fraction = 0.0

            principal_fraction = 1.0 - gain_fraction

            if gain_fraction > 0:
                net_factor = 1.0 - tax_rate * gain_fraction
            else:
                net_factor = 1.0

            if net_factor <= 0.0:
                sale = wealth_pre
            else:
                sale = withdraw_per_period / net_factor

            sale = min(sale, wealth_pre)
            realised_gain = sale * gain_fraction
            tax = tax_rate * realised_gain
            net_withdraw = sale - tax
            principal_sold = sale * principal_fraction
            wealth = wealth_pre - sale
            basis = max(basis - principal_sold, 0.0)

        wealth_values.append(wealth)
        basis_values.append(basis)
        withdrawals_net.append(net_withdraw)
        taxes_paid.append(tax)
        gross_sales.append(sale)

    path = pd.DataFrame(
        {
            "wealth": wealth_values,
            "basis": basis_values,
            "withdrawal_net": withdrawals_net,
            "tax_paid": taxes_paid,
            "gross_sale": gross_sales,
            "return": returns.values,
        },
        index=returns.index,
    )

    return path


# ---------------------------------------------------------------------------
# HELPERS FOR TITLES AND LABELS
# ---------------------------------------------------------------------------

def pretty_asset_name(asset: str) -> str:
    mapping = {
        "msci_world": "MSCI Welt",
        "rexp": "REXP",
        "Gold": "Gold",
        "cash": "Liquidität",
    }
    return mapping.get(asset, asset)


def format_weights(weights: Dict[str, float]) -> str:
    parts = []
    for asset, w in weights.items():
        if w <= 1e-6:
            continue
        parts.append(f"{w*100:.0f} % {pretty_asset_name(asset)}")
    return ", ".join(parts)


def format_chart_title(
    prefix: str,
    port_cfg: PortfolioConfig,
    sim_cfg: SimulationConfig,
    extra: str = "",
) -> str:
    w_str = format_weights(port_cfg.weights)

    if port_cfg.use_fees and port_cfg.annual_fee > 0:
        fee_str = f"{port_cfg.annual_fee*100:.2f} % Gebühren"
    else:
        fee_str = "ohne Gebühren"

    infl_str = "inflationsbereinigt" if port_cfg.use_inflation else "nominal"

    base = (
        f"{prefix}: {w_str}, "
        f"{sim_cfg.annual_withdrawal_rate*100:.1f} % Entnahme p.a., "
        f"{fee_str}, {infl_str}"
    )

    if extra:
        base += f", {extra}"

    return base


# ---------------------------------------------------------------------------
# STYLE SETTINGS
# ---------------------------------------------------------------------------

COMPANY_BLUE = "#003c71"
BAND_50_COLOR = "#7da6d8"
BAND_80_COLOR = "#c0d2ea"
BAND_100_COLOR = "#edf1f7"

MEDIAN_COLOR = COMPANY_BLUE
WORST_COLOR = "#b85c5c"
BEST_COLOR = "#2e7d32"

# Akzentfarbe aus der Kundenpräsentation vom 27.11.2026. Trägt dort die jeweils
# entscheidende Zahl, hier die Referenzlinie und den Ertragsbalken der
# Story-Charts in Tab 1. Gegen Weiß liegt ihr Kontrast unter 3:1, deshalb ist
# in diesen Charts jede Marke zusätzlich direkt beschriftet.
ACCENT_GOLD = "#b68f56"

FIGSIZE_16_9 = (10, 5.625)
DPI_EXPORT = 200

FONT_FAMILY = "DejaVu Sans"
FONT_SIZE_BASE = 11
FONT_SIZE_TITLE = 8
FONT_SIZE_LABEL = 12
FONT_SIZE_TICKS = 10
FONT_SIZE_LEGEND = 9
FONT_SIZE_ANNOT = 9

plt.rcParams.update(
    {
        "font.family": FONT_FAMILY,
        "font.size": FONT_SIZE_BASE,
        "axes.titlesize": FONT_SIZE_TITLE,
        "axes.labelsize": FONT_SIZE_LABEL,
        "xtick.labelsize": FONT_SIZE_TICKS,
        "ytick.labelsize": FONT_SIZE_TICKS,
        "legend.fontsize": FONT_SIZE_LEGEND,
    }
)


def euro_formatter(x, pos):
    return f"{x:,.0f} €".replace(",", ".")


def set_euro_yaxis(ax):
    ax.yaxis.set_major_formatter(FuncFormatter(euro_formatter))


# ---------------------------------------------------------------------------
# CHART FUNCTIONS
# ---------------------------------------------------------------------------

def build_wealth_matrix(
    portfolio_returns: pd.Series,
    sim_cfg: SimulationConfig,
    tax_rate: float,
) -> pd.DataFrame:
    periods = sim_cfg.horizon_years * sim_cfg.periods_per_year
    wealth_paths = []
    start_dates = []

    n_cohorts = len(portfolio_returns) - periods + 1

    for start in range(n_cohorts):
        window = portfolio_returns.iloc[start:start + periods]
        start_dates.append(window.index[0])

        cfg = SimulationConfig(
            annual_withdrawal_rate=sim_cfg.annual_withdrawal_rate,
            initial_wealth=sim_cfg.initial_wealth,
            periods_per_year=sim_cfg.periods_per_year,
            horizon_years=sim_cfg.horizon_years,
        )
        path = simulate_constant_withdrawal(window, cfg, tax_rate=tax_rate)
        wealth_paths.append(path["wealth"].values)

    matrix = pd.DataFrame(wealth_paths).T
    matrix.index = range(1, periods + 1)
    matrix.index.name = "month_in_retirement"
    matrix.columns = pd.to_datetime(start_dates)
    matrix.columns.name = "start_date"
    matrix.attrs["n_cohorts"] = n_cohorts

    return matrix


def summarise_cohorts(matrix: pd.DataFrame) -> pd.DataFrame:
    start_dates = matrix.columns
    terminal_wealth = matrix.iloc[-1]
    min_wealth = matrix.min(axis=0)
    max_wealth = matrix.max(axis=0)
    ruined_mask = (matrix == 0.0).any(axis=0)

    ruin_month = []
    for col in matrix.columns:
        series = matrix[col]
        zero_idx = (series <= 0.0).to_numpy().nonzero()[0]
        ruin_month.append(int(zero_idx[0] + 1) if len(zero_idx) > 0 else None)

    ruin_year = [
        (m / 12.0) if m is not None else None
        for m in ruin_month
    ]

    summary = pd.DataFrame(
        {
            "start_date": start_dates,
            "terminal_wealth": terminal_wealth.values,
            "min_wealth": min_wealth.values,
            "max_wealth": max_wealth.values,
            "ruined": ruined_mask.values,
            "ruin_month": ruin_month,
            "ruin_year": ruin_year,
        }
    )

    summary = summary.sort_values("terminal_wealth", ascending=False).reset_index(drop=True)
    summary.attrs["n_cohorts"] = matrix.attrs.get("n_cohorts", len(summary))
    return summary


def plot_fan_chart(matrix: pd.DataFrame, title: str) -> Figure:
    p0   = matrix.min(axis=1)
    p10  = matrix.quantile(0.10, axis=1)
    p25  = matrix.quantile(0.25, axis=1)
    p50  = matrix.quantile(0.50, axis=1)
    p75  = matrix.quantile(0.75, axis=1)
    p90  = matrix.quantile(0.90, axis=1)
    p100 = matrix.max(axis=1)

    months = matrix.index.values
    years  = months / 12.0

    terminals    = matrix.iloc[-1]
    tw_min       = terminals.min()
    tw_max       = terminals.max()
    tw_mean      = terminals.mean()
    tw_median    = terminals.median()

    start_min    = terminals.idxmin()
    start_max    = terminals.idxmax()
    median_start = (terminals - tw_median).abs().idxmin()

    def fmt_ym(d):
        return d.strftime("%Y-%m") if isinstance(d, pd.Timestamp) else str(d)

    label_min    = f"Schlechtester Verlauf: {euro_formatter(tw_min, None)} ({fmt_ym(start_min)})"
    label_max    = f"Bester Verlauf: {euro_formatter(tw_max, None)} ({fmt_ym(start_max)})"
    label_median = f"Median: {euro_formatter(tw_median, None)} ({fmt_ym(median_start)})"
    label_mean   = f"Mittelwert: {euro_formatter(tw_mean, None)}"

    fig, ax = plt.subplots(figsize=FIGSIZE_16_9, dpi=DPI_EXPORT)

    ax.fill_between(years, p0,  p100, color=BAND_100_COLOR, alpha=1.0, label="100 % Band (min–max)")
    ax.fill_between(years, p10, p90,  color=BAND_80_COLOR,  alpha=1.0, label="80 % Band")
    ax.fill_between(years, p25, p75,  color=BAND_50_COLOR,  alpha=1.0, label="50 % Band")

    ax.plot(years, p50,  color=MEDIAN_COLOR, linewidth=2.0,  label=label_median)
    ax.plot(years, p0,   color=WORST_COLOR,  linestyle="--", linewidth=1.3, label=label_min)
    ax.plot(years, p100, color=BEST_COLOR,   linestyle="--", linewidth=1.3, label=label_max)
    ax.plot([], [],      color="grey",       linestyle=":",  linewidth=1.3, label=label_mean)

    n_cohorts = matrix.attrs.get("n_cohorts")
    if n_cohorts is not None:
        ax.text(0.99, 0.02, f"{n_cohorts} historische Läufe",
                transform=ax.transAxes, ha="right", va="bottom", fontsize=FONT_SIZE_ANNOT)

    ax.set_title(title)
    ax.set_xlabel("Jahre im Ruhestand")
    ax.set_ylabel("Vermögen")
    set_euro_yaxis(ax)
    ax.legend()
    plt.tight_layout()
    return fig


def plot_all_wealth_paths(matrix: pd.DataFrame, title: str) -> Figure:
    months    = matrix.index.values
    years     = months / 12.0
    n_cohorts = matrix.attrs.get("n_cohorts", matrix.shape[1])

    fig, ax = plt.subplots(figsize=FIGSIZE_16_9, dpi=DPI_EXPORT)

    for col in matrix.columns:
        ax.plot(years, matrix[col].values, alpha=0.12, linewidth=1, color=BAND_50_COLOR)

    median_path = matrix.median(axis=1)
    ax.plot(years, median_path.values, linewidth=2.0, color=COMPANY_BLUE, label="Median")

    ax.set_title(title)
    ax.set_xlabel("Jahre im Ruhestand")
    ax.set_ylabel("Vermögen")
    set_euro_yaxis(ax)
    ax.legend()
    ax.text(0.99, 0.02, f"{n_cohorts} historische Läufe",
            transform=ax.transAxes, ha="right", va="bottom", fontsize=FONT_SIZE_ANNOT)

    plt.tight_layout()
    return fig


def success_rate_for_withdrawal(
    portfolio_returns: pd.Series,
    annual_withdrawal_rate: float,
    sim_cfg_template: SimulationConfig,
    tax_rate: float,
) -> float:
    periods   = sim_cfg_template.horizon_years * sim_cfg_template.periods_per_year
    n_cohorts = len(portfolio_returns) - periods + 1
    successes = 0

    for start in range(n_cohorts):
        window = portfolio_returns.iloc[start:start + periods]
        cfg = SimulationConfig(
            annual_withdrawal_rate=annual_withdrawal_rate,
            initial_wealth=sim_cfg_template.initial_wealth,
            periods_per_year=sim_cfg_template.periods_per_year,
            horizon_years=sim_cfg_template.horizon_years,
        )
        path = simulate_constant_withdrawal(window, cfg, tax_rate=tax_rate)
        if (path["wealth"] > 0).all():
            successes += 1

    return successes / n_cohorts if n_cohorts > 0 else float("nan")


def plot_success_curve(
    gross_returns: pd.Series,
    net_returns: pd.Series,
    sim_cfg: SimulationConfig,
    port_cfg_net: PortfolioConfig,
    rate_min: float,
    rate_max: float,
    rate_step: float,
    tax_rate: float,
    show_gross_line: bool = False,
) -> Figure:
    rates = np.arange(rate_min, rate_max + 1e-9, rate_step)

    success_net = [
        success_rate_for_withdrawal(net_returns, r, sim_cfg, tax_rate=tax_rate)
        for r in rates
    ]

    success_gross = None
    if show_gross_line:
        success_gross = [
            success_rate_for_withdrawal(gross_returns, r, sim_cfg, tax_rate=tax_rate)
            for r in rates
        ]

    periods   = sim_cfg.horizon_years * sim_cfg.periods_per_year
    n_cohorts = len(net_returns) - periods + 1

    x_vals          = rates * 100.0
    success_net_pct = np.array(success_net) * 100.0
    success_gross_pct = (
        np.array(success_gross) * 100.0
        if show_gross_line and success_gross is not None
        else None
    )

    fig, ax = plt.subplots(figsize=FIGSIZE_16_9, dpi=DPI_EXPORT)

    if show_gross_line and success_gross_pct is not None:
        ax.plot(x_vals, success_net_pct,   label="mit Gebühren",   color=COMPANY_BLUE)
        ax.plot(x_vals, success_gross_pct, label="ohne Gebühren",  color="grey")
    else:
        ax.plot(x_vals, success_net_pct, color=COMPANY_BLUE)

    ax.set_xlabel("Entnahmesatz in Prozent p.a.", fontsize=FONT_SIZE_LABEL + 1)
    ax.set_ylabel("Historische Erfolgsquote in %", fontsize=FONT_SIZE_LABEL + 1)

    ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _: f"{y:.0f} %"))
    ax.xaxis.set_major_formatter(FuncFormatter(lambda x, _: f"{x:.1f} %"))
    ax.set_ylim(0.0, 105.0)
    ax.tick_params(axis="both", labelsize=FONT_SIZE_TICKS + 1)

    tax_str    = f"mit Steuer {tax_rate*100:.2f} %" if tax_rate > 0 else "ohne Steuer"
    compare_str = ", Vergleich ohne Gebühren" if show_gross_line else ""

    extra = (
        f"Entnahmesätze {rate_min*100:.1f}–{rate_max*100:.1f} %, "
        f"{n_cohorts} Läufe, {tax_str}{compare_str}"
    )

    ax.set_title(
        format_chart_title(
            "Erfolgswahrscheinlichkeit versus Entnahmesatz",
            port_cfg_net,
            sim_cfg,
            extra=extra,
        ),
        fontsize=FONT_SIZE_TITLE + 1,
    )

    if show_gross_line and success_gross_pct is not None:
        legend = ax.legend()
        for text in legend.get_texts():
            text.set_fontsize(FONT_SIZE_LEGEND + 1)

    plt.tight_layout()
    return fig


def compute_terminal_wealth_distribution(
    portfolio_returns: pd.Series,
    sim_cfg: SimulationConfig,
    tax_rate: float,
) -> pd.Series:
    periods   = sim_cfg.horizon_years * sim_cfg.periods_per_year
    n_cohorts = len(portfolio_returns) - periods + 1

    terminal_wealth = []
    start_dates     = []

    for start in range(n_cohorts):
        window = portfolio_returns.iloc[start:start + periods]
        start_dates.append(window.index[0])
        cfg = SimulationConfig(
            annual_withdrawal_rate=sim_cfg.annual_withdrawal_rate,
            initial_wealth=sim_cfg.initial_wealth,
            periods_per_year=sim_cfg.periods_per_year,
            horizon_years=sim_cfg.horizon_years,
        )
        path = simulate_constant_withdrawal(window, cfg, tax_rate=tax_rate)
        terminal_wealth.append(path["wealth"].iloc[-1])

    series = pd.Series(terminal_wealth, index=pd.to_datetime(start_dates))
    series.index.name = "start_date"
    series.attrs["n_cohorts"] = n_cohorts
    return series


def plot_terminal_wealth_hist(
    term_wealth: pd.Series,
    title: str,
    sim_cfg: SimulationConfig,
) -> Figure:
    fig, ax = plt.subplots(figsize=FIGSIZE_16_9, dpi=DPI_EXPORT)
    ax.hist(term_wealth.values, bins=30, color=COMPANY_BLUE, alpha=0.8)
    ax.xaxis.set_major_formatter(FuncFormatter(euro_formatter))

    min_val    = term_wealth.min()
    max_val    = term_wealth.max()
    mean_val   = term_wealth.mean()
    median_val = term_wealth.median()

    start_min    = term_wealth.idxmin()
    start_max    = term_wealth.idxmax()
    start_median = (term_wealth - median_val).abs().idxmin()

    def fmt_ym(d):
        return d.strftime("%Y-%m") if isinstance(d, pd.Timestamp) else str(d)

    label_min    = f"Minimum: {euro_formatter(min_val, None)} ({fmt_ym(start_min)})"
    label_max    = f"Maximum: {euro_formatter(max_val, None)} ({fmt_ym(start_max)})"
    label_mean   = f"Mittelwert: {euro_formatter(mean_val, None)}"
    label_median = f"Median: {euro_formatter(median_val, None)} ({fmt_ym(start_median)})"

    ax.axvline(min_val,    color=WORST_COLOR,   linestyle="--", linewidth=1.2, label=label_min)
    ax.axvline(max_val,    color=BEST_COLOR,    linestyle="--", linewidth=1.2, label=label_max)
    ax.axvline(mean_val,   color="grey",        linestyle=":",  linewidth=1.2, label=label_mean)
    ax.axvline(median_val, color=COMPANY_BLUE,  linestyle="-",  linewidth=1.5, label=label_median)

    n_cohorts = term_wealth.attrs.get("n_cohorts")
    if n_cohorts is not None:
        ax.text(0.99, 0.02, f"{n_cohorts} historische Läufe",
                transform=ax.transAxes, ha="right", va="bottom", fontsize=FONT_SIZE_ANNOT)

    ax.set_title(title)
    ax.set_xlabel(f"Restvermögen nach {sim_cfg.horizon_years} Jahren")
    ax.set_ylabel("Anzahl Kohorten")
    ax.legend(loc="upper right")
    plt.tight_layout()
    return fig


def plot_cumulative_withdrawals(
    path: pd.DataFrame,
    sim_cfg: SimulationConfig,
    title: str,
    inflation: Optional[pd.Series] = None,
    real_mode: bool = True,
) -> Figure:
    months = np.arange(1, len(path) + 1)
    years  = months / sim_cfg.periods_per_year

    cum_withdrawals = path["withdrawal_net"].cumsum()

    fig, ax = plt.subplots(figsize=FIGSIZE_16_9, dpi=DPI_EXPORT)

    label_base = "Kumulierte Entnahmen (real)" if real_mode else "Kumulierte Entnahmen (nominal)"
    ax.plot(years, cum_withdrawals, color=COMPANY_BLUE, linewidth=2.0, label=label_base)

    total_nominal = None

    if inflation is not None and real_mode:
        infl           = inflation.reindex(path.index).fillna(0.0)
        infl_factor    = (1.0 + infl).cumprod()
        withdrawals_nominal = path["withdrawal_net"] * infl_factor
        cum_nominal    = withdrawals_nominal.cumsum()

        ax.plot(years, cum_nominal, color=BAND_50_COLOR, linestyle="--", linewidth=2.0,
                label="Kumulierte Entnahmen (nominal, inflationsindexiert)")
        total_nominal = cum_nominal.iloc[-1]

    ax.set_xlabel("Jahre im Ruhestand")
    ax.set_ylabel("Kumulierte Entnahmen")
    set_euro_yaxis(ax)

    if total_nominal is not None:
        text = (f"Summe nach {sim_cfg.horizon_years} Jahren (nominal): "
                f"{euro_formatter(total_nominal, None)}")
    else:
        total  = cum_withdrawals.iloc[-1]
        suffix = "real" if real_mode else "nominal"
        text   = (f"Summe nach {sim_cfg.horizon_years} Jahren ({suffix}): "
                  f"{euro_formatter(total, None)}")

    ax.text(0.99, 0.02, text, transform=ax.transAxes,
            ha="right", va="bottom", fontsize=FONT_SIZE_ANNOT)

    ax.legend()
    ax.set_title(title)
    plt.tight_layout()
    return fig


# ---------------------------------------------------------------------------
# STORY-CHARTS FÜR TAB 1 (historische Bandbreite)
#
# Bildsprache aus der Kundenpräsentation vom 27.11.2026, Folien 7 bis 9:
# Bandbreitenbalken mit drei Punkten, Referenzlinie beim Startvermögen,
# Wasserfall Start / Erträge / Steuern / Entnahmen / Rest.
# ---------------------------------------------------------------------------

def _euro_kompakt(x: float) -> str:
    """Kurzform für Achsen: 1,2 Mio. € bzw. 800 Tsd. €."""
    if abs(x) >= 1_000_000:
        # Dezimaltrennzeichen tauschen, bevor " Mio. €" angehängt wird:
        # ein Ersetzen am ganzen String würde auch den Punkt in "Mio." treffen.
        return f"{x/1_000_000:.1f}".replace(".", ",") + " Mio. €"
    if abs(x) >= 1_000:
        return f"{x/1_000:.0f} Tsd. €"
    return f"{x:.0f} €"


def _prozent(x: float, nachkomma: int = 2) -> str:
    """Prozentangabe im deutschen Format."""
    return f"{x:.{nachkomma}f}".replace(".", ",") + " %"


def _euro_voll(x: float) -> str:
    """Vollbetrag im deutschen Format."""
    return f"{x:,.0f} €".replace(",", ".")


def _entnahme_label(rate: float, initial_wealth: float) -> str:
    betrag = rate * initial_wealth
    return f"{_euro_voll(betrag)} pro Jahr"


# ---------------------------------------------------------------------------
# 1) Bandbreite des Restvermögens  (Folie 7)
# ---------------------------------------------------------------------------

def plot_bandbreite_restvermoegen(
    term_wealth: pd.Series,
    sim_cfg: SimulationConfig,
    title: str,
) -> Figure:
    """
    Ein waagerechter Balken vom ungünstigsten bis zum günstigsten Verlauf,
    mit Median als großem Punkt und einer Referenzlinie beim Startvermögen.

    Beantwortet die Frage "Frisst das die Substanz auf?" in einem Bild.
    """
    tw_min    = float(term_wealth.min())
    tw_max    = float(term_wealth.max())
    tw_median = float(term_wealth.median())
    tw_p10    = float(term_wealth.quantile(0.10))
    start     = float(sim_cfg.initial_wealth)
    n         = term_wealth.attrs.get("n_cohorts", len(term_wealth))

    def fmt_ym(d):
        return d.strftime("%m/%Y") if isinstance(d, pd.Timestamp) else str(d)

    fig, ax = plt.subplots(figsize=(FIGSIZE_16_9[0], 3.9), dpi=DPI_EXPORT)

    # Referenzlinie Startvermögen
    ax.axvline(start, color=ACCENT_GOLD, linewidth=1.6, zorder=1)
    ax.annotate(
        f"Startvermögen {_euro_voll(start)}",
        xy=(start, 0.78), xycoords=("data", "axes fraction"),
        ha="left" if start < tw_max * 0.7 else "right",
        va="bottom", fontsize=FONT_SIZE_ANNOT + 1, color=ACCENT_GOLD,
        xytext=(6 if start < tw_max * 0.7 else -6, 0), textcoords="offset points",
    )

    # Bandbreitenbalken
    ax.plot([tw_min, tw_max], [0, 0], color=BAND_80_COLOR,
            linewidth=16, solid_capstyle="round", zorder=2)

    # Punkte: ungünstigster, Median, günstigster
    ax.plot([tw_min, tw_max], [0, 0], "o", color=COMPANY_BLUE,
            markersize=11, zorder=3)
    ax.plot([tw_median], [0], "o", color=COMPANY_BLUE, markersize=22,
            markeredgecolor="white", markeredgewidth=2.0, zorder=4)

    # Direkte Beschriftung jeder Marke
    ax.annotate(f"{_euro_voll(tw_min)}\nungünstigster Verlauf\n({fmt_ym(term_wealth.idxmin())})",
                xy=(tw_min, 0), xytext=(0, -26), textcoords="offset points",
                ha="left", va="top", fontsize=FONT_SIZE_ANNOT + 1, color=COMPANY_BLUE,
                linespacing=1.5)
    ax.annotate(f"{_euro_voll(tw_max)}\ngünstigster Verlauf\n({fmt_ym(term_wealth.idxmax())})",
                xy=(tw_max, 0), xytext=(0, -26), textcoords="offset points",
                ha="right", va="top", fontsize=FONT_SIZE_ANNOT + 1, color=COMPANY_BLUE,
                linespacing=1.5)
    ax.annotate(f"Median\n{_euro_voll(tw_median)}",
                xy=(tw_median, 0), xytext=(0, 22), textcoords="offset points",
                ha="center", va="bottom", fontsize=FONT_SIZE_LABEL,
                fontweight="bold", color=COMPANY_BLUE, linespacing=1.4)

    ax.set_xlim(tw_min - (tw_max - tw_min) * 0.14,
                tw_max + (tw_max - tw_min) * 0.14)
    ax.set_ylim(-1.9, 1.0)
    ax.set_yticks([])
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: _euro_kompakt(v)))
    ax.tick_params(axis="x", labelsize=FONT_SIZE_TICKS, colors="#6a7179", length=0)
    for seite in ("top", "right", "left"):
        ax.spines[seite].set_visible(False)
    ax.spines["bottom"].set_color("#d6dee8")

    ax.set_title(title, loc="left")
    ax.text(0.0, -0.30,
            f"9 von 10 Verläufen endeten über {_euro_voll(tw_p10)}. "
            f"Grundlage: {n} historische Läufe.",
            transform=ax.transAxes, ha="left", va="top",
            fontsize=FONT_SIZE_ANNOT + 1, color="#6a7179")

    plt.tight_layout()
    return fig


# ---------------------------------------------------------------------------
# 2) Vergleich der Entnahmehöhen  (Folie 8)
# ---------------------------------------------------------------------------

def compute_entnahmestufen(
    portfolio_returns: pd.Series,
    sim_cfg: SimulationConfig,
    tax_rate: float,
    raten: Optional[list] = None,
) -> list:
    """
    Rechnet mehrere Entnahmehöhen durch und gibt je Stufe die Eckwerte zurück.

    Ohne Angabe werden vier Stufen um den gewählten Satz herum gerechnet:
    der gewählte Satz selbst sowie jeweils 0,25 Prozentpunkte darüber und
    darunter. Eine Stufe kostet etwa so viel Rechenzeit wie der Fan-Chart.
    """
    gewaehlt = float(sim_cfg.annual_withdrawal_rate)

    if raten is None:
        raten = [gewaehlt - 0.005, gewaehlt - 0.0025, gewaehlt, gewaehlt + 0.0025]
        raten = [r for r in raten if r > 0.0]

    raten = sorted({round(float(r), 6) for r in raten})

    stufen = []
    for rate in raten:
        cfg = SimulationConfig(
            annual_withdrawal_rate=rate,
            initial_wealth=sim_cfg.initial_wealth,
            periods_per_year=sim_cfg.periods_per_year,
            horizon_years=sim_cfg.horizon_years,
        )
        m  = build_wealth_matrix(portfolio_returns, cfg, tax_rate=tax_rate)
        tw = m.iloc[-1]
        stufen.append({
            "rate":        rate,
            "betrag":      rate * sim_cfg.initial_wealth,
            "entnommen":   rate * sim_cfg.initial_wealth * sim_cfg.horizon_years,
            "min":         float(tw.min()),
            "median":      float(tw.median()),
            "max":         float(tw.max()),
            "erfolg":      float((m > 0).all(axis=0).mean()),
            "ist_gewaehlt": abs(rate - gewaehlt) < 1e-9,
        })
    return stufen


def plot_entnahmestufen(
    stufen: list,
    sim_cfg: SimulationConfig,
    title: str,
) -> Figure:
    """
    Je Entnahmehöhe ein Bandbreitenbalken, alle an derselben Referenzlinie.
    Zeigt, wie sich die gesamte Bandbreite mit der Entnahmehöhe verschiebt.
    """
    start = float(sim_cfg.initial_wealth)
    # höchste Entnahme oben
    reihen = sorted(stufen, key=lambda s: s["rate"], reverse=True)

    hoehe = 1.25 + 0.78 * len(reihen)
    fig, ax = plt.subplots(figsize=(FIGSIZE_16_9[0], hoehe), dpi=DPI_EXPORT)

    ax.axvline(start, color=ACCENT_GOLD, linewidth=1.6, zorder=1)

    for i, s in enumerate(reihen):
        y = len(reihen) - 1 - i
        hervor = s["ist_gewaehlt"]

        if hervor:
            ax.axhspan(y - 0.42, y + 0.42, color=BAND_100_COLOR, zorder=0)

        ax.plot([s["min"], s["max"]], [y, y], color=BAND_80_COLOR,
                linewidth=13, solid_capstyle="round", zorder=2)
        ax.plot([s["min"], s["max"]], [y, y], "o", color=COMPANY_BLUE,
                markersize=9, zorder=3)
        ax.plot([s["median"]], [y], "o",
                color=ACCENT_GOLD if hervor else COMPANY_BLUE,
                markersize=18, markeredgecolor="white", markeredgewidth=1.8, zorder=4)

        ax.annotate(f"Median {_euro_voll(s['median'])}",
                    xy=(s["median"], y), xytext=(0, 13), textcoords="offset points",
                    ha="center", va="bottom", fontsize=FONT_SIZE_ANNOT + 1,
                    fontweight="bold", color=COMPANY_BLUE)
        ax.annotate(_euro_voll(s["min"]), xy=(s["min"], y), xytext=(-8, -4),
                    textcoords="offset points", ha="right", va="center",
                    fontsize=FONT_SIZE_ANNOT, color=COMPANY_BLUE)
        ax.annotate(_euro_voll(s["max"]), xy=(s["max"], y), xytext=(8, -4),
                    textcoords="offset points", ha="left", va="center",
                    fontsize=FONT_SIZE_ANNOT, color=COMPANY_BLUE)

    # Zeilenbeschriftung links
    ax.set_yticks(range(len(reihen)))
    ax.set_yticklabels(
        [f"{_euro_voll(s['betrag'])} p. a.\n{_prozent(s['rate']*100)}"
         f"  ·  Erfolg {_prozent(s['erfolg']*100, 0)}"
         for s in reversed(reihen)],
        fontsize=FONT_SIZE_ANNOT + 1, color=COMPANY_BLUE, linespacing=1.5,
    )
    ax.tick_params(axis="y", length=0)

    alle_min = min(s["min"] for s in reihen)
    alle_max = max(s["max"] for s in reihen)
    spanne   = alle_max - alle_min
    ax.set_xlim(alle_min - spanne * 0.17, alle_max + spanne * 0.13)
    ax.set_ylim(-0.75, len(reihen) - 0.3)

    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: _euro_kompakt(v)))
    ax.tick_params(axis="x", labelsize=FONT_SIZE_TICKS, colors="#6a7179", length=0)
    for seite in ("top", "right", "left"):
        ax.spines[seite].set_visible(False)
    ax.spines["bottom"].set_color("#d6dee8")

    ax.annotate(f"Startvermögen {_euro_voll(start)}",
                xy=(start, 1.0), xycoords=("data", "axes fraction"),
                xytext=(6, -14), textcoords="offset points",
                ha="left", va="top", fontsize=FONT_SIZE_ANNOT + 1, color=ACCENT_GOLD)

    ax.set_title(title, loc="left")
    plt.tight_layout()
    return fig


# ---------------------------------------------------------------------------
# 3) Woher die Ausschüttung kommt  (Folie 9)
# ---------------------------------------------------------------------------

def compute_ertragsquellen(
    path: pd.DataFrame,
    sim_cfg: SimulationConfig,
) -> Dict[str, float]:
    """
    Zerlegt einen Vermögenspfad in Start, Erträge, Steuern, Entnahmen und Rest.

    Die Erträge ergeben sich als Residuum, damit die Zerlegung exakt aufgeht:
        Rest = Start + Erträge - Steuern - Entnahmen
    Sie sind damit bereits nach Gebühren, aber vor Steuern zu lesen.
    """
    start     = float(sim_cfg.initial_wealth)
    rest      = float(path["wealth"].iloc[-1])
    entnahmen = float(path["withdrawal_net"].sum())
    steuern   = float(path["tax_paid"].sum())
    ertraege  = rest - start + entnahmen + steuern

    # Welcher Teil der Entnahmen wurde aus Erträgen gedeckt, welcher aus Substanz
    aus_ertrag   = min(ertraege - steuern, entnahmen)
    aus_substanz = max(0.0, entnahmen - aus_ertrag)

    return {
        "start":        start,
        "ertraege":     ertraege,
        "steuern":      steuern,
        "entnahmen":    entnahmen,
        "rest":         rest,
        "aus_ertrag":   aus_ertrag,
        "aus_substanz": aus_substanz,
        "ertragsanteil": (aus_ertrag / entnahmen) if entnahmen > 0 else 0.0,
    }


def plot_ertragsquellen(
    quellen: Dict[str, float],
    sim_cfg: SimulationConfig,
    title: str,
) -> Figure:
    """
    Wasserfall: Startvermögen, erwirtschaftete Erträge, Steuern, Entnahmen, Rest.

    Macht sichtbar, dass der weit überwiegende Teil der Entnahmen aus Erträgen
    stammt und nicht aus der Substanz.
    """
    start  = quellen["start"]
    ertr   = quellen["ertraege"]
    steu   = quellen["steuern"]
    entn   = quellen["entnahmen"]
    rest   = quellen["rest"]

    nach_ertrag = start + ertr
    nach_steuer = nach_ertrag - steu

    balken = [
        ("Startvermögen",            0.0,          start,       COMPANY_BLUE,   start),
        ("Erträge\n30 Jahre",        start,        nach_ertrag, ACCENT_GOLD,    ertr),
        ("Steuern\n30 Jahre",        nach_steuer,  nach_ertrag, BAND_80_COLOR, -steu),
        ("Entnahmen\n30 Jahre",      rest,         nach_steuer, BAND_80_COLOR, -entn),
        ("Restvermögen",             0.0,          rest,        COMPANY_BLUE,   rest),
    ]

    fig, ax = plt.subplots(figsize=(FIGSIZE_16_9[0], 4.6), dpi=DPI_EXPORT)

    for i, (label, unten, oben, farbe, wert) in enumerate(balken):
        # 2 px Abstand zwischen angrenzenden Flächen über eine weiße Kante
        ax.bar(i, oben - unten, bottom=unten, width=0.62, color=farbe,
               edgecolor="white", linewidth=1.5, zorder=2)

        vorzeichen = "+" if wert > 0 and i in (1,) else ("−" if wert < 0 else "")
        text = f"{vorzeichen}{_euro_voll(abs(wert))}"
        ax.annotate(text, xy=(i, oben), xytext=(0, 7), textcoords="offset points",
                    ha="center", va="bottom", fontsize=FONT_SIZE_ANNOT + 1,
                    fontweight="bold",
                    color=COMPANY_BLUE)

    # Verbindungslinien: jeweils auf Höhe des laufenden Saldos nach dem Balken
    laufend = [start, nach_ertrag, nach_steuer, rest]
    for i, y in enumerate(laufend):
        ax.plot([i + 0.31, i + 1 - 0.31], [y, y],
                color="#c3ccd8", linewidth=1.0, linestyle=(0, (4, 3)), zorder=1)

    ax.set_xticks(range(len(balken)))
    ax.set_xticklabels([b[0] for b in balken], fontsize=FONT_SIZE_ANNOT + 2,
                       color=COMPANY_BLUE, linespacing=1.4)
    ax.tick_params(axis="x", length=0)

    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: _euro_kompakt(v)))
    ax.tick_params(axis="y", labelsize=FONT_SIZE_TICKS, colors="#6a7179", length=0)
    ax.set_ylim(0, nach_ertrag * 1.16)
    ax.grid(axis="y", color="#e8edf3", linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)
    for seite in ("top", "right", "left"):
        ax.spines[seite].set_visible(False)
    ax.spines["bottom"].set_color("#d6dee8")

    ax.set_title(title, loc="left")
    plt.tight_layout()
    return fig

# ---------------------------------------------------------------------------
# NIESSBVRAUCH-BERECHNUNG (§ 14 BewG)
# ---------------------------------------------------------------------------

# Vervielfältiger-Tabelle gemäß § 14 BewG (BMF-Tabelle)
# Schlüssel = Restlebenserwartung in Jahren (ganzzahlig), Wert = Vervielfältiger
_VERVIELFAELTIGER_TABLE: Dict[int, float] = {
     1: 0.9,   2: 1.8,   3: 2.7,   4: 3.5,   5: 4.3,
     6: 5.1,   7: 5.8,   8: 6.5,   9: 7.2,  10: 7.8,
    11: 8.4,  12: 8.9,  13: 9.4,  14: 9.9,  15: 10.3,
    16: 10.7, 17: 11.1, 18: 11.4, 19: 11.8, 20: 12.1,
    21: 12.4, 22: 12.7, 23: 12.9, 24: 13.2, 25: 13.4,
    26: 13.6, 27: 13.8, 28: 14.0, 29: 14.2, 30: 14.3,
    31: 14.5, 32: 14.6, 33: 14.8, 34: 14.9, 35: 15.0,
    36: 15.1, 37: 15.2, 38: 15.3, 39: 15.4, 40: 15.5,
    41: 15.6, 42: 15.6, 43: 15.7, 44: 15.8, 45: 15.8,
    46: 15.9, 47: 15.9, 48: 16.0, 49: 16.0, 50: 16.0,
    51: 16.1, 52: 16.1, 53: 16.1, 54: 16.1, 55: 16.1,
    56: 16.1, 57: 16.1, 58: 16.1, 59: 16.0, 60: 16.0,
    61: 16.0, 62: 15.9, 63: 15.9, 64: 15.8, 65: 15.8,
    66: 15.7, 67: 15.6, 68: 15.5, 69: 15.4, 70: 15.3,
    71: 15.2, 72: 15.0, 73: 14.9, 74: 14.7, 75: 14.5,
    76: 14.3, 77: 14.1, 78: 13.9, 79: 13.7, 80: 13.4,
}


def get_vervielfaeltiger(restlebenserwartung_jahre: float) -> float:
    """
    Interpoliert den Vervielfältiger aus der §-14-BewG-Tabelle für eine
    beliebige (auch nicht-ganzzahlige) Restlebenserwartung in Jahren.

    Unterhalb von 1 Jahr  → 0.9  (Minimalwert der Tabelle).
    Oberhalb von 80 Jahren → 13.4 (Maximalwert, BMF-Deckelung).
    """
    if restlebenserwartung_jahre <= 1:
        return _VERVIELFAELTIGER_TABLE[1]

    lo = int(restlebenserwartung_jahre)
    hi = lo + 1

    if lo >= 80:
        return _VERVIELFAELTIGER_TABLE[80]

    v_lo  = _VERVIELFAELTIGER_TABLE.get(lo, _VERVIELFAELTIGER_TABLE[80])
    v_hi  = _VERVIELFAELTIGER_TABLE.get(hi, _VERVIELFAELTIGER_TABLE[80])
    frac  = restlebenserwartung_jahre - lo
    return v_lo + frac * (v_hi - v_lo)


def compute_niessbrauch(
    initial_wealth: float,
    weights: Dict[str, float],
    dividendenrendite: float,
    kuponrendite: float,
    goldrendite: float,
    restlebenserwartung: float,
    cap_jahreswert: bool = True,
) -> Dict[str, float]:
    """
    Berechnet den steuerlichen Nießbrauchswert nach § 14 BewG.

    Jahreswert
    ----------
    Gewichtete laufende Rendite des Portfolios × Startvermögen:
        jahreswert = Σ (gewicht_i × rendite_i) × startvermögen

    Gemäß § 16 BewG ist der Jahreswert auf 1/18,6 des Kapitals gedeckelt.

    Nießbrauchswert
    ---------------
        nwert = jahreswert × vervielfältiger
    """
    w_aktien = weights.get("msci_world", 0.0)
    w_renten = weights.get("rexp",       0.0)
    w_gold   = weights.get("Gold",       0.0)
    # cash / Liquidität bringt 0 % laufenden Ertrag

    rendite_gewichtet = (
        w_aktien * dividendenrendite
        + w_renten * kuponrendite
        + w_gold   * goldrendite
    )

    jahreswert_roh = rendite_gewichtet * initial_wealth

    # § 16 BewG: Deckelung auf 1/18,6 des Vermögens
    jahreswert_cap = initial_wealth / 18.6
    cap_aktiv      = cap_jahreswert and (jahreswert_roh > jahreswert_cap)
    jahreswert     = jahreswert_cap if cap_aktiv else jahreswert_roh

    vervielfaeltiger = get_vervielfaeltiger(restlebenserwartung)
    niessbrauchswert = jahreswert * vervielfaeltiger

    return {
        "jahreswert_roh":    jahreswert_roh,
        "jahreswert":        jahreswert,
        "jahreswert_cap":    jahreswert_cap,
        "vervielfaeltiger":  vervielfaeltiger,
        "niessbrauchswert":  niessbrauchswert,
        "rendite_gewichtet": rendite_gewichtet,
        "cap_aktiv":         cap_aktiv,
    }


# ---------------------------------------------------------------------------
# DEPOT-IMPORT FÜR DEN NIESSBRAUCH
# ---------------------------------------------------------------------------

# Spalten, die auf Personenbezug hindeuten. Enthält die Datei eine davon,
# wird der Upload abgelehnt (keine Kundendaten im Tool).
DEPOT_GESPERRTE_FRAGMENTE = (
    "kunde", "inhaber", "mandant", "iban", "bic", "depotnummer", "depot_nr",
    "depotnr", "kontonummer", "konto_nr", "kontonr", "geburts", "steuernummer",
    "steuer_id", "steueridentifikation", "adresse", "strasse", "telefon",
    "mail", "vorname", "nachname", "berater",
)

DEPOT_PFLICHTSPALTEN = ("name", "assetklasse", "kurswert_eur", "ertragsart")

DEPOT_SPALTEN_ALIASE = {
    "isin": "isin",
    "wkn": "wkn",
    "name": "name",
    "wp_name": "name",
    "bezeichnung": "name",
    "assetklasse": "assetklasse",
    "bestand": "bestand",
    "nominal": "bestand",
    "waehrung": "waehrung",
    "kurs": "kurs",
    "devisenkurs": "devisenkurs",
    "aktueller_devisenkurs": "devisenkurs",
    "kurswert_eur": "kurswert_eur",
    "kurswert": "kurswert_eur",
    "ertrag_basis": "ertrag_basis",
    "ertrag_je_einheit": "ertrag_je_einheit",
    "auszahlung_in_eur_pro_titel": "ertrag_je_einheit",
    "ertrag_pa_eur": "ertrag_pa_eur",
    "auszahlung_in_eur": "ertrag_pa_eur",
    "ertragsart": "ertragsart",
    "zahlungsfrequenz": "zahlungsfrequenz",
    "faelligkeit": "faelligkeit",
    "ertrag_quelle": "ertrag_quelle",
    "stichtag": "stichtag",
}

_RENTEN_KLASSEN = {"renten", "anleihen", "anleihe", "bonds", "renten_eur"}
_KEIN_ERTRAG_ARTEN = {"thesaurierend", "kein_ertrag", "keine", "thesaurierung"}


def _normalise_column(col: str) -> str:
    """Spaltenname auf Kleinschreibung ohne Umlaute und Sonderzeichen bringen."""
    s = str(col).strip().lower()
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("ß", "ss")):
        s = s.replace(a, b)
    for ch in ("[", "]", "%", "(", ")", ".", "/", "€"):
        s = s.replace(ch, " ")
    s = "_".join(s.split())
    return s.strip("_")


def _to_float(value) -> float:
    """Robuster Parser für deutsche Zahlenformate ('1.234,56', '35.000', '97,87')."""
    if value is None:
        return float("nan")
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)

    s = str(value).strip().replace("\u00a0", "").replace(" ", "")
    s = s.replace("€", "").replace("%", "")
    if s == "" or s.lower() in {"nan", "none", "-", "n/a"}:
        return float("nan")

    if "," in s:
        # Komma = Dezimaltrenner, Punkt = Tausendertrenner
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        # Nur Punkte: '35.000' ist Tausender, '97.87' ist Dezimal
        teile = s.split(".")
        if len(teile) > 1 and all(len(t) == 3 for t in teile[1:]) and len(teile[0]) <= 3:
            s = s.replace(".", "")

    try:
        return float(s)
    except ValueError:
        return float("nan")


def pruefe_personenbezug(columns) -> list:
    """Gibt alle Spalten zurück, die auf personenbezogene Daten hindeuten."""
    treffer = []
    for col in columns:
        norm = _normalise_column(col)
        if any(frag in norm for frag in DEPOT_GESPERRTE_FRAGMENTE):
            treffer.append(str(col))
    return treffer


def load_depot_csv(source) -> pd.DataFrame:
    """
    Liest eine Depot-CSV (Semikolon, UTF-8) ein, normalisiert die Spaltennamen
    und lehnt Dateien mit personenbezogenen Spalten ab.

    Raises
    ------
    PermissionError
        Wenn die Datei mutmaßlich personenbezogene Spalten enthält.
    KeyError
        Wenn Pflichtspalten fehlen.
    ValueError
        Wenn die Datei nicht als CSV lesbar ist.
    """
    if hasattr(source, "seek"):
        source.seek(0)

    df = None
    for sep in (";", ",", "\t"):
        if hasattr(source, "seek"):
            source.seek(0)
        try:
            kandidat = pd.read_csv(source, sep=sep, dtype=str, encoding="utf-8-sig")
        except Exception:
            continue
        if kandidat.shape[1] > 1:
            df = kandidat
            break

    if df is None:
        raise ValueError(
            "Die Datei konnte nicht als CSV gelesen werden. "
            "Erwartet wird eine semikolongetrennte Datei in UTF-8."
        )

    treffer = pruefe_personenbezug(df.columns)
    if treffer:
        raise PermissionError(
            "Die Datei enthält mutmaßlich personenbezogene Spalten: "
            + ", ".join(treffer)
            + ". Bitte diese Spalten vor dem Upload entfernen."
        )

    umbenennung = {}
    for col in df.columns:
        norm = _normalise_column(col)
        umbenennung[col] = DEPOT_SPALTEN_ALIASE.get(norm, norm)
    df = df.rename(columns=umbenennung)
    df = df.loc[:, ~df.columns.duplicated()]

    fehlend = [c for c in DEPOT_PFLICHTSPALTEN if c not in df.columns]
    if fehlend:
        raise KeyError("Pflichtspalten fehlen: " + ", ".join(fehlend))

    if "isin" not in df.columns and "wkn" not in df.columns:
        raise KeyError("Es muss mindestens eine der Spalten 'isin' oder 'wkn' vorhanden sein.")

    for col in ("bestand", "kurs", "devisenkurs", "kurswert_eur",
                "ertrag_je_einheit", "ertrag_pa_eur"):
        if col in df.columns:
            df[col] = df[col].map(_to_float)

    for col in ("assetklasse", "ertragsart", "ertrag_basis"):
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.lower()

    if "devisenkurs" not in df.columns:
        df["devisenkurs"] = 1.0
    df["devisenkurs"] = df["devisenkurs"].fillna(1.0).replace(0.0, 1.0)

    df = df[df["kurswert_eur"].notna()].reset_index(drop=True)
    return df


def berechne_ertraege(df: pd.DataFrame) -> tuple:
    """
    Ermittelt je Position den Jahresertrag in EUR und prüft ihn gegen einen
    gelieferten Wert.

    Returns
    -------
    tuple
        (DataFrame mit zusätzlicher Spalte 'ertrag_pa_eur_calc', Liste von Warnungen)
    """
    warnungen = []
    out = df.copy()
    berechnet = []

    for i, row in out.iterrows():
        art   = str(row.get("ertragsart", "")).strip().lower()
        basis = str(row.get("ertrag_basis", "")).strip().lower()
        je    = _to_float(row.get("ertrag_je_einheit"))
        best  = _to_float(row.get("bestand"))
        fx    = _to_float(row.get("devisenkurs"))
        fx    = fx if np.isfinite(fx) and fx != 0.0 else 1.0
        gelie = _to_float(row.get("ertrag_pa_eur"))
        name  = row.get("name", f"Zeile {i + 2}")

        if art in _KEIN_ERTRAG_ARTEN:
            berechnet.append(0.0)
            if art.startswith("thesaur"):
                warnungen.append(
                    f"{name}: thesaurierend, Jahreswert vereinbarungsgemäß mit 0 € angesetzt."
                )
            continue

        wert = float("nan")
        if basis == "betrag_gesamt":
            wert = gelie
        elif basis == "je_stueck" and np.isfinite(je) and np.isfinite(best):
            wert = je * best / fx
        elif basis == "prozent_nominal" and np.isfinite(je) and np.isfinite(best):
            wert = best * je / 100.0 / fx

        if not np.isfinite(wert):
            if np.isfinite(gelie):
                wert = gelie
                if basis not in ("betrag_gesamt", "", "nan"):
                    warnungen.append(
                        f"{name}: Ertrag nicht aus 'ertrag_basis' herleitbar, "
                        f"gelieferter Wert 'ertrag_pa_eur' übernommen."
                    )
            else:
                wert = 0.0
                warnungen.append(f"{name}: kein Ertrag ermittelbar, mit 0 € angesetzt.")
        elif np.isfinite(gelie) and basis != "betrag_gesamt":
            if abs(wert) > 1e-9 and abs(gelie - wert) / abs(wert) > 0.01:
                warnungen.append(
                    f"{name}: gelieferter Jahresertrag {_de_num(gelie)} € weicht von der "
                    f"Berechnung {_de_num(wert)} € ab (Faktor {gelie / wert:.2f}). "
                    f"Bitte 'ertrag_basis' und 'ertrag_je_einheit' prüfen."
                )

        berechnet.append(float(wert))

    out["ertrag_pa_eur_calc"] = berechnet
    return out, warnungen


def _de_num(x: float, nachkomma: int = 2) -> str:
    """Zahl im deutschen Format, ohne Währungszeichen."""
    if not np.isfinite(x):
        return "–"
    s = f"{x:,.{nachkomma}f}"
    return s.replace(",", "#").replace(".", ",").replace("#", ".")


def compute_niessbrauch_aus_depot(
    df: pd.DataFrame,
    restlebenserwartung: float,
    wiederanlagerendite: float,
    stichtag: Optional[pd.Timestamp] = None,
    cap_jahreswert: bool = True,
) -> Dict[str, object]:
    """
    Nießbrauchswert auf Basis der konkreten Depotausschüttungen.

    Rentenpositionen: Kupon bis zur Fälligkeit, danach Wiederanlage des
    Rückzahlungsbetrags (Nominal zu 100 %) zur unterstellten Wiederanlagerendite.
    Beide Phasen werden über die Restlebenserwartung T zeitgewichtet gemittelt:

        jahreswert = (min(t_f, T) * ertrag_heute + max(0, T - t_f) * ertrag_wiederanlage) / T

    Die Gewichtung ist undiskontiert und damit eine Näherung, weil der
    Vervielfältiger nach § 14 BewG ein Barwertfaktor ist. Späte Perioden werden
    dadurch leicht übergewichtet. Die exakte Alternative wäre eine Aufteilung in
    einen befristeten und einen aufgeschobenen Nießbrauch mit getrennten
    Vervielfältigern; das ist mit dem Steuerberater abzustimmen.

    Deckelung nach § 16 BewG auf Depotwert / 18,6 (Summe der Kurswerte aus der Datei).
    """
    if stichtag is None:
        if "stichtag" in df.columns and df["stichtag"].notna().any():
            stichtag = pd.to_datetime(df["stichtag"].dropna().iloc[0], errors="coerce")
    if stichtag is None or pd.isna(stichtag):
        stichtag = pd.Timestamp.today().normalize()

    T = float(restlebenserwartung)
    daten, warnungen = berechne_ertraege(df)

    jahreswerte       = []
    restlaufzeiten    = []
    ertrag_nach_liste = []

    for _, row in daten.iterrows():
        ertrag_heute = float(row["ertrag_pa_eur_calc"])
        klasse       = str(row.get("assetklasse", "")).strip().lower()
        name         = row.get("name", "")
        rl           = float("nan")
        e_nach       = float("nan")

        if klasse in _RENTEN_KLASSEN:
            faellig = pd.to_datetime(row.get("faelligkeit"), errors="coerce")
            if pd.isna(faellig):
                warnungen.append(
                    f"{name}: keine Fälligkeit angegeben, Kupon wird unbefristet "
                    f"fortgeschrieben (keine Wiederanlage unterstellt)."
                )
                jahreswerte.append(ertrag_heute)
                restlaufzeiten.append(float("nan"))
                ertrag_nach_liste.append(float("nan"))
                continue

            t_f = max(0.0, (faellig - stichtag).days / 365.25)
            rl  = t_f

            nominal = _to_float(row.get("bestand"))
            fx      = _to_float(row.get("devisenkurs"))
            fx      = fx if np.isfinite(fx) and fx != 0.0 else 1.0
            rueckzahlung = (nominal / fx) if np.isfinite(nominal) else float(row["kurswert_eur"])
            e_nach = rueckzahlung * wiederanlagerendite

            if T <= 0:
                jw = ertrag_heute
            elif t_f >= T:
                jw = ertrag_heute
            else:
                jw = (t_f * ertrag_heute + (T - t_f) * e_nach) / T
            jahreswerte.append(jw)
        else:
            jahreswerte.append(ertrag_heute)

        restlaufzeiten.append(rl)
        ertrag_nach_liste.append(e_nach)

    daten["restlaufzeit_jahre"]  = restlaufzeiten
    daten["ertrag_wiederanlage"] = ertrag_nach_liste
    daten["jahreswert_effektiv"] = jahreswerte

    vermoegen      = float(daten["kurswert_eur"].sum())
    jahreswert_roh = float(daten["jahreswert_effektiv"].sum())
    ertrag_heute   = float(daten["ertrag_pa_eur_calc"].sum())

    jahreswert_cap = vermoegen / 18.6
    cap_aktiv      = cap_jahreswert and (jahreswert_roh > jahreswert_cap)
    jahreswert     = jahreswert_cap if cap_aktiv else jahreswert_roh

    vervielfaeltiger = get_vervielfaeltiger(T)

    renten = daten[daten["assetklasse"].isin(_RENTEN_KLASSEN)]
    if len(renten) > 0 and renten["restlaufzeit_jahre"].notna().any():
        maske = renten["restlaufzeit_jahre"].notna()
        gew   = renten.loc[maske, "kurswert_eur"]
        rlz   = float((renten.loc[maske, "restlaufzeit_jahre"] * gew).sum() / gew.sum()) \
            if gew.sum() > 0 else float("nan")
    else:
        rlz = float("nan")

    return {
        "daten":               daten,
        "warnungen":           warnungen,
        "stichtag":            stichtag,
        "vermoegen":           vermoegen,
        "ertrag_heute":        ertrag_heute,
        "jahreswert_roh":      jahreswert_roh,
        "jahreswert":          jahreswert,
        "jahreswert_cap":      jahreswert_cap,
        "cap_aktiv":           cap_aktiv,
        "vervielfaeltiger":    vervielfaeltiger,
        "niessbrauchswert":    jahreswert * vervielfaeltiger,
        "rendite_gewichtet":   (jahreswert_roh / vermoegen) if vermoegen > 0 else 0.0,
        "restlaufzeit_renten": rlz,
        "rentenanteil":        float(renten["kurswert_eur"].sum() / vermoegen) if vermoegen > 0 else 0.0,
    }


DEPOT_MUSTER_CSV = (
    "isin;wkn;name;assetklasse;bestand;waehrung;kurs;devisenkurs;kurswert_eur;"
    "ertrag_basis;ertrag_je_einheit;ertrag_pa_eur;ertragsart;zahlungsfrequenz;"
    "faelligkeit;ertrag_quelle;stichtag\n"
    "US00287Y1091;US00287Y1091;AbbVie Inc.;aktien;116;USD;258,15;1,1652;25.700,79;"
    "je_stueck;6,63;660,36;dividende;quartal;;letzte_ausschuettung;2026-08-28\n"
    "DE0008404005;840400;Allianz SE;aktien;67;EUR;450,50;1;30.183,50;"
    "je_stueck;17,03;1.140,89;dividende;jaehrlich;;letzte_ausschuettung;2026-08-28\n"
    "XS3229496180;;Deutsche Post IHS 3,0 % 25.11.31;renten;35.000;EUR;97,87;1;35.049,52;"
    "prozent_nominal;3,00;1.050,00;kupon;jaehrlich;2031-11-25;prospekt_kupon;2026-08-28\n"
    "XS3274805376;;E.ON IHS 3,448 % 19.01.34;renten;35.000;EUR;96,77;1;34.601,59;"
    "prozent_nominal;3,448;1.206,80;kupon;jaehrlich;2034-01-19;prospekt_kupon;2026-08-28\n"
    "DE000A0S9GB0;A0S9GB;Gold (Xetra-Gold);edelmetall;300;EUR;72,50;1;21.750,00;"
    "betrag_gesamt;;0,00;kein_ertrag;;;;2026-08-28\n"
    ";;Liquiditaet;liquiditaet;;EUR;;1;12.500,00;"
    "betrag_gesamt;;0,00;kein_ertrag;;;;2026-08-28\n"
)


# ---------------------------------------------------------------------------
# SCHENKUNG UNTER NIESSBRAUCHSVORBEHALT
# (§§ 14, 16 BewG, §§ 10, 15, 16, 19 ErbStG)
# ---------------------------------------------------------------------------

# Amtliche Vervielfältiger nach § 14 Abs. 1 BewG.
# Quelle: BMF-Schreiben vom 21.10.2025, Az. IV D 4 - S 3104/00002/011/028,
# Sterbetafel 2022/2024 des Statistischen Bundesamtes, Rechnungszins 5,5 %.
# Gültig für Bewertungsstichtage ab dem 01.01.2026.
#
# Aufbau: vollendetes Lebensalter -> (Lebenserwartung Mann, Vervielfältiger Mann,
#                                     Lebenserwartung Frau, Vervielfältiger Frau)
#
# ACHTUNG: Für Bewertungsstichtage ab dem 01.01.2027 gilt eine neue Tabelle
# (BMF-Schreiben vom 22.10.2026, Az. IV D 4 - S 3104/00002/016/003, Sterbetafel
# 2023/2025). Diese ist vor dem 01.01.2027 als _BMF_VF_2027 zu ergänzen und in
# _BMF_VF_TABELLEN einzutragen. Siehe dort.
_BMF_VF_2026 = {
      0: (78.47, 18.402, 83.19, 18.465),
      1: (77.73, 18.391, 82.44, 18.456),
      2: (76.75, 18.375, 81.45, 18.443),
      3: (75.77, 18.359, 80.47, 18.430),
      4: (74.78, 18.341, 79.47, 18.417),
      5: (73.79, 18.322, 78.48, 18.402),
      6: (72.79, 18.303, 77.49, 18.387),
      7: (71.80, 18.282, 76.50, 18.371),
      8: (70.81, 18.260, 75.50, 18.354),
      9: (69.81, 18.237, 74.51, 18.336),
     10: (68.82, 18.213, 73.51, 18.317),
     11: (67.83, 18.187, 72.52, 18.297),
     12: (66.83, 18.160, 71.52, 18.276),
     13: (65.84, 18.132, 70.53, 18.254),
     14: (64.84, 18.101, 69.53, 18.230),
     15: (63.85, 18.070, 68.54, 18.206),
     16: (62.86, 18.037, 67.55, 18.180),
     17: (61.88, 18.002, 66.56, 18.152),
     18: (60.89, 17.965, 65.57, 18.124),
     19: (59.92, 17.926, 64.58, 18.093),
     20: (58.94, 17.886, 63.60, 18.062),
     21: (57.97, 17.843, 62.61, 18.028),
     22: (57.00, 17.799, 61.62, 17.992),
     23: (56.02, 17.751, 60.63, 17.955),
     24: (55.05, 17.701, 59.64, 17.915),
     25: (54.07, 17.649, 58.65, 17.873),
     26: (53.09, 17.593, 57.66, 17.829),
     27: (52.12, 17.535, 56.68, 17.783),
     28: (51.14, 17.473, 55.69, 17.735),
     29: (50.17, 17.409, 54.70, 17.683),
     30: (49.19, 17.340, 53.71, 17.629),
     31: (48.22, 17.269, 52.73, 17.572),
     32: (47.24, 17.193, 51.74, 17.511),
     33: (46.27, 17.113, 50.76, 17.448),
     34: (45.30, 17.030, 49.78, 17.382),
     35: (44.34, 16.942, 48.80, 17.312),
     36: (43.37, 16.850, 47.82, 17.238),
     37: (42.41, 16.753, 46.84, 17.160),
     38: (41.46, 16.652, 45.86, 17.078),
     39: (40.50, 16.545, 44.89, 16.993),
     40: (39.55, 16.434, 43.92, 16.903),
     41: (38.60, 16.317, 42.95, 16.808),
     42: (37.65, 16.193, 41.99, 16.709),
     43: (36.71, 16.065, 41.02, 16.604),
     44: (35.77, 15.930, 40.06, 16.494),
     45: (34.83, 15.788, 39.10, 16.379),
     46: (33.90, 15.640, 38.14, 16.258),
     47: (32.97, 15.485, 37.18, 16.130),
     48: (32.05, 15.323, 36.23, 15.997),
     49: (31.14, 15.155, 35.28, 15.856),
     50: (30.22, 14.977, 34.34, 15.711),
     51: (29.32, 14.794, 33.40, 15.557),
     52: (28.43, 14.605, 32.47, 15.398),
     53: (27.54, 14.406, 31.54, 15.230),
     54: (26.66, 14.199, 30.61, 15.054),
     55: (25.78, 13.983, 29.70, 14.873),
     56: (24.92, 13.762, 28.78, 14.680),
     57: (24.07, 13.533, 27.87, 14.481),
     58: (23.22, 13.293, 26.97, 14.273),
     59: (22.39, 13.048, 26.08, 14.058),
     60: (21.58, 12.798, 25.19, 13.832),
     61: (20.77, 12.538, 24.32, 13.601),
     62: (19.98, 12.272, 23.45, 13.359),
     63: (19.21, 12.002, 22.59, 13.108),
     64: (18.45, 11.725, 21.74, 12.849),
     65: (17.71, 11.444, 20.91, 12.583),
     66: (16.98, 11.155, 20.08, 12.306),
     67: (16.26, 10.860, 19.26, 12.020),
     68: (15.56, 10.561, 18.45, 11.725),
     69: (14.86, 10.251, 17.65, 11.421),
     70: (14.18,  9.938, 16.86, 11.107),
     71: (13.51,  9.619, 16.07, 10.780),
     72: (12.85,  9.293, 15.30, 10.447),
     73: (12.20,  8.960, 14.54, 10.105),
     74: (11.57,  8.627, 13.79,  9.754),
     75: (10.94,  8.282, 13.05,  9.393),
     76: (10.33,  7.936, 12.32,  9.022),
     77: ( 9.73,  7.586, 11.61,  8.648),
     78: ( 9.14,  7.230, 10.92,  8.271),
     79: ( 8.56,  6.868, 10.24,  7.885),
     80: ( 8.00,  6.509,  9.57,  7.490),
     81: ( 7.47,  6.158,  8.93,  7.100),
     82: ( 6.94,  5.798,  8.30,  6.703),
     83: ( 6.43,  5.441,  7.69,  6.305),
     84: ( 5.94,  5.089,  7.10,  5.908),
     85: ( 5.47,  4.743,  6.53,  5.512),
     86: ( 5.03,  4.411,  6.00,  5.133),
     87: ( 4.61,  4.086,  5.50,  4.765),
     88: ( 4.22,  3.778,  5.04,  4.418),
     89: ( 3.87,  3.496,  4.61,  4.086),
     90: ( 3.55,  3.234,  4.21,  3.770),
     91: ( 3.25,  2.984,  3.85,  3.480),
     92: ( 2.99,  2.764,  3.53,  3.217),
     93: ( 2.76,  2.566,  3.24,  2.975),
     94: ( 2.56,  2.393,  2.99,  2.764),
     95: ( 2.37,  2.226,  2.75,  2.558),
     96: ( 2.20,  2.076,  2.55,  2.384),
     97: ( 2.06,  1.951,  2.37,  2.226),
     98: ( 1.94,  1.843,  2.22,  2.094),
     99: ( 1.86,  1.771,  2.10,  1.987),
    100: ( 1.76,  1.680,  2.00,  1.897),   # 100 und darüber
}

# Jahrgangsregister. Schlüssel = erstes Jahr, ab dem die Tabelle gilt.
# Die Tabelle für Stichtage ab 2027 wird hier als 2027: _BMF_VF_2027 ergänzt;
# get_vervielfaeltiger_bmf() wählt dann automatisch die richtige aus.
_BMF_VF_TABELLEN = {
    2026: _BMF_VF_2026,
}

GESCHLECHT_OPTIONEN = ("maennlich", "weiblich")


def get_vervielfaeltiger_bmf(
    alter: int,
    geschlecht: str,
    stichtagsjahr: Optional[int] = None,
) -> Dict[str, object]:
    """
    Amtlicher Vervielfältiger und Lebenserwartung nach § 14 Abs. 1 BewG,
    abgelesen aus der BMF-Tabelle nach vollendetem Lebensalter und Geschlecht.

    Es wird NICHT interpoliert: die Tabelle ist nach vollen Lebensjahren
    aufgebaut und wird genau so angewendet.

    Parameters
    ----------
    alter : int
        Vollendetes Lebensalter am Bewertungsstichtag, 0 bis 100.
        Werte über 100 werden auf die Sammelzeile "100 und darüber" abgebildet.
    geschlecht : str
        "maennlich" oder "weiblich".
    stichtagsjahr : int, optional
        Jahr des Bewertungsstichtags. Ohne Angabe wird der jüngste
        hinterlegte Jahrgang verwendet.

    Returns
    -------
    dict mit vervielfaeltiger, lebenserwartung, alter, geschlecht,
    tabelle_ab_jahr und tabelle_veraltet.
    """
    if geschlecht not in GESCHLECHT_OPTIONEN:
        raise ValueError(
            f"geschlecht muss 'maennlich' oder 'weiblich' sein, nicht {geschlecht!r}"
        )

    alter_int = int(alter)
    if alter_int < 0:
        raise ValueError("Das Alter kann nicht negativ sein.")
    alter_key = min(alter_int, 100)

    jahrgaenge = sorted(_BMF_VF_TABELLEN)
    if stichtagsjahr is None:
        gewaehlt = jahrgaenge[-1]
    else:
        passende = [j for j in jahrgaenge if j <= int(stichtagsjahr)]
        gewaehlt = passende[-1] if passende else jahrgaenge[0]

    # True, wenn der Stichtag nach dem jüngsten hinterlegten Jahrgang liegt
    # und deshalb möglicherweise eine neuere amtliche Tabelle gilt.
    veraltet = stichtagsjahr is not None and int(stichtagsjahr) > jahrgaenge[-1]

    le_m, vf_m, le_w, vf_w = _BMF_VF_TABELLEN[gewaehlt][alter_key]
    vf = vf_m if geschlecht == "maennlich" else vf_w
    le = le_m if geschlecht == "maennlich" else le_w

    return {
        "vervielfaeltiger":  float(vf),
        "lebenserwartung":   float(le),
        "alter":             alter_int,
        "geschlecht":        geschlecht,
        "tabelle_ab_jahr":   gewaehlt,
        "tabelle_veraltet":  veraltet,
    }


# ---------------------------------------------------------------------------
# ERBSCHAFT- UND SCHENKUNGSTEUER
# ---------------------------------------------------------------------------

# Persönliche Freibeträge (§ 16 ErbStG) und Steuerklassen (§ 15 ErbStG)
# für Schenkungen unter Lebenden.
#
# Hinweis zu Eltern: der Freibetrag von 100.000 EUR gilt nur bei Erwerben von
# Todes wegen. Bei einer Schenkung greifen 20.000 EUR und Steuerklasse II.
BESCHENKTE: Dict[str, Dict[str, object]] = {
    "ehegatte": {
        "label":       "Ehegatte / eingetragener Lebenspartner",
        "freibetrag":  500_000.0,
        "steuerklasse": 1,
    },
    "kind": {
        "label":       "Tochter / Sohn (auch Stiefkind)",
        "freibetrag":  400_000.0,
        "steuerklasse": 1,
    },
    "enkel_elternteil_verstorben": {
        "label":       "Enkelin / Enkel, Elternteil verstorben",
        "freibetrag":  400_000.0,
        "steuerklasse": 1,
    },
    "enkel": {
        "label":       "Enkelin / Enkel",
        "freibetrag":  200_000.0,
        "steuerklasse": 1,
    },
    "eltern": {
        "label":       "Mutter / Vater (bei Schenkung)",
        "freibetrag":   20_000.0,
        "steuerklasse": 2,
    },
    "geschwister": {
        "label":       "Schwester / Bruder",
        "freibetrag":   20_000.0,
        "steuerklasse": 2,
    },
    "nichte_neffe": {
        "label":       "Nichte / Neffe",
        "freibetrag":   20_000.0,
        "steuerklasse": 2,
    },
    "lebensgefaehrte": {
        "label":       "Partnerin / Partner ohne Trauschein",
        "freibetrag":   20_000.0,
        "steuerklasse": 3,
    },
}

# Steuersätze nach § 19 Abs. 1 ErbStG.
# _ERBSTG_WERTGRENZEN[i] ist die Obergrenze der Stufe i (einschließlich).
_ERBSTG_WERTGRENZEN = (
       75_000.0,
      300_000.0,
      600_000.0,
    6_000_000.0,
   13_000_000.0,
   26_000_000.0,
    float("inf"),
)

_ERBSTG_SAETZE = {
    1: (0.07, 0.11, 0.15, 0.19, 0.23, 0.27, 0.30),
    2: (0.15, 0.20, 0.25, 0.30, 0.35, 0.40, 0.43),
    3: (0.30, 0.30, 0.30, 0.30, 0.50, 0.50, 0.50),
}


def abrunden_erwerb(betrag: float) -> float:
    """Steuerpflichtiger Erwerb, abgerundet auf volle 100 EUR (§ 10 Abs. 1 ErbStG)."""
    if betrag <= 0:
        return 0.0
    return float(int(betrag / 100.0) * 100)


def schenkungsteuer(steuerpflichtiger_erwerb: float, steuerklasse: int) -> Dict[str, float]:
    """
    Schenkungsteuer auf einen bereits um den Freibetrag gekürzten Erwerb.

    Berücksichtigt den Härteausgleich nach § 19 Abs. 3 ErbStG: der Mehrbetrag
    gegenüber der vorhergehenden Wertgrenze wird nur erhoben, soweit er aus der
    Hälfte (Steuersatz bis 30 %) bzw. aus drei Vierteln (Steuersatz über 30 %)
    des die Wertgrenze übersteigenden Betrags gedeckt werden kann.

    Der Erwerb wird vor der Anwendung auf volle 100 EUR abgerundet.
    """
    if steuerklasse not in _ERBSTG_SAETZE:
        raise ValueError(f"Unbekannte Steuerklasse: {steuerklasse!r}")

    erwerb = abrunden_erwerb(steuerpflichtiger_erwerb)
    if erwerb <= 0:
        return {
            "erwerb_abgerundet":  0.0,
            "steuersatz":         0.0,
            "steuer":             0.0,
            "haerteausgleich":    0.0,
        }

    saetze = _ERBSTG_SAETZE[steuerklasse]

    stufe = 0
    for i, grenze in enumerate(_ERBSTG_WERTGRENZEN):
        if erwerb <= grenze:
            stufe = i
            break

    satz         = saetze[stufe]
    steuer_voll  = satz * erwerb
    steuer       = steuer_voll
    haerte       = 0.0

    if stufe > 0:
        grenze_vor      = _ERBSTG_WERTGRENZEN[stufe - 1]
        steuer_an_grenze = saetze[stufe - 1] * grenze_vor
        ueberhang       = erwerb - grenze_vor
        anteil          = 0.5 if satz <= 0.30 else 0.75
        steuer_gedeckelt = steuer_an_grenze + anteil * ueberhang
        if steuer_gedeckelt < steuer_voll:
            steuer = steuer_gedeckelt
            haerte = steuer_voll - steuer_gedeckelt

    return {
        "erwerb_abgerundet":  erwerb,
        "steuersatz":         satz,
        "steuer":             float(steuer),
        "haerteausgleich":    float(haerte),
    }


# ---------------------------------------------------------------------------
# SCHENKUNG UNTER NIESSBRAUCHSVORBEHALT
# ---------------------------------------------------------------------------

# § 16 BewG: der Jahreswert einer Nutzung ist auf 1/18,6 des Werts des
# genutzten Wirtschaftsguts begrenzt.
JAHRESWERT_HOECHSTQUOTE = 1.0 / 18.6

# Grenzen für die Umkehrrechnung. Nähert sich der Nenner
# (1 - Quote x Vervielfältiger) der Null, explodiert der rechnerische
# Schenkungsbetrag.
#
# Unterhalb von _NENNER_MINDEST ist das Ergebnis nicht mehr belastbar und wird
# nicht ausgewiesen. Zwischen _NENNER_MINDEST und _NENNER_HINWEIS ist es
# rechnerisch korrekt, der Hebel aber so groß (Schenkung über dem Fünffachen
# des Freibetrags), dass er im Ergebnis gekennzeichnet gehört.
_NENNER_MINDEST = 0.02
_NENNER_HINWEIS = 0.20


def compute_schenkung_mit_niessbrauch(
    beschenkter: str,
    alter: int,
    geschlecht: str,
    jahreswert_quote: float,
    stichtagsjahr: Optional[int] = None,
    vermoegen: Optional[float] = None,
    freibetrag_verbraucht: float = 0.0,
) -> Dict[str, object]:
    """
    Ermittelt, welcher Betrag unter Nießbrauchsvorbehalt verschenkt werden kann,
    ohne dass Schenkungsteuer anfällt, und beziffert den Steuervorteil
    gegenüber einer Schenkung ohne Nießbrauchsvorbehalt.

    Rechenweg
    ---------
    Der steuerpflichtige Erwerb ist der Schenkungsbetrag abzüglich des
    Kapitalwerts des vorbehaltenen Nießbrauchs:

        Erwerb = S - S x Quote x Vervielfältiger

    Gesucht ist das S, bei dem der Erwerb genau dem verfügbaren Freibetrag
    entspricht:

        S = Freibetrag / (1 - Quote x Vervielfältiger)

    Parameters
    ----------
    beschenkter : str
        Schlüssel aus BESCHENKTE.
    alter, geschlecht : int, str
        Des Nießbrauchers, also des Schenkers.
    jahreswert_quote : float
        Laufender Ertrag des Vermögens als Anteil, z. B. 0.0306 für 3,06 % p.a.
        Wird nach § 16 BewG auf 1/18,6 gedeckelt.
    stichtagsjahr : int, optional
        Jahr des Bewertungsstichtags, steuert die Wahl der BMF-Tabelle.
    vermoegen : float, optional
        Tatsächlich vorhandenes Vermögen. Wird nur zum Vergleich ausgewiesen,
        nicht in die Rechnung einbezogen.
    freibetrag_verbraucht : float
        Innerhalb der letzten zehn Jahre bereits ausgeschöpfter Freibetrag
        (§ 14 ErbStG). Wird vom persönlichen Freibetrag abgezogen.
    """
    if beschenkter not in BESCHENKTE:
        raise ValueError(f"Unbekannter Beschenkter: {beschenkter!r}")

    stamm         = BESCHENKTE[beschenkter]
    steuerklasse  = int(stamm["steuerklasse"])
    freibetrag_voll = float(stamm["freibetrag"])
    freibetrag    = max(0.0, freibetrag_voll - max(0.0, float(freibetrag_verbraucht)))

    vf_info = get_vervielfaeltiger_bmf(alter, geschlecht, stichtagsjahr)
    vf      = vf_info["vervielfaeltiger"]

    quote_roh  = max(0.0, float(jahreswert_quote))
    quote_cap  = quote_roh > JAHRESWERT_HOECHSTQUOTE
    quote      = min(quote_roh, JAHRESWERT_HOECHSTQUOTE)

    nenner      = 1.0 - quote * vf
    belastbar   = nenner >= _NENNER_MINDEST
    hoher_hebel = belastbar and nenner < _NENNER_HINWEIS

    if nenner <= 0:
        schenkung = float("inf")
    else:
        schenkung = freibetrag / nenner

    if belastbar and freibetrag > 0:
        niessbrauchswert = schenkung * quote * vf
        jahreswert_eur   = schenkung * quote
    else:
        niessbrauchswert = float("nan")
        jahreswert_eur   = float("nan")

    # Steuer auf die Schenkung MIT Nießbrauchsvorbehalt: der Erwerb entspricht
    # konstruktionsgemäß genau dem Freibetrag, die Steuer ist also null.
    steuer_mit = schenkungsteuer(0.0, steuerklasse)

    # Steuer auf denselben Schenkungsbetrag OHNE Nießbrauchsvorbehalt:
    # der Erwerb ist dann um den Kapitalwert des Nießbrauchs höher.
    if belastbar and freibetrag > 0:
        steuer_ohne = schenkungsteuer(schenkung - freibetrag, steuerklasse)
    else:
        steuer_ohne = {
            "erwerb_abgerundet": float("nan"),
            "steuersatz":        float("nan"),
            "steuer":            float("nan"),
            "haerteausgleich":   float("nan"),
        }

    return {
        "beschenkter":           beschenkter,
        "beschenkter_label":     stamm["label"],
        "steuerklasse":          steuerklasse,
        "freibetrag_voll":       freibetrag_voll,
        "freibetrag_verbraucht": float(freibetrag_verbraucht),
        "freibetrag":            freibetrag,
        "alter":                 vf_info["alter"],
        "geschlecht":            geschlecht,
        "lebenserwartung":       vf_info["lebenserwartung"],
        "vervielfaeltiger":      vf,
        "tabelle_ab_jahr":       vf_info["tabelle_ab_jahr"],
        "tabelle_veraltet":      vf_info["tabelle_veraltet"],
        "jahreswert_quote_roh":  quote_roh,
        "jahreswert_quote":      quote,
        "quote_gedeckelt":       quote_cap,
        "nenner":                nenner,
        "belastbar":             belastbar,
        "hoher_hebel":           hoher_hebel,
        "uebersteigt_vermoegen": (
            bool(belastbar and vermoegen is not None and schenkung > float(vermoegen))
        ),
        "schenkungsbetrag":      schenkung,
        "niessbrauchswert":      niessbrauchswert,
        "jahreswert_eur":        jahreswert_eur,
        "steuer_mit_niessbrauch":  steuer_mit["steuer"],
        "steuer_ohne_niessbrauch": steuer_ohne["steuer"],
        "steuersatz_ohne":         steuer_ohne["steuersatz"],
        "erwerb_ohne_abgerundet":  steuer_ohne["erwerb_abgerundet"],
        "haerteausgleich":         steuer_ohne["haerteausgleich"],
        "steuervorteil":           steuer_ohne["steuer"] - steuer_mit["steuer"],
        "vermoegen":               vermoegen,
    }


# ---------------------------------------------------------------------------
# LOGIN AUTHENTICATION
# ---------------------------------------------------------------------------

def check_login():
    import streamlit as st

    USERS = st.secrets["passwords"]

    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False
        st.session_state.username  = ""

    def verify_password():
        username = st.session_state.get("username_input", "")
        password = st.session_state.get("password_input", "")
        if username in USERS and USERS[username] == password:
            st.session_state.logged_in = True
            st.session_state.username  = username
            return True
        return False

    if not st.session_state.logged_in:
        st.title("Ausschüttungs-VV Rechner | Fürst Fugger Privatbank")
        st.write("Bitte melden Sie sich an, um fortzufahren.")

        st.text_input("Benutzername", key="username_input")
        st.text_input("Passwort", type="password", key="password_input")

        if st.button("Einloggen"):
            if verify_password():
                st.success("Erfolgreich eingeloggt!")
                st.rerun()
            else:
                st.error("❌ Falscher Benutzername oder Passwort")

        return False
    else:
        with st.sidebar:
            st.write(f"👤 Angemeldet als: **{st.session_state.username}**")
            if st.button("Ausloggen"):
                st.session_state.logged_in = False
                st.session_state.username  = ""
                st.rerun()

        return True


# ---------------------------------------------------------------------------
# STREAMLIT APP
# ---------------------------------------------------------------------------

def run_app() -> None:
    import tempfile
    import streamlit as st

    if not check_login():
        st.stop()

    st.set_page_config(
        page_title="Verrentungs-Simulation (MSCI World + REXP + Gold)",
        layout="wide",
    )
    st.title("Verrentungs-Simulation: MSCI World, REXP und Gold")
    st.markdown(
        "Diese Anwendung ist für Beratungsgespräche gedacht. "
        "Sie dient der Visualisierung Ihrer Möglichkeiten im Beratungsgespräch und ist als Ergänzung "
        "zu unserer Broschüre konzipiert. Bitte beachten Sie, dass alle rechtsverbindlichen Details "
        "sowie die wichtigen Risikohinweise vollständig in der begleitenden Broschüre enthalten sind. "
        'Änderungen werden erst nach Klick auf „Berechnung starten" übernommen.'
    )

    default_file_exists = DATA_FILE.is_file()

    def _euro_str(x: float) -> str:
        return f"{x:,.0f} €".replace(",", ".")

    def _fmt_date_ym(d: pd.Timestamp) -> str:
        if isinstance(d, pd.Timestamp):
            return d.strftime("%Y-%m")
        return str(d)

    def _simulate_path_for_start_date(
        portfolio_returns: pd.Series,
        sim_cfg: SimulationConfig,
        tax_rate: float,
        start_date: pd.Timestamp,
    ) -> pd.DataFrame:
        periods = sim_cfg.horizon_years * sim_cfg.periods_per_year
        idx     = portfolio_returns.index.get_indexer([pd.to_datetime(start_date)])[0]
        if idx < 0:
            raise ValueError("Startdatum der Kohorte wurde in der Renditereihe nicht gefunden.")
        window = portfolio_returns.iloc[idx:idx + periods]
        cfg = SimulationConfig(
            annual_withdrawal_rate=sim_cfg.annual_withdrawal_rate,
            initial_wealth=sim_cfg.initial_wealth,
            periods_per_year=sim_cfg.periods_per_year,
            horizon_years=sim_cfg.horizon_years,
        )
        return simulate_constant_withdrawal(window, cfg, tax_rate=tax_rate)

    def _init_defaults() -> None:
        st.session_state.setdefault("erweitert", False)

        if default_file_exists:
            st.session_state.setdefault("datenquelle", "Standardpfad verwenden")
        else:
            st.session_state.setdefault("datenquelle", "Excel-Datei hochladen")

        st.session_state.setdefault("excel_path_input", str(DATA_FILE))
        st.session_state.setdefault("uploaded_file", None)

        st.session_state.setdefault("sheet_name",  "Import_Daten")
        st.session_state.setdefault("date_column", "Dates")
        st.session_state.setdefault("cpi_column",  "Inflation DE")
        st.session_state.setdefault("col_msci",    "NDDUWI Index")
        st.session_state.setdefault("col_rexp",    "REXP Index")
        st.session_state.setdefault("col_gold",    "Gold")

        st.session_state.setdefault("w_msci_pct", float(PORTFOLIO_WEIGHTS.get("msci_world", 0.60) * 100.0))
        st.session_state.setdefault("w_rexp_pct", float(PORTFOLIO_WEIGHTS.get("rexp",       0.35) * 100.0))
        st.session_state.setdefault("w_gold_pct", float(PORTFOLIO_WEIGHTS.get("Gold",       0.05) * 100.0))

        st.session_state.setdefault("apply_fees",    APPLY_FEES)
        st.session_state.setdefault("annual_fee_pct", float(ANNUAL_FEE * 100.0))

        st.session_state.setdefault("apply_tax",    APPLY_TAX)
        st.session_state.setdefault("tax_rate_pct", float(CAPITAL_GAINS_TAX_RATE * 100.0))

        st.session_state.setdefault("use_inflation",  USE_INFLATION)
        st.session_state.setdefault("withdrawal_eur", float(WITHDRAWAL_RATE * INITIAL_WEALTH))
        st.session_state.setdefault("initial_wealth", float(INITIAL_WEALTH))
        st.session_state.setdefault("horizon_years",  int(HORIZON_YEARS))

        st.session_state.setdefault("rate_min_pct",  float(SUCCESS_RATE_MIN  * 100.0))
        st.session_state.setdefault("rate_max_pct",  float(SUCCESS_RATE_MAX  * 100.0))
        st.session_state.setdefault("rate_step_pp",  float(SUCCESS_RATE_STEP * 100.0))
        st.session_state.setdefault("show_gross_line", False)

        st.session_state.setdefault("results",                None)
        st.session_state.setdefault("last_config_fingerprint", None)

        # Nießbrauch-Defaults
        st.session_state.setdefault("nb_restleben",      20.0)
        st.session_state.setdefault("nb_dividende_pct",   1.0)
        st.session_state.setdefault("nb_kupon_pct",        3.0)
        st.session_state.setdefault("nb_gold_pct",         0.0)

        # Depot-Import für den Nießbrauch
        st.session_state.setdefault("nb_wiederanlage_pct", 3.0)
        st.session_state.setdefault("nb_depot_fehler",     None)

        # Schenkung unter Nießbrauchsvorbehalt
        st.session_state.setdefault("sk_alter",             70)
        st.session_state.setdefault("sk_geschlecht",        "maennlich")
        st.session_state.setdefault("sk_beschenkter",       "kind")
        st.session_state.setdefault("sk_quote_pct",         3.00)
        st.session_state.setdefault("sk_quote_uebernehmen", True)
        st.session_state.setdefault("sk_verbraucht",        0.0)
        st.session_state.setdefault("sk_stichtagsjahr",     int(pd.Timestamp.today().year))

    def _reset_settings() -> None:
        keys_to_clear = [
            "erweitert", "datenquelle", "excel_path_input", "uploaded_file",
            "sheet_name", "date_column", "cpi_column", "col_msci", "col_rexp", "col_gold",
            "w_msci_pct", "w_rexp_pct", "w_gold_pct",
            "apply_fees", "annual_fee_pct", "apply_tax", "tax_rate_pct",
            "use_inflation", "withdrawal_eur", "initial_wealth", "horizon_years",
            "rate_min_pct", "rate_max_pct", "rate_step_pp", "show_gross_line",
            "results", "last_config_fingerprint",
            "nb_restleben", "nb_dividende_pct", "nb_kupon_pct", "nb_gold_pct",
            "nb_wiederanlage_pct", "nb_depot_fehler", "nb_depot_upload",
            "sk_alter", "sk_geschlecht", "sk_beschenkter", "sk_quote_pct",
            "sk_quote_uebernehmen", "sk_verbraucht", "sk_stichtagsjahr",
        ]
        for k in keys_to_clear:
            if k in st.session_state:
                del st.session_state[k]
        _init_defaults()

    def _resolve_excel_path() -> Optional[Path]:
        if st.session_state["datenquelle"] == "Standardpfad verwenden":
            return DATA_FILE if default_file_exists else None
        if st.session_state["datenquelle"] == "Pfad zur Excel-Datei eingeben":
            p = Path(st.session_state["excel_path_input"])
            return p if p.is_file() else None
        return None

    def _load_panel_from_source() -> pd.DataFrame:
        asset_columns = {
            "msci_world": st.session_state["col_msci"],
            "rexp":       st.session_state["col_rexp"],
            "Gold":       st.session_state["col_gold"],
        }

        datenquelle = st.session_state["datenquelle"]

        if datenquelle in ("Standardpfad verwenden", "Pfad zur Excel-Datei eingeben"):
            excel_path = _resolve_excel_path()
            if excel_path is None:
                raise FileNotFoundError("Excel-Datei wurde nicht gefunden.")
            data_cfg = DataConfig(
                excel_path=excel_path,
                sheet_name=st.session_state["sheet_name"],
                date_column=st.session_state["date_column"],
                cpi_column=st.session_state["cpi_column"],
                asset_columns=asset_columns,
            )
            return load_market_data(data_cfg)

        uploaded_file = st.session_state.get("uploaded_file", None)
        if uploaded_file is None:
            raise ValueError("Keine Excel-Datei hochgeladen.")

        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp.write(uploaded_file.getbuffer())
            temp_path = Path(tmp.name)

        data_cfg = DataConfig(
            excel_path=temp_path,
            sheet_name=st.session_state["sheet_name"],
            date_column=st.session_state["date_column"],
            cpi_column=st.session_state["cpi_column"],
            asset_columns=asset_columns,
        )
        return load_market_data(data_cfg)

    def _current_config_fingerprint() -> tuple:
        uploaded     = st.session_state.get("uploaded_file", None)
        uploaded_sig = None
        if uploaded is not None:
            try:
                uploaded_sig = (uploaded.name, uploaded.size)
            except Exception:
                uploaded_sig = "uploaded"

        return (
            st.session_state.get("datenquelle"),
            st.session_state.get("excel_path_input"),
            uploaded_sig,
            st.session_state.get("sheet_name"),
            st.session_state.get("date_column"),
            st.session_state.get("cpi_column"),
            st.session_state.get("col_msci"),
            st.session_state.get("col_rexp"),
            st.session_state.get("col_gold"),
            float(st.session_state.get("w_msci_pct")),
            float(st.session_state.get("w_rexp_pct")),
            float(st.session_state.get("w_gold_pct")),
            bool(st.session_state.get("apply_fees")),
            float(st.session_state.get("annual_fee_pct")),
            bool(st.session_state.get("apply_tax")),
            float(st.session_state.get("tax_rate_pct")),
            bool(st.session_state.get("use_inflation")),
            float(st.session_state.get("withdrawal_eur")),
            float(st.session_state.get("initial_wealth")),
            int(st.session_state.get("horizon_years")),
            float(st.session_state.get("rate_min_pct")),
            float(st.session_state.get("rate_max_pct")),
            float(st.session_state.get("rate_step_pp")),
            bool(st.session_state.get("show_gross_line")),
        )

    _init_defaults()

    # ---------------------------------------------------------------------------
    # SIDEBAR
    # ---------------------------------------------------------------------------

    st.sidebar.header("Einstellungen")

    c_btn1, c_btn2 = st.sidebar.columns(2)
    with c_btn1:
        run_clicked = st.button("Berechnung starten", type="primary")
    with c_btn2:
        if st.button("Zurücksetzen"):
            _reset_settings()
            st.rerun()

    st.sidebar.markdown("")

    st.session_state["erweitert"] = st.sidebar.checkbox(
        "Erweiterte Einstellungen anzeigen",
        value=st.session_state["erweitert"],
        help="Wenn deaktiviert, werden nur die wichtigsten Parameter angezeigt.",
    )

    if default_file_exists:
        daten_optionen = ("Standardpfad verwenden", "Excel-Datei hochladen")
    else:
        daten_optionen = ("Excel-Datei hochladen",)

    if st.session_state["erweitert"]:
        daten_optionen = daten_optionen + ("Pfad zur Excel-Datei eingeben",)

    st.session_state["datenquelle"] = st.sidebar.radio(
        "Datenquelle",
        daten_optionen,
        index=list(daten_optionen).index(st.session_state["datenquelle"])
        if st.session_state["datenquelle"] in daten_optionen
        else 0,
    )

    if st.session_state["datenquelle"] == "Standardpfad verwenden":
        st.sidebar.caption(f"Verwendeter Pfad: {DATA_FILE}")
        if not default_file_exists:
            st.sidebar.warning("Standardpfad nicht gefunden. Bitte Datei hochladen oder Pfad eingeben.")
    elif st.session_state["datenquelle"] == "Pfad zur Excel-Datei eingeben":
        st.session_state["excel_path_input"] = st.sidebar.text_input(
            "Excel-Pfad", value=st.session_state["excel_path_input"]
        )
    else:
        st.session_state["uploaded_file"] = st.sidebar.file_uploader(
            "Excel-Datei auswählen", type=["xlsx", "xls"]
        )

    if st.session_state["erweitert"]:
        with st.sidebar.expander("Datenstruktur (Sheet und Spalten)", expanded=False):
            st.session_state["sheet_name"]  = st.text_input("Sheet-Name",               value=st.session_state["sheet_name"])
            st.session_state["date_column"] = st.text_input("Datums-Spalte",             value=st.session_state["date_column"])
            st.session_state["cpi_column"]  = st.text_input("Inflations-Spalte (CPI)",   value=st.session_state["cpi_column"])
            st.session_state["col_msci"]    = st.text_input("MSCI World Spalte",         value=st.session_state["col_msci"])
            st.session_state["col_rexp"]    = st.text_input("REXP Spalte",               value=st.session_state["col_rexp"])
            st.session_state["col_gold"]    = st.text_input("Gold Spalte",               value=st.session_state["col_gold"])

    st.sidebar.divider()
    st.sidebar.subheader("Portfolio")

    st.session_state["w_msci_pct"] = st.sidebar.number_input(
        "MSCI World (%)", min_value=0.0, max_value=100.0,
        value=float(st.session_state["w_msci_pct"]), step=1.0, format="%.1f",
    )
    st.session_state["w_rexp_pct"] = st.sidebar.number_input(
        "REXP (%)", min_value=0.0, max_value=100.0,
        value=float(st.session_state["w_rexp_pct"]), step=1.0, format="%.1f",
    )
    st.session_state["w_gold_pct"] = st.sidebar.number_input(
        "Gold (%)", min_value=0.0, max_value=100.0,
        value=float(st.session_state["w_gold_pct"]), step=1.0, format="%.1f",
    )

    sum_weights_pct = float(
        st.session_state["w_msci_pct"]
        + st.session_state["w_rexp_pct"]
        + st.session_state["w_gold_pct"]
    )
    rest_cash_pct = float(max(0.0, 100.0 - sum_weights_pct))

    m1, m2 = st.sidebar.columns(2)
    with m1:
        st.metric("Summe",      f"{sum_weights_pct:.0f} %")
    with m2:
        st.metric("Liquidität", f"{rest_cash_pct:.0f} %")

    if sum_weights_pct > 100.0 + 1e-9:
        st.sidebar.warning(
            f"Achtung: Die Summe der Gewichte beträgt {sum_weights_pct:.1f} % und ist größer als 100 %.\n"
            "Bitte Gewichte reduzieren. Die Berechnung wird sonst nicht gestartet."
        )
    else:
        st.sidebar.caption("Wenn die Summe unter 100 % liegt, wird der Rest automatisch als Liquidität ergänzt.")

    st.sidebar.divider()
    st.sidebar.subheader("Kosten und Entnahme")

    st.session_state["apply_fees"] = st.sidebar.checkbox("Gebühren berücksichtigen", value=st.session_state["apply_fees"])
    st.session_state["annual_fee_pct"] = st.sidebar.number_input(
        "Gebühr pro Jahr (%)",
        min_value=0.0, max_value=10.0,
        value=float(st.session_state["annual_fee_pct"]),
        step=0.01, format="%.2f",
        disabled=not st.session_state["apply_fees"],
    )

    st.session_state["apply_tax"] = st.sidebar.checkbox("Steuer berücksichtigen", value=st.session_state["apply_tax"])
    st.session_state["tax_rate_pct"] = st.sidebar.number_input(
        "Steuersatz (%)",
        min_value=0.0, max_value=50.0,
        value=float(st.session_state["tax_rate_pct"]),
        step=0.10, format="%.2f",
        disabled=not st.session_state["apply_tax"],
    )

    st.session_state["use_inflation"] = st.sidebar.radio(
        "Rechnungsmodus",
        ("Inflationsbereinigt (real)", "Nominal"),
        index=0 if st.session_state["use_inflation"] else 1,
    ) == "Inflationsbereinigt (real)"

    st.session_state["initial_wealth"] = st.sidebar.number_input(
        "Startvermögen (€)",
        min_value=0.0, max_value=100_000_000.0,
        value=float(st.session_state["initial_wealth"]),
        step=10_000.0, format="%.0f",
    )

    st.session_state["withdrawal_eur"] = st.sidebar.number_input(
        "Entnahme p.a. (€)",
        min_value=0.0,
        max_value=float(st.session_state["initial_wealth"]) if st.session_state["initial_wealth"] > 0 else 10_000_000.0,
        value=float(st.session_state["withdrawal_eur"]),
        step=1_000.0, format="%.0f",
        help="Jährlicher Entnahmebetrag in Euro. Wird automatisch ins Verhältnis zum Startvermögen gesetzt.",
    )

    _initial_wealth_for_rate = float(st.session_state["initial_wealth"])
    _withdrawal_eur_val      = float(st.session_state["withdrawal_eur"])
    _derived_rate_pct        = (
        (_withdrawal_eur_val / _initial_wealth_for_rate * 100.0)
        if _initial_wealth_for_rate > 0 else 0.0
    )
    st.sidebar.caption(f"→ Entspricht einem Entnahmesatz von **{_derived_rate_pct:.2f} % p.a.**")

    st.session_state["horizon_years"] = st.sidebar.number_input(
        "Horizont (Jahre)",
        min_value=5, max_value=60,
        value=int(st.session_state["horizon_years"]),
        step=1,
    )

    if st.session_state["erweitert"]:
        st.sidebar.divider()
        st.sidebar.subheader("Erfolgskurve (optional)")
        st.session_state["rate_min_pct"], st.session_state["rate_max_pct"] = st.sidebar.slider(
            "Spannweite (% p.a.)", 1.0, 10.0,
            (float(st.session_state["rate_min_pct"]), float(st.session_state["rate_max_pct"])),
            0.25, format="%.2f",
        )
        st.session_state["rate_step_pp"] = st.sidebar.number_input(
            "Schritt (Prozentpunkte)",
            min_value=0.05, max_value=2.0,
            value=float(st.session_state["rate_step_pp"]),
            step=0.05, format="%.2f",
        )
        st.session_state["show_gross_line"] = st.sidebar.checkbox(
            "Vergleich ohne Gebühren anzeigen",
            value=st.session_state["show_gross_line"],
        )

    # ---------------------------------------------------------------------------
    # BERECHNUNG BEI BUTTON-KLICK
    # ---------------------------------------------------------------------------

    current_fp = _current_config_fingerprint()

    if st.session_state["results"] is None:
        st.info('Bitte Einstellungen links wählen und dann „Berechnung starten" klicken.')
    else:
        if st.session_state.get("last_config_fingerprint") != current_fp:
            st.warning('Einstellungen wurden geändert. Bitte „Berechnung starten" klicken, um die Ergebnisse zu aktualisieren.')

    if run_clicked:
        sum_weights_pct_run = float(
            st.session_state["w_msci_pct"]
            + st.session_state["w_rexp_pct"]
            + st.session_state["w_gold_pct"]
        )

        if sum_weights_pct_run > 100.0 + 1e-9:
            st.error(
                f"Die Summe der Portfolio-Gewichte beträgt {sum_weights_pct_run:.1f} % und überschreitet 100 %.\n\n"
                "Bitte reduzieren Sie die Gewichte so, dass die Summe maximal 100 % ist."
            )
            st.stop()

        rest_cash_pct_run = float(max(0.0, 100.0 - sum_weights_pct_run))

        rate_min  = float(st.session_state["rate_min_pct"]  / 100.0)
        rate_max  = float(st.session_state["rate_max_pct"]  / 100.0)
        rate_step = float(st.session_state["rate_step_pp"]  / 100.0)

        if rate_min >= rate_max:
            st.error("Für die Erfolgskurve muss die minimale Rate kleiner als die maximale Rate sein.")
            st.stop()

        weights = {
            "msci_world": float(st.session_state["w_msci_pct"] / 100.0),
            "rexp":       float(st.session_state["w_rexp_pct"] / 100.0),
            "Gold":       float(st.session_state["w_gold_pct"] / 100.0),
        }
        if rest_cash_pct_run > 1e-9:
            weights["cash"] = float(rest_cash_pct_run / 100.0)

        annual_fee = float(st.session_state["annual_fee_pct"] / 100.0) if st.session_state["apply_fees"] else 0.0
        tax_rate   = float(st.session_state["tax_rate_pct"]   / 100.0) if st.session_state["apply_tax"]  else 0.0

        _initial_wealth_run = float(st.session_state["initial_wealth"])
        _withdrawal_eur_run = float(st.session_state["withdrawal_eur"])
        withdrawal_rate     = (_withdrawal_eur_run / _initial_wealth_run) if _initial_wealth_run > 0 else 0.0

        sim_cfg = SimulationConfig(
            annual_withdrawal_rate=withdrawal_rate,
            initial_wealth=_initial_wealth_run,
            periods_per_year=PERIODS_PER_YEAR,
            horizon_years=int(st.session_state["horizon_years"]),
        )

        port_cfg_net = PortfolioConfig(
            name="portfolio_net",
            weights=weights,
            annual_fee=annual_fee,
            use_fees=bool(st.session_state["apply_fees"]),
            use_inflation=bool(st.session_state["use_inflation"]),
        )

        port_cfg_gross = PortfolioConfig(
            name="portfolio_gross",
            weights=weights,
            annual_fee=0.0,
            use_fees=False,
            use_inflation=bool(st.session_state["use_inflation"]),
        )

        with st.spinner("Berechnung läuft..."):
            try:
                panel = _load_panel_from_source()
            except Exception as e:
                st.error(f"Fehler beim Laden der Marktdaten: {e}")
                st.stop()

            nominal_rets     = compute_nominal_returns(panel)
            inflation_series = nominal_rets["inflation"]

            portfolio_returns_net   = prepare_portfolio_returns(panel, port_cfg_net)
            portfolio_returns_gross = prepare_portfolio_returns(panel, port_cfg_gross)

            periods_needed = sim_cfg.horizon_years * sim_cfg.periods_per_year
            if len(portfolio_returns_net) < periods_needed:
                st.error(
                    f"Nicht genügend Daten für den gewählten Horizont. "
                    f"Benötigt: {periods_needed} Monate, verfügbar: {len(portfolio_returns_net)}."
                )
                st.stop()

            tax_str = f"mit Steuer {tax_rate*100:.2f} %" if tax_rate > 0 else "ohne Steuer"

            matrix        = build_wealth_matrix(portfolio_returns_net, sim_cfg, tax_rate=tax_rate)
            n_cohorts     = matrix.attrs.get("n_cohorts", matrix.shape[1])
            cohort_summary = summarise_cohorts(matrix)
            term_wealth    = compute_terminal_wealth_distribution(portfolio_returns_net, sim_cfg, tax_rate=tax_rate)

            terminals    = matrix.iloc[-1]
            best_start   = terminals.idxmax()
            worst_start  = terminals.idxmin()
            median_start = (terminals - terminals.median()).abs().idxmin()

            path_median = _simulate_path_for_start_date(portfolio_returns_net, sim_cfg, tax_rate, median_start)
            path_best   = _simulate_path_for_start_date(portfolio_returns_net, sim_cfg, tax_rate, best_start)
            path_worst  = _simulate_path_for_start_date(portfolio_returns_net, sim_cfg, tax_rate, worst_start)

            # Story-Charts in Tab 1: Entnahmestufen und Herkunft der Ausschüttung.
            # Eine Stufe kostet etwa so viel wie der Fan-Chart selbst.
            entnahmestufen = compute_entnahmestufen(portfolio_returns_net, sim_cfg, tax_rate)
            ertragsquellen = compute_ertragsquellen(path_median, sim_cfg)

            erfolg_aktuell = float(((matrix > 0).all(axis=0)).mean())

            st.session_state["results"] = {
                "panel":                  panel,
                "inflation_series":       inflation_series,
                "sim_cfg":                sim_cfg,
                "port_cfg_net":           port_cfg_net,
                "portfolio_returns_net":  portfolio_returns_net,
                "portfolio_returns_gross": portfolio_returns_gross,
                "tax_rate":               tax_rate,
                "tax_str":                tax_str,
                "matrix":                 matrix,
                "n_cohorts":              n_cohorts,
                "cohort_summary":         cohort_summary,
                "term_wealth":            term_wealth,
                "best_start":             best_start,
                "worst_start":            worst_start,
                "median_start":           median_start,
                "path_median":            path_median,
                "path_best":              path_best,
                "path_worst":             path_worst,
                "entnahmestufen":         entnahmestufen,
                "ertragsquellen":         ertragsquellen,
                "erfolg_aktuell":         erfolg_aktuell,
                "withdrawal_eur":         _withdrawal_eur_run,
                "rate_min":               rate_min,
                "rate_max":               rate_max,
                "rate_step":              rate_step,
                "show_gross_line":        bool(st.session_state.get("show_gross_line", False)),
            }

            st.session_state["last_config_fingerprint"] = current_fp

        st.rerun()

    # ---------------------------------------------------------------------------
    # OUTPUT
    # ---------------------------------------------------------------------------

    if st.session_state["results"] is not None:
        r = st.session_state["results"]

        st.subheader("Übersicht")

        col1, col2, col3, col4, col5 = st.columns(5)
        with col1:
            st.metric("Startvermögen",      _euro_str(r["sim_cfg"].initial_wealth))
        with col2:
            st.metric("Entnahme p.a.",      _euro_str(r["withdrawal_eur"]))
        with col3:
            st.metric("Entnahmesatz p.a.",  f"{r['sim_cfg'].annual_withdrawal_rate*100:.2f} %")
        with col4:
            st.metric("Horizont",           f"{r['sim_cfg'].horizon_years} Jahre")
        with col5:
            st.metric("Historische Läufe",  f"{r['n_cohorts']}")

        st.markdown(f"Historische Erfolgsquote für den gewählten Entnahmesatz: **{r['erfolg_aktuell']*100:.1f} %**")
        st.markdown(f"Portfolio-Mix: **{format_weights(r['port_cfg_net'].weights)}**")

        tabs = st.tabs(
            [
                "1. Historische Bandbreite",
                "2. Kumulierte Entnahmen",
                "3. Erfolgskurve",
                "4. Nießbrauchswert",
            ]
        )

        # -----------------------------------------------------------------------
        # TAB 1 – Fan-Chart
        # -----------------------------------------------------------------------
        with tabs[0]:
            st.header("Historische Bandbreite (Fan-Chart)")

            extra_fan  = r["tax_str"] + f", {r['n_cohorts']} Läufe"
            title_fan  = format_chart_title(
                "Historische Bandbreite", r["port_cfg_net"], r["sim_cfg"], extra=extra_fan
            )
            fig_fan = plot_fan_chart(r["matrix"], title=title_fan)
            st.pyplot(fig_fan, use_container_width=True)
            plt.close(fig_fan)

            # --- STORY-CHARTS: ANFANG (Marker fuer die Tests) ---
            st.divider()
            st.markdown(
                "Die Hauptgrafik oben zeigt jeden einzelnen Verlauf. Die folgenden "
                "drei Grafiken beantworten der Reihe nach die drei Fragen, die Kunden "
                "dazu stellen."
            )

            def _eyebrow(text: str) -> None:
                st.markdown(
                    f"<div style='color:{ACCENT_GOLD}; font-size:0.82rem; "
                    f"letter-spacing:0.14em; font-weight:600; margin-top:1.4rem; "
                    f"margin-bottom:0.1rem;'>{text}</div>",
                    unsafe_allow_html=True,
                )

            sc_sim   = r["sim_cfg"]
            sc_start = float(sc_sim.initial_wealth)
            sc_tw    = r["term_wealth"]
            sc_med   = float(sc_tw.median())
            sc_min   = float(sc_tw.min())

            # ----------------------------------------------------------------
            # Frage 1 - Was blieb am Ende übrig?
            # ----------------------------------------------------------------
            _eyebrow("FRISST DAS DIE SUBSTANZ AUF?")
            st.subheader("Was blieb nach dem Horizont übrig?")
            st.markdown(
                f"Über {sc_sim.horizon_years} Jahre wurden insgesamt "
                f"**{_euro_str(r['withdrawal_eur'] * sc_sim.horizon_years)}** entnommen"
                + (" (in heutiger Kaufkraft)" if sc_sim.horizon_years and r["port_cfg_net"].use_inflation else "")
                + f". Im mittleren Verlauf blieben davon am Ende noch "
                f"**{_euro_str(sc_med)}** übrig, das sind "
                f"**{sc_med / sc_start * 100:.0f} %** des Startvermögens."
            )

            fig_band = plot_bandbreite_restvermoegen(
                sc_tw, sc_sim,
                title=format_chart_title("Restvermögen am Ende",
                                         r["port_cfg_net"], sc_sim,
                                         extra=r["tax_str"] + f", {r['n_cohorts']} Läufe"),
            )
            st.pyplot(fig_band, use_container_width=True)
            plt.close(fig_band)

            if sc_min <= 0:
                st.warning(
                    f"Im ungünstigsten Verlauf war das Vermögen vor Ablauf des Horizonts "
                    f"aufgebraucht. Die Erfolgsquote liegt bei "
                    f"{r['erfolg_aktuell']*100:.1f} %."
                )
            elif sc_min < sc_start * 0.05:
                st.warning(
                    f"Der ungünstigste Verlauf endete mit {_euro_str(sc_min)} und damit "
                    f"praktisch bei null. Es hat gereicht, aber ohne Puffer."
                )

            # ----------------------------------------------------------------
            # Frage 2 - Was ändert die Entnahmehöhe?
            # ----------------------------------------------------------------
            sc_stufen = r.get("entnahmestufen")
            if sc_stufen:
                _eyebrow("WIE VIEL DARF ES SEIN?")
                st.subheader("Wie viel bleibt, entscheidet die Höhe der Ausschüttung")

                sc_hoch = max(sc_stufen, key=lambda s: s["rate"])
                sc_tief = min(sc_stufen, key=lambda s: s["rate"])
                sc_diff_betrag = sc_hoch["betrag"] - sc_tief["betrag"]

                st.markdown(
                    f"Gleiche Mischung, gleiche Rechnung, gleiche {r['n_cohorts']} Verläufe — "
                    f"nur die Entnahme ändert sich. Zwischen "
                    f"**{_euro_str(sc_tief['betrag'])}** und "
                    f"**{_euro_str(sc_hoch['betrag'])}** im Jahr liegen "
                    f"{_euro_str(sc_diff_betrag)} jährlich, aber "
                    f"**{_euro_str(sc_tief['median'] - sc_hoch['median'])}** Unterschied im "
                    f"mittleren Restvermögen nach {sc_sim.horizon_years} Jahren."
                )

                fig_stufen = plot_entnahmestufen(
                    sc_stufen, sc_sim,
                    title=format_chart_title("Restvermögen je Entnahmehöhe",
                                             r["port_cfg_net"], sc_sim,
                                             extra=r["tax_str"] + f", {r['n_cohorts']} Läufe"),
                )
                st.pyplot(fig_stufen, use_container_width=True)
                plt.close(fig_stufen)

                st.caption(
                    "Der hervorgehobene Balken ist der aktuell eingestellte Entnahmesatz. "
                    "Welche Stufe die richtige ist, ist keine Rechenfrage, sondern eine "
                    "persönliche: mehr Einkommen heute oder mehr Substanz für morgen."
                )

            # ----------------------------------------------------------------
            # Frage 3 - Wie kann das sein?
            # ----------------------------------------------------------------
            sc_quellen = r.get("ertragsquellen")
            if sc_quellen and sc_quellen["entnahmen"] > 0:
                _eyebrow("WIE KANN DAS SEIN?")
                st.subheader("Woher die Ausschüttung kam")
                st.markdown(
                    f"Im mittleren Verlauf wurden **{_euro_str(sc_quellen['entnahmen'])}** "
                    f"entnommen, also mehr als das Startvermögen — und trotzdem blieben "
                    f"**{_euro_str(sc_quellen['rest'])}** übrig. Der Grund: Was nicht "
                    f"entnommen wird, bleibt investiert und erwirtschaftet weiter Erträge. "
                    f"Rund **{sc_quellen['ertragsanteil']*100:.0f} %** der Entnahmen wurden "
                    f"aus Erträgen gedeckt, nur "
                    f"{_euro_str(sc_quellen['aus_substanz'])} aus der Substanz."
                )

                fig_quellen = plot_ertragsquellen(
                    sc_quellen, sc_sim,
                    title=format_chart_title("Herkunft der Ausschüttung, mittlerer Verlauf",
                                             r["port_cfg_net"], sc_sim, extra=r["tax_str"]),
                )
                st.pyplot(fig_quellen, use_container_width=True)
                plt.close(fig_quellen)

                st.caption(
                    f"Beispielverlauf mit dem mittleren Restvermögen, Start "
                    f"{_fmt_date_ym(pd.to_datetime(r['median_start']))}. Die Erträge sind "
                    f"ein Residuum aus Start, Steuern, Entnahmen und Rest; sie verstehen "
                    f"sich nach Gebühren und vor Steuer. Die Zerlegung geht exakt auf: "
                    f"Start + Erträge − Steuern − Entnahmen = Restvermögen."
                )

            st.caption(
                "⚠️ **Hinweis:** Alle Zahlen sind historische Verläufe, keine Prognose. "
                "Verbindliche Angaben und die vollständigen Risikohinweise stehen in der "
                "Broschüre."
            )
            # --- STORY-CHARTS: ENDE ---

        # -----------------------------------------------------------------------
        # TAB 2 – Kumulierte Entnahmen
        # -----------------------------------------------------------------------
        with tabs[1]:
            st.header("Kumulierte Entnahmen")

            optionen = ("Median-Kohorte", "Beste Kohorte", "Schlechteste Kohorte")
            auswahl  = st.selectbox("Beispielkohorte auswählen", optionen, index=0)

            if auswahl == "Beste Kohorte":
                path       = r["path_best"]
                start_date = r["best_start"]
            elif auswahl == "Schlechteste Kohorte":
                path       = r["path_worst"]
                start_date = r["worst_start"]
            else:
                path       = r["path_median"]
                start_date = r["median_start"]

            st.caption(f"Beispiel-Startdatum: {_fmt_date_ym(pd.to_datetime(start_date))}")

            title_cum    = format_chart_title(
                "Kumulierte Entnahmen", r["port_cfg_net"], r["sim_cfg"], extra=r["tax_str"]
            )
            infl_for_plot = r["inflation_series"] if r["port_cfg_net"].use_inflation else None

            fig_cum = plot_cumulative_withdrawals(
                path, r["sim_cfg"], title_cum,
                inflation=infl_for_plot,
                real_mode=r["port_cfg_net"].use_inflation,
            )
            st.pyplot(fig_cum, use_container_width=True)
            plt.close(fig_cum)

        # -----------------------------------------------------------------------
        # TAB 3 – Erfolgskurve
        # -----------------------------------------------------------------------
        with tabs[2]:
            st.header("Erfolgskurve")

            with st.spinner("Erfolgskurve wird berechnet..."):
                fig_success = plot_success_curve(
                    r["portfolio_returns_gross"],
                    r["portfolio_returns_net"],
                    r["sim_cfg"],
                    r["port_cfg_net"],
                    rate_min=r["rate_min"],
                    rate_max=r["rate_max"],
                    rate_step=r["rate_step"],
                    tax_rate=r["tax_rate"],
                    show_gross_line=r["show_gross_line"],
                )
            st.pyplot(fig_success, use_container_width=True)
            plt.close(fig_success)

        # -----------------------------------------------------------------------
        # TAB 4 – Nießbrauchswert
        # -----------------------------------------------------------------------
        with tabs[3]:
            st.header("Nießbrauchswert des Portfolios (§ 14 BewG)")
            st.markdown(
                "Der **Nießbrauchswert** ist der steuerlich maßgebliche Kapitalwert eines "
                "Nießbrauchsrechts am Portfolio. Er ergibt sich aus dem jährlichen Ertrag "
                "(**Jahreswert**) multipliziert mit dem **Vervielfältiger** nach § 14 BewG, "
                "der von der statistischen Restlebenserwartung des Nießbrauchers abhängt. "
                "Der Jahreswert ist gemäß § 16 BewG auf 1/18,6 des Vermögens gedeckelt."
            )

            st.divider()

            nb_col_left, nb_col_right = st.columns([1, 1], gap="large")

            with nb_col_left:
                st.subheader("Eingaben")

                nb_restleben = st.number_input(
                    "Statistische Restlebenserwartung (Jahre)",
                    min_value=1.0,
                    max_value=80.0,
                    value=float(st.session_state["nb_restleben"]),
                    step=0.5,
                    format="%.1f",
                    key="nb_restleben_input",
                    help=(
                        "Statistische Restlebenserwartung laut amtlicher Sterbetafel "
                        "(z. B. Statistisches Bundesamt). Maßgeblich für den "
                        "Vervielfältiger nach § 14 BewG."
                    ),
                )
                st.session_state["nb_restleben"] = nb_restleben

                st.markdown("**Laufende Ertragsrenditen des Portfolios**")

                nb_dividende_pct = st.number_input(
                    "Ø Dividendenrendite – Aktienanteil (% p.a.)",
                    min_value=0.0,
                    max_value=20.0,
                    value=float(st.session_state["nb_dividende_pct"]),
                    step=0.1,
                    format="%.2f",
                    key="nb_dividende_input",
                    help=(
                        "Durchschnittliche laufende Dividendenrendite des Aktienanteils "
                        "(z. B. MSCI World Dividendenrendite ca. 1,2–1,5 % p.a.)."
                    ),
                )
                st.session_state["nb_dividende_pct"] = nb_dividende_pct

                nb_kupon_pct = st.number_input(
                    "Ø Kuponrendite – Rentenanteil (% p.a.)",
                    min_value=0.0,
                    max_value=20.0,
                    value=float(st.session_state["nb_kupon_pct"]),
                    step=0.1,
                    format="%.2f",
                    key="nb_kupon_input",
                    help=(
                        "Durchschnittliche laufende Kuponrendite des Rentenanteils "
                        "(z. B. REXP-Kupon historisch ca. 3–4 % p.a.)."
                    ),
                )
                st.session_state["nb_kupon_pct"] = nb_kupon_pct

                nb_gold_pct = st.number_input(
                    "Ø Rendite – Gold / Sonstige (% p.a.)",
                    min_value=0.0,
                    max_value=20.0,
                    value=float(st.session_state["nb_gold_pct"]),
                    step=0.1,
                    format="%.2f",
                    key="nb_gold_input",
                    help=(
                        "Laufende Rendite des Gold- bzw. Liquiditätsanteils. "
                        "Gold schüttet üblicherweise 0 % aus, Liquidität ebenfalls 0 %."
                    ),
                )
                st.session_state["nb_gold_pct"] = nb_gold_pct

                # Aktuelle Portfolio-Gewichte anzeigen
                st.markdown("**Verwendete Portfolio-Gewichte** *(aus der Berechnung übernommen)*")
                w = r["port_cfg_net"].weights
                gewichte_df = pd.DataFrame(
                    {
                        "Asset":   ["MSCI World", "REXP", "Gold", "Liquidität"],
                        "Gewicht": [
                            f"{w.get('msci_world', 0)*100:.1f} %",
                            f"{w.get('rexp',       0)*100:.1f} %",
                            f"{w.get('Gold',       0)*100:.1f} %",
                            f"{w.get('cash',       0)*100:.1f} %",
                        ],
                        "Rendite": [
                            f"{nb_dividende_pct:.2f} %",
                            f"{nb_kupon_pct:.2f} %",
                            f"{nb_gold_pct:.2f} %",
                            "0,00 %",
                        ],
                    }
                )
                st.dataframe(gewichte_df, hide_index=True, use_container_width=True)

            # Live-Berechnung (kein Button nötig – reine Formelauswertung)
            nb_result = compute_niessbrauch(
                initial_wealth=r["sim_cfg"].initial_wealth,
                weights=r["port_cfg_net"].weights,
                dividendenrendite=nb_dividende_pct / 100.0,
                kuponrendite=nb_kupon_pct      / 100.0,
                goldrendite=nb_gold_pct        / 100.0,
                restlebenserwartung=nb_restleben,
            )

            with nb_col_right:
                st.subheader("Ergebnis")

                # Farbige Hervorhebung des Nießbrauchswerts
                niessbrauch_formatted = _euro_str(nb_result["niessbrauchswert"])
                st.markdown(
                    f"""
                    <div style="
                        background-color: #003c71;
                        color: white;
                        border-radius: 8px;
                        padding: 1.2rem 1.5rem;
                        margin-bottom: 1rem;
                        text-align: center;
                    ">
                        <div style="font-size: 0.9rem; opacity: 0.85; margin-bottom: 0.3rem;">
                            Nießbrauchswert (§ 14 BewG)
                        </div>
                        <div style="font-size: 2rem; font-weight: bold; letter-spacing: 0.02em;">
                            {niessbrauch_formatted}
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                r1c1, r1c2 = st.columns(2)
                with r1c1:
                    st.metric(
                        "Gewichtete Portfoliorendite",
                        f"{nb_result['rendite_gewichtet']*100:.4f} % p.a.",
                        help="Gewichteter Durchschnittsertrag (Dividenden + Kupons + Sonstige).",
                    )
                with r1c2:
                    st.metric(
                        "Vervielfältiger (§ 14 BewG)",
                        f"{nb_result['vervielfaeltiger']:.1f}",
                        help=(
                            f"Aus der BMF-Tabelle interpoliert für "
                            f"{nb_restleben:.1f} Jahre Restlebenserwartung."
                        ),
                    )

                r2c1, r2c2 = st.columns(2)
                with r2c1:
                    st.metric(
                        "Jahreswert (vor Deckelung)",
                        _euro_str(nb_result["jahreswert_roh"]),
                        help="Gewichtete Rendite × Startvermögen.",
                    )
                with r2c2:
                    if nb_result["cap_aktiv"]:
                        st.metric(
                            "Jahreswert (§ 16 BewG, gedeckelt ✓)",
                            _euro_str(nb_result["jahreswert"]),
                            delta=f"Deckel: {_euro_str(nb_result['jahreswert_cap'])}",
                            delta_color="off",
                            help="Deckelung auf Startvermögen ÷ 18,6 ist aktiv.",
                        )
                    else:
                        st.metric(
                            "Jahreswert (maßgeblich)",
                            _euro_str(nb_result["jahreswert"]),
                            help="Deckelung nach § 16 BewG greift nicht.",
                        )

                st.metric(
                    "Startvermögen (Referenz)",
                    _euro_str(r["sim_cfg"].initial_wealth),
                )

            # Rechenweg-Tabelle
            st.divider()
            st.subheader("Rechenweg (transparent)")

            w = r["port_cfg_net"].weights
            rendite_zeile = " + ".join(
                [
                    f"{w.get('msci_world', 0)*100:.0f} % × {nb_dividende_pct:.2f} %",
                    f"{w.get('rexp', 0)*100:.0f} % × {nb_kupon_pct:.2f} %",
                    f"{w.get('Gold', 0)*100:.0f} % × {nb_gold_pct:.2f} %",
                ]
            )

            cap_hinweis = "*(aktiv – Jahreswert wurde gedeckelt)*" if nb_result["cap_aktiv"] else "*(nicht aktiv)*"

            st.markdown(
                f"""
| Schritt | Formel / Basis | Ergebnis |
|:---|:---|---:|
| Gewichtete Portfoliorendite | {rendite_zeile} | **{nb_result['rendite_gewichtet']*100:.4f} % p.a.** |
| Jahreswert (vor Deckelung) | {nb_result['rendite_gewichtet']*100:.4f} % × {_euro_str(r['sim_cfg'].initial_wealth)} | **{_euro_str(nb_result['jahreswert_roh'])}** |
| Deckelungsgrenze § 16 BewG | {_euro_str(r['sim_cfg'].initial_wealth)} ÷ 18,6 | **{_euro_str(nb_result['jahreswert_cap'])}** {cap_hinweis} |
| Maßgeblicher Jahreswert | | **{_euro_str(nb_result['jahreswert'])}** |
| Vervielfältiger § 14 BewG | Restlebenserwartung {nb_restleben:.1f} Jahre | **{nb_result['vervielfaeltiger']:.1f}** |
| **Nießbrauchswert** | {_euro_str(nb_result['jahreswert'])} × {nb_result['vervielfaeltiger']:.1f} | **{niessbrauch_formatted}** |
"""
            )

            st.caption(
                "⚠️ **Hinweis:** Diese Berechnung dient ausschließlich der Orientierung im Beratungsgespräch. "
                "Für die steuerlich verbindliche Bewertung ist ein Steuerberater hinzuzuziehen. "
                "Vervielfältiger gemäß BMF-Schreiben zu § 14 BewG, Jahreswertdeckelung gemäß § 16 BewG (Fassung 2024)."
            )

            # ---------------------------------------------------------------
            # DEPOTBASIERTE BERECHNUNG (optional)
            # ---------------------------------------------------------------
            st.divider()
            st.subheader("Depotbasierte Berechnung (optional)")
            st.markdown(
                "Statt pauschaler Renditeannahmen können die **konkreten Ausschüttungen** "
                "des Depots verwendet werden. Der Jahreswert ergibt sich dann als Summe der "
                "Dividenden und Kupons je Position, die Deckelungsgrenze nach § 16 BewG aus "
                "der Summe der Kurswerte in der Datei. Die Datei darf **keine personenbezogenen "
                "Daten** enthalten (Depot- oder Kundennummer, Name des Inhabers, IBAN, Adresse); "
                "solche Dateien werden abgelehnt."
            )

            dl_col, ul_col = st.columns([1, 2], gap="large")
            with dl_col:
                st.download_button(
                    "Muster-CSV herunterladen",
                    data=DEPOT_MUSTER_CSV.encode("utf-8-sig"),
                    file_name="depot_muster.csv",
                    mime="text/csv",
                )
            with ul_col:
                depot_datei = st.file_uploader(
                    "Depot-CSV hochladen (Semikolon, UTF-8)",
                    type=["csv"],
                    key="nb_depot_upload",
                )

            nb_wiederanlage_pct = st.number_input(
                "Wiederanlagerendite nach Fälligkeit von Anleihen (% p.a.)",
                min_value=0.0,
                max_value=20.0,
                value=float(st.session_state["nb_wiederanlage_pct"]),
                step=0.1,
                format="%.2f",
                key="nb_wiederanlage_input",
                help=(
                    "Nach Fälligkeit einer Anleihe wird der Rückzahlungsbetrag (Nominal zu 100 %) "
                    "zu diesem Satz wieder angelegt. Der Jahreswert ist der zeitgewichtete "
                    "Durchschnitt aus Kuponphase und Wiederanlagephase."
                ),
            )
            st.session_state["nb_wiederanlage_pct"] = nb_wiederanlage_pct

            depot_df = None
            if depot_datei is not None:
                try:
                    depot_df = load_depot_csv(depot_datei)
                    st.session_state["nb_depot_fehler"] = None
                except PermissionError as e:
                    st.session_state["nb_depot_fehler"] = str(e)
                except KeyError as e:
                    st.session_state["nb_depot_fehler"] = f"Spaltenfehler: {e}"
                except Exception as e:
                    st.session_state["nb_depot_fehler"] = f"Datei konnte nicht gelesen werden: {e}"
            else:
                st.session_state["nb_depot_fehler"] = None

            if st.session_state["nb_depot_fehler"]:
                st.error("🚫 " + str(st.session_state["nb_depot_fehler"]))

            if depot_df is not None:
                if len(depot_df) == 0:
                    st.warning("Die Datei enthält keine auswertbaren Positionen.")
                else:
                    nb_depot = compute_niessbrauch_aus_depot(
                        depot_df,
                        restlebenserwartung=nb_restleben,
                        wiederanlagerendite=nb_wiederanlage_pct / 100.0,
                    )

                    st.markdown(
                        f"""
                        <div style="
                            background-color: #003c71;
                            color: white;
                            border-radius: 8px;
                            padding: 1.2rem 1.5rem;
                            margin: 1rem 0;
                            text-align: center;
                        ">
                            <div style="font-size: 0.9rem; opacity: 0.85; margin-bottom: 0.3rem;">
                                Nießbrauchswert auf Depotbasis (§ 14 BewG)
                            </div>
                            <div style="font-size: 2rem; font-weight: bold; letter-spacing: 0.02em;">
                                {_euro_str(nb_depot['niessbrauchswert'])}
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    d1, d2, d3, d4 = st.columns(4)
                    with d1:
                        st.metric(
                            "Depotwert (Summe Kurswerte)",
                            _euro_str(nb_depot["vermoegen"]),
                            help="Basis der Deckelung nach § 16 BewG.",
                        )
                    with d2:
                        st.metric(
                            "Ausschüttungen heute p.a.",
                            _euro_str(nb_depot["ertrag_heute"]),
                            help="Summe der aktuellen Dividenden und Kupons.",
                        )
                    with d3:
                        st.metric(
                            "Jahreswert (nachhaltig)",
                            _euro_str(nb_depot["jahreswert_roh"]),
                            help="Nach Berücksichtigung der Wiederanlage fälliger Anleihen.",
                        )
                    with d4:
                        st.metric(
                            "Vervielfältiger (§ 14 BewG)",
                            f"{nb_depot['vervielfaeltiger']:.1f}",
                            help=f"Für {nb_restleben:.1f} Jahre Restlebenserwartung.",
                        )

                    d5, d6, d7 = st.columns(3)
                    with d5:
                        st.metric(
                            "Laufende Rendite des Depots",
                            f"{nb_depot['rendite_gewichtet']*100:.4f} % p.a.",
                            help="Nachhaltiger Jahreswert geteilt durch Depotwert.",
                        )
                    with d6:
                        if np.isfinite(nb_depot["restlaufzeit_renten"]):
                            st.metric(
                                "Ø Restlaufzeit Renten",
                                f"{nb_depot['restlaufzeit_renten']:.1f} Jahre",
                                help=(
                                    "Kurswertgewichtet. Je kürzer die Restlaufzeit, desto "
                                    "stärker wirkt die Wiederanlageannahme auf den Jahreswert."
                                ),
                            )
                        else:
                            st.metric("Ø Restlaufzeit Renten", "–")
                    with d7:
                        if nb_depot["cap_aktiv"]:
                            st.metric(
                                "Jahreswert (§ 16 BewG, gedeckelt ✓)",
                                _euro_str(nb_depot["jahreswert"]),
                                delta=f"Deckel: {_euro_str(nb_depot['jahreswert_cap'])}",
                                delta_color="off",
                                help="Deckelung auf Depotwert ÷ 18,6 ist aktiv.",
                            )
                        else:
                            st.metric(
                                "Jahreswert (maßgeblich)",
                                _euro_str(nb_depot["jahreswert"]),
                                help="Deckelung nach § 16 BewG greift nicht.",
                            )

                    if nb_depot["warnungen"]:
                        with st.expander(
                            f"⚠️ Hinweise zur Datei ({len(nb_depot['warnungen'])})",
                            expanded=True,
                        ):
                            for hinweis in nb_depot["warnungen"]:
                                st.markdown(f"- {hinweis}")

                    with st.expander("Positionen im Detail", expanded=False):
                        anzeige = nb_depot["daten"].copy()
                        spalten = [
                            c for c in [
                                "name", "assetklasse", "kurswert_eur",
                                "ertrag_pa_eur_calc", "restlaufzeit_jahre",
                                "ertrag_wiederanlage", "jahreswert_effektiv",
                            ] if c in anzeige.columns
                        ]
                        anzeige = anzeige[spalten].rename(columns={
                            "name":                "Position",
                            "assetklasse":         "Assetklasse",
                            "kurswert_eur":        "Kurswert (€)",
                            "ertrag_pa_eur_calc":  "Ertrag heute p.a. (€)",
                            "restlaufzeit_jahre":  "Restlaufzeit (J.)",
                            "ertrag_wiederanlage": "Ertrag n. Wiederanlage (€)",
                            "jahreswert_effektiv": "Jahreswert (€)",
                        })
                        st.dataframe(anzeige, hide_index=True, use_container_width=True)

                        st.download_button(
                            "Positionsübersicht als CSV (für den Steuerberater)",
                            data=anzeige.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                            file_name="niessbrauch_positionen.csv",
                            mime="text/csv",
                        )

                    st.markdown(
                        f"""
| Schritt | Formel / Basis | Ergebnis |
|:---|:---|---:|
| Ausschüttungen heute | Summe Dividenden und Kupons laut Datei | **{_euro_str(nb_depot['ertrag_heute'])}** |
| Nachhaltiger Jahreswert | Kupon bis Fälligkeit, danach Wiederanlage zu {nb_wiederanlage_pct:.2f} % | **{_euro_str(nb_depot['jahreswert_roh'])}** |
| Deckelungsgrenze § 16 BewG | {_euro_str(nb_depot['vermoegen'])} ÷ 18,6 | **{_euro_str(nb_depot['jahreswert_cap'])}** {"*(aktiv)*" if nb_depot["cap_aktiv"] else "*(nicht aktiv)*"} |
| Maßgeblicher Jahreswert | | **{_euro_str(nb_depot['jahreswert'])}** |
| Vervielfältiger § 14 BewG | Restlebenserwartung {nb_restleben:.1f} Jahre | **{nb_depot['vervielfaeltiger']:.1f}** |
| **Nießbrauchswert (Depotbasis)** | {_euro_str(nb_depot['jahreswert'])} × {nb_depot['vervielfaeltiger']:.1f} | **{_euro_str(nb_depot['niessbrauchswert'])}** |
"""
                    )

                    st.caption(
                        f"Stichtag der Bewertung: {nb_depot['stichtag'].strftime('%d.%m.%Y')}. "
                        "Der Jahreswert ist ein **zeitgewichteter Durchschnitt** aus laufendem Kupon "
                        "und unterstellter Wiederanlage; die Gewichtung ist undiskontiert und damit "
                        "eine Näherung, da der Vervielfältiger ein Barwertfaktor ist. Eine Aufteilung "
                        "in einen befristeten und einen aufgeschobenen Nießbrauch mit getrennten "
                        "Vervielfältigern wäre exakter und ist mit dem Steuerberater abzustimmen. "
                        "**Laufende Kosten** (Vermögensverwaltungs- und Depotgebühren) sind hier "
                        "**nicht** vom Jahreswert abgezogen; ob der Nießbraucher sie zu tragen hat, "
                        "richtet sich nach der Nießbrauchsvereinbarung. Thesaurierende Positionen "
                        "werden mit 0 € angesetzt. Die Wiederanlagerendite ist eine Annahme und "
                        "keine Prognose."
                    )

            # --- SCHENKUNG-UI: ANFANG (Marker fuer test_ui_smoke.py) ---
            st.divider()
            st.subheader("Schenkung unter Nießbrauchsvorbehalt")
            st.markdown(
                "Dieser Abschnitt dreht die Rechnung um. Statt zu fragen, was ein "
                "Nießbrauch wert ist, ermittelt er, **welcher Betrag unter Nießbrauchs"
                "vorbehalt übertragen werden kann, ohne dass Schenkungsteuer anfällt**. "
                "Weil der Kapitalwert des vorbehaltenen Nießbrauchs den steuerpflichtigen "
                "Erwerb mindert, liegt dieser Betrag über dem persönlichen Freibetrag."
            )

            sk_links, sk_rechts = st.columns([1, 1], gap="large")

            with sk_links:
                st.markdown("**Angaben zum Schenker (Nießbraucher)**")

                sk_c1, sk_c2 = st.columns(2)
                with sk_c1:
                    sk_alter = st.number_input(
                        "Alter am Stichtag (Jahre)",
                        min_value=0, max_value=100,
                        value=int(st.session_state["sk_alter"]),
                        step=1,
                        key="sk_alter_input",
                        help=(
                            "Vollendetes Lebensalter. Die amtliche Tabelle ist nach "
                            "vollen Lebensjahren aufgebaut und wird nicht interpoliert."
                        ),
                    )
                    st.session_state["sk_alter"] = sk_alter
                with sk_c2:
                    sk_geschlecht_label = st.radio(
                        "Geschlecht",
                        ("männlich", "weiblich"),
                        index=0 if st.session_state["sk_geschlecht"] == "maennlich" else 1,
                        key="sk_geschlecht_input",
                        help=(
                            "Die Vervielfältiger nach § 14 BewG sind amtlich nach "
                            "Geschlecht getrennt, weil die Sterbetafel es ist."
                        ),
                    )
                    sk_geschlecht = "maennlich" if sk_geschlecht_label == "männlich" else "weiblich"
                    st.session_state["sk_geschlecht"] = sk_geschlecht

                st.markdown("**Angaben zur Schenkung**")

                sk_keys   = list(BESCHENKTE.keys())
                sk_labels = [BESCHENKTE[k]["label"] for k in sk_keys]
                sk_index  = sk_keys.index(st.session_state["sk_beschenkter"]) \
                    if st.session_state["sk_beschenkter"] in sk_keys else 1

                sk_label_gewaehlt = st.selectbox(
                    "Wer soll beschenkt werden?",
                    sk_labels,
                    index=sk_index,
                    key="sk_beschenkter_input",
                    help=(
                        "Bestimmt Freibetrag (§ 16 ErbStG) und Steuerklasse (§ 15 ErbStG). "
                        "Für Eltern gilt der Freibetrag von 100.000 € nur bei Erwerben von "
                        "Todes wegen, bei einer Schenkung sind es 20.000 €."
                    ),
                )
                sk_beschenkter = sk_keys[sk_labels.index(sk_label_gewaehlt)]
                st.session_state["sk_beschenkter"] = sk_beschenkter

                # Laufende Rendite: entweder aus der Berechnung oben übernehmen
                # oder frei eingeben.
                # nb_depot existiert nur, wenn der Depot-Import eingebaut ist
                # und eine Datei hochgeladen wurde.
                try:
                    sk_depot = nb_depot
                except NameError:
                    sk_depot = None

                if sk_depot is not None:
                    sk_quote_vorschlag = float(sk_depot["rendite_gewichtet"]) * 100.0
                    sk_quelle_depot    = True
                else:
                    sk_quote_vorschlag = float(nb_result["rendite_gewichtet"]) * 100.0
                    sk_quelle_depot    = False

                sk_uebernehmen = st.checkbox(
                    "Laufende Rendite aus der Berechnung oben übernehmen",
                    value=bool(st.session_state["sk_quote_uebernehmen"]),
                    key="sk_uebernehmen_input",
                    help=(
                        "Übernimmt den Jahreswert aus der Depotdatei, sonst aus den "
                        "eingegebenen Renditeannahmen."
                    ),
                )
                st.session_state["sk_quote_uebernehmen"] = sk_uebernehmen

                if sk_uebernehmen:
                    sk_quote_pct = sk_quote_vorschlag
                    quelle = "der Depotdatei" if sk_quelle_depot else "den Renditeannahmen oben"
                    st.caption(f"Übernommen aus {quelle}: **{sk_quote_pct:.2f} % p.a.**")
                else:
                    sk_quote_pct = st.number_input(
                        "Durchschnittlich zu erwartender Jahreswert (% p.a.)",
                        min_value=0.0,
                        max_value=JAHRESWERT_HOECHSTQUOTE * 100.0,
                        value=float(st.session_state["sk_quote_pct"]),
                        step=0.01, format="%.2f",
                        key="sk_quote_input",
                        help=(
                            "Laufender Ertrag des übertragenen Vermögens. Nach § 16 BewG "
                            f"auf {JAHRESWERT_HOECHSTQUOTE*100:.3f} % gedeckelt."
                        ),
                    )
                    st.session_state["sk_quote_pct"] = sk_quote_pct

                with st.expander("Weitere Angaben", expanded=False):
                    sk_verbraucht = st.number_input(
                        "Innerhalb der letzten 10 Jahre bereits genutzter Freibetrag (€)",
                        min_value=0.0, max_value=1_000_000.0,
                        value=float(st.session_state["sk_verbraucht"]),
                        step=10_000.0, format="%.0f",
                        key="sk_verbraucht_input",
                        help=(
                            "Nach § 14 ErbStG werden Erwerbe innerhalb von zehn Jahren "
                            "zusammengerechnet. Ein bereits genutzter Teil des Freibetrags "
                            "steht nicht erneut zur Verfügung."
                        ),
                    )
                    st.session_state["sk_verbraucht"] = sk_verbraucht

                    sk_jahr = st.number_input(
                        "Jahr des Bewertungsstichtags",
                        min_value=2026, max_value=2100,
                        value=int(st.session_state["sk_stichtagsjahr"]),
                        step=1,
                        key="sk_jahr_input",
                        help="Steuert, welche amtliche Vervielfältiger-Tabelle angewendet wird.",
                    )
                    st.session_state["sk_stichtagsjahr"] = sk_jahr

            sk_res = compute_schenkung_mit_niessbrauch(
                beschenkter=sk_beschenkter,
                alter=int(sk_alter),
                geschlecht=sk_geschlecht,
                jahreswert_quote=sk_quote_pct / 100.0,
                stichtagsjahr=int(sk_jahr),
                vermoegen=float(r["sim_cfg"].initial_wealth),
                freibetrag_verbraucht=float(sk_verbraucht),
            )

            with sk_rechts:
                st.markdown("**Ergebnis**")

                if not sk_res["belastbar"]:
                    st.error(
                        "Bei diesem Alter und diesem Jahreswert zehrt der Kapitalwert des "
                        "Nießbrauchs den Schenkungswert fast vollständig auf. Das Ergebnis "
                        "wäre rechnerisch beliebig groß und damit nicht belastbar. "
                        "Bitte Jahreswert oder Konstellation prüfen."
                    )
                else:
                    st.markdown(
                        f"""
                        <div style="
                            background-color: {COMPANY_BLUE};
                            color: white;
                            border-radius: 8px;
                            padding: 1.1rem 1.4rem;
                            margin-bottom: 0.8rem;
                            text-align: center;
                        ">
                            <div style="font-size: 0.9rem; opacity: 0.85; margin-bottom: 0.3rem;">
                                Möglicher Schenkungsbetrag ohne Schenkungsteuer
                            </div>
                            <div style="font-size: 2rem; font-weight: bold; letter-spacing: 0.02em;">
                                {_euro_str(sk_res['schenkungsbetrag'])}
                            </div>
                        </div>
                        <div style="
                            background-color: {BAND_80_COLOR};
                            color: {COMPANY_BLUE};
                            border-radius: 8px;
                            padding: 1.1rem 1.4rem;
                            margin-bottom: 1rem;
                            text-align: center;
                        ">
                            <div style="font-size: 0.9rem; opacity: 0.9; margin-bottom: 0.3rem;">
                                Ersparte Schenkungsteuer gegenüber einer Übertragung
                                ohne Nießbrauchsvorbehalt
                            </div>
                            <div style="font-size: 2rem; font-weight: bold; letter-spacing: 0.02em;">
                                {_euro_str(sk_res['steuervorteil'])}
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    sk_m1, sk_m2 = st.columns(2)
                    with sk_m1:
                        st.metric(
                            "Freibetrag (§ 16 ErbStG)",
                            _euro_str(sk_res["freibetrag"]),
                            delta=(
                                f"von {_euro_str(sk_res['freibetrag_voll'])}"
                                if sk_res["freibetrag_verbraucht"] > 0 else None
                            ),
                            delta_color="off",
                            help=f"Steuerklasse {sk_res['steuerklasse']} nach § 15 ErbStG.",
                        )
                    with sk_m2:
                        st.metric(
                            "Vervielfältiger (§ 14 BewG)",
                            f"{sk_res['vervielfaeltiger']:.3f}",
                            help=(
                                f"Amtliche Tabelle für Stichtage ab {sk_res['tabelle_ab_jahr']}, "
                                f"Alter {sk_res['alter']}, "
                                f"{'männlich' if sk_geschlecht == 'maennlich' else 'weiblich'}."
                            ),
                        )

                    sk_m3, sk_m4 = st.columns(2)
                    with sk_m3:
                        st.metric(
                            "Kapitalwert des Nießbrauchs",
                            _euro_str(sk_res["niessbrauchswert"]),
                            help="Mindert den steuerpflichtigen Erwerb.",
                        )
                    with sk_m4:
                        st.metric(
                            "Statistische Restlebenserwartung",
                            f"{sk_res['lebenserwartung']:.2f} Jahre",
                            help="Aus derselben amtlichen Tabelle, nur nachrichtlich.",
                        )

                    st.metric(
                        "Laufender Ertrag für den Nießbraucher",
                        f"{_euro_str(sk_res['jahreswert_eur'])} p.a.",
                        help=(
                            "Jahreswert des Nießbrauchs. Dieser Ertrag bleibt beim "
                            "Schenker, das Vermögen geht auf den Beschenkten über."
                        ),
                    )

            # ----------------------------------------------------------------
            # Hinweise
            # ----------------------------------------------------------------
            sk_hinweise = []
            if sk_res["quote_gedeckelt"]:
                sk_hinweise.append(
                    f"Der eingegebene Jahreswert von {sk_res['jahreswert_quote_roh']*100:.2f} % "
                    f"wurde nach § 16 BewG auf {JAHRESWERT_HOECHSTQUOTE*100:.3f} % gedeckelt."
                )
            if sk_res["hoher_hebel"]:
                sk_hinweise.append(
                    f"Der Schenkungsbetrag liegt beim "
                    f"{sk_res['schenkungsbetrag']/sk_res['freibetrag']:.1f}-fachen des "
                    "Freibetrags. Rechnerisch ist das korrekt, in dieser Größenordnung "
                    "sollte die Gestaltung aber mit dem Steuerberater abgestimmt werden."
                )
            if sk_res["uebersteigt_vermoegen"]:
                sk_hinweise.append(
                    f"Der errechnete Schenkungsbetrag übersteigt das in der Simulation "
                    f"hinterlegte Vermögen von {_euro_str(r['sim_cfg'].initial_wealth)}. "
                    "Übertragbar ist höchstens das tatsächlich vorhandene Vermögen."
                )
            if sk_res["tabelle_veraltet"]:
                sk_hinweise.append(
                    f"Für Bewertungsstichtage im Jahr {int(sk_jahr)} liegt die amtliche "
                    f"Tabelle in diesem Tool noch nicht vor. Gerechnet wird mit der Tabelle "
                    f"für Stichtage ab {sk_res['tabelle_ab_jahr']}."
                )
            if sk_res["haerteausgleich"] and sk_res["haerteausgleich"] > 0:
                sk_hinweise.append(
                    "Beim Vergleichsfall ohne Nießbrauchsvorbehalt greift der "
                    "Härteausgleich nach § 19 Abs. 3 ErbStG."
                )

            if sk_hinweise:
                with st.expander(f"⚠️ Hinweise ({len(sk_hinweise)})", expanded=True):
                    for sk_h in sk_hinweise:
                        st.markdown(f"- {sk_h}")

            # ----------------------------------------------------------------
            # Rechenweg
            # ----------------------------------------------------------------
            if sk_res["belastbar"]:
                st.markdown("**Rechenweg**")
                st.markdown(
                    f"""
| Schritt | Formel / Basis | Ergebnis |
|:---|:---|---:|
| Persönlicher Freibetrag | {sk_res['beschenkter_label']}, Steuerklasse {sk_res['steuerklasse']} | **{_euro_str(sk_res['freibetrag'])}** |
| Vervielfältiger | Alter {sk_res['alter']}, {'männlich' if sk_geschlecht == 'maennlich' else 'weiblich'}, Tabelle ab {sk_res['tabelle_ab_jahr']} | **{sk_res['vervielfaeltiger']:.3f}** |
| Nießbrauchsanteil am Schenkungswert | {sk_res['jahreswert_quote']*100:.2f} % × {sk_res['vervielfaeltiger']:.3f} | **{sk_res['jahreswert_quote']*sk_res['vervielfaeltiger']*100:.2f} %** |
| Schenkungsbetrag | {_euro_str(sk_res['freibetrag'])} ÷ (1 − {sk_res['jahreswert_quote']*sk_res['vervielfaeltiger']:.4f}) | **{_euro_str(sk_res['schenkungsbetrag'])}** |
| abzüglich Kapitalwert des Nießbrauchs | | − {_euro_str(sk_res['niessbrauchswert'])} |
| Steuerpflichtiger Erwerb | entspricht genau dem Freibetrag | **{_euro_str(sk_res['freibetrag'])}** |
| **Schenkungsteuer** | | **{_euro_str(sk_res['steuer_mit_niessbrauch'])}** |
| Zum Vergleich ohne Nießbrauch: Erwerb | {_euro_str(sk_res['schenkungsbetrag'])} − {_euro_str(sk_res['freibetrag'])}, abgerundet (§ 10 ErbStG) | {_euro_str(sk_res['erwerb_ohne_abgerundet'])} |
| Steuer darauf | Steuersatz {sk_res['steuersatz_ohne']*100:.0f} % (§ 19 ErbStG) | {_euro_str(sk_res['steuer_ohne_niessbrauch'])} |
| **Steuervorteil** | | **{_euro_str(sk_res['steuervorteil'])}** |
"""
                )

            st.caption(
                "⚠️ **Hinweis:** Diese Berechnung ist eine Überschlagsrechnung für das "
                "Beratungsgespräch und ersetzt keine steuerliche Beratung. Sie unterstellt, "
                "dass innerhalb der letzten zehn Jahre keine weiteren Erwerbe desselben "
                "Beschenkten angefallen sind, soweit oben nichts anderes eingetragen wurde "
                "(§ 14 ErbStG), und berücksichtigt weder sachliche Steuerbefreiungen noch "
                "die Besonderheiten bei Betriebsvermögen oder Immobilien. Ob ein "
                "Nießbrauchsvorbehalt im Einzelfall sinnvoll ist, hängt von der "
                "Gesamtsituation ab und gehört vor jeder Umsetzung zum Steuerberater. "
                "Vervielfältiger gemäß BMF-Schreiben vom 21.10.2025 für Bewertungsstichtage "
                "ab dem 01.01.2026 (Sterbetafel 2022/2024, Rechnungszins 5,5 %); "
                "Freibeträge nach § 16 ErbStG, Steuersätze nach § 19 ErbStG."
            )
            # --- SCHENKUNG-UI: ENDE ---


if __name__ == "__main__":
    run_app()
