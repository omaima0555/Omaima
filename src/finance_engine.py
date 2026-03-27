from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from typing import Any

import numpy as np
import pandas as pd


PAKISTAN_KIBOR_RATE = 0.22


def pakistan_tax_rate_from_annual_income(annual_income: float) -> float:
    if annual_income <= 600_000:
        return 0.0
    if annual_income <= 1_200_000:
        return 0.05
    if annual_income <= 2_400_000:
        return 0.15
    if annual_income <= 6_000_000:
        return 0.25
    return 0.35


@dataclass
class AnalysisResult:
    profitability: pd.DataFrame
    liquidity_gearing: pd.DataFrame
    investor: pd.DataFrame
    mom_trend: pd.DataFrame
    unit_economics: pd.DataFrame
    expense_mix: pd.DataFrame
    scenario: pd.DataFrame
    valuation: pd.DataFrame
    key_notes: list[str]


def read_statement_file(file_obj: Any) -> pd.DataFrame:
    """Read CSV or Excel upload into a dataframe."""
    name = getattr(file_obj, "name", "").lower()
    if name.endswith(".csv"):
        df = pd.read_csv(file_obj)
    elif name.endswith(".xlsx") or name.endswith(".xls"):
        df = pd.read_excel(file_obj)
    else:
        raise ValueError("Unsupported file format. Please upload CSV or Excel files.")

    if df.empty:
        raise ValueError(f"Uploaded file {name} is empty.")
    return normalize_dataframe(df)


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [str(c).strip().lower().replace(" ", "_") for c in out.columns]
    return out


def _match_column(df: pd.DataFrame, aliases: list[str], default: float = 0.0) -> pd.Series:
    for alias in aliases:
        if alias in df.columns:
            return pd.to_numeric(df[alias], errors="coerce").fillna(0.0)
    return pd.Series([default] * len(df), index=df.index, dtype=float)


def _period_series(df: pd.DataFrame) -> pd.Series:
    for c in ["period", "month", "date"]:
        if c in df.columns:
            return df[c].astype(str)
    return pd.Series([f"M{i + 1}" for i in range(len(df))], index=df.index)


def _safe_div(a: pd.Series | float, b: pd.Series | float) -> pd.Series | float:
    if isinstance(a, pd.Series) or isinstance(b, pd.Series):
        a_s = a if isinstance(a, pd.Series) else pd.Series([a])
        b_s = b if isinstance(b, pd.Series) else pd.Series([b])
        return np.where(np.array(b_s) == 0, 0.0, np.array(a_s) / np.array(b_s))
    if b == 0:
        return 0.0
    return a / b


def compute_wacc(
    debt: float,
    equity: float,
    cost_of_debt: float,
    cost_of_equity: float,
    tax_rate: float,
) -> float:
    total_capital = debt + equity
    if total_capital <= 0:
        return max(cost_of_equity, 0.12)
    w_d = debt / total_capital
    w_e = equity / total_capital
    return (w_d * cost_of_debt * (1 - tax_rate)) + (w_e * cost_of_equity)


def dcf_valuation(monthly_fcff: pd.Series, annual_wacc: float, terminal_growth: float = 0.03) -> float:
    if monthly_fcff.empty:
        return 0.0
    r_m = (1 + annual_wacc) ** (1 / 12) - 1
    discount_factors = np.array([(1 + r_m) ** (i + 1) for i in range(len(monthly_fcff))])
    pv_cashflows = np.sum(np.array(monthly_fcff) / discount_factors)

    last_month_fcff = float(monthly_fcff.iloc[-1])
    annualized_last_fcff = last_month_fcff * 12
    if annual_wacc <= terminal_growth:
        terminal_growth = max(0.0, annual_wacc - 0.01)
    terminal_value = annualized_last_fcff * (1 + terminal_growth) / max(annual_wacc - terminal_growth, 1e-6)
    terminal_value_pv = terminal_value / ((1 + annual_wacc) ** (len(monthly_fcff) / 12))
    return float(pv_cashflows + terminal_value_pv)


def build_statements_from_assumptions(inputs: dict[str, Any]) -> dict[str, pd.DataFrame]:
    months = int(inputs.get("projection_months", 12))
    start_customers = float(inputs.get("current_customers", 100))
    monthly_growth = float(inputs.get("monthly_growth_rate", 0.05))
    asp = float(inputs.get("asp", 1000))
    cogs_ratio = float(inputs.get("cogs_ratio", 0.35))
    fee_ratio = float(inputs.get("transaction_fee_ratio", 0.02))
    salary = float(inputs.get("monthly_salaries", 200000))
    rent = float(inputs.get("monthly_rent", 30000))
    utilities = float(inputs.get("utilities", 10000))
    software = float(inputs.get("software_cost", 15000))
    marketing = float(inputs.get("marketing_spend", 80000))
    support = float(inputs.get("support_cost", 20000))
    dep_amort = float(inputs.get("depreciation_amortization", 12000))
    interest = float(inputs.get("monthly_interest_expense", 5000))
    annual_income_proxy = max(start_customers * asp * 12, 0.0)
    tax_rate = float(inputs.get("tax_rate", pakistan_tax_rate_from_annual_income(annual_income_proxy)))
    capex_ratio = float(inputs.get("capex_ratio", 0.04))
    nwc_ratio = float(inputs.get("nwc_ratio", 0.01))
    cash_opening = float(inputs.get("current_cash", 1000000))
    shares = float(inputs.get("shares_outstanding", 100000))

    period = [f"M{i + 1}" for i in range(months)]
    customers = [start_customers * ((1 + monthly_growth) ** i) for i in range(months)]
    revenue = np.array(customers) * asp
    cogs = revenue * cogs_ratio
    txn_fees = revenue * fee_ratio

    opex = salary + rent + utilities + software + marketing + support
    operating_expenses = np.array([opex] * months)

    ebitda = revenue - cogs - txn_fees - operating_expenses
    ebit = ebitda - dep_amort
    tax_expense = np.maximum(ebit - interest, 0) * tax_rate
    net_income = ebit - interest - tax_expense

    capex = revenue * capex_ratio
    delta_nwc = np.insert(np.diff(revenue) * nwc_ratio, 0, revenue[0] * nwc_ratio)
    operating_cf = net_income + dep_amort - delta_nwc
    investing_cf = -capex
    financing_cf = np.array([0.0] * months)
    ending_cash = np.cumsum(operating_cf + investing_cf + financing_cf) + cash_opening

    pl = pd.DataFrame(
        {
            "period": period,
            "revenue": revenue,
            "cogs": cogs + txn_fees,
            "operating_expenses": operating_expenses,
            "depreciation_amortization": dep_amort,
            "interest_expense": interest,
            "tax_expense": tax_expense,
            "net_income": net_income,
            "shares_outstanding": shares,
            "marketing_spend": marketing,
            "customers_acquired": np.maximum(np.array(customers) * 0.25, 1),
        }
    )

    cf = pd.DataFrame(
        {
            "period": period,
            "operating_cash_flow": operating_cf,
            "investing_cash_flow": investing_cf,
            "financing_cash_flow": financing_cf,
            "ending_cash": ending_cash,
        }
    )

    total_debt = float(inputs.get("total_debt", 0))
    total_equity = float(inputs.get("total_equity", 1_000_000))
    current_assets = ending_cash + revenue * (float(inputs.get("receivable_days", 30)) / 30)
    current_liabilities = (cogs * 0.25) + (float(inputs.get("payable_days", 30)) / 30) * cogs * 0.05
    bs = pd.DataFrame(
        {
            "period": period,
            "current_assets": current_assets,
            "current_liabilities": current_liabilities,
            "total_debt": np.array([total_debt] * months),
            "total_equity": np.array([total_equity] * months) + np.cumsum(net_income),
            "inventory": cogs * (float(inputs.get("inventory_days", 30)) / 30),
            "receivables": revenue * (float(inputs.get("receivable_days", 30)) / 30),
            "payables": cogs * (float(inputs.get("payable_days", 30)) / 30),
        }
    )

    projected_pl = pl.copy()
    return {"historical_pl": pl, "cashflow": cf, "balance_sheet": bs, "projected_pl": projected_pl}


def analyze_financials(
    historical_pl: pd.DataFrame,
    cashflow: pd.DataFrame,
    balance_sheet: pd.DataFrame,
    projected_pl: pd.DataFrame,
    assumptions: dict[str, Any],
) -> AnalysisResult:
    hist = normalize_dataframe(historical_pl)
    cf = normalize_dataframe(cashflow)
    bs = normalize_dataframe(balance_sheet)
    proj = normalize_dataframe(projected_pl)

    hist_period = _period_series(hist)
    hist_revenue = _match_column(hist, ["revenue", "sales", "turnover"])
    hist_cogs = _match_column(hist, ["cogs", "cost_of_goods_sold", "cost_of_sales"])
    hist_opex = _match_column(hist, ["operating_expenses", "opex", "operating_cost"])
    hist_dep = _match_column(hist, ["depreciation_amortization", "depreciation", "amortization"])
    hist_interest = _match_column(hist, ["interest_expense", "interest"])
    hist_tax = _match_column(hist, ["tax_expense", "tax"])
    hist_net_income = _match_column(hist, ["net_income", "profit_after_tax", "net_profit"])
    hist_marketing = _match_column(hist, ["marketing_spend", "marketing_expense"])
    hist_cust_acq = _match_column(hist, ["customers_acquired", "new_customers"], default=1.0)

    ebitda = hist_revenue - hist_cogs - hist_opex + hist_dep
    gross_margin = _safe_div(hist_revenue - hist_cogs, hist_revenue)
    net_margin = _safe_div(hist_net_income, hist_revenue)

    profitability = pd.DataFrame(
        {
            "period": hist_period,
            "gross_profit_margin": gross_margin,
            "net_profit_margin": net_margin,
            "ebitda": ebitda,
        }
    )

    bs_period = _period_series(bs)
    current_assets = _match_column(bs, ["current_assets"])
    current_liabilities = _match_column(bs, ["current_liabilities"])
    debt = _match_column(bs, ["total_debt", "debt"])
    equity = _match_column(bs, ["total_equity", "equity"])
    current_ratio = _safe_div(current_assets, current_liabilities)
    debt_equity = _safe_div(debt, equity)

    liquidity_gearing = pd.DataFrame(
        {
            "period": bs_period,
            "current_ratio": current_ratio,
            "debt_to_equity_ratio": debt_equity,
        }
    )

    proj_revenue = _match_column(proj, ["revenue", "sales"])
    proj_net_income = _match_column(proj, ["net_income", "net_profit"])
    shares = _match_column(proj, ["shares_outstanding"], default=float(assumptions.get("shares_outstanding", 100000)))
    eps = _safe_div(proj_net_income, shares)
    cost_of_debt = float(assumptions.get("interest_rate_on_debt", PAKISTAN_KIBOR_RATE))
    cost_of_equity = float(assumptions.get("investor_expected_return", 0.2))
    annual_income = float(np.mean(proj_revenue)) * 12 if len(proj_revenue) else 0.0
    tax_rate = float(assumptions.get("tax_rate", pakistan_tax_rate_from_annual_income(annual_income)))
    wacc = compute_wacc(float(debt.iloc[-1]), float(equity.iloc[-1]), cost_of_debt, cost_of_equity, tax_rate)

    proj_cogs = _match_column(proj, ["cogs", "cost_of_goods_sold"])
    proj_opex = _match_column(proj, ["operating_expenses", "opex"])
    proj_dep = _match_column(proj, ["depreciation_amortization", "depreciation"])
    proj_interest = _match_column(proj, ["interest_expense", "interest"])
    capex = _match_column(proj, ["capex"], default=0.04) * np.where(_match_column(proj, ["capex"], default=0.0) > 1, 1.0, proj_revenue)
    nwc_ratio = float(assumptions.get("nwc_ratio", 0.01))
    delta_nwc = pd.Series(np.insert(np.diff(proj_revenue), 0, proj_revenue.iloc[0]) * nwc_ratio)
    ebit_proj = proj_revenue - proj_cogs - proj_opex - proj_dep
    fcff = ebit_proj * (1 - tax_rate) + proj_dep - capex - delta_nwc

    dcf_value = dcf_valuation(fcff, annual_wacc=max(wacc, 0.01), terminal_growth=float(assumptions.get("terminal_growth", 0.03)))
    avg_eps = float(np.mean(eps)) if len(eps) else 0.0
    pe_multiple = float(assumptions.get("assumed_pe_multiple", 12.0))
    pe_valuation = float(np.mean(proj_net_income)) * pe_multiple if len(proj_net_income) else 0.0
    implied_price = avg_eps * pe_multiple
    pe_ratio = pe_multiple

    investor = pd.DataFrame(
        {
            "metric": ["EPS (avg)", "P/E Ratio (assumed)", "Implied Price/Share", "WACC"],
            "value": [avg_eps, pe_ratio, implied_price, wacc],
        }
    )

    cf_period = _period_series(cf)
    ending_cash = _match_column(cf, ["ending_cash", "cash"])
    mom_trend = pd.DataFrame(
        {
            "period": hist_period,
            "revenue_mom_growth": pd.Series(hist_revenue).pct_change().fillna(0.0),
            "net_income_mom_growth": pd.Series(hist_net_income).pct_change().fillna(0.0),
            "ending_cash_mom_growth": pd.Series(ending_cash).pct_change().fillna(0.0).reindex(range(len(hist_period)), fill_value=0.0),
        }
    )

    avg_marketing = float(np.mean(hist_marketing)) if len(hist_marketing) else 0.0
    avg_new_customers = float(np.mean(hist_cust_acq)) if len(hist_cust_acq) else 1.0
    cac = avg_marketing / max(avg_new_customers, 1.0)
    gross_profit_per_customer = float(np.mean((hist_revenue - hist_cogs) / np.maximum(hist_cust_acq, 1.0)))
    payback_period_months = cac / max(gross_profit_per_customer, 1e-6)
    burn_rate = abs(float(np.mean(np.minimum(_match_column(cf, ["operating_cash_flow"]), 0.0))))

    unit_economics = pd.DataFrame(
        {
            "metric": ["CAC", "Payback Period (months)", "Burn Rate (monthly)", "Gross Profit per New Customer"],
            "value": [cac, payback_period_months, burn_rate, gross_profit_per_customer],
        }
    )

    expense_mix = pd.DataFrame(
        {
            "period": hist_period,
            "cogs_pct_revenue": _safe_div(hist_cogs, hist_revenue),
            "opex_pct_revenue": _safe_div(hist_opex, hist_revenue),
            "marketing_pct_revenue": _safe_div(hist_marketing, hist_revenue),
            "interest_pct_revenue": _safe_div(hist_interest, hist_revenue),
            "tax_pct_revenue": _safe_div(hist_tax, hist_revenue),
        }
    )

    base_growth = float(assumptions.get("base_growth", 0.05))
    best_growth = float(assumptions.get("best_growth", 0.1))
    worst_growth = float(assumptions.get("worst_growth", -0.02))
    base_cost_ratio = float(assumptions.get("base_cost_ratio", 0.8))
    best_cost_ratio = float(assumptions.get("best_cost_ratio", 0.72))
    worst_cost_ratio = float(assumptions.get("worst_cost_ratio", 0.88))
    months = int(assumptions.get("scenario_months", 12))
    start_rev = float(proj_revenue.iloc[0]) if len(proj_revenue) else 0.0
    start_cash = float(ending_cash.iloc[-1]) if len(ending_cash) else float(assumptions.get("current_cash", 0.0))

    scenario_rows: list[dict[str, Any]] = []
    for label, g, c_ratio in [
        ("Best", best_growth, best_cost_ratio),
        ("Base", base_growth, base_cost_ratio),
        ("Worst", worst_growth, worst_cost_ratio),
    ]:
        rev = start_rev
        cash_run = start_cash
        total_profit = 0.0
        for _ in range(months):
            rev = rev * (1 + g)
            profit = rev * (1 - c_ratio)
            total_profit += profit
            cash_run += profit
        scenario_rows.append(
            {
                "scenario": label,
                "growth_rate": g,
                "cost_ratio": c_ratio,
                "ending_revenue": rev,
                "total_profitability": total_profit,
                "ending_cash_runway_value": cash_run,
            }
        )
    scenario = pd.DataFrame(scenario_rows)

    valuation = pd.DataFrame(
        {
            "method": ["DCF", "P/E"],
            "value": [dcf_value, pe_valuation],
        }
    )

    notes = [
        "Ratios are estimated when uploaded columns are missing expected labels.",
        "DCF uses projected FCFF with user-assumed WACC and terminal growth.",
        "Scenario outputs represent simplified directional sensitivity, not audit-grade forecasts.",
    ]

    return AnalysisResult(
        profitability=profitability,
        liquidity_gearing=liquidity_gearing,
        investor=investor,
        mom_trend=mom_trend,
        unit_economics=unit_economics,
        expense_mix=expense_mix,
        scenario=scenario,
        valuation=valuation,
        key_notes=notes,
    )
