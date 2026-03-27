from __future__ import annotations

from io import BytesIO
from typing import Any

import pandas as pd
from pptx import Presentation
from docx import Document

try:
    from .finance_engine import AnalysisResult
except ImportError:
    from finance_engine import AnalysisResult


def create_excel_report(
    startup_profile: dict[str, Any],
    analysis: AnalysisResult,
    historical_pl: pd.DataFrame,
    cashflow: pd.DataFrame,
    balance_sheet: pd.DataFrame,
    projected_pl: pd.DataFrame,
) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            {"question": list(startup_profile.keys()), "answer": [str(v) for v in startup_profile.values()]}
        ).to_excel(writer, index=False, sheet_name="Startup Profile")

        historical_pl.to_excel(writer, index=False, sheet_name="Historical P&L")
        cashflow.to_excel(writer, index=False, sheet_name="Cashflow")
        balance_sheet.to_excel(writer, index=False, sheet_name="Balance Sheet")
        projected_pl.to_excel(writer, index=False, sheet_name="Projected P&L")

        analysis.profitability.to_excel(writer, index=False, sheet_name="Profitability Ratios")
        analysis.liquidity_gearing.to_excel(writer, index=False, sheet_name="Liquidity_Gearing")
        analysis.investor.to_excel(writer, index=False, sheet_name="Investor Ratios")
        analysis.mom_trend.to_excel(writer, index=False, sheet_name="MoM Trend")
        analysis.unit_economics.to_excel(writer, index=False, sheet_name="Unit Economics")
        analysis.expense_mix.to_excel(writer, index=False, sheet_name="Expense Mix")
        analysis.scenario.to_excel(writer, index=False, sheet_name="Scenarios")
        analysis.valuation.to_excel(writer, index=False, sheet_name="Valuation")

        pd.DataFrame({"notes": analysis.key_notes}).to_excel(writer, index=False, sheet_name="Notes")

    output.seek(0)
    return output.getvalue()


def create_two_page_ppt(startup_profile: dict[str, Any], analysis: AnalysisResult) -> bytes:
    prs = Presentation()

    slide1 = prs.slides.add_slide(prs.slide_layouts[5])
    slide1.shapes.title.text = "Groundup Startup Financial Assessment"

    left = slide1.shapes.add_textbox(20, 80, 680, 300)
    tf = left.text_frame
    tf.text = "Startup Summary"
    for key in [
        "Name and industry of startup",
        "Founder background",
        "How many members in team",
        "What problem are you solving?",
        "Who are competitors?",
        "What is unique selling point ?",
    ]:
        p = tf.add_paragraph()
        p.text = f"- {key}: {startup_profile.get(key, 'N/A')}"

    slide2 = prs.slides.add_slide(prs.slide_layouts[5])
    slide2.shapes.title.text = "Financial Highlights (2-Page Deck: Page 2)"

    box = slide2.shapes.add_textbox(20, 80, 680, 320)
    tf2 = box.text_frame
    tf2.text = "Key Metrics"

    dcf_value = float(analysis.valuation.loc[analysis.valuation["method"] == "DCF", "value"].iloc[0])
    pe_value = float(analysis.valuation.loc[analysis.valuation["method"] == "P/E", "value"].iloc[0])
    wacc = float(analysis.investor.loc[analysis.investor["metric"] == "WACC", "value"].iloc[0])
    burn = float(analysis.unit_economics.loc[analysis.unit_economics["metric"] == "Burn Rate (monthly)", "value"].iloc[0])
    cac = float(analysis.unit_economics.loc[analysis.unit_economics["metric"] == "CAC", "value"].iloc[0])

    metrics = [
        f"- DCF Valuation: {dcf_value:,.2f}",
        f"- P/E Valuation: {pe_value:,.2f}",
        f"- WACC: {wacc:.2%}",
        f"- Burn Rate (Monthly): {burn:,.2f}",
        f"- CAC: {cac:,.2f}",
    ]

    for line in metrics:
        p = tf2.add_paragraph()
        p.text = line

    p = tf2.add_paragraph()
    p.text = "Scenario Snapshot"
    for _, row in analysis.scenario.iterrows():
        p = tf2.add_paragraph()
        p.text = (
            f"- {row['scenario']}: growth={row['growth_rate']:.1%}, "
            f"ending revenue={row['ending_revenue']:,.2f}, ending cash={row['ending_cash_runway_value']:,.2f}"
        )

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output.getvalue()


def build_screening_benchmark_summary(startup_profile: dict[str, Any]) -> str:
    industry = str(startup_profile.get("Name and industry of startup", "")).lower()
    traction = str(startup_profile.get("What traction have you achieved so far (users, revenue, partnerships, growth rate)?", ""))
    usp = str(startup_profile.get("What is unique selling point ?", ""))
    competitors = str(startup_profile.get("Who are competitors?", ""))
    market = str(startup_profile.get("TAM , SAM , SOM", ""))

    benchmark_map = {
        "saas": "SaaS benchmarks: net revenue retention > 100%, strong payback typically under 18 months.",
        "fintech": "Fintech benchmarks: compliance quality, default control, and trust metrics drive premium valuation.",
        "ecommerce": "E-commerce benchmarks: repeat purchase rate, contribution margin, and fulfillment efficiency are key.",
        "health": "Health-tech benchmarks: regulatory readiness and clinical/user outcomes are key competitive edges.",
        "edtech": "Ed-tech benchmarks: learner completion, retention, and cost-effective acquisition are key.",
    }

    selected_benchmark = "General startup benchmark: growth consistency, healthy unit economics, and clear defensibility are prioritized."
    for key, value in benchmark_map.items():
        if key in industry:
            selected_benchmark = value
            break

    lines = [
        "Initial Screening Benchmark Summary",
        f"Industry stated: {startup_profile.get('Name and industry of startup', 'N/A')}",
        f"Competitors provided: {competitors or 'N/A'}",
        f"Market sizing context (TAM/SAM/SOM): {market or 'N/A'}",
        f"USP highlight: {usp or 'N/A'}",
        f"Traction highlight: {traction or 'N/A'}",
        "",
        "Industry comparison note:",
        selected_benchmark,
        "",
        "Short assessment:",
        "The startup appears to have provided baseline screening inputs. Competitive positioning should be validated against named competitors using comparable pricing, growth, and margin metrics during diligence.",
    ]
    return "\n".join(lines)


def create_screening_docx(startup_profile: dict[str, Any], benchmark_summary: str) -> bytes:
    doc = Document()
    doc.add_heading("GroundUp Initial Screening Report", level=1)
    doc.add_paragraph("This report is generated automatically from chatbot intake responses.")

    doc.add_heading("Screening Responses", level=2)
    for question, answer in startup_profile.items():
        doc.add_paragraph(f"{question}", style="List Bullet")
        doc.add_paragraph(str(answer))

    doc.add_heading("Industry and Competitor Summary", level=2)
    for line in benchmark_summary.splitlines():
        doc.add_paragraph(line)

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()


def create_financial_summary_docx(
    startup_profile: dict[str, Any],
    analysis: AnalysisResult,
) -> bytes:
    doc = Document()
    doc.add_heading("GroundUp Financial Assessment Summary", level=1)
    doc.add_paragraph(
        f"Startup: {startup_profile.get('Name and industry of startup', 'N/A')}"
    )

    doc.add_heading("Valuation", level=2)
    for _, row in analysis.valuation.iterrows():
        doc.add_paragraph(f"{row['method']}: {float(row['value']):,.2f}", style="List Bullet")

    doc.add_heading("Investor Metrics", level=2)
    for _, row in analysis.investor.iterrows():
        value = row["value"]
        if isinstance(value, float):
            doc.add_paragraph(f"{row['metric']}: {value:,.4f}", style="List Bullet")
        else:
            doc.add_paragraph(f"{row['metric']}: {value}", style="List Bullet")

    doc.add_heading("Scenario Snapshot", level=2)
    for _, row in analysis.scenario.iterrows():
        doc.add_paragraph(
            (
                f"{row['scenario']}: growth={float(row['growth_rate']):.1%}, "
                f"ending revenue={float(row['ending_revenue']):,.2f}, "
                f"ending cash={float(row['ending_cash_runway_value']):,.2f}"
            ),
            style="List Bullet",
        )

    doc.add_heading("Notes", level=2)
    for note in analysis.key_notes:
        doc.add_paragraph(note, style="List Bullet")

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()
