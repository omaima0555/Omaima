from __future__ import annotations

from datetime import datetime
import os
from typing import Any

import streamlit as st
from docx import Document

try:
    from .email_utils import EmailAttachment, send_email_with_attachments
    from .finance_engine import (
        PAKISTAN_KIBOR_RATE,
        analyze_financials,
        build_statements_from_assumptions,
        pakistan_tax_rate_from_annual_income,
        read_statement_file,
    )
    from .reporting import (
        build_screening_benchmark_summary,
        create_excel_report,
        create_financial_summary_docx,
        create_screening_docx,
        create_two_page_ppt,
    )
except ImportError:
    from email_utils import EmailAttachment, send_email_with_attachments
    from finance_engine import (
        PAKISTAN_KIBOR_RATE,
        analyze_financials,
        build_statements_from_assumptions,
        pakistan_tax_rate_from_annual_income,
        read_statement_file,
    )
    from reporting import (
        build_screening_benchmark_summary,
        create_excel_report,
        create_financial_summary_docx,
        create_screening_docx,
        create_two_page_ppt,
    )


RECIPIENT_EMAIL = "omaima.irfan@groundup.pk"
SCREENING_QUESTIONS = [
    "Name and industry of startup",
    "Founder background",
    "How many members in team",
    "TAM , SAM , SOM",
    "What problem are you solving?",
    "How frequently does this problem occur?",
    "Who experiences it?",
    "Market growth %",
    "Who are competitors?",
    "What is unique selling point ?",
    "What support are you looking for (funding, mentorship, network)?",
    "What is the biggest risk or challenge you foresee?",
    "What is your business model (how will you make money)?",
    "How much funding do you need, and how will you use it?",
    "Have you validated this idea with potential users? If yes, how many and what feedback and names?",
    "What will your product look like in the next version (roadmap)?",
    "What is your business model and primary revenue streams?",
    "What are your key cost drivers and expected gross margins?",
    "What specific metrics or indicators will you use to measure success over the next 12 months?",
    "What traction have you achieved so far (users, revenue, partnerships, growth rate)?",
]


def _apply_chat_layout_style() -> None:
    st.markdown(
        """
        <style>
        .stApp {
            background: #f7f7f8;
        }

        .block-container {
            max-width: 920px;
            padding-top: 1.2rem;
            padding-bottom: 7rem;
        }

        h1, h2, h3 {
            letter-spacing: -0.01em;
        }

        [data-testid="stChatMessage"] {
            border-radius: 16px;
            padding: 0.35rem 0.65rem;
            margin-bottom: 0.45rem;
            border: 1px solid #e8e8ea;
            box-shadow: 0 1px 1px rgba(0, 0, 0, 0.02);
        }

        [data-testid="stChatMessage"] p,
        [data-testid="stChatMessage"] li,
        [data-testid="stChatMessage"] span {
            color: #0f1115 !important;
        }

        [data-testid="stChatMessage"][aria-label="Chat message from assistant"] {
            background: #ffffff;
        }

        [data-testid="stChatMessage"][aria-label="Chat message from user"] {
            background: #eef3ff;
            border-color: #d6e2ff;
        }

        [data-testid="stChatInput"] {
            position: fixed;
            bottom: 1.2rem;
            left: 50%;
            transform: translateX(-50%);
            width: min(900px, calc(100vw - 2rem));
            z-index: 1000;
        }

        [data-testid="stChatInput"] textarea {
            border-radius: 14px;
            border: 1px solid #d8d8dc;
            background: #ffffff;
        }

        .groundup-header {
            background: #ffffff;
            border: 1px solid #e8e8ea;
            border-radius: 14px;
            padding: 0.85rem 1rem;
            margin-bottom: 0.8rem;
        }

        .groundup-title {
            font-size: 1.06rem;
            font-weight: 600;
            color: #101114;
            margin: 0;
        }

        .groundup-subtitle {
            font-size: 0.88rem;
            color: #666a73;
            margin: 0.15rem 0 0 0;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _time_greeting() -> str:
    hour = datetime.now().hour
    if hour < 12:
        return "Good Morning from GroundUp team"
    if hour < 17:
        return "Good Afternoon from GroundUp team"
    return "Good Evening from GroundUp team"


def _extract_questions_from_docx(file_obj: Any) -> list[str]:
    doc = Document(file_obj)
    questions: list[str] = []

    for paragraph in doc.paragraphs:
        line = paragraph.text.strip()
        if not line:
            continue

        normalized = line.lower()
        if normalized.startswith("q") and ":" in line:
            questions.append(line.split(":", 1)[1].strip())
            continue

        if line[:2].isdigit() and "." in line:
            questions.append(line.split(".", 1)[1].strip())
            continue

        if line[:1].isdigit() and "." in line:
            questions.append(line.split(".", 1)[1].strip())

    deduped = [q for q in questions if q]
    return deduped[:20]


def _collect_screening(questions: list[str]) -> dict[str, str]:
    st.subheader("Initial Screening Chat")
    st.caption("Please answer each question one by one.")

    if "screening_answers" not in st.session_state:
        st.session_state.screening_answers = {}
    if "screening_question_idx" not in st.session_state:
        st.session_state.screening_question_idx = 0
    if "screening_chat_started" not in st.session_state:
        st.session_state.screening_chat_started = False
    if "screening_chat_history" not in st.session_state:
        st.session_state.screening_chat_history = []

    if not st.session_state.screening_chat_started:
        st.session_state.screening_chat_history.append({"role": "assistant", "content": _time_greeting()})
        st.session_state.screening_chat_history.append(
            {
                "role": "assistant",
                "content": "I will ask 20 screening questions. Please answer naturally.",
            }
        )
        first_q = questions[0]
        st.session_state.screening_chat_history.append(
            {"role": "assistant", "content": f"Q1: {first_q}"}
        )
        st.session_state.screening_chat_started = True

    for msg in st.session_state.screening_chat_history:
        with st.chat_message(msg["role"]):
            st.write(msg["content"])

    if st.session_state.screening_question_idx >= len(questions):
        st.success("Initial screening completed.")
        return dict(st.session_state.screening_answers)

    reply = st.chat_input("Type your answer and press Enter")
    if reply:
        current_idx = st.session_state.screening_question_idx
        current_q = questions[current_idx]

        st.session_state.screening_answers[current_q] = reply.strip()
        st.session_state.screening_chat_history.append({"role": "user", "content": reply.strip()})

        next_idx = current_idx + 1
        st.session_state.screening_question_idx = next_idx

        if next_idx < len(questions):
            next_q = questions[next_idx]
            st.session_state.screening_chat_history.append(
                {"role": "assistant", "content": f"Q{next_idx + 1}: {next_q}"}
            )
        else:
            st.session_state.screening_chat_history.append(
                {
                    "role": "assistant",
                    "content": "Thank you. Initial screening is complete.",
                }
            )
        st.rerun()

    return {}


def _email_settings() -> dict[str, Any]:
    with st.sidebar:
        st.subheader("Email Settings")
        st.caption("Required for automatic report delivery.")
        st.caption(
            "For cPanel/Bluehost domain email use SMTP host mail.groundupsports.pk, SMTP port 465 (SSL), "
            "and use the full mailbox email as both username and sender email."
        )
        smtp_host = st.text_input("SMTP host", value=os.getenv("SMTP_HOST", "mail.groundupsports.pk"))
        smtp_port = st.number_input(
            "SMTP port",
            min_value=1,
            max_value=65535,
            value=int(os.getenv("SMTP_PORT", "465")),
        )
        smtp_user = st.text_input("SMTP username", value=os.getenv("SMTP_USER", ""))
        smtp_password = st.text_input("SMTP password", value=os.getenv("SMTP_PASSWORD", ""), type="password")
        sender_email = st.text_input("Sender email", value=os.getenv("SENDER_EMAIL", ""))
        st.caption(f"Reports are sent to: {RECIPIENT_EMAIL}")

    return {
        "smtp_host": smtp_host,
        "smtp_port": int(smtp_port),
        "smtp_user": smtp_user,
        "smtp_password": smtp_password,
        "sender_email": sender_email,
    }


def _can_send_email(cfg: dict[str, Any]) -> bool:
    required = ["smtp_host", "smtp_port", "smtp_user", "smtp_password", "sender_email"]
    return all(cfg.get(k) for k in required)


def _send_screening_email(startup_profile: dict[str, Any], email_cfg: dict[str, Any]) -> None:
    benchmark_summary = build_screening_benchmark_summary(startup_profile)
    screening_doc = create_screening_docx(startup_profile, benchmark_summary)

    attachments = [
        EmailAttachment(
            filename="groundup_initial_screening.docx",
            content=screening_doc,
            mime_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    ]

    send_email_with_attachments(
        smtp_host=email_cfg["smtp_host"],
        smtp_port=email_cfg["smtp_port"],
        smtp_user=email_cfg["smtp_user"],
        smtp_password=email_cfg["smtp_password"],
        sender_email=email_cfg["sender_email"],
        recipient_email=RECIPIENT_EMAIL,
        subject="GroundUp - Initial Screening Completed",
        body_text=(
            "Initial screening is complete. Attached is the generated screening report "
            "with a short industry/competitor comparison summary."
        ),
        attachments=attachments,
    )


def _ask_no_financial_questions() -> dict[str, Any]:
    st.subheader("No Financials Available: Assumption Builder")
    st.caption("Please answer the following to auto-generate financial statements.")

    q: dict[str, Any] = {}
    with st.form("assumptions_form"):
        st.markdown("Revenue")
        q["product_service"] = st.text_input("1. What is your product/service?")
        q["asp"] = st.number_input("2. What is your pricing per unit (ASP)?", min_value=0.0, value=1000.0)
        q["current_customers"] = st.number_input(
            "3. What is your current monthly number of customers/users?", min_value=0.0, value=100.0
        )
        q["monthly_growth_rate"] = st.number_input(
            "4. What is your expected monthly growth rate (%)?", min_value=-100.0, max_value=300.0, value=5.0
        ) / 100
        q["revenue_model"] = st.selectbox(
            "5. What is your revenue model?", ["subscription", "one-time", "commission", "hybrid"]
        )
        q["seasonality"] = st.text_input("6. Do you expect any seasonality in sales?")

        st.markdown("COGS")
        q["cost_per_unit"] = st.number_input("7. What is your cost per unit/product?", min_value=0.0, value=350.0)
        q["variable_costs"] = st.text_input(
            "8. What are your variable costs (raw material, logistics, packaging, etc.)?"
        )
        q["transaction_fee_ratio"] = st.number_input(
            "9. What % of revenue goes to payment gateway or transaction fees?", min_value=0.0, max_value=100.0, value=2.0
        ) / 100
        q["cost_reduction_with_scale"] = st.text_input("10. Do you expect cost reductions with scale?")

        st.markdown("Operating Expenses")
        q["monthly_salaries"] = st.number_input(
            "11. What are your monthly salaries (team-wise breakdown)?", min_value=0.0, value=200000.0
        )
        q["monthly_rent"] = st.number_input("12. What is your monthly rent?", min_value=0.0, value=30000.0)
        q["utilities"] = st.number_input("13. What are your utility expenses?", min_value=0.0, value=10000.0)
        q["software_cost"] = st.number_input("14. What are your software/tool costs?", min_value=0.0, value=15000.0)
        q["marketing_spend"] = st.number_input("15. What is your monthly marketing spend?", min_value=0.0, value=80000.0)
        q["support_cost"] = st.number_input(
            "16. What are your customer support/operational costs?", min_value=0.0, value=20000.0
        )
        q["opex_growth_expectation"] = st.text_input("17. Do you expect expenses to grow over time (% or fixed)?")

        st.markdown("Customer Acquisition")
        q["total_monthly_marketing_spend"] = st.number_input(
            "18. What is your total monthly marketing spend?", min_value=0.0, value=80000.0
        )
        q["customers_acquired_monthly"] = st.number_input(
            "19. How many customers do you acquire monthly?", min_value=1.0, value=50.0
        )
        q["cost_per_lead"] = st.number_input("20. What is your cost per lead?", min_value=0.0, value=200.0)
        q["conversion_rate"] = st.number_input(
            "21. What is your conversion rate (%)?", min_value=0.0, max_value=100.0, value=10.0
        ) / 100

        st.markdown("Customer Metrics")
        q["retention_rate"] = st.number_input(
            "22. What is your customer retention rate (%)?", min_value=0.0, max_value=100.0, value=80.0
        ) / 100
        q["churn_rate"] = st.number_input(
            "23. What is your churn rate (%)?", min_value=0.0, max_value=100.0, value=5.0
        ) / 100
        q["avg_customer_lifetime_months"] = st.number_input(
            "24. What is the average customer lifetime (months)?", min_value=1.0, value=12.0
        )
        q["purchase_frequency"] = st.number_input("25. What is the average purchase frequency?", min_value=0.0, value=1.0)

        st.markdown("Working Capital & Cashflow")
        q["receivable_days"] = st.number_input("26. What is your average collection period (days receivable)?", min_value=0.0, value=30.0)
        q["payable_days"] = st.number_input("27. What is your supplier payment period (days payable)?", min_value=0.0, value=30.0)
        q["inventory_days"] = st.number_input("28. What is your inventory holding period (days)?", min_value=0.0, value=30.0)
        q["current_cash"] = st.number_input("29. How much cash do you currently have?", min_value=0.0, value=1000000.0)

        st.markdown("Funding & Capital Structure")
        q["total_funding_raised"] = st.number_input("30. How much total funding have you raised?", min_value=0.0, value=0.0)
        q["equity_vs_debt_split"] = st.text_input("31. What is the equity vs debt split?")
        st.info(f"32. Interest rate on debt is fixed to Pakistan KIBOR: {PAKISTAN_KIBOR_RATE:.2%}")
        q["interest_rate_on_debt"] = PAKISTAN_KIBOR_RATE
        q["investor_expected_return"] = st.number_input(
            "33. What return do investors expect (%)?", min_value=0.0, max_value=100.0, value=20.0
        ) / 100

        st.markdown("Tax & Regulatory")
        st.info(
            "34. Tax rate is automatically fixed by annual income slab: up to 600k=0%, 600k-1.2M=5%, 1.2M-2.4M=15%, 2.4M-6M=25%, above=35%."
        )
        q["regulatory_costs"] = st.number_input(
            "35. Are there any additional regulatory or compliance costs?", min_value=0.0, value=0.0
        )

        st.markdown("Unit Economics")
        q["arpu"] = st.number_input("36. What is your average revenue per user (ARPU)?", min_value=0.0, value=1000.0)
        q["contribution_margin"] = st.number_input(
            "37. What is your contribution margin per unit/customer?", min_value=0.0, value=500.0
        )

        st.markdown("Scenario & Assumptions")
        q["best_growth"] = st.number_input(
            "38A. Best case growth (%)", min_value=-100.0, max_value=300.0, value=10.0
        ) / 100
        q["base_growth"] = st.number_input(
            "38B. Base case growth (%)", min_value=-100.0, max_value=300.0, value=5.0
        ) / 100
        q["worst_growth"] = st.number_input(
            "38C. Worst case growth (%)", min_value=-100.0, max_value=300.0, value=-2.0
        ) / 100
        q["scenario_cost_change"] = st.text_input("39. How will costs change in different scenarios?")
        q["scenario_cac_change"] = st.text_input("40. How will CAC change in different scenarios?")

        q["base_cost_ratio"] = st.number_input("Base case cost ratio (% of revenue)", min_value=0.0, max_value=200.0, value=80.0) / 100
        q["best_cost_ratio"] = st.number_input("Best case cost ratio (% of revenue)", min_value=0.0, max_value=200.0, value=72.0) / 100
        q["worst_cost_ratio"] = st.number_input("Worst case cost ratio (% of revenue)", min_value=0.0, max_value=200.0, value=88.0) / 100
        q["assumed_pe_multiple"] = st.number_input("Assumed P/E multiple for valuation", min_value=1.0, value=12.0)
        q["terminal_growth"] = st.number_input("Terminal growth rate for DCF (%)", min_value=0.0, max_value=30.0, value=3.0) / 100
        q["shares_outstanding"] = st.number_input("Shares outstanding", min_value=1.0, value=100000.0)
        q["total_debt"] = st.number_input("Total debt (for WACC)", min_value=0.0, value=0.0)
        q["total_equity"] = st.number_input("Total equity (for WACC)", min_value=1.0, value=1000000.0)

        submitted = st.form_submit_button("Run Analysis in Background")

    if submitted:
        q["cogs_ratio"] = (q["cost_per_unit"] / q["asp"]) if q["asp"] else 0.35
        q["projection_months"] = 12
        annual_income = q["current_customers"] * q["asp"] * 12
        q["tax_rate"] = pakistan_tax_rate_from_annual_income(annual_income)
        return q
    return {}


def _run_financial_pipeline(
    startup_profile: dict[str, Any],
    statements: dict[str, Any],
    assumptions: dict[str, Any],
    email_cfg: dict[str, Any],
) -> None:
    analysis = analyze_financials(
        historical_pl=statements["historical_pl"],
        cashflow=statements["cashflow"],
        balance_sheet=statements["balance_sheet"],
        projected_pl=statements["projected_pl"],
        assumptions=assumptions,
    )

    excel_bytes = create_excel_report(
        startup_profile=startup_profile,
        analysis=analysis,
        historical_pl=statements["historical_pl"],
        cashflow=statements["cashflow"],
        balance_sheet=statements["balance_sheet"],
        projected_pl=statements["projected_pl"],
    )
    ppt_bytes = create_two_page_ppt(startup_profile=startup_profile, analysis=analysis)
    docx_bytes = create_financial_summary_docx(startup_profile=startup_profile, analysis=analysis)

    attachments = [
        EmailAttachment(
            filename="groundup_financial_assessment.xlsx",
            content=excel_bytes,
            mime_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ),
        EmailAttachment(
            filename="groundup_financial_assessment_summary.pptx",
            content=ppt_bytes,
            mime_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ),
        EmailAttachment(
            filename="groundup_financial_assessment_summary.docx",
            content=docx_bytes,
            mime_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ),
    ]

    send_email_with_attachments(
        smtp_host=email_cfg["smtp_host"],
        smtp_port=email_cfg["smtp_port"],
        smtp_user=email_cfg["smtp_user"],
        smtp_password=email_cfg["smtp_password"],
        sender_email=email_cfg["sender_email"],
        recipient_email=RECIPIENT_EMAIL,
        subject="GroundUp - Financial Analysis Completed",
        body_text=(
            "Financial analysis and valuation are complete. "
            "Attached are the Excel assessment, 2-page PPT, and summary report."
        ),
        attachments=attachments,
    )


def _income_from_statement(df: Any) -> float:
    if "revenue" in df.columns:
        monthly = float(df["revenue"].astype(float).fillna(0).mean())
        return max(monthly * 12, 0.0)
    return 0.0


def main() -> None:
    st.set_page_config(page_title="Groundup Chatbot", layout="centered", initial_sidebar_state="collapsed")
    _apply_chat_layout_style()

    st.markdown(
        """
        <div class="groundup-header">
            <p class="groundup-title">GroundUp Assistant</p>
            <p class="groundup-subtitle">Startup screening and financial analysis</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    email_cfg = _email_settings()

    with st.sidebar:
        st.subheader("Question Source")
        st.caption("Optional: upload your Groundup Chatbot DOCX to auto-load the first 20 screening questions.")
        screening_docx = st.file_uploader("Upload screening question file (.docx)", type=["docx"], key="screening_docx")

    if "screening_questions" not in st.session_state:
        st.session_state.screening_questions = list(SCREENING_QUESTIONS)

    if screening_docx is not None and not st.session_state.get("screening_done", False):
        try:
            imported_questions = _extract_questions_from_docx(screening_docx)
            if len(imported_questions) >= 20:
                st.session_state.screening_questions = imported_questions[:20]
            else:
                st.warning(
                    "Uploaded DOCX has fewer than 20 detected questions. Using default 20-question set."
                )
                st.session_state.screening_questions = list(SCREENING_QUESTIONS)
        except Exception as exc:
            st.warning(f"Could not parse DOCX questions. Using default set. Details: {exc}")
            st.session_state.screening_questions = list(SCREENING_QUESTIONS)

    if "screening_done" not in st.session_state:
        st.session_state.screening_done = False
    if "startup_profile" not in st.session_state:
        st.session_state.startup_profile = {}
    if "screening_email_sent" not in st.session_state:
        st.session_state.screening_email_sent = False
    if "financial_email_sent" not in st.session_state:
        st.session_state.financial_email_sent = False

    if not st.session_state.screening_done:
        profile = _collect_screening(st.session_state.screening_questions)
        if profile:
            st.session_state.startup_profile = profile
            st.session_state.screening_done = True
            st.rerun()
        return

    if not st.session_state.screening_email_sent:
        st.subheader("Processing Screening")
        st.write("Initial screening is complete. Generating Word report and sending email to GroundUp team.")

        if not _can_send_email(email_cfg):
            st.warning("Please fill SMTP settings in the sidebar to send reports by email.")
            return

        try:
            with st.spinner("Creating report and emailing screening summary..."):
                _send_screening_email(st.session_state.startup_profile, email_cfg)
            st.session_state.screening_email_sent = True
            st.success("Screening report emailed successfully.")
            st.rerun()
        except Exception as exc:
            st.error(f"Could not send screening email: {exc}")
        return

    if st.session_state.financial_email_sent:
        st.success("Thank you. We will reach out to you if you meet our requirements.")
        return

    st.subheader("Financial Information")
    has_financials = st.selectbox(
        "Do you have financial statements available?",
        ["Yes, financials available", "No financials available"],
    )

    if has_financials == "Yes, financials available":
        st.write("Please upload: Historical P&L, Cashflow, Balance Sheet, and Projected Profit/Loss.")

        historical_pl_file = st.file_uploader(
            "Profit & Loss Statement Historical", type=["csv", "xlsx", "xls"], key="hist_pl"
        )
        cashflow_file = st.file_uploader("Cashflow", type=["csv", "xlsx", "xls"], key="cashflow")
        balance_sheet_file = st.file_uploader("Balance Sheet", type=["csv", "xlsx", "xls"], key="bs")
        projected_pl_file = st.file_uploader("Projected Profit/Loss", type=["csv", "xlsx", "xls"], key="proj_pl")

        st.info(f"Debt rate is fixed to Pakistan KIBOR: {PAKISTAN_KIBOR_RATE:.2%}")
        st.info("Tax rate is automatically applied by annual income slab.")

        if st.button("Submit Financials and Run Backend Analysis"):
            if not _can_send_email(email_cfg):
                st.warning("Please fill SMTP settings in the sidebar to send reports by email.")
                return
            if not all([historical_pl_file, cashflow_file, balance_sheet_file, projected_pl_file]):
                st.error("Please upload all 4 required financial files.")
                return

            try:
                with st.spinner("Running hidden financial analysis and emailing reports..."):
                    statements = {
                        "historical_pl": read_statement_file(historical_pl_file),
                        "cashflow": read_statement_file(cashflow_file),
                        "balance_sheet": read_statement_file(balance_sheet_file),
                        "projected_pl": read_statement_file(projected_pl_file),
                    }

                    annual_income = _income_from_statement(statements["projected_pl"]) or _income_from_statement(
                        statements["historical_pl"]
                    )
                    assumptions = {
                        "interest_rate_on_debt": PAKISTAN_KIBOR_RATE,
                        "investor_expected_return": 0.2,
                        "tax_rate": pakistan_tax_rate_from_annual_income(annual_income),
                        "assumed_pe_multiple": 12.0,
                        "terminal_growth": 0.03,
                        "best_growth": 0.1,
                        "base_growth": 0.05,
                        "worst_growth": -0.02,
                        "best_cost_ratio": 0.72,
                        "base_cost_ratio": 0.80,
                        "worst_cost_ratio": 0.88,
                    }
                    _run_financial_pipeline(st.session_state.startup_profile, statements, assumptions, email_cfg)

                st.session_state.financial_email_sent = True
                st.rerun()
            except Exception as exc:
                st.error(f"Could not complete financial pipeline: {exc}")
    else:
        assumptions = _ask_no_financial_questions()
        if assumptions:
            if not _can_send_email(email_cfg):
                st.warning("Please fill SMTP settings in the sidebar to send reports by email.")
                return

            try:
                with st.spinner("Building statements, running hidden analysis, and emailing reports..."):
                    statements = build_statements_from_assumptions(assumptions)
                    _run_financial_pipeline(st.session_state.startup_profile, statements, assumptions, email_cfg)
                st.session_state.financial_email_sent = True
                st.rerun()
            except Exception as exc:
                st.error(f"Could not complete financial pipeline: {exc}")


if __name__ == "__main__":
    main()
