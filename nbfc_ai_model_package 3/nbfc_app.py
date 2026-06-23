"""
NBFC Opportunity Intelligence — Streamlit dashboard.

Two modes:
  1. Search bar  — look up any person or company. If the entity is in the
                   uploaded/loaded NBFC data it is analysed with the KPMG
                   T1-T8 framework; if not, the agent researches it live on
                   the public web (OpenRouter ":online" model) for automation.
  2. Batch run   — score the whole NBFC list, generate stakeholder leads with
                   real contact details, and export the Excel report.

Run:  streamlit run nbfc_app.py
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any, Optional

import pandas as pd
import streamlit as st # type: ignore

import nbfc_ai_production as engine
import lead_store

st.set_page_config(page_title="NBFC Opportunity Intelligence", page_icon="📊", layout="wide")

DEFAULT_INPUT = "Non-Banking Financial Companies (NBFCs).xlsx"


@st.cache_resource
def get_settings() -> engine.Settings:
    return engine.Settings.from_env()


def _trigger_caption(code: str) -> str:
    td = engine.TRIGGERS.get(code)
    return f"{code} · {td.name}" if td else (code or "No trigger")


def render_company_result(result: dict[str, Any]) -> None:
    company = result["company"]
    cols = st.columns(4)
    cols[0].metric("Opportunity Score", f"{company['Opportunity Score']}/100")
    cols[1].metric("Classification", company["Opportunity Classification"])
    cols[2].metric("Primary Trigger", _trigger_caption(company["Primary Trigger Code"]))
    cols[3].metric("Deal Band", company["Estimated Deal Band"])

    with st.expander("Score breakdown (PDF section 10 weights)", expanded=False):
        st.write(pd.DataFrame([{
            "Trigger Intent (30%)": company["Score: Trigger Intent"],
            "Tech Stack Friction (25%)": company["Score: Tech Stack Friction"],
            "Regulatory Pressure (25%)": company["Score: Regulatory Pressure"],
            "Persona Accessibility (20%)": company["Score: Persona Accessibility"],
        }]))

    st.markdown(f"**Tier:** {company['Tier']}  |  **RBI Layer:** {company['RBI Layer'] or 'n/a'}  "
                f"|  **Segment:** {company['NBFC Segment'] or 'n/a'}")
    st.markdown(f"**Detected triggers:** {company['All Detected Triggers'] or 'none'}")
    st.markdown(f"**Detected signals:** {company['Detected Signals'] or 'none'}")
    st.markdown(f"**Technology pain point:** {company['Technology Pain Point']}")
    st.markdown(f"**Recommended KPMG offering:** {company['Recommended Consulting Offering']}")
    st.markdown(f"**Reason for targeting:** {company['Reason For Targeting']}")
    st.markdown(f"**Next best action:** {company['Next Best Action']}")
    if company["AI Strategic Insight"]:
        st.info(f"AI insight: {company['AI Strategic Insight']}")

    st.subheader("Stakeholder leads")
    leads_df = pd.DataFrame(result["stakeholders"])
    if leads_df.empty:
        st.write("No leads found.")
    else:
        st.dataframe(
            leads_df[["Name", "Designation", "Buyer Persona", "Email", "Phone",
                      "Relevance Score", "Accessibility Score", "Lead Source",
                      "Suggested Outreach Angle"]],
            use_container_width=True, hide_index=True,
        )


def render_web_result(web: dict[str, Any]) -> None:
    if web.get("_error"):
        st.warning(web["_error"])
        return
    if web.get("raw_response"):
        st.write(web["raw_response"])
        return

    st.markdown(f"**{web.get('name', 'Unknown')}** — {web.get('designation', '') or web.get('entity_type', '')}")
    if web.get("company"):
        st.caption(f"Company: {web['company']}")
    st.write(web.get("summary", ""))

    triggers = web.get("detected_triggers") or []
    if triggers:
        st.markdown("**Detected triggers:** " + ", ".join(str(t) for t in triggers))
    if web.get("recommended_kpmg_angle"):
        st.markdown(f"**Recommended KPMG angle:** {web['recommended_kpmg_angle']}")

    contacts = web.get("public_contacts") or []
    if contacts:
        st.subheader("Public business contacts (verify before outreach)")
        st.dataframe(pd.DataFrame(contacts), use_container_width=True, hide_index=True)
    else:
        st.caption("No publicly verified contact details found.")

    sources = web.get("sources") or []
    if sources:
        st.markdown("**Sources:**")
        for src in sources:
            st.markdown(f"- {src}")
    st.caption(f"Confidence: {web.get('confidence', 0)}/100")


# ------------- Sidebar / status -------------

settings = get_settings()
st.sidebar.title("⚙️ Configuration")
or_ok = bool(settings.llm_api_key) and len(settings.llm_api_key) > 20
st.sidebar.write(f"{settings.llm_provider.title()} (AI + web search):",
                 "✅ configured" if or_ok else "❌ not configured / invalid key")
if not or_ok:
    st.sidebar.warning(
        "Set GROQ_API_KEY (or LLM_API_KEY) in `.env`. "
        "Without it, AI insight and live web search are disabled — local scoring still works."
    )
st.sidebar.write("Model:", settings.llm_model)
st.sidebar.write("Web-search model:", settings.llm_online_model)

input_path_str = st.sidebar.text_input("NBFC data file", value=DEFAULT_INPUT)
input_path = Path(input_path_str) if input_path_str else None

st.title("📊 NBFC Opportunity Intelligence")
st.caption("KPMG India BFSI framework · trigger taxonomy T1–T8 · proxy-based scoring · real contact leads")

@st.cache_resource
def get_lead_store() -> "lead_store.LeadStore":
    return lead_store.LeadStore()


tab_search, tab_batch, tab_leadgen = st.tabs(
    ["🔍 Search a person / company", "📦 Batch lead generation", "🌐 Google lead gen + store"]
)


# ------------- Search tab -------------

with tab_search:
    st.subheader("Search")
    st.write("Enter a company or person. If they aren't in your data, the agent searches "
             "the public web to build the lead automatically.")
    query = st.text_input("Search query", placeholder="e.g. 'Tata Capital' or 'Head of Risk, Bajaj Finance'",
                          key="search_query")
    use_web = st.checkbox("Use live web search if not found locally", value=True)
    if st.button("Search", type="primary") and query.strip():
        with st.spinner("Searching…"):
            result = engine.search_entity(query.strip(), settings, input_path=input_path, use_web=use_web)
        st.caption(f"Source: {result['source']}")
        if result["local"]:
            for r in result["local"]:
                st.divider()
                render_company_result(r)
        if result.get("web"):
            st.divider()
            st.subheader("Live web research")
            render_web_result(result["web"])
        if not result["local"] and not result.get("web"):
            st.info("No local match and web search is disabled or unavailable.")


# ------------- Batch tab -------------

with tab_batch:
    st.subheader("Batch lead generation")
    uploaded = st.file_uploader("Upload an NBFC Excel (or use the sidebar file)", type=["xlsx"])
    limit = st.number_input("Limit companies (0 = all)", min_value=0, value=0, step=1)
    use_ai = st.checkbox("Generate AI strategic insight (needs LLM key)", value=bool(or_ok))

    if st.button("Run analysis", type="primary"):
        try:
            if uploaded is not None:
                df = pd.read_excel(uploaded)
            elif input_path and input_path.exists():
                df = pd.read_excel(input_path)
            else:
                st.error("No input file. Upload one or set a valid path in the sidebar.")
                st.stop()
        except Exception as exc:
            st.error(f"Could not read input: {exc}")
            st.stop()

        rows = df.to_dict("records")
        if limit and limit > 0:
            rows = rows[: int(limit)]

        openrouter = engine.LLMClient(settings)
        company_rows: list[dict[str, Any]] = []
        stakeholder_all: list[dict[str, Any]] = []
        progress = st.progress(0.0, text="Analysing companies…")
        for i, row in enumerate(rows, start=1):
            res = engine.analyze_company(row, openrouter, use_ai_insight=use_ai and bool(or_ok))
            company_rows.append(res["company"])
            stakeholder_all.extend(res["stakeholders"])
            progress.progress(i / len(rows), text=f"{i}/{len(rows)} · {res['company']['Company Name']}")
        progress.empty()

        company_df = pd.DataFrame(company_rows)[engine.FINAL_COLUMNS]
        stakeholder_df = pd.DataFrame(stakeholder_all)
        if not stakeholder_df.empty:
            stakeholder_df = stakeholder_df[engine.STAKEHOLDER_COLUMNS]

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Companies", len(company_df))
        c2.metric("Immediate", int((company_df["Opportunity Classification"] == "Immediate Opportunity").sum()))
        c3.metric("Emerging", int((company_df["Opportunity Classification"] == "Emerging Opportunity").sum()))
        c4.metric("Total leads", len(stakeholder_df))

        st.subheader("Company intelligence")
        st.dataframe(company_df, use_container_width=True, hide_index=True)
        st.subheader("Stakeholder leads (with real contacts)")
        st.dataframe(stakeholder_df, use_container_width=True, hide_index=True)

        buffer = io.BytesIO()
        engine.write_excel_report(company_df, stakeholder_df, Path("__streamlit_tmp.xlsx"))
        with open("__streamlit_tmp.xlsx", "rb") as fh:
            buffer.write(fh.read())
        Path("__streamlit_tmp.xlsx").unlink(missing_ok=True)
        st.download_button("⬇️ Download Excel report", data=buffer.getvalue(),
                           file_name="Final_NBFC_AI_Report.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ------------- Google lead-gen + persistent store tab -------------

with tab_leadgen:
    st.subheader("Generate leads from Google and save them")
    st.write("Search the public web for an NBFC's decision-makers and contact numbers. "
             "Every new lead is saved to the database **and** Excel. If the same lead "
             "shows up again on a later trigger, it is updated — never duplicated.")

    store = get_lead_store()

    c1, c2 = st.columns([3, 1])
    company = c1.text_input("NBFC name", placeholder="e.g. Tata Capital", key="leadgen_company")
    trigger_options = [""] + list(engine.TRIGGERS.keys())
    trigger = c2.selectbox("Trigger that fired", trigger_options,
                           format_func=_trigger_caption, key="leadgen_trigger")

    if st.button("Generate & save lead", type="primary") and company.strip():
        if not or_ok:
            st.error("Web search needs a valid LLM key (GROQ_API_KEY / LLM_API_KEY) in `.env`.")
        else:
            with st.spinner("Searching the public web…"):
                res = lead_store.generate_and_store(company.strip(), settings, store, trigger)
            if res.get("_error"):
                st.warning(res["_error"])
            else:
                a, b, c = st.columns(3)
                a.metric("Leads found", len(res.get("leads", [])))
                b.metric("New (inserted)", res.get("inserted", 0))
                c.metric("Repeat (updated)", res.get("updated", 0))
                if res.get("leads"):
                    st.dataframe(pd.DataFrame(res["leads"]), use_container_width=True, hide_index=True)
                else:
                    st.info("No publicly verified leads found for that name.")
                if res.get("sources"):
                    st.caption("Sources: " + ", ".join(str(s) for s in res["sources"]))

    st.divider()
    st.subheader("Saved lead book (de-duplicated)")
    book = store.to_dataframe()
    st.caption(f"{len(book)} unique leads stored in the database.")
    st.dataframe(book, use_container_width=True, hide_index=True)

    if not book.empty:
        path = store.export_excel()
        with open(path, "rb") as fh:
            st.download_button("⬇️ Download lead book (Excel)", data=fh.read(),
                               file_name="Leads_Master.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")