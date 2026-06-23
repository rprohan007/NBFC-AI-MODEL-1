# NBFC AI Opportunity Intelligence — Runbook

A LinkedIn/web-based NBFC opportunity qualification platform implementing the
KPMG India BFSI Opportunity Intelligence Framework.

## What it does

- **Trigger taxonomy T1–T8** (PDF §9) detected from segment, RBI layer and web signals.
- **Proxy-based opportunity score** with the PDF §10 weights
  (Trigger Intent 30% · Tech Stack Friction 25% · Regulatory Pressure 25% · Persona Accessibility 20%).
- **Classification** thresholds: 85+ Immediate · 75–84 Emerging · 60–74 Watchlist · <60 Low Priority,
  with the guardrail that no-trigger accounts can never be "Immediate".
- **Indicative deal band** per trigger (PDF §11) and **KPMG capability mapping** (PDF §6).
- **Real contact leads** (name, email, phone) extracted from the company-provided Excel
  (`Email ID`, `Contact Info`), plus trigger-aligned target roles when no named contact exists.
- **Sales search agent**: look up any person/company. If not in your data, it researches
  the public web live (OpenRouter `:online` model) and returns sourced public business contacts.
- **Streamlit dashboard** with a search bar, batch run, and Excel export.
- Optional Airtable upsert and n8n webhook handoff.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env
```

Add a **valid** `OPENROUTER_API_KEY` to `.env` (real keys are ~73 chars,
`sk-or-v1-...`). A short/placeholder key returns `401 Unauthorized` and disables
AI insight + live web search — local scoring and real-contact extraction still work.

## Run the dashboard (search bar + batch)

```bash
streamlit run nbfc_app.py
```

- **Search tab** — type a company or person. In your data → full T1–T8 analysis;
  not in your data → live web research builds the lead automatically.
- **Batch tab** — upload/score the whole list and download the Excel report.

## Run the batch from the CLI

```bash
python nbfc_ai_production.py \
  --input "Non-Banking Financial Companies (NBFCs).xlsx" \
  --output "Final_NBFC_AI_Report.xlsx"
```

Flags: `--limit N`, `--no-ai-insight`, `--no-airtable`, `--no-n8n`.

## Search a single entity from the CLI

```bash
# local data + live web fallback
python nbfc_ai_production.py --search "Tata Capital" \
  --input "Non-Banking Financial Companies (NBFCs).xlsx"

# local only (no web)
python nbfc_ai_production.py --search "Bajaj Finance" \
  --input "Non-Banking Financial Companies (NBFCs).xlsx" --no-web
```

## Input columns (flexible aliases)

Company Name / NBFC Name · NBFC Segment / Classification · AUM / AUM (InCr) ·
Headquarters / Regional Office · Layer (RBI) · Website · Employee Count ·
**Email ID** (real corporate emails) · **Contact Info** (real phone numbers).

## Output (Final_NBFC_AI_Report.xlsx)

- **Company Intelligence** — score, score breakdown, classification, tier, primary trigger,
  all detected triggers, signals, pain point, KPMG offering, deal band, reason, next action, leads.
- **Stakeholder Leads** — name, designation, persona, email, phone, relevance/accessibility
  scores, lead source (verified vs target-role), and a trigger-specific outreach angle.
- **Summary** — counts and averages.

## Compliance note

Per the framework's compliance position, contacts come only from company-published
business data and publicly accessible professional information. Web-research contacts
include source URLs and should be verified before outreach; the agent is instructed
never to fabricate emails or phone numbers.
