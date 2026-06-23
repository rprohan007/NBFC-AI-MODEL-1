# NBFC Opportunity Intelligence — Command Reference

All commands run from the project folder with the virtual environment active:

```bash
source .venv/bin/activate
```

Keys live in `.env`: `GROQ_API_KEY`, `SERPER_API_KEY`, `PDL_API_KEY`,
`EMAIL_SENDER`, `EMAIL_PASSWORD`, `EMAIL_TO`.

---

## 1. Daily Lead Agent — `daily_lead_agent.py` (main, Serper + PDL enriched)

| Goal | Command |
|------|---------|
| Run once now — auto-pick companies, build 5-lead Excel, email it | `python daily_lead_agent.py --run` |
| Scheduled daily run at a fixed time (stays running) | `python daily_lead_agent.py --at 06:00 --loop` |
| Look up one person → update Excel | `python daily_lead_agent.py --person "Yagnesh Parikh" --company "PL Capital"` |
| Look up one person AND email the result | `python daily_lead_agent.py --person "Yagnesh Parikh" --company "PL Capital" --email` |

**Extra flags (optional):**
- `--count 10` — number of leads in the daily run (default 5)
- `--to someone@email.com` — override the recipient
- `--input "file.xlsx"` — use a different NBFC list
- `--at HH:MM` — set the scheduled time (24-hour), used with `--loop`

**Notes**
- `--run` emails automatically. `--person` only emails if you add `--email`.
- Person lookup = Serper (finds + confirms the right person) → PDL (verified
  title / email / LinkedIn). On a free PDL plan, mobile/phone may be locked.
- Always pass `--company` for common names, or results mix up different people.

---

## 2. Lead Store — `lead_store.py` (older Groq-only web search)

| Goal | Command |
|------|---------|
| Generate + save leads for one company | `python lead_store.py --company "Tata Capital" --trigger T2` |
| Batch-generate for every NBFC in a file | `python lead_store.py --batch "Non-Banking Financial Companies (NBFCs).xlsx"` |
| Export the saved lead book to Excel | `python lead_store.py --export Leads_Master.xlsx` |
| List stored leads in the terminal | `python lead_store.py --list` |

**Batch extra flags:** `--limit N`, `--delay 25` (seconds between calls),
`--skip-existing` (resume after a quota reset), `--all` (re-research rows that
already have a phone).

---

## 3. Core Engine — `nbfc_ai_production.py` (scoring + report)

| Goal | Command |
|------|---------|
| Full batch scoring report | `python nbfc_ai_production.py --input "Non-Banking Financial Companies (NBFCs).xlsx" --output "Final_NBFC_AI_Report.xlsx"` |
| Search one person/company (local data + web) | `python nbfc_ai_production.py --search "Tata Capital"` |
| Search local only (no web) | `python nbfc_ai_production.py --search "Bajaj Finance" --input "Non-Banking Financial Companies (NBFCs).xlsx" --no-web` |

**Extra flags:** `--limit N`, `--no-ai-insight`, `--no-airtable`, `--no-n8n`.

---

## 4. Dashboard — `nbfc_app.py`

```bash
streamlit run nbfc_app.py
```

Opens the Streamlit UI (search tab, batch tab, Google lead-gen tab).

---

## Quick reference — which tool for what

- **Best contact quality (verified email/LinkedIn):** `daily_lead_agent.py`
  (Serper + PDL). Only this tool uses the enrichment pipeline.
- **Bulk leads / report from the NBFC list:** `nbfc_ai_production.py` or
  `daily_lead_agent.py --run`.
- **Just export what's already saved:** `lead_store.py --export`.

## Scheduling at a fixed time

- **Demo / always-on terminal:** `--loop` (set `--at` a couple minutes ahead).
- **Mac awake at 6 AM:** cron — `0 6 * * * cd /path && /path/.venv/bin/python daily_lead_agent.py --run >> agent.log 2>&1`
- **Mac asleep at 6 AM:** use `launchd` (catches up on wake) — ask to set this up.
- **Production:** run on an always-on server (GitHub Actions schedule / cloud VM).
