"""
NBFC Daily Lead Agent — one combined agent.

What it does on every run (no manual search needed):
  1. Reads the NBFC list and ranks companies by the KPMG opportunity score.
  2. Auto-picks the least-covered, highest-value companies and, for each, runs the
     web lead-gen + dedup store (the old "Batch" and "Google lead gen + store" tabs
     merged into one). Each lead comes back with a contact NUMBER and EMAIL.
  3. Stores every lead in the SQLite book (de-duplicated) AND the master Excel.
  4. Builds a clean Excel of the 5 best fresh leads and emails it to the recipient.

Schedule it once a day (e.g. 6 AM):
  - One-shot (use with cron):      python daily_lead_agent.py --run
  - Self-scheduling loop (no cron): python daily_lead_agent.py --at 06:00 --loop

Cron line (runs 6 AM daily):
  0 6 * * * cd /path/to/project && /path/to/.venv/bin/python daily_lead_agent.py --run

Email setup — put these in your .env (Gmail needs an App Password, not your normal one):
  EMAIL_SENDER=you@gmail.com
  EMAIL_PASSWORD=your_16_char_app_password
  EMAIL_TO=agamuppal15@gmail.com          # default recipient if omitted
  SMTP_HOST=smtp.gmail.com                 # default
  SMTP_PORT=587                            # default

Person lookup (`--person "Name"`) uses Serper for real Google results when
SERPER_API_KEY is set in .env (recommended — far better than the LLM's built-in
search). Without it, it falls back to the Groq online model.
  SERPER_API_KEY=your_serper_key

For the most reliable email/phone, also set a People Data Labs key — the agent
enriches the person Serper finds with PDL's verified contact record (PDL's free
tier allows API calls):
  PDL_API_KEY=your_pdl_key
"""

from __future__ import annotations

import argparse
import os
import re
import smtplib
import ssl
import time
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Optional

import pandas as pd

import nbfc_ai_production as engine
import lead_store

# ---- defaults ----
DEFAULT_RECIPIENT = "agamuppal15@gmail.com"
DEFAULT_INPUT = "Non-Banking Financial Companies (NBFCs).xlsx"
LEADS_PER_DAY = 5
MAX_COMPANIES_PER_RUN = 12         # safety cap on web calls per run
MINED_AT = 4                       # a company with >= this many stored leads is "done" for now
CALL_DELAY_SECONDS = 20.0          # spacing to respect Groq free-tier limits


# -----------------------------------------------------------------
# 1. Pick which companies to work on today (model-driven, no search)
# -----------------------------------------------------------------

def rank_companies(input_path: Path, store: lead_store.LeadStore) -> list[str]:
    """Order companies by opportunity score (biggest/highest-value first).

    Big NBFCs have real public IR / grievance pages with named contacts, so we
    target them first. Companies already well-covered in the store (>= MINED_AT
    leads) drop to the back, so the agent rotates through the substantial NBFCs
    over successive days instead of re-mining one.
    """
    df = pd.read_excel(input_path)
    book = store.to_dataframe()
    counts: dict[str, int] = {}
    if not book.empty:
        for c in book["Company"]:
            counts[engine.normalize_company_key(c)] = counts.get(engine.normalize_company_key(c), 0) + 1

    scored: list[tuple[int, int, str]] = []
    for row in df.to_dict("records"):
        name = str(engine.first_present(row, "company_name", "")).strip()
        if not name:
            continue
        analysis = engine.analyze_company(row, openrouter=None, use_ai_insight=False)
        score = int(analysis["company"]["Opportunity Score"])
        covered = counts.get(engine.normalize_company_key(name), 0)
        already_mined = 1 if covered >= MINED_AT else 0
        # sort key: not-yet-mined first, then highest score, then least covered
        scored.append((already_mined, -score, covered, name))

    scored.sort()
    return [t[-1] for t in scored]


# -----------------------------------------------------------------
# 2. Generate leads (web + contacts) and store them, deduped
# -----------------------------------------------------------------

def collect_leads(input_path: Path, settings: engine.Settings, store: lead_store.LeadStore,
                  want: int = LEADS_PER_DAY) -> list[dict[str, Any]]:
    """Walk ranked companies, generate leads with contacts, until we have `want`."""
    fresh: list[dict[str, Any]] = []
    seen_keys: set[str] = set()
    companies = rank_companies(input_path, store)

    for i, company in enumerate(companies[:MAX_COMPANIES_PER_RUN]):
        if len(fresh) >= want:
            break
        print(f"  → researching {company} …")
        res = lead_store.generate_and_store(company, settings, store, trigger_code="")
        if res.get("_error"):
            print(f"    ! {res['_error']}")
        for lead in res.get("leads", []):
            name = (lead.get("name") or "").strip()
            email = (lead.get("email") or "").strip()
            phone = (lead.get("phone") or "").strip()
            # Quality bar: must be a named person with at least one contact.
            # Drops bare switchboard rows (no name) and name-only rows (no contact).
            if not name or not (email or phone):
                continue
            key = f"{engine.normalize_company_key(company)}|{email}|{phone}"
            if key in seen_keys:
                continue
            seen_keys.add(key)
            fresh.append({
                "Company": company,
                "Name": name,
                "Designation": lead.get("designation", ""),
                "Buyer Persona": engine.classify_persona(lead.get("designation", "")),
                "Email": email,
                "Phone": phone,
                "Source URL": lead.get("source_url", ""),
                "Confidence": lead.get("confidence", 0),
            })
        if i < len(companies) - 1 and len(fresh) < want:
            time.sleep(CALL_DELAY_SECONDS)

    return fresh


def rank_lead_quality(lead: dict[str, Any]) -> tuple:
    """Best leads first: both contacts > one contact, then by confidence."""
    has_both = bool(lead.get("Email")) and bool(lead.get("Phone"))
    has_one = bool(lead.get("Email")) or bool(lead.get("Phone"))
    return (has_both, has_one, int(lead.get("Confidence") or 0))


def top_five_from_store(store: lead_store.LeadStore, want: int) -> list[dict[str, Any]]:
    """Fallback / top-up: best leads already in the book (newest, with contacts)."""
    book = store.to_dataframe()
    if book.empty:
        return []
    rows = book.to_dict("records")
    rows.sort(key=lambda r: rank_lead_quality({
        "Email": r.get("Email"), "Phone": r.get("Phone"), "Confidence": r.get("Confidence")
    }), reverse=True)
    out = []
    for r in rows[: want * 4]:
        name = str(r.get("Name") or "").strip()
        email = str(r.get("Email") or "").strip()
        phone = str(r.get("Phone") or "").strip()
        if not name or not (email or phone):
            continue
        out.append({
            "Company": r.get("Company", ""), "Name": name,
            "Designation": r.get("Designation", ""), "Buyer Persona": r.get("Buyer Persona", ""),
            "Email": email, "Phone": phone,
            "Source URL": r.get("Source URL", ""), "Confidence": r.get("Confidence", 0),
        })
    return out


# -----------------------------------------------------------------
# 3. Build the 5-lead Excel
# -----------------------------------------------------------------

def build_daily_excel(leads: list[dict[str, Any]], path: Path) -> Path:
    cols = ["Company", "Name", "Designation", "Buyer Persona", "Email", "Phone",
            "Source URL", "Confidence"]
    df = pd.DataFrame(leads, columns=cols)
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Daily Leads", index=False)
        ws = writer.sheets["Daily Leads"]
        ws.freeze_panes = "A2"
        for cells in ws.columns:
            width = max((len(str(c.value or "")) for c in cells[:50]), default=10)
            ws.column_dimensions[cells[0].column_letter].width = min(width + 2, 55)
    return path


# -----------------------------------------------------------------
# 4. Email it
# -----------------------------------------------------------------

def send_email(attachment: Path, recipient: str, count: int) -> bool:
    sender = os.getenv("EMAIL_SENDER", "").strip()
    password = os.getenv("EMAIL_PASSWORD", "").strip()
    host = os.getenv("SMTP_HOST", "smtp.gmail.com").strip()
    port = int(os.getenv("SMTP_PORT", "587"))

    if not sender or not password:
        print("  ! EMAIL_SENDER / EMAIL_PASSWORD not set in .env — skipping send.")
        print(f"    The Excel is saved at: {attachment}")
        return False

    today = datetime.now().strftime("%d %b %Y")
    msg = EmailMessage()
    msg["Subject"] = f"NBFC Daily Leads — {count} leads ({today})"
    msg["From"] = sender
    msg["To"] = recipient
    msg.set_content(
        f"Hi,\n\nAttached are today's {count} NBFC leads with contact email and phone, "
        f"generated automatically by the NBFC Opportunity Intelligence agent.\n\n"
        f"— Automated daily run ({today})"
    )
    with open(attachment, "rb") as fh:
        msg.add_attachment(
            fh.read(), maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment.name,
        )

    # On macOS / python.org builds the system CA store is often missing, which
    # breaks STARTTLS with CERTIFICATE_VERIFY_FAILED. Prefer certifi's bundle
    # (ships with `requests`, already a dependency) so TLS works everywhere.
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        ctx = ssl.create_default_context()
    with smtplib.SMTP(host, port) as server:
        server.starttls(context=ctx)
        server.login(sender, password)
        server.send_message(msg)
    print(f"  ✓ Emailed {count} leads to {recipient}")
    return True


# -----------------------------------------------------------------
# Person lookup — search a named person and update the Excel
# -----------------------------------------------------------------

def _is_placeholder_url(url: str) -> bool:
    """Catch obviously fake / templated URLs the model sometimes invents."""
    u = (url or "").strip().lower()
    if not u:
        return True
    if "12345678" in u or "example.com" in u or "xxxx" in u:
        return True
    if re.search(r"-\d{7,}/?$", u):          # /in/name-123456789  -> placeholder id
        return True
    if re.search(r"/in/(name|person|user|profile)\b", u):
        return True
    return False


def _flatten_contacts(web: dict[str, Any]) -> tuple[str, str, str]:
    """Pull first email / phone / linkedin out of the research result.

    Drops any LinkedIn URL that looks like a fabricated placeholder, so we never
    show a made-up link.
    """
    email = phone = linkedin = ""
    for c in web.get("public_contacts") or []:
        t = (c.get("type") or "").lower()
        v = (c.get("value") or "").strip()
        if not v:
            continue
        if t == "email" and not email:
            email = v
        elif t == "phone" and not phone:
            phone = v
        elif t == "linkedin" and not linkedin and not _is_placeholder_url(v):
            linkedin = v
    return email, phone, linkedin


def append_person_excel(row: dict[str, Any], path: Path) -> Path:
    """Append one person's row to the Excel (creating the file if needed)."""
    cols = ["Company", "Name", "Designation", "Buyer Persona", "Email", "Phone",
            "Contact Level", "LinkedIn", "Summary", "Source URL", "Confidence"]
    new = pd.DataFrame([{c: row.get(c, "") for c in cols}])
    if path.exists():
        try:
            old = pd.read_excel(path)
        except Exception:
            old = pd.DataFrame()
        df = pd.concat([old, new], ignore_index=True)
    else:
        df = new
    df = df.reindex(columns=[c for c in cols if c in df.columns] +
                            [c for c in df.columns if c not in cols])
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Leads", index=False)
        ws = writer.sheets["Leads"]
        ws.freeze_panes = "A2"
        for cells in ws.columns:
            width = max((len(str(c.value or "")) for c in cells[:80]), default=10)
            ws.column_dimensions[cells[0].column_letter].width = min(width + 2, 55)
    return path


def _linkedin_from_sources(web: dict[str, Any]) -> str:
    """Recover a real public LinkedIn profile from the sources list, if present."""
    for s in (web.get("sources") or []):
        u = (s or "").lower()
        if "linkedin.com/in/" in u and not _is_placeholder_url(s):
            return s
    return ""


def _company_public_contacts(client: "engine.LLMClient", company: str) -> tuple[str, str]:
    """Look up a company's PUBLISHED corporate email + phone (not personal)."""
    try:
        res = client.research_entity(
            f"{company} — registered/head office official PUBLIC contact email address "
            f"and main phone number as published on the company website."
        )
    except Exception:
        return "", ""
    if res.get("_error"):
        return "", ""
    email, phone, _ = _flatten_contacts(res)
    return email, phone


_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
_FREE_MAIL = {"gmail.com", "yahoo.com", "yahoo.co.in", "outlook.com", "hotmail.com",
              "rediffmail.com", "ymail.com", "icloud.com", "proton.me", "protonmail.com",
              "live.com", "aol.com"}


def _is_free_mail(email: str) -> bool:
    return email.split("@")[-1].lower() in _FREE_MAIL if "@" in email else False


def serper_search(query: str, api_key: str, num: int = 8) -> dict[str, Any]:
    """One Google search via Serper.dev. Returns the raw JSON."""
    import requests
    r = requests.post(
        "https://google.serper.dev/search",
        headers={"X-API-KEY": api_key, "Content-Type": "application/json"},
        json={"q": query, "num": num, "gl": "in"},
        timeout=20,
    )
    r.raise_for_status()
    return r.json()


def _looks_personal_email(email: str, name: str) -> bool:
    """True if the email local-part looks tied to the person (not a generic inbox)."""
    if not email:
        return False
    local = email.split("@")[0].lower()
    if local in {"info", "contact", "support", "care", "grievance", "compliance",
                 "investor", "investors", "cs", "secretarial", "helpdesk", "sales"}:
        return False
    return any(tok and tok.lower() in local for tok in re.split(r"\s+", name) if len(tok) > 2)


def serper_person_research(name: str, settings: engine.Settings, api_key: str,
                           company: str = "") -> dict[str, Any]:
    """Real Google search (Serper) + LLM extraction. Current, sourced, no fabrication."""
    who = f"{name} {company}".strip()
    queries = [who, f"{name} {company} LinkedIn".strip(),
               f"{name} {company} email contact".strip(), f"{name} designation {company}".strip()]
    organic: list[dict[str, Any]] = []
    links: list[str] = []
    knowledge: dict[str, Any] = {}
    for q in queries:
        try:
            data = serper_search(q, api_key)
        except Exception as exc:
            print(f"    ! Serper query failed ({q}): {exc}")
            continue
        if not knowledge and data.get("knowledgeGraph"):
            knowledge = data["knowledgeGraph"]
        for o in data.get("organic", []):
            organic.append({"title": o.get("title", ""), "link": o.get("link", ""),
                            "snippet": o.get("snippet", "")})
            links.append(o.get("link", ""))

    if not organic and not knowledge:
        return {"_error": "Serper returned no results."}

    # LinkedIn straight from real result links (most reliable signal).
    linkedin = ""
    for l in links:
        if "linkedin.com/in/" in (l or "").lower() and not _is_placeholder_url(l):
            linkedin = l.split("?")[0]
            break

    # Candidate emails from the real snippets.
    blob = " ".join(o["snippet"] for o in organic) + " " + " ".join(
        str(v) for v in knowledge.values())
    emails = list(dict.fromkeys(_EMAIL_RE.findall(blob)))

    # Let the LLM read the REAL results and extract a clean, grounded record.
    context = "\n".join(f"- {o['title']}: {o['snippet']} [{o['link']}]" for o in organic[:14])
    if knowledge:
        context = f"Knowledge panel: {knowledge}\n" + context
    sys = ("You extract verified contact intelligence ONLY from the supplied Google "
           "search results. Never invent or guess any email, phone, role or company — "
           "if a field is not present in the results, return an empty string. "
           "Return only valid JSON.")
    prompt = f"""From these real Google search results for "{name}", return exactly this JSON:
{{
  "name": "full name",
  "company": "current/most recent employer",
  "designation": "current title",
  "email": "a business email that literally appears in the results, else \\"\\"",
  "phone": "a phone number that literally appears in the results, else \\"\\"",
  "summary": "2-3 sentence factual summary",
  "confidence": 0
}}

Candidate emails found in results: {emails or "none"}

Results:
{context}
""".strip()

    client = engine.LLMClient(settings)
    out = client._chat(sys, prompt, online=False, json_mode=True)
    if out.get("_error"):
        # Even if the LLM step fails, return what raw search already gave us.
        out = {}
    email = (out.get("email") or "").strip()
    phone = (out.get("phone") or "").strip()
    # Trust a regex email from the snippets if the model left it blank —
    # but prefer a corporate domain over a generic gmail/yahoo mailbox.
    if not email and emails:
        nonfree = [e for e in emails if not _is_free_mail(e)]
        email = (nonfree or emails)[0]

    return {
        "name": out.get("name") or name,
        "company": (out.get("company") or knowledge.get("title", "")).strip(),
        "designation": (out.get("designation") or knowledge.get("type", "")).strip(),
        "email": email,
        "phone": phone,
        "linkedin": linkedin,
        "summary": out.get("summary", ""),
        "sources": [o["link"] for o in organic[:5] if o["link"]],
        "confidence": int(out.get("confidence") or (70 if (email or phone or linkedin) else 30)),
    }


def pdl_enrich(name: str, company: str, api_key: str, linkedin_url: str = "") -> dict[str, Any]:
    """Enrich a person via People Data Labs Person Enrichment API.

    Returns work/personal email, phone, title, company and LinkedIn. PDL's free
    tier permits API calls, so this works without a paid upgrade (subject to the
    monthly free-credit limit).
    """
    import requests
    params: dict[str, Any] = {"min_likelihood": 4, "titlecase": True}
    # PDL needs a strong identifier combination. Profile (LinkedIn) is the best;
    # otherwise first+last name plus company.
    parts = [p for p in re.split(r"\s+", name.strip()) if p]
    if parts:
        params["first_name"] = parts[0]
        if len(parts) > 1:
            params["last_name"] = parts[-1]
    params["name"] = name
    if company:
        params["company"] = company
    if linkedin_url:
        # PDL wants the bare profile path, no scheme.
        params["profile"] = re.sub(r"^https?://", "", linkedin_url).split("?")[0]
    headers = {"X-Api-Key": api_key, "Content-Type": "application/json"}
    try:
        r = requests.get("https://api.peopledatalabs.com/v5/person/enrich",
                         headers=headers, params=params, timeout=25)
    except Exception as exc:
        return {"_error": f"request failed: {exc}"}
    if r.status_code == 404:
        return {"_match": False}            # no confident match — not an error
    if r.status_code != 200:
        return {"_error": f"{r.status_code}: {r.text[:160]}"}

    body = r.json()
    data = body.get("data") or {}

    def _s(v: Any) -> str:
        """Safe string: PDL may return bool flags (locked fields) or None."""
        return v.strip() if isinstance(v, str) else ""

    email = _s(data.get("work_email"))
    if not email:
        emails = data.get("emails")
        if isinstance(emails, list):
            for e in emails:
                addr = _s(e.get("address")) if isinstance(e, dict) else _s(e)
                if addr:
                    email = addr
                    break
    if not email:
        pers = data.get("personal_emails")
        if isinstance(pers, list):
            for e in pers:
                if _s(e):
                    email = _s(e)
                    break

    phone = _s(data.get("mobile_phone"))
    if not phone:
        phones = data.get("phone_numbers")
        if isinstance(phones, list):
            for p in phones:
                if _s(p):
                    phone = _s(p)
                    break

    linkedin = _s(data.get("linkedin_url")) or linkedin_url
    if linkedin and not linkedin.startswith("http"):
        linkedin = "https://" + linkedin

    locked = (data.get("work_email") is True or data.get("mobile_phone") is True)

    return {
        "name": _s(data.get("full_name")) or name,
        "company": _s(data.get("job_company_name")),
        "designation": _s(data.get("job_title")),
        "email": email,
        "phone": phone,
        "linkedin": linkedin,
        "likelihood": body.get("likelihood"),
        "locked": locked,
    }


def lookup_person(name: str, recipient: str, do_email: bool = False, company: str = "") -> None:
    """Search the public web for a named person, save and write to Excel."""
    print(f"[{datetime.now():%Y-%m-%d %H:%M}] Person lookup: {name}"
          + (f" @ {company}" if company else ""))
    settings = engine.Settings.from_env()
    if not settings.llm_api_key:
        print("  ! No LLM key (GROQ_API_KEY) — web search unavailable.")
        return

    client = engine.LLMClient(settings)
    serper_key = os.getenv("SERPER_API_KEY", "").strip()

    if serper_key:
        info = serper_person_research(name, settings, serper_key, company)
        if info.get("_error"):
            print(f"  ! {info['_error']}")
            return
        email = info["email"]
        phone = info["phone"]
        linkedin = info["linkedin"]
        company = company or info["company"]
        web = info
        has_personal = _looks_personal_email(email, name)
    else:
        query = (f"{name} {company} — find this person's CURRENT / most recent (2025-2026) "
                 f"employer and job title from the latest news, plus a verified public "
                 f"LinkedIn URL. Do not use an outdated role.")
        web = client.research_entity(query)
        if web.get("_error"):
            print(f"  ! {web['_error']}")
            return
        if not web.get("name") and web.get("raw_response"):
            print("  ! Could not parse details. Raw reply:\n" + web["raw_response"][:600])
            return
        email, phone, linkedin = _flatten_contacts(web)
        company = company or (web.get("company") or "").strip()
        if not linkedin:
            linkedin = _linkedin_from_sources(web)
        has_personal = bool(email or phone)

    resolved_name = web.get("name") or name
    designation = web.get("designation", "")

    # ---- People Data Labs enrichment (higher-quality contact data) ----
    pdl_key = os.getenv("PDL_API_KEY", "").strip()
    enriched_by_pdl = False
    if pdl_key:
        ap = pdl_enrich(resolved_name, company, pdl_key, linkedin)
        if ap.get("_error"):
            print(f"    ! PDL: {ap['_error']}")
        elif ap.get("_match") is False:
            print("    · PDL: no confident match (try adding the company)")
        else:
            if ap.get("email"):
                email = ap["email"]
            if ap.get("phone"):
                phone = ap["phone"]
            if ap.get("linkedin"):
                linkedin = ap["linkedin"]
            if ap.get("company") and not company:
                company = ap["company"]
            if ap.get("designation"):
                designation = ap["designation"]
            if (ap.get("email") and not _is_free_mail(ap["email"])) or ap.get("phone"):
                has_personal = True
            enriched_by_pdl = bool(ap.get("email") or ap.get("phone"))
            if ap.get("locked") and not (ap.get("email") and ap.get("phone")):
                print("    · PDL matched the person but email/phone are locked on "
                      "this plan (upgrade to reveal). Title/LinkedIn still applied.")

    # If neither a personal nor any contact was found, fall back to the company's
    # PUBLISHED corporate contacts — clearly labelled, never presented as personal.
    if (not email or not phone) and company:
        c_email, c_phone = _company_public_contacts(client, company)
        if not email and c_email:
            email = c_email
        if not phone and c_phone:
            phone = c_phone

    if enriched_by_pdl and (email or phone):
        contact_level = "Verified (PDL)"
    elif email and _is_free_mail(email):
        contact_level = "Unverified (public mailbox — confirm identity)"
    elif has_personal:
        contact_level = "Personal (verified)"
    elif email or phone:
        contact_level = "Company-level (public)"
    else:
        contact_level = "Not found"

    # Common-name guard: if we couldn't pin a company, the results may be mixing
    # several people — flag it instead of presenting a confident lead.
    if not company:
        contact_level += "  ⚠ identity unconfirmed — add a company to the query"

    sources = [s for s in (web.get("sources") or []) if not _is_placeholder_url(s)]
    row = {
        "Company": company or "(unknown)",
        "Name": resolved_name,
        "Designation": designation,
        "Buyer Persona": engine.classify_persona(designation),
        "Email": email,
        "Phone": phone,
        "Contact Level": contact_level,
        "LinkedIn": linkedin,
        "Summary": web.get("summary", ""),
        "Source URL": sources[0] if sources else "",
        "Confidence": web.get("confidence", 0),
    }

    # Save to the de-duplicated store too.
    store = lead_store.LeadStore()
    store.upsert(company or row["Name"], {
        "name": row["Name"], "designation": row["Designation"],
        "email": email, "phone": phone, "source": "person_lookup",
        "source_url": row["Source URL"], "confidence": row["Confidence"],
    })
    store.export_excel()
    store.close()

    out = append_person_excel(row, Path("Daily_NBFC_Leads.xlsx"))
    print(f"  ✓ {row['Name']} — {row['Designation']} @ {row['Company']}")
    print(f"    Email: {email or '(not found)'} | Phone: {phone or '(not found)'}")
    print(f"    Contact level: {contact_level} | LinkedIn: {linkedin or '(not found)'}")
    print(f"  ✓ Updated {out}")
    if do_email:
        send_email(out, recipient, 1)


# -----------------------------------------------------------------
# Orchestration
# -----------------------------------------------------------------

def run_once(input_path: Path, recipient: str, want: int = LEADS_PER_DAY) -> None:
    print(f"[{datetime.now():%Y-%m-%d %H:%M}] NBFC daily lead run started")
    settings = engine.Settings.from_env()
    store = lead_store.LeadStore()

    leads: list[dict[str, Any]] = []
    if settings.llm_api_key:
        leads = collect_leads(input_path, settings, store, want)
    else:
        print("  ! No LLM key — falling back to best leads already in the store.")

    # Top up from the stored book if web gen returned fewer than `want`.
    if len(leads) < want:
        have = {(l["Company"], l["Email"], l["Phone"]) for l in leads}
        for r in top_five_from_store(store, want):
            if len(leads) >= want:
                break
            if (r["Company"], r["Email"], r["Phone"]) not in have:
                leads.append(r)

    leads.sort(key=rank_lead_quality, reverse=True)
    leads = leads[:want]

    store.export_excel()  # keep the master book current
    out = build_daily_excel(leads, Path("Daily_NBFC_Leads.xlsx"))
    print(f"  ✓ Wrote {len(leads)} leads to {out}")
    send_email(out, recipient, len(leads))
    store.close()
    print("Done.\n")


def seconds_until(hhmm: str) -> float:
    hour, minute = (int(x) for x in hhmm.split(":"))
    now = datetime.now()
    nxt = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
    if nxt <= now:
        nxt += timedelta(days=1)
    return (nxt - now).total_seconds()


def main() -> None:
    p = argparse.ArgumentParser(description="NBFC daily lead agent (generate 5 leads + email)")
    p.add_argument("--run", action="store_true", help="Run once now (use this from cron)")
    p.add_argument("--loop", action="store_true", help="Stay running and fire daily at --at")
    p.add_argument("--at", default="06:00", help="Daily run time HH:MM (default 06:00)")
    p.add_argument("--input", default=DEFAULT_INPUT, help="NBFC Excel path")
    p.add_argument("--to", default=os.getenv("EMAIL_TO", DEFAULT_RECIPIENT), help="Recipient email")
    p.add_argument("--count", type=int, default=LEADS_PER_DAY, help="How many leads (default 5)")
    p.add_argument("--person", default="", help="Search a named person and update the Excel")
    p.add_argument("--company", default="", help="Person's company (improves match accuracy)")
    p.add_argument("--email", action="store_true", help="With --person, also email the result")
    args = p.parse_args()

    input_path = Path(args.input)

    if args.person.strip():
        lookup_person(args.person.strip(), args.to, do_email=args.email,
                      company=args.company.strip())
    elif args.loop:
        print(f"Scheduler armed — will run every day at {args.at}. Ctrl-C to stop.")
        while True:
            wait = seconds_until(args.at)
            print(f"Next run in {wait/3600:.1f} h …")
            time.sleep(wait)
            try:
                run_once(input_path, args.to, args.count)
            except Exception as exc:  # never let one bad day kill the loop
                print(f"  ! run failed: {exc}")
    else:
        run_once(input_path, args.to, args.count)


if __name__ == "__main__":
    main()