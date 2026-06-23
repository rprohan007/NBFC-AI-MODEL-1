# -*- coding: utf-8 -*-
"""
google_search.py  --  Google Custom Search lead enrichment for NBFC pipeline.

How it works
------------
1. For each NBFC, fire a set of targeted Google queries via the Custom Search
   JSON API (e.g. "Tata Capital" CTO email, "Tata Capital" nodal officer phone).
2. Collect the top result URLs from each query.
3. Fetch each result page and extract emails + phone numbers using regex.
4. Ask the LLM to read the page snippet/content and identify the person's name
   and designation alongside each contact detail.
5. Dedup everything into the LeadStore (same SQLite + Excel as before).

Setup (one-time)
----------------
1. Go to https://programmablesearchengine.google.com/
   Create a new search engine -> "Search the entire web" -> Copy the CX id.
2. Go to https://console.cloud.google.com/ -> APIs -> Custom Search JSON API
   -> Enable -> Create a key.  Free: 100 queries/day; paid: $5 per 1,000.
3. Add to your .env:
       GOOGLE_CSE_KEY=AIza...
       GOOGLE_CSE_CX=a1b2c3d4e5f6...   (the cx= search-engine id)

CLI usage
---------
    # single company
    python google_search.py --company "Tata Capital"

    # full batch (only gaps -- companies not yet in the store)
    python google_search.py --batch "Non-Banking Financial Companies (NBFCs).xlsx" \
        --skip-existing --export Leads_Master.xlsx

    # debug: show raw search hits without writing to DB
    python google_search.py --company "Tata Capital" --debug
"""

from __future__ import annotations

import argparse
import json
import os
import re
import time
from pathlib import Path
from typing import Any, Optional

import requests
import pandas as pd

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

import nbfc_ai_production as engine
import lead_store as ls


# -----------------------------------------------------------------------
# Config
# -----------------------------------------------------------------------

GOOGLE_CSE_KEY  = os.getenv("GOOGLE_CSE_KEY", "")   # legacy
GOOGLE_CSE_CX   = os.getenv("GOOGLE_CSE_CX", "")    # legacy
SERPER_API_KEY  = os.getenv("SERPER_API_KEY", "")   # preferred

SERPER_ENDPOINT = "https://google.serper.dev/search"
CSE_ENDPOINT    = "https://www.googleapis.com/customsearch/v1"
FETCH_TIMEOUT   = 12   # seconds per page fetch
MAX_PAGES      = 4    # pages to fetch per query
MAX_QUERIES    = 4    # queries per company

# Regex patterns for contact extraction from raw HTML / page text
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+?91[\s\-]?)?(?:\d[\d\s\-]{7,}\d)")
# Filter out obviously fake/placeholder numbers
PLACEHOLDER_RE = re.compile(r"(X{3,}|0{6,}|1{6,}|9{6,})")


# -----------------------------------------------------------------------
# Query templates -- targeted for NBFC decision-makers
# -----------------------------------------------------------------------

def _queries_for(company: str) -> list[str]:
    """Return targeted Google queries for a given NBFC."""
    c = company.strip().rstrip(".")
    return [
        f'"{c}" "Chief Technology Officer" OR "CTO" OR "Chief Digital Officer" email phone',
        f'"{c}" "Chief Risk Officer" OR "Head of Risk" OR "Compliance" email phone contact',
        f'"{c}" "Managing Director" OR "CEO" OR "MD" contact email',
        f'"{c}" "nodal officer" OR "grievance" email phone site:{_guess_domain(c)}',
    ]


def _guess_domain(company: str) -> str:
    """Best-effort company domain guess for a site: scoped query."""
    slug = re.sub(r"[^a-z0-9]", "", company.lower()[:18])
    return f"{slug}.com"


# -----------------------------------------------------------------------
# Google Custom Search API
# -----------------------------------------------------------------------

def google_search(query: str, num: int = 5) -> list[dict[str, Any]]:
    """Search via Serper.dev (preferred) or Google CSE (legacy fallback).

    Returns [{title, link, snippet}, ...].
    Serper: 2,500 free queries on signup, no credit card. https://serper.dev
    """
    # --- Serper.dev (preferred) ---
    if SERPER_API_KEY:
        try:
            resp = requests.post(
                SERPER_ENDPOINT,
                headers={"X-API-KEY": SERPER_API_KEY, "Content-Type": "application/json"},
                json={"q": query, "num": min(num, 10), "gl": "in", "hl": "en"},
                timeout=15,
            )
            if resp.status_code == 429:
                print("  [serper] quota hit — pausing 30s")
                time.sleep(30)
                resp = requests.post(
                    SERPER_ENDPOINT,
                    headers={"X-API-KEY": SERPER_API_KEY, "Content-Type": "application/json"},
                    json={"q": query, "num": min(num, 10), "gl": "in", "hl": "en"},
                    timeout=15,
                )
            resp.raise_for_status()
            items = resp.json().get("organic") or []
            return [{"title": i.get("title", ""), "link": i.get("link", ""),
                     "snippet": i.get("snippet", "")} for i in items]
        except Exception as exc:
            print(f"  [serper] error: {exc}")
            return []

    # --- Google CSE (legacy fallback) ---
    if not GOOGLE_CSE_KEY or not GOOGLE_CSE_CX:
        return []
    try:
        resp = requests.get(CSE_ENDPOINT,
                            params={"key": GOOGLE_CSE_KEY, "cx": GOOGLE_CSE_CX,
                                    "q": query, "num": min(num, 10)},
                            timeout=15)
        if resp.status_code == 429:
            print("  [google-cse] quota hit — pausing 30s")
            time.sleep(30)
            resp = requests.get(CSE_ENDPOINT,
                                params={"key": GOOGLE_CSE_KEY, "cx": GOOGLE_CSE_CX,
                                        "q": query, "num": min(num, 10)},
                                timeout=15)
        resp.raise_for_status()
        items = resp.json().get("items") or []
        return [{"title": i.get("title", ""), "link": i.get("link", ""),
                 "snippet": i.get("snippet", "")} for i in items]
    except Exception as exc:
        print(f"  [google-cse] error: {exc}")
        return []


def _fetch_page_text(url: str) -> str:
    """Fetch a URL and return plain text (strip HTML tags). Returns '' on error."""
    try:
        headers = {"User-Agent": "Mozilla/5.0 (compatible; NBFCLeadBot/1.0)"}
        resp = requests.get(url, headers=headers, timeout=FETCH_TIMEOUT, allow_redirects=True)
        resp.raise_for_status()
        text = resp.text
        # Strip HTML tags
        text = re.sub(r"<[^>]+>", " ", text)
        # Collapse whitespace
        text = re.sub(r"\s{2,}", " ", text)
        return text[:8000]   # cap at 8k chars to keep LLM calls cheap
    except Exception:
        return ""


# -----------------------------------------------------------------------
# Contact extraction from a page
# -----------------------------------------------------------------------

def _extract_contacts_from_text(text: str) -> tuple[list[str], list[str]]:
    """Return (emails, phones) found in raw page text. Filters placeholders."""
    emails = list({m.strip().rstrip(".").lower()
                   for m in EMAIL_RE.findall(text)
                   if not re.search(r"@example|@test|@domain", m)})
    raw_phones: list[str] = []
    for m in PHONE_RE.findall(text):
        digits = re.sub(r"\D", "", m)
        if 7 <= len(digits) <= 12 and not PLACEHOLDER_RE.search(m):
            raw_phones.append(m.strip())
    phones = list(dict.fromkeys(raw_phones))  # dedup preserving order
    return emails, phones


def _ask_llm_for_person(snippet: str, url: str, company: str,
                         emails: list[str], phones: list[str],
                         settings: engine.Settings) -> list[dict[str, Any]]:
    """
    Given page text + extracted contacts, ask the LLM to identify
    name + designation for each contact. Falls back to a bare lead
    (no name) if LLM is unavailable or returns nothing useful.
    """
    if not (emails or phones):
        return []

    client = engine.LLMClient(settings)
    if not client.configured:
        # No LLM — return anonymous leads with contacts
        leads = []
        for e in emails[:3]:
            leads.append({"name": engine.name_from_email(e), "designation": "",
                          "email": e, "phone": "", "source_url": url, "confidence": 30})
        for p in phones[:3]:
            leads.append({"name": "", "designation": "", "email": "",
                          "phone": p, "source_url": url, "confidence": 25})
        return leads

    contact_block = (
        "Emails found: " + ", ".join(emails[:5]) + "\n" if emails else ""
    ) + (
        "Phones found: " + ", ".join(phones[:5]) if phones else ""
    )

    prompt = f"""
You are reading a web page about {company} to extract business contacts.

Page snippet (first 1500 chars):
{snippet[:1500]}

Source URL: {url}

{contact_block}

For each contact above, identify the person's name and job title/designation
from the page text. Only use names that actually appear near this contact in
the text. If you cannot match a contact to a named person, leave name blank.

Return ONLY valid JSON, no markdown:
{{
  "leads": [
    {{"name": "", "designation": "", "email": "", "phone": "", "confidence": 0}}
  ]
}}
""".strip()

    import dataclasses
    settings_hi = dataclasses.replace(settings, llm_max_tokens=800, llm_temperature=0.0)
    client2 = engine.LLMClient(settings_hi)
    result = client2._chat(
        "You are a JSON-only contact extraction assistant. Return valid JSON only.",
        prompt, online=False, json_mode=True
    )
    if result.get("_error") or not result.get("leads"):
        # Fallback: bare leads
        leads = []
        for e in emails[:3]:
            leads.append({"name": engine.name_from_email(e), "designation": "",
                          "email": e, "phone": "", "source_url": url, "confidence": 30})
        for p in phones[:3]:
            leads.append({"name": "", "designation": "Corporate contact",
                          "email": "", "phone": p, "source_url": url, "confidence": 25})
        return leads

    out = []
    for r in (result.get("leads") or []):
        if not isinstance(r, dict):
            continue
        email = (r.get("email") or "").strip()
        phone = (r.get("phone") or "").strip()
        if not (r.get("name") or email or phone):
            continue
        out.append({
            "name": (r.get("name") or "").strip(),
            "designation": (r.get("designation") or "").strip(),
            "email": email,
            "phone": phone,
            "source_url": url,
            "confidence": int(engine.to_float(r.get("confidence")) or 35),
        })
    return out


# -----------------------------------------------------------------------
# Main public function: Google search leads for one company
# -----------------------------------------------------------------------

def google_leads_for(company: str, settings: engine.Settings,
                     trigger_code: str = "",
                     debug: bool = False) -> dict[str, Any]:
    """
    Run Google Custom Search for an NBFC, fetch result pages, extract and
    attribute contacts. Returns the same shape as generate_web_leads().
    """
    if not SERPER_API_KEY and (not GOOGLE_CSE_KEY or not GOOGLE_CSE_CX):
        return {"_error": "Set SERPER_API_KEY (preferred) or GOOGLE_CSE_KEY+GOOGLE_CSE_CX in .env",
                "company": company, "leads": []}

    queries = _queries_for(company)[:MAX_QUERIES]
    seen_urls: set[str] = set()
    all_leads: list[dict[str, Any]] = []

    for q in queries:
        if debug:
            print(f"  [google query] {q}")
        results = google_search(q, num=MAX_PAGES)
        time.sleep(1)   # polite inter-query pause

        for hit in results:
            url = hit["link"]
            if url in seen_urls:
                continue
            seen_urls.add(url)

            if debug:
                print(f"    fetching: {url}")

            page_text = _fetch_page_text(url)
            text_for_search = page_text or hit["snippet"]

            emails, phones = _extract_contacts_from_text(text_for_search)
            if not emails and not phones:
                if debug:
                    print(f"      no contacts found on page")
                continue

            if debug:
                print(f"      emails: {emails[:3]}  phones: {phones[:3]}")

            leads = _ask_llm_for_person(
                text_for_search, url, company, emails, phones, settings
            )
            all_leads.extend(leads)

    # Dedup within this company's results by contact value
    seen: set[str] = set()
    deduped: list[dict[str, Any]] = []
    for lead in all_leads:
        key = (lead.get("email") or lead.get("phone") or
               lead.get("name") or "").strip().lower()
        if key and key not in seen:
            seen.add(key)
            deduped.append(lead)

    return {
        "company": company,
        "leads": deduped,
        "sources": list(seen_urls),
        "queries_run": len(queries),
        "pages_fetched": len(seen_urls),
    }


def google_generate_and_store(company: str, settings: engine.Settings,
                               store: ls.LeadStore,
                               trigger_code: str = "",
                               debug: bool = False) -> dict[str, Any]:
    """Full path: Google search -> page fetch -> LLM attribution -> dedup store."""
    result = google_leads_for(company, settings, trigger_code, debug=debug)
    inserted = updated = 0
    for lead in result.get("leads", []):
        lead["outreach_angle"] = engine._outreach_angle(trigger_code or None)
        action = store.upsert(company, lead, trigger_code)
        if action == "inserted":
            inserted += 1
        else:
            updated += 1
    result.update({"inserted": inserted, "updated": updated,
                   "stored": inserted + updated})
    return result


def google_batch(input_path: Path, settings: engine.Settings,
                 store: ls.LeadStore,
                 limit: Optional[int] = None,
                 skip_existing: bool = False,
                 delay: float = 3.0) -> dict[str, Any]:
    """
    Run google_generate_and_store for every NBFC in the input Excel.
    Respects 100 query/day free tier: ~4 queries per company = ~25 companies/day free.
    """
    df = pd.read_excel(input_path)
    rows = df.to_dict("records")
    if limit:
        rows = rows[:limit]

    total_inserted = total_updated = processed = skipped = 0
    for i, row in enumerate(rows, start=1):
        company = str(engine.first_present(row, "company_name", "")).strip()
        if not company:
            continue
        if skip_existing and store.has_company(company):
            skipped += 1
            print(f"[{i}/{len(rows)}] skip (already in store): {company[:55]}")
            continue
        result = google_generate_and_store(company, settings, store)
        processed += 1
        total_inserted += result.get("inserted", 0)
        total_updated  += result.get("updated", 0)
        msg = result.get("_error") or \
              f"{result.get('inserted',0)} new, {result.get('updated',0)} updated " \
              f"({result.get('pages_fetched',0)} pages)"
        print(f"[{i}/{len(rows)}] {company[:55]}: {msg}")
        if i < len(rows) and delay > 0:
            time.sleep(delay)

    return {"processed": processed, "skipped": skipped,
            "inserted": total_inserted, "updated": total_updated}


# -----------------------------------------------------------------------
# CLI
# -----------------------------------------------------------------------

def main() -> None:
    p = argparse.ArgumentParser(description="Google Custom Search lead gen for NBFCs")
    p.add_argument("--company",  help="Single NBFC to search")
    p.add_argument("--batch",    type=Path, help="Excel file for batch run")
    p.add_argument("--trigger",  default="", help="Trigger code (e.g. T2)")
    p.add_argument("--limit",    type=int,   help="Limit companies in batch")
    p.add_argument("--skip-existing", action="store_true",
                   help="Skip companies already in the store")
    p.add_argument("--delay",    type=float, default=3.0,
                   help="Seconds between companies in batch (default 3)")
    p.add_argument("--db",       type=Path,  default=ls.DB_PATH)
    p.add_argument("--export",   type=Path,  help="Export lead book to this Excel")
    p.add_argument("--list",     action="store_true", help="Print current store")
    p.add_argument("--debug",    action="store_true",
                   help="Print queries, URLs and extracted contacts")
    args = p.parse_args()

    # Validate keys
    if not SERPER_API_KEY and (not GOOGLE_CSE_KEY or not GOOGLE_CSE_CX):
        print("ERROR: Set SERPER_API_KEY in .env")
        print("  Sign up free at https://serper.dev (2,500 free queries, no credit card)")
        return

    store    = ls.LeadStore(args.db)
    settings = engine.Settings.from_env()

    if args.company:
        result = google_generate_and_store(
            args.company, settings, store, args.trigger, debug=args.debug
        )
        # Remove bulky sources list from printed output
        print_result = {k: v for k, v in result.items() if k != "sources"}
        print(json.dumps(print_result, indent=2, ensure_ascii=False, default=str))
        path = store.export_excel(args.export or ls.LEADS_EXCEL)
        print(f"\nLead book written to {path}")

    if args.batch:
        summary = google_batch(
            args.batch, settings, store,
            limit=args.limit,
            skip_existing=args.skip_existing,
            delay=args.delay,
        )
        print("\n" + json.dumps(summary, indent=2))
        path = store.export_excel(args.export or ls.LEADS_EXCEL)
        print(f"Lead book written to {path}")

    if args.list:
        print(store.to_dataframe().to_string(index=False))

    if args.export and not args.company and not args.batch:
        path = store.export_excel(args.export)
        print(f"Exported to {path}")

    store.close()


if __name__ == "__main__":
    main()