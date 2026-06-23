"""
NBFC lead store — Google/web lead generation + persistent dedup storage.

Adds three capabilities on top of nbfc_ai_production.py without touching it:

  1. generate_web_leads()  — searches the public web (Google-style, via the
     engine's ":online" / compound model) for an NBFC and returns leads
     WITH contact numbers, each carrying a source URL.
  2. LeadStore (SQLite)    — every generated lead is upserted into a SQLite DB.
     A stable `dedup_key` (company + best contact / name) prevents duplicates:
     when the SAME lead resurfaces on a later trigger, the row is UPDATED
     (last_seen, trigger_count++ , accumulated trigger codes), not re-inserted.
  3. export_leads_excel()  — dumps the whole de-duplicated lead book to Excel.

So a new lead is written to BOTH the DB and Excel, and re-running on the next
trigger never duplicates an existing lead.

Usage (CLI):
    python lead_store.py --company "Tata Capital" --trigger T2
    python lead_store.py --export Leads_Master.xlsx
    python lead_store.py --list
"""

from __future__ import annotations

import argparse
import json
import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Optional

import pandas as pd

import nbfc_ai_production as engine


DB_PATH = Path("nbfc_leads.db")
LEADS_EXCEL = Path("Leads_Master.xlsx")


# -----------------------------
# Persistence
# -----------------------------

LEAD_COLUMNS = [
    "Company", "Name", "Designation", "Buyer Persona", "Email", "Phone",
    "Source", "Source URL", "Trigger Code", "Triggers Seen", "Outreach Angle",
    "Confidence", "Trigger Count", "First Seen", "Last Seen",
]


class LeadStore:
    """SQLite-backed, de-duplicated lead book."""

    def __init__(self, db_path: Path = DB_PATH):
        self.db_path = Path(db_path)
        self.conn = sqlite3.connect(self.db_path)
        self.conn.row_factory = sqlite3.Row
        self._init_schema()

    def _init_schema(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS leads (
                lead_id        INTEGER PRIMARY KEY AUTOINCREMENT,
                dedup_key      TEXT UNIQUE NOT NULL,
                company        TEXT,
                company_key    TEXT,
                name           TEXT,
                designation    TEXT,
                persona        TEXT,
                email          TEXT,
                phone          TEXT,
                source         TEXT,
                source_url     TEXT,
                trigger_code   TEXT,
                triggers_seen  TEXT,
                outreach_angle TEXT,
                confidence     INTEGER DEFAULT 0,
                trigger_count  INTEGER DEFAULT 1,
                first_seen     TEXT,
                last_seen      TEXT
            )
            """
        )
        self.conn.commit()

    @staticmethod
    def _dedup_key(company_key: str, lead: dict[str, Any]) -> str:
        """Stable identity for a lead.

        Prefer a real contact (phone > email) so the same person found via two
        names still collapses to one row. Fall back to name+designation.
        """
        phone = "".join(ch for ch in str(lead.get("phone") or "") if ch.isdigit())
        email = str(lead.get("email") or "").strip().lower()
        contact = phone or email
        if contact:
            return f"{company_key}|{contact}"
        name = str(lead.get("name") or "").strip().lower()
        desig = str(lead.get("designation") or "").strip().lower()
        return f"{company_key}|{name}|{desig}"

    def upsert(self, company: str, lead: dict[str, Any], trigger_code: str = "") -> str:
        """Insert a new lead or update an existing one. Returns 'inserted'|'updated'."""
        company_key = engine.normalize_company_key(company)
        key = self._dedup_key(company_key, lead)
        now = datetime.now(timezone.utc).isoformat(timespec="seconds")

        existing = self.conn.execute(
            "SELECT lead_id, triggers_seen, trigger_count, email, phone FROM leads WHERE dedup_key = ?",
            (key,),
        ).fetchone()

        if existing:
            seen = {t for t in (existing["triggers_seen"] or "").split(",") if t}
            if trigger_code:
                seen.add(trigger_code)
            # Backfill a contact detail if the new hit has one and the old row didn't.
            email = existing["email"] or lead.get("email") or ""
            phone = existing["phone"] or lead.get("phone") or ""
            self.conn.execute(
                """
                UPDATE leads
                   SET trigger_count = trigger_count + 1,
                       triggers_seen = ?,
                       last_seen     = ?,
                       email         = ?,
                       phone         = ?
                 WHERE lead_id = ?
                """,
                (",".join(sorted(seen)), now, email, phone, existing["lead_id"]),
            )
            self.conn.commit()
            return "updated"

        self.conn.execute(
            """
            INSERT INTO leads
                (dedup_key, company, company_key, name, designation, persona,
                 email, phone, source, source_url, trigger_code, triggers_seen,
                 outreach_angle, confidence, trigger_count, first_seen, last_seen)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                key, company, company_key,
                lead.get("name", ""), lead.get("designation", ""),
                engine.classify_persona(lead.get("designation", "")),
                lead.get("email", ""), lead.get("phone", ""),
                lead.get("source", "google_web"), lead.get("source_url", ""),
                trigger_code, trigger_code,
                lead.get("outreach_angle", ""), int(lead.get("confidence", 0) or 0),
                1, now, now,
            ),
        )
        self.conn.commit()
        return "inserted"

    def has_company(self, company: str) -> bool:
        key = engine.normalize_company_key(company)
        row = self.conn.execute(
            "SELECT 1 FROM leads WHERE company_key = ? LIMIT 1", (key,)
        ).fetchone()
        return row is not None

    def to_dataframe(self) -> pd.DataFrame:
        df = pd.read_sql_query("SELECT * FROM leads ORDER BY last_seen DESC", self.conn)
        if df.empty:
            return pd.DataFrame(columns=LEAD_COLUMNS)
        return df.rename(columns={
            "company": "Company", "name": "Name", "designation": "Designation",
            "persona": "Buyer Persona", "email": "Email", "phone": "Phone",
            "source": "Source", "source_url": "Source URL",
            "trigger_code": "Trigger Code", "triggers_seen": "Triggers Seen",
            "outreach_angle": "Outreach Angle", "confidence": "Confidence",
            "trigger_count": "Trigger Count", "first_seen": "First Seen",
            "last_seen": "Last Seen",
        })[LEAD_COLUMNS]

    def export_excel(self, path: Path = LEADS_EXCEL) -> Path:
        df = self.to_dataframe()
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Leads", index=False)
            ws = writer.sheets["Leads"]
            ws.freeze_panes = "A2"
            for cells in ws.columns:
                width = max((len(str(c.value or "")) for c in cells[:100]), default=10)
                ws.column_dimensions[cells[0].column_letter].width = min(width + 2, 55)
        return path

    def close(self) -> None:
        self.conn.close()


# -----------------------------
# Google / web lead generation
# -----------------------------

LEAD_GEN_SYSTEM_PROMPT = (
    "You are a B2B lead-generation researcher for KPMG India's NBFC/BFSI practice. "
    "Use public web search (Google, company websites, leadership/'about us' pages, press "
    "releases, RBI/SEBI filings, annual reports, official directories) to find decision-makers "
    "at the given NBFC. For EACH person try hard to return BOTH a publicly published business "
    "email AND a business phone number — search the company contact page, investor-relations "
    "page, grievance/nodal-officer disclosures and press releases to fill in whichever is "
    "missing. A lead with both email and phone is strongly preferred. "
    "Only return contacts that appear on a public source, and give the source URL for each. "
    "Never invent or guess an email or phone number; if you genuinely cannot verify one, leave "
    "that single field blank. Return only valid JSON."
)


def build_lead_gen_prompt(company: str, trigger_code: str = "") -> str:
    trig = ""
    if trigger_code and trigger_code in engine.TRIGGERS:
        trig = f"\nActive buying trigger: {trigger_code} {engine.TRIGGERS[trigger_code].name}."
    return f"""
Find sales leads at this NBFC and their publicly published business contact numbers.{trig}

Company: {company}

Search the public web. Return exactly this JSON:
{{
  "company": "{company}",
  "leads": [
    {{
      "name": "full name or empty",
      "designation": "role/title",
      "email": "public business email or empty",
      "phone": "public business phone number or empty",
      "source_url": "https://... where this was found",
      "confidence": 0
    }}
  ],
  "company_phone": "official corporate phone number or empty",
  "company_phone_source": "https://...",
  "sources": ["https://..."]
}}
Prefer named decision-makers (CXO, Head of Risk/Technology/Digital, Compliance).
For every named person, include BOTH their public business email and phone if either can
be found on a public source — check the contact / investor-relations / nodal-officer pages.
If only a corporate switchboard number is public, return it as company_phone.
Use empty strings only for a single field you truly cannot verify from a public source.
""".strip()


def _salvage_lead_objects(raw_text: str) -> list[dict[str, Any]]:
    """Recover individual lead objects from a possibly-truncated JSON response.

    Scans for balanced {...} blocks and keeps any that look like a lead
    (have a name / email / phone / designation). Survives a response that was
    cut off mid-array because max_tokens ran out.
    """
    objs: list[dict[str, Any]] = []
    stack: list[int] = []
    for i, ch in enumerate(raw_text):
        if ch == "{":
            stack.append(i)
        elif ch == "}":
            if stack:
                start = stack.pop()
                chunk = raw_text[start:i + 1]
                try:
                    obj = json.loads(chunk)
                except json.JSONDecodeError:
                    continue
                if isinstance(obj, dict) and any(
                    obj.get(k) for k in ("name", "email", "phone", "designation")
                ):
                    objs.append(obj)
    return objs


def generate_web_leads(company: str, settings: engine.Settings,
                       trigger_code: str = "") -> dict[str, Any]:
    """Google/web search for an NBFC's leads + contact numbers. No DB writes here."""
    import dataclasses
    # Lead lists can be long; give the response far more room than the default
    # so the JSON array isn't truncated mid-stream.
    settings = dataclasses.replace(
        settings, llm_max_tokens=max(settings.llm_max_tokens, 4000)
    )
    client = engine.LLMClient(settings)
    if not client.configured:
        return {"_error": "LLM not configured (set GROQ_API_KEY / LLM_API_KEY) — web search unavailable.",
                "company": company, "leads": []}

    result = client._chat(LEAD_GEN_SYSTEM_PROMPT, build_lead_gen_prompt(company, trigger_code),
                          online=True)
    if result.get("_error"):
        return {"_error": result["_error"], "company": company, "leads": []}

    raw_text = result.get("text", "")
    data = engine.extract_json_object(raw_text) or {}
    raw_leads = data.get("leads")
    # If structured parse yielded no proper array (e.g. truncated JSON), salvage
    # whatever complete lead objects we can from the raw text.
    if not raw_leads:
        raw_leads = _salvage_lead_objects(raw_text)
    leads: list[dict[str, Any]] = []
    for raw in raw_leads or []:
        if not isinstance(raw, dict):
            continue
        phone = (raw.get("phone") or "").strip()
        email = (raw.get("email") or "").strip()
        if not (raw.get("name") or phone or email):
            continue
        leads.append({
            "name": (raw.get("name") or "").strip(),
            "designation": (raw.get("designation") or "").strip(),
            "email": email,
            "phone": phone,
            "source": "google_web",
            "source_url": (raw.get("source_url") or "").strip(),
            "confidence": int(engine.to_float(raw.get("confidence")) or 0),
        })

    # If only a switchboard number surfaced, keep it as a company-level lead.
    company_phone = (data.get("company_phone") or "").strip()
    if company_phone and not any(l["phone"] for l in leads):
        leads.append({
            "name": "", "designation": "Corporate switchboard",
            "email": "", "phone": company_phone, "source": "google_web",
            "source_url": (data.get("company_phone_source") or "").strip(),
            "confidence": 40,
        })

    return {"company": company, "leads": leads, "sources": data.get("sources", []),
            "_raw": raw_text, "_parsed_json": bool(data)}


def batch_generate(input_path: Path, settings: engine.Settings, store: LeadStore,
                   limit: Optional[int] = None, only_missing: bool = True,
                   delay: float = 25.0, skip_existing: bool = False) -> dict[str, Any]:
    """Web-generate leads for every NBFC in the input Excel, deduped into the store.

    only_missing=True skips a company that already has a real phone in the source
    Excel (those 8 rows), so web calls are spent only on the gaps.

    `delay` seconds are inserted between calls to stay under Groq's free-tier
    token-per-minute cap (8000 TPM). A company that still hits a 429 is retried
    once after a 60s cooldown.
    """
    import time

    df = pd.read_excel(input_path)
    rows = df.to_dict("records")
    if limit:
        rows = rows[:limit]

    total_new = total_upd = processed = skipped = rate_limited = 0
    for i, row in enumerate(rows, start=1):
        company = str(engine.first_present(row, "company_name", "")).strip()
        if not company:
            continue
        if only_missing and engine.extract_phones(engine.first_present(row, "phone", "")):
            skipped += 1
            print(f"[{i}/{len(rows)}] skip (already has phone): {company}")
            continue
        if skip_existing and store.has_company(company):
            skipped += 1
            print(f"[{i}/{len(rows)}] skip (already in store): {company}")
            continue

        res = generate_and_store(company, settings, store, trigger_code="")
        # Retry once on a rate-limit error after a cooldown.
        if "rate limit" in str(res.get("_error", "")).lower():
            print(f"[{i}/{len(rows)}] {company}: rate limited — cooling down 60s and retrying…")
            time.sleep(60)
            res = generate_and_store(company, settings, store, trigger_code="")

        processed += 1
        if "rate limit" in str(res.get("_error", "")).lower():
            rate_limited += 1
        total_new += res.get("inserted", 0)
        total_upd += res.get("updated", 0)
        msg = res.get("_error") or f"{res.get('inserted',0)} new, {res.get('updated',0)} updated"
        print(f"[{i}/{len(rows)}] {company}: {msg}")

        if i < len(rows) and delay > 0:
            time.sleep(delay)

    return {"processed": processed, "skipped": skipped, "rate_limited_after_retry": rate_limited,
            "inserted": total_new, "updated": total_upd}


def generate_and_store(company: str, settings: engine.Settings, store: LeadStore,
                       trigger_code: str = "") -> dict[str, Any]:
    """Full path: web search -> dedup upsert into DB. Returns a summary."""
    web = generate_web_leads(company, settings, trigger_code)
    inserted = updated = 0
    for lead in web.get("leads", []):
        lead["outreach_angle"] = engine._outreach_angle(trigger_code or None)
        if store.upsert(company, lead, trigger_code) == "inserted":
            inserted += 1
        else:
            updated += 1
    web.update({"inserted": inserted, "updated": updated,
                "stored": inserted + updated})
    return web


# -----------------------------
# CLI
# -----------------------------

def main() -> None:
    p = argparse.ArgumentParser(description="NBFC web lead generation + dedup store")
    p.add_argument("--company", help="NBFC name to generate leads for (Google/web)")
    p.add_argument("--batch", type=Path, help="Web-generate leads for every NBFC in this Excel")
    p.add_argument("--limit", type=int, default=None, help="Limit companies in --batch mode")
    p.add_argument("--all", action="store_true", help="In --batch, also re-research rows that already have a phone")
    p.add_argument("--delay", type=float, default=25.0, help="Seconds between calls in --batch (default 25, to respect Groq 8000 TPM)")
    p.add_argument("--skip-existing", action="store_true", help="In --batch, skip companies already in the store (for resuming after a quota reset)")
    p.add_argument("--trigger", default="", help="Trigger code that fired (e.g. T2)")
    p.add_argument("--db", type=Path, default=DB_PATH, help="SQLite DB path")
    p.add_argument("--export", type=Path, help="Export the lead book to this Excel path")
    p.add_argument("--list", action="store_true", help="Print current stored leads")
    p.add_argument("--debug", action="store_true", help="With --company, print the raw model response")
    args = p.parse_args()

    store = LeadStore(args.db)
    settings = engine.Settings.from_env()

    if args.debug and args.company:
        web = generate_web_leads(args.company, settings, args.trigger)
        print("provider:", settings.llm_provider, "| online model:", settings.llm_online_model)
        print("parsed JSON:", web.get("_parsed_json"), "| leads:", len(web.get("leads", [])))
        print("\n--- RAW MODEL RESPONSE ---\n")
        print(web.get("_raw", "")[:4000])
        store.close()
        return

    if args.company:
        out = generate_and_store(args.company, settings, store, args.trigger)
        print(json.dumps(out, indent=2, ensure_ascii=False, default=str))
        store.export_excel(args.export or LEADS_EXCEL)
        print(f"\nLead book written to {args.export or LEADS_EXCEL}")
    if args.batch:
        summary = batch_generate(args.batch, settings, store,
                                 limit=args.limit, only_missing=not args.all,
                                 delay=args.delay, skip_existing=args.skip_existing)
        print("\n" + json.dumps(summary, indent=2))
        path = store.export_excel(args.export or LEADS_EXCEL)
        print(f"Lead book written to {path}")
    if args.list:
        print(store.to_dataframe().to_string(index=False))
    if args.export and not args.company:
        path = store.export_excel(args.export)
        print(f"Exported to {path}")

    store.close()


if __name__ == "__main__":
    main()