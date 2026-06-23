"""
NBFC AI Opportunity Intelligence — production engine + CLI.

Implements the KPMG India BFSI Opportunity Intelligence Framework
(see "Final AI-Powered BFSI Opportunity Intelligence Platform.pdf"):

  * Trigger taxonomy T1-T8                       (PDF section 9)
  * Four-component weighted opportunity score     (PDF section 10)
  * Score -> classification thresholds            (PDF section 10)
  * Trigger -> indicative deal band               (PDF section 11)
  * Trigger -> KPMG capability mapping            (PDF section 6)
  * Buyer personas / stakeholder focus            (PDF section 7)
  * Company + stakeholder structured output       (PDF section 12)

This module is both a library (imported by the Streamlit app `nbfc_app.py`)
and a batch CLI. Real contact details are sourced from the company-provided
Excel (Email ID + Contact Info columns) and, optionally, from public web
research via an OpenRouter ":online" model.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Optional

import pandas as pd
import requests

try:
    from dotenv import load_dotenv
except ImportError:  # python-dotenv is optional
    def load_dotenv(*_: Any, **__: Any) -> None:
        return None


# -----------------------------
# Configuration
# -----------------------------

@dataclass(frozen=True)
class Settings:
    # Provider-agnostic, OpenAI-compatible LLM config. Defaults to Groq (free,
    # fast). Works unchanged with OpenRouter / OpenAI by changing base URL + key.
    llm_provider: str = "groq"
    llm_api_key: str = ""
    # Full pool of keys for rotation on rate-limit (429). First entry mirrors
    # llm_api_key; on Groq's free tier multiple keys keep big batches alive.
    llm_api_keys: tuple[str, ...] = ()
    llm_model: str = "llama-3.3-70b-versatile"
    llm_base_url: str = "https://api.groq.com/openai/v1"
    # Web-search-capable model used for live person/company lookup. On Groq this
    # is the agentic "compound" model (built-in web search); on OpenRouter use a
    # ":online" model slug.
    llm_online_model: str = "groq/compound-mini"
    llm_timeout_seconds: int = 90
    llm_max_retries: int = 3
    llm_temperature: float = 0.2
    llm_max_tokens: int = 1500

    contactout_api_key: str = ""  # optional paid enrichment fallback

    airtable_api_key: str = ""
    airtable_base_id: str = ""
    airtable_companies_table: str = "Companies"

    n8n_webhook_url: str = ""

    @staticmethod
    def from_env() -> "Settings":
        load_dotenv()
        # Key resolution priority: explicit LLM_API_KEY, then provider-specific
        # GROQ_API_KEY, then legacy OPENROUTER_API_KEY — so old .env files work.
        # Rotation pool: GROQ_API_KEYS / LLM_API_KEYS (comma or newline separated),
        # merged with any single-key env. Order preserved, duplicates dropped.
        pool_raw = os.getenv("GROQ_API_KEYS", "") or os.getenv("LLM_API_KEYS", "")
        key_pool = [k.strip() for k in re.split(r"[,\n]", pool_raw) if k.strip()]
        single = (
            os.getenv("LLM_API_KEY", "").strip()
            or os.getenv("GROQ_API_KEY", "").strip()
            or os.getenv("OPENROUTER_API_KEY", "").strip()
        )
        if single:
            key_pool.insert(0, single)
        key_pool = list(dict.fromkeys(k for k in key_pool if k))
        api_key = key_pool[0] if key_pool else ""
        provider = os.getenv("LLM_PROVIDER", "groq").strip().lower()
        defaults = _PROVIDER_DEFAULTS.get(provider, _PROVIDER_DEFAULTS["groq"])
        return Settings(
            llm_provider=provider,
            llm_api_key=api_key,
            llm_api_keys=tuple(key_pool),
            llm_model=os.getenv("LLM_MODEL", os.getenv("OPENROUTER_MODEL", defaults["model"])).strip(),
            llm_base_url=os.getenv("LLM_BASE_URL", defaults["base_url"]).strip().rstrip("/"),
            llm_online_model=os.getenv("LLM_ONLINE_MODEL", defaults["online_model"]).strip(),
            llm_timeout_seconds=int(os.getenv("LLM_TIMEOUT_SECONDS", "90")),
            llm_max_retries=int(os.getenv("LLM_MAX_RETRIES", "3")),
            llm_temperature=float(os.getenv("LLM_TEMPERATURE", os.getenv("OPENROUTER_TEMPERATURE", "0.2"))),
            llm_max_tokens=int(os.getenv("LLM_MAX_TOKENS", os.getenv("OPENROUTER_MAX_TOKENS", "1500"))),
            contactout_api_key=os.getenv("CONTACTOUT_API_KEY", "").strip(),
            airtable_api_key=os.getenv("AIRTABLE_API_KEY", "").strip(),
            airtable_base_id=os.getenv("AIRTABLE_BASE_ID", "").strip(),
            airtable_companies_table=os.getenv("AIRTABLE_COMPANIES_TABLE", "Companies").strip(),
            n8n_webhook_url=os.getenv("N8N_WEBHOOK_URL", "").strip(),
        )


_PROVIDER_DEFAULTS: dict[str, dict[str, str]] = {
    "groq": {
        "base_url": "https://api.groq.com/openai/v1",
        "model": "llama-3.3-70b-versatile",
        "online_model": "groq/compound-mini",
    },
    "openrouter": {
        "base_url": "https://openrouter.ai/api/v1",
        "model": "google/gemini-2.5-flash",
        "online_model": "google/gemini-2.5-flash:online",
    },
    "openai": {
        "base_url": "https://api.openai.com/v1",
        "model": "gpt-4o-mini",
        "online_model": "gpt-4o-mini",
    },
}


# -----------------------------
# Column aliases (input Excel is flexible)
# -----------------------------

COLUMN_ALIASES = {
    "company_name": ["Company Name", "Company", "Name", "NBFC Name", "company_name"],
    "segment": ["NBFC Segment", "Segment", "Category", "Business Segment", "Classification", "segment"],
    "aum": ["AUM", "Assets Under Management", "AUM Cr", "AUM (Cr)", "AUM (InCr)", "aum"],
    "headquarters": ["Headquarters", "HQ", "City", "Location", "Regional Office", "Zone", "headquarters"],
    "website": ["Website", "URL", "Domain", "website"],
    "employee_count": ["Employee Count", "Employees", "No. of Employees", "employee_count"],
    "layer": ["Layer", "RBI Layer", "layer"],
    "email": ["Email ID", "Email", "Corporate Email", "Work Email", "email"],
    "phone": ["Contact Info", "Phone", "Contact Number", "Contact", "Mobile", "phone"],
    "stakeholder_name": ["Stakeholder Name", "Name", "Person Name", "Contact Name", "stakeholder_name"],
    "designation": ["Designation", "Title", "Job Title", "Role", "designation"],
    "linkedin_url": ["LinkedIn URL", "LinkedIn", "Profile URL", "linkedin_url"],
}


# -----------------------------
# Trigger taxonomy (PDF sections 6, 9, 11)
# -----------------------------

@dataclass(frozen=True)
class TriggerDef:
    code: str
    name: str
    meaning: str
    deal_band: str
    capability: str
    # Lowercased keyword signals that indicate this trigger in job posts /
    # profiles / web research / segment descriptors.
    signals: tuple[str, ...] = field(default_factory=tuple)


TRIGGERS: dict[str, TriggerDef] = {
    "T1": TriggerDef(
        "T1", "Regulatory Trigger",
        "RBI or compliance-driven technology need",
        "INR 1.5 Cr - 5 Cr",
        "Risk & Regulatory Advisory: regulatory reporting automation, governance modernization, compliance transformation",
        ("rbi", "compliance", "regulatory", "regulatory reporting", "governance", "audit",
         "scale based regulation", "sbr", "upper layer", "data localization", "consent"),
    ),
    "T2": TriggerDef(
        "T2", "Data Modernization Trigger",
        "Data platform or analytics modernization need",
        "INR 1.5 Cr - 5 Cr",
        "Data & Analytics: enterprise data platform, Customer 360, data governance, advanced analytics",
        ("databricks", "snowflake", "pyspark", "kafka", "aws glue", "azure data factory",
         "airflow", "data lake", "data warehouse", "data engineering", "data platform",
         "data governance", "customer 360", "analytics"),
    ),
    "T3": TriggerDef(
        "T3", "Lending Transformation Trigger",
        "LOS/LMS or digital lending modernization need",
        "INR 1 Cr - 3 Cr",
        "Digital Lending Transformation: LOS/LMS modernization, lending workflow optimization",
        ("digital lending", "loan origination", "los", "loan management", "lms",
         "lending workflow", "underwriting automation", "product engineering"),
    ),
    "T4": TriggerDef(
        "T4", "Risk and Fraud Trigger",
        "Credit risk, fraud, or underwriting modernization need",
        "INR 75 L - 2.5 Cr",
        "Risk & Regulatory Advisory: risk monitoring frameworks, credit risk modeling, fraud analytics, early-warning systems",
        ("fraud", "credit risk", "risk modeling", "underwriting", "early warning",
         "decisioning", "risk analytics", "data science"),
    ),
    "T5": TriggerDef(
        "T5", "Co-Lending Scale Trigger",
        "API, bank integration, or reconciliation need",
        "INR 50 L - 1.5 Cr",
        "Digital Lending Transformation: co-lending API orchestration, real-time underwriting sync, reconciliation platform",
        ("co-lending", "co lending", "colending", "api integration", "api engineer",
         "partnership", "reconciliation", "escrow", "fldg", "bank integration"),
    ),
    "T6": TriggerDef(
        "T6", "AI Adoption Trigger",
        "AI or GenAI implementation opportunity",
        "INR 50 L - 2 Cr",
        "AI & GenAI: AI-assisted underwriting, GenAI knowledge assistants, intelligent document processing, customer service automation",
        ("ai", "ml", "machine learning", "genai", "generative ai", "llm", "mlops",
         "automation", "ai/ml", "data scientist"),
    ),
    "T7": TriggerDef(
        "T7", "Cloud Migration Trigger",
        "Cloud modernization requirement",
        "INR 1 Cr - 3 Cr",
        "Cloud Transformation: cloud migration, cloud-native data platforms, infrastructure modernization, cloud security",
        ("cloud", "aws", "azure", "gcp", "kubernetes", "cloud migration",
         "infrastructure modernization", "devops", "cloud architecture"),
    ),
    "T8": TriggerDef(
        "T8", "Collections Optimization Trigger",
        "Collections analytics or recovery optimization need",
        "INR 50 L - 1.5 Cr",
        "AI & Data: predictive collections, AI-based recovery prioritization, collections strategy analytics",
        ("collections", "recovery", "npa", "delinquency", "unsecured lending",
         "collection analytics", "field collection"),
    ),
}

# Segment-based default trigger leanings (company-provided data only, no web signals).
SEGMENT_TRIGGER_HINTS: list[tuple[str, str]] = [
    ("micro", "T3"),        # microfinance -> digital lending
    ("housing", "T1"),      # housing finance -> regulatory/reporting
    ("mortgage", "T1"),
    ("asset", "T8"),        # asset/vehicle finance -> collections
    ("vehicle", "T8"),
    ("gold", "T3"),
    ("consumer", "T3"),
    ("fintech", "T6"),
    ("digital", "T6"),
    ("infra", "T1"),
    ("investment", "T2"),
    ("icc", "T2"),          # investment & credit company classification
    ("nbfc-icc", "T2"),
]


# -----------------------------
# Buyer personas (PDF section 7)
# -----------------------------

PERSONA_GROUPS: dict[str, list[str]] = {
    "Executive Sponsor": [
        "CIO", "CTO", "COO", "Chief Digital Officer", "Chief Data Officer", "CEO",
        "Managing Director", "MD",
    ],
    "Technology Owner": [
        "Head of Technology", "Head of IT", "Head of Digital Transformation",
        "Head of Data Engineering", "Head of Analytics", "Head of Cloud", "Head of AI/ML",
    ],
    "Business Owner": [
        "Head of Lending", "Head of Collections", "Head of Risk", "Head of Credit",
        "Head of Operations",
    ],
}

# Per-trigger best-fit decision-maker roles for lead targeting.
TRIGGER_TARGET_ROLES: dict[str, list[str]] = {
    "T1": ["Chief Risk Officer", "Head of Compliance", "Chief Data Officer"],
    "T2": ["Chief Data Officer", "Head of Data Engineering", "Head of Analytics"],
    "T3": ["Chief Digital Officer", "Head of Digital Transformation", "Head of Lending"],
    "T4": ["Chief Risk Officer", "Head of Credit", "Head of Analytics"],
    "T5": ["Chief Digital Officer", "Head of Technology", "Head of Lending"],
    "T6": ["Chief Data Officer", "Head of AI/ML", "CTO"],
    "T7": ["CTO", "CIO", "Head of Cloud"],
    "T8": ["Head of Collections", "Head of Risk", "Head of Analytics"],
}


def classify_persona(designation: str) -> str:
    text = (designation or "").lower()
    for persona, roles in PERSONA_GROUPS.items():
        for role in roles:
            if role.lower() in text:
                return persona
    if any(k in text for k in ("chief", "cxo", "ceo", "cto", "cio", "coo", "cfo", "director", "md")):
        return "Executive Sponsor"
    if any(k in text for k in ("head", "vp", "vice president", "lead", "manager", "engineer", "architect")):
        return "Technology Owner"
    return "Business Owner"


# -----------------------------
# Output schema
# -----------------------------

FINAL_COLUMNS = [
    "Company Name",
    "NBFC Segment",
    "RBI Layer",
    "Tier",
    "Headquarters",
    "AUM",
    "Website",
    "Employee Count",
    "Opportunity Score",
    "Opportunity Classification",
    "Score: Trigger Intent",
    "Score: Tech Stack Friction",
    "Score: Regulatory Pressure",
    "Score: Persona Accessibility",
    "Primary Trigger Code",
    "Primary Technical Trigger",
    "All Detected Triggers",
    "Detected Signals",
    "Technology Pain Point",
    "Recommended Consulting Offering",
    "Estimated Deal Band",
    "Reason For Targeting",
    "Next Best Action",
    "AI Strategic Insight",
    "AI Confidence",
    "Lead Count",
    "Lead Names",
    "Lead Designations",
    "Lead Emails",
    "Lead Phone Numbers",
    "Lead Source",
    "Airtable Sync Status",
    "n8n Workflow Status",
    "Processing Errors",
]

STAKEHOLDER_COLUMNS = [
    "Company Name",
    "Primary Trigger Code",
    "Name",
    "Designation",
    "Buyer Persona",
    "Email",
    "Phone",
    "LinkedIn URL",
    "Location",
    "Seniority Level",
    "Relevance Score",
    "Accessibility Score",
    "Lead Source",
    "Reason For Targeting",
    "Suggested Outreach Angle",
]


# -----------------------------
# Utility helpers
# -----------------------------

def first_present(row: dict[str, Any], logical_name: str, default: Any = "") -> Any:
    aliases = COLUMN_ALIASES.get(logical_name, [logical_name])
    for alias in aliases:
        if alias in row and pd.notna(row[alias]):
            value = row[alias]
            if isinstance(value, str):
                value = value.strip()
            if value != "":
                return value
    return default


def normalize_company_key(name: Any) -> str:
    text = str(name or "").lower()
    text = re.sub(r"\b(limited|ltd|private|pvt|llp|inc|corporation|corp|company|co)\b", "", text)
    return re.sub(r"[^a-z0-9]", "", text)


def to_float(value: Any) -> Optional[float]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    # Handle "1,53,718 (FY24)" style values: keep first numeric run.
    cleaned = str(value).replace(",", "")
    match = re.search(r"-?\d+(\.\d+)?", cleaned)
    if not match:
        return None
    try:
        return float(match.group(0))
    except ValueError:
        return None


def safe_join(items: Iterable[Any], sep: str = " | ") -> str:
    cleaned = [str(item).strip() for item in items if item is not None and str(item).strip()]
    return sep.join(dict.fromkeys(cleaned))


EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+?\d[\d\s\-]{6,}\d)")


def extract_emails(value: Any) -> list[str]:
    return [m.group(0).strip().rstrip(".") for m in EMAIL_RE.finditer(str(value or ""))]


def extract_phones(value: Any) -> list[str]:
    raw = str(value or "")
    found: list[str] = []
    for m in PHONE_RE.finditer(raw):
        cand = m.group(0).strip()
        digits = re.sub(r"\D", "", cand)
        if 7 <= len(digits) <= 15:
            found.append(re.sub(r"\s{2,}", " ", cand))
    return found


def name_from_email(email: str) -> str:
    """Derive a probable person name from an email local part.

    Returns '' for generic/role mailboxes (info@, gro@, sales@, etc.).
    """
    local = (email or "").split("@", 1)[0]
    generic = {"info", "contact", "sales", "support", "care", "gro", "investor",
               "investors", "ir", "compliance", "grievance", "admin", "hr", "marketing",
               "helpdesk", "customercare", "service", "secretarial", "cs", "nodal"}
    if local.lower() in generic or not re.search(r"[._]", local):
        return ""
    parts = [p for p in re.split(r"[._]", local) if p and p.isalpha()]
    if len(parts) < 2:
        return ""
    return " ".join(p.capitalize() for p in parts)


def extract_json_object(text: str) -> dict[str, Any]:
    if not text:
        return {}
    text = text.strip()
    # Strip markdown code fences if present.
    text = re.sub(r"^```(?:json)?|```$", "", text.strip()).strip()
    try:
        parsed = json.loads(text)
        return parsed if isinstance(parsed, dict) else {"raw_response": text}
    except json.JSONDecodeError:
        pass
    start = text.find("{")
    end = text.rfind("}")
    if start >= 0 and end > start:
        try:
            parsed = json.loads(text[start: end + 1])
            return parsed if isinstance(parsed, dict) else {"raw_response": text}
        except json.JSONDecodeError:
            return {"raw_response": text}
    return {"raw_response": text}


def ensure_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    if isinstance(value, str):
        parts = re.split(r"\n|;|\|", value)
        return [part.strip(" -•\t") for part in parts if part.strip(" -•\t")]
    return [str(value)]


# -----------------------------
# Trigger detection + scoring (PDF sections 8-11)
# -----------------------------

def detect_triggers(text_blobs: list[str], segment: str) -> tuple[list[str], list[str]]:
    """Return (ordered trigger codes, matched signal phrases).

    Matches PDF section 8 keyword families against any available text
    (segment, classification, job posts, profile skills, web research).
    Falls back to segment-based leanings when no keyword signal is present.
    """
    haystack = " ".join(b for b in text_blobs if b).lower()
    detected: list[str] = []
    matched_signals: list[str] = []

    for code, td in TRIGGERS.items():
        hits = [s for s in td.signals if s in haystack]
        if hits:
            detected.append(code)
            matched_signals.extend(hits)

    if not detected:
        seg = (segment or "").lower()
        for key, code in SEGMENT_TRIGGER_HINTS:
            if key in seg and code not in detected:
                detected.append(code)
                matched_signals.append(f"segment:{key}")

    # Order by taxonomy code so output is stable.
    detected = sorted(set(detected), key=lambda c: int(c[1:]))
    return detected, sorted(set(matched_signals))


def regulatory_pressure_proxy(layer: str, aum: Optional[float], segment: str) -> int:
    """0-100 proxy from RBI layer + scale + segment (PDF section 10)."""
    score = 30
    layer_l = (layer or "").lower()
    if "upper" in layer_l:
        score += 45
    elif "middle" in layer_l:
        score += 30
    elif "base" in layer_l:
        score += 12

    if aum is not None:
        if aum >= 50_000:
            score += 25
        elif aum >= 10_000:
            score += 18
        elif aum >= 5_000:
            score += 12
        elif aum >= 500:
            score += 6

    seg = (segment or "").lower()
    if any(k in seg for k in ("housing", "micro", "infra", "deposit")):
        score += 8
    return max(0, min(100, score))


def trigger_intent_score(triggers: list[str], signal_count: int, web_signals: bool) -> int:
    """0-100 from breadth/strength of detected triggers (PDF: 30% weight)."""
    if not triggers:
        return 15
    score = 45 + 12 * min(len(triggers), 3) + 4 * min(signal_count, 6)
    if web_signals:
        score += 10  # live, observed signals are stronger than segment leanings
    return max(0, min(100, score))


def tech_stack_friction_score(signal_count: int, web_signals: bool) -> int:
    """0-100 from observed tech keywords (PDF: 25% weight)."""
    if signal_count == 0:
        return 20
    score = 35 + 10 * min(signal_count, 5)
    if web_signals:
        score += 10
    return max(0, min(100, score))


def persona_accessibility_score(named_leads: int, role_only_leads: int) -> int:
    """0-100 from how reachable decision-makers are (PDF: 20% weight)."""
    if named_leads > 0:
        return min(100, 60 + 12 * min(named_leads, 3))
    if role_only_leads > 0:
        return 35
    return 15


def composite_opportunity_score(intent: int, tech: int, regulatory: int, persona: int) -> int:
    """PDF section 10 weights: 30 / 25 / 25 / 20."""
    weighted = 0.30 * intent + 0.25 * tech + 0.25 * regulatory + 0.20 * persona
    return int(round(max(0, min(100, weighted))))


def classify_opportunity(score: int, has_trigger: bool, has_stakeholder: bool) -> str:
    """PDF section 10 thresholds + guardrails.

    A company cannot be 'Immediate' unless both a trigger and a relevant
    stakeholder are detected; no active trigger caps it at watchlist/low.
    """
    if not has_trigger:
        return "Strategic Watchlist" if score >= 60 else "Low Priority"
    if score >= 85 and has_stakeholder:
        return "Immediate Opportunity"
    if score >= 75:
        return "Emerging Opportunity"
    if score >= 60:
        return "Strategic Watchlist"
    return "Low Priority"


def classify_tier(aum: Optional[float], company_name: str) -> str:
    """PDF section 5 tiering."""
    tier1_names = {
        "bajaj finance", "shriram finance", "mahindra finance", "cholamandalam",
        "tata capital", "aditya birla finance", "l&t finance", "lt finance",
    }
    key = normalize_company_key(company_name)
    if any(normalize_company_key(n) in key or key in normalize_company_key(n) for n in tier1_names):
        return "Tier 1 - Large Established"
    if aum is not None:
        if aum >= 50_000:
            return "Tier 1 - Large Established"
        if aum >= 5_000:
            return "Tier 2 - Mid-Sized Growth"
        if aum >= 500:
            return "Tier 3 - Emerging / Regional"
    return "Tier 3 - Emerging / Regional"


def primary_trigger(triggers: list[str]) -> Optional[str]:
    return triggers[0] if triggers else None


def deal_band_for(triggers: list[str]) -> str:
    pt = primary_trigger(triggers)
    if pt and pt in TRIGGERS:
        return TRIGGERS[pt].deal_band
    return "Watchlist / no active deal band"


def capability_for(triggers: list[str]) -> str:
    pt = primary_trigger(triggers)
    if pt and pt in TRIGGERS:
        return TRIGGERS[pt].capability
    return "Account research, digital readiness assessment, growth strategy"


def technology_pain_point(triggers: list[str], segment: str) -> str:
    pt = primary_trigger(triggers)
    pain = {
        "T1": "Fragmented compliance/reporting controls under rising RBI scale-based regulation.",
        "T2": "Siloed, manual data architecture limiting analytics and Customer 360.",
        "T3": "Legacy LOS/LMS slowing digital lending and onboarding throughput.",
        "T4": "Manual underwriting and weak early-warning increase credit/fraud risk.",
        "T5": "Brittle partner-bank integrations and reconciliation gaps in co-lending.",
        "T6": "No production AI/GenAI pipeline despite manual, document-heavy operations.",
        "T7": "On-prem infrastructure constraining scale, resilience and cost.",
        "T8": "Reactive collections with limited predictive recovery prioritization.",
    }
    if pt in pain:
        return pain[pt]
    return f"No strong observable trigger yet for a {segment or 'NBFC'} account; nurture for emerging signals."


def reason_for_targeting(company_name: str, triggers: list[str], score: int, classification: str) -> str:
    if not triggers:
        return (f"{company_name}: no active technology trigger observed. Monitor for hiring, "
                f"co-lending, or regulatory signals before active pursuit.")
    names = ", ".join(TRIGGERS[t].name for t in triggers if t in TRIGGERS)
    return (f"{company_name} shows {classification.lower()} ({score}/100) driven by: {names}. "
            f"Pursue with the trigger-specific KPMG offering.")


def next_best_action(classification: str) -> str:
    return {
        "Immediate Opportunity": "Prepare account brief and schedule CXO outreach within 7 days.",
        "Emerging Opportunity": "Run deeper stakeholder research and a targeted transformation POV.",
        "Strategic Watchlist": "Track signals monthly; add to nurture pipeline.",
        "Low Priority": "Keep as low-touch watchlist unless new signals appear.",
    }.get(classification, "Review manually.")


# -----------------------------
# Real contact / lead extraction
# -----------------------------

def leads_from_company_row(company_name: str, row: dict[str, Any], triggers: list[str]) -> list[dict[str, Any]]:
    """Build real leads from company-provided Excel columns (Email ID, Contact Info).

    These are verified, company-published business contacts (PDF compliance
    position: only approved business + public professional info).
    """
    emails = extract_emails(first_present(row, "email"))
    phones = extract_phones(first_present(row, "phone"))
    location = str(first_present(row, "headquarters", "")).strip()
    leads: list[dict[str, Any]] = []

    for email in emails:
        person = name_from_email(email)
        leads.append({
            "name": person,
            "designation": "" if person else "Corporate / Nodal Contact",
            "email": email,
            "phone": "",
            "linkedin_url": "",
            "location": location,
            "source": "company_data_verified",
        })

    # Attach phones to first lead, else create a standalone corporate contact.
    if phones:
        if leads:
            leads[0]["phone"] = safe_join(phones, sep=" / ")
        else:
            leads.append({
                "name": "",
                "designation": "Corporate / Customer Care",
                "email": "",
                "phone": safe_join(phones, sep=" / "),
                "linkedin_url": "",
                "location": location,
                "source": "company_data_verified",
            })

    return leads


def role_placeholder_leads(company_name: str, triggers: list[str]) -> list[dict[str, Any]]:
    """Trigger-aligned target roles to pursue when no named contact exists."""
    roles: list[str] = []
    for t in triggers:
        roles.extend(TRIGGER_TARGET_ROLES.get(t, []))
    if not roles:
        roles = ["Chief Digital Officer", "Head of Technology", "Chief Data Officer"]
    seen = list(dict.fromkeys(roles))[:4]
    return [{
        "name": "",
        "designation": role,
        "email": "",
        "phone": "",
        "linkedin_url": "",
        "location": "",
        "source": "target_role_placeholder",
    } for role in seen]


def stakeholder_rows(company_name: str, primary_code: Optional[str], leads: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for lead in leads:
        designation = lead.get("designation", "")
        persona = classify_persona(designation) if designation else "Executive Sponsor"
        is_named = bool(lead.get("name"))
        has_contact = bool(lead.get("email") or lead.get("phone") or lead.get("linkedin_url"))
        relevance = 80 if is_named else (60 if lead.get("source") == "target_role_placeholder" else 50)
        accessibility = 85 if has_contact else 30
        rows.append({
            "Company Name": company_name,
            "Primary Trigger Code": primary_code or "",
            "Name": lead.get("name", ""),
            "Designation": designation,
            "Buyer Persona": persona,
            "Email": lead.get("email", ""),
            "Phone": lead.get("phone", ""),
            "LinkedIn URL": lead.get("linkedin_url", ""),
            "Location": lead.get("location", ""),
            "Seniority Level": "C-Suite" if persona == "Executive Sponsor" else "Senior Leadership",
            "Relevance Score": relevance,
            "Accessibility Score": accessibility,
            "Lead Source": lead.get("source", ""),
            "Reason For Targeting": _stakeholder_reason(persona, primary_code),
            "Suggested Outreach Angle": _outreach_angle(primary_code),
        })
    return rows


def _stakeholder_reason(persona: str, primary_code: Optional[str]) -> str:
    base = TRIGGERS[primary_code].name if primary_code in TRIGGERS else "technology modernization"
    return f"{persona} who influences {base.lower()} decisions and budget."


def _outreach_angle(primary_code: Optional[str]) -> str:
    angles = {
        "T1": "Lead with RBI scale-based regulation readiness and automated regulatory reporting.",
        "T2": "Lead with enterprise data platform / Customer 360 to unlock analytics.",
        "T3": "Lead with LOS/LMS modernization to speed digital lending onboarding.",
        "T4": "Lead with credit-risk and fraud early-warning modernization.",
        "T5": "Lead with co-lending API orchestration and reconciliation automation.",
        "T6": "Lead with a specific AI use case (AI underwriting / GenAI ops assistant).",
        "T7": "Lead with cloud migration for scale, resilience and cost.",
        "T8": "Lead with predictive collections and AI recovery prioritization.",
    }
    return angles.get(primary_code or "", "Lead with a digital readiness assessment to surface priorities.")


# -----------------------------
# OpenRouter client (insight + live web research)
# -----------------------------

class LLMClient:
    """OpenAI-compatible chat client (Groq by default; works with OpenRouter/OpenAI)."""

    def __init__(self, settings: Settings):
        self.settings = settings
        self.session = requests.Session()
        # Rotation pool (falls back to the single key). _key_index advances on 429.
        self._keys: list[str] = list(settings.llm_api_keys) or (
            [settings.llm_api_key] if settings.llm_api_key else []
        )
        self._key_index = 0

    @property
    def configured(self) -> bool:
        return bool(self._keys)

    def _current_key(self) -> str:
        return self._keys[self._key_index % len(self._keys)] if self._keys else ""

    def _rotate_key(self) -> bool:
        """Advance to the next key. Returns True if another key is available."""
        if len(self._keys) <= 1:
            return False
        self._key_index += 1
        return True

    def _chat(self, system_prompt: str, user_prompt: str, *, online: bool = False,
              json_mode: bool = True) -> dict[str, Any]:
        if not self.configured:
            return {"_error": "LLM not configured. Set GROQ_API_KEY (or LLM_API_KEY) in .env."}

        # Web-search calls use the agentic online model and skip strict JSON mode
        # (compound-style models stream tool/search output, not guaranteed JSON).
        model = self.settings.llm_online_model if online else self.settings.llm_model
        if online:
            json_mode = False

        payload: dict[str, Any] = {
            "model": model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            "temperature": self.settings.llm_temperature,
            "max_tokens": self.settings.llm_max_tokens,
        }
        if json_mode:
            payload["response_format"] = {"type": "json_object"}

        # One pass per key for rate-limit failover, plus the normal retry budget
        # for transient errors. A 429 rotates to the next key immediately.
        max_attempts = self.settings.llm_max_retries + len(self._keys)
        last_error: Optional[Exception] = None
        for attempt in range(1, max_attempts + 1):
            headers = {
                "Authorization": f"Bearer {self._current_key()}",
                "Content-Type": "application/json",
                "HTTP-Referer": "https://local.nbfc-ai-workflow",
                "X-Title": "NBFC Opportunity Intelligence",
            }
            try:
                response = self.session.post(
                    f"{self.settings.llm_base_url}/chat/completions",
                    headers=headers, json=payload,
                    timeout=self.settings.llm_timeout_seconds,
                )
                if response.status_code == 429:
                    # Failover to the next key without burning the retry budget.
                    if self._rotate_key():
                        last_error = RuntimeError(f"rate limited (429) — rotated key")
                        continue
                    raise RuntimeError(f"rate limited (429): {response.text[:200]}")
                response.raise_for_status()
                content = response.json()["choices"][0]["message"]["content"]
                return extract_json_object(content) if json_mode else {"text": content}
            except Exception as exc:
                last_error = exc
                if attempt < max_attempts:
                    time.sleep(1.5 * min(attempt, self.settings.llm_max_retries))
        return {"_error": f"{self.settings.llm_provider} request failed: {last_error}"}

    def generate_company_insight(self, company: dict[str, Any], score: int, classification: str,
                                 triggers: list[str], capability: str) -> dict[str, Any]:
        if not self.configured:
            return {"strategic_insight": "LLM not configured (set GROQ_API_KEY).", "confidence": 0}
        prompt = build_company_prompt(company, score, classification, triggers, capability)
        data = self._chat(SALES_ANALYST_SYSTEM_PROMPT, prompt, online=False)
        if data.get("_error"):
            return {"strategic_insight": data["_error"], "confidence": 0}
        return {
            "strategic_insight": str(data.get("strategic_insight") or data.get("insight") or "").strip(),
            "confidence": int(to_float(data.get("confidence")) or 0),
        }

    def research_entity(self, query: str, company_hint: str = "") -> dict[str, Any]:
        """Live web research for a person or company not present in local data.

        Uses the agentic online model (Groq compound / OpenRouter ":online") to
        search the public web. Returns structured intel + any publicly-listed
        business contact info, with source URLs. Note: on Groq's free tier the
        compound model has a low token cap and may return a rate/size error —
        this surfaces as an "_error" the UI handles gracefully.
        """
        if not self.configured:
            return {"_error": "LLM not configured (set GROQ_API_KEY) — web search unavailable."}
        user_prompt = build_research_prompt(query, company_hint)
        result = self._chat(RESEARCH_SYSTEM_PROMPT, user_prompt, online=True)
        # Online models return free text; coerce to our structured shape.
        if result.get("text"):
            return extract_json_object(result["text"]) or {"raw_response": result["text"]}
        return result


# Backwards-compatible alias (older imports / earlier code referenced this name).
OpenRouterClient = LLMClient


SALES_ANALYST_SYSTEM_PROMPT = (
    "You are an enterprise sales intelligence analyst specializing in the Indian BFSI "
    "technology consulting market for KPMG India. Transform NBFC data into qualified "
    "consulting opportunities. Do not generate generic lead lists. Focus on observable "
    "buying triggers, architectural friction, regulatory-pressure proxies, and stakeholder "
    "relevance. Never invent private phone numbers or personal emails. Always name a "
    "specific KPMG solution (e.g. co-lending API orchestration, predictive collections, "
    "data governance modernization), never a vague 'AI transformation'. Return only valid JSON."
)

RESEARCH_SYSTEM_PROMPT = (
    "You are a B2B sales research assistant for KPMG India's NBFC/BFSI practice. "
    "Search the public web and return factual, sourced intelligence about the requested "
    "company or person. Only report contact details that are PUBLICLY PUBLISHED business "
    "information (company website, press releases, regulatory filings, official directories) "
    "and include the source URL for each. Never fabricate emails or phone numbers — if you "
    "cannot find a verified detail, return an empty string and say so. Return only valid JSON."
)


def build_company_prompt(company: dict[str, Any], score: int, classification: str,
                         triggers: list[str], capability: str) -> str:
    trigger_names = ", ".join(f"{t} {TRIGGERS[t].name}" for t in triggers if t in TRIGGERS) or "none detected"
    return f"""
Analyze this NBFC as a KPMG consulting opportunity.

Company: {first_present(company, 'company_name')}
Segment/Classification: {first_present(company, 'segment')}
RBI Layer: {first_present(company, 'layer')}
AUM: {first_present(company, 'aum')}
Headquarters: {first_present(company, 'headquarters')}
Detected triggers: {trigger_names}
Recommended KPMG capability: {capability}
Deterministic score: {score}/100 ({classification})

Return exactly this JSON:
{{
  "strategic_insight": "2-3 sentence account-specific insight grounded in the detected trigger",
  "confidence": 0
}}
""".strip()


def build_research_prompt(query: str, company_hint: str) -> str:
    hint = f"\nContext / company: {company_hint}" if company_hint else ""
    return f"""
Research this entity for an NBFC sales lead and return verified, sourced public information.{hint}

Query: {query}

Return exactly this JSON:
{{
  "entity_type": "company | person",
  "name": "resolved full name",
  "company": "associated company",
  "designation": "role/title if a person",
  "summary": "3-4 sentence factual summary with what they do and any NBFC/BFSI relevance",
  "detected_triggers": ["e.g. T2 Data Modernization with the evidence"],
  "public_contacts": [
    {{"type": "email|phone|linkedin|website", "value": "...", "source_url": "https://...", "note": "business/public only"}}
  ],
  "recommended_kpmg_angle": "specific KPMG offering to pitch",
  "sources": ["https://...", "https://..."],
  "confidence": 0
}}
If a detail cannot be verified from a public source, use an empty string and lower confidence.
""".strip()


# -----------------------------
# Airtable and n8n (optional)
# -----------------------------

class AirtableClient:
    def __init__(self, settings: Settings):
        self.settings = settings
        self.session = requests.Session()
        self.base_url = "https://api.airtable.com/v0"

    @property
    def configured(self) -> bool:
        return bool(self.settings.airtable_api_key and self.settings.airtable_base_id)

    def upsert_company(self, fields: dict[str, Any]) -> str:
        if not self.configured:
            return "not_configured"
        company_name = str(fields.get("Company Name") or "").strip()
        if not company_name:
            return "failed_missing_company_name"
        record_id = self._find_record(company_name)
        if record_id:
            self._request("PATCH", f"{self._table_url()}/{record_id}", json={"fields": clean_airtable_fields(fields)})
            return "updated"
        self._request("POST", self._table_url(), json={"fields": clean_airtable_fields(fields)})
        return "created"

    def _find_record(self, company_name: str) -> Optional[str]:
        escaped = company_name.replace("'", "\\'")
        response = self._request(
            "GET", self._table_url(),
            params={"filterByFormula": f"{{Company Name}}='{escaped}'", "maxRecords": 1},
        )
        records = response.get("records", [])
        return records[0].get("id") if records else None

    def _request(self, method: str, url: str, **kwargs: Any) -> dict[str, Any]:
        headers = kwargs.pop("headers", {})
        headers.update({
            "Authorization": f"Bearer {self.settings.airtable_api_key}",
            "Content-Type": "application/json",
        })
        response = self.session.request(method, url, headers=headers, timeout=45, **kwargs)
        response.raise_for_status()
        return response.json()

    def _table_url(self) -> str:
        table = requests.utils.quote(self.settings.airtable_companies_table, safe="")
        return f"{self.base_url}/{self.settings.airtable_base_id}/{table}"


def clean_airtable_fields(fields: dict[str, Any]) -> dict[str, Any]:
    cleaned: dict[str, Any] = {}
    for key, value in fields.items():
        if value is None:
            continue
        if isinstance(value, float) and pd.isna(value):
            continue
        if isinstance(value, (list, dict)):
            cleaned[key] = json.dumps(value, ensure_ascii=False)
        else:
            cleaned[key] = value
    return cleaned


class N8NClient:
    def __init__(self, settings: Settings):
        self.settings = settings
        self.session = requests.Session()

    @property
    def configured(self) -> bool:
        return bool(self.settings.n8n_webhook_url)

    def trigger_completion(self, payload: dict[str, Any]) -> str:
        if not self.configured:
            return "not_configured"
        response = self.session.post(self.settings.n8n_webhook_url, json=payload, timeout=45)
        response.raise_for_status()
        return "sent"


# -----------------------------
# Core analysis (single company) — shared by CLI and Streamlit
# -----------------------------

def analyze_company(row: dict[str, Any], openrouter: Optional[OpenRouterClient] = None,
                    use_ai_insight: bool = True) -> dict[str, Any]:
    """Run the full PDF framework on one company row. Returns a dict with
    company-level output + stakeholder rows. No external sync side effects."""
    company_name = str(first_present(row, "company_name", "Unknown NBFC")).strip()
    segment = str(first_present(row, "segment", "")).strip()
    layer = str(first_present(row, "layer", "")).strip()
    aum = to_float(first_present(row, "aum", None))

    text_blobs = [segment, layer, str(first_present(row, "company_name", "")),
                  str(row.get("_web_signals", ""))]
    triggers, signals = detect_triggers(text_blobs, segment)
    primary_code = primary_trigger(triggers)

    # Real leads from the company row, then trigger-aligned role placeholders.
    real_leads = leads_from_company_row(company_name, row, triggers)
    named_leads = sum(1 for l in real_leads if l.get("name"))
    leads = list(real_leads)
    if not any(l.get("name") for l in leads):
        leads += role_placeholder_leads(company_name, triggers)
    role_only = sum(1 for l in leads if l.get("source") == "target_role_placeholder")

    web_signals = bool(str(row.get("_web_signals", "")).strip())
    intent = trigger_intent_score(triggers, len(signals), web_signals)
    tech = tech_stack_friction_score(len(signals), web_signals)
    regulatory = regulatory_pressure_proxy(layer, aum, segment)
    persona_acc = persona_accessibility_score(named_leads, role_only)
    score = composite_opportunity_score(intent, tech, regulatory, persona_acc)

    has_trigger = bool(triggers)
    has_stakeholder = any(l.get("name") and (l.get("email") or l.get("phone")) for l in leads)
    classification = classify_opportunity(score, has_trigger, has_stakeholder)
    tier = classify_tier(aum, company_name)
    capability = capability_for(triggers)

    insight = ""
    confidence = 0
    if use_ai_insight and openrouter and openrouter.configured:
        ai = openrouter.generate_company_insight(row, score, classification, triggers, capability)
        insight = ai.get("strategic_insight", "")
        confidence = ai.get("confidence", 0)

    stk_rows = stakeholder_rows(company_name, primary_code, leads)

    company_out = {
        "Company Name": company_name,
        "NBFC Segment": segment,
        "RBI Layer": layer,
        "Tier": tier,
        "Headquarters": first_present(row, "headquarters"),
        "AUM": first_present(row, "aum"),
        "Website": first_present(row, "website"),
        "Employee Count": first_present(row, "employee_count"),
        "Opportunity Score": score,
        "Opportunity Classification": classification,
        "Score: Trigger Intent": intent,
        "Score: Tech Stack Friction": tech,
        "Score: Regulatory Pressure": regulatory,
        "Score: Persona Accessibility": persona_acc,
        "Primary Trigger Code": primary_code or "",
        "Primary Technical Trigger": TRIGGERS[primary_code].name if primary_code in TRIGGERS else "None detected",
        "All Detected Triggers": safe_join(f"{t}:{TRIGGERS[t].name}" for t in triggers),
        "Detected Signals": safe_join(signals),
        "Technology Pain Point": technology_pain_point(triggers, segment),
        "Recommended Consulting Offering": capability,
        "Estimated Deal Band": deal_band_for(triggers),
        "Reason For Targeting": reason_for_targeting(company_name, triggers, score, classification),
        "Next Best Action": next_best_action(classification),
        "AI Strategic Insight": insight,
        "AI Confidence": confidence,
        "Lead Count": sum(1 for l in leads if l.get("name") or l.get("email") or l.get("phone") or l.get("designation")),
        "Lead Names": safe_join(l.get("name") for l in leads),
        "Lead Designations": safe_join(l.get("designation") for l in leads),
        "Lead Emails": safe_join(l.get("email") for l in leads),
        "Lead Phone Numbers": safe_join(l.get("phone") for l in leads),
        "Lead Source": safe_join(l.get("source") for l in leads),
        "Airtable Sync Status": "not_attempted",
        "n8n Workflow Status": "not_attempted",
        "Processing Errors": "",
    }
    return {"company": company_out, "stakeholders": stk_rows, "leads": leads}


# -----------------------------
# Workflow (batch)
# -----------------------------

class NBFCOpportunityWorkflow:
    def __init__(self, settings: Settings):
        self.settings = settings
        self.openrouter = OpenRouterClient(settings)
        self.airtable = AirtableClient(settings)
        self.n8n = N8NClient(settings)

    def run(self, input_path: Path, output_path: Path, limit: Optional[int] = None,
            use_ai_insight: bool = True, sync_airtable: bool = True,
            trigger_n8n: bool = True) -> pd.DataFrame:
        if not input_path.exists():
            raise FileNotFoundError(f"Input Excel file not found: {input_path}")

        df = pd.read_excel(input_path)
        rows = df.to_dict("records")
        if limit is not None:
            rows = rows[:limit]

        company_rows: list[dict[str, Any]] = []
        stakeholder_all: list[dict[str, Any]] = []
        workflow_errors: list[str] = []

        print(f"Processing {len(rows)} NBFC companies with {self.settings.llm_provider} model: {self.settings.llm_model}")
        if use_ai_insight and not self.openrouter.configured:
            print("  ! LLM API key not set — AI insight columns will be blank.")

        for index, row in enumerate(rows, start=1):
            result = analyze_company(row, self.openrouter, use_ai_insight=use_ai_insight)
            company_out = result["company"]
            row_errors: list[str] = []

            if company_out["AI Strategic Insight"].endswith("request failed") or "not configured" in company_out["AI Strategic Insight"] or "request failed:" in company_out["AI Strategic Insight"]:
                row_errors.append(company_out["AI Strategic Insight"])

            print(f"[{index}/{len(rows)}] {company_out['Company Name']} -> "
                  f"{company_out['Opportunity Classification']} ({company_out['Opportunity Score']}/100) "
                  f"[{company_out['Primary Trigger Code'] or 'no trigger'}]")

            if sync_airtable:
                try:
                    company_out["Airtable Sync Status"] = self.airtable.upsert_company(company_out)
                except Exception as exc:
                    company_out["Airtable Sync Status"] = "failed"
                    row_errors.append(f"Airtable sync failed: {exc}")

            company_out["Processing Errors"] = safe_join(row_errors)
            workflow_errors.extend(f"{company_out['Company Name']}: {e}" for e in row_errors)
            company_rows.append(company_out)
            stakeholder_all.extend(result["stakeholders"])

        company_df = pd.DataFrame(company_rows)
        for col in FINAL_COLUMNS:
            if col not in company_df.columns:
                company_df[col] = ""
        company_df = company_df[FINAL_COLUMNS]

        stakeholder_df = pd.DataFrame(stakeholder_all)
        if not stakeholder_df.empty:
            for col in STAKEHOLDER_COLUMNS:
                if col not in stakeholder_df.columns:
                    stakeholder_df[col] = ""
            stakeholder_df = stakeholder_df[STAKEHOLDER_COLUMNS]

        n8n_status = "not_attempted"
        if trigger_n8n:
            try:
                n8n_status = self.n8n.trigger_completion({
                    "event": "nbfc_opportunity_workflow_completed",
                    "companies_processed": len(company_df),
                    "output_path": str(output_path),
                    "immediate_opportunities": int((company_df["Opportunity Classification"] == "Immediate Opportunity").sum()),
                    "emerging_opportunities": int((company_df["Opportunity Classification"] == "Emerging Opportunity").sum()),
                    "errors": workflow_errors,
                })
            except Exception as exc:
                n8n_status = "failed"
                workflow_errors.append(f"n8n handoff failed: {exc}")
        company_df["n8n Workflow Status"] = n8n_status

        write_excel_report(company_df, stakeholder_df, output_path)
        print(f"Final Excel report written to: {output_path}")
        return company_df


def write_excel_report(company_df: pd.DataFrame, stakeholder_df: pd.DataFrame, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        company_df.to_excel(writer, sheet_name="Company Intelligence", index=False)
        if stakeholder_df is not None and not stakeholder_df.empty:
            stakeholder_df.to_excel(writer, sheet_name="Stakeholder Leads", index=False)

        summary = pd.DataFrame([
            {"Metric": "Companies Processed", "Value": len(company_df)},
            {"Metric": "Immediate Opportunities", "Value": int((company_df["Opportunity Classification"] == "Immediate Opportunity").sum())},
            {"Metric": "Emerging Opportunities", "Value": int((company_df["Opportunity Classification"] == "Emerging Opportunity").sum())},
            {"Metric": "Strategic Watchlist", "Value": int((company_df["Opportunity Classification"] == "Strategic Watchlist").sum())},
            {"Metric": "Average Opportunity Score", "Value": round(float(company_df["Opportunity Score"].mean()), 2) if len(company_df) else 0},
            {"Metric": "Companies With a Detected Trigger", "Value": int((company_df["Primary Trigger Code"] != "").sum())},
            {"Metric": "Total Stakeholder Leads", "Value": len(stakeholder_df) if stakeholder_df is not None else 0},
        ])
        summary.to_excel(writer, sheet_name="Summary", index=False)

        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            for column_cells in worksheet.columns:
                header = str(column_cells[0].value or "")
                max_length = max(len(str(cell.value or "")) for cell in column_cells[:100])
                worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, len(header) + 2), 60)


# -----------------------------
# Search (single person/company) — used by Streamlit search bar + CLI
# -----------------------------

def find_in_local_data(query: str, input_path: Optional[Path]) -> list[dict[str, Any]]:
    """Look up a company (or a person via email/contact columns) in the input Excel."""
    if not input_path or not Path(input_path).exists():
        return []
    df = pd.read_excel(input_path)
    q = query.strip().lower()
    qkey = normalize_company_key(query)
    matches: list[dict[str, Any]] = []
    for row in df.to_dict("records"):
        name = str(first_present(row, "company_name", "")).strip()
        blob = " ".join(str(v) for v in row.values()).lower()
        if (qkey and qkey in normalize_company_key(name)) or (q and q in blob):
            matches.append(row)
    return matches


def search_entity(query: str, settings: Settings, input_path: Optional[Path] = None,
                  use_web: bool = True) -> dict[str, Any]:
    """Find a company/person. Local data first; fall back to live web research.

    Returns {"source": "...", "local": [analyzed...], "web": {...}}.
    """
    out: dict[str, Any] = {"query": query, "local": [], "web": None, "source": "none"}
    local_rows = find_in_local_data(query, input_path)
    openrouter = OpenRouterClient(settings)

    if local_rows:
        out["source"] = "local_data"
        for row in local_rows[:5]:
            out["local"].append(analyze_company(row, openrouter, use_ai_insight=False))

    if use_web and (not local_rows or len(local_rows) == 0):
        web = openrouter.research_entity(query)
        out["web"] = web
        out["source"] = "web_research" if not web.get("_error") else "web_unavailable"
    return out


# -----------------------------
# CLI
# -----------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="NBFC AI Opportunity Intelligence (KPMG BFSI framework)")
    parser.add_argument("--input", type=Path, help="Input Excel file containing NBFC companies")
    parser.add_argument("--output", default=Path("Final_NBFC_AI_Report.xlsx"), type=Path, help="Output Excel report path")
    parser.add_argument("--limit", type=int, default=None, help="Limit companies (for testing)")
    parser.add_argument("--search", type=str, default=None, help="Search a person/company (local data + web)")
    parser.add_argument("--no-ai-insight", action="store_true", help="Skip OpenRouter AI insight calls")
    parser.add_argument("--no-web", action="store_true", help="Disable live web research for --search")
    parser.add_argument("--no-airtable", action="store_true", help="Disable Airtable sync")
    parser.add_argument("--no-n8n", action="store_true", help="Disable n8n webhook")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    settings = Settings.from_env()

    if args.search:
        result = search_entity(args.search, settings, input_path=args.input, use_web=not args.no_web)
        print(json.dumps(result, indent=2, ensure_ascii=False, default=str))
        return

    if not args.input:
        raise SystemExit("Provide --input <NBFC excel> for batch mode, or --search '<query>' to look up an entity.")

    workflow = NBFCOpportunityWorkflow(settings)
    workflow.run(
        input_path=args.input,
        output_path=args.output,
        limit=args.limit,
        use_ai_insight=not args.no_ai_insight,
        sync_airtable=not args.no_airtable,
        trigger_n8n=not args.no_n8n,
    )


if __name__ == "__main__":
    main()
