"""Domus budget app — Streamlit. Layout and levy math follow Domus Excel packs."""

from __future__ import annotations

import copy
import html
import json
import os
import re
import urllib.request
import zipfile
from io import BytesIO
from pathlib import Path

from meeting_deck import render_meeting_html

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt
from lxml import etree

st.set_page_config(page_title="Domus Budget", layout="wide", initial_sidebar_state="expanded")

NOW_YEAR = 2026
PLAN_BASE = 2025
PLAN_SLOTS = 12
YELLOW, NAVY, BLUE, RED, TOTAL, SECTION = "FFFF99", "1F4E79", "0000FF", "FFC7CE", "D9E2F3", "2E75B6"
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
MONEY = '#,##0.00;(#,##0.00);0.00'


def uid() -> str:
    import random, string
    return "".join(random.choices(string.ascii_lowercase + string.digits, k=8))


def money(n: float) -> str:
    return f"R {n:,.2f}"


def cents_text(n) -> str:
    """100000.00 is written 100 000,00 so a later paste does not turn it into 10 000 000."""
    try:
        cents = int(round(abs(float(n or 0)) * 100))
    except (TypeError, ValueError):
        cents = 0
    whole, frac = divmod(cents, 100)
    body = f"{whole:,}".replace(",", " ")
    sign = "-" if float(n or 0) < 0 else ""
    return f"{sign}{body},{frac:02d}"


def pct_from_amounts(actual: float, yearly: float) -> float:
    """% increase from last year’s actual to this year’s budgeted yearly."""
    a = float(actual or 0)
    y = float(yearly or 0)
    if a < 0.5:
        return 0.0
    return (y / a) * 100.0 - 100.0


def clean_note(v) -> str:
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s.lower() in ("nan", "none", "nat", "<na>"):
        return ""
    return s


def cell_float(v) -> float:
    if v is None:
        return 0.0
    try:
        if pd.isna(v):
            return 0.0
    except (TypeError, ValueError):
        return 0.0
    if isinstance(v, str):
        n = num(v)
        return 0.0 if n is None else float(n)
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def norm(s: str) -> str:
    s = str(s or "").lower()
    s = re.sub(r"[–—-]", " ", s)
    s = re.sub(r"[^a-z0-9/& ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _same_job(a: str, b: str) -> bool:
    def key(s):
        s = norm(s).replace("aluminium", "aluminum").replace("jetties", "jetty")
        s = s.replace("staircases", "staircase").replace("stair case", "staircase")
        return s
    na, nb = key(a), key(b)
    if not na or not nb:
        return False
    if na == nb or na in nb or nb in na:
        return True
    stop = {"the", "and", "for", "from", "with", "project", "projects", "phase", "water", "plant"}
    ta = {w for w in na.split() if len(w) > 3 and w not in stop}
    tb = {w for w in nb.split() if len(w) > 3 and w not in stop}
    if not ta or not tb:
        return False
    return len(ta & tb) / max(len(ta), len(tb)) >= 0.6


def refresh_special(state: dict, fill_only: bool = False) -> int:
    """Add 2026 and 2027 plan lines. Never drop a line the user already typed."""
    existing_list = list((state.get("sections") or {}).get("special") or [])
    existing = {}
    for r in existing_list:
        key = norm(r.get("desc") or "")
        if key:
            existing[key] = r
    wcu = [src for src in (state.get("wcu_rows") or []) if src.get("section") == "special"]

    def spend_for(desc: str):
        for src in wcu:
            src_name = src.get("desc") or ""
            if norm(desc) == norm(src_name) or _same_job(desc, src_name):
                return src
        return {}

    rows = []
    seen = set()
    for old in existing_list:
        desc = str(old.get("desc") or "").strip()
        if not desc or re.fullmatch(r"special project \d+|maintenance project \d+", norm(desc)):
            continue
        rows.append(old)
        seen.add(norm(desc))
    auto = f"{budget_plan_year(state)} is the budget year. The year before it is the actual year. A later year stays on the plan only."
    for p in state.get("ymp") or []:
        desc = str(p.get("desc") or "").strip()
        if not desc or _plan_header_word(desc):
            continue
        if re.search(r"\b(total|subtotal|sub-total|grand total)\b", desc, re.I):
            continue
        years = (list(p.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
        this_year = plan_amount(years, budget_plan_year(state) - 1)
        nxt = plan_amount(years, budget_plan_year(state))
        added = (p.get("note") or "") == "Added on 10-year projects"
        src = spend_for(desc) or {}
        if norm(desc) in seen:
            old = existing.get(norm(desc)) or {}
            if float(src.get("actual") or 0) > 0.5 and float(old.get("actual") or 0) < 0.5:
                old["actual"] = float(src["actual"])
            if float(src.get("budget") or 0) > 0.5 and float(old.get("this_budget") or 0) < 0.5 and "actual_budget" not in old:
                old["this_budget"] = float(src["budget"])
            if not fill_only:
                if nxt > 0.5:
                    old["yearly"] = nxt
                if this_year > 0.5 and float(old.get("this_budget") or 0) < 0.5 and "actual_budget" not in old:
                    old["this_budget"] = this_year
            continue
        if this_year < 0.5 and nxt < 0.5 and not added:
            continue
        src = spend_for(desc) or {}
        note = str(p.get("note") or "").strip()
        if not note or note == "Added on 10-year projects":
            note = auto
        rec = row(desc, note)
        rec["manual"] = added
        rec["actual"] = float(src.get("actual") or 0)
        rec["this_budget"] = float(src.get("budget") or 0) or this_year
        rec["yearly"] = nxt
        rec["gl"] = src.get("gl") or ""
        rows.append(rec)
        seen.add(norm(desc))
    if rows:
        state.setdefault("sections", {})["special"] = rows
    return len(rows)


def replace_plan(state: dict, projects: list) -> int:
    """A new plan replaces the old one. Projects that are not on it are removed."""
    state["ymp"] = [p for p in projects if (p.get("desc") or "").strip()]
    straighten_plan(state)
    names = {norm(p.get("desc") or "") for p in state["ymp"]}
    by_name = {norm(p.get("desc") or ""): p for p in state["ymp"]}
    special = []
    for r in (state.get("sections") or {}).get("special") or []:
        key = norm(r.get("desc") or "")
        if key not in names:
            continue
        years = (list((by_name[key].get("years") or [])) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
        r["this_budget"] = plan_amount(years, budget_plan_year(state) - 1)
        r["yearly"] = plan_amount(years, budget_plan_year(state))
        special.append(r)
    state.setdefault("sections", {})["special"] = special
    return refresh_special(state)


def apply_reserve_actuals(state: dict, extracted: list) -> int:
    """Fill Budgeted and Spent on reserve jobs only. Do not touch expenditure."""
    specials = state.setdefault("sections", {}).setdefault("special", [])
    plan = state.get("ymp") or []
    n = 0
    for src in extracted or []:
        desc = str(src.get("desc") or "").strip()
        if not desc or re.search(r"\b(total|subtotal|sub-total|grand total)\b", desc, re.I):
            continue
        tagged = src.get("section") == "special" or section_for(desc) == "special"
        plan_hit = next((
            p for p in plan
            if norm(p.get("desc") or "") == norm(desc) or _same_job(p.get("desc") or "", desc)
        ), None)
        spec_hit = next((
            it for it in specials
            if norm(it.get("desc") or "") == norm(desc) or _same_job(it.get("desc") or "", desc)
        ), None)
        if not tagged and plan_hit is None and spec_hit is None:
            continue
        hit = spec_hit
        if hit is None:
            name = (plan_hit or {}).get("desc") or desc
            hit = row(name, "From the reserve actual-vs-budget file. Spent is what was paid.")
            specials.append(hit)
        spent = abs(float(src.get("actual") or 0))
        bud = abs(float(src.get("budget") or 0))
        if spent < 0.5 and bud < 0.5:
            continue
        hit["actual"] = spent
        hit["actual_budget"] = bud
        n += 1
    return n


def seed_plan_from_special(state: dict) -> int:
    """If the 10-year plan has no Year 1 yet, use the Special Projects that came from Actual vs Budget."""
    already = 0.0
    for p in state.get("ymp") or []:
        years = p.get("years") or []
        already += float(years[0] or 0) if years else 0.0
    if already > 0.5:
        return 0
    projects = []
    for r in (state.get("sections") or {}).get("special") or []:
        desc = str(r.get("desc") or "").strip()
        amt = float(r.get("yearly") or 0)
        if amt < 0.5:
            amt = float(r.get("actual") or 0)
        if not desc or amt < 0.5 or re.fullmatch(r"special project \d+|maintenance project \d+", norm(desc)):
            continue
        projects.append({
            "desc": desc,
            "first_cycle": "",
            "freq": "",
            "estimate": 0.0,
            "years": [amt] + [0.0] * 9,
        })
    if not projects:
        return 0
    state["ymp"] = projects
    return len(projects)


def row(desc: str, note: str = "") -> dict:
    return {
        "id": uid(), "desc": desc, "actual": 0.0, "pct": 0.0, "yearly": 0.0,
        "insurance": 0.0, "owner_recovery": 0.0, "note": note, "is_recovery": False,
        "reduces_levy": False, "claim_against": "", "goes_to": "", "edit_mode": "pct", "reserve_pays": False, "gl": "",
    }


def default_sections() -> dict:
    return {
        "levy": [
            row("Ordinary Levies", "Admin levy. Does not include estate/HOA pass-throughs or insurance billed on its own PQ column."),
            row("Reserve Fund Contribution", "Type the yearly amount, or use 15% of ordinary."),
            row("CSOS Levy (Income)", "This complex’s own CSOS. Not the master-estate CSOS."),
            row("Insurance billed to owners", "Own column on the owner invoice. Leave 0 if insurance stays inside the ordinary levy."),
            row("Levy - Boathouse"),
            row("Levy - Boatport"),
            row("Special Levy"),
        ],
        "other": [
            row("Interest on Arrear Levies", "Usually not budgeted (do not rely on arrears)."),
            row("Investment Income"),
            row("Penalty Income"),
            row("Eskom / Electricity meters fixed charge", "Only if this complex bills a fixed charge."),
            row("Communal electricity recovered"),
            row("Rental Income"),
            row("Garage Rental Income"),
            row("Gate Registration / Services"),
            row("Clubhouse Rental"),
        ],
        "hoa_income": [
            row("Estate / HOA Levies recovered", "Master-estate levy billed to owners on the PQ. Not ordinary."),
            row("Estate / HOA CSOS recovered", "Master-estate CSOS. Own PQ column."),
        ],
        "hoa_expense": [
            row("Estate / HOA Levies paid", "Paid to the master estate. Not in ordinary."),
            row("Estate / HOA CSOS paid", "Master-estate CSOS paid. Not in ordinary."),
        ],
        "recoveries_other": [
            row("Insurance claims recovered", "Leave Comes off blank if the payout is already on the repair line. Otherwise pick that repair. Do not do both."),
            row("Legal Fees Recovered", "Pick Legal Expense. The legal bill stays on Expenditure, and this amount comes off it."),
            row("Charged to an owner", "We paid for the repair, then invoiced the owner. Example: a broken window. Pick the repair line this pays."),
        ],
        "municipal": [
            row("Electricity"),
            row("Water"),
            row("Sewerage"),
            row("Refuse Removal"),
            row("Rates / Property Tax"),
        ],
        "expenditure": [
            row("Accounting Fees"), row("Audit Fees"), row("Bank Charges"),
            row("CSOS Levies (Expense)"), row("Insurance"), row("Management Fees"),
            row("Legal Expense"), row("Security / Guarding"), row("Cleaning Materials"),
            row("Computer Expenses"), row("Printing and Stationery"),
            row("Telephone and Internet"), row("Meeting Expenses"),
            row("Health & Safety"), row("Protective Clothing"),
            row("Office / General Expenses"), row("Property Valuation"),
            row("Garden service (contract)"), row("Motor Vehicle Expense"),
        ],
        "rm": [
            row("Electrical"), row("Fire Equipment"), row("General Building"),
            row("Plumbing / Sewerage"), row("Gate & Intercom"), row("Garden Expenses"),
            row("Roofs & Gutters"), row("Painting / Waterproofing"), row("Pool"),
            row("Electric Fence"), row("CCTV"), row("Paving / Roadways"),
            row("Lifts"), row("Equipment Repairs"), row("Other R&M"),
        ],
        "personnel": [
            row("Salaries & Wages"), row("Casual / Relief Wages"), row("PAYE / UIF"),
            row("Travel"), row("Bonuses & Overtime"), row("WCA / COIDA"),
            row("Pension / Provident Fund"), row("Staff Welfare"), row("Caretaker Fees"),
        ],
        "tax": [row("Taxation Payable", "Based on taxable investment income. Do not leave this blank if the FS has tax.")],
        "special": [
            row("Maintenance project 1"), row("Maintenance project 2"), row("Maintenance project 3"),
        ],
        "projects": [
            row("Special project"),
        ],
        "fixed": [
            row("Prepaid meters estimate (monthly)"),
            row("Eskom fixed charge (monthly)"),
            row("Communal charge (monthly)"),
        ],
    }


def is_muni_recovery(desc: str, flag: bool = False) -> bool:
    """Any municipal line with 'recovered' or 'Less:' is subtracted. The name need not say water or electricity."""
    d = (desc or "").lower()
    if "recover" in d or d.startswith("less:"):
        return True
    return False


def net_of(r: dict) -> float:
    y = float(r.get("yearly") or 0)
    ins = float(r.get("insurance") or 0)
    own = float(r.get("owner_recovery") or 0)
    if r.get("is_recovery"):
        return -abs(y)
    # Payout or owner recovery reduces that line. It is not income, and it must not drive the levy negative.
    return max(0.0, y - ins - own)


def sum_net(items: list) -> float:
    return sum(net_of(r) for r in items)


def _link_key(s: str) -> str:
    """Same cost even if one name says & and the other says and."""
    s = norm(s).replace("&", " and ")
    return re.sub(r"\s+", " ", s).strip()


TOTAL_EXPENSE_CLAIM = "Budgeted yearly — total expenses"


def is_total_expense_claim(name: str) -> bool:
    n = norm(name)
    return n in (
        norm(TOTAL_EXPENSE_CLAIM),
        "budgeted yearly total expenses",
        "total expenses",
        "total expense",
    )


def claim_off_amount(r: dict) -> float:
    """What comes off the expense total. A typed budget wins. Otherwise the claim received."""
    yearly = abs(float(r.get("yearly") or 0))
    if yearly > 0.5:
        return yearly
    return abs(float(r.get("actual") or 0))


def total_expense_recoveries(state: dict) -> list:
    """Recoveries that come off the whole expense total in the levy, not one line."""
    out = []
    for r in (state.get("sections") or {}).get("recoveries_other") or []:
        if not is_total_expense_claim(r.get("claim_against") or ""):
            continue
        if claim_off_amount(r) < 0.5:
            continue
        out.append(r)
    return out


def claims_for_cost(state: dict, desc: str) -> list:
    """Recovery-income lines that pay this cost. A close name still counts."""
    if is_total_expense_claim(desc):
        return []
    target = _link_key(desc)
    if not target:
        return []
    exact = []
    loose = []
    for r in (state.get("sections") or {}).get("recoveries_other") or []:
        against = (r.get("claim_against") or "").strip()
        if not against or is_total_expense_claim(against):
            continue
        if _link_key(against) == target:
            exact.append(r)
        elif _same_job(against, desc):
            loose.append(r)
    if exact:
        return exact
    costs = []
    for key in ("expenditure", "rm", "personnel", "tax"):
        for it in (state.get("sections") or {}).get(key) or []:
            name = (it.get("desc") or "").strip()
            if name:
                costs.append(name)
    out = []
    for r in loose:
        matches = [c for c in costs if _same_job(r.get("claim_against") or "", c)]
        if len(matches) == 1 and _link_key(matches[0]) == target:
            out.append(r)
    return out


def claims_against(state: dict) -> dict:
    """Yearly rands in Claims, keyed by the cost line they pay."""
    out: dict[str, float] = {}
    for r in (state.get("sections") or {}).get("recoveries_other") or []:
        target = norm(r.get("claim_against") or "")
        amt = abs(float(r.get("yearly") or 0))
        if not target or amt < 0.5:
            continue
        out[target] = out.get(target, 0.0) + amt
    return out


def cost_net(state: dict, r: dict) -> float:
    """What this cost adds before the reserve's share. Recoveries do not reduce the new budget."""
    return max(0.0, net_of(r))


def income_used(state: dict) -> float:
    """Levy lines and other income do not reduce the ordinary levy."""
    return 0.0


def goes_to_municipal(item: dict) -> bool:
    """True when this levy was raised to pay the city bill."""
    dest = norm(item.get("goes_to") or "")
    return dest in ("municipal", "municipal charges", "city bill")


def municipal_from_special(state: dict) -> float:
    """A levy is not taken off the city bill. Only a recovery does that."""
    return 0.0


def goes_to_reserve(item: dict, state: dict) -> bool:
    """True when this levy was collected for the reserve, even if WeConnectU filed it somewhere else."""
    dest = norm(item.get("goes_to") or "")
    if not dest or "stay" in dest or "invoice" in dest:
        return False
    if dest.startswith("reserve"):
        return True
    for key in ("special",):
        for r in (state.get("sections") or {}).get(key) or []:
            if norm(r.get("desc") or "") == dest:
                return True
    for p in state.get("ymp") or []:
        if norm(p.get("desc") or "") == dest:
            return True
    return False


def goes_to_options(state: dict) -> list:
    opts = ["— stays on the invoice —", "Reserve fund", "Municipal"]
    seen = {"reserve fund", "municipal"}
    for key in ("special", "expenditure", "rm"):
        for r in (state.get("sections") or {}).get(key) or []:
            name = (r.get("desc") or "").strip()
            key_n = norm(name)
            if not name or key_n in seen or len(key_n) < 3:
                continue
            if key_n in ("thornhill body corporate", "10 year maintenance plan"):
                continue
            seen.add(key_n)
            opts.append(name)
    return opts


def levy_line_can_reduce(desc: str) -> bool:
    """Ordinary levies, the reserve levy and CSOS are the levy. They cannot reduce it."""
    if family(desc or "") in ("ordinary", "reserve", "csos_inc"):
        return False
    if is_own_scheme_csos(desc or ""):
        return False
    return True


def funded_by_reserve(state: dict, r: dict) -> float:
    """Rand the reserve pays. A part is allowed. An old Yes tick means the whole line."""
    amt = float(r.get("reserve_funded") or 0)
    if amt > 0.5:
        return amt
    if r.get("reserve_pays"):
        return cost_net(state, r)
    return 0.0


def reserve_paid_already(state: dict, r: dict) -> float:
    """Paid from the reserve this year. Budgeted yearly is 0, so it is not next year's reserve."""
    funded = funded_by_reserve(state, r)
    if funded < 0.5 or abs(float(r.get("yearly") or 0)) > 0.5:
        return 0.0
    return funded


def reserve_funded_next(state: dict, r: dict) -> float:
    """Reserve payment in the new budget. A line with no budget stays in the year already paid."""
    if abs(float(r.get("yearly") or 0)) < 0.5:
        return 0.0
    return funded_by_reserve(state, r)


def cost_for_levy(state: dict, r: dict) -> float:
    """What this cost adds to the ordinary levy after the reserve's share."""
    return max(0.0, cost_net(state, r) - funded_by_reserve(state, r))


def other_income_yearly(state: dict) -> float:
    """Tax looks at other income only. Levies are not taxed."""
    return sum(max(0.0, float(r.get("yearly") or 0)) for r in (state.get("sections") or {}).get("other") or [])


def is_tax_account(desc: str) -> bool:
    """A real tax line. The levy explanation mentions tax, and must not become a cost."""
    d = (desc or "").strip().lower()
    if not d or d.startswith("ordinary lev") or "minus income" in d or len(d) > 80:
        return False
    return bool(re.search(r"\b(income tax|taxation|tax payable|tax expense)\b", d))


def calculated_tax(state: dict) -> float:
    """First R50,000 of other income is free. The rest at 27%. Levies are not included."""
    return estimate_income_tax(state)[1]


def insurance_on_pq(state: dict) -> bool:
    return state.get("insurance_mode") == "pq"


def insurance_expense_amount(state: dict) -> float:
    total = 0.0
    for r in state["sections"].get("expenditure") or []:
        if family(r.get("desc") or "") == "insurance":
            total += net_of(r)
    return total


def is_ins_bill_line(desc: str) -> bool:
    f = family(desc or "")
    if f == "ins_bill":
        return True
    return bool(re.search(r"insurance recovered|levy\s*[-–]\s*insurance", desc or "", re.I))


def insurance_bill_amount(state: dict) -> float:
    """What we put on the owner invoice when insurance is extra."""
    typed = float(state.get("insurance_bill_yearly") or 0)
    if typed > 0.5:
        return typed
    for r in state["sections"].get("levy") or []:
        if is_ins_bill_line(r.get("desc") or "") and float(r.get("yearly") or 0) > 0.5:
            return float(r["yearly"])
    return insurance_expense_amount(state)


def equal_charge_keys(desc: str) -> set:
    d = (desc or "").lower()
    keys = set()
    if "eskom" in d or ("fixed" in d and "electr" in d):
        keys.add("eskom")
    if "communal" in d:
        keys.add("communal")
    if "prepaid" in d and "meter" in d:
        keys.add("prepaid")
    return keys


_CHARGE_STOP = {
    "service", "services", "fixed", "monthly", "charge", "charges", "fee", "fees",
    "levy", "from", "less", "owner", "owners", "additional", "item", "the", "and",
    "recovery", "recovered", "recoveries", "invoice", "complex", "general", "with",
}


def charge_words(desc: str) -> set:
    d = re.sub(r"recover(?:y|ed|ies)?", " ", (desc or "").lower())
    words = {w for w in re.findall(r"[a-z][a-z]+", d) if w not in _CHARGE_STOP and len(w) > 3}
    if "waste" in words or "rubbish" in words:
        words.add("refuse")
    if "gardening" in words:
        words.add("garden")
    return words


def _garden_repair(desc: str) -> bool:
    d = (desc or "").lower()
    return bool(re.search(r"garden", d) and re.search(r"expense|repair|general", d) and "service" not in d)


def _has_garden_contract(state: dict) -> bool:
    for key in ("expenditure", "rm"):
        for r in (state.get("sections") or {}).get(key) or []:
            d = (r.get("desc") or "").lower()
            if "garden" in d and re.search(r"service|contract", d):
                return True
    return False


def fixed_matches(cost_desc: str, fixed_desc: str, state: dict | None = None) -> bool:
    """True when this cost is the one owners pay as that fixed invoice line."""
    if _garden_repair(cost_desc) and state is not None and _has_garden_contract(state):
        return False
    if equal_charge_keys(cost_desc) & equal_charge_keys(fixed_desc):
        return True
    return bool(charge_words(cost_desc) & charge_words(fixed_desc))


def matching_fixed_lines(state: dict, desc: str) -> list:
    """A fixed charge comes off the cost named in Comes off. The words are not guessed.
    A municipal name is taken off the city bill instead, so it is not taken twice.
    """
    target = norm(desc)
    if not target:
        return []
    muni_names = {
        norm(r.get("desc") or "")
        for r in (state.get("sections") or {}).get("municipal") or []
        if not is_muni_recovery(r.get("desc") or "", r.get("is_recovery"))
    }
    out = []
    for r in (state.get("sections") or {}).get("fixed") or []:
        if float(r.get("yearly") or 0) < 0.5:
            continue
        against = norm(r.get("claim_against") or "")
        if not against or against != target or against in muni_names:
            continue
        out.append(r)
    return out


def recovery_lines_for(state: dict, desc: str) -> list:
    target = norm(desc)
    if not target:
        return []
    out = []
    for r in (state.get("sections") or {}).get("recoveries_other") or []:
        if r not in claims_for_cost(state, desc):
            continue
        if abs(float(r.get("yearly") or 0)) < 0.5:
            continue
        out.append(r)
    for r in (state.get("sections") or {}).get("levy") or []:
        if goes_to_reserve(r, state):
            continue
        if norm(r.get("goes_to") or "") != target:
            continue
        if abs(float(r.get("yearly") or 0)) < 0.5:
            continue
        out.append(r)
    return out


def fixed_cover(state: dict, desc: str) -> float:
    """What owners pay aside. Two different amounts both come off. The same rand typed twice comes off once."""
    fixed = sum(float(r.get("yearly") or 0) for r in matching_fixed_lines(state, desc))
    rec = sum(abs(float(r.get("yearly") or 0)) for r in recovery_lines_for(state, desc))
    if fixed > 0.5 and rec > 0.5 and abs(fixed - rec) < 0.5:
        return fixed
    return fixed + rec


def line_in_levy(state: dict, r: dict) -> float:
    """What this cost adds to the ordinary levy. Insurance on the invoice, and a garden contract billed aside, add nothing."""
    if skip_from_ordinary(r, state):
        return 0.0
    return max(0.0, cost_for_levy(state, r) - fixed_cover(state, r.get("desc") or ""))


def fixed_taken_out(state: dict) -> float:
    """How much of the budgeted costs owners pay aside, so it is not in the levy."""
    total = 0.0
    for key in ("expenditure", "rm", "personnel", "tax"):
        for r in (state.get("sections") or {}).get(key) or []:
            if skip_from_ordinary(r, state):
                continue
            full = cost_for_levy(state, r)
            total += max(0.0, full - line_in_levy(state, r))
    return total


def billed_as_equal_charge(desc: str, state: dict) -> bool:
    """True if this cost is billed as a same-rand extra on the invoice (not in ordinary levies)."""
    keys = equal_charge_keys(desc)
    if not keys:
        return False
    for r in state.get("sections", {}).get("fixed") or []:
        if float(r.get("yearly") or 0) < 0.5:
            continue
        if keys & equal_charge_keys(r.get("desc") or ""):
            return True
    return False


def reserve_inside_levy(state: dict) -> bool:
    """The reserve is its own line. It is never added into the ordinary levy."""
    return False


def skip_from_ordinary(r: dict, state: dict, ignore_reserve: bool = False) -> bool:
    f = family(r.get("desc") or "")
    d = (r.get("desc") or "").lower()
    if not ignore_reserve and funded_by_reserve(state, r) >= cost_net(state, r) - 0.5 and cost_net(state, r) > 0.5:
        return True
    if f in ("hoa_levy_exp", "hoa_csos_exp", "hoa_levy_inc", "hoa_csos_inc", "csos_exp", "csos_inc"):
        return True
    if "xanadu" in d or "eco park" in d or "csos" in d:
        return True
    if insurance_on_pq(state) and "insur" in d and not re.search(r"claim|payout", d):
        return True
    if billed_as_equal_charge(r.get("desc") or "", state):
        return True
    return False


def csos_monthly_for_levy(levy_monthly: float) -> float:
    """CSOS Practice Directive: 2% of (monthly admin levy − R500), capped at R40 per unit."""
    return min(40.0, max(0.0, (float(levy_monthly) - 500.0) * 0.02))


def unit_ratio(u: dict) -> float:
    """Levy share. Old files only stored PQ, so that number is used until a ratio is loaded."""
    if u.get("Ratio") is not None and u.get("Ratio") != "":
        return float(u.get("Ratio") or 0)
    return float(u.get("PQ") or u.get("pq") or 0)


def unit_pq(u: dict) -> float:
    """Reserve share. Falls back to the ratio when the file had only one column."""
    if u.get("PQ") is not None and u.get("PQ") != "":
        return float(u.get("PQ") or u.get("pq") or 0)
    return float(u.get("Ratio") or 0)


def scheme_csos_yearly(state: dict, levy_yearly: float) -> float:
    units = state.get("pq") or []
    if units:
        total_m = 0.0
        for u in units:
            share = unit_ratio(u)
            total_m += csos_monthly_for_levy(levy_yearly * share / 12.0)
        return total_m * 12.0
    n = max(len(units), 1)
    return csos_monthly_for_levy(levy_yearly / 12.0 / n) * n * 12.0


def municipal_split(state: dict, field: str) -> tuple[float, float]:
    """City-bill total and recovered total for Actual or Budgeted yearly. Recoveries stay positive."""
    gross = 0.0
    rec = 0.0
    for r in state["sections"].get("municipal") or []:
        y = abs(float(r.get(field) or 0))
        if is_muni_recovery(r.get("desc") or "", r.get("is_recovery")):
            rec += y
        else:
            gross += y
    named = {norm(r.get("desc") or "") for r in state["sections"].get("municipal") or []}
    muni_costs = {
        norm(r.get("desc") or "")
        for r in state["sections"].get("municipal") or []
        if not is_muni_recovery(r.get("desc") or "", r.get("is_recovery"))
    }
    for r in state["sections"].get("recoveries_other") or []:
        desc = r.get("desc") or ""
        if norm(desc) in named:
            continue
        y = abs(float(r.get(field) or 0))
        if y < 0.5:
            continue
        against = norm(r.get("claim_against") or "")
        if is_muni_recovery(desc) or against in muni_costs or bool(re.search(r"electric|water|sewer|refuse|rates", against)):
            rec += y
    for r in state["sections"].get("fixed") or []:
        y = abs(float(r.get(field) or 0))
        if y < 0.5 or "insur" in (r.get("desc") or "").lower():
            continue
        against = norm(r.get("claim_against") or "")
        if against and against in muni_costs:
            rec += y
    return gross, rec


def municipal_gross_and_rec(state: dict) -> tuple[float, float]:
    """This year’s budget: city bill vs owner recoveries."""
    return municipal_split(state, "yearly")


def municipal_bucket(desc: str) -> str:
    d = (desc or "").lower()
    if "plant" in d and ("electric" in d or "sewer" in d):
        return "Sewer plant electricity"
    if "electric" in d:
        return "Electricity"
    if "water" in d:
        return "Water"
    if "sewer" in d or "effluent" in d:
        return "Sewerage"
    if "refuse" in d or "waste" in d:
        return "Refuse"
    if "rates" in d or "property tax" in d:
        return "Rates"
    return "Other municipal"


def _utility_buckets(desc: str, claim: str = "") -> set:
    """Which city-bill lines this recovery belongs to. One line can cover more than one."""
    text = f"{desc or ''} {claim or ''}".lower()
    found = set()
    if "plant" in text and ("electric" in text or "sewer" in text):
        found.add("Sewer plant electricity")
    if "electric" in text:
        found.add("Electricity")
    if "water" in text:
        found.add("Water")
    if "sewer" in text or "effluent" in text:
        found.add("Sewerage")
    if "refuse" in text or "waste" in text or "rubbish" in text:
        found.add("Refuse")
    if "rates" in text or "property tax" in text:
        found.add("Rates")
    return found


def _line_has_money(r: dict) -> bool:
    return abs(float(r.get("actual") or 0)) > 0.5 or abs(float(r.get("yearly") or 0)) > 0.5


def settle_municipal_recoveries(state: dict) -> None:
    """Recovered electricity, water, sewerage and refuse live under Recovery income, not on Municipal."""
    sections = state.setdefault("sections", {})
    muni = list(sections.get("municipal") or [])
    recs = list(sections.get("recoveries_other") or [])
    covered = set()
    for r in recs:
        if not _line_has_money(r):
            continue
        covered |= _utility_buckets(r.get("desc") or "", r.get("claim_against") or "")
    kept = []
    changed = False
    for r in muni:
        desc = r.get("desc") or ""
        if not is_muni_recovery(desc, r.get("is_recovery")):
            kept.append(r)
            continue
        changed = True
        if not _line_has_money(r):
            continue
        buckets = _utility_buckets(desc, r.get("claim_against") or "")
        if buckets and buckets <= covered:
            continue
        moved = dict(r)
        moved["is_recovery"] = False
        if not (moved.get("claim_against") or "").strip():
            want = next(iter(buckets), "")
            gross = next(
                (
                    g.get("desc")
                    for g in muni
                    if not is_muni_recovery(g.get("desc") or "", g.get("is_recovery"))
                    and want
                    and want in _utility_buckets(g.get("desc") or "")
                ),
                "",
            )
            if gross:
                moved["claim_against"] = gross
        same = next((x for x in recs if norm(x.get("desc") or "") == norm(desc)), None)
        if same is None:
            recs.append(moved)
        elif not _line_has_money(same):
            same["actual"] = moved.get("actual") or 0
            same["yearly"] = moved.get("yearly") or 0
            same["pct"] = moved.get("pct") or 0
            if not (same.get("claim_against") or "").strip():
                same["claim_against"] = moved.get("claim_against") or ""
        covered |= buckets
    if changed:
        sections["municipal"] = kept
        sections["recoveries_other"] = recs
        state["_nonce_municipal"] = int(state.get("_nonce_municipal") or 0) + 1
        state["_nonce_recoveries_other"] = int(state.get("_nonce_recoveries_other") or 0) + 1


def municipal_gaps(state: dict, field: str = "yearly") -> list:
    """Per-service gross vs recovered. Positive gap = under-recovery (levy pays the shortfall)."""
    book: dict[str, dict] = {}
    for r in state["sections"].get("municipal") or []:
        desc = r.get("desc") or ""
        y = abs(float(r.get(field) or 0))
        other = abs(float(r.get("actual" if field == "yearly" else "yearly") or 0))
        if y < 0.5 and other < 0.5:
            continue
        name = municipal_bucket(desc)
        slot = book.setdefault(name, {"name": name, "gross": 0.0, "rec": 0.0, "gross_descs": [], "rec_descs": []})
        if is_muni_recovery(desc, r.get("is_recovery")):
            slot["rec"] += y
            slot["rec_descs"].append(desc)
        else:
            slot["gross"] += y
            slot["gross_descs"].append(desc)
    for source in ("recoveries_other", "fixed"):
        for r in state["sections"].get(source) or []:
            desc = r.get("desc") or ""
            if source == "fixed" and "insur" in desc.lower():
                continue
            found = _utility_buckets(desc, r.get("claim_against") or "")
            if source == "fixed":
                found = _utility_buckets(r.get("claim_against") or "")
            if not found:
                continue
            y = abs(float(r.get(field) or 0))
            if y < 0.5:
                continue
            share = y / len(found)
            for name in found:
                slot = book.setdefault(name, {"name": name, "gross": 0.0, "rec": 0.0, "gross_descs": [], "rec_descs": []})
                slot["rec"] += share
                slot["rec_descs"].append(desc)
    out = []
    for name, slot in book.items():
        gap = slot["gross"] - slot["rec"]
        slot["gap"] = gap
        out.append(slot)
    order = ["Electricity", "Water", "Sewerage", "Refuse", "Sewer plant electricity", "Rates", "Other municipal"]
    out.sort(key=lambda x: order.index(x["name"]) if x["name"] in order else 99)
    return out


def municipal_paid_by_reserve(state: dict) -> float:
    """Rand the reserve already paid toward the municipal account. Actual only."""
    return max(0.0, float(state.get("muni_paid_by_reserve") or 0))


def municipal_net(state: dict) -> float:
    g, rec = municipal_gross_and_rec(state)
    return g - rec


def municipal_in_levy(state: dict) -> float:
    """City bill minus recovered. A credit (owners paid back more than the city bill) lowers the levy.
    A special levy sent to municipal is taken off once. It cannot push this piece below zero.
    """
    net = municipal_net(state) - municipal_from_special(state)
    if municipal_from_special(state) > 0.5:
        return max(0.0, net)
    return net


def ordinary_total(state: dict) -> float:
    s = state["sections"]
    total = municipal_in_levy(state)
    for key in ("rm", "personnel", "expenditure", "projects"):
        total += sum(line_in_levy(state, r) for r in (s.get(key) or []))
    total += sum(line_in_levy(state, r) for r in (s.get("tax") or []) if is_tax_account(r.get("desc") or ""))
    if state.get("special_in_ordinary"):
        total += sum_net(s["special"])
    if reserve_inside_levy(state):
        total += reserve_contribution(state)
    total -= income_used(state)
    total -= sum(claim_off_amount(r) for r in total_expense_recoveries(state))
    return max(0.0, total)


def ordinary_actual(state: dict) -> float:
    for r in state["sections"].get("levy") or []:
        if family(r.get("desc") or "") == "ordinary":
            return float(r.get("actual") or 0)
    return 0.0


def levy_stay_amount(state: dict) -> float:
    """Last year’s ordinary levy. No increase stays on that total, not on this month’s debit."""
    actual = ordinary_actual(state)
    if actual > 0.5:
        return actual
    current_m = float(state.get("current_monthly_levy") or 0)
    if current_m > 0.5:
        return current_m * 12.0
    return 0.0


def approved_ordinary(state: dict) -> float:
    """What owners are charged. Costs stay the reference until the meeting types a % or a rand."""
    costs = ordinary_total(state)
    mode = state.get("levy_approve_mode") or "costs"
    if mode == "amount":
        amt = float(state.get("levy_approved_amount") or 0)
        return amt if amt > 0.5 else costs
    if mode == "pct":
        actual = ordinary_actual(state)
        if actual > 0.5:
            return actual * (1 + float(state.get("levy_approved_pct") or 0) / 100.0)
    if mode == "hold":
        stay = levy_stay_amount(state)
        return stay if stay > 0.5 else costs
    return costs


def ordinary_change_rate(state: dict) -> float:
    """How much the ordinary levy moves against what owners pay now. 0.10 means 10%."""
    base = float(state.get("current_monthly_levy") or 0) * 12.0
    if base < 0.5:
        base = ordinary_actual(state)
    if base > 0.5:
        return approved_ordinary(state) / base - 1.0
    return 0.0


def _set_line_yearly(line: dict, new_yearly: float) -> None:
    """Set a budget, and keep a breakdown adding up to the same rand."""
    new_yearly = round(max(0.0, float(new_yearly)), 2)
    parts = [s for s in (line.get("subs") or []) if str(s.get("desc") or "").strip()]
    if parts:
        old = sum(float(s.get("yearly") or 0) for s in parts)
        if old > 0.5:
            running = 0.0
            for i, part in enumerate(parts):
                if i == len(parts) - 1:
                    part["yearly"] = round(new_yearly - running, 2)
                else:
                    part["yearly"] = round(float(part.get("yearly") or 0) / old * new_yearly, 2)
                    running += part["yearly"]
        else:
            parts[0]["yearly"] = new_yearly
            for part in parts[1:]:
                part["yearly"] = 0.0
        new_yearly = round(sum(float(s.get("yearly") or 0) for s in parts), 2)
    line["yearly"] = new_yearly
    actual = abs(float(line.get("actual") or 0))
    line["pct"] = 0.0 if actual < 0.5 else (new_yearly / actual) * 100.0 - 100.0
    line["edit_mode"] = "amount"


def meeting_balance_copy(state: dict, mode: str, pct: float = 0.0, amount: float = 0.0) -> tuple[dict, dict]:
    """A copy for WeConnectU. The levy matches the meeting. Only repairs move. The original is not touched."""
    skip = {"xlsx", "meeting_xlsx"}
    raw = {k: state[k] for k in state.keys() if not str(k).startswith("_") and k not in skip}
    copy_state = copy.deepcopy(raw)
    copy_state["levy_approve_mode"] = mode if mode in ("costs", "hold", "pct", "amount") else "costs"
    copy_state["levy_approved_pct"] = float(pct or 0)
    copy_state["levy_approved_amount"] = float(amount or 0)
    apply_levy_lines(copy_state)
    lines = [r for r in (copy_state.get("sections") or {}).get("rm") or [] if str(r.get("desc") or "").strip()]
    before = {id(r): round(float(r.get("yearly") or 0), 2) for r in lines}
    costs = round(ordinary_total(copy_state), 2)
    agreed = round(approved_ordinary(copy_state), 2)
    gap = round(costs - agreed, 2)
    if abs(gap) >= 0.5 and copy_state["levy_approve_mode"] != "costs":
        if gap > 0:
            adjustable = [r for r in lines if line_in_levy(copy_state, r) > 0.5]
            pool = sum(line_in_levy(copy_state, r) for r in adjustable)
            left = min(gap, pool)
            take = left
            for i, r in enumerate(adjustable):
                room = line_in_levy(copy_state, r)
                share = left if i == len(adjustable) - 1 else min(room, round(take * room / pool, 2) if pool else 0)
                share = min(max(0.0, share), room, left)
                _set_line_yearly(r, float(r.get("yearly") or 0) - share)
                left = round(left - share, 2)
        else:
            extra = round(-gap, 2)
            targets = [r for r in lines if not skip_from_ordinary(r, copy_state)] or lines[:1]
            if not targets:
                added = row("Repairs — meeting balance", "Added so the levy matches what the meeting agreed.")
                copy_state["sections"].setdefault("rm", []).append(added)
                targets = [added]
                before[id(added)] = 0.0
            base = sum(max(0.0, float(r.get("yearly") or 0)) for r in targets)
            left = extra
            if base < 0.5:
                _set_line_yearly(targets[0], float(targets[0].get("yearly") or 0) + extra)
            else:
                for i, r in enumerate(targets):
                    y = max(0.0, float(r.get("yearly") or 0))
                    share = left if i == len(targets) - 1 else round(extra * y / base, 2)
                    share = min(share, left)
                    _set_line_yearly(r, y + share)
                    left = round(left - share, 2)
        for _ in range(4):
            drift = round(ordinary_total(copy_state) - agreed, 2)
            if abs(drift) < 0.5:
                break
            host = None
            for r in (copy_state.get("sections") or {}).get("rm") or []:
                if drift > 0 and line_in_levy(copy_state, r) + 0.01 >= drift:
                    host = r
                    break
                if drift < 0 and not skip_from_ordinary(r, copy_state):
                    host = r
                    break
            if host is None:
                break
            _set_line_yearly(host, float(host.get("yearly") or 0) - drift)
    for r in (copy_state.get("sections") or {}).get("levy") or []:
        if family(r.get("desc") or "") == "ordinary":
            r["yearly"] = round(approved_ordinary(copy_state), 2)
            a = float(r.get("actual") or 0)
            r["pct"] = 0.0 if a < 0.5 else (float(r["yearly"]) / a) * 100.0 - 100.0
    moved = []
    for r in (copy_state.get("sections") or {}).get("rm") or []:
        old_y = before.get(id(r), 0.0)
        new_y = round(float(r.get("yearly") or 0), 2)
        if abs(new_y - old_y) < 0.01:
            continue
        extra = "After the meeting: this repair moved so the levy matches what was agreed. The working budget was not changed."
        note = str(r.get("note") or "")
        if extra not in note:
            r["note"] = f"{note} | {extra}".strip(" |")
        moved.append({"line": r.get("desc") or "", "before": old_y, "after": new_y, "change": round(new_y - old_y, 2)})
    report = {
        "last": round(ordinary_actual(copy_state), 2),
        "costs": costs,
        "agreed": agreed,
        "gap": gap,
        "levy_after": round(ordinary_total(copy_state), 2),
        "short": round(ordinary_total(copy_state) - agreed, 2),
        "rows": moved,
    }
    return copy_state, report


def add_wcu_list(bio: BytesIO, state: dict) -> BytesIO:
    """First sheet: the amounts to type into WeConnectU."""
    bio.seek(0)
    wb = load_workbook(bio)
    if "FOR WECONNECTU" in wb.sheetnames:
        del wb["FOR WECONNECTU"]
    ws = wb.create_sheet("FOR WECONNECTU", 0)
    ws["A1"] = (
        "Type Budgeted yearly into WeConnectU. This is a copy. "
        "Repairs moved so the ordinary levy matches the meeting. The other lines are unchanged."
    )
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 32
    for i, label in enumerate(["GL code", "Description", "Where", "Budgeted yearly", "Monthly"], 1):
        cell = ws.cell(3, i, label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 16
    labels = (
        ("levy", "Levy income"),
        ("other", "Other income"),
        ("recoveries_other", "Recoveries"),
        ("municipal", "Municipal"),
        ("expenditure", "Expenditure"),
        ("rm", "Repairs and maintenance"),
        ("personnel", "Personnel"),
        ("tax", "Tax"),
        ("projects", "Special projects"),
    )
    rr = 4
    for key, title in labels:
        for it in (state.get("sections") or {}).get(key) or []:
            desc = str(it.get("desc") or "").strip()
            if not desc:
                continue
            yearly = float(approved_ordinary(state) or 0) if key == "levy" and family(desc) == "ordinary" else float(it.get("yearly") or 0)
            ws.cell(rr, 1, it.get("gl") or "")
            ws.cell(rr, 2, desc)
            ws.cell(rr, 3, title)
            ws.cell(rr, 4, round(yearly, 2)).number_format = MONEY
            ws.cell(rr, 5, round(yearly / 12.0, 2)).number_format = MONEY
            rr += 1
            for sub in it.get("subs") or []:
                name = str(sub.get("desc") or "").strip()
                if not name:
                    continue
                sy = float(sub.get("yearly") or 0)
                ws.cell(rr, 2, f"{desc} — {name}")
                ws.cell(rr, 3, title)
                ws.cell(rr, 4, round(sy, 2)).number_format = MONEY
                ws.cell(rr, 5, round(sy / 12.0, 2)).number_format = MONEY
                rr += 1
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def levy_pieces(state: dict) -> list:
    s = state["sections"]
    return [
        ("Net municipal (city bill minus recovered, minus a special levy sent to municipal)", municipal_in_levy(state)),
        ("Expenditure", sum(line_in_levy(state, r) for r in s["expenditure"])),
        ("R&M after insurance and recovery income", sum(line_in_levy(state, r) for r in s["rm"])),
        ("Personnel", sum(line_in_levy(state, r) for r in s["personnel"])),
        ("Tax", sum(line_in_levy(state, r) for r in s["tax"])),
        ("Special projects (in the levy now)", sum(line_in_levy(state, r) for r in (s.get("projects") or []))),
        ("Special (only if ticked into the levy)", sum_net(s["special"]) if state.get("special_in_ordinary") else 0.0),
        ("Reserve contribution (only if inside the levy)", reserve_contribution(state) if reserve_inside_levy(state) else 0.0),
        ("Income used to lower the levy", -income_used(state)),
    ]


def estimate_income_tax(state: dict) -> tuple[float, float]:
    """s 10(1)(e) estimate: levies are exempt. Other income above R50,000 × 27%. Not a SARS assessment."""
    other = 0.0
    for r in state["sections"].get("other") or []:
        d = (r.get("desc") or "").lower()
        if any(k in d for k in ("interest", "invest", "rental", "rent", "penalty", "garage", "clubhouse")):
            other += max(0.0, float(r.get("yearly") or 0))
    taxable = max(0.0, other - 50000.0)
    return other, round(taxable * 0.27, 2)


def odd_budget_lines(state: dict) -> list:
    """Lines that usually explain a huge levy %."""
    flags = []
    for key, items in state["sections"].items():
        for it in items:
            desc = it.get("desc") or ""
            act = float(it.get("actual") or 0)
            y = float(it.get("yearly") or 0)
            pct = float(it.get("pct") or 0)
            if pct > 80:
                flags.append(f"{desc}: % is {pct:.0f} (actual {money(act)} → yearly {money(y)})")
            elif act > 1 and y > act * 8:
                flags.append(f"{desc}: yearly {money(y)} is far above actual {money(act)}")
            if re.search(r"airtime|gate", desc, re.I) and y > 20000:
                flags.append(f"{desc}: looks like another line’s amount landed here")
    rec = sum(net_of(r) for r in state["sections"].get("municipal") or [] if r.get("is_recovery") or "recover" in (r.get("desc") or "").lower())
    gross = sum(net_of(r) for r in state["sections"].get("municipal") or [] if not (r.get("is_recovery") or "recover" in (r.get("desc") or "").lower()))
    if gross > 500000 and rec < gross * 0.4:
        flags.append(
            f"Municipal recoveries {money(abs(rec))} look low against the city bill {money(gross)}. "
            "Check that each recovery was typed as a positive rand."
        )
    return flags


def is_own_scheme_csos(desc: str) -> bool:
    """This complex’s CSOS (not estate/Xanadu, not a collection fee)."""
    d = (desc or "").lower()
    if "csos" not in d:
        return False
    if re.search(r"xanadu|eco park|master|\bhoa\b|estate", d):
        return False
    if "collect" in d:
        return False
    return True


def prev_admin_contributions(state: dict) -> float:
    """Last year’s administrative (ordinary) levies. Scaled to 12 months if Actual is part-year."""
    for r in state["sections"].get("levy") or []:
        if family(r.get("desc") or "") == "ordinary":
            a = float(r.get("actual") or 0)
            months = max(1, int(state.get("actual_months") or 12))
            if 0 < months < 12 and a > 0:
                return a / months * 12.0
            return a
    return 0.0


def reserve_project_spend(state: dict) -> float:
    """What the reserve pays in the budget being prepared. A year that starts in 2026 uses the 2026 column."""
    total = 0.0
    if not state.get("special_in_ordinary"):
        year = budget_plan_year(state)
        names = set()
        for p in state.get("ymp") or []:
            desc = str(p.get("desc") or "").strip()
            if not desc:
                continue
            names.add(norm(desc))
            total += max(0.0, plan_amount(p.get("years") or [], year))
        for r in state["sections"].get("special") or []:
            if norm(r.get("desc") or "") in names:
                continue
            amount = float(r.get("yearly") or 0)
            if amount < 0.5:
                amount = float(r.get("this_budget") or 0)
            total += max(0.0, amount)
    for key in ("expenditure", "rm", "personnel", "tax"):
        for r in state["sections"].get(key) or []:
            total += reserve_funded_next(state, r)
    return total


def interest_role(desc: str) -> str:
    """main, reserve, other, or blank. Blank is not bank interest."""
    d = (desc or "").lower()
    if "arrear" in d:
        return ""
    if not re.search(r"interest|investment|market\s*link", d):
        return ""
    if "reserve" in d:
        return "reserve"
    if re.search(r"\bmain\b", d):
        return "main"
    if re.search(r"\b(admin(?:istrative)?|operating|current)\s+account\b", d):
        return "main"
    return "other"


def is_reserve_interest(desc: str) -> bool:
    """True for reserve-bank interest. A line named as the main account is not."""
    return interest_role(desc) in ("reserve", "other")


def reserve_interest_lines(state: dict) -> list:
    """Interest added to the reserve. If one line is the reserve account, only that line is used."""
    rows = [
        r for r in (state.get("sections") or {}).get("other") or []
        if interest_role(r.get("desc") or "")
    ]
    named = [r for r in rows if interest_role(r.get("desc") or "") == "reserve"]
    if named:
        return named
    return [r for r in rows if interest_role(r.get("desc") or "") != "main"]


def reserve_interest(state: dict, field: str) -> float:
    return sum(abs(float(r.get(field) or 0)) for r in reserve_interest_lines(state))


def reserve_actual_close(state: dict) -> float:
    """What is in the reserve at the end of the actual year. Same roll as the RESERVE sheet."""
    opening = float(state.get("reserve_balance") or 0)
    last = last_reserve_paid(state)
    spent_last = municipal_paid_by_reserve(state)
    for key in ("expenditure", "rm", "personnel", "tax"):
        for r in (state.get("sections") or {}).get(key) or []:
            spent_last += reserve_paid_already(state, r)
    if not state.get("special_in_ordinary"):
        spent_last += sum(
            max(0.0, float(r.get("actual") or 0))
            for r in (state.get("sections") or {}).get("special") or []
        )
    return opening + last + reserve_interest(state, "actual") + float(state.get("reserve_paid_over_actual") or 0) - spent_last


def projected_reserve(state: dict) -> float:
    """Same closing as the RESERVE sheet.
    Last year = opening + last year’s contribution + interest earned that year − what was paid.
    This budget = that figure + this year’s contribution + budgeted interest − this year’s plan.
    The opening is the first day of the Actual year, so that year’s interest is not already in it.
    """
    return (
        reserve_actual_close(state)
        + reserve_contribution(state)
        + reserve_interest(state, "yearly")
        + float(state.get("reserve_paid_over_budget") or 0)
        - reserve_project_spend(state)
    )


def rm_budget(state: dict) -> float:
    return sum(
        cost_net(state, r)
        for r in (state["sections"].get("rm") or [])
        if not skip_from_ordinary(r, state)
    )


def bc_reserve_rule(state: dict) -> dict:
    """STSMA Regulation 2. Only for a sectional-title body corporate, not an HOA."""
    bal = float(state.get("reserve_balance") or 0)
    prev = prev_admin_contributions(state)
    rm = rm_budget(state)
    admin = ordinary_total(state)
    if prev < 1:
        return {
            "band": "unknown",
            "minimum": 0.0,
            "ratio": None,
            "prev": prev,
            "rm": rm,
            "admin": admin,
        }
    ratio = bal / prev
    if ratio < 0.25:
        return {"band": "15", "minimum": admin * 0.15, "ratio": ratio, "prev": prev, "rm": rm, "admin": admin}
    if ratio < 1.0:
        return {"band": "rm", "minimum": max(0.0, rm), "ratio": ratio, "prev": prev, "rm": rm, "admin": admin}
    return {"band": "none", "minimum": 0.0, "ratio": ratio, "prev": prev, "rm": rm, "admin": admin}


def last_reserve_paid(state: dict) -> float:
    """What owners paid into the reserve last year."""
    for r in (state.get("sections") or {}).get("levy") or []:
        if family(r.get("desc") or "") == "reserve":
            return abs(float(r.get("actual") or 0))
    return 0.0


def reserve_contribution(state: dict) -> float:
    """Own amount, a % of last year’s reserve, or this year’s repairs."""
    mode = state.get("reserve_mode") or "amount"
    if mode in ("pct15", "15pct", "legal"):
        return last_reserve_paid(state) * 0.15
    if mode == "pct25":
        return last_reserve_paid(state) * 0.25
    if mode == "pct":
        return last_reserve_paid(state) * (1 + float(state.get("reserve_pct") or 0) / 100.0)
    if mode == "rm100":
        return rm_budget(state)
    return float(state.get("reserve_amount") or 0)


def apply_levy_lines(state: dict) -> None:
    settle_municipal_recoveries(state)
    ord_amt = ordinary_total(state)
    levy = state["sections"].setdefault("levy", [])
    if not any(family(r.get("desc") or "") == "reserve" for r in levy):
        kept = row("Reserve Fund Contribution", "On the reserve sheet. Not a line under Levy Income.")
        levy.append(kept)
    for r in state["sections"]["levy"]:
        f = family(r["desc"])
        if f == "ordinary":
            r["yearly"] = ord_amt
            a = float(r.get("actual") or 0)
            r["pct"] = 0.0 if a == 0 else (ord_amt / a) * 100 - 100
        if f == "reserve":
            r["yearly"] = reserve_contribution(state)
            a = float(r.get("actual") or 0)
            r["pct"] = 0.0 if a == 0 else (float(r["yearly"]) / a) * 100 - 100
    charged = approved_ordinary(state)
    if state.get("auto_csos", True):
        csos_y = scheme_csos_yearly(state, charged)
    else:
        csos_y = 0.0
        for r in state["sections"]["levy"]:
            if is_own_scheme_csos(r.get("desc") or "") and family(r["desc"]) != "ordinary":
                csos_y = float(r.get("yearly") or 0)
                break
    if csos_y or state.get("auto_csos", True):
        found_exp = False
        for r in state["sections"]["levy"]:
            if is_own_scheme_csos(r.get("desc") or ""):
                r["yearly"] = csos_y
                a = float(r.get("actual") or 0)
                r["pct"] = 0.0 if a == 0 else (csos_y / a) * 100 - 100
        for r in state["sections"].get("expenditure") or []:
            if is_own_scheme_csos(r.get("desc") or ""):
                r["yearly"] = csos_y
                a = float(r.get("actual") or 0)
                r["pct"] = 0.0 if a == 0 else (csos_y / a) * 100 - 100
                found_exp = True
        if csos_y > 0.5 and not found_exp:
            rec = row("CSOS Levies (Expense)", "Same amount as CSOS income — we collect from owners and pay CSOS.")
            rec["yearly"] = csos_y
            state["sections"]["expenditure"].append(rec)
    if state.get("has_master_hoa"):
        hoa_levy_y = sum(
            float(r.get("yearly") or 0)
            for r in (state["sections"].get("hoa_income") or [])
            if family(r.get("desc") or "") != "hoa_csos_inc"
        )
        hoa_csos_y = scheme_csos_yearly(state, hoa_levy_y)
        for r in state["sections"].get("hoa_income") or []:
            if family(r.get("desc") or "") == "hoa_csos_inc":
                r["yearly"] = hoa_csos_y
                a = float(r.get("actual") or 0)
                r["pct"] = 0.0 if a == 0 else (hoa_csos_y / a) * 100 - 100
        for r in state["sections"].get("hoa_expense") or []:
            if family(r.get("desc") or "") == "hoa_csos_exp":
                r["yearly"] = hoa_csos_y
                a = float(r.get("actual") or 0)
                r["pct"] = 0.0 if a == 0 else (hoa_csos_y / a) * 100 - 100
    if insurance_on_pq(state):
        typed = float(state.get("insurance_bill_yearly") or 0)
        kept = []
        for r in state["sections"]["levy"]:
            if not is_ins_bill_line(r.get("desc") or ""):
                kept.append(r)
                continue
            y = float(r.get("yearly") or 0)
            if typed < 0.5 and y > 0.5:
                typed = y
                state["insurance_bill_yearly"] = y
        state["sections"]["levy"] = kept
    state["sections"]["tax"] = [r for r in (state["sections"].get("tax") or []) if is_tax_account(r.get("desc") or "")]
    if state.get("tax_auto", True):
        tax = calculated_tax(state)
        lines = state["sections"].get("tax") or []
        if not lines:
            lines = [row("Income tax", "First R50,000 of other income is free. The rest at 27%.")]
            state["sections"]["tax"] = lines
        lines[0]["yearly"] = tax
        a = float(lines[0].get("actual") or 0)
        lines[0]["pct"] = 0.0 if a < 0.5 else (tax / a) * 100.0 - 100.0
        if not (lines[0].get("note") or "").strip():
            lines[0]["note"] = "Other income only. First R50,000 free, then 27%."


def pq_bill_lines(state: dict) -> list:
    """Owner-invoice columns. split 'pq' = × participation quota; 'equal' = same rand each unit."""
    s = state["sections"]
    out = []

    def add(name, yearly, split="ratio"):
        out.append((str(name), float(yearly or 0), split))

    for r in s.get("levy", []):
        if family(r["desc"]) == "ordinary":
            add("Levies", approved_ordinary(state))
            break
    if not out:
        add("Levies", approved_ordinary(state))
    if state.get("has_master_hoa"):
        for r in s.get("hoa_income", []):
            if float(r.get("yearly") or 0) or float(r.get("actual") or 0):
                add(r["desc"], r.get("yearly"))
    fixed_ins = any(
        float(r.get("yearly") or 0) > 0.5 and "insur" in (r.get("desc") or "").lower()
        for r in s.get("fixed") or []
    )
    if insurance_on_pq(state) and not fixed_ins:
        add("Insurance", insurance_bill_amount(state))
    for r in s.get("levy", []):
        if family(r["desc"]) == "reserve" and not reserve_inside_levy(state) and (float(r.get("yearly") or 0) or float(r.get("actual") or 0)):
            add("Reserve Fund", reserve_contribution(state), "equal" if state.get("reserve_bill") == "equal" else "reserve")
            break
    for r in s.get("levy", []):
        if family(r["desc"]) == "csos_inc" and (float(r.get("yearly") or 0) or float(r.get("actual") or 0)):
            add("CSOS", r.get("yearly"), "csos" if state.get("auto_csos", True) else "ratio")
            break
    for r in s.get("levy", []):
        d = r["desc"].lower()
        if any(x in d for x in ("boathouse", "boatport")):
            continue
        if "special levy" in d and (float(r.get("yearly") or 0) or float(r.get("actual") or 0)):
            add(r["desc"], r.get("yearly"))
    for r in s.get("fixed") or []:
        y = float(r.get("yearly") or 0)
        if y < 0.5:
            continue
        if not (r.get("claim_against") or "").strip():
            continue
        add(r.get("desc") or "Extra charge", y, "equal")
    return out


def unit_key(value) -> str:
    s = str(value or "").strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return re.sub(r"\s+", "", s.lower())


def facility_kind(desc: str) -> str | None:
    d = (desc or "").lower()
    if "boathouse" in d:
        return "boathouse"
    if "boatport" in d or "boat port" in d:
        return "boatport"
    return None


def facility_qty(state: dict, kind: str, unit) -> int:
    book = ((state.get("facilities") or {}).get(kind) or {})
    return int(book.get(unit_key(unit)) or 0)


def facility_slots(state: dict, kind: str) -> int:
    return sum(int(v or 0) for v in ((state.get("facilities") or {}).get(kind) or {}).values())


def parse_utility_reading(uploaded) -> dict:
    """WeConnectU utility reading: who pays, and how many, from the rand charged."""
    raw = uploaded.read() if hasattr(uploaded, "read") else uploaded
    df = pd.read_excel(BytesIO(raw), header=None)
    header = None
    for i in range(min(15, len(df))):
        vals = [str(v).strip().lower() for v in df.iloc[i].tolist()]
        if any(v.startswith("unit") for v in vals) and any("desc" in v for v in vals) and any("cost" in v for v in vals):
            header = i
            break
    if header is None:
        raise ValueError("This is not a utility reading. It needs Unit No, Description and Cost.")
    cols = [str(c).strip().lower() for c in df.iloc[header].tolist()]
    ui = next(i for i, c in enumerate(cols) if c.startswith("unit"))
    di = next(i for i, c in enumerate(cols) if "desc" in c)
    ci = next(i for i, c in enumerate(cols) if "cost" in c)
    grouped: dict[str, list] = {}
    for r in range(header + 1, len(df)):
        desc = str(df.iat[r, di] or "").strip()
        kind = facility_kind(desc)
        unit = unit_key(df.iat[r, ui])
        if not kind or not unit or unit == "nan":
            continue
        text = str(df.iat[r, ci] or "").replace("R", "").replace(",", "").replace(" ", "")
        try:
            amount = abs(float(text))
        except ValueError:
            continue
        if amount < 0.5:
            continue
        grouped.setdefault(kind, []).append((unit, round(amount, 2)))
    if not grouped:
        raise ValueError("No boathouse or boatport rows were found.")
    out = {}
    for kind, items in grouped.items():
        base = max(set(a for _, a in items), key=lambda a: sum(1 for _, x in items if x == a))
        book: dict[str, int] = {}
        for unit, amount in items:
            qty = max(1, int(round(amount / base))) if base else 1
            book[unit] = book.get(unit, 0) + qty
        out[kind] = book
    return out


def family(desc: str) -> str | None:
    d = norm(desc)
    master = bool(re.search(r"xanadu|eco park|master scheme|master hoa|\bhoa\b|estate levy|estate levies", d))
    if master:
        if "csos" in d:
            if re.search(r"hoa csos|csos recovered|csos income|levy\s*[-–].*csos", d):
                return "hoa_csos_inc"
            if re.search(r"csos paid|csos expense", d):
                return "hoa_csos_exp"
            if d.startswith("levy"):
                return "hoa_csos_inc"
            return "hoa_csos_inc"
        if d.startswith("levy") or "recovered" in d or "from owners" in d:
            return "hoa_levy_inc"
        if re.search(r"paid|expense", d) or re.match(r"^xanadu(\s+hoa|\s+eco\s*park)?$", d):
            return "hoa_levy_exp"
        return "hoa_levy_inc"
    if re.search(r"insurance\s*(claim|payout)", d):
        return "ins_claim"
    if re.search(r"levy\s*[-–]\s*insurance|insurance recovered", d):
        return "ins_bill"
    if re.search(r"insurance\s*(recovered|billed|additional)", d):
        return "ins_bill"
    if "eskom" in d or ("fixed" in d and "electr" in d) or "meters recovered" in d:
        return "eskom"
    if "reserve" in d and not re.search(r"interest|investment|market\s*link", d):
        return "reserve"
    if "special levy" in d:
        return "special_levy"
    if "csos" in d:
        if "collect" in d:
            return "csos_col"
        if re.search(r"income|recovered", d):
            return "csos_inc"
        if re.search(r"paid|expense|^csos levy$|^csos levies$", d):
            return "csos_exp"
        return "csos_inc"
    if "boathouse" in d:
        return "boathouse"
    if "boatport" in d:
        return "boatport"
    if d in ("levies", "levy", "levy income", "admin levy", "administrative levy") or "ordinary" in d or re.fullmatch(r"levies?( income| received)?", d):
        return "ordinary"
    if re.search(r"\blev(y|ies)\b", d):
        return "other_levy"
    if "electricity" in d and "recover" in d and "commun" in d:
        return "elec_comm"
    if "electricity" in d and "recover" in d:
        return "elec_rec"
    if "water" in d and "recover" in d:
        return "water_rec"
    if "sewer" in d and "recover" in d:
        return "sewer_rec"
    if "refuse" in d and "recover" in d:
        return "refuse_rec"
    if "interest" in d and "arrear" in d:
        return "int_arr"
    if re.search(r"interest|investment|marketlink", d) and re.search(r"bank|invest|marketlink|reserve", d) and "arrear" not in d:
        return "invest"
    if "penalty" in d:
        return "penalty"
    if re.search(r"sewer(age)?\s*plant", d) and re.search(r"electric|usage", d):
        return "elec_rec"
    if "rental" in d and "garage" in d:
        return "garage"
    if ("rental" in d or "rent received" in d) and "electric" not in d:
        return "rental"
    if "electricity" in d and "recover" not in d:
        return "elec_g"
    if re.search(r"^water$|water\s*(charge|expense)", d):
        return "water_g"
    if "sewer" in d and "recover" not in d:
        return "sewer_g"
    if "refuse" in d and "recover" not in d:
        return "refuse_g"
    if "management" in d and "fee" in d:
        return "mgmt"
    if "insur" in d and not re.search(r"claim|payout|recover|billed", d):
        return "insurance"
    if "security" in d or "guarding" in d:
        return "security"
    if re.search(r"salar|staff wages", d):
        return "salaries"
    return None


def section_for(desc: str) -> str:
    f = family(desc)
    d = norm(desc)
    if f in ("ordinary", "reserve", "csos_inc", "boathouse", "boatport", "ins_bill", "special_levy", "other_levy"):
        return "levy"
    if f in ("hoa_levy_inc", "hoa_csos_inc"):
        return "hoa_income"
    if f in ("hoa_levy_exp", "hoa_csos_exp"):
        return "hoa_expense"
    if f == "csos_exp":
        return "expenditure"
    if f == "csos_col":
        return "other"
    if f in ("elec_rec", "water_rec", "sewer_rec", "refuse_rec"):
        return "recoveries_other"
    if f in ("elec_g", "water_g", "sewer_g", "refuse_g"):
        return "municipal"
    if f in ("eskom", "elec_comm", "int_arr", "invest", "penalty", "rental", "garage"):
        return "other"
    if f == "ins_claim":
        return "recoveries_other"
    if f == "salaries":
        return "personnel"
    if re.search(r"garden(ing)?\s*(expense|general|repair)", d):
        return "rm"
    if re.search(r"garden(ing)?\s*(service|contract)", d):
        return "expenditure"
    if re.search(r"site cleaning", d):
        return "rm"
    if re.search(r"\b(repair|maintenance|plumb|paint|roof|gutter|pool|electrical|fire equipment|gate|paving)\b", d):
        return "rm"
    if re.search(r"\b(wages|salary|paye|uif|bonus|overtime|casual|relief|wca|coida|caretaker|staff)\b", d):
        return "personnel"
    if re.search(r"\b(income tax|taxation)\b", d):
        return "tax"
    if re.search(r"\b(special project|improvement|jungle gym|damp|aluminium)\b", d):
        return "special"
    if "legal" in d and "recover" in d:
        return "recoveries_other"
    if "recover" in d:
        return "recoveries_other"
    return "expenditure"


def num(v):
    """A rand amount. 12 000,00 and 100 000,00 use a comma for cents. 1,200,000 uses commas for thousands."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        n = float(v)
        return 0.0 if abs(n) < 0.01 else n
    s = str(v).strip().replace("\xa0", " ").replace("\u202f", " ")
    if not s or s in ("-", "–"):
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1].strip()
    s = re.sub(r"[Rr](?=\s*\d)", "", s).replace("$", "").replace("'", "").strip()
    if s.startswith("-"):
        neg = True
        s = s[1:].strip()
    s = re.sub(r"\s+", "", s)
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"\d{1,3}(,\d{3})+", s):
            s = s.replace(",", "")
        elif re.fullmatch(r"\d+,\d{1,2}", s):
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    elif s.count(".") > 1 and re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        n = float(s)
    except ValueError:
        return None
    if neg:
        n = -n
    return 0.0 if abs(n) < 0.01 else n


def extract_wcu(uploaded) -> list:
    xl = pd.ExcelFile(uploaded)
    out = []
    for sheet in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet, header=None)
        if df.empty or df.shape[1] < 4:
            continue
        header = None
        for i in range(min(15, len(df))):
            vals = [str(v).strip().lower() for v in df.iloc[i].tolist()]
            if "actual" in vals and any("budget" in v for v in vals):
                header = i
                break
        if header is None:
            continue
        prev = [str(v).strip().lower() for v in df.iloc[header - 1].tolist()] if header else [""] * df.shape[1]
        cur = [str(v).strip().lower() for v in df.iloc[header].tolist()]
        merged = [(prev[i] if i < len(prev) else "") + " " + (cur[i] if i < len(cur) else "") for i in range(df.shape[1])]
        ytd = next((i for i, t in enumerate(merged) if "ytd" in t and "actual" in t and "var" not in t), None)
        if ytd is None:
            ytd = next((i for i, t in enumerate(cur) if t == "actual"), None)
        if ytd is None:
            continue
        budget_i = None
        for i, t in enumerate(merged):
            if "budget" not in t or "var" in t or "actual" in t or "ytd" in t or "month" in t:
                continue
            budget_i = i
        section = ""
        for r in range(header + 1, len(df)):
            raw = str(df.iloc[r, 0] or "").strip()
            if not raw or re.match(r"^(total|surplus|shortfall)", raw, re.I):
                continue
            m = re.match(r"^(\d{3,5}\s*/\s*\d{2,4})\s*[-–—:]\s*(.+)$", raw)
            gl = ""
            if m:
                gl = re.sub(r"\s", "", m.group(1))
                desc = m.group(2).strip()
            else:
                desc = raw
                if len(desc) < 3:
                    continue
            actual = abs(num(df.iloc[r, ytd]) or 0.0)
            budget = abs(num(df.iloc[r, budget_i]) or 0.0) if budget_i is not None else 0.0
            if gl.endswith("/000") or (actual < 0.5 and budget < 0.5):
                if re.search(r"special project|10\s*year|maintenance plan", desc, re.I):
                    section = "special"
                elif re.search(r"repair|maintenance", desc, re.I):
                    section = "rm"
                elif re.search(r"personnel|salar|wage", desc, re.I):
                    section = "personnel"
                elif re.search(r"municipal|utilit", desc, re.I):
                    section = "municipal"
                continue
            if actual < 0.5 and section != "special":
                continue
            out.append({
                "desc": desc,
                "actual": actual,
                "budget": budget,
                "gl": gl,
                "section": section,
            })
    return out


AFS_HEADING = re.compile(
    r"^(gross revenue|other income|expenditure|levy income|recoveries|municipal charges|"
    r"figures in r|detailed income|statement of|financial statements for|"
    r"operating costs?|the supplementary|page \d+|index$|note\(s\)|unaudited|"
    r"registration number|sectional scheme|figures in rand)$",
    re.I,
)
AFS_TOTAL = re.compile(
    r"\b(profit|surplus|deficit|total net|total income|total expenditure|for the year|"
    r"balance at|gross surplus)\b",
    re.I,
)
AFS_BS = re.compile(
    r"property, plant|cash and cash|trade and other|levies in arrears|levies in advance|"
    r"retained (income|earnings)|current tax liability|borrowings",
    re.I,
)
NUM_TAIL = re.compile(
    r"(\(?-?\d{1,3}(?:,\d{3})+(?:\.\d+)?\)?|\(?-?\d+\.\d+\)?|(?<![A-Za-z0-9])-|(?<![A-Za-z])\d{1,7})\s*$"
)


def _afs_num(tok: str):
    tok = tok.strip()
    if tok == "-":
        return 0.0
    neg = tok.startswith("(") and tok.endswith(")")
    s = tok.replace("(", "").replace(")", "").replace(",", "")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def _peel_afs(line: str):
    nums = []
    rest = line.rstrip()
    for _ in range(4):
        m = NUM_TAIL.search(rest)
        if not m:
            break
        n = _afs_num(m.group(1))
        if n is None:
            break
        nums.append(n)
        rest = rest[: m.start()].rstrip()
    nums.reverse()
    rest = re.sub(r"\s+\d{1,2}$", "", rest).strip()  # note number e.g. Insurance 9
    rest = re.sub(r"\b20\d{2}\s*$", "", rest).strip()
    return rest, nums


def _ocr_image(pil) -> str:
    try:
        import pytesseract
        return pytesseract.image_to_string(pil) or ""
    except Exception:
        return ""


def _pdf_page_texts(uploaded) -> list:
    uploaded.seek(0)
    with pdfplumber.open(uploaded) as pdf:
        pages = []
        for page in pdf.pages:
            t = page.extract_text(x_tolerance=2, y_tolerance=3) or page.extract_text() or ""
            pages.append(t)
        if sum(len(t) for t in pages) >= 400:
            return pages
        # Scanned PDF (Thornhill / Depotel Kruger packs): OCR the last pages — Detailed Income Statement is at the back.
        n = len(pdf.pages)
        start = max(0, n - 6)
        for i in range(start, n):
            try:
                im = pdf.pages[i].to_image(resolution=140)
                pil = im.original.convert("RGB")
                text = _ocr_image(pil)
                if len(text) > len(pages[i]):
                    pages[i] = text
            except Exception:
                continue
        # Name is on page 1
        if n and len(pages[0]) < 40:
            try:
                im = pdf.pages[0].to_image(resolution=110)
                pages[0] = _ocr_image(im.original.convert("RGB")) or pages[0]
            except Exception:
                pass
        return pages


def extract_afs_pdf(uploaded) -> tuple[list, str]:
    """Read the Detailed Income Statement. Line names stay as on the AFS."""
    pages = _pdf_page_texts(uploaded)
    name = ""
    for t in pages[:3]:
        for line in t.splitlines():
            line = re.sub(r"\s+", " ", line).strip()
            if re.search(r"homeowners|body corporate|association npc", line, re.I) and len(line) > 8:
                name = line
                break
        if name:
            break
    hits = [
        i
        for i, t in enumerate(pages)
        if re.search(r"detailed\s*income\s*statement", t, re.I) and len(t) > 200
    ]
    if not hits:
        hits = [
            i
            for i, t in enumerate(pages)
            if re.search(r"statement of comprehensive income", t, re.I) and len(t) > 200
        ]
    if not hits:
        return [], name
    run = [hits[-1]]
    for i in reversed(hits[:-1]):
        if i == run[0] - 1:
            run.insert(0, i)
        else:
            break
    chunks = [pages[run[0]]]
    for t in pages[run[0] + 1 :]:
        chunks.append(t)
        if re.search(r"supplementary information presented|notes to the financial statements", t, re.I):
            break
    rows = []
    for raw in "\n".join(chunks).splitlines():
        line = re.sub(r"\s+", " ", raw).strip()
        if not line:
            continue
        desc, nums = _peel_afs(line)
        if len(desc) < 3 or not nums:
            continue
        if AFS_HEADING.search(desc) or AFS_TOTAL.search(desc) or AFS_BS.search(desc):
            continue
        if re.match(r"^\d+$", desc):
            continue
        actual = abs(float(nums[0]))
        rows.append({"desc": desc, "actual": actual})
    return rows, name


def sections_from_afs(rows: list) -> dict:
    secs = {k: [] for k in default_sections()}
    saw_csos_inc = False
    for src in rows:
        desc = src["desc"]
        actual = float(src["actual"] or 0)
        fam = family(desc)
        if fam == "csos_col":
            continue
        if re.match(r"^(repairs and maintenance|salaries(& ?wages)?)$", desc, re.I):
            continue
        sec = section_for(desc)
        if fam == "csos_inc":
            if saw_csos_inc:
                sec = "expenditure"
            else:
                saw_csos_inc = True
                sec = "levy"
        non_cash = bool(re.search(r"depreciation|scrapping|fair value|impairment", desc, re.I))
        item = row(
            desc,
            "Non-cash on the financial statements. Left at R0 so it does not inflate levies."
            if non_cash
            else "Line name from this complex’s financial statements.",
        )
        item["actual"] = actual
        item["yearly"] = 0.0 if non_cash else actual
        item["pct"] = 0.0
        item["is_recovery"] = "recover" in norm(desc) and sec == "municipal"
        if fam == "ins_claim":
            item["note"] = "Put this on Recovery income and pick the repair, or type the payout on the repair line. Do not do both."
            item["yearly"] = 0.0
            sec = "recoveries_other"
        secs[sec].append(item)
    if not any(family(i["desc"]) == "ordinary" for i in secs["levy"]):
        ordinary = row(
            "Ordinary Levies",
            "Added so levies can be calculated. Name will follow the AFS if it had a levy line.",
        )
        ordinary["yearly"] = 0.0
        secs["levy"].insert(0, ordinary)
    if not any("reserve" in i["desc"].lower() for i in secs["levy"]):
        insert_at = 1 if secs["levy"] else 0
        secs["levy"].insert(
            insert_at,
            row("Reserve Fund Contribution", "Not always a separate AFS line. Type the yearly amount trustees want."),
        )
    if not secs["special"]:
        secs["special"] = [row("Maintenance project 1"), row("Maintenance project 2")]
    if not secs["tax"]:
        secs["tax"] = [row("Taxation Payable", "Based on taxable investment income.")]
    return secs


def _dedupe_headers(headers: list) -> list:
    seen, cols = {}, []
    for c in headers:
        c = str(c).strip() or "col"
        if c in seen:
            seen[c] += 1
            cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 0
            cols.append(c)
    return cols


def _pq_from_frame(raw: pd.DataFrame) -> tuple[list, str]:
    """Find a header row with a unit column and a PQ / ratio column. Sum near 100 is treated as percent.
    An empty PQ column still loads. Every unit then pays the same."""
    if raw is None or raw.empty:
        raise ValueError("Empty sheet.")
    header_idx = None
    unit_only = None
    for i in range(min(25, len(raw))):
        cells = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
        has_unit = any(re.search(r"unit|erf|stand|plot|door|owner|customer|section|\bcode\b", c) for c in cells)
        has_pq = any(re.search(r"\bpq\b|quota|ratio|share", c) for c in cells)
        if has_unit and has_pq:
            header_idx = i
            break
        if has_unit and unit_only is None:
            unit_only = i
    if header_idx is None:
        header_idx = unit_only
    if header_idx is None:
        raise ValueError("No header row with a unit column.")
    cols = _dedupe_headers(raw.iloc[header_idx].tolist())
    body = raw.iloc[header_idx + 1 :].copy()
    body.columns = cols

    unit_candidates = [
        c for c in body.columns
        if re.search(r"customer code|owner code|account code|unit|erf|stand|plot|door|owner|code|section", str(c), re.I)
        and "size" not in str(c).lower()
    ]
    unit_col = None
    for c in unit_candidates:
        sample = body[c].astype(str).head(25)
        if "customer" in str(c).lower() and sample.str.contains(r"[A-Za-z]", regex=True).any():
            unit_col = c
            break
    if unit_col is None:
        for c in unit_candidates:
            sample = body[c].astype(str).head(25)
            if sample.str.contains(r"[A-Za-z0-9]", regex=True).any():
                unit_col = c
                break
    if unit_col is None and unit_candidates:
        unit_col = unit_candidates[0]

    ratio_cols = [c for c in body.columns if re.search(r"ratio", str(c), re.I)]
    pq_cols = [
        c for c in body.columns
        if re.search(r"\bpq\b|participation|quota", str(c), re.I) and not re.search(r"ratio", str(c), re.I)
    ]
    ratio_col = next((c for c in ratio_cols if re.fullmatch(r"ratio\s*1", str(c).strip(), re.I)), None)
    if ratio_col is None and ratio_cols:
        ratio_col = ratio_cols[0]
    pq_col = pq_cols[0] if pq_cols else None
    if not unit_col:
        raise ValueError("Need a unit column. Found: " + ", ".join(str(c) for c in cols))

    names = body[unit_col].astype(str).str.strip()
    names = names[~names.str.lower().isin({"", "nan", "none", "total", "totals"})]
    names = names[~names.str.contains(r"^total\b", case=False, na=False)]
    labels = [x for x in names.tolist() if str(x).strip()]
    if not labels:
        raise ValueError(f"No unit rows under {unit_col}.")

    def _same(reason: str):
        records = equal_pq_records(0, labels)
        return records, (
            f"Loaded {len(records)} units. {reason} Each unit pays the same. Ratios and PQs add to 1."
        )

    def _as_share(col):
        nums = pd.to_numeric(body[col], errors="coerce").fillna(0.0)
        total = float(nums.sum())
        note = ""
        if 50 < total < 150:
            nums = nums / 100.0
            total = float(nums.sum())
            note = " Percentages were divided by 100."
        return nums, total, note

    if ratio_col is None and pq_col is None:
        return _same("No ratio or PQ column.")

    ratio_nums, ratio_total, ratio_note = (_as_share(ratio_col) if ratio_col is not None else (None, 0.0, ""))
    pq_nums, pq_total, pq_note = (_as_share(pq_col) if pq_col is not None else (None, 0.0, ""))
    if ratio_total < 0.0001 and pq_total < 0.0001:
        return _same("The ratio and PQ columns were empty.")
    if ratio_total < 0.0001:
        ratio_nums, ratio_total, ratio_note = pq_nums, pq_total, ""
        ratio_note = " No ratio column, so the levy uses the PQ as well."
    if pq_total < 0.0001:
        pq_nums, pq_total, pq_note = ratio_nums, ratio_total, ""
        pq_note = " No PQ column, so the reserve uses the ratio as well."

    clean = pd.DataFrame({
        "Unit": body[unit_col].astype(str).str.strip(),
        "Ratio": ratio_nums,
        "PQ": pq_nums,
    })
    clean = clean[~clean["Unit"].str.lower().isin({"", "nan", "none", "total", "totals"})]
    clean = clean[~clean["Unit"].str.contains(r"^total\b", case=False, na=False)].reset_index(drop=True)
    if clean.empty:
        raise ValueError(f"No unit rows under {unit_col}.")
    note = ""
    if abs(float(clean["Ratio"].sum()) - 1) > 0.02:
        note += f" Warning: ratios add to {float(clean['Ratio'].sum()):.4f}, not 1.000."
    if abs(float(clean["PQ"].sum()) - 1) > 0.02:
        note += f" Warning: PQs add to {float(clean['PQ'].sum()):.4f}, not 1.000."
    msg = (
        f"Loaded {len(clean)} units. Levy ratios add to {float(clean['Ratio'].sum()):.6f}. "
        f"Reserve PQs add to {float(clean['PQ'].sum()):.6f}.{ratio_note}{pq_note}{note}"
    )
    return clean.to_dict("records"), msg


def equal_pq_records(count: int = 0, names: list | None = None) -> list:
    """Every unit the same share. The last unit takes the rounding so the ratios add to 1."""
    labels = [str(x).strip() for x in (names or []) if str(x).strip()]
    if not labels:
        n = int(count or 0)
        if n < 1:
            return []
        labels = [f"Unit {i}" for i in range(1, n + 1)]
    n = len(labels)
    share = round(1.0 / n, 10)
    running = 0.0
    records = []
    for i, label in enumerate(labels):
        if i == n - 1:
            pq = round(1.0 - running, 10)
        else:
            pq = share
            running = round(running + share, 10)
        records.append({"Unit": label, "PQ": pq, "Ratio": pq})
    return records


def parse_pq_upload(uploaded):
    """WeConnectU unit file, a two-column sheet, or this app’s workbook (the PQ sheet, not the first tab)."""
    name = str(getattr(uploaded, "name", "") or "").lower()
    if hasattr(uploaded, "getvalue"):
        raw_bytes = uploaded.getvalue()
    elif hasattr(uploaded, "read"):
        raw_bytes = uploaded.read()
    else:
        raw_bytes = uploaded
    bio = BytesIO(raw_bytes)
    frames = []
    if name.endswith(".csv") or (isinstance(raw_bytes, (bytes, bytearray)) and not name.endswith((".xlsx", ".xls", ".xlsm"))):
        frames.append(pd.read_csv(bio, header=None))
    else:
        xl = pd.ExcelFile(bio)
        names = list(xl.sheet_names)
        ordered = sorted(names, key=lambda n: (0 if re.search(r"pq|ratio|unit|levy", n, re.I) else 1))
        for n in ordered:
            if str(n).startswith("_"):
                continue
            frames.append(pd.read_excel(xl, sheet_name=n, header=None))
    errors = []
    for frame in frames:
        try:
            return _pq_from_frame(frame)
        except Exception as e:
            errors.append(str(e))
    raise ValueError(errors[-1] if errors else "Could not find unit ratios in this file.")


def match_into(extracted: list, sections: dict) -> tuple[dict, int]:
    nxt = {k: [dict(x) for x in v] for k, v in sections.items()}
    used = set()
    added = 0
    flat = [(k, it) for k, items in nxt.items() for it in items]
    leftover = []
    for src in extracted:
        fam = family(src["desc"])
        if fam == "csos_col":
            continue
        if src.get("section") == "special":
            leftover.append(src)
            continue
        best, score = None, 0.0
        for key, it in flat:
            mark = f"{key}:{it['id']}"
            if mark in used:
                continue
            if fam and family(it["desc"]) and fam != family(it["desc"]):
                continue
            if ("reserve" in norm(src["desc"]) and "eskom" in norm(it["desc"])) or (
                "eskom" in norm(src["desc"]) and "reserve" in norm(it["desc"])
            ):
                continue
            nd, ni = norm(src["desc"]), norm(it["desc"])
            if nd != ni:
                continue
            sc = 1.0
            if sc > score:
                if src.get("actual") and it.get("actual"):
                    a1, a2 = abs(float(src["actual"])), abs(float(it.get("actual") or 0))
                    if a2 > 1 and max(a1, a2) / max(min(a1, a2), 1) > 15 and sc < 0.98:
                        continue
                score, best = sc, (key, it)
        if best:
            key, it = best
            used.add(f"{key}:{it['id']}")
            it["actual"] = src["actual"]
            if src.get("gl"):
                it["gl"] = src["gl"]
            if fam in ("hoa_levy_inc", "hoa_csos_inc", "hoa_levy_exp", "hoa_csos_exp", "ins_bill"):
                it["desc"] = src["desc"]
            if it.get("is_recovery"):
                it["yearly"] = src["actual"]
            else:
                it["yearly"] = src["actual"] * (1 + float(it.get("pct") or 0) / 100)
        else:
            leftover.append(src)
    for src in leftover:
        fam = family(src["desc"])
        if fam == "csos_col":
            continue
        sec = src.get("section") or section_for(src["desc"])
        if src.get("section") == "special":
            sec = "special"
        elif src.get("section") and src.get("section") != "special":
            sec = src["section"]
        elif section_for(src["desc"]) == "special":
            sec = "special"
        if fam:
            existing = next((i for i in nxt.get(sec) or [] if family(i["desc"]) == fam), None)
            if existing and not re.fullmatch(r"special project \d+|maintenance project \d+", norm(existing.get("desc") or "")):
                existing["actual"] = float(existing["actual"] or 0) + src["actual"]
                if src.get("gl") and not existing.get("gl"):
                    existing["gl"] = src["gl"]
                continue
        if sec == "special":
            hit = next((
                i for i in (nxt.get("special") or [])
                if norm(i.get("desc") or "") == norm(src["desc"]) or _same_job(i.get("desc") or "", src["desc"])
            ), None)
            if hit is not None:
                if float(src.get("actual") or 0) > 0.5:
                    hit["actual"] = float(src["actual"])
                bud = float(src.get("budget") or 0)
                if bud > 0.5 and float(hit.get("this_budget") or 0) < 0.5 and "actual_budget" not in hit:
                    hit["this_budget"] = bud
                if src.get("gl") and not hit.get("gl"):
                    hit["gl"] = src["gl"]
                continue
        extra = row(src["desc"], "Added from WeConnectU for this complex")
        extra["actual"] = src["actual"]
        if sec == "special":
            extra["this_budget"] = float(src.get("budget") or 0)
            extra["yearly"] = 0.0
            extra["note"] = "From the actual-vs-budget file. Spent is what was paid. The budget year still comes from the 10-year plan."
        else:
            extra["yearly"] = src["actual"]
        extra["gl"] = src.get("gl") or ""
        extra["is_recovery"] = "recover" in norm(src["desc"]) and sec == "municipal"
        nxt[sec].append(extra)
        added += 1
    real_special = [
        i for i in nxt.get("special") or []
        if not re.fullmatch(r"special project \d+|maintenance project \d+", norm(i.get("desc") or ""))
        and (float(i.get("actual") or 0) > 0.5 or float(i.get("yearly") or 0) > 0.5)
    ]
    if real_special:
        nxt["special"] = real_special
    return nxt, added


def sort_lines(items: list, how: str) -> list:
    """Reorder only. Amounts stay as they are."""
    rows = list(items)

    def gl_key(r):
        parts = [int(p) for p in re.findall(r"\d+", r.get("gl") or "")]
        return (0 if parts else 1, parts, (r.get("desc") or "").lower())

    if how == "gl":
        rows.sort(key=gl_key)
    else:
        rows.sort(key=lambda r: (r.get("desc") or "").lower())
    return rows


def items_to_df(items: list, rm: bool, recover: bool = False, income: bool = False, claims: bool = False, claim_map: dict | None = None, reserve_tick: bool = False, show_gl: bool = False, move: bool = False, plan: bool = False, goes: bool = False) -> pd.DataFrame:
    recs = []
    show_extra = rm or recover
    for it in items:
        actual = float(it.get("actual") or 0)
        yearly = float(it.get("yearly") or 0)
        stored = float(it.get("pct") or 0)
        pct = pct_from_amounts(actual, yearly) if actual >= 0.5 else stored
        ins = float(it.get("insurance") or 0)
        own = float(it.get("owner_recovery") or 0)
        net = max(0.0, yearly - ins - own) if show_extra else abs(yearly)
        funded = float(it.get("reserve_funded") or 0)
        if it.get("reserve_pays") and funded < 0.5:
            funded = net
        net = max(0.0, net - min(funded, net))
        if plan:
            rec = {
                "GL code": it.get("gl") or "",
                "Description": it["desc"],
                "Budgeted this year": float(it.get("this_budget") or 0),
                "Actual": actual,
                "Over / under": actual - float(it.get("this_budget") or 0),
                "Next year": yearly,
                "Monthly": yearly / 12.0,
                "Notes": it.get("note") or "",
            }
            recs.append(rec)
            continue
        rec = {
            "Description": it["desc"],
            "Actual": actual,
            "% Increase": round(pct, 2),
            "Budgeted yearly": yearly,
            "Monthly": net / 12.0,
            "Notes": it.get("note") or "",
        }
        if show_gl:
            rec["GL code"] = it.get("gl") or ""
        if rm:
            rec["Insurance payout"] = ins
        if recover:
            rec["Cost recoveries"] = own
        if reserve_tick:
            rec["Funded by reserve"] = funded if funded > 0.5 else 0.0
        if income:
            rec["Lowers the ordinary levy"] = bool(it.get("reduces_levy")) and levy_line_can_reduce(it.get("desc") or "")
        if goes:
            rec["Goes to"] = (it.get("goes_to") or "").strip() or "— stays on the invoice —"
        if claims:
            rec["Comes off this cost"] = (it.get("claim_against") or "").strip() or "— none —"
        if move:
            rec["Move to"] = "Stay"
        recs.append(rec)
    if plan:
        cols = ["GL code", "Description", "Budgeted this year", "Actual", "Over / under", "Next year", "Monthly", "Notes"]
        if not recs:
            return pd.DataFrame(columns=cols)
        return pd.DataFrame(recs)[cols]
    cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Monthly", "Notes"]
    if income:
        cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Monthly", "Lowers the ordinary levy", "Notes"]
    if goes:
        cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Monthly", "Lowers the ordinary levy", "Goes to", "Notes"]
    if claims:
        cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Monthly", "Comes off this cost", "Notes"]
    if rm:
        cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Monthly", "Insurance payout", "Notes"]
    if recover:
        cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Cost recoveries", "Monthly", "Notes"]
        if rm:
            cols = ["Description", "Actual", "% Increase", "Budgeted yearly", "Insurance payout", "Cost recoveries", "Monthly", "Notes"]
    if reserve_tick and "Funded by reserve" not in cols:
        cols = cols[: cols.index("Monthly")] + ["Funded by reserve"] + cols[cols.index("Monthly") :]
    if show_gl and "GL code" not in cols:
        cols = ["Description", "GL code"] + cols[1:]
    if move:
        cols = cols + ["Move to"]
    if not recs:
        return pd.DataFrame(columns=cols)
    return pd.DataFrame(recs)[cols]


def cell_num(v) -> float:
    """A number from the grid. 100 000,00 is 100000. The comma is the cents, not an extra zero."""
    if v is None or isinstance(v, bool):
        return 0.0
    try:
        if isinstance(v, float) and pd.isna(v):
            return 0.0
    except Exception:
        pass
    if isinstance(v, str):
        n = num(v.replace("%", ""))
        return 0.0 if n is None else float(n)
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def save_editor(edited: pd.DataFrame, previous: list, rm: bool, municipal: bool = False, plan: bool = False, keep_blank: bool = False) -> list:
    out = []
    records = edited.to_dict("records")
    for i, rec in enumerate(records):
        desc = str(rec.get("Description") or "").strip()
        if desc.lower() in ("none", "nan"):
            desc = ""
        if not desc and not keep_blank:
            continue
        prev = {}
        if i < len(previous) and norm(previous[i].get("desc") or "") == norm(desc):
            prev = previous[i]
        else:
            hits = [p for p in previous if norm(p.get("desc") or "") == norm(desc)]
            if len(hits) == 1:
                prev = hits[0]
            elif i < len(previous):
                prev = previous[i]
        actual = abs(cell_num(rec.get("Actual")))
        if plan:
            yearly = abs(cell_num(rec.get("Next year")))
            pct = 0.0
            edit_mode = "amount"
            this_budget = abs(cell_num(rec.get("Budgeted this year")))
        else:
            yearly = None
            this_budget = float(prev.get("this_budget") or 0)
        pct = cell_num(rec.get("% Increase")) if not plan else 0.0
        if not plan:
            yearly = abs(cell_num(rec.get("Budgeted yearly")))
        ins = cell_num(rec.get("Insurance payout")) if rm else float(prev.get("insurance") or 0)
        if "Cost recoveries" in rec:
            own = abs(cell_num(rec.get("Cost recoveries")))
        elif "Recovered from some owners" in rec:
            own = abs(cell_num(rec.get("Recovered from some owners")))
        else:
            own = float(prev.get("owner_recovery") or 0)
        if "Lowers the ordinary levy" in rec:
            flag = rec.get("Lowers the ordinary levy")
            reduces = False if flag is None or (isinstance(flag, float) and pd.isna(flag)) else bool(flag)
        elif "Lower the levies" in rec:
            flag = rec.get("Lower the levies")
            reduces = False if flag is None or (isinstance(flag, float) and pd.isna(flag)) else bool(flag)
        else:
            reduces = bool(prev.get("reduces_levy"))
        if not levy_line_can_reduce(desc):
            reduces = False
        if "Comes off this cost" in rec:
            against = clean_note(rec.get("Comes off this cost"))
            if against.lower() in ("", "— none —", "- none -", "none"):
                against = ""
        else:
            against = prev.get("claim_against") or ""
        if "Goes to" in rec:
            goes = clean_note(rec.get("Goes to"))
            if goes.lower() in ("", "— stays on the invoice —", "- stays on the invoice -", "none", "stays on the invoice"):
                goes = ""
        else:
            goes = prev.get("goes_to") or ""
        if family(desc) in ("ordinary", "reserve", "csos_inc"):
            goes = ""
        if "GL code" in rec:
            gl = clean_note(rec.get("GL code"))
        else:
            gl = prev.get("gl") or ""
        if "Funded by reserve" in rec:
            funded = abs(cell_num(rec.get("Funded by reserve")))
        elif "Reserve pays this" in rec:
            flag = rec.get("Reserve pays this")
            pays = False if flag is None or (isinstance(flag, float) and pd.isna(flag)) else bool(flag)
            funded = yearly if pays else 0.0
        else:
            funded = float(prev.get("reserve_funded") or 0)
            if prev.get("reserve_pays") and funded < 0.5:
                funded = yearly
        move_to = str(rec.get("Move to") or "Stay").strip() or "Stay"
        if plan:
            edit_mode = "amount"
            pct = 0.0
        else:
            old_actual = abs(float(prev.get("actual") or 0))
            old_y = abs(float(prev.get("yearly") or 0))
            shown_pct = round(pct_from_amounts(old_actual, old_y), 2) if old_actual >= 0.5 else round(float(prev.get("pct") or 0), 2)
            pct_changed = abs(round(pct, 2) - shown_pct) > 0.05
            y_changed = abs(yearly - old_y) > 0.5
            if pct_changed and actual >= 0.5:
                yearly = round(actual * (1 + pct / 100.0), 2)
                edit_mode = "pct"
            elif y_changed:
                pct = pct_from_amounts(actual, yearly) if actual >= 0.5 else pct
                edit_mode = "amount"
            else:
                edit_mode = prev.get("edit_mode") or "pct"
                if actual >= 0.5 and edit_mode != "amount":
                    pct = pct_from_amounts(actual, yearly)
        if "Notes" not in rec or rec.get("Notes") is None or (
            isinstance(rec.get("Notes"), float) and pd.isna(rec.get("Notes"))
        ):
            note = prev.get("note") or ""
        else:
            note = clean_note(rec.get("Notes"))
        recovery = municipal and is_muni_recovery(desc, prev.get("is_recovery"))
        out.append({
            "id": prev.get("id") or uid(),
            "desc": desc,
            "actual": actual,
            "pct": pct,
            "yearly": yearly,
            "insurance": ins,
            "owner_recovery": own,
            "note": note,
            "is_recovery": recovery,
            "reduces_levy": reduces,
            "claim_against": against,
            "goes_to": goes,
            "edit_mode": edit_mode,
            "reserve_pays": funded > 0.5,
            "reserve_funded": funded,
            "subs": list(prev.get("subs") or []),
            "move_to": move_to,
            "gl": gl,
            "this_budget": this_budget,
            "manual": True if not prev else bool(prev.get("manual")),
            "note_edited": bool(prev.get("note_edited")) or (note != (prev.get("note") or "")),
        })
    return out


def _plain_plan_fields(cells: list) -> tuple:
    """A paste with no year headings: name, first cycle, frequency, then the year amounts."""
    desc = ""
    rest = []
    for v in cells:
        s = str(v or "").strip()
        if not desc:
            if s and re.search(r"[A-Za-z]", s) and num(s) is None:
                desc = s
            continue
        rest.append(v)
    first = ""
    freq = ""
    idx = 0
    if idx < len(rest):
        n = num(rest[idx])
        if n is not None and 2020 <= n <= 2045:
            first = int(n)
            idx += 1
    if idx < len(rest):
        raw = str(rest[idx] or "").strip()
        n = num(rest[idx]) if raw else None
        if raw == "" or (n is not None and 1 <= n <= 30):
            if n is not None:
                freq = int(n)
            idx += 1
    years = []
    for v in rest[idx:]:
        n = num(v)
        if n is None and str(v or "").strip() == "":
            years.append(0.0)
        elif n is None:
            break
        else:
            years.append(float(n))
    return desc, first, freq, (years + [0.0] * 10)[:10]


def _explode_amount_list(cell: str) -> list[str]:
    """'1,200,000, 0, 50,000' is three amounts. '100 000,00' stays one amount."""
    s = str(cell or "").strip()
    if "," not in s or re.search(r"[A-Za-z]", s):
        return [cell]
    if re.fullmatch(r"-?\d{1,3}(?: \d{3})*,\d{1,2}", s) or re.fullmatch(r"-?\d+,\d{1,2}", s):
        return [cell]
    if re.fullmatch(r"-?\d{1,3}(?:,\d{3})+(?:\.\d+)?", s):
        return [cell]
    protected = re.sub(r"\d{1,3}(?: \d{3})+,\d{1,2}", lambda m: m.group(0).replace(",", "\x00"), s)
    protected = re.sub(r"\d{1,3}(?:,\d{3})+(?:\.\d+)?", lambda m: m.group(0).replace(",", "\x00"), protected)
    protected = re.sub(r"(?<!\d)\d+,\d{2}(?![\d\x00])", lambda m: m.group(0).replace(",", "\x00"), protected)
    if "," not in protected:
        return [cell]
    return [p.strip().replace("\x00", ",") for p in protected.split(",")]


def _split_plan_line(line: str) -> list[str]:
    """Excel uses tabs. A typed line uses commas. A comma inside 1,200,000 is not a new column."""
    line = line.replace("\xa0", " ").replace("\u202f", " ").rstrip("\r")
    if "\t" in line:
        cells = [c.strip() for c in line.split("\t")]
        out = []
        for c in cells:
            out.extend(_explode_amount_list(c))
        return out
    if re.search(r"\s{2,}", line):
        out = []
        for c in re.split(r"\s{2,}", line):
            out.extend(_explode_amount_list(c.strip()))
        return out
    if "," in line:
        protected = re.sub(r'"[^"]*"', lambda m: m.group(0).replace(",", "\x00"), line)
        protected = re.sub(r"\d{1,3}(?: \d{3})+,\d{1,2}", lambda m: m.group(0).replace(",", "\x00"), protected)
        protected = re.sub(
            r"(?<!\d)(\d{1,3}(?:,\d{3})+(?:\.\d+)?)",
            lambda m: m.group(1).replace(",", "\x00"),
            protected,
        )
        protected = re.sub(r"(?<!\d)(\d+,\d{2})(?![\d\x00])", lambda m: m.group(1).replace(",", "\x00"), protected)
        parts = []
        for p in protected.split(","):
            p = p.strip().replace("\x00", ",").strip()
            if len(p) >= 2 and p[0] == '"' and p[-1] == '"':
                p = p[1:-1].replace('"', "").strip()
            parts.append(p)
        return parts
    return [line.strip()]


def parse_ymp_paste(text: str, start_year: int | None = None) -> list:
    rows = []
    for line in (text or "").splitlines():
        line = line.replace("\xa0", " ").rstrip()
        if not line.strip():
            continue
        rows.append(_split_plan_line(line))
    if not rows:
        return []
    width = max(len(r) for r in rows)
    padded = [r + [""] * (width - len(r)) for r in rows]
    return parse_ymp_sheet(pd.DataFrame(padded), start_year)


def parse_ymp_sheet(df, start_year: int | None = None) -> list:
    """Read a 10-year plan as it stands. Do not invent a total or a current estimate."""
    start_year = int(start_year or NOW_YEAR)
    header_row = None
    year_cols = []
    cal_pairs = []
    for i in range(len(df)):
        raw = [df.iat[i, j] for j in range(df.shape[1])]
        cals = []
        for j, v in enumerate(raw):
            year = _cell_year(v)
            if year:
                cals.append((j, year))
        if len(cals) >= 6 and (header_row is None or len(cals) > len(cal_pairs)):
            header_row = i
            cal_pairs = cals
    if cal_pairs:
        by_year = {}
        for col, yr in cal_pairs:
            by_year.setdefault(yr, col)
        year_cols = [by_year.get(PLAN_BASE + k) for k in range(PLAN_SLOTS)]
    first_year_col = min((c for c in year_cols if c is not None), default=None)
    estimate_col = first_col = freq_col = None
    if header_row is not None:
        for extra in range(0, 3):
            row_i = header_row + extra
            if row_i >= len(df):
                break
            stop = first_year_col if first_year_col is not None else df.shape[1]
            for j in range(stop):
                label = str(df.iat[row_i, j] or "").strip().lower()
                if not label:
                    continue
                if estimate_col is None and ("estimate" in label or label == "current"):
                    estimate_col = j
                if freq_col is None and "freq" in label:
                    freq_col = j
                if first_col is None and ("first" in label or "cycle" in label):
                    first_col = j
    projects = []
    start = (header_row + 1) if header_row is not None else 0
    for r in range(start, len(df)):
        cells = [df.iat[r, j] if j < df.shape[1] else None for j in range(df.shape[1])]
        texts = []
        limit = first_year_col if first_year_col is not None else min(6, len(cells))
        for j in range(limit):
            s = str(cells[j] or "").strip()
            if not s or s.lower() in ("nan", "none"):
                continue
            if _cell_year(cells[j]) or (num(s) is not None and not re.search(r"[A-Za-z]", s)):
                continue
            texts.append(s)
        if not texts:
            for v in cells:
                s = str(v or "").strip()
                if s and re.search(r"[A-Za-z]", s) and num(s) is None:
                    texts.append(s)
                    break
        if not texts:
            continue
        desc = " — ".join(dict.fromkeys(texts))
        if all(_plan_header_word(part) for part in texts):
            continue
        if re.search(r"\b(total|subtotal|sub-total|grand total)\b", desc, re.I):
            continue
        if year_cols:
            years = []
            for c in year_cols:
                if c is None or c >= len(cells):
                    years.append(0.0)
                else:
                    years.append(float(num(cells[c]) or 0))
            years = (years + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
        else:
            plain_desc, plain_first, plain_freq, years = _plain_plan_fields(cells)
            if plain_desc:
                desc = plain_desc
            first = plain_first
            freq = plain_freq
        est = 0.0
        if estimate_col is not None and estimate_col < len(cells):
            est = float(num(cells[estimate_col]) or 0)
        if year_cols:
            first = ""
            freq = ""
            if first_col is not None and first_col < len(cells) and num(cells[first_col]) is not None:
                first = int(num(cells[first_col]))
            elif any(2020 <= (num(cells[j]) or 0) <= 2045 for j in range(limit)):
                for j in range(limit):
                    n = num(cells[j])
                    if n is not None and 2020 <= n <= 2045:
                        first = int(n)
                        break
            if freq_col is not None and freq_col < len(cells) and num(cells[freq_col]) is not None:
                freq = int(num(cells[freq_col]))
        note = ""
        used = {c for c in year_cols if c is not None}
        for col in (estimate_col, first_col, freq_col):
            if col is not None:
                used.add(col)
        for j, v in enumerate(cells):
            if j < limit or j in used:
                continue
            s = str(v or "").strip()
            if not s or s.lower() in ("nan", "none") or s in texts:
                continue
            if num(s) is not None and not re.search(r"[A-Za-z]", s):
                continue
            if re.search(r"[A-Za-z]", s):
                note = s
        projects.append({
            "desc": desc,
            "years": (list(years) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS],
            "first_cycle": first,
            "freq": freq,
            "estimate": est,
            "note": note,
        })
    return projects


def _plan_header_word(text: str) -> bool:
    return bool(re.fullmatch(
        r"(projects?|first(\s*cycle)?|frequency(\s*of\s*cycles)?|current(\s*estimate)?|estimate|"
        r"year\s*\d+|tear\s*\d+|y\d+|notes?)",
        str(text or "").strip(),
        re.I,
    ))


def _cell_year(v):
    """2026, a date, or 2026/2027. Nothing else."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if hasattr(v, "year") and not isinstance(v, (int, float, str)):
        try:
            y = int(v.year)
            if 2020 <= y <= 2045:
                return y
        except Exception:
            pass
    s = str(v).strip().replace(".0", "")
    m = re.match(r"^(20[2-4]\d)", s)
    if m and not re.search(r"[A-Za-z]", s):
        return int(m.group(1))
    return None


def plan_start_year(state: dict) -> int:
    """Stored plans start in 2025, so the year before a 2026 budget has a column."""
    return PLAN_BASE


def _fin_dates(text: str) -> list[tuple[int, int, int]]:
    """Dates typed on the left, as day, month, year."""
    out = []
    for day, month, year in re.findall(r"(\d{1,2})[-/.](\d{1,2})[-/.](20\d{2})", text or ""):
        out.append((int(day), int(month), int(year)))
    return out


def fy_is_split(state: dict) -> bool:
    """True when the budget year crosses 31 December, such as July to June."""
    dates = _fin_dates(state.get("fin_year") or "")
    if dates:
        return dates[-1][1] != 12
    found = [int(y) for y in re.findall(r"20\d{2}", state.get("fin_year") or "")]
    return len(found) >= 2 and found[-1] != found[0]


def year_heading(state: dict, start_year: int) -> str:
    """2026/2027 when the year-end crosses December. 2026 when it does not."""
    if fy_is_split(state):
        return f"{start_year}/{start_year + 1}"
    return str(start_year)


def plan_column_years(state: dict) -> list[int]:
    """Ten columns. The first is the spend year. The second is the year typed on the left."""
    start, _end = financial_year_pair(state)
    first = start - 1
    return [first + i for i in range(10)]


def budget_calendar_year(state: dict) -> int:
    """The year the budget starts. 30-06-2027 means the 2026/2027 budget, which starts in 2026."""
    return financial_year_pair(state)[0]


def financial_year_pair(state: dict) -> tuple[int, int]:
    """The budget year is the year that ends on the end date.
    01-07-2026 / 30-06-2027 and 01-07-2025 / 30-06-2027 are both the 2026/2027 budget.
    The spend year is the one before it, 2025/2026.
    A 31 December year-end stays one calendar year.
    """
    dates = _fin_dates(state.get("fin_year") or "")
    if len(dates) >= 2:
        _day, month, year = dates[-1]
        if month == 12:
            return year, year
        return year - 1, year
    found = [int(y) for y in re.findall(r"20\d{2}", state.get("fin_year") or "")]
    start = found[0] if found else NOW_YEAR
    end = found[-1] if len(found) >= 2 and found[-1] != start else start + 1
    if end == start:
        return start, start
    return end - 1, end


def actual_year_label(state: dict) -> str:
    start, _end = financial_year_pair(state)
    return year_heading(state, start - 1)


def budget_year_label(state: dict) -> str:
    start, _end = financial_year_pair(state)
    return year_heading(state, start)


def plan_amount(years, year: int) -> float:
    idx = int(year) - PLAN_BASE
    years = list(years or [])
    if 0 <= idx < len(years):
        return float(years[idx] or 0)
    return 0.0


def budget_plan_year(state: dict) -> int:
    """The plan column for the budget being written. 01-03-2026 / 28-02-2027 uses 2026, not 2027."""
    start, _end = financial_year_pair(state)
    return start


def straighten_plan(state: dict) -> None:
    """Keep plan amounts on the same calendar year. Old files stored 2026 in the first slot."""
    if state.get("plan_base") != PLAN_BASE:
        for p in state.get("ymp") or []:
            years = list(p.get("years") or [])
            years = [0.0] + years
            p["years"] = (years + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
        state["plan_base"] = PLAN_BASE
        return
    for p in state.get("ymp") or []:
        p["years"] = (list(p.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]


def _rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _r0(n: float) -> str:
    return f"R {abs(float(n or 0)):,.0f}"


def _typical_share(state: dict):
    """Most common positive PQ, and a plain name for that owner."""
    pos = [float(u.get("PQ") or 0) for u in (state.get("pq") or []) if float(u.get("PQ") or 0) > 1e-8]
    if not pos:
        return None, "the complex"
    from collections import Counter
    share = Counter(round(p, 6) for p in pos).most_common(1)[0][0]
    if max(pos) - share < 1e-5 and min(pos) > share * 0.9:
        return share, "each owner"
    return share, "a full erf"


def deck_rands(n: float) -> str:
    """Slide money: R5,031,790. No cents."""
    return f"R{abs(float(n or 0)):,.0f}"


def _section_yearly(state: dict, key: str) -> float:
    return sum(abs(float(r.get("yearly") or 0)) for r in (state.get("sections") or {}).get(key) or [])


def _cost_matching(state: dict, words: tuple) -> float:
    total = 0.0
    for key in ("expenditure", "rm", "personnel"):
        for r in (state.get("sections") or {}).get(key) or []:
            d = (r.get("desc") or "").lower()
            if any(w in d for w in words):
                total += cost_for_levy(state, r)
    return total


def _plan_names(state: dict, indexes: list, skip: set | None = None) -> tuple[str, set]:
    names = []
    for p in state.get("ymp") or []:
        years = list(p.get("years") or []) + [0.0] * 10
        desc = (p.get("desc") or "").strip()
        if not desc or (skip and desc in skip):
            continue
        if any(float(years[i] or 0) > 1 for i in indexes if i < len(years)):
            names.append(desc)
    if not names:
        return "Nothing listed yet", set()
    text = ", ".join(names[:4])
    if len(names) > 4:
        text += " and more"
    return text, set(names)


def presentation_data(state: dict) -> dict:
    """Numbers for the owner deck. The template's words and pictures stay as they are."""
    apply_levy_lines(state)
    ordinary = float(approved_ordinary(state) or 0)
    share, _who = _typical_share(state)
    units = [u for u in (state.get("pq") or []) if float(u.get("PQ") or 0) > 1e-8]
    n_units = len(units)
    blurbs = {
        "levies": "Day-to-day running of the complex",
        "csos": "A small legal amount we pay over",
        "reserve": "The savings wallet for big repairs",
        "insurance": "Insurance for the buildings, on the invoice",
    }
    bill_lines = []
    for name, yearly, split in pq_bill_lines(state):
        if abs(float(yearly or 0)) < 0.5:
            continue
        if split == "equal":
            monthly = float(yearly) / 12 / max(n_units, 1)
        elif split == "count":
            slots = facility_slots(state, facility_kind(name) or "")
            monthly = float(yearly) / 12 / slots if slots else 0.0
        elif split == "csos":
            monthly = csos_monthly_for_levy(ordinary / 12.0 * share) if share else 0.0
        elif share:
            monthly = float(yearly) / 12 * share
        else:
            monthly = float(yearly) / 12
        low = (name or "").lower()
        if low in blurbs or low == "reserve fund":
            desc = blurbs["reserve"] if "reserve" in low else blurbs.get(low, "Part of this home's bill")
        elif "insurance" in low:
            desc = blurbs["insurance"]
        elif "boat" in low:
            desc = "Only if this home has one. It is not added to every owner's levy."
        elif split == "equal":
            desc = "The same amount for every home"
        else:
            desc = "An extra levy for this complex"
        bill_lines.append({"name": name, "description": desc, "amount": deck_rands(monthly)})
    if not bill_lines:
        bill_lines.append({
            "name": "Levies",
            "description": "Day-to-day running of the complex",
            "amount": deck_rands(ordinary / 12 * (share or 1)),
        })
    monthly_total = 0.0
    for name, yearly, split in pq_bill_lines(state):
        if abs(float(yearly or 0)) < 0.5 or split == "count":
            continue
        if split == "equal":
            monthly_total += float(yearly) / 12 / max(n_units, 1)
        elif split == "csos":
            monthly_total += csos_monthly_for_levy(ordinary / 12.0 * share) if share else 0.0
        elif share:
            monthly_total += float(yearly) / 12 * share
        else:
            monthly_total += float(yearly) / 12
    if monthly_total < 0.5:
        monthly_total = ordinary / 12 * (share or 1)

    security = _cost_matching(state, ("security", "guard", "access control"))
    gardens = _cost_matching(state, ("garden", "landscap", "horticult"))
    city = municipal_net(state)
    tax = sum(cost_for_levy(state, r) for r in (state.get("sections") or {}).get("tax") or [])
    parts = [
        ("Security and the gate", security, "#4FB391"),
        ("The city bill (shared part)", max(0.0, city), "#F6A58C"),
        ("Gardens", gardens, "#8FDCBB"),
        ("Tax on other income", tax, "#F2B84B"),
    ]
    used = 0.0
    kept = []
    for label, amt, color in parts:
        amt = max(0.0, float(amt or 0))
        if amt < 1 or ordinary < 1:
            continue
        if used + amt > ordinary:
            amt = max(0.0, ordinary - used)
        if amt < 1:
            continue
        used += amt
        kept.append((label, amt, color))
    rest = max(0.0, ordinary - used)
    kept.append(("Everything else", rest, "#2E8B6E"))
    rand_split = []
    for label, amt, color in kept:
        pct = 0.0 if ordinary < 1 else round(amt / ordinary * 100, 1)
        rand_split.append({"label": label, "amount": deck_rands(amt), "pct": pct, "color": color})
    # Keep the bars at 100 even after rounding.
    drift = round(100 - sum(x["pct"] for x in rand_split), 1)
    if rand_split and abs(drift) >= 0.1 and ordinary > 1:
        rand_split[-1]["pct"] = round(rand_split[-1]["pct"] + drift, 1)

    balance = float(state.get("reserve_balance") or 0)
    plan_total = 0.0
    for p in state.get("ymp") or []:
        plan_total += sum(float(x or 0) for x in (p.get("years") or []))
    if plan_total > 1:
        fill = max(0, min(100, int(round(balance / plan_total * 100))))
    else:
        fill = 100 if balance > 1 else 0
    reserve_items = []
    seen = set()
    ranked = []
    for p in state.get("ymp") or []:
        years = list(p.get("years") or []) + [0.0] * 10
        desc = (p.get("desc") or "").strip()
        if not desc:
            continue
        for i, amt in enumerate(years[:10]):
            if float(amt or 0) > 1:
                ranked.append((0 if i >= 1 else 1, i, -float(amt), desc, str(PLAN_BASE + i)))
    ranked.sort()
    for _a, _i, _amt, desc, year in ranked:
        if desc in seen:
            continue
        seen.add(desc)
        reserve_items.append({"name": desc, "year": year})
        if len(reserve_items) == 3:
            break
    if not reserve_items:
        reserve_items = [{"name": "No project listed yet", "year": str(NOW_YEAR + 1)}]

    done = [r for r in (state.get("sections") or {}).get("special") or [] if float(r.get("actual") or 0) > 1]
    achievements = [
        {
            "title": (done[0].get("desc") if done else "Work already done"),
            "text": (f"Spent {deck_rands(done[0].get('actual'))} this year." if done else "Say what was finished this year."),
        },
        {"title": "A safer, cared-for home", "text": "Gates, lights and the day-to-day work that owners can see."},
        {"title": "The Jar", "text": f"Saved so far: {deck_rands(balance)}"},
    ]
    risers = []
    for key in ("expenditure", "rm", "personnel"):
        for r in (state.get("sections") or {}).get(key) or []:
            if skip_from_ordinary(r, state):
                continue
            more = cost_for_levy(state, r) - float(r.get("actual") or 0)
            if more > 500:
                risers.append((more, r.get("desc") or "A cost"))
    risers.sort(reverse=True)
    changes = []
    for more, label in risers[:2]:
        changes.append({"title": label, "reason": f"Up by {deck_rands(more)} on last year."})
    while len(changes) < 2:
        changes.append({"title": "The running costs", "reason": "Normal yearly price increases."})
    changes.append({"title": "Everything else", "reason": "Normal yearly price increases."})

    gross, recovered = municipal_split(state, "yearly")
    actual_gaps = municipal_gaps(state, "actual")
    this_txt, this_set = _plan_names(state, [1])
    soon_txt, soon_set = _plan_names(state, [2, 3], skip=this_set)
    later_txt, _later_set = _plan_names(state, [4, 5, 6, 7, 8, 9], skip=this_set | soon_set)
    return {
        "scheme_name": state.get("complex_name") or "Our community",
        "fin_year": state.get("fin_year") or "",
        "ordinary_levy_total": deck_rands(ordinary),
        "monthly_total": deck_rands(monthly_total),
        "bill_lines": bill_lines,
        "rand_split": rand_split,
        "rand_note": "Everything else is people, insurance, repairs and admin.",
        "reserve_balance": deck_rands(balance),
        "reserve_fill_pct": fill,
        "reserve_items": reserve_items,
        "plan_this_year": this_txt,
        "plan_soon": soon_txt,
        "plan_later": later_txt,
        "achievements": achievements,
        "changes": changes,
        "approve_budget": f"{deck_rands(ordinary)} ordinary levies for the year",
        "approve_levy": f"{deck_rands(monthly_total)} a month for a full erf" if share or n_units else f"{deck_rands(monthly_total)} a month for the whole complex — load the PQ file for one home",
        "approve_reserve": f"{deck_rands(reserve_contribution(state))} into the reserve fund",
        "show_other_income": _section_yearly(state, "other") > 1,
        "show_recovery_income": _section_yearly(state, "recoveries_other") > 1,
        "show_utilities": recovered > 1,
        "show_personnel": _section_yearly(state, "personnel") > 1,
        "show_shortfall": any(g.get("gap", 0) > 1 for g in actual_gaps) or (gross - recovered) > 1,
        "show_reserve": balance > 1 or reserve_contribution(state) > 1 or plan_total > 1,
        "_share_known": bool(share or n_units),
        "_city_gross": gross,
    }


def render_budget_deck(data: dict) -> str:
    """Fill the finished deck. The design is not changed."""
    import jinja2
    path = Path(__file__).parent / "domus_budget_template.html"
    env = jinja2.Environment(undefined=jinja2.StrictUndefined, autoescape=False)
    tpl = env.from_string(path.read_text(encoding="utf-8"))
    fields = {k: v for k, v in data.items() if not str(k).startswith("_")}
    return tpl.render(**fields)


def _story_costs(state: dict) -> list:
    """Plain groups that add up to the ordinary levy."""
    groups: dict[str, list] = {}
    order: list[str] = []

    def add(label, amount, line):
        amount = float(amount or 0)
        if amount < 1:
            return
        if label not in groups:
            groups[label] = [0.0, line]
            order.append(label)
        groups[label][0] += amount

    net = municipal_net(state)
    add("The shared city bill", net, "Electricity and water for the common property, after owners pay back what they use.")
    blurbs = {
        "Security and the gate": "Someone watching, and a gate that opens.",
        "Gardens": "The grounds you come home to.",
        "Cleaning": "The complex kept clean.",
        "Repairs": "What breaks, fixed before it gets worse.",
        "Day-to-day management": "Bills, owners, contractors and the work in between.",
        "Insurance": "Cover when something serious happens.",
        "Tax": "Tax on interest and rental. Your levy itself is not taxed.",
        "Other running costs": "Audit, bank charges, legal, meetings and the smaller bills.",
    }
    sources = list(state["sections"].get("expenditure") or []) + list(state["sections"].get("rm") or []) + list(state["sections"].get("personnel") or [])
    for r in sources:
        if skip_from_ordinary(r, state):
            continue
        d = (r.get("desc") or "").lower()
        y = cost_net(state, r)
        if "secur" in d or "gate" in d or "fence" in d or "camera" in d:
            label = "Security and the gate"
        elif "garden" in d:
            label = "Gardens"
        elif "clean" in d or "refuse" in d:
            label = "Cleaning"
        elif "manag" in d:
            label = "Day-to-day management"
        elif "insur" in d:
            label = "Insurance"
        elif any(k in d for k in ("plumb", "sewer", "electric", "maint", "repair", "fire")):
            label = "Repairs"
        else:
            label = "Other running costs"
        add(label, y, blurbs[label])
    for r in state["sections"].get("tax") or []:
        add("Tax", net_of(r), blurbs["Tax"])
    for r in state["sections"].get("projects") or []:
        add("Work that cannot wait", line_in_levy(state, r), "A job that has to be done now. Owners pay it in the levy. It is not the reserve and not the 10-year plan.")
    if state.get("special_in_ordinary"):
        add("Special projects", sum_net(state["sections"].get("special") or []), "Big jobs the owners asked to pay this year, not from the reserve.")
    rows = [(label, groups[label][0], groups[label][1]) for label in order]
    rows.sort(key=lambda x: -x[1])
    if len(rows) > 6:
        head, tail = rows[:5], rows[5:]
        extra = sum(a for _, a, _ in tail)
        if extra > 1:
            head.append(("Other running costs", extra, blurbs["Other running costs"]))
        rows = head
    return rows


def generate_pptx(state: dict) -> BytesIO:
    """PowerPoint of the same owner story as the HTML deck."""
    pack = meeting_pack(state)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = f"{pack['name']} — for the owners"
    prs.core_properties.author = "Domus Property Management"
    blank = prs.slide_layouts[6]
    logo = Path(__file__).parent / "domus_logo.jpeg"
    INK, MINT, CREAM, WHITE, MUTED, SOFT = "111111", "70F8C8", "F6F6F4", "FFFFFF", "6B6B6B", "F3F3F1"

    def morph(sld, ms=1600):
        el = sld._element
        for child in list(el):
            if child.tag.endswith("transition"):
                el.remove(child)
        el.append(etree.fromstring(
            '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="%d">'
            '<p159:morph xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" option="byObject"/>'
            '</p:transition>' % ms
        ))

    def slide(dark=False, hero=False, full=False, dur=1600):
        s = prs.slides.add_slide(blank)
        fill = s.background.fill
        fill.solid()
        fill.fore_color.rgb = _rgb(INK if dark else CREAM)
        morph(s, dur)
        if logo.exists():
            if full:
                pic = s.shapes.add_picture(str(logo), Inches(-2.1), Inches(-0.08), width=Inches(17.55))
            elif hero:
                pic = s.shapes.add_picture(str(logo), Inches(0.5), Inches(2.05), width=Inches(4.7))
            else:
                pic = s.shapes.add_picture(str(logo), Inches(0.38), Inches(0.16), width=Inches(3.15))
            pic.name = "!!logo"
        if full:
            rule = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(3.7), Inches(10.9), Inches(0.08))
        elif hero:
            rule = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(4.25), Inches(4.7), Inches(0.07))
        else:
            rule = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.38), Inches(1.68), Inches(12.55), Inches(0.045))
        rule.fill.solid()
        rule.fill.fore_color.rgb = _rgb(MINT)
        rule.line.fill.background()
        rule.name = "!!rule"
        if pack.get("year") and not hero and not full:
            text(s, 6.4, 0.55, 6.4, 0.35, [(pack["year"], 13, False, WHITE if dark else INK)], align="right")
        if not hero and not full:
            text(s, 0.4, 7.08, 8, 0.28, [(f"Domus  ·  {pack['name']}", 11, False, MINT if dark else MUTED)])
        return s

    def rect(s, l, t, w, h, color, radius=0.08):
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(color)
        sh.line.fill.background()
        try:
            sh.adjustments[0] = radius
        except Exception:
            pass
        return sh

    def text(s, l, t, w, h, lines, align="left"):
        box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.auto_size = None
        tf.margin_left = tf.margin_right = tf.margin_top = Emu(0)
        align_e = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        for i, item in enumerate(lines):
            msg, size, bold, color = item[0], item[1], item[2], item[3]
            space = item[4] if len(item) > 4 else 4
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align_e
            p.space_after = Pt(space)
            run = p.add_run()
            run.text = str(msg)
            run.font.name = "Georgia" if bold and size >= 20 else "Calibri"
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = _rgb(color)
        return box

    def kicker(s, msg, dark=False):
        text(s, 0.45, 1.82, 12, 0.32, [(msg.upper(), 12, True, MINT if dark else INK)])

    # Opening: the logo fills the screen, then zooms out onto the first page
    slide(True, full=True)
    s = slide(True, hero=True, dur=2600)
    text(s, 5.6, 2.15, 7.2, 1.15, [(pack["name"], 36, True, WHITE, 0)])
    text(s, 5.6, 3.35, 7.2, 0.9, [(pack.get("year") or "", 16, False, MINT, 6), ("Prepared by Domus, so every owner can see what the year will cost.", 16, False, "E4E4E4", 0)])
    tiles = [
        (str(int(pack["units"])), "owners sharing the cost"),
        (_r0(pack["owner_month"]), f"a month for {pack['who']}"),
        (_r0(pack["collect_year"]), "for the whole year"),
    ]
    for i, (num, cap) in enumerate(tiles):
        x = 0.45 + i * 4.2
        rect(s, x, 4.55, 3.95, 1.85, "1C1C1C")
        text(s, x + 0.25, 4.7, 3.5, 1.5, [(num, 28, True, WHITE, 4), (cap, 14, False, "CFCFCF", 0)])

    # 2 Three questions
    s = slide()
    kicker(s, "Start here")
    text(s, 0.45, 2.15, 12, 0.7, [("Three quiet questions", 32, True, INK, 2), ("The rest of this presentation answers them, one at a time.", 16, False, MUTED, 0)])
    qs = [
        ("Money in", "WHAT OWNERS PAY", "Each month, every owner pays a share. That payment is the levy."),
        ("Money out", "WHAT IT KEEPS GOING", "Security, gardens, insurance, repairs, and the people who look after the bills."),
        ("Money saved", "SET ASIDE", "Part of the payment is kept for the larger jobs, shown on their own slides."),
    ]
    for i, (title, tag, body) in enumerate(qs):
        x = 0.45 + i * 4.2
        rect(s, x, 3.35, 3.95, 3.15, WHITE)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(3.35), Inches(3.95), Inches(0.08))
        bar.fill.solid(); bar.fill.fore_color.rgb = _rgb(MINT); bar.line.fill.background()
        text(s, x + 0.25, 3.6, 3.45, 2.7, [(title, 22, True, INK, 8), (tag, 12, True, INK, 8), (body, 15, False, INK, 0)])

    # 3 Four figures
    s = slide()
    kicker(s, "At a glance")
    text(s, 0.45, 2.15, 12, 0.55, [("The year in four figures", 32, True, INK)])
    pct = pack.get("pct")
    fourth = "—" if pct is None else f"{'+' if pct >= 0 else '−'}{abs(pct):.1f}%"
    fourth_cap = "compared with last year" if pct is None else ("higher than last year" if pct >= 0.5 else ("lower than last year" if pct <= -0.5 else "about the same as last year"))
    figs = [
        (_r0(pack["ordinary"]), "to run the complex", "Ordinary levy for the year"),
        (_r0(pack["ordinary"] / 12), "each month, together", "From all the owners"),
        (_r0(pack["owner_month"]), f"for {pack['who']}", "Everything on the monthly bill"),
        (fourth, fourth_cap, "Only where the cost itself changed"),
    ]
    for i, (num, title, cap) in enumerate(figs):
        x = 0.4 + i * 3.2
        rect(s, x, 3.05, 3.02, 3.2, WHITE)
        text(s, x + 0.18, 3.3, 2.66, 2.7, [(num, 26, True, INK, 10), (title, 15, True, INK, 6), (cap, 13, False, MUTED, 0)])

    # 4 Where it goes
    s = slide()
    kicker(s, "The split")
    text(s, 0.45, 2.15, 12, 0.7, [("Where every rand of the levy goes", 30, True, INK, 2), ("Each bar is one part of the ordinary levy.", 15, False, MUTED, 0)])
    costs = pack.get("costs") or []
    top = max((c["amount"] for c in costs), default=1) or 1
    for i, c in enumerate(costs[:6]):
        y = 3.05 + i * 0.62
        text(s, 0.45, y, 3.6, 0.5, [(c["label"], 14, True, INK)])
        track = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.2), Inches(y + 0.08), Inches(6.3), Inches(0.28))
        track.fill.solid(); track.fill.fore_color.rgb = _rgb("E6E6E6"); track.line.fill.background()
        bar = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.2), Inches(y + 0.08), Inches(max(0.15, 6.3 * c["amount"] / top)), Inches(0.28))
        bar.fill.solid(); bar.fill.fore_color.rgb = _rgb(INK if i % 2 == 0 else "3A3A3A"); bar.line.fill.background()
        if i == 1:
            bar.fill.fore_color.rgb = _rgb(MINT)
        text(s, 10.6, y, 2.2, 0.45, [(_r0(c["amount"]), 14, True, INK)], align="right")

    # 5 Monthly bill
    s = slide()
    kicker(s, "What you actually pay")
    text(s, 0.45, 2.15, 12, 0.6, [("Your monthly bill, line by line", 30, True, INK, 2), (f"For {pack['who']}.", 15, False, MUTED, 0)])
    head = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(3.0), Inches(12.4), Inches(0.42))
    head.fill.solid(); head.fill.fore_color.rgb = _rgb(INK); head.line.fill.background()
    text(s, 0.6, 3.05, 4, 0.32, [("On the statement", 13, True, WHITE)])
    text(s, 5.2, 3.05, 2.2, 0.32, [("A month", 13, True, WHITE)])
    text(s, 7.6, 3.05, 4.8, 0.32, [("What it is for", 13, True, WHITE)])
    for i, line in enumerate((pack.get("invoice") or [])[:5]):
        y = 3.42 + i * 0.52
        if i % 2 == 0:
            bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(y), Inches(12.4), Inches(0.52))
            bg.fill.solid(); bg.fill.fore_color.rgb = _rgb(SOFT); bg.line.fill.background()
        text(s, 0.6, y + 0.08, 4.4, 0.36, [(line["name"], 14, True, INK)])
        text(s, 5.2, y + 0.08, 2.2, 0.36, [(_r0(line["monthly"]), 14, True, INK)])
        text(s, 7.6, y + 0.08, 5, 0.36, [(line["plain"], 13, False, MUTED)])
    text(s, 0.5, 6.35, 6, 0.4, [("Total", 16, True, INK)])
    text(s, 7.5, 6.2, 5.2, 0.5, [(_r0(pack["owner_month"]), 26, True, INK)], align="right")

    # 6 Why
    if pack.get("risers"):
        s = slide()
        kicker(s, "The honest answer")
        title = "Why the levy is higher" if (pack.get("pct") or 0) >= 0.5 else "What changed from last year"
        text(s, 0.45, 2.15, 12, 0.85, [(title, 30, True, INK, 4), (pack.get("why_lead") or "", 15, False, MUTED, 0)])
        most = max(r["more"] for r in pack["risers"]) or 1
        for i, r in enumerate(pack["risers"][:5]):
            y = 3.2 + i * 0.7
            text(s, 0.45, y, 3.5, 0.45, [(r["label"][:28], 14, True, INK)])
            bar = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.1), Inches(y + 0.06), Inches(max(0.2, 6.2 * r["more"] / most)), Inches(0.3))
            bar.fill.solid(); bar.fill.fore_color.rgb = _rgb(INK if i else MINT); bar.line.fill.background()
            text(s, 10.5, y, 2.3, 0.4, [("+" + _r0(r["more"]), 14, True, INK)], align="right")

    # 7 Municipal
    if pack.get("muni"):
        m = pack["muni"]
        s = slide()
        kicker(s, "Municipal")
        text(s, 0.45, 2.15, 12, 0.85, [("The city account, on its own", 30, True, INK, 4), ("Home use is paid back by the owner who used it. Only the shared part remains in the levy.", 15, False, MUTED, 0)])
        tiles = [("We pay the city", m["gross"]), ("Owners pay back", m["rec"]), ("Left in the levy", max(m["net"], 0))]
        for i, (label, amount) in enumerate(tiles):
            x = 0.45 + i * 4.2
            rect(s, x, 3.3, 3.95, 2.15, INK if i == 2 else WHITE)
            text(s, x + 0.25, 3.5, 3.5, 1.8, [
                (label, 14, False, "CFCFCF" if i == 2 else MUTED, 8),
                (_r0(amount), 28, True, MINT if i == 2 else INK, 0),
            ])

    # 8 Repairs
    if pack.get("repairs"):
        s = slide()
        kicker(s, "When something breaks")
        text(s, 0.45, 2.15, 12, 0.7, [("The smaller repairs", 30, True, INK, 2), ("Everyday breakages. The larger planned work is on the next slides.", 15, False, MUTED, 0)])
        items = pack["repairs"][:4]
        w = 12.4 / len(items) - 0.18
        for i, r in enumerate(items):
            x = 0.45 + i * (w + 0.18)
            rect(s, x, 3.2, w, 3.0, WHITE)
            text(s, x + 0.2, 3.45, w - 0.4, 2.5, [(_r0(r["yearly"]), 26, True, INK, 10), (r["desc"], 16, True, INK, 8), (r["plain"], 13, False, MUTED, 0)])

    # 9 Reserve
    s = slide(True)
    kicker(s, "The reserve", True)
    text(s, 0.45, 2.15, 12, 0.7, [("The reserve fund", 32, True, WHITE, 2), ("What is already saved, what is added, and what this year’s work will use.", 16, False, "CFCFCF", 0)])
    boxes = [("Already saved", pack["opening"]), ("Added this year", pack["reserve"]), ("Used this year", pack["projects"])]
    for i, (label, amount) in enumerate(boxes):
        x = 0.45 + i * 4.2
        rect(s, x, 3.25, 3.95, 1.9, "1C1C1C")
        text(s, x + 0.22, 3.4, 3.5, 1.55, [(label, 14, False, "BDBDBD", 6), (_r0(amount), 26, True, WHITE, 0)])
    rect(s, 0.45, 5.4, 12.4, 1.15, "1C1C1C")
    text(s, 0.7, 5.65, 12, 0.7, [(f"Still in the fund at year-end:  {_r0(pack['projected'])}", 24, True, WHITE)])

    # 10 Jobs
    if pack.get("jobs"):
        s = slide()
        kicker(s, "This year’s big jobs")
        text(s, 0.45, 2.15, 12, 0.55, [("Work planned for this year", 30, True, INK)])
        items = pack["jobs"][:4]
        w = 12.4 / len(items) - 0.18
        for i, j in enumerate(items):
            x = 0.45 + i * (w + 0.18)
            rect(s, x, 3.0, w, 2.3, WHITE)
            text(s, x + 0.18, 3.2, w - 0.35, 1.9, [(_r0(j["yearly"]), 24, True, INK, 8), (j["desc"], 15, True, INK, 0)])
        rect(s, 0.45, 5.55, 12.4, 1.05, INK)
        text(s, 0.7, 5.75, 12, 0.65, [(f"Together: {_r0(pack['projects'])}    ·    Taken from the reserve fund.", 20, True, WHITE)])

    # 11 Ten year
    if pack.get("years"):
        s = slide()
        kicker(s, "Looking ahead")
        text(s, 0.45, 2.15, 12, 0.6, [("The ten-year plan", 30, True, INK, 2), ("The taller column is the busiest year.", 15, False, MUTED, 0)])
        years = pack["years"]
        mx = max(y["amount"] for y in years) or 1
        gap = 12.4 / len(years)
        for i, y in enumerate(years):
            h = 0.08 if y["amount"] < 1 else max(0.15, 2.6 * y["amount"] / mx)
            x = 0.55 + i * gap
            col = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(5.55 - h), Inches(gap * 0.62), Inches(h))
            hot = y["amount"] >= mx * 0.98 and y["amount"] > 1
            col.fill.solid(); col.fill.fore_color.rgb = _rgb(MINT if hot else INK); col.line.fill.background()
            text(s, x - 0.05, 5.6, gap * 0.8, 0.55, [(y["label"], 11, False, MUTED)], align="center")

    # 12 Approve
    s = slide(True)
    kicker(s, "Please approve", True)
    text(s, 0.45, 2.15, 12, 0.55, [("For your approval", 32, True, WHITE)])
    asks = [
        ("1", "Approve the budget", (
            f"Trustees approve {_r0(pack.get('approved', pack['ordinary']))}. "
            f"The costs need {_r0(pack['ordinary'])}. Gap {_r0(pack.get('levy_gap') or 0)}."
            if (pack.get("levy_gap") or 0) > 1
            else f"Ordinary levies of {_r0(pack['ordinary'])} for the year."
        )),
        ("2", f"Approve what {pack['who']} pays", f"{_r0(pack['owner_month'])} a month."),
        ("3", "Approve the reserve", f"{_r0(pack['reserve'])} added to the reserve this year."),
    ]
    if pack.get("projects", 0) > 1:
        asks.append(("4", "Note the planned work", f"{_r0(pack['projects'])} for the jobs on the plan."))
    for i, (n, title, body) in enumerate(asks):
        y = 2.9 + i * 0.95
        rect(s, 0.45, y, 12.4, 0.85, "1C1C1C")
        text(s, 0.7, y + 0.12, 1, 0.6, [(n, 22, True, MINT)])
        text(s, 1.6, y + 0.1, 10.8, 0.65, [(title, 18, True, WHITE, 0), (body, 13, False, "CFCFCF", 0)])

    # 13 Close — Morph grows the logo back out
    s = slide(True, hero=True)
    text(s, 5.6, 2.3, 7, 1.3, [("Thank you.", 44, True, WHITE, 8)])
    text(s, 5.6, 3.7, 7, 1.1, [("Questions are welcome. Domus will walk through any line with you.", 18, False, "E4E4E4")])

    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


def _child_plain(desc: str) -> str:
    d = (desc or "").lower()
    if "secur" in d or "gate" in d or "camera" in d:
        return "People who watch the complex, and a gate that works."
    if "garden" in d:
        return "The grass, the plants and the garden work."
    if "clean" in d or "refuse" in d:
        return "Keeping the grounds clean and taking rubbish away."
    if "manag" in d:
        return "The office that pays the bills and helps the owners."
    if "insur" in d:
        return "Cover if the buildings are damaged."
    if "audit" in d:
        return "A check that the books are right."
    if "account" in d:
        return "Preparing the books and the statements."
    if "bank" in d:
        return "The bank’s fee on the complex account."
    if "legal" in d:
        return "Help when the complex needs advice."
    if "plumb" in d or "sewer" in d:
        return "Pipes and drains on the shared property."
    if "electric" in d or "light" in d:
        return "Lights and power for the shared areas."
    if "tax" in d:
        return "Tax on interest and rental. The levy itself is not taxed."
    if "fire" in d:
        return "Checking the fire equipment."
    if "paint" in d or "palisade" in d:
        return "Paint and care so the buildings last."
    if "loan" in d:
        return "A loan repayment, taken from the reserve."
    return "A cost of looking after the complex."


def _invoice_plain(name: str, split: str) -> str:
    n = (name or "").lower()
    if "reserve" in n:
        return "Saved for the big jobs. Not spent on the monthly bills."
    if "csos" in n:
        return "A small legal amount. We collect it and pay it over. We keep none of it."
    if "insur" in n:
        return "Cover for the buildings, shown on its own line so you can see it."
    if split == "equal":
        return "The same rand for every owner. Not based on the size of the erf."
    if n.startswith("lev"):
        return "Day-to-day running of the complex."
    return "Your share of this charge."


def meeting_pack(state: dict) -> dict:
    costs = ordinary_total(state)
    approved = approved_ordinary(state)
    ordinary = costs
    reserve = reserve_contribution(state)
    csos = scheme_csos_yearly(state, approved) if state.get("auto_csos", True) else 0.0
    share, who = _typical_share(state)
    units = [u for u in (state.get("pq") or []) if float(u.get("PQ") or 0) > 1e-8]
    n_units = len(units)
    if not share:
        who = "the whole complex"
    gross, recovered = municipal_gross_and_rec(state)

    invoice = []
    for name, yearly, split in pq_bill_lines(state):
        if abs(yearly) < 0.5:
            continue
        if split == "equal":
            monthly = yearly / 12 / max(n_units, 1)
        elif split == "count":
            slots = facility_slots(state, facility_kind(name) or "")
            monthly = yearly / 12 / slots if slots else 0.0
        elif split == "csos":
            monthly = csos_monthly_for_levy(approved / 12.0 * share) if share else 0.0
        elif share:
            monthly = yearly / 12 * share
        else:
            monthly = yearly / 12
        invoice.append({"name": name, "yearly": yearly, "monthly": monthly, "plain": _invoice_plain(name, split)})
    owner_month = sum(x["monthly"] for x in invoice if facility_kind(x["name"]) is None) or ((ordinary + reserve + csos) / 12 * (share or 1))
    collect_year = sum(x["yearly"] for x in invoice) or (ordinary + reserve + csos)

    last_actual = 0.0
    for r in state["sections"].get("levy") or []:
        if family(r.get("desc") or "") == "ordinary":
            last_actual = float(r.get("actual") or 0)
            break
    pct = None
    if last_actual > 1 and ordinary > 1:
        pct = (ordinary / last_actual) * 100 - 100

    costs = [{"label": a, "amount": b, "blurb": c} for a, b, c in _story_costs(state)]

    risers = []
    pool = (
        list(state["sections"].get("expenditure") or [])
        + list(state["sections"].get("rm") or [])
        + list(state["sections"].get("personnel") or [])
        + list(state["sections"].get("tax") or [])
    )
    for r in pool:
        if skip_from_ordinary(r, state):
            continue
        a = float(r.get("actual") or 0)
        y = cost_net(state, r)
        more = y - a
        if more > 500 and a > 1:
            risers.append({
                "label": r.get("desc") or "Cost",
                "more": more,
                "plain": f"Last year this cost {_r0(a)}. This year we allowed {_r0(y)}.",
            })
    muni_last = municipal_split(state, "actual")
    muni_more = (gross - recovered) - (muni_last[0] - muni_last[1])
    if muni_more > 500:
        risers.append({
            "label": "Shared city bill",
            "more": muni_more,
            "plain": "The part of the city bill that owners do not pay back on their own meters.",
        })
    risers.sort(key=lambda x: -x["more"])

    big = []
    for r in pool:
        if skip_from_ordinary(r, state):
            continue
        y = cost_net(state, r)
        if y > 1:
            big.append({"label": r.get("desc") or "Cost", "yearly": y})
    big.sort(key=lambda x: -x["yearly"])
    big_names = {b["label"] for b in big[:6]}

    repairs = []
    for r in state["sections"].get("rm") or []:
        if skip_from_ordinary(r, state):
            continue
        if (r.get("desc") or "") in big_names:
            continue
        y = cost_net(state, r)
        if y > 1:
            repairs.append({"desc": r.get("desc"), "yearly": y, "plain": _child_plain(r.get("desc") or "")})
    repairs.sort(key=lambda x: -x["yearly"])

    jobs = []
    if not state.get("special_in_ordinary"):
        for r in state["sections"].get("special") or []:
            y = float(r.get("yearly") or 0)
            if y > 1:
                jobs.append({"desc": r.get("desc") or "Project", "yearly": y})

    years = []
    start = plan_start_year(state)
    for i, cal in enumerate(plan_column_years(state)):
        amt = 0.0
        for proj in state.get("ymp") or []:
            amt += plan_amount(proj.get("years") or [], cal)
        if amt > 1 or any(float(x or 0) > 1 for proj in (state.get("ymp") or []) for x in (proj.get("years") or [])):
            years.append({"label": year_heading(state, cal), "amount": amt})
    if years and not any(y["amount"] > 1 for y in years):
        years = []

    calm = "Every number started from last year’s real cost. We did not guess."
    if recovered > 1000:
        calm = "The electricity and water an owner uses is paid back, and taken off the levy. " + calm
    if insurance_on_pq(state):
        calm = "Insurance is on its own line, so you can see it. " + calm

    if pct is None:
        why_lead = "These lines cost more than last year."
    elif pct >= 0.5:
        why_lead = f"The ordinary levy is {pct:.0f}% higher than last year. Most of that comes from the lines below."
    elif pct <= -0.5:
        why_lead = f"The ordinary levy is {abs(pct):.0f}% lower than last year. These lines still moved."
    else:
        why_lead = "The levy is about the same as last year. These are the lines that moved."

    bill_note = "A smaller erf pays a smaller share of the levy, the reserve and CSOS."
    if not share:
        bill_note = "Load the PQ sheet and this slide will show one owner’s share."
    elif gross > 1:
        bill_note = "Your own home’s electricity and water are not inside this total. Those follow your meter."

    return {
        "name": state.get("complex_name") or "This complex",
        "year": state.get("fin_year") or "",
        "units": n_units,
        "who": who,
        "ordinary": ordinary,
        "approved": approved,
        "levy_gap": ordinary - approved,
        "reserve": reserve,
        "owner_month": owner_month,
        "collect_year": collect_year,
        "pct": pct,
        "costs": costs[:6],
        "invoice": invoice,
        "risers": risers[:5],
        "why_lead": why_lead,
        "big": big[:6],
        "muni": {"gross": gross, "rec": recovered, "net": gross - recovered, "gaps": municipal_gaps(state)} if gross > 1 or recovered > 1 else None,
        "repairs": repairs[:4],
        "opening": float(state.get("reserve_balance") or 0),
        "projects": reserve_project_spend(state),
        "projected": projected_reserve(state),
        "jobs": jobs[:4],
        "years": years,
        "calm": calm,
        "bill_note": bill_note,
    }


def generate_meeting_html(state: dict) -> bytes:
    logo = Path(__file__).parent / "domus_logo.jpeg"
    return render_meeting_html(meeting_pack(state), logo)


def lock_sheet(sheet) -> None:
    """Lock formulas. Yellow cells stay open. Do not block clicking, or the yellow cells look locked too."""
    for row in sheet.iter_rows():
        for cell in row:
            rgb = getattr(getattr(cell.fill, "fgColor", None), "rgb", None)
            if rgb and str(rgb).upper().endswith("FFFF99"):
                cell.protection = Protection(locked=False)
    sheet.protection.sheet = True
    sheet.protection.password = "domus"
    sheet.protection.enable()
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = False


def stamp_calculated_values(bio: BytesIO) -> BytesIO:
    """Put the worked-out amounts into the file so the totals are visible before Excel recalculates."""
    bio.seek(0)
    wb = load_workbook(bio, data_only=False)
    names = {}
    for dn in wb.defined_names.values():
        text = str(dn.attr_text or "")
        if text and "!" in text:
            names[dn.name.upper()] = text
    memo = {}
    visiting = set()

    def num(v):
        if isinstance(v, bool):
            return 1.0 if v else 0.0
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            try:
                return float(v.replace(",", "").replace(" ", ""))
            except ValueError:
                return 0.0
        return 0.0

    def split_ref(sheet, token):
        token = token.replace("$", "")
        if "!" in token:
            sheet_name, coord = token.split("!", 1)
            sheet_name = sheet_name.strip("'").replace("''", "'")
        else:
            sheet_name, coord = sheet, token
        return sheet_name, coord.upper()

    def cell_value(sheet, coord):
        key = (sheet, coord)
        if key in memo:
            return memo[key]
        if key in visiting or sheet not in wb.sheetnames:
            return 0.0
        visiting.add(key)
        cell = wb[sheet][coord]
        raw = cell.value
        if isinstance(raw, str) and raw.startswith("="):
            result = eval_expr(sheet, raw[1:])
        elif isinstance(raw, (int, float)):
            result = float(raw)
        else:
            result = 0.0 if raw in (None, "") else raw
        visiting.discard(key)
        memo[key] = result
        return result

    def expand_range(sheet, a, b):
        from openpyxl.utils import coordinate_to_tuple, get_column_letter
        r1, c1 = coordinate_to_tuple(a)
        r2, c2 = coordinate_to_tuple(b)
        out = []
        for rr in range(min(r1, r2), max(r1, r2) + 1):
            for cc in range(min(c1, c2), max(c1, c2) + 1):
                out.append(cell_value(sheet, f"{get_column_letter(cc)}{rr}"))
        return out

    tok_re = re.compile(
        r"\s+|'(?:[^']|'')+'![A-Z$0-9:]+|[A-Za-z_][A-Za-z0-9_.]*![A-Z$0-9:]+|"
        r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|"
        r"[A-Za-z_][A-Za-z0-9_.]*|\"(?:[^\"]|\"\")*\"|<=|>=|<>|[=<>+\-*/(),]|\d+(?:\.\d+)?"
    )

    def eval_expr(sheet, expr):
        toks = [t for t in tok_re.findall(expr) if not t.isspace()]
        pos = {"i": 0}

        def peek():
            return toks[pos["i"]] if pos["i"] < len(toks) else None

        def pop():
            t = peek()
            pos["i"] += 1
            return t

        def parse_cmp():
            left = parse_sum()
            while peek() in ("=", "<", ">", "<=", ">=", "<>"):
                op = pop()
                right = parse_sum()
                a, b = num(left), num(right)
                left = {
                    "=": a == b, "<": a < b, ">": a > b,
                    "<=": a <= b, ">=": a >= b, "<>": a != b,
                }[op]
            return left

        def parse_sum():
            left = parse_prod()
            while peek() in ("+", "-"):
                op = pop()
                right = num(parse_prod())
                left = num(left) + right if op == "+" else num(left) - right
            return left

        def parse_prod():
            left = parse_unary()
            while peek() in ("*", "/"):
                op = pop()
                right = num(parse_unary())
                left = num(left) * right if op == "*" else (num(left) / right if right else 0.0)
            return left

        def parse_unary():
            if peek() == "-":
                pop()
                return -num(parse_unary())
            if peek() == "+":
                pop()
                return num(parse_unary())
            return parse_primary()

        def parse_primary():
            t = pop()
            if t is None:
                return 0.0
            if t.startswith('"'):
                return t[1:-1].replace('""', '"')
            if re.fullmatch(r"\d+(?:\.\d+)?", t):
                return float(t)
            if t == "(":
                inner = parse_cmp()
                if peek() == ")":
                    pop()
                return inner
            if t.upper() in names and peek() != "(":
                sh, coord = split_ref(sheet, names[t.upper()])
                if ":" in coord:
                    a, b = coord.split(":")
                    vals = expand_range(sh, a, b)
                    return sum(num(v) for v in vals)
                return cell_value(sh, coord)
            if peek() == "(":
                pop()
                args = []
                if peek() != ")":
                    while True:
                        args.append(parse_cmp())
                        if peek() == ",":
                            pop()
                            continue
                        break
                if peek() == ")":
                    pop()
                fn = t.upper()
                if fn == "SUM":
                    total = 0.0
                    for arg in args:
                        if isinstance(arg, list):
                            total += sum(num(v) for v in arg)
                        else:
                            total += num(arg)
                    return total
                if fn == "N":
                    return num(args[0] if args else 0)
                if fn == "ABS":
                    return abs(num(args[0] if args else 0))
                if fn == "ROUND":
                    digits = int(num(args[1] if len(args) > 1 else 0))
                    return round(num(args[0] if args else 0), digits)
                if fn in ("MAX", "MIN"):
                    flat = []
                    for arg in args:
                        if isinstance(arg, list):
                            flat.extend(num(v) for v in arg)
                        else:
                            flat.append(num(arg))
                    if not flat:
                        return 0.0
                    return max(flat) if fn == "MAX" else min(flat)
                if fn == "IF":
                    cond = args[0] if args else 0
                    yes = args[1] if len(args) > 1 else 0
                    no = args[2] if len(args) > 2 else 0
                    return yes if num(cond) != 0 and cond is not False else no
                return 0.0
            if "!" in t or re.fullmatch(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", t):
                sh, coord = split_ref(sheet, t)
                if ":" in coord:
                    a, b = coord.split(":")
                    return expand_range(sh, a, b)
                return cell_value(sh, coord)
            return 0.0

        try:
            return parse_cmp()
        except Exception:
            return 0.0

    cached = {}
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    try:
                        cached[(sheet, cell.coordinate)] = cell_value(sheet, cell.coordinate)
                    except Exception:
                        pass

    bio.seek(0)
    src = zipfile.ZipFile(bio)
    rels = src.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    book = src.read("xl/workbook.xml").decode("utf-8")
    rid_to_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
    if not rid_to_target:
        rid_to_target = dict(re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels))
        rid_to_target = {rid: target for target, rid in rid_to_target.items()}
    name_to_file = {}
    for sheet_name, rid in re.findall(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', book):
        target = rid_to_target.get(rid, "").lstrip("/")
        if target.startswith("xl/"):
            name_to_file[sheet_name] = target
        elif target:
            name_to_file[sheet_name] = "xl/" + target
    out = BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            sheet_name = next((n for n, path in name_to_file.items() if path == item.filename), None)
            if sheet_name:
                text = data.decode("utf-8")

                def repl(match, sheet_name=sheet_name):
                    addr = match.group(2)
                    value = cached.get((sheet_name, addr))
                    if value is None or isinstance(value, list):
                        return f"{match.group(1)}{match.group(4)}</c>"
                    if isinstance(value, str):
                        if value == "":
                            return match.group(0)
                        safe = html.escape(value, quote=False)
                        return f'{match.group(1)}{match.group(4)}<v>{safe}</v></c>'
                    shown = f"{float(value):.10f}".rstrip("0").rstrip(".")
                    if shown in ("", "-0"):
                        shown = "0"
                    return f'{match.group(1)}{match.group(4)}<v>{shown}</v></c>'

                text = re.sub(
                    r'(<c r="([A-Z]+[0-9]+)"([^>/]*)>)(<f(?:\s[^>]*)?>.*?</f>)(?:<v[^>]*>.*?</v>)?(</c>)',
                    repl,
                    text,
                    flags=re.S,
                )
                data = text.encode("utf-8")
            dst.writestr(item, data)
    src.close()
    out.seek(0)
    return out


def _fix_logo_links(bio: BytesIO) -> BytesIO:
    """Excel hides a picture when the link inside the file is an absolute path."""
    raw = bio.getvalue()
    out = BytesIO()
    with zipfile.ZipFile(BytesIO(raw)) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                # Leave these off the file. Excel's own default lets you click a cell.
                # Writing them as 1 blocks every cell, so the yellow ones look locked too.
                text = re.sub(r'\sselectLockedCells="[01]"', "", text)
                text = re.sub(r'\sselectUnlockedCells="[01]"', "", text)
                data = text.encode("utf-8")
            if item.filename.startswith("xl/drawings/_rels/") and item.filename.endswith(".rels"):
                data = data.replace(b'Target="/xl/media/', b'Target="../media/')
            zout.writestr(item, data)
    out.seek(0)
    return out


def _agm_jobs(state: dict) -> list:
    """Jobs the reserve will pay in the budget year. Not the full 10 years."""
    jobs = []
    if state.get("special_in_ordinary"):
        names = set()
    else:
        year = budget_plan_year(state)
        names = set()
        for p in state.get("ymp") or []:
            desc = str(p.get("desc") or "").strip()
            if not desc:
                continue
            amt = max(0.0, plan_amount(p.get("years") or [], year))
            if amt > 0.5:
                jobs.append((desc, amt))
                names.add(norm(desc))
        for r in (state.get("sections") or {}).get("special") or []:
            desc = str(r.get("desc") or "").strip()
            if not desc or norm(desc) in names:
                continue
            amt = float(r.get("yearly") or 0)
            if amt < 0.5:
                amt = float(r.get("this_budget") or 0)
            if amt > 0.5:
                jobs.append((desc, amt))
                names.add(norm(desc))
    for key in ("expenditure", "rm", "personnel", "tax"):
        for r in (state.get("sections") or {}).get(key) or []:
            amt = reserve_funded_next(state, r)
            desc = str(r.get("desc") or "").strip()
            if desc and amt > 0.5 and norm(desc) not in names:
                jobs.append((desc, amt))
    return jobs


def _agm_groups(state: dict) -> list:
    """Plain groups that add up to the ordinary levy. Empty groups are left off."""
    s = state.get("sections") or {}
    groups = []

    def take(rows):
        kept = []
        total = 0.0
        for r in rows:
            piece = line_in_levy(state, r)
            if piece > 0.5:
                kept.append((r.get("desc") or "").strip())
                total += piece
        return total, kept

    city = municipal_in_levy(state)
    city_names = []
    for r in s.get("municipal") or []:
        if is_muni_recovery(r.get("desc") or "", r.get("is_recovery")):
            continue
        if abs(float(r.get("yearly") or 0)) > 0.5:
            city_names.append((r.get("desc") or "").strip())
    city_note = ", ".join(n for n in city_names if n)
    if municipal_gross_and_rec(state)[1] > 0.5:
        city_note = (city_note + ". " if city_note else "") + "After what owners pay back"
    if abs(city) > 0.5 or city_names:
        groups.append(("City accounts", city, city_note or "The city bill"))

    people, people_names = take(s.get("personnel") or [])
    if people > 0.5:
        groups.append(("People and contracts", people, ", ".join(people_names[:4]) or "Salaries and contracts"))

    exp = list(s.get("expenditure") or [])
    ins_rows = [r for r in exp if "insur" in (r.get("desc") or "").lower() and "claim" not in (r.get("desc") or "").lower()]
    other_exp = [r for r in exp if r not in ins_rows]
    ins_amt, _ins_names = take(ins_rows)
    if ins_amt > 0.5:
        groups.append(("Insurance", ins_amt, "The building policy"))

    repairs, repair_names = take(list(s.get("rm") or []) + list(s.get("projects") or []))
    if repairs > 0.5:
        note = ", ".join(repair_names[:3]) if repair_names else "The jobs the levy pays this year"
        groups.append(("Repairs", repairs, note))

    rest_rows = list(other_exp)
    rest_rows += [r for r in (s.get("tax") or []) if is_tax_account(r.get("desc") or "")]
    rest, rest_names = take(rest_rows)
    if state.get("special_in_ordinary"):
        special_amt = sum_net(s.get("special") or [])
        if special_amt > 0.5:
            rest += special_amt
            rest_names.append("Special projects in the levy")
    claims = sum(claim_off_amount(r) for r in total_expense_recoveries(state))
    rest -= claims
    target = ordinary_total(state)
    shown = sum(g[1] for g in groups) + rest
    rest += target - shown
    if abs(rest) > 0.5 or rest_names:
        note = ", ".join(n for n in rest_names[:4] if n) or "Managing agent, bank charges and the rest"
        if claims > 0.5:
            note += ". Claims paid back are already taken off"
        groups.append(("Management and the rest", rest, note))
    elif abs(target - sum(g[1] for g in groups)) > 0.5:
        groups.append(("Management and the rest", target - sum(g[1] for g in groups), "Managing agent, bank charges and the rest"))
    return groups


def _agm_changes(state: dict) -> list:
    """The three biggest moves, in plain words. Skipped when last year has no figures."""
    moves = []
    g_act, r_act = municipal_split(state, "actual")
    g_bud, r_bud = municipal_split(state, "yearly")
    city_act = g_act - r_act
    city_bud = municipal_in_levy(state)
    if abs(city_act) > 0.5 or abs(city_bud) > 0.5:
        diff = city_bud - city_act
        if abs(diff) >= 100:
            moves.append((abs(diff), "City accounts", diff, "The city bill, after what owners pay back."))
    for key in ("expenditure", "rm", "personnel", "tax", "projects"):
        for r in (state.get("sections") or {}).get(key) or []:
            budget = line_in_levy(state, r)
            actual = abs(float(r.get("actual") or 0))
            if budget < 0.5 and actual < 0.5:
                continue
            if skip_from_ordinary(r, state) and budget < 0.5:
                continue
            diff = budget - actual
            if abs(diff) < 100:
                continue
            name = (r.get("desc") or "A cost").strip()
            if actual < 0.5 and budget > 0.5:
                words = "A new amount. Last year it was not in the levy."
            elif budget < 0.5 and actual > 0.5:
                words = "Left out of next year."
            elif diff > 0:
                words = "Higher than last year."
            else:
                words = "Lower than last year."
            moves.append((abs(diff), name, diff, words))
    moves.sort(key=lambda x: x[0], reverse=True)
    return moves[:3]


def _agm_unit_sentence(state: dict, now_year: float, next_year: float) -> str:
    units = []
    for u in state.get("pq") or []:
        share = unit_ratio(u)
        if share > 0:
            units.append((str(u.get("Unit") or "").strip() or "A unit", share))
    if not units:
        return ""
    lo = min(s for _, s in units)
    hi = max(s for _, s in units)
    if hi - lo <= 0.0005:
        share = units[0][1]
        return (
            f"Every unit pays {money(now_year * share / 12.0)} a month now "
            f"and will pay {money(next_year * share / 12.0)}."
        )
    name, share = units[0]
    return (
        f"For example, {name} pays {money(now_year * share / 12.0)} a month now "
        f"and will pay {money(next_year * share / 12.0)}. Other units follow their own ratio."
    )


def write_agm_pack(wb, state: dict, brand) -> None:
    """Two short sheets for the AGM. Figures come from this complex. The % is optional."""
    show_pct = bool(state.get("show_agm_pct", True))
    name = (state.get("complex_name") or "Body corporate").strip()
    year = (state.get("fin_year") or "").strip()
    now_year = ordinary_actual(state)
    if now_year < 0.5:
        now_year = float(state.get("current_monthly_levy") or 0) * 12.0
    next_year = approved_ordinary(state)
    increase = next_year - now_year if now_year > 0.5 else next_year
    pct = (increase / now_year) if now_year > 0.5 else None
    gold = PatternFill("solid", fgColor="FFF3C4")
    pale = PatternFill("solid", fgColor="F5F8FB")
    white = PatternFill("solid", fgColor="FFFFFF")
    navy_fill = PatternFill("solid", fgColor=NAVY)
    dark = PatternFill("solid", fgColor="0F3052")

    def head(ws, title, subtitle):
        brand(ws)
        ws.row_dimensions[1].height = 78
        ws.merge_cells("B2:F2")
        ws["B2"] = name
        ws["B2"].font = Font(name="Calibri", bold=True, size=20, color=NAVY)
        ws.merge_cells("B3:F3")
        ws["B3"] = "  ·  ".join(x for x in ("Body corporate", year) if x)
        ws["B3"].font = Font(name="Calibri", size=12, color="5B6770")
        ws.merge_cells("B4:F4")
        ws["B4"] = title
        ws["B4"].font = Font(name="Calibri", bold=True, size=22, color=NAVY)
        ws.merge_cells("B5:F5")
        ws["B5"] = subtitle
        ws["B5"].font = Font(name="Calibri", size=12, italic=True, color="5B6770")
        for col, width in enumerate([3, 36, 22, 18, 42, 14], 1):
            ws.column_dimensions[get_column_letter(col)].width = width
        ws.page_setup.orientation = "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.horizontalCentered = True
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = 0.45
        ws.page_margins.right = 0.4
        ws.page_margins.top = 0.4
        ws.page_margins.bottom = 0.4
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 110
        ws.oddFooter.left.text = "Domus Property Management"
        ws.oddFooter.right.text = "AGM pack"
        ws.oddFooter.left.font = "Calibri"
        ws.oddFooter.left.size = 9
        return 7

    def banner(ws, r, text, fill):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        cell = ws.cell(r, 2, text)
        cell.font = Font(name="Calibri", bold=True, size=11, color="9C0006")
        cell.fill = fill
        for col in range(2, 6):
            ws.cell(r, col).fill = fill
            ws.cell(r, col).border = THIN
        ws.row_dimensions[r].height = 22
        return r + 1

    def vote_row(ws, r, label, monthly, yearly, emphasis=False):
        for col in range(2, 6):
            ws.cell(r, col).fill = gold
            ws.cell(r, col).border = THIN
        lab = ws.cell(r, 2, label)
        lab.font = Font(name="Calibri", bold=True, size=13, color="1E1E1E")
        mon = ws.cell(r, 3, monthly)
        mon.number_format = '"R "#,##0.00" a month"'
        mon.font = Font(name="Calibri", bold=True, size=14, color="9C0006" if emphasis else NAVY)
        mon.alignment = Alignment(horizontal="left", vertical="center")
        yr = ws.cell(r, 5, yearly)
        yr.number_format = '"R "#,##0.00" a year"'
        yr.font = Font(name="Calibri", size=12, color="5B6770")
        ws.row_dimensions[r].height = 24
        return r + 1

    ws = wb.create_sheet("AGM")
    r = head(ws, "AGM budget", "What the owners vote on. Ordinary levy only.")
    r = banner(ws, r, "THE VOTE", gold)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    ws.cell(r, 2, "Ordinary levy for the whole complex").font = Font(name="Calibri", bold=True, size=14, color="0F3052")
    for col in range(2, 6):
        ws.cell(r, col).fill = gold
    ws.row_dimensions[r].height = 24
    r += 1
    r = vote_row(ws, r, "Now", now_year / 12.0, now_year)
    r = vote_row(ws, r, "Next year", next_year / 12.0, next_year)
    r = vote_row(ws, r, "Increase", increase / 12.0, increase, emphasis=True)
    if show_pct and pct is not None:
        for col in range(2, 6):
            ws.cell(r, col).fill = gold
            ws.cell(r, col).border = THIN
        ws.cell(r, 2, "Increase %").font = Font(name="Calibri", bold=True, size=13)
        pct_cell = ws.cell(r, 3, pct)
        pct_cell.number_format = "0.0%"
        pct_cell.font = Font(name="Calibri", bold=True, size=16, color="9C0006")
        ws.cell(r, 5, "Ordinary levy only. The reserve % is on the next sheet.").font = Font(name="Calibri", italic=True, size=10, color="5B6770")
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1
    sentence = _agm_unit_sentence(state, now_year, next_year)
    if sentence:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        cell = ws.cell(r, 2, sentence)
        cell.font = Font(name="Calibri", bold=True, size=13, color="1E1E1E")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        for col in range(2, 6):
            ws.cell(r, col).fill = pale
            ws.cell(r, col).border = THIN
        ws.row_dimensions[r].height = 32
        r += 2
    else:
        r += 1

    ws.cell(r, 2, "Where next year’s levy goes").font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    r += 1
    for col, text in ((2, "What it is"), (3, "For the year"), (5, "")):
        cell = ws.cell(r, col, text)
        cell.font = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
        cell.fill = navy_fill
    ws.cell(r, 4).fill = navy_fill
    ws.cell(r, 5).fill = navy_fill
    r += 1
    groups = _agm_groups(state)
    gap = next_year - ordinary_total(state)
    if abs(gap) > 1:
        groups.append(("What the meeting changed", gap, "So the total is the levy the owners are asked to approve."))
    for i, (label, amt, note) in enumerate(groups):
        shade = white if i % 2 == 0 else pale
        ws.cell(r, 2, label).font = Font(name="Calibri", bold=True, size=12)
        amt_cell = ws.cell(r, 3, amt)
        amt_cell.number_format = '"R "#,##0.00'
        amt_cell.font = Font(name="Calibri", bold=True, size=12, color=NAVY)
        ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=5)
        note_cell = ws.cell(r + 1, 2, note)
        note_cell.font = Font(name="Calibri", italic=True, size=9, color="5B6770")
        for rr in (r, r + 1):
            for col in range(2, 6):
                ws.cell(rr, col).fill = shade
        ws.row_dimensions[r].height = 20
        ws.row_dimensions[r + 1].height = 18
        r += 2
    for col in range(2, 6):
        ws.cell(r, col).fill = dark
    ws.cell(r, 2, "Ordinary levy").font = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
    total_cell = ws.cell(r, 3, next_year)
    total_cell.number_format = '"R "#,##0.00'
    total_cell.font = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
    total_cell.fill = dark
    ws.row_dimensions[r].height = 24
    r += 2

    changes = _agm_changes(state)
    if changes:
        ws.cell(r, 2, "What changed").font = Font(name="Calibri", bold=True, size=16, color=NAVY)
        r += 1
        for _size, label, diff, words in changes:
            if diff > 0.5 and "new amount" not in words.lower():
                moved = f"up {money(diff)}"
            elif diff < -0.5:
                moved = f"down {money(abs(diff))}"
            else:
                moved = money(abs(diff))
            ws.cell(r, 2, label).font = Font(name="Calibri", bold=True, size=12)
            ws.cell(r, 3, moved).font = Font(name="Calibri", bold=True, size=12, color="9C0006")
            ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=5)
            ws.cell(r + 1, 2, words).font = Font(name="Calibri", italic=True, size=10, color="5B6770")
            for rr in (r, r + 1):
                for col in range(2, 6):
                    ws.cell(rr, col).border = THIN
            ws.row_dimensions[r].height = 20
            ws.row_dimensions[r + 1].height = 18
            r += 2
        r += 1
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    closer = "The reserve fund is the next sheet. It is not added to the ordinary levy."
    if show_pct and pct is not None:
        closer = "The reserve fund is the next sheet. Its % is not added to the ordinary levy %."
    ws.cell(r, 2, closer).font = Font(name="Calibri", bold=True, size=11, color=NAVY)
    ws.row_dimensions[r].height = 22
    ws.print_area = f"A1:F{r}"
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    res = wb.create_sheet("AGM Reserve")
    r = head(res, "The savings for the big jobs", "This is not part of the ordinary levy. It has its own %." if show_pct else "This is not part of the ordinary levy.")
    opening = reserve_actual_close(state)
    contrib = reserve_contribution(state)
    last = last_reserve_paid(state)
    interest = reserve_interest(state, "yearly")
    paid_over = float(state.get("reserve_paid_over_budget") or 0)
    jobs = _agm_jobs(state)
    spent = sum(amt for _, amt in jobs)
    left = projected_reserve(state)
    res_pct = (contrib / last - 1.0) if last > 0.5 else None

    def pale_line(label, value, kind="rand", emphasis=False):
        nonlocal r
        for col in range(2, 6):
            res.cell(r, col).fill = pale
            res.cell(r, col).border = THIN
        res.cell(r, 2, label).font = Font(name="Calibri", size=13, color="5B6770")
        cell = res.cell(r, 3, value)
        cell.font = Font(name="Calibri", bold=True, size=16, color="9C0006" if emphasis else NAVY)
        if kind == "rand":
            cell.number_format = '"R "#,##0.00'
        elif kind == "month":
            cell.number_format = '"R "#,##0.00" a month"'
        elif kind == "pct":
            cell.number_format = "0.0%"
        res.row_dimensions[r].height = 26
        r += 1

    if abs(opening) < 0.5 and contrib < 0.5 and not jobs:
        res.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        res.cell(r, 2, "This budget has no reserve fund.").font = Font(name="Calibri", size=14, color=NAVY)
        res.print_area = f"A1:F{r}"
        return

    pale_line("In the bank at the start of the new year", opening)
    pale_line("Owners pay next year", contrib)
    pale_line("That is", contrib / 12.0, "month")
    if show_pct and res_pct is not None:
        pale_line("Increase on last year", res_pct, "pct", emphasis=True)
    r += 1
    res.cell(r, 2, "Jobs for next year only").font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    r += 1
    res.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    res.cell(r, 2, "Not the full 10 years. Only what this budget will spend.").font = Font(name="Calibri", italic=True, size=11, color="5B6770")
    r += 1
    if not jobs:
        res.cell(r, 2, "No jobs planned for next year.").font = Font(name="Calibri", size=12)
        r += 1
    else:
        for col, text in ((2, "Job"), (3, "Rand")):
            cell = res.cell(r, col, text)
            cell.font = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
            cell.fill = navy_fill
        res.cell(r, 4).fill = navy_fill
        res.cell(r, 5).fill = navy_fill
        r += 1
        for i, (job, amt) in enumerate(jobs):
            shade = white if i % 2 == 0 else pale
            res.cell(r, 2, job).font = Font(name="Calibri", size=12)
            cell = res.cell(r, 3, amt)
            cell.number_format = '"R "#,##0.00'
            cell.font = Font(name="Calibri", bold=True, size=12, color=NAVY)
            for col in range(2, 6):
                res.cell(r, col).fill = shade
            res.row_dimensions[r].height = 22
            r += 1
        for col in range(2, 6):
            res.cell(r, col).fill = dark
        res.cell(r, 2, "Spent next year").font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        cell = res.cell(r, 3, spent)
        cell.number_format = '"R "#,##0.00'
        cell.font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        cell.fill = dark
        r += 2

    res.cell(r, 2, "What is left").font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    r += 1
    roll = [("Start", opening), ("Plus what owners pay", contrib)]
    if interest > 0.5:
        roll.append(("Plus interest", interest))
    if paid_over > 0.5:
        roll.append(("Plus extra paid into the reserve", paid_over))
    if spent > 0.5:
        roll.append(("Less the jobs", spent))
    for i, (label, amt) in enumerate(roll):
        shade = white if i % 2 == 0 else pale
        res.cell(r, 2, label).font = Font(name="Calibri", size=12)
        cell = res.cell(r, 3, amt)
        cell.number_format = '"R "#,##0.00'
        cell.font = Font(name="Calibri", bold=True, size=12, color=NAVY)
        for col in range(2, 6):
            res.cell(r, col).fill = shade
        res.row_dimensions[r].height = 22
        r += 1
    for col in range(2, 6):
        res.cell(r, col).fill = gold
        res.cell(r, col).border = THIN
    res.cell(r, 2, "Left at the end of the year").font = Font(name="Calibri", bold=True, size=13, color="0F3052")
    cell = res.cell(r, 3, left)
    cell.number_format = '"R "#,##0.00'
    cell.font = Font(name="Calibri", bold=True, size=14, color="0F3052")
    cell.fill = gold
    res.row_dimensions[r].height = 26
    r += 2
    res.merge_cells(start_row=r, start_column=2, end_row=r + 1, end_column=5)
    res.cell(r, 2, "The ordinary levy runs the complex this year.\nThe reserve is saved for the big jobs.").font = Font(name="Calibri", bold=True, size=14, color="0F3052")
    res.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
    for rr in (r, r + 1):
        for col in range(2, 6):
            res.cell(rr, col).fill = gold
            res.cell(rr, col).border = THIN
    res.row_dimensions[r].height = 22
    res.row_dimensions[r + 1].height = 22
    res.print_area = f"A1:F{r + 1}"


EXCEL_SECTION_KEYS = (
    "levy", "other", "recoveries_other", "fixed", "municipal",
    "expenditure", "rm", "personnel", "tax", "projects",
)

def generate_excel(state: dict) -> BytesIO:
    state["has_master_hoa"] = False
    apply_levy_lines(state)
    s = state["sections"]
    wb = Workbook()
    ws = wb.active
    ws.title = "BUDGET"

    def brand(sheet, anchor="B1"):
        path = Path(__file__).parent / "domus_logo_excel.png"
        if not path.exists():
            path = Path(__file__).parent / "domus_logo.jpeg"
        placed_complex = False
        raw_logo = state.get("complex_logo_bytes")
        if raw_logo:
            try:
                from PIL import Image as PILImage
                im = PILImage.open(BytesIO(raw_logo)).convert("RGBA")
                im.thumbnail((168, 92), PILImage.Resampling.LANCZOS)
                canvas = PILImage.new("RGB", (168, 92), (255, 255, 255))
                canvas.paste(im, ((168 - im.size[0]) // 2, (92 - im.size[1]) // 2), im)
                logo_path = Path("/tmp/domus_complex_logo.png")
                canvas.save(logo_path, format="PNG")
                cimg = XLImage(str(logo_path))
                cimg.width, cimg.height = 168, 92
                sheet.add_image(cimg, "A1")
                placed_complex = True
            except Exception:
                placed_complex = False
        if path.exists():
            img = XLImage(str(path))
            if placed_complex:
                img.width, img.height = 150, 58
                sheet.add_image(img, "G1")
            else:
                # 96 dpi file, sized to the artwork. A wrong dpi makes Excel show only a corner.
                img.width = 300
                img.height = 116
                sheet.add_image(img, anchor)
            sheet.row_dimensions[1].height = 78 if placed_complex else 96
        name = (state.get("complex_name") or "").strip()
        year = (state.get("fin_year") or "").strip()
        foot = "Domus Property Management  /  Eiendomsbestuur"
        right = "   ·   ".join(x for x in (name, year) if x)
        for footer in (sheet.oddFooter, sheet.evenFooter):
            footer.left.text = foot
            footer.left.font = "Calibri"
            footer.left.size = 8
            footer.right.text = right
            footer.right.font = "Calibri"
            footer.right.size = 8
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_margins.left = 0.45
        sheet.page_margins.right = 0.45
        sheet.page_margins.top = 0.4
        if state.get("show_estimate_note") and sheet.title == "BUDGET":
            months = 10
            left = 2
            # Rows 1–2 only. Row 3 is already merged on some sheets, and an overlap makes Excel repair the file.
            if not any(
                mr.min_row <= 2 and mr.max_row >= 1 and mr.min_col <= 12 and mr.max_col >= 8
                for mr in sheet.merged_cells.ranges
            ):
                edge = Border(
                    left=Side(style="medium", color="9C0006"),
                    right=Side(style="medium", color="9C0006"),
                    top=Side(style="medium", color="9C0006"),
                    bottom=Side(style="medium", color="9C0006"),
                )
                shade = PatternFill("solid", fgColor="FFF3C4")
                for row in range(1, 3):
                    for col in range(8, 13):
                        cell = sheet.cell(row, col)
                        cell.border = edge
                        cell.fill = shade
                sheet.merge_cells("H1:L2")
                box = sheet["H1"]
                box.value = (
                    "ACTUALS ARE ESTIMATES\n"
                    + (
                        f"The Actual totals are estimates. Only {months} months of figures were available. "
                        f"The remaining {left} months may still change these totals."
                        if left
                        else "The Actual totals cover a full 12 months. They are still estimates until the year is closed."
                    )
                )
                box.font = Font(name="Calibri", bold=True, size=18, color="7A1F1F")
                box.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        sheet.page_margins.bottom = 0.45
        sheet.page_margins.footer = 0.28

    # Old pack: Description | GL Code | Actual | % | Budgeted Yearly | Monthly | Comments
    for i, w in enumerate([3, 42, 12, 14, 10, 16, 14, 46], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def fill(c, color):
        c.fill = PatternFill("solid", fgColor=color)

    def inp(c, val, fmt=None):
        c.value = val
        fill(c, YELLOW)
        c.font = Font(name="Calibri", color=BLUE, size=10)
        c.border = THIN
        c.protection = Protection(locked=False)
        if fmt:
            c.number_format = fmt

    def fml(c, f, bg=None):
        c.value = f"={f}"
        c.font = Font(name="Calibri", size=10)
        c.border = THIN
        c.number_format = MONEY
        if bg:
            fill(c, bg)

    ws.merge_cells("B2:G2")
    ws.row_dimensions[1].height = 64
    brand(ws)
    ws["B2"] = state.get("complex_name") or "BODY CORPORATE / HOA BUDGET"
    ws["B2"].font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    ws["B3"] = state.get("fin_year") or ""
    ws["B3"].font = Font(bold=True, size=12)
    MED = Side(style="medium", color="000000")

    def set_side(cell, left=None, right=None, top=None, bottom=None):
        old = cell.border
        cell.border = Border(
            left=left if left is not None else old.left,
            right=right if right is not None else old.right,
            top=top if top is not None else old.top,
            bottom=bottom if bottom is not None else old.bottom,
        )

    def outline(r1, r2, c1=2, c2=8, line=None):
        line = line or MED
        if r2 < r1:
            return
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                set_side(
                    ws.cell(rr, cc),
                    left=line if cc == c1 else None,
                    right=line if cc == c2 else None,
                    top=line if rr == r1 else None,
                    bottom=line if rr == r2 else None,
                )

    def box_cells(row, cols):
        for cc in cols:
            set_side(ws.cell(row, cc), left=MED, right=MED, top=MED, bottom=MED)

    # Row 5 is the levy-increase box. Row 6 is the gap. Rows 7–12 are the meeting block.
    # PQ and Each Unit use F11 (the agreed levy) and F12 (the pink gap). Do not renumber them.
    ws.merge_cells("B7:D7")
    ws["B7"] = "MEETING DECISION — Levies received"
    ws["B7"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    ws["B7"].alignment = Alignment(vertical="center")
    ws.row_dimensions[7].height = 20
    for col, lab in ((6, "Budgeted Yearly"), (7, "Monthly"), (8, "Comments / Notes")):
        c = ws.cell(7, col, lab)
        fill(c, NAVY)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
        c.border = THIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    meet_labels = {
        8: "Required Annual Levy",
        9: "Required Increase in Levies",
        10: "Agreed increase — type the %" if (state.get("levy_approve_mode") or "costs") == "pct" else "Agreed increase — type the rand",
        11: "Total Annual Levy for the Complex",
    }
    for rr, lab in meet_labels.items():
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
        cell = ws.cell(rr, 2, lab)
        cell.font = Font(name="Calibri", size=14 if rr == 10 else 11)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.merge_cells("B12:D12")
    for rr, height in ((8, 36), (9, 36), (10, 42), (11, 20), (12, 20)):
        ws.row_dimensions[rr].height = height
    _ord_actual = ordinary_actual(state)
    _mode = state.get("levy_approve_mode") or "costs"
    _approved_year = approved_ordinary(state)
    _costs_need = ordinary_total(state)
    ws["H8"] = "Annual Levy Required: The total levy amount that needs to be collected from the entire complex over the year to cover the costs."
    ws["H9"] = "Required Levy Increase: The additional amount that needs to be added to the current annual levy to ensure that the total yearly levy covers the projected costs."
    ws["H10"] = (
        "Type the agreed %. 10% means last year’s ordinary levy plus 10%. The rand follows this %. Do not type a rand here."
        if _mode == "pct" else
        "No increase. Leave this at 0. The levy stays on last year’s ordinary levy."
        if _mode == "hold" else
        "This follows the costs. It is the change from last year’s ordinary levy, not from the monthly levy. Leave it to keep the true increase. Type 0 to charge the same as last year."
    )
    ws["H12"] = "Above zero means costs remain higher"
    for rr, bold, color in ((8, True, NAVY), (9, True, NAVY), (10, False, NAVY), (12, False, "9C0006")):
        ws.cell(rr, 8).font = Font(name="Calibri", size=9, italic=True, bold=bold, color=color)
        ws.cell(rr, 8).alignment = Alignment(wrap_text=True, vertical="center")
    _pay_base = float(state.get("current_monthly_levy") or 0) * 12.0
    if _pay_base < 0.5:
        _pay_base = _ord_actual
    if _mode == "hold" and _ord_actual > 0.5:
        _seed_increase = 0.0
    elif _ord_actual > 0.5:
        _seed_increase = _approved_year - _ord_actual
    elif _pay_base > 0.5:
        _seed_increase = _approved_year - _pay_base
    else:
        _seed_increase = _approved_year
    approved_row = 11

    r = 14
    section_start = None

    def conceal(key, start):
        """Leave the rows in the file so the levy formulas still work, but do not show them."""
        if not state.get("excel_hide_" + key):
            return
        for rr in range(start, r):
            ws.row_dimensions[rr].hidden = True
    block_last = 8

    def bar(title):
        nonlocal r, section_start, block_last
        section_start = r
        block_last = 8
        for col in range(2, 9):
            cell = ws.cell(r, col)
            fill(cell, SECTION)
            cell.border = Border()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        ws.cell(r, 2).value = title
        ws.cell(r, 2).font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        ws.cell(r, 2).alignment = Alignment(vertical="center")
        ws.row_dimensions[r].height = 20
        outline(r, r)
        r += 1

    def hdr():
        nonlocal r
        labs = ["Description", "GL Code", "Actual", "%" if state.get("show_pct") else "", "Budgeted Yearly", "Monthly", "Comments / Notes"]
        for i, lab in enumerate(labs, 2):
            c = ws.cell(r, i, lab)
            fill(c, NAVY)
            c.font = Font(bold=True, color="FFFFFF", size=10)
            c.border = THIN
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 18
        r += 1

    def close_block(total_row):
        if not section_start:
            return
        last_data = total_row - 1
        if last_data >= section_start:
            outline(section_start, last_data)
        box_cells(total_row, (4, 6, 7))

    levy_rows = {}
    named_rows = {}
    levy_comp_rows = []
    levy_buckets = {"expenditure": [], "rm": [], "personnel": [], "tax": [], "special": [], "projects": []}
    cover_pending = []
    total_claim_rows = []
    recovery_excel_rows = {}
    reserve_from_rows = []
    muni_from_rows = []
    interest_rows = []
    reserve_interest_names = {norm(r.get("desc") or "") for r in reserve_interest_lines(state)}
    reserve_mark_rows = []
    reserve_already_rows = []
    write_bucket = {"name": None}

    def write(items, recovery_as_income=False, in_levy=False, owner_box=False, levy_tick=False, claim_col=False, reserve_col=False, mains=None, l_rows=None, no_pct=False, track_interest=False):
        """Old pack formulas: F = D*(1+E), G = F/12. Recoveries shown as positive income when asked."""
        nonlocal r, reserve_mark_rows, reserve_already_rows, cover_pending, recovery_excel_rows, reserve_from_rows, muni_from_rows, interest_rows, block_last, total_claim_rows
        covered = set()
        for it in items or []:
            parent = str(it.get("desc") or "").strip()
            for sub in it.get("subs") or []:
                part = str(sub.get("desc") or "").strip()
                if parent and part:
                    covered.add(norm(f"{parent} — {part}"))
        if covered:
            items = [it for it in items if norm(it.get("desc") or "") not in covered]
        if not items:
            start = r
            r += 1
            return start, start
        start = r
        if items and levy_tick:
            hc = ws.cell(start - 1, 9, "Lowers the ordinary levy")
            fill(hc, NAVY)
            hc.font = Font(bold=True, color="FFFFFF", size=10)
            hc.border = THIN
            ws.column_dimensions["I"].width = 24
            block_last = max(block_last, 9)
        if items and claim_col:
            hc = ws.cell(start - 1, 9, "Comes off this cost")
            fill(hc, NAVY)
            hc.font = Font(bold=True, color="FFFFFF", size=10)
            hc.border = THIN
            ws.column_dimensions["I"].width = 28
            block_last = max(block_last, 9)
        if items and reserve_col:
            hc = ws.cell(start - 1, 10, "Funded by reserve")
            fill(hc, NAVY)
            hc.font = Font(bold=True, color="FFFFFF", size=10)
            hc.border = THIN
            ws.column_dimensions["J"].width = 20
            block_last = max(block_last, 10)
        for it in items:
            desc = it.get("desc") or ""
            inp(ws.cell(r, 2), desc)
            inp(ws.cell(r, 3), it.get("gl") or "")
            act = abs(float(it.get("actual") or 0))
            pct = float(it.get("pct") or 0)
            y = float(it.get("yearly") or 0)
            fam = family(desc)
            if fam == "ordinary":
                levy_rows["ordinary"] = r
            if fam == "csos_inc" or (is_own_scheme_csos(desc) and fam != "csos_exp" and "expense" not in desc.lower()):
                levy_rows["csos"] = r
            if fam == "reserve" and not interest_role(desc):
                levy_rows["reserve"] = r
            if track_interest and norm(desc) in reserve_interest_names:
                interest_rows.append(r)
            if fam == "ins_bill" or re.search(r"insurance recovered|levy\s*[-–]\s*insurance", desc, re.I):
                levy_rows["insurance"] = r
            named_rows[desc] = r
            if claim_col:
                recovery_excel_rows[desc] = r
                if is_total_expense_claim(it.get("claim_against") or ""):
                    total_claim_rows.append(r)
            if mains is not None:
                mains.append(r)
            if reserve_col:
                reserve_mark_rows.append(r)
                if reserve_paid_already(state, it) > 0.5:
                    reserve_already_rows.append(r)
            ins = float(it.get("insurance") or 0)
            rec = bool(it.get("is_recovery")) and not recovery_as_income
            claim_actual = 0.0
            for claim in claims_for_cost(state, desc):
                act_c = abs(float(claim.get("actual") or 0))
                if act_c > 0.5:
                    claim_actual += act_c
            if claim_actual > 0.5:
                hc = ws.cell(start - 1, 12, "Recovery against actual")
                fill(hc, NAVY)
                hc.font = Font(bold=True, color="FFFFFF", size=10)
                hc.border = THIN
                ws.column_dimensions["L"].width = 24
                inp(ws.cell(r, 12), claim_actual, MONEY)
                fml(ws.cell(r, 4), f"MAX(0,{act}-N(L{r}))")
            else:
                inp(ws.cell(r, 4), act, MONEY)
            ins = float(it.get("insurance") or 0)
            linked_csos = is_own_scheme_csos(desc) and fam == "csos_exp" and levy_rows.get("csos")
            ws.cell(r, 5, None)
            if state.get("show_pct"):
                pct_cell = ws.cell(r, 5)
                pct_cell.value = f'=IF(D{r}=0,"",F{r}/D{r}-1)'
                pct_cell.number_format = "0.0%"
                pct_cell.font = Font(name="Calibri", size=10)
                pct_cell.border = THIN
                pct_cell.alignment = Alignment(horizontal="center")
            if fam == "ordinary":
                cell = ws.cell(r, 6)
                cell.border = THIN
                cell.number_format = MONEY
                cell.font = Font(name="Calibri", size=10)
            elif fam == "reserve" and not interest_role(desc) and state.get("reserve_mode") in ("pct15", "15pct", "legal", "pct25", "pct") and levy_rows.get("ordinary"):
                fml(ws.cell(r, 6), "RESERVE!D8*12")
            elif fam == "reserve" and state.get("reserve_mode") == "rm100":
                inp(ws.cell(r, 6), float(reserve_contribution(state) or y or 0), MONEY)
            elif fam in ("boathouse", "boatport"):
                levy_rows[fam] = r
                inp(ws.cell(r, 6), abs(y), MONEY)
            elif linked_csos:
                fml(ws.cell(r, 6), f"F{levy_rows['csos']}")
            elif rec and not recovery_as_income:
                inp(ws.cell(r, 6), -abs(y), MONEY)
            else:
                inp(ws.cell(r, 6), abs(y), MONEY)
            note = clean_note(it.get("note"))
            if write_bucket.get("name") == "projects" and act < 0.5 and abs(y) < 0.5 and not note:
                note = "Blank line for the meeting. Type the job in the yellow name and the rand in Budgeted yearly. Zero does not change the levy."
                extra = "Same % as the ordinary levy. Locked. Do not type on it."
                note = f"{note} | {extra}".strip(" |") if note else extra
            if ins:
                extra = "Insurance payout " + f"{ins:,.2f}"
                note = f"{note} | {extra}".strip(" |") if note else extra
            own = float(it.get("owner_recovery") or 0)
            if owner_box:
                if items and r == start:
                    hc = ws.cell(start - 1, 9, "Cost recoveries")
                    fill(hc, NAVY)
                    hc.font = Font(bold=True, color="FFFFFF", size=10)
                    hc.border = THIN
                    ws.column_dimensions["I"].width = 22
                    block_last = max(block_last, 9)
                inp(ws.cell(r, 9), own, MONEY)
                if own:
                    extra = "Cost recovery " + f"{own:,.2f}" + ". Not income. Taken off this line."
                    note = f"{note} | {extra}".strip(" |") if note else extra
            if claim_actual > 0.5:
                extra = "This year's recovery " + f"{claim_actual:,.2f}" + " comes off this actual. It is not added again."
                note = f"{note} | {extra}".strip(" |") if note else extra
            deduct = ""
            if ins > 0.5:
                deduct += f"-{ins}"
            if owner_box:
                deduct += f"-N(I{r})"
            if deduct and not (isinstance(ws.cell(r, 6).value, str) and str(ws.cell(r, 6).value).startswith("=") and fam in ("ordinary", "csos_exp")):
                fml(ws.cell(r, 7), f"MAX(0,F{r}{deduct})/12")
            else:
                fml(ws.cell(r, 7), f"F{r}/12")
            covers = matching_fixed_lines(state, desc)
            recs = recovery_lines_for(state, desc)
            if covers or recs:
                names = [c.get("desc") or "fixed charge" for c in covers] + [c.get("desc") or "recovery" for c in recs]
                extra = "Owners pay this aside (" + ", ".join(names) + "). That amount is left out of the ordinary levy once."
                if extra not in note:
                    note = f"{note} | {extra}".strip(" |") if note else extra
            if in_levy and not skip_from_ordinary(it, state, ignore_reserve=True):
                piece = None
                if covers or recs:
                    cover_pending.append((r, [c.get("desc") or "" for c in covers], [c.get("desc") or "" for c in recs], deduct, write_bucket["name"]))
                elif deduct:
                    piece = f"MAX(0,F{r}{deduct})"
                else:
                    piece = f"F{r}"
                if piece:
                    levy_comp_rows.append(piece)
                    if write_bucket["name"] in levy_buckets:
                        levy_buckets[write_bucket["name"]].append(piece)
            if levy_tick and (levy_tick is True or levy_line_can_reduce(desc)):
                inp(ws.cell(r, 9), "Yes" if it.get("reduces_levy") else "No")
            if levy_tick == "extra":
                if r == start:
                    hc = ws.cell(start - 1, 10, "Goes to")
                    fill(hc, NAVY)
                    hc.font = Font(bold=True, color="FFFFFF", size=10)
                    hc.border = THIN
                    ws.column_dimensions["J"].width = 28
                    block_last = max(block_last, 10)
                dest = (it.get("goes_to") or "").strip()
                inp(ws.cell(r, 10), dest or "— stays on the invoice —")
                if goes_to_reserve(it, state):
                    reserve_from_rows.append((r, desc))
                    extra = "Goes to the reserve fund. Added to the reserve contributions. Not part of the ordinary levy."
                    note = f"{note} | {extra}".strip(" |") if note else extra
                elif goes_to_municipal(it):
                    muni_from_rows.append(r)
                    extra = "Goes to municipal. Taken off the city bill inside the ordinary levy. Not added again."
                    note = f"{note} | {extra}".strip(" |") if note else extra
                elif dest and norm(dest) not in ("", "stays on the invoice"):
                    extra = "Goes to " + dest + ". Taken off that account, not added again."
                    note = f"{note} | {extra}".strip(" |") if note else extra
            if claim_col:
                inp(ws.cell(r, 9), it.get("claim_against") or "")
                if is_total_expense_claim(it.get("claim_against") or ""):
                    extra = "The complex paid the suppliers. The insurance paid this back, but did not say which job. The Budgeted yearly comes off the total expenses in next year’s levy. If that is 0, the Actual received comes off instead. It comes off once. The supplier bills stay as they are."
                    if extra not in note:
                        note = f"{note} | {extra}".strip(" |") if note else extra
            if reserve_col:
                inp(ws.cell(r, 10), funded_by_reserve(state, it), MONEY)
                paid_now = reserve_paid_already(state, it)
                if paid_now > 0.5:
                    extra = "Paid from the reserve this year " + f"{paid_now:,.2f}" + ". It comes off the actual year on the reserve sheet. It is not in next year’s reserve, and it does not change the new levy."
                    note = f"{note} | {extra}".strip(" |") if note else extra
                elif funded_by_reserve(state, it) > 0.5:
                    extra = "Funded by reserve " + f"{funded_by_reserve(state, it):,.2f}" + ". That rand is left out of the ordinary levy."
                    note = f"{note} | {extra}".strip(" |") if note else extra
            cnote = ws.cell(r, 8, note)
            cnote.font = Font(name="Calibri", size=9, italic=True, color="1F4E79")
            cnote.alignment = Alignment(wrap_text=True, vertical="top")
            cnote.border = THIN
            bits = []
            child_rows = []
            parent = r
            for sub in it.get("subs") or []:
                sub_name = str(sub.get("desc") or "").strip()
                if not sub_name:
                    continue
                bits.append(f"{sub_name} {float(sub.get('yearly') or 0):,.2f}")
            if bits:
                extra = "Breakdown: " + "; ".join(bits) + ". This line is the total of the parts under it. The parts are not added again."
                cnote.value = f"{note} | {extra}".strip(" |") if note else extra
            shown = str(cnote.value or "")
            if len(shown) > 110:
                ws.row_dimensions[r].height = min(108, 22 + (len(shown) // 40) * 14)
            r += 1
            for sub in it.get("subs") or []:
                sub_name = str(sub.get("desc") or "").strip()
                if not sub_name:
                    continue
                sc = ws.cell(r, 2, f"{desc} — {sub_name}")
                sc.font = Font(name="Calibri", size=9, italic=True, color="666666")
                sc.border = THIN
                inp(ws.cell(r, 4), float(sub.get("actual") or 0), MONEY)
                inp(ws.cell(r, 6), float(sub.get("yearly") or 0), MONEY)
                fml(ws.cell(r, 7), f"F{r}/12")
                sn = ws.cell(r, 8, "Part of the line above. Already in that total. Not added again.")
                sn.font = Font(name="Calibri", size=9, italic=True, color="666666")
                child_rows.append(r)
                r += 1
            if child_rows:
                d_sum = "+".join(f"D{n}" for n in child_rows)
                f_sum = "+".join(f"F{n}" for n in child_rows)
                d_formula = f"MAX(0,{d_sum}-N(L{parent}))" if claim_actual > 0.5 else d_sum
                for col, formula in ((4, d_formula), (6, f_sum)):
                    cell = ws.cell(parent, col)
                    cell.value = "=" + formula
                    cell.font = Font(name="Calibri", size=10)
                    cell.border = THIN
                    cell.number_format = MONEY
                    cell.fill = PatternFill("solid", fgColor="FFFFFF")
                    cell.protection = Protection(locked=True)
        return start, r - 1

    def tot(label, start, end, only_rows=None):
        nonlocal r
        ws.cell(r, 2, label).font = Font(bold=True)
        if only_rows:
            fml(ws.cell(r, 4), "+".join(f"D{n}" for n in only_rows) or "0", TOTAL)
            fml(ws.cell(r, 6), "+".join(f"F{n}" for n in only_rows) or "0", TOTAL)
        else:
            fml(ws.cell(r, 4), f"SUM(D{start}:D{end})", TOTAL)
            fml(ws.cell(r, 6), f"SUM(F{start}:F{end})", TOTAL)
        fml(ws.cell(r, 7), f"F{r}/12", TOTAL)
        row_n = r
        close_block(row_n)
        r += 2
        return row_n

    mark = r
    bar("LEVY INCOME")
    hdr()
    levy_items = [it for it in (s.get("levy") or []) if family(it.get("desc") or "") != "reserve"]
    a, b = write(levy_items)
    inc_tot = tot("TOTAL LEVY INCOME", a, b)
    conceal("levy", mark)
    mark = r
    bar("OTHER INCOME")
    hdr()
    a, b = write(list(s.get("other") or []), track_interest=True)
    tot("TOTAL OTHER INCOME", a, b)
    conceal("other", mark)
    mark = r
    bar("RECOVERY INCOME")
    hdr()
    a, b = write(list(s.get("recoveries_other") or []), claim_col=True)
    tot("TOTAL RECOVERY INCOME", a, b)
    conceal("recoveries_other", mark)
    hoa_tot = None
    if state.get("has_master_hoa"):
        bar("Recoveries on HOA Costs")
        hdr()
        a, b = write(s.get("hoa_income") or [])
        hoa_tot = tot("TOTAL OTHER RECOVERIES", a, b)
        for it in s.get("hoa_income") or []:
            named_rows[it.get("desc") or ""] = named_rows.get(it.get("desc") or "")
    muni_gross = [
        x for x in (s.get("municipal") or [])
        if not is_muni_recovery(x.get("desc") or "", x.get("is_recovery"))
        and not re.search(r"paid by the reserve|already paid|shortfall|what the complex pays|why the complex", x.get("desc") or "", re.I)
    ]
    muni_rec = [x for x in (s.get("municipal") or []) if is_muni_recovery(x.get("desc") or "", x.get("is_recovery"))]
    mark = r
    util_tot = None
    if muni_rec:
        bar("Recoveries on Utilities")
        hdr()
        a, b = write(muni_rec, recovery_as_income=True)
        util_tot = tot("TOTAL UTILITY RECOVERIES", a, b)
    bar("Municipal Charges")
    hdr()
    a, b = write(muni_gross)
    muni_g_tot = tot("TOTAL CITY BILL", a, b)
    muni_box = r
    for col, lab in ((4, "Actual"), (6, "Budgeted Yearly"), (7, "Monthly")):
        c = ws.cell(r, col, lab)
        fill(c, NAVY)
        c.font = Font(bold=True, color="FFFFFF", size=9)
        c.border = THIN
        c.alignment = Alignment(horizontal="center")
    r += 1
    ws.cell(r, 2, "What the complex pays for municipal").font = Font(bold=True)
    muni_names_now = {norm(x.get("desc") or "") for x in muni_gross}
    taken_d, taken_f, taken_rows = [], [], set()
    for it in s.get("recoveries_other") or []:
        desc = it.get("desc") or ""
        if abs(float(it.get("yearly") or 0)) < 0.5 and abs(float(it.get("actual") or 0)) < 0.5:
            continue
        against = norm(it.get("claim_against") or "")
        if not (
            is_muni_recovery(desc)
            or _utility_buckets(desc, it.get("claim_against") or "")
            or against in muni_names_now
        ):
            continue
        rowno = named_rows.get(desc)
        if not rowno:
            continue
        taken_rows.add(rowno)
        taken_d.append(f"N(D{rowno})")
        taken_f.append(f"N(F{rowno})")
    d_expr = f"D{muni_g_tot}" + (f"-D{util_tot}" if util_tot else "")
    f_expr = f"F{muni_g_tot}" + (f"-F{util_tot}" if util_tot else "")
    if taken_d:
        d_expr += "-" + "-".join(taken_d)
        f_expr += "-" + "-".join(taken_f)
    fml(ws.cell(r, 4), f"MAX(0,{d_expr})")
    fml(ws.cell(r, 6), f"MAX(0,{f_expr})", RED)
    fml(ws.cell(r, 7), f"F{r}/12", RED)
    ws.cell(r, 8, "City bill minus the recoveries typed under Recovery income. Those lines are not repeated here. Already inside the new levy.").font = Font(italic=True, size=9, color="1F4E79")
    ws.cell(r, 8).alignment = Alignment(wrap_text=True, vertical="center")
    net_muni = r
    r += 1
    paid_amt = municipal_paid_by_reserve(state)
    paid_row = None
    if paid_amt > 0.5:
        ws.cell(r, 2, "Already paid from the reserve")
        inp(ws.cell(r, 4), paid_amt, MONEY)
        ws.cell(r, 8, "Comes off this year's municipal actual only. The reserve is lower by this rand. It is not in the new levy.").font = Font(italic=True, size=9, color="1F4E79")
        paid_row = r
        r += 1
        ws.cell(r, 2, "Still to carry after the reserve payment").font = Font(italic=True, size=9, color="9C0006")
        fml(ws.cell(r, 4), f"MAX(0,D{net_muni}-N(D{paid_row}))", RED)
        fml(ws.cell(r, 7), f"D{r}/12", RED)
        r += 1
    actual_map = {g["name"]: g for g in municipal_gaps(state, "actual")}
    yearly_map = {g["name"]: g for g in municipal_gaps(state, "yearly")}
    gap_order = ["Electricity", "Water", "Sewerage", "Refuse", "Sewer plant electricity", "Rates", "Other municipal"]
    gap_names = [n for n in gap_order if n in actual_map or n in yearly_map]
    gap_names += [n for n in list(actual_map) + list(yearly_map) if n not in gap_names]
    under_rows = []
    for name in gap_names:
        ag = actual_map.get(name) or {}
        yg = yearly_map.get(name) or {}
        if float(ag.get("gap") or 0) > 1 or float(yg.get("gap") or 0) > 1:
            under_rows.append((name, ag, yg))
    if under_rows:
        ws.cell(r, 2, "Why the complex still pays this").font = Font(bold=True, size=10, color="9C0006")
        r += 1
        ws.cell(
            r, 2,
            "It is not an extra charge. Either the complex pays it (owners are not billed on their own account), there may be a leak, or it is for communal property such as gates, lights and the common ground. "
            "Actual is last year. Budgeted yearly is what goes into the new levy. These lines are not added again.",
        ).font = Font(italic=True, size=9, color="9C0006")
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        ws.row_dimensions[r].height = 36
        r += 1
        for name, ag, yg in under_rows:
            gross_descs = list(dict.fromkeys((ag.get("gross_descs") or []) + (yg.get("gross_descs") or [])))
            rec_descs = list(dict.fromkeys((ag.get("rec_descs") or []) + (yg.get("rec_descs") or [])))
            ws.cell(r, 2, f"{name} — complex still pays")

            def _side(descs, col):
                cells = [f"{col}{named_rows[d]}" for d in descs if d in named_rows]
                return "+".join(cells) if cells else "0"

            g_d, r_d = _side(gross_descs, "D"), _side(rec_descs, "D")
            g_f, r_f = _side(gross_descs, "F"), _side(rec_descs, "F")
            if gross_descs or rec_descs:
                fml(ws.cell(r, 4), f"MAX(0,({g_d})-({r_d}))", RED)
                fml(ws.cell(r, 6), f"MAX(0,({g_f})-({r_f}))", RED)
            else:
                inp(ws.cell(r, 4), max(0.0, float(ag.get("gap") or 0)), MONEY)
                inp(ws.cell(r, 6), max(0.0, float(yg.get("gap") or 0)), MONEY)
                fill(ws.cell(r, 4), RED)
                fill(ws.cell(r, 6), RED)
            fml(ws.cell(r, 7), f"F{r}/12", RED)
            r += 1
    elif paid_amt <= 0.5:
        ws.cell(r, 2, "If this is zero, owners paid the city bill back. There is no municipal shortfall.").font = Font(italic=True, size=9, color="666666")
        r += 1
    outline(muni_box, r - 1)
    r += 1
    conceal("municipal", mark)
    def write_actual_after_recoveries(label, total_row, items):
        nonlocal r
        names = {norm(it.get("desc") or "") for it in items}
        refs = []
        seen = set()
        for claim in s.get("recoveries_other") or []:
            if norm(claim.get("claim_against") or "") not in names:
                continue
            if abs(float(claim.get("actual") or 0)) < 0.5:
                continue
            crow = named_rows.get(claim.get("desc") or "")
            if crow and crow not in seen:
                seen.add(crow)
                refs.append(f"N(D{crow})")
        if not refs:
            return
        ws.cell(r, 2, label).font = Font(italic=True, size=9, color="9C0006")
        fml(ws.cell(r, 4), f"MAX(0,D{total_row}-" + "-".join(refs) + ")", RED)
        r += 2

    mark = r
    bar("EXPENDITURE")
    hdr()
    exp_items = list(s.get("expenditure") or [])
    if state.get("has_master_hoa"):
        exp_items = exp_items + list(s.get("hoa_expense") or [])
    exp_mains = []
    exp_l = []
    write_bucket["name"] = "expenditure"
    a, b = write(exp_items, in_levy=True, owner_box=True, reserve_col=True, mains=exp_mains, l_rows=exp_l)
    exp_tot = tot("TOTAL EXPENDITURE", a, b, exp_mains or None)
    conceal("expenditure", mark)
    mark = r
    bar("REPAIR AND MAINTENANCE")
    hdr()
    rm_from = len(reserve_mark_rows)
    rm_mains = []
    rm_l = []
    write_bucket["name"] = "rm"
    a, b = write(s.get("rm") or [], in_levy=True, owner_box=True, reserve_col=True, mains=rm_mains, l_rows=rm_l)
    rm_mark_rows = reserve_mark_rows[rm_from:]
    rm_tot = tot("Total Repair and Maintenance", a, b, rm_mains or None)
    conceal("rm", mark)

    def yes_sum(rows) -> str:
        if not rows:
            return "0"
        return "+".join(f"N(J{n})" for n in rows)

    mark = r
    bar("PERSONNEL")
    hdr()
    write_bucket["name"] = "personnel"
    a, b = write(s.get("personnel") or [], in_levy=True, reserve_col=True)
    per_tot = tot("Total Personnel Expenses", a, b)
    conceal("personnel", mark)
    mark = r
    bar("INCOME TAX")
    hdr()
    write_bucket["name"] = "tax"
    a, b = write(s.get("tax") or [], in_levy=True, reserve_col=True)
    tax_tot = tot("TOTAL TAX", a, b)
    conceal("tax", mark)
    if state.get("special_in_ordinary"):
        bar("10 YEAR MAINTENANCE PROJECTS")
        labs = ["Description", "GL Code", "Spent last year", "", "Next year", "Monthly", "Comments / Notes"]
        for i, lab in enumerate(labs, 2):
            c = ws.cell(r, i, lab)
            fill(c, NAVY)
            c.font = Font(bold=True, color="FFFFFF", size=10)
            c.border = THIN
        r += 1
        write_bucket["name"] = "special"
        a, b = write(s.get("special") or [], in_levy=True, no_pct=True)
        tot("Total 10-year maintenance projects", a, b)
    proj_items = [x for x in (s.get("projects") or []) if isinstance(x, dict)]
    if proj_items:
        mark = r
        bar("SPECIAL PROJECTS")
        hdr()
        write_bucket["name"] = "projects"
        a, b = write(proj_items, in_levy=True)
        tot("TOTAL SPECIAL PROJECTS", a, b)
        conceal("projects", mark)
    charged = [
        x for x in (s.get("fixed") or [])
        if float(x.get("yearly") or 0) > 0.5
        and (x.get("claim_against") or "").strip()
    ]
    if charged:
        mark = r
        bar("EQUAL CHARGES BILLED TO OWNERS (same rand each unit)")
        hdr()
        a, b = write(charged)
        tot("TOTAL EQUAL CHARGES", a, b)
        conceal("fixed", mark)

    for cost_r, fixed_descs, rec_descs, deduct, bucket in cover_pending:
        fixed_refs = [f"N(F{named_rows[d]})" for d in fixed_descs if d in named_rows]
        rec_refs = [f"N(F{recovery_excel_rows[d]})" for d in rec_descs if d in recovery_excel_rows]
        bits = []
        if fixed_refs:
            bits.append("+".join(fixed_refs) if len(fixed_refs) > 1 else fixed_refs[0])
        if rec_refs:
            bits.append("+".join(rec_refs) if len(rec_refs) > 1 else rec_refs[0])
        if len(bits) == 2:
            taken = f"IF(ABS(({bits[0]})-({bits[1]}))<0.5,{bits[0]},({bits[0]})+({bits[1]}))"
        elif bits:
            taken = bits[0]
        else:
            taken = "0"
        if bits:
            piece = f"MAX(0,F{cost_r}{deduct}-{taken})"
        elif deduct:
            piece = f"MAX(0,F{cost_r}{deduct})"
        else:
            piece = f"F{cost_r}"
        levy_comp_rows.append(piece)
        if bucket in levy_buckets:
            levy_buckets[bucket].append(piece)

    # Ordinary = net municipal + each cost line that is not billed separately (estate / insurance / garden / CSOS)
    extra_off = []
    named_muni = {norm(x.get("desc") or "") for x in (s.get("municipal") or [])}
    muni_cost_names = {
        norm(x.get("desc") or "")
        for x in (s.get("municipal") or [])
        if not is_muni_recovery(x.get("desc") or "", x.get("is_recovery"))
    }
    for it in s.get("recoveries_other") or []:
        desc = it.get("desc") or ""
        if norm(desc) in named_muni:
            continue
        if abs(float(it.get("yearly") or 0)) < 0.5:
            continue
        against = norm(it.get("claim_against") or "")
        if is_muni_recovery(desc) or against in muni_cost_names or bool(against and re.search(r"electric|water|sewer|refuse|rates", against)):
            rowno = named_rows.get(desc)
            if rowno and rowno not in taken_rows:
                extra_off.append(f"N(F{rowno})")
    for it in s.get("fixed") or []:
        if abs(float(it.get("yearly") or 0)) < 0.5:
            continue
        against = norm(it.get("claim_against") or "")
        if against and against in muni_cost_names:
            rowno = named_rows.get(it.get("desc") or "")
            if rowno:
                extra_off.append(f"N(F{rowno})")
    if muni_from_rows:
        extra_off.extend(f"N(F{n})" for n in muni_from_rows)
    muni_piece = f"F{net_muni}-(" + "+".join(extra_off) + ")" if extra_off else f"F{net_muni}"
    bits = muni_piece
    if levy_comp_rows:
        bits += "+" + "+".join(str(n) if isinstance(n, str) else f"F{n}" for n in levy_comp_rows)
    # Levy income and other income do not lower the ordinary levy.
    next_reserve_rows = [n for n in reserve_mark_rows if n not in reserve_already_rows]
    if next_reserve_rows:
        bits += f"-({yes_sum(next_reserve_rows)})"
    if reserve_inside_levy(state):
        bits += "+RESERVE!D8*12"
    claim_line = None
    if total_claim_rows:
        bar("CLAIMS OFF THE EXPENSE TOTAL")
        ws.cell(r, 2, "Less: insurance claims not split by job").font = Font(name="Calibri", bold=True, size=11)
        fml(
            ws.cell(r, 6),
            "-(" + "+".join(f"IF(ABS(N(F{n}))>0.5,ABS(N(F{n})),ABS(N(D{n})))" for n in total_claim_rows) + ")",
            TOTAL,
        )
        fml(ws.cell(r, 7), f"F{r}/12", TOTAL)
        claim_note = ws.cell(
            r, 8,
            "The complex paid the suppliers. The insurance paid this back, but did not say which job. "
            "This comes off the total expenses in next year’s levy, once. "
            "If Budgeted yearly on the recovery is 0, the Actual received is used. The supplier bills above stay as they are.",
        )
        claim_note.font = Font(name="Calibri", italic=True, size=9, color=NAVY)
        claim_note.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 48
        claim_line = r
        r += 2
        bits += f"+F{claim_line}"
    bar("ORDINARY LEVY (what we charge)")
    levy_words = "Ordinary levy = net municipal + expenditure + repairs + personnel + tax + special projects, minus the rand funded by the reserve, minus a fixed charge whose Comes off names that cost. A municipal recovery comes off the city bill. It is not added as income. Other income does not change this levy. The reserve is its own line, split by PQ. CSOS is per unit. Neither is in this amount."
    if reserve_inside_levy(state):
        levy_words += " The agreed reserve on the RESERVE sheet is included in this levy. It is not a line under Levy Income."
    label = ws.cell(r, 2, "Ordinary levy")
    label.font = Font(name="Calibri", bold=True, size=11)
    note = ws.cell(r, 8, levy_words)
    note.font = Font(name="Calibri", italic=True, size=9, color=NAVY)
    note.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[r].height = 96
    fml(ws.cell(r, 6), f"MAX(0,{bits})", RED)
    fml(ws.cell(r, 7), f"F{r}/12", RED)
    ord_check = r
    outline(section_start, ord_check)
    box_cells(ord_check, (6, 7))
    if levy_rows.get("ordinary"):
        ws.cell(levy_rows["ordinary"], 6).value = f"=F{ord_check}"
        ws.cell(levy_rows["ordinary"], 6).font = Font(name="Calibri", size=10)
        ws.cell(levy_rows["ordinary"], 6).number_format = MONEY
        fill(ws.cell(levy_rows["ordinary"], 6), RED)
    r += 2
    if levy_rows.get("ordinary"):
        ord_row = levy_rows["ordinary"]
        wb.defined_names.add(DefinedName(name="OrdinaryActual", attr_text=f"BUDGET!$D${ord_row}"))
        fml(ws.cell(8, 6), f"F{ord_check}")
        fml(ws.cell(8, 7), "F8/12")
        fml(ws.cell(9, 6), "IF(OrdinaryActual=0,F8,F8-OrdinaryActual)")
        fml(ws.cell(9, 7), "F9/12")
        agreed = ws.cell(10, 6)
        if _mode == "pct" and _ord_actual > 0.5:
            inp(agreed, float(state.get("levy_approved_pct") or 0) / 100.0, "0.0%")
            agreed.font = Font(name="Calibri", color=BLUE, size=18)
            agreed.alignment = Alignment(horizontal="center", vertical="center")
            month = ws.cell(10, 7)
            month.value = "=IF(OrdinaryActual=0,0,OrdinaryActual*F10/12)"
            month.font = Font(name="Calibri", size=11)
            month.number_format = MONEY
            month.alignment = Alignment(horizontal="center", vertical="center")
            fml(ws.cell(11, 6), "IF(OrdinaryActual=0,F8,OrdinaryActual*(1+F10))")
        elif _mode in ("hold", "amount") and _approved_year > 0.5 and not (
            _mode == "amount" and float(state.get("levy_approved_amount") or 0) < 0.5
        ):
            inp(agreed, _seed_increase, MONEY)
            agreed.font = Font(name="Calibri", color=BLUE, size=14)
            agreed.alignment = Alignment(horizontal="center", vertical="center")
            month = ws.cell(10, 7)
            month.value = "=F10/12"
            month.font = Font(name="Calibri", size=11)
            month.number_format = MONEY
            month.alignment = Alignment(horizontal="center", vertical="center")
            fml(ws.cell(11, 6), "IF(OrdinaryActual=0,F10,OrdinaryActual+F10)")
        else:
            agreed.value = "=F9"
            fill(agreed, YELLOW)
            agreed.border = THIN
            agreed.protection = Protection(locked=False)
            agreed.number_format = MONEY
            agreed.font = Font(name="Calibri", color=BLUE, size=14)
            agreed.alignment = Alignment(horizontal="center", vertical="center")
            month = ws.cell(10, 7)
            month.value = "=F10/12"
            month.font = Font(name="Calibri", size=11)
            month.number_format = MONEY
            month.alignment = Alignment(horizontal="center", vertical="center")
            fml(ws.cell(11, 6), "IF(OrdinaryActual=0,F10,OrdinaryActual+F10)")
        fml(ws.cell(11, 7), "F11/12", "C6EFCE")
        fml(ws.cell(12, 6), "F8-F11", RED)
        fml(ws.cell(12, 7), "F12/12", RED)
        _pay_now_year = float(state.get("current_monthly_levy") or 0) * 12.0
        ws["AA1"] = _pay_now_year
        ws["AA1"].number_format = MONEY
        wb.defined_names.add(DefinedName(name="PayNow", attr_text="BUDGET!$AA$1"))
        ws.column_dimensions["AA"].hidden = True
        if state.get("show_levy_pct"):
            ws.merge_cells("B5:D5")
            ws["B5"] = "Ordinary levy increase"
            ws["B5"].font = Font(name="Calibri", bold=True, size=14, color=NAVY)
            ws["B5"].alignment = Alignment(horizontal="center", vertical="center")
            pct = ws["F5"]
            if reserve_inside_levy(state):
                pct.value = '=IF(OrdinaryActual=0,"",(F11-MIN(RESERVE!D8*12,MAX(0,F11-(F8-RESERVE!D8*12)))-OrdinaryActual)/OrdinaryActual)'
            elif _mode == "pct":
                pct.value = "=F10"
            else:
                pct.value = '=IF(OrdinaryActual=0,"",(F11-OrdinaryActual)/OrdinaryActual)'
            pct.number_format = "0.0%"
            pct.font = Font(name="Calibri", bold=True, size=18, color=NAVY)
            pct.border = THIN
            pct.alignment = Alignment(horizontal="center", vertical="center")
            ws.merge_cells("G5:H5")
            ws["G5"] = (
                "This is the agreed %. The levy follows it."
                if _mode == "pct" else
                "Ordinary levy only. The % follows the rand. It does not change the levy."
            )
            ws["G5"].font = Font(name="Calibri", italic=True, size=9, color=NAVY)
            ws["G5"].alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[5].height = 24
            outline(5, 5)
        outline(7, 12)
        for rr in (8, 9, 11, 12):
            for cc in (6, 7):
                ws.cell(rr, cc).alignment = Alignment(horizontal="center", vertical="center")
    else:
        outline(7, 12)
    wb.defined_names.add(DefinedName(name="ReserveActual", attr_text="RESERVE!$C$7"))
    ws.column_dimensions["E"].hidden = not bool(state.get("show_pct"))
    if state.get("show_pct"):
        ws.column_dimensions["E"].width = 12
    ws.column_dimensions["C"].hidden = not bool(state.get("show_gl_col", True))
    ws.column_dimensions["G"].hidden = not bool(state.get("show_monthly", True))
    ws.column_dimensions["H"].hidden = not bool(state.get("show_notes", True))

    pq = wb.create_sheet("PQ")
    pq["A2"] = "PQ / LEVY SCHEDULE" + (("  ·  " + (state.get("complex_name") or "")) if state.get("complex_name") else "")
    pq["A2"].font = Font(bold=True, size=14, color=NAVY)
    bills = pq_bill_lines(state)
    inside = reserve_inside_levy(state) and reserve_contribution(state) > 0.5
    pq["B3"] = "Monthly"
    pq["B3"].font = Font(bold=True, size=11, color=NAVY)
    name_to_budget = {
        "Levies": f"BUDGET!G{approved_row}" if approved_row else (f"BUDGET!G{levy_rows['ordinary']}" if levy_rows.get("ordinary") else None),
        "CSOS": f"BUDGET!G{levy_rows['csos']}" if levy_rows.get("csos") else None,
        "Reserve Fund": "RESERVE!D8",
        "Insurance": f"BUDGET!G{levy_rows['insurance']}" if levy_rows.get("insurance") else None,
    }
    for it in (s.get("hoa_income") or []) + (s.get("fixed") or []):
        nm = it.get("desc") or ""
        if nm in named_rows:
            name_to_budget[nm] = f"BUDGET!G{named_rows[nm]}"
    for name, _yearly, _split in bills:
        if name in named_rows and name not in name_to_budget:
            name_to_budget[name] = f"BUDGET!G{named_rows[name]}"

    def _sheet_monthly(ref):
        if not ref:
            return None, None
        if ref.startswith("BUDGET!G"):
            return ref, "BUDGET!D" + ref[len("BUDGET!G"):] + "/12"
        if ref == "RESERVE!D8":
            return ref, "RESERVE!C7/12"
        return ref, None

    def _link(cell, formula):
        fml(cell, formula)

    units = state.get("pq") or [{"Unit": "UNIT-1", "PQ": 1.0}]
    n_units = max(len(units), 1)
    ordinary = {"pay": 5, "chg": 6, "will": 7}
    reserve_g = {"pay": 9, "chg": 10, "will": 11}
    extra_blocks = []
    cursor = 13
    for name, yearly, split in bills:
        if name in ("Levies", "Reserve Fund", "CSOS"):
            continue
        extra_blocks.append({
            "name": name, "yearly": float(yearly or 0), "split": split,
            "pay": cursor, "chg": cursor + 1, "will": cursor + 2,
        })
        cursor += 4
    invoice = []
    for name, yearly, split in bills:
        if name == "CSOS":
            split = "csos"
        invoice.append({"name": name, "yearly": float(yearly or 0), "split": split, "col": cursor})
        cursor += 1
    total_col = cursor
    cursor += 2
    increase_col = cursor
    by_inv = {it["name"]: it for it in invoice}
    levy_inv = by_inv.get("Levies")
    first_data = 8
    last_u = 7 + len(units)
    tot_row = last_u + 1
    pq["A3"] = (
        "Levy change is the ordinary levy only. Reserve change is this year's reserve minus last year's. "
        "Total increase is only the change: the levy, CSOS and the reserve"
        + (", and each fixed charge such as insurance or electricity." if extra_blocks else ".")
        + " It is not added again into the Total. The Total on the right is the bill."
    )
    pq["A3"].font = Font(italic=True, size=9, color="666666")
    pq["A3"].alignment = Alignment(wrap_text=True, vertical="center")
    pq.row_dimensions[3].height = 32
    if levy_inv:
        src = name_to_budget.get("Levies")
        if src:
            _link(pq.cell(4, levy_inv["col"]), src)
        else:
            _link(pq.cell(4, levy_inv["col"]), str(float(levy_inv["yearly"] or 0) / 12.0))
        if inside:
            _link(pq.cell(4, ordinary["will"]), f"{get_column_letter(levy_inv['col'])}4-RESERVE!D8")
        else:
            _link(pq.cell(4, ordinary["will"]), f"{get_column_letter(levy_inv['col'])}4")
    else:
        _link(pq.cell(4, ordinary["will"]), "0")
    _link(pq.cell(4, ordinary["pay"]), "IF(PayNow=0,IF(OrdinaryActual=0,0,OrdinaryActual/12),PayNow/12)")
    _link(pq.cell(4, ordinary["chg"]), f"{get_column_letter(ordinary['will'])}4-{get_column_letter(ordinary['pay'])}4")
    _link(pq.cell(4, reserve_g["pay"]), "RESERVE!C7/12")
    _link(pq.cell(4, reserve_g["will"]), "RESERVE!D8")
    _link(pq.cell(4, reserve_g["chg"]), f"{get_column_letter(reserve_g['will'])}4-{get_column_letter(reserve_g['pay'])}4")
    if "Reserve Fund" in by_inv:
        _link(pq.cell(4, by_inv["Reserve Fund"]["col"]), "RESERVE!D8")
    for block in extra_blocks:
        will_ref, pay_ref = _sheet_monthly(name_to_budget.get(block["name"]))
        if will_ref:
            _link(pq.cell(4, block["will"]), will_ref)
        else:
            _link(pq.cell(4, block["will"]), str(block["yearly"] / 12.0))
        if pay_ref:
            _link(pq.cell(4, block["pay"]), pay_ref)
        else:
            _link(pq.cell(4, block["pay"]), "0")
        _link(pq.cell(4, block["chg"]), f"{get_column_letter(block['will'])}4-{get_column_letter(block['pay'])}4")
        inv = by_inv.get(block["name"])
        if inv:
            _link(pq.cell(4, inv["col"]), f"{get_column_letter(block['will'])}4")
    captions = {
        ordinary["pay"]: "whole complex, what they pay now",
        ordinary["chg"]: "levy, this year − what they pay now",
        ordinary["will"]: "whole complex, this year",
        reserve_g["pay"]: "reserve, last year",
        reserve_g["chg"]: "reserve, this year − last year",
        reserve_g["will"]: "whole complex, this year",
        increase_col: "extra rands only. Not a %. The levy % and the reserve % are not on this sheet.",
    }
    for block in extra_blocks:
        captions[block["pay"]] = "what they pay now"
        captions[block["chg"]] = "this year − what they pay now"
        captions[block["will"]] = "whole complex, this year"
    for it in invoice:
        if it["split"] == "equal":
            captions[it["col"]] = "equal / unit"
        elif it["split"] == "reserve":
            captions[it["col"]] = "× PQ"
        elif it["split"] == "csos":
            captions[it["col"]] = "2% of (levy − R500), max R40"
        else:
            captions[it["col"]] = "× ratio"
    for col, text in captions.items():
        pq.cell(5, col, text)
        pq.cell(5, col).font = Font(italic=True, size=8, color="666666")
        pq.cell(5, col).alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    pq.row_dimensions[5].height = 32

    def _group_title(c1, c2, title):
        pq.merge_cells(start_row=6, start_column=c1, end_row=6, end_column=c2)
        cell = pq.cell(6, c1, title)
        cell.font = Font(bold=True, size=11, color=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    _group_title(ordinary["pay"], ordinary["will"], "Ordinary Levy")
    _group_title(reserve_g["pay"], reserve_g["will"], "Reserve Fund")
    for block in extra_blocks:
        _group_title(block["pay"], block["will"], block["name"])
    headers = {
        1: "#", 2: "Unit", 3: "Ratio", 4: "PQ",
        ordinary["pay"]: "Pay now", ordinary["chg"]: "Levy change", ordinary["will"]: "Will pay this year",
        reserve_g["pay"]: "Pay now", reserve_g["chg"]: "Reserve change", reserve_g["will"]: "Will pay this year",
        total_col: "Total", increase_col: "Total increase",
    }
    for block in extra_blocks:
        headers[block["pay"]] = "Pay now"
        headers[block["chg"]] = "Change"
        headers[block["will"]] = "Will pay this year"
    for it in invoice:
        headers[it["col"]] = it["name"]
        cell = pq.cell(3, it["col"], it["name"])
        fill(cell, NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    for col, label in headers.items():
        cell = pq.cell(7, col, label)
        fill(cell, NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    pq.row_dimensions[7].height = 30
    levy_letter = get_column_letter(levy_inv["col"]) if levy_inv else "G"
    csos_col = by_inv["CSOS"]["col"] if "CSOS" in by_inv else None
    equal_reserve = (state.get("reserve_bill") or "pq") == "equal"
    for i, u in enumerate(units):
        rr = first_data + i
        pq.cell(rr, 1, i + 1)
        pq.cell(rr, 2, str(u.get("Unit", "")))
        pq.cell(rr, 3, unit_ratio(u)).number_format = "0.000000"
        pq.cell(rr, 4, unit_pq(u)).number_format = "0.000000"
        _link(pq.cell(rr, ordinary["pay"]), f"$C{rr}*{get_column_letter(ordinary['pay'])}$4")
        _link(pq.cell(rr, ordinary["will"]), f"$C{rr}*{get_column_letter(ordinary['will'])}$4")
        _link(pq.cell(rr, ordinary["chg"]), f"{get_column_letter(ordinary['will'])}{rr}-{get_column_letter(ordinary['pay'])}{rr}")
        if equal_reserve:
            _link(pq.cell(rr, reserve_g["pay"]), f"{get_column_letter(reserve_g['pay'])}$4/{n_units}")
            _link(pq.cell(rr, reserve_g["will"]), f"{get_column_letter(reserve_g['will'])}$4/{n_units}")
        else:
            _link(pq.cell(rr, reserve_g["pay"]), f"$D{rr}*{get_column_letter(reserve_g['pay'])}$4")
            _link(pq.cell(rr, reserve_g["will"]), f"$D{rr}*{get_column_letter(reserve_g['will'])}$4")
        _link(pq.cell(rr, reserve_g["chg"]), f"{get_column_letter(reserve_g['will'])}{rr}-{get_column_letter(reserve_g['pay'])}{rr}")
        for block in extra_blocks:
            if block["split"] == "equal":
                _link(pq.cell(rr, block["pay"]), f"{get_column_letter(block['pay'])}$4/{n_units}")
                _link(pq.cell(rr, block["will"]), f"{get_column_letter(block['will'])}$4/{n_units}")
            else:
                _link(pq.cell(rr, block["pay"]), f"$C{rr}*{get_column_letter(block['pay'])}$4")
                _link(pq.cell(rr, block["will"]), f"$C{rr}*{get_column_letter(block['will'])}$4")
            _link(pq.cell(rr, block["chg"]), f"{get_column_letter(block['will'])}{rr}-{get_column_letter(block['pay'])}{rr}")
        for it in invoice:
            letter = get_column_letter(it["col"])
            if it["split"] == "equal":
                _link(pq.cell(rr, it["col"]), f"{letter}$4/{n_units}")
            elif it["split"] == "csos":
                _link(pq.cell(rr, it["col"]), f"MIN(40,MAX(0,({levy_letter}{rr}-500)*0.02))")
            elif it["split"] == "reserve":
                _link(pq.cell(rr, it["col"]), f"$D{rr}*{letter}$4")
            else:
                _link(pq.cell(rr, it["col"]), f"$C{rr}*{letter}$4")
        if invoice:
            _link(pq.cell(rr, total_col), f"SUM({get_column_letter(invoice[0]['col'])}{rr}:{get_column_letter(invoice[-1]['col'])}{rr})")
        parts = [
            f"{get_column_letter(ordinary['chg'])}{rr}",
            f"{get_column_letter(reserve_g['chg'])}{rr}",
        ]
        if csos_col:
            parts.append(
                f"({get_column_letter(csos_col)}{rr}-MIN(40,MAX(0,({get_column_letter(ordinary['pay'])}{rr}-500)*0.02)))"
            )
        for block in extra_blocks:
            parts.append(f"{get_column_letter(block['chg'])}{rr}")
        _link(pq.cell(rr, increase_col), "+".join(parts))
    if csos_col:
        letter = get_column_letter(csos_col)
        _link(pq.cell(4, csos_col), f"SUM({letter}{first_data}:{letter}{last_u})")
        if state.get("auto_csos", True) and levy_rows.get("csos"):
            row = levy_rows["csos"]
            fml(ws.cell(row, 6), f"SUM(PQ!{letter}{first_data}:{letter}{last_u})*12")
            fml(ws.cell(row, 7), f"F{row}/12")
    pq.cell(tot_row, 2, "TOTAL").font = Font(bold=True)
    pq.cell(tot_row, 3, f"=SUM(C{first_data}:C{last_u})")
    pq.cell(tot_row, 3).number_format = "0.000000"
    pq.cell(tot_row, 3).font = Font(bold=True)
    pq.cell(tot_row, 4, f"=SUM(D{first_data}:D{last_u})")
    pq.cell(tot_row, 4).number_format = "0.000000"
    pq.cell(tot_row, 4).font = Font(bold=True)
    sum_cols = [
        ordinary["pay"], ordinary["chg"], ordinary["will"],
        reserve_g["pay"], reserve_g["chg"], reserve_g["will"],
        total_col, increase_col,
    ]
    for block in extra_blocks:
        sum_cols += [block["pay"], block["chg"], block["will"]]
    for it in invoice:
        sum_cols.append(it["col"])
    for col in sum_cols:
        letter = get_column_letter(col)
        cell = pq.cell(tot_row, col, f"=SUM({letter}{first_data}:{letter}{last_u})")
        cell.number_format = MONEY
        cell.font = Font(bold=True)
        fill(cell, TOTAL)

    def _box(r1, r2, c1, c2):
        med = Side(style="medium", color="000000")
        thin = Side(style="thin", color="B0B0B0")
        for rr_ in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                pq.cell(rr_, cc).border = Border(
                    left=med if cc == c1 else thin,
                    right=med if cc == c2 else thin,
                    top=med if rr_ == r1 else thin,
                    bottom=med if rr_ == r2 else thin,
                )

    _box(7, tot_row, 1, 3)
    _box(7, tot_row, ordinary["pay"], ordinary["will"])
    _box(7, tot_row, reserve_g["pay"], reserve_g["will"])
    for block in extra_blocks:
        _box(7, tot_row, block["pay"], block["will"])
    if invoice:
        _box(7, tot_row, invoice[0]["col"], total_col)
    _box(7, tot_row, increase_col, increase_col)
    for col in headers:
        cell = pq.cell(7, col)
        fill(cell, NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
    note_row = tot_row + 2
    pq.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=max(6, increase_col))
    pq.cell(note_row, 2, "White cells are formulas. Do not type on them. Total increase is the change only. It is not part of the Total.")
    pq.cell(note_row, 2).font = Font(italic=True, size=9, color="666666")
    pq.column_dimensions["A"].width = 6
    pq.column_dimensions["B"].width = 22
    pq.column_dimensions["C"].width = 14
    for gap in (4, 8, 12):
        pq.column_dimensions[get_column_letter(gap)].width = 1.4
    for block in extra_blocks:
        pq.column_dimensions[get_column_letter(block["pay"] - 1)].width = 1.4
    pq.column_dimensions[get_column_letter(increase_col - 1)].width = 1.4
    for col in headers:
        if col <= 3:
            continue
        pq.column_dimensions[get_column_letter(col)].width = 14
    pq.column_dimensions["B"].width = 22
    pq.row_dimensions[1].height = 64
    brand(pq)

    eu = wb.create_sheet("EACH UNIT")
    eu["A2"] = "WHAT EACH UNIT PAYS" + (("  ·  " + (state.get("complex_name") or "")) if state.get("complex_name") else "")
    eu["A2"].font = Font(bold=True, size=14, color=NAVY)
    eu["A3"] = "Monthly rand for that unit. Municipal — common property is the city bill for the complex after owners have paid their own electricity and water. It is not their home's municipal account. Personnel and tax are left off when they are zero."
    eu["A3"].font = Font(italic=True, size=9, color="666666")
    eu.merge_cells("A3:L3")
    eu["A4"] = "Above zero means costs remain higher. Not inside the totals below."
    eu["A4"].font = Font(italic=True, size=9, color="9C0006")
    fml(eu["C4"], "BUDGET!F12", RED)

    def _budget_expr(expr: str) -> str:
        return re.sub(r"\b([A-Z]{1,3})(\d+)\b", lambda m: f"BUDGET!{m.group(1)}{m.group(2)}", expr)

    def _bucket_year(parts: list) -> str:
        parts = [p for p in parts if p]
        if not parts:
            return "0"
        return "+".join(_budget_expr(p) for p in parts)

    income_refs = []
    for it in list(s.get("other") or []) + list(s.get("levy") or []):
        if not it.get("reduces_levy") or abs(float(it.get("yearly") or 0)) < 0.5:
            continue
        if not levy_line_can_reduce(it.get("desc") or ""):
            continue
        n = named_rows.get(it.get("desc") or "")
        if n:
            income_refs.append(f"BUDGET!F{n}")
    eu_cols = [("Municipal — common property", f"BUDGET!F{net_muni}"), ("Expenditure", _bucket_year(levy_buckets["expenditure"])), ("Repairs", _bucket_year(levy_buckets["rm"]))]
    if sum(max(0.0, float(it.get("yearly") or 0)) for it in s.get("personnel") or []) > 0.5:
        eu_cols.append(("Personnel", _bucket_year(levy_buckets["personnel"])))
    if sum(max(0.0, float(it.get("yearly") or 0)) for it in s.get("tax") or []) > 0.5:
        eu_cols.append(("Tax", _bucket_year(levy_buckets["tax"])))
    if state.get("special_in_ordinary") and levy_buckets["special"]:
        eu_cols.append(("10-year projects", _bucket_year(levy_buckets["special"])))
    if levy_buckets["projects"]:
        eu_cols.append(("Special projects", _bucket_year(levy_buckets["projects"])))
    if next_reserve_rows and any(reserve_funded_next(state, it) > 0.5 for key in ("expenditure", "rm", "personnel", "tax") for it in s.get(key) or []):
        eu_cols.append(("Reserve pays", "-(" + "+".join(f"BUDGET!J{n}" for n in next_reserve_rows) + ")"))
    if income_refs:
        eu_cols.append(("Income off", "-(" + "+".join(income_refs) + ")"))
    extra_cols = []
    for name, yearly, split in bills:
        if name == "Levies":
            continue
        src = name_to_budget.get(name)
        extra_cols.append((name, src, split, yearly))
    headers = ["#", "Unit", "Ratio", "PQ"] + [n for n, _ in eu_cols] + [n for n, *_ in extra_cols] + ["Total"]
    for i, h in enumerate(headers, 1):
        cell = eu.cell(6, i, h)
        fill(cell, NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=9)
        cell.alignment = Alignment(wrap_text=True, horizontal="center")
    eu.cell(5, 3, "Whole complex, a year")
    eu.cell(5, 3).font = Font(italic=True, size=8, color="666666")
    for j, (_name, expr) in enumerate(eu_cols):
        fml(eu.cell(5, 5 + j), expr)
    scale = f"IF(BUDGET!F{ord_check}=0,1,BUDGET!F11/BUDGET!F{ord_check})"
    first_u = 7
    for i, u in enumerate(units):
        rr = first_u + i
        eu.cell(rr, 1, i + 1)
        eu.cell(rr, 2, str(u.get("Unit", "")))
        eu.cell(rr, 3, unit_ratio(u)).number_format = "0.000000"
        eu.cell(rr, 4, unit_pq(u)).number_format = "0.000000"
        for j in range(len(eu_cols)):
            letter = get_column_letter(5 + j)
            fml(eu.cell(rr, 5 + j), f"$C{rr}*{letter}$5/12*({scale})")
        levy_letters = [get_column_letter(5 + j) for j in range(len(eu_cols))]
        levy_sum = "+".join(f"{c}{rr}" for c in levy_letters) if levy_letters else "0"
        for j, (name, src, split, yearly) in enumerate(extra_cols):
            col = 5 + len(eu_cols) + j
            if split == "csos":
                fml(eu.cell(rr, col), f"MIN(40,MAX(0,({levy_sum})-500)*0.02)")
            elif split == "equal":
                if src:
                    fml(eu.cell(rr, col), f"{src}/{n_units}")
                else:
                    fml(eu.cell(rr, col), f"{float(yearly or 0)/12}/{n_units}")
            elif split == "reserve":
                if src:
                    fml(eu.cell(rr, col), f"$D{rr}*{src}")
                else:
                    fml(eu.cell(rr, col), f"$D{rr}*{float(yearly or 0)/12}")
            elif src:
                fml(eu.cell(rr, col), f"$C{rr}*{src}")
            else:
                fml(eu.cell(rr, col), f"$C{rr}*{float(yearly or 0)/12}")
        last_col = 4 + len(eu_cols) + len(extra_cols)
        fml(eu.cell(rr, last_col + 1), f"SUM(E{rr}:{get_column_letter(last_col)}{rr})", TOTAL)
    tot = first_u + len(units)
    eu.cell(tot, 2, "TOTAL").font = Font(bold=True)
    eu.cell(tot, 3, f"=SUM(C{first_u}:C{tot-1})").number_format = "0.000000"
    eu.cell(tot, 4, f"=SUM(D{first_u}:D{tot-1})").number_format = "0.000000"
    for col in range(5, 5 + len(eu_cols) + len(extra_cols) + 1):
        letter = get_column_letter(col)
        fml(eu.cell(tot, col), f"SUM({letter}{first_u}:{letter}{tot-1})", TOTAL)
    eu.column_dimensions["A"].width = 5
    eu.column_dimensions["B"].width = 18
    eu.column_dimensions["C"].width = 12
    for col in range(4, 4 + len(eu_cols) + len(extra_cols) + 1):
        eu.column_dimensions[get_column_letter(col)].width = 16
    eu.column_dimensions["D"].width = 24
    eu.row_dimensions[1].height = 64
    eu.row_dimensions[6].height = 30
    brand(eu)
    lock_sheet(eu)

    ymp = wb.create_sheet("10 YMP")
    start_y = plan_start_year(state)
    budget_col_year = financial_year_pair(state)[0]
    ymp["A2"] = "10 YEAR MAINTENANCE PLAN"
    ymp["A2"].font = Font(bold=True, size=12, color=NAVY)
    ymp["C2"] = (state.get("complex_name") or "").upper()
    ymp["C2"].font = Font(bold=True, size=14, color=NAVY)
    ymp["A3"] = "Colours. Yellow with blue numbers: type here. White: do not type. Dark blue with white words: a heading. A red figure in the first year is this year’s project."
    ymp["A3"].font = Font(italic=True, size=9, color="666666")
    ymp.row_dimensions[1].height = 64
    brand(ymp, "A1")
    headers = ["PROJECTS", "First Cycle", "Frequency of Cycles", "Current Estimate"] + [year_heading(state, y) for y in plan_column_years(state)] + ["Notes"]
    sub = ["", "", "", ""] + [f"Year {i+1}" for i in range(10)] + [""]
    for i, h in enumerate(headers, 1):
        c = ymp.cell(4, i, h)
        fill(c, NAVY)
        c.font = Font(bold=True, color="FFFFFF", size=9)
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    for i, h in enumerate(sub, 1):
        c = ymp.cell(5, i, h)
        fill(c, NAVY)
        c.font = Font(bold=True, color="FFFFFF", size=8)
        c.alignment = Alignment(horizontal="center")
    ymp.column_dimensions["A"].width = 62
    ymp.column_dimensions["B"].width = 12
    ymp.column_dimensions["C"].width = 14
    ymp.column_dimensions["D"].width = 16
    ymp.column_dimensions["O"].width = 42
    projects = [p for p in (state.get("ymp") or []) if (p.get("desc") or "").strip()]
    if not projects:
        projects = [{"desc": "", "years": [0] * 10}]
    first_data = 6
    for i, p in enumerate(projects):
        rr = first_data + i
        years = p.get("years") or [0] * 10
        name_cell = ymp.cell(rr, 1)
        inp(name_cell, p.get("desc") or "")
        name_cell.alignment = Alignment(wrap_text=True, vertical="center")
        name_len = len(str(p.get("desc") or ""))
        ymp.row_dimensions[rr].height = 18 * max(1, (name_len // 55) + (1 if name_len > 55 else 0))
        fc = p.get("first_cycle") or ""
        ymp.cell(rr, 2, fc if fc != "" else None)
        fr = p.get("freq") or ""
        ymp.cell(rr, 3, fr if fr != "" else None)
        est = float(p.get("estimate") or 0)
        if est:
            inp(ymp.cell(rr, 4), est, MONEY)
        for y, cal in enumerate(plan_column_years(state)):
            val = plan_amount(years, cal)
            inp(ymp.cell(rr, 5 + y), val, MONEY)
            if val and cal == budget_col_year:
                ymp.cell(rr, 5 + y).font = Font(bold=True, color="9C0006")
        note_cell = ymp.cell(rr, 15, p.get("note") or "")
        note_cell.alignment = Alignment(wrap_text=True, vertical="center")

    res = wb.create_sheet("RESERVE", 1)
    for i, w in enumerate([3, 46, 14, 16, 12, 18, 14, 42], 1):
        res.column_dimensions[get_column_letter(i)].width = w
    res["B2"] = "RESERVE FUND BUDGET"
    res["B2"].font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    res["B3"] = state.get("complex_name") or ""
    res["B3"].font = Font(bold=True, size=12)
    res["B4"] = state.get("fin_year") or ""
    res.row_dimensions[1].height = 64
    brand(res)
    fy_start, fy_end = financial_year_pair(state)
    actual_label = actual_year_label(state)
    budget_label = budget_year_label(state)
    plan_year = budget_plan_year(state)
    budget_year = plan_year
    res.column_dimensions["B"].width = 42
    res.column_dimensions["C"].width = 16
    res.column_dimensions["D"].width = 16
    res.column_dimensions["E"].width = 36
    res.column_dimensions["F"].width = 16
    res.column_dimensions["H"].width = 42
    res.column_dimensions["I"].width = 16
    res.column_dimensions["J"].width = 36

    last_reserve = 0.0
    for it in (s.get("levy") or []):
        if family(it.get("desc") or "") == "reserve":
            last_reserve = abs(float(it.get("actual") or 0))
    res["B5"] = "Reserve increase"
    res["B5"].font = Font(name="Calibri", bold=True, size=14, color=NAVY)
    res["B5"].alignment = Alignment(horizontal="left", vertical="center")
    res_pct = res["C5"]
    res_pct.value = '=IF(C7=0,"",(C8-C7)/C7)'
    res_pct.number_format = "0.0%"
    res_pct.font = Font(name="Calibri", bold=True, size=18, color=NAVY)
    res_pct.alignment = Alignment(horizontal="center", vertical="center")
    res_pct.border = THIN
    res["E5"] = "The reserve on its own. The % follows the rand. Typing here does not change the rand."
    res["E5"].font = Font(name="Calibri", italic=True, size=9, color=NAVY)
    res["E5"].alignment = Alignment(wrap_text=True, vertical="center")
    res.row_dimensions[5].height = 32
    res["B6"] = "MEETING DECISION — Reserve fund"
    res["C6"] = "Yearly"
    res["D6"] = "Monthly"
    for col in range(2, 6):
        cell = res.cell(6, col)
        fill(cell, NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(horizontal="center" if col > 2 else "left", vertical="center")
    res.row_dimensions[6].height = 22
    res["B7"] = "Last year’s contribution"
    res["C7"] = last_reserve
    res["C7"].number_format = MONEY
    res["C7"].font = Font(name="Calibri", size=10)
    res["C7"].border = THIN
    res["C7"].alignment = Alignment(horizontal="right")
    fml(res["D7"], "C7/12")
    res["E7"] = "What owners paid into the reserve in the actual year. Locked. Change it on the Reserve fund tab."
    _reserve_mode = state.get("reserve_mode") or "amount"
    _reserve_is_pct = _reserve_mode in ("pct15", "15pct", "legal", "pct25", "pct")
    if _reserve_is_pct:
        if _reserve_mode == "pct25":
            _reserve_rate = 0.25
        elif _reserve_mode == "pct":
            _reserve_rate = float(state.get("reserve_pct") or 0) / 100.0
        else:
            _reserve_rate = 0.15
        res_pct.value = "=C8"
        res["E5"] = "This is the agreed increase. 10% means last year’s reserve contribution plus 10%. The rand follows it."
    res["B8"] = "Agreed reserve — type the %" if _reserve_is_pct else "Agreed reserve — type the rand"
    if _reserve_is_pct:
        inp(res["C8"], _reserve_rate, "0.0%")
        res["C8"].font = Font(name="Calibri", color=BLUE, size=18)
        fml(res["D8"], "IF(C7=0,0,C7*(1+C8)/12)", "C6EFCE")
        res["E8"] = (
            "Type the agreed increase. 10% means last year’s reserve contribution plus 10%. The monthly column is that new rand."
            if not reserve_inside_levy(state) else
            "Type the agreed increase. 10% means last year’s reserve contribution plus 10%. That rand is inside the one levy. The PQ still shows the two parts."
        )
    else:
        inp(res["C8"], float(reserve_contribution(state) or 0), MONEY)
        fml(res["D8"], "C8/12", "C6EFCE")
        res["E8"] = (
            "The only yellow cell in this block. Type the reserve for the year, in rands. Not a %. It does not change the ordinary levy. The PQ follows this cell."
            if not reserve_inside_levy(state) else
            "The only yellow cell in this block. Type the reserve for the year, in rands. Not a %. This rand is inside the one levy. The PQ still shows the two parts."
        )
    for note_row in (7, 8):
        res.cell(note_row, 5).font = Font(italic=True, size=9, color="1F4E79")
        res.cell(note_row, 5).alignment = Alignment(wrap_text=True, vertical="center")
        res.row_dimensions[note_row].height = 30

    res["C9"] = actual_label
    res["D9"] = budget_label
    for col in (3, 4):
        res.cell(9, col).font = Font(bold=True, size=12, color=NAVY)
        res.cell(9, col).alignment = Alignment(horizontal="center")
    res["B10"] = "Opening reserve balance"
    res["C10"] = float(state.get("reserve_balance") or 0)
    res["C10"].number_format = MONEY
    res["C10"].font = Font(name="Calibri", size=10)
    res["C10"].border = THIN
    res["C10"].alignment = Alignment(horizontal="right")
    res["E10"] = "First day of the actual year. Locked. Not the year-end closing, and not today's balance. Change it on the Reserve fund tab."
    res["B11"] = "Reserve contributions"
    fml(res["C11"], "C7")
    fml(res["D11"], "D8*12")
    res["E11"] = "The actual year follows last year’s contribution above. The budget year is the agreed reserve. Not under Levy Income."
    res["B12"] = "Interest received"
    if interest_rows:
        fml(res["C12"], "+".join(f"BUDGET!D{n}" for n in interest_rows))
        fml(res["D12"], "+".join(f"BUDGET!F{n}" for n in interest_rows))
    else:
        fml(res["C12"], "0")
        fml(res["D12"], "0")
    res["E12"] = "Interest on the reserve account only. A line named Main account is not added. Not interest on arrears. Not inside the opening."
    res["B13"] = "Paid over, more than collected"
    res["C13"] = float(state.get("reserve_paid_over_actual") or 0)
    res["D13"] = float(state.get("reserve_paid_over_budget") or 0)
    for col in (3, 4):
        res.cell(13, col).number_format = MONEY
        res.cell(13, col).font = Font(name="Calibri", size=10)
        res.cell(13, col).border = THIN
        res.cell(13, col).alignment = Alignment(horizontal="right")
    res["E13"] = "Moved into the reserve on top of what owners paid. Not a levy and not interest. It does not change what owners are charged."
    res["E13"].alignment = Alignment(wrap_text=True, vertical="center")
    res.row_dimensions[13].height = 32
    sr = 14
    special_rows = []
    for src_row, src_desc in reserve_from_rows:
        res.cell(sr, 2, src_desc or "Special levy").border = THIN
        fml(res.cell(sr, 3), f"BUDGET!D{src_row}")
        fml(res.cell(sr, 4), f"BUDGET!F{src_row}")
        res.cell(sr, 5, "Special levy for the reserve. On its own line. Not inside the ordinary levy.").font = Font(italic=True, size=9, color="1F4E79")
        special_rows.append(sr)
        sr += 1
    maint_summary = sr
    res.cell(maint_summary, 2, "Maintenance plan")
    close_row = maint_summary + 1
    res.cell(close_row, 2, "Closing reserve balance").font = Font(bold=True)
    in_actual = ["C10", "C11", "C12", "C13"] + [f"C{n}" for n in special_rows]
    in_budget = ["D10", "D11", "D12", "D13"] + [f"D{n}" for n in special_rows]
    fml(res.cell(close_row, 3), "+".join(in_actual) + f"-C{maint_summary}", TOTAL)
    fml(res.cell(close_row, 4), "+".join(in_budget) + f"-D{maint_summary}", TOTAL)
    fml(res["D10"], f"C{close_row}")
    over_row = close_row + 1
    res.cell(over_row, 2, "Overspent. Above zero is the hole.")
    fml(res.cell(over_row, 3), f"MAX(0,-C{close_row})", RED)
    fml(res.cell(over_row, 4), f"MAX(0,-D{close_row})", RED)
    for note_row in (10, 11, 12):
        res.cell(note_row, 5).font = Font(italic=True, size=9, color="1F4E79")
        res.cell(note_row, 5).alignment = Alignment(wrap_text=True, vertical="center")
    res.row_dimensions[10].height = 28
    res.row_dimensions[12].height = 28

    def res_frame(r1, r2, c1=2, c2=6):
        med = Side(style="medium", color="000000")
        thin = Side(style="thin", color="B0B0B0")
        if r2 < r1:
            return
        saved = []
        for mr in list(res.merged_cells.ranges):
            if mr.min_row >= r1 and mr.max_row <= r2 and mr.min_col >= c1 and mr.max_col <= c2:
                saved.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
                res.unmerge_cells(str(mr))
        for rr_ in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                res.cell(rr_, cc).border = Border(
                    left=med if cc == c1 else thin,
                    right=med if cc == c2 else thin,
                    top=med if rr_ == r1 else thin,
                    bottom=med if rr_ == r2 else thin,
                )
        for a, b, c, d in saved:
            res.merge_cells(start_row=a, start_column=b, end_row=c, end_column=d)

    def res_bar(row, title, note=""):
        for cc in range(2, 7):
            cell = res.cell(row, cc)
            fill(cell, NAVY)
            cell.font = Font(bold=True, size=12, color="FFFFFF")
            cell.alignment = Alignment(vertical="center")
        res.cell(row, 2, title)
        if note:
            res.cell(row, 5, note).font = Font(italic=True, size=9, color="FFFFFF")
            res.cell(row, 5).alignment = Alignment(vertical="center", wrap_text=True)
        res.row_dimensions[row].height = 22

    res_frame(5, 5, 2, 5)
    res_frame(6, 8, 2, 5)
    res_frame(9, over_row, 2, 5)

    plan_title = over_row + 2
    res_bar(plan_title, actual_label)
    hdr_row = plan_title + 1
    for col, lab in enumerate(["Description", "Budgeted", "Spent", "Notes / Comments", "Over / under"], 2):
        c = res.cell(hdr_row, col, lab)
        fill(c, NAVY)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
        c.border = THIN
    res.row_dimensions[hdr_row].height = 22

    by_plan = {}
    for p in projects:
        desc = str(p.get("desc") or "").strip()
        if desc:
            by_plan[norm(desc)] = p
    prior_idx = budget_year - 1 - start_y
    budget_idx = budget_year - start_y

    def _year_amt(item_desc: str, idx: int) -> float:
        p = by_plan.get(norm(item_desc)) or {}
        years = list(p.get("years") or [])
        if 0 <= idx < len(years):
            return float(years[idx] or 0)
        return 0.0

    left_rows = []
    budget_rows = []
    sheet_end = hdr_row
    if not state.get("special_in_ordinary"):
        jobs = []
        seen = set()
        for it in (s.get("special") or []):
            desc = str(it.get("desc") or "").strip()
            if not desc or re.fullmatch(r"special project \d+|maintenance project \d+", norm(desc)):
                continue
            jobs.append(it)
            seen.add(norm(desc))
        for p in projects:
            desc = str(p.get("desc") or "").strip()
            if not desc or norm(desc) in seen or _plan_header_word(desc):
                continue
            if re.search(r"\b(total|subtotal|sub-total|grand total)\b", desc, re.I):
                continue
            jobs.append({"desc": desc, "actual": 0.0, "this_budget": 0.0, "yearly": 0.0, "note": p.get("note") or ""})
        prepared = []
        for it in jobs:
            desc = it.get("desc") or ""
            spent = abs(float(it.get("actual") or 0))
            on_plan = norm(desc) in by_plan
            if on_plan:
                plan_years = (by_plan.get(norm(desc)) or {}).get("years") or []
                budgeted = plan_amount(plan_years, fy_start - 1)
                nxt = plan_amount(plan_years, fy_start)
            else:
                budgeted = abs(float(it.get("actual_budget") or it.get("this_budget") or 0))
                nxt = abs(float(it.get("yearly") or 0))
            note = clean_note(it.get("note"))
            prepared.append((desc, budgeted, spent, nxt, note))
        left_at = hdr_row + 1
        for desc, budgeted, spent, nxt, note in prepared:
            if spent < 0.5 and budgeted < 0.5:
                continue
            res.cell(left_at, 2, desc)
            inp(res.cell(left_at, 3), budgeted, MONEY)
            inp(res.cell(left_at, 4), spent, MONEY)
            gap = spent - budgeted
            if spent < 0.5 and budgeted > 0.5:
                words = "Nothing typed as spent. The closing does not take this budget off. Type Spent if the reserve paid it."
            elif gap > 0.5:
                words = "Overspent. More was spent than was budgeted."
            elif gap < -0.5:
                words = "Under budget. Not all of the budget was spent."
            else:
                words = "In line with the budget."
            shown = words if (not note or str(note).startswith("2026 is this year")) else note
            res.cell(left_at, 5, shown).font = Font(italic=True, size=9, color="1F4E79")
            res.cell(left_at, 5).alignment = Alignment(wrap_text=True, vertical="center")
            fml(res.cell(left_at, 6), f"D{left_at}-C{left_at}", RED if gap > 0.5 else None)
            res.row_dimensions[left_at].height = 30
            left_rows.append(left_at)
            left_at += 1
        if paid_row:
            res.cell(left_at, 2, "Municipal paid from the reserve")
            fml(res.cell(left_at, 4), f"N(BUDGET!D{paid_row})")
            res.cell(left_at, 5, "Already paid from the reserve. Comes off the actual year. Not in the new levy.").font = Font(italic=True, size=9, color="1F4E79")
            res.cell(left_at, 5).alignment = Alignment(wrap_text=True, vertical="center")
            left_rows.append(left_at)
            left_at += 1
        for paid_row_n in reserve_already_rows:
            res.cell(left_at, 2, ws.cell(paid_row_n, 2).value or "Paid from the reserve")
            fml(res.cell(left_at, 4), f"N(BUDGET!J{paid_row_n})")
            res.cell(left_at, 5, "Paid this year from the reserve. Not in next year’s budget. Does not change the new levy.").font = Font(italic=True, size=9, color="1F4E79")
            res.cell(left_at, 5).alignment = Alignment(wrap_text=True, vertical="center")
            res.row_dimensions[left_at].height = 30
            left_rows.append(left_at)
            left_at += 1
        actual_end = left_at - 1 if left_rows else hdr_row
        res_frame(plan_title, actual_end)

        budget_title = actual_end + 2
        res_bar(budget_title, budget_label, "Yellow amounts. The meeting can change them.")
        bud_hdr = budget_title + 1
        for col in range(2, 7):
            c = res.cell(bud_hdr, col)
            fill(c, NAVY)
            c.font = Font(bold=True, color="FFFFFF", size=10)
            c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
        res.cell(bud_hdr, 2, "Description")
        res.cell(bud_hdr, 3, "Budgeted")
        res.cell(bud_hdr, 5, "Notes / Comments")
        res.row_dimensions[bud_hdr].height = 22
        bud_at = bud_hdr + 1
        for desc, budgeted, spent, nxt, note in prepared:
            if nxt < 0.5 and spent < 0.5 and budgeted < 0.5:
                continue
            res.cell(bud_at, 2, desc)
            inp(res.cell(bud_at, 3), nxt, MONEY)
            shown = "" if str(note).startswith("2026 is this year") else note
            res.cell(bud_at, 5, shown).font = Font(italic=True, size=9, color="1F4E79")
            res.cell(bud_at, 5).alignment = Alignment(wrap_text=True, vertical="center")
            res.row_dimensions[bud_at].height = 22
            budget_rows.append(bud_at)
            bud_at += 1
        funded_now = sum(reserve_funded_next(state, it) for key in ("expenditure", "rm", "personnel", "tax") for it in (s.get(key) or []))
        if next_reserve_rows and funded_now > 0.5:
            res.cell(bud_at, 2, "Funded by reserve, typed on the budget")
            fml(res.cell(bud_at, 3), "+".join(f"N(BUDGET!J{n})" for n in next_reserve_rows))
            res.cell(bud_at, 5, "A rand typed in Funded by reserve on the budget sheet. It lowers the levy and this reserve.").font = Font(italic=True, size=9, color="1F4E79")
            res.cell(bud_at, 5).alignment = Alignment(wrap_text=True, vertical="center")
            budget_rows.append(bud_at)
            bud_at += 1
        budget_end = bud_at - 1 if bud_at > bud_hdr + 1 else bud_hdr
        res_frame(budget_title, budget_end)
        sheet_end = budget_end
        funded_tail = ""
        if next_reserve_rows and funded_now <= 0.5:
            funded_tail = "+(" + "+".join(f"N(BUDGET!J{n})" for n in next_reserve_rows) + ")"
    else:
        rr = hdr_row + 1
        res.cell(rr, 2, "The maintenance plan is paid from the ordinary levy, so it is not listed here.").font = Font(italic=True, size=9, color="9C0006")
        res_frame(plan_title, rr)
        sheet_end = rr
        funded_tail = ""
    if left_rows:
        fml(res.cell(maint_summary, 3), "+".join(f"D{n}" for n in left_rows))
    else:
        fml(res.cell(maint_summary, 3), "0")
    if budget_rows or funded_tail:
        bits = "+".join(f"C{n}" for n in budget_rows) if budget_rows else "0"
        fml(res.cell(maint_summary, 4), bits + funded_tail)
    else:
        fml(res.cell(maint_summary, 4), "0")
    res.cell(maint_summary, 5, "Actual year, in the list below, is what was spent. The budget year under that is yellow. The meeting can change it. The closing subtracts those amounts.").font = Font(italic=True, size=9, color="1F4E79")
    res.cell(maint_summary, 5).alignment = Alignment(wrap_text=True, vertical="center")
    res.row_dimensions[maint_summary].height = 32
    for col in range(7, 12):
        res.column_dimensions[get_column_letter(col)].hidden = True
    res.page_setup.orientation = "portrait"
    res.page_setup.paperSize = res.PAPERSIZE_A4
    res.page_setup.fitToWidth = 1
    res.page_setup.fitToHeight = 0
    res.page_setup.horizontalCentered = True
    res.sheet_properties.pageSetUpPr.fitToPage = True
    res.page_margins.left = 0.45
    res.page_margins.right = 0.4
    res.page_margins.top = 0.5
    res.page_margins.bottom = 0.4
    res.print_area = f"A1:F{sheet_end}"
    res.sheet_view.zoomScale = 110

    lock_sheet(res)

    write_agm_pack(wb, state, brand)

    # Hidden round-trip sheet so Restore uploads the same numbers we downloaded.
    pack = wb.create_sheet("_DOMUS")
    pack.sheet_state = "hidden"
    pack["A1"] = "DOMUS_STATE_V1"
    payload = {
        "complex_name": state.get("complex_name") or "",
        "fin_year": state.get("fin_year") or "",
        "sections": state.get("sections") or {},
        "pq": state.get("pq"),
        "ymp": state.get("ymp") or [],
        "plan_base": PLAN_BASE,
        "has_master_hoa": bool(state.get("has_master_hoa")),
        "insurance_mode": state.get("insurance_mode") or "levy",
        "insurance_bill_yearly": float(state.get("insurance_bill_yearly") or 0),
        "auto_csos": bool(state.get("auto_csos", True)),
        "reserve_mode": state.get("reserve_mode") or "amount",
        "reserve_pct": float(state.get("reserve_pct") or 0),
        "reserve_amount": float(state.get("reserve_amount") or 0),
        "reserve_balance": float(state.get("reserve_balance") or 0),
        "reserve_paid_over_actual": float(state.get("reserve_paid_over_actual") or 0),
        "reserve_paid_over_budget": float(state.get("reserve_paid_over_budget") or 0),
        "scheme_type": state.get("scheme_type") or "bc",
        "special_in_ordinary": bool(state.get("special_in_ordinary")),
        "reserve_bill": state.get("reserve_bill") or "pq",
        "current_monthly_levy": float(state.get("current_monthly_levy") or 0),
        "levy_approved_pct": float(state.get("levy_approved_pct") or 0),
        "levy_approved_amount": float(state.get("levy_approved_amount") or 0),
        "levy_approve_mode": state.get("levy_approve_mode") or "costs",
        "actual_months": int(state.get("actual_months") or 12),
        "tax_auto": bool(state.get("tax_auto", True)),
        "deck_copy": state.get("deck_copy") or {},
        "facilities": state.get("facilities") or {},
        "muni_paid_by_reserve": municipal_paid_by_reserve(state),
        "show_pct": bool(state.get("show_pct")),
        "show_levy_pct": bool(state.get("show_levy_pct")),
        "show_gl_col": bool(state.get("show_gl_col", True)),
        "show_monthly": bool(state.get("show_monthly", True)),
        "show_notes": bool(state.get("show_notes", True)),
        "show_agm_pct": bool(state.get("show_agm_pct", True)),
        "excel_hide": {k: bool(state.get("excel_hide_" + k)) for k in EXCEL_SECTION_KEYS},
    }
    blob = json.dumps(payload, ensure_ascii=False)
    # Excel cell cap is 32767; split across rows if needed.
    chunk = 30000
    pack["A2"] = "CHUNKS"
    pack["B2"] = (len(blob) + chunk - 1) // chunk
    for i in range(0, len(blob), chunk):
        pack.cell(3 + i // chunk, 1, blob[i : i + chunk])

    lock_sheet(ws)
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return stamp_calculated_values(_fix_logo_links(bio))


RESTORE_BARS = [
    ("recovery income", "recoveries_other"),
    ("claims", "recoveries_other"),
    ("other income", "other"),
    ("recoveries on hoa", "hoa_income"),
    ("hoa / estate recovered", "hoa_income"),
    ("hoa / estate paid", "hoa_expense"),
    ("equal charges", "fixed"),
    ("recoveries on utilities", "municipal"),
    ("other recoveries", "recoveries_other"),
    ("municipal", "municipal"),
    ("expenditure", "expenditure"),
    ("repair", "rm"),
    ("personnel", "personnel"),
    ("income tax", "tax"),
    ("special projects", "projects"),
    ("special", "special"),
    ("fixed monthly", "fixed"),
    ("levy income", "levy"),
    ("income", "levy"),
]


def _cell_amount(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return None


def _apply_budget_sheet(wb, data: dict, wb_values=None) -> None:
    """Trustees edit the sheet in the meeting. Those cells win when the file comes back."""
    if "BUDGET" not in getattr(wb, "sheetnames", []):
        return
    ws = wb["BUDGET"]
    ws_values = wb_values["BUDGET"] if wb_values is not None and "BUDGET" in getattr(wb_values, "sheetnames", []) else None
    sections = data.setdefault("sections", {})
    current = None
    for r in range(1, int(ws.max_row or 1) + 1):
        desc = str(ws.cell(r, 2).value or "").strip()
        if not desc:
            continue
        low = desc.lower()
        if low in ("description", "gl code"):
            continue
        if low.startswith((
            "meeting decision", "what the costs", "approved", "gap", "total",
            "colours", "colors", "ordinary levy", "last year", "reserve approved",
            "type the", "what the complex pays", "why the complex", "still to carry",
            "if this is zero", "already paid", "paid by the reserve", "cost shortfall",
            "levy increase", "required annual", "required increase", "agreed increase",
            "total annual levy", "above zero",
        )) or any(x in low for x in (
            "shortfall", "under-recovery", "under recovery", "do not add it again",
            "already inside the actual", "already inside the new levy",
            "complex still pays",
        )):
            continue
        d_val = ws.cell(r, 4).value
        f_val = ws.cell(r, 6).value
        if ws_values is not None:
            if _cell_amount(d_val) is None:
                d_val = ws_values.cell(r, 4).value
            if _cell_amount(f_val) is None:
                f_val = ws_values.cell(r, 6).value
        note_now = ws.cell(r, 8).value
        if isinstance(note_now, str) and note_now.strip().lower().startswith("part of the line above"):
            if " — " in desc and current:
                parent_name, part = desc.split(" — ", 1)
                parent = next((it for it in sections.get(current) or [] if norm(it.get("desc") or "") == norm(parent_name)), None)
                if parent:
                    for sub in parent.get("subs") or []:
                        if norm(str(sub.get("desc") or "")) == norm(part.strip()):
                            if isinstance(d_val, (int, float)):
                                sub["actual"] = abs(float(d_val))
                            if isinstance(f_val, (int, float)):
                                sub["yearly"] = abs(float(f_val))
            continue
        mapped = next((k for title, k in RESTORE_BARS if title in low and "total" not in low and "check" not in low), None)
        if mapped and d_val is None and f_val is None:
            current = mapped
            continue
        if current is None:
            continue
        items = sections.setdefault(current, [])
        found = next((it for it in items if norm(it.get("desc") or "") == norm(desc)), None)
        if found is None:
            for sec_items in sections.values():
                if not isinstance(sec_items, list):
                    continue
                found = next((it for it in sec_items if norm(it.get("desc") or "") == norm(desc)), None)
                if found is not None:
                    break
        if found is None:
            found = row(desc, "")
            items.append(found)
        if isinstance(d_val, (int, float)):
            found["actual"] = abs(float(d_val))
            if current in ("expenditure", "rm", "personnel", "tax"):
                rec_l = _cell_amount(ws.cell(r, 12).value)
                if rec_l:
                    found["actual"] = abs(float(d_val)) + abs(rec_l)
        pct_v = ws.cell(r, 5).value
        year_v = f_val
        fam = family(desc)
        note = ws.cell(r, 8).value
        if isinstance(note, str) and note.strip():
            found["note"] = note.strip()
        got = ws.cell(r, 9).value
        if current == "other":
            if isinstance(got, str):
                found["reduces_levy"] = got.strip().lower() in ("yes", "y", "true", "1")
            elif isinstance(got, (int, float)) and not isinstance(got, bool):
                found["reduces_levy"] = float(got) >= 0.5
        elif current == "recoveries_other" and isinstance(got, str) and got.strip():
            found["claim_against"] = got.strip()
        elif current == "levy":
            if isinstance(got, str):
                found["reduces_levy"] = got.strip().lower() in ("yes", "y", "true", "1")
            goes = ws.cell(r, 10).value
            if isinstance(goes, str) and goes.strip() and "stay" not in goes.lower() and "invoice" not in goes.lower():
                found["goes_to"] = goes.strip()
        elif isinstance(got, (int, float)) and not isinstance(got, bool):
            found["owner_recovery"] = abs(float(got))
        gl_v = ws.cell(r, 3).value
        if gl_v is not None and str(gl_v).strip() and str(gl_v).strip().lower() not in ("none", "nan"):
            found["gl"] = str(gl_v).strip()
        if current in ("expenditure", "rm", "personnel", "municipal"):
            sections.setdefault("_order", {}).setdefault(current, []).append(id(found))
        mark = ws.cell(r, 10).value
        if current in ("expenditure", "rm", "personnel", "tax"):
            if isinstance(mark, str):
                found["reserve_pays"] = mark.strip().lower() in ("yes", "y", "true", "1")
                if found["reserve_pays"]:
                    found["reserve_funded"] = float(found.get("yearly") or 0)
            elif isinstance(mark, (int, float)) and not isinstance(mark, bool):
                found["reserve_funded"] = abs(float(mark))
                found["reserve_pays"] = found["reserve_funded"] > 0.5
        if fam == "ordinary":
            continue
        if fam == "reserve" and isinstance(year_v, (int, float)):
            found["yearly"] = abs(float(year_v))
            data["reserve_mode"] = "amount"
            data["reserve_amount"] = found["yearly"]
            a = float(found.get("actual") or 0)
            found["pct"] = 0.0 if a < 0.5 else (found["yearly"] / a) * 100 - 100
            continue
        if fam in ("csos_inc", "csos_exp") and isinstance(year_v, (int, float)):
            found["yearly"] = abs(float(year_v))
            data["auto_csos"] = False
            a = float(found.get("actual") or 0)
            found["pct"] = 0.0 if a < 0.5 else (found["yearly"] / a) * 100 - 100
            continue
        if isinstance(year_v, (int, float)):
            found["yearly"] = abs(float(year_v))
            a = float(found.get("actual") or 0)
            if a > 0.5:
                found["pct"] = (found["yearly"] / a) * 100 - 100
        elif isinstance(pct_v, (int, float)):
            p = float(pct_v)
            found["pct"] = p * 100 if abs(p) <= 2 else p
            a = float(found.get("actual") or 0)
            found["yearly"] = a * (1 + float(found["pct"]) / 100.0)
    order = sections.pop("_order", None) or {}
    for sec, ids in order.items():
        items = sections.get(sec) or []
        by_id = {id(it): it for it in items}
        seen = set()
        ordered = []
        for i in ids:
            if i in by_id and i not in seen:
                seen.add(i)
                ordered.append(by_id[i])
        sections[sec] = ordered + [it for it in items if id(it) not in seen]
    for sec, items in list(sections.items()):
        if not isinstance(items, list):
            continue
        if sec == "projects":
            sections[sec] = [it for it in items if isinstance(it, dict)]
            continue
        seen = {}
        cleaned = []
        for it in items:
            key = norm(it.get("desc") or "")
            if not key:
                continue
            if key in seen:
                prev = cleaned[seen[key]]
                if float(it.get("yearly") or 0) or float(it.get("actual") or 0):
                    cleaned[seen[key]] = it
                    it["note"] = it.get("note") or prev.get("note") or ""
                continue
            seen[key] = len(cleaned)
            cleaned.append(it)
        sections[sec] = cleaned


def _put_budget_year_amount(data: dict, desc: str, amount: float) -> None:
    """A yellow budget-year rand on the reserve sheet wins, and is written onto the plan."""
    year = budget_plan_year(data)
    idx = year - PLAN_BASE
    items = data.setdefault("sections", {}).setdefault("special", [])
    hit = next((it for it in items if norm(it.get("desc") or "") == norm(desc)), None)
    if hit is None:
        hit = row(desc, "")
        items.append(hit)
    if year <= NOW_YEAR:
        hit["this_budget"] = amount
    else:
        hit["yearly"] = amount
    if not 0 <= idx < PLAN_SLOTS:
        return
    plans = data.setdefault("ymp", [])
    plan = next((p for p in plans if norm(p.get("desc") or "") == norm(desc)), None)
    if plan is None:
        years = [0.0] * PLAN_SLOTS
        years[idx] = amount
        plans.append({
            "desc": desc, "years": years, "first_cycle": "", "freq": "",
            "estimate": 0.0, "note": "",
        })
    else:
        years = (list(plan.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
        years[idx] = amount
        plan["years"] = years


def _read_reserve_jobs(res, data: dict) -> None:
    """Yellow Budgeted, Spent, and the budget-year amounts win when the file comes back."""
    max_r = int(res.max_row or 1)
    actual_header = None
    stacked_header = None
    side_header = None
    for r in range(1, max_r + 1):
        c = str(res.cell(r, 3).value or "").strip().lower()
        d = str(res.cell(r, 4).value or "").strip().lower()
        e = str(res.cell(r, 5).value or "").strip().lower()
        h = str(res.cell(r, 8).value or "").strip().lower()
        i = str(res.cell(r, 9).value or "").strip().lower()
        if c == "budgeted" and d == "spent" and actual_header is None:
            actual_header = r
            if h == "description" and i == "budgeted":
                side_header = r
            continue
        if actual_header and stacked_header is None and c == "budgeted" and d != "spent" and (
            d.startswith("note") or e.startswith("note")
        ):
            stacked_header = r
            break
    if not actual_header and not stacked_header:
        return
    items = data.setdefault("sections", {}).setdefault("special", [])

    def _hit(desc: str):
        found = next((it for it in items if norm(it.get("desc") or "") == norm(desc)), None)
        if found is None:
            found = row(desc, "")
            items.append(found)
        return found

    def _skip(desc: str) -> bool:
        low = desc.lower()
        if low.startswith((
            "total", "over /", "overspent", "colours", "colors",
            "municipal paid", "funded by", "actual year", "the maintenance",
            "the contribution",
        )):
            return True
        if re.match(r"20\d{2}\s+budget", low):
            return True
        return False

    if actual_header:
        blank = 0
        for r in range(actual_header + 1, max_r + 1):
            if stacked_header and r >= stacked_header:
                break
            desc = str(res.cell(r, 2).value or "").strip()
            if not desc:
                blank += 1
                if blank >= 2:
                    break
                continue
            blank = 0
            if _skip(desc):
                if re.match(r"20\d{2}\s+budget", desc.lower()):
                    break
                continue
            bud = res.cell(r, 3).value
            spent = res.cell(r, 4).value
            if not isinstance(bud, (int, float)) and not isinstance(spent, (int, float)):
                continue
            hit = _hit(desc)
            if isinstance(spent, (int, float)):
                hit["actual"] = abs(float(spent))
            if isinstance(bud, (int, float)):
                hit["actual_budget"] = abs(float(bud))
    if side_header:
        blank = 0
        for r in range(side_header + 1, max_r + 1):
            desc = str(res.cell(r, 8).value or "").strip()
            if not desc:
                blank += 1
                if blank >= 2:
                    break
                continue
            blank = 0
            if _skip(desc):
                continue
            amt = res.cell(r, 9).value
            if isinstance(amt, (int, float)):
                _put_budget_year_amount(data, desc, abs(float(amt)))
    if stacked_header:
        title = str(res.cell(stacked_header - 1, 2).value or "").strip()
        start_fy, end_fy = financial_year_pair(data)
        old_block = bool(re.fullmatch(rf"{start_fy}\s+budget", title.lower()))
        blank = 0
        for r in range(stacked_header + 1, max_r + 1):
            desc = str(res.cell(r, 2).value or "").strip()
            if not desc:
                blank += 1
                if blank >= 2:
                    break
                continue
            blank = 0
            if _skip(desc):
                continue
            amt = res.cell(r, 3).value
            if not isinstance(amt, (int, float)):
                continue
            amount = abs(float(amt))
            if old_block:
                hit = _hit(desc)
                hit["actual_budget"] = amount
                if start_fy == NOW_YEAR:
                    hit["this_budget"] = amount
                continue
            _put_budget_year_amount(data, desc, amount)


def _read_meeting_from_sheet(wb, data: dict) -> None:
    """A % or rand typed in the meeting wins over the saved choice."""
    if "BUDGET" not in getattr(wb, "sheetnames", []):
        return
    ws = wb["BUDGET"]
    pct_v = None
    rand_v = None
    for r in range(1, int(ws.max_row or 1) + 1):
        label = str(ws.cell(r, 2).value or "")
        if label.startswith("Agreed increase"):
            year_v = ws.cell(r, 6).value
            fmt = str(ws.cell(r, 6).number_format or "")
            if isinstance(year_v, (int, float)):
                if "%" in label or "%" in fmt:
                    pct = float(year_v)
                    if abs(pct) <= 2:
                        pct *= 100.0
                    data["levy_approve_mode"] = "pct"
                    data["levy_approved_pct"] = pct
                else:
                    actual = 0.0
                    for it in (data.get("sections") or {}).get("levy") or []:
                        if family(it.get("desc") or "") == "ordinary":
                            actual = float(it.get("actual") or 0)
                            break
                    seeded = actual * float(data.get("levy_approved_pct") or 0) / 100.0
                    if data.get("levy_approve_mode") == "pct" and abs(float(year_v) - seeded) < 2:
                        pass
                    else:
                        data["levy_approve_mode"] = "amount"
                        data["levy_approved_amount"] = actual + float(year_v) if actual > 0.5 else float(year_v)
            continue
        if label.startswith("Approved") and "%" in label:
            got = ws.cell(r, 5).value
            if isinstance(got, (int, float)):
                pct = float(got)
                if abs(pct) <= 1:
                    pct *= 100.0
                data["levy_approve_mode"] = "pct"
                data["levy_approved_pct"] = pct
            continue
        if label.strip().lower() in ("levy increase", "ordinary levy increase"):
            data["show_levy_pct"] = True
            continue
        if label.startswith("Agreed reserve"):
            year_v = None
            for col in (3, 6, 4):
                got = ws.cell(r, col).value
                if isinstance(got, (int, float)):
                    year_v = got
                    break
            if isinstance(year_v, (int, float)):
                data["reserve_mode"] = "amount"
                data["reserve_amount"] = float(year_v)
            continue
    if "RESERVE" in wb.sheetnames:
        res = wb["RESERVE"]
        for r in range(1, 30):
            label = str(res.cell(r, 2).value or "")
            if label.startswith("Last year"):
                got = res.cell(r, 3).value
                if isinstance(got, (int, float)):
                    for it in (data.get("sections") or {}).get("levy") or []:
                        if family(it.get("desc") or "") == "reserve":
                            it["actual"] = abs(float(got))
            if label.startswith("Agreed reserve"):
                got = res.cell(r, 3).value
                fmt = str(res.cell(r, 3).number_format or "")
                if isinstance(got, (int, float)) and ("%" in label or "%" in fmt):
                    pct = float(got)
                    if abs(pct) <= 2:
                        pct *= 100.0
                    data["reserve_mode"] = "pct"
                    data["reserve_pct"] = pct
                elif isinstance(got, (int, float)):
                    data["reserve_mode"] = "amount"
                    data["reserve_amount"] = abs(float(got))
            if label.startswith("Paid over"):
                got_c = res.cell(r, 3).value
                got_d = res.cell(r, 4).value
                if isinstance(got_c, (int, float)):
                    data["reserve_paid_over_actual"] = abs(float(got_c))
                if isinstance(got_d, (int, float)):
                    data["reserve_paid_over_budget"] = abs(float(got_d))
            if label.startswith("Opening reserve"):
                for col in (3, 4):
                    got = res.cell(r, col).value
                    if isinstance(got, (int, float)):
                        data["reserve_balance"] = abs(float(got))
                        break
            if label.startswith("Reserve contribution"):
                d_val = res.cell(r, 4).value
                if isinstance(d_val, (int, float)):
                    for it in (data.get("sections") or {}).get("levy") or []:
                        if family(it.get("desc") or "") == "reserve":
                            it["actual"] = abs(float(d_val))
                f_val = res.cell(r, 6).value
                if isinstance(f_val, (int, float)):
                    data["reserve_mode"] = "amount"
                    data["reserve_amount"] = abs(float(f_val))
        _read_reserve_jobs(res, data)


def _restore_from_domus_sheet(wb) -> dict | None:
    if "_DOMUS" not in wb.sheetnames:
        return None
    ws = wb["_DOMUS"]
    if str(ws["A1"].value or "") != "DOMUS_STATE_V1":
        return None
    parts = []
    for r in range(3, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v:
            parts.append(str(v))
    if not parts:
        return None
    data = json.loads("".join(parts))
    secs = data.get("sections") or {}
    # Keep default keys so missing sections don't crash the editors.
    base = default_sections()
    for k in base:
        if k in secs and isinstance(secs[k], list) and secs[k]:
            base[k] = secs[k]
        elif k in secs and isinstance(secs[k], list):
            base[k] = secs[k]
    data["sections"] = base
    return data


def restore_from_app_excel(uploaded) -> dict:
    """Reload a file this app previously downloaded so work is not lost."""
    raw = uploaded.read() if hasattr(uploaded, "read") else uploaded
    bio = BytesIO(raw)
    try:
        wb = load_workbook(bio, data_only=False, read_only=False)
        try:
            wb_values = load_workbook(BytesIO(raw), data_only=True, read_only=False)
        except Exception:
            wb_values = None
        packed = _restore_from_domus_sheet(wb)
        if packed:
            _apply_budget_sheet(wb, packed, wb_values)
            _read_meeting_from_sheet(wb, packed)
            if "10 YMP" in wb.sheetnames:
                rows = [list(row) for row in wb["10 YMP"].iter_rows(values_only=True)]
                projects = parse_ymp_sheet(pd.DataFrame(rows), PLAN_BASE) if rows else []
                if projects:
                    packed["ymp"] = projects
                    packed["plan_base"] = PLAN_BASE
            if "RESERVE" in wb.sheetnames:
                _read_reserve_jobs(wb["RESERVE"], packed)
            try:
                recs, _msg = parse_pq_upload(BytesIO(raw))
                if recs:
                    packed["pq"] = recs
            except Exception:
                pass
            return packed
    except Exception:
        packed = None
    bio = BytesIO(raw)
    xl = pd.ExcelFile(bio)
    names = {n.lower(): n for n in xl.sheet_names}
    out = {
        "sections": {k: [] for k in default_sections()},
        "complex_name": "",
        "fin_year": "",
        "pq": None,
        "ymp": [{"desc": "", "years": [0.0] * 10}],
    }
    if "budget" in names:
        df = pd.read_excel(xl, sheet_name=names["budget"], header=None)
        for r in range(min(8, len(df))):
            for c in range(min(8, df.shape[1])):
                v = str(df.iat[r, c] or "").strip().lower()
                if v.startswith("complex") and c + 1 < df.shape[1]:
                    out["complex_name"] = str(df.iat[r, c + 1] or "").strip()
                if v.startswith("year") and c + 1 < df.shape[1]:
                    out["fin_year"] = str(df.iat[r, c + 1] or "").strip()
            b = str(df.iat[r, 1] if df.shape[1] > 1 else "").strip()
            if r == 1 and b and not out["complex_name"]:
                out["complex_name"] = b
            if r == 2 and re.search(r"20\d{2}", b) and not out["fin_year"]:
                out["fin_year"] = b
        current = None
        i_act, i_pct, i_year, i_note = 2, 3, 4, 6
        for r in range(len(df)):
            desc = str(df.iat[r, 1] if df.shape[1] > 1 else "").strip()
            if not desc or desc.lower() in ("nan", "none"):
                continue
            low = desc.lower()
            if low == "description":
                headers = [str(df.iat[r, c] or "").strip().lower() for c in range(df.shape[1])]
                if any("gl" in h for h in headers):
                    i_act, i_pct, i_year, i_note = 3, 4, 5, 7
                else:
                    i_act, i_pct, i_year, i_note = 2, 3, 4, 6
                continue
            mapped = next((k for title, k in RESTORE_BARS if title in low and "total" not in low and "check" not in low), None)
            if mapped:
                current = mapped
                continue
            if current is None:
                continue
            if low.startswith((
                "meeting decision", "what the costs", "approved %", "approved budget",
                "approved monthly", "or type the rand", "gap",
            )):
                continue
            if re.match(r"^(description|total |net |ordinary levy|current reserve|this year’s|projected)", desc, re.I):
                continue
            act_v = df.iat[r, i_act] if df.shape[1] > i_act else None
            pct_v = df.iat[r, i_pct] if df.shape[1] > i_pct else None
            year_v = df.iat[r, i_year] if df.shape[1] > i_year else None
            actual = abs(num(act_v) or 0.0)
            pct_raw = num(pct_v)
            if pct_raw is None:
                pct_raw = 0.0
            pct = pct_raw * 100 if abs(pct_raw) <= 2 else pct_raw
            yearly = num(year_v)
            if yearly is None:
                yearly = actual * (1 + pct / 100)
            else:
                yearly = abs(yearly)
            note = str(df.iat[r, i_note] if df.shape[1] > i_note else "") or ""
            dest = current
            if dest == "municipal" and is_muni_recovery(desc):
                dest = "recoveries_other"
            item = row(desc, "" if note in ("nan", "None") else note)
            item["actual"] = actual
            item["pct"] = pct
            item["yearly"] = yearly if yearly else actual * (1 + pct / 100)
            item["is_recovery"] = dest == "municipal" and (
                "recover" in norm(desc) or desc.lower().startswith("less:")
            )
            out["sections"][dest].append(item)
    pq_name = names.get("pq")
    if pq_name:
        pq = pd.read_excel(xl, sheet_name=pq_name, header=None)
        header = None
        for i in range(min(12, len(pq))):
            vals = [str(v).strip().lower() for v in pq.iloc[i].tolist()]
            if "unit" in vals and any(v == "pq" for v in vals):
                header = i
                break
        if header is not None:
            cols = [str(c).strip() for c in pq.iloc[header].tolist()]
            unit_i = next((i for i, c in enumerate(cols) if c.lower() == "unit"), 1)
            pq_i = next((i for i, c in enumerate(cols) if c.lower() == "pq"), 2)
            recs = []
            for r in range(header + 1, len(pq)):
                unit = str(pq.iat[r, unit_i] or "").strip()
                if not unit or unit.lower() in ("nan", "total"):
                    continue
                recs.append({"Unit": unit, "PQ": float(num(pq.iat[r, pq_i]) or 0)})
            if recs:
                out["pq"] = recs
    ymp_name = next((n for k, n in names.items() if "ymp" in k or "10" in k or "maintenance" in k), None)
    if ymp_name:
        ymp = pd.read_excel(xl, sheet_name=ymp_name, header=None)
        projects = parse_ymp_sheet(ymp, PLAN_BASE)
        if projects:
            out["ymp"] = projects
    return out


def apply_falcon_view_notes(state: dict) -> None:
    """Correct Falcon View comments that no longer match the figures. Other complexes are left alone."""
    if "falcon" not in (state.get("complex_name") or "").lower():
        return
    notes = {
        "levies received": "Ordinary levy for the year, worked out from the costs. The 27.42% is the change from last year’s R1,259,000. It was not typed in as an increase.",
        "reserve fund contribution": (
            f"{money(reserve_contribution(state))} this year. "
            + (
                "Equal to 100% of this year’s repairs and maintenance. "
                if state.get("reserve_mode") == "rm100"
                else "Collected for the reserve. "
            )
            + "Interest is on its own line and is added to the reserve. It is not already inside the opening."
        ),
        "csos levy recovered": "R18,763.91. Owners pay this on its own column. It is not part of the ordinary levy. The expense is the same amount.",
        "csos levy": "R18,763.91, the same as CSOS income. Left out of the ordinary levy so owners are not charged twice.",
        "investment income": "Bank and investment interest. Added on the reserve sheet. It is not inside the opening balance, and it does not reduce the ordinary levy. It is still used for the tax estimate.",
        "rental income": "R216,695.40, same as last year. Not used to reduce the levy until the trustees confirm what this rental is for.",
        "audit fees": "R12,663.45, being last year’s R11,835 plus 7%. The previous fee was for the 2023/2024 year-end. Confirm against the latest quotation.",
        "security": "R445,484.18. That is 8.24% above last year’s R411,570.72, not 5%.",
        "meeting expenses": "5% on last year’s R5,459.77. Budget R5,732.76.",
        "gate airtime & data": "Budget R3,000. The % looks very high only because last year was R583 after the once-off MTN deposits were left out.",
        "fire equipment & services": "Budget R1,500 for the annual service. The last invoice was R1,380.",
        "electrical maintenance": "5% on last year’s R10,744.50. Budget R11,281.73.",
        "taxation": "Estimate only. Interest R91,609 plus rental R216,695 = R308,304. First R50,000 is exempt. The rest × 27% = R69,742.21. This tax is in the levy. Confirm with the auditor.",
        "loans payable": "R64,545 from the 10-year plan and taken off the reserve. Confirm that this is a loan repayment, not a maintenance job.",
    }
    for items in (state.get("sections") or {}).values():
        for it in items:
            key = norm(it.get("desc") or "")
            new = notes.get(key)
            if new and it.get("note") != new:
                it["note"] = new


def init():
    ss = st.session_state
    ss.setdefault("sections", default_sections())
    ss["sections"].setdefault("projects", [row("Special project")])
    ss.setdefault("complex_name", "")
    ss.setdefault("fin_year", "01-03-2026 / 28-02-2027")
    ss.setdefault("reserve_mode", "amount")
    ss.setdefault("reserve_pct", 15.0)
    ss.setdefault("reserve_amount", 0.0)
    ss.setdefault("reserve_balance", 0.0)
    ss.setdefault("reserve_paid_over_actual", 0.0)
    ss.setdefault("reserve_paid_over_budget", 0.0)
    ss.setdefault("scheme_type", "bc")
    ss.setdefault("special_in_ordinary", False)
    ss.setdefault("tax_auto", True)
    ss.setdefault("reserve_bill", "pq")
    ss.setdefault("afs_sections", None)
    ss.setdefault("wcu_rows", None)
    ss.setdefault("auto_csos", True)
    ss.setdefault("has_master_hoa", False)
    ss.setdefault("insurance_mode", "levy")
    ss.setdefault("insurance_bill_yearly", 0.0)
    ss.setdefault("pq", None)
    ss.setdefault("ymp", [{"desc": "", "years": [0.0] * 10}])
    ss.setdefault("msg", "")
    ss.setdefault("current_monthly_levy", 0.0)
    ss.setdefault("actual_months", 12)
    ss.setdefault("levy_approve_mode", "costs")
    ss.setdefault("levy_approved_pct", 0.0)
    ss.setdefault("levy_approved_amount", 0.0)
    ss.setdefault("estate_levy_yearly", 0.0)
    ss.setdefault("estate_levy_name", "Estate / master HOA levy")
    ss.setdefault("estate_levy_mode", "separate")
    ss.setdefault("estate_split", "equal")
    ss.setdefault("show_pct", False)
    ss.setdefault("show_levy_pct", False)
    ss.setdefault("show_rand_value", True)
    ss.setdefault("show_gl_col", True)
    ss.setdefault("show_monthly", True)
    ss.setdefault("show_notes", True)
    ss.setdefault("show_agm_pct", True)
    ss.setdefault("muni_paid_by_reserve", 0.0)


MOVE_TO = {
    "Expenditure": "expenditure",
    "Repairs and maintenance": "rm",
    "Personnel": "personnel",
    "Municipal": "municipal",
    "Taxation": "tax",
    "Reserve fund": "special",
    "Special projects": "projects",
}


def place_moved(key: str, rows: list) -> list:
    """A line marked Move to leaves this section. Amounts go with it."""
    kept = []
    for rec in rows:
        dest_name = rec.pop("move_to", "Stay")
        dest = MOVE_TO.get(dest_name or "")
        if dest and dest != key:
            st.session_state.sections.setdefault(dest, []).append(rec)
        else:
            kept.append(rec)
    return kept


def rollup_breakdown(it: dict) -> None:
    """The main account is the total of its breakdown. A line with no breakdown is left as typed."""
    parts = [s for s in (it.get("subs") or []) if str(s.get("desc") or "").strip()]
    if not parts:
        return
    actual = sum(abs(float(s.get("actual") or 0)) for s in parts)
    yearly = sum(abs(float(s.get("yearly") or 0)) for s in parts)
    it["actual"] = actual
    it["yearly"] = yearly
    it["pct"] = 0.0 if actual < 0.5 else (yearly / actual) * 100.0 - 100.0
    it["edit_mode"] = "yearly"


def _take_breakdown(desc: str, pools: dict) -> list | None:
    """Exact main account only. A loose match was moving the parts onto the wrong line."""
    n = norm(desc)
    if n in pools:
        return pools.pop(n)
    return None


def subs_editor(key: str) -> None:
    """Breakdown under a main account. Shown on the sheet. Not added to the levy."""
    st.markdown("**Breakdown — these lines add up to the main account.**")
    st.caption("Pick the main account, type each part, then click Save breakdown. Actual adds into the main Actual. Budgeted yearly adds into the main Budgeted yearly. The parts are not added again.")
    items = st.session_state.sections.get(key) or []
    names = [it.get("desc") or "" for it in items if (it.get("desc") or "").strip()]
    if not names:
        return
    rows = []
    for it in items:
        for sub in it.get("subs") or []:
            rows.append({
                "Main account": it.get("desc") or "",
                "Detail": sub.get("desc") or "",
                "Actual": float(sub.get("actual") or 0),
                "Budgeted yearly": float(sub.get("yearly") or 0),
            })
    if not rows:
        rows = [{"Main account": names[0], "Detail": "", "Actual": 0.0, "Budgeted yearly": 0.0}]
    nonce = int(st.session_state.get(f"_nonce_{key}") or 0)
    with st.form(f"subs_form_{key}_{nonce}"):
        edited = st.data_editor(
            pd.DataFrame(rows),
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key=f"subs_{key}_{nonce}",
            column_config={
                "Main account": st.column_config.SelectboxColumn("Main account", options=names, required=True),
                "Detail": st.column_config.TextColumn("Detail"),
                "Actual": st.column_config.NumberColumn("Actual", format="%.2f"),
                "Budgeted yearly": st.column_config.NumberColumn("Budgeted yearly", format="%.2f"),
            },
        )
        submitted = st.form_submit_button("Save breakdown")
    held = [it.get("desc") for it in items if it.get("subs")]
    if held:
        st.caption("Saved under: " + ", ".join(held) + ".")
    if submitted:
        grouped: dict[str, list] = {}
        skipped = []
        last_main = ""
        for rec in edited.to_dict("records"):
            main = str(rec.get("Main account") or "").strip()
            if not main or main.lower() in ("none", "nan"):
                main = last_main
            detail = str(rec.get("Detail") or "").strip()
            if not detail or detail.lower() in ("none", "nan"):
                continue
            if not main:
                skipped.append(detail)
                continue
            last_main = main
            grouped.setdefault(norm(main), []).append({
                "desc": detail,
                "actual": abs(cell_num(rec.get("Actual"))),
                "yearly": abs(cell_num(rec.get("Budgeted yearly"))),
            })
        pools = dict(grouped)
        for it in st.session_state.sections.get(key) or []:
            got = _take_breakdown(it.get("desc") or "", pools)
            if got is None:
                continue
            it["subs"] = got
            rollup_breakdown(it)
        if pools or skipped:
            missed = []
            for rows_left in pools.values():
                missed.extend(s.get("desc") or "" for s in rows_left)
            missed.extend(skipped)
            st.error("These were not attached to a line: " + ", ".join(missed) + ". Pick the main account from the list, for example Garden Services, then Save breakdown again.")
        else:
            st.session_state[f"_nonce_{key}"] = nonce + 1
            apply_levy_lines(st.session_state)
            st.session_state.msg = "Breakdown saved. The main account is now the total of those lines."
            st.rerun()


def section_form(key: str, title: str, help_text: str, rm: bool = False, recover: bool = False, income: bool = False, claims: bool = False, reserve_tick: bool = False, reorder: bool = False, move: bool = False, plan: bool = False):
    st.subheader(title)
    if help_text:
        st.caption(help_text)
    if key in EXCEL_SECTION_KEYS:
        st.checkbox(
            "Do not show this section on the Excel sheet",
            key=f"excel_hide_{key}",
            help="Tick this and the section is left off the Excel. The figures stay in the app and still count. Build the Excel again after you tick it.",
        )
    items = list(st.session_state.sections.get(key) or [])
    hidden_reserve = []
    if key == "levy":
        hidden_reserve = [it for it in items if family(it.get("desc") or "") == "reserve"]
        items = [it for it in items if family(it.get("desc") or "") != "reserve"]
    claim_map = claims_against(st.session_state) if key in ("expenditure", "rm") else None
    cost_names = ["— none —", TOTAL_EXPENSE_CLAIM]
    want_claims = claims or key == "fixed"
    if want_claims:
        for sec in ("expenditure", "rm", "municipal", "personnel"):
            for it in st.session_state.sections.get(sec) or []:
                name = (it.get("desc") or "").strip()
                if not name or name in cost_names:
                    continue
                if is_muni_recovery(name, it.get("is_recovery")):
                    continue
                cost_names.append(name)
        for it in items:
            name = (it.get("claim_against") or "").strip()
            if name and name not in cost_names:
                cost_names.append(name)
    show_gl = bool(reorder or key in ("levy", "other", "recoveries_other", "fixed"))
    df = items_to_df(items, rm, recover, income=income and key not in ("levy", "other"), claims=want_claims, claim_map=claim_map, reserve_tick=reserve_tick, show_gl=show_gl, move=move, plan=plan, goes=False)
    if show_gl:
        c1, c2 = st.columns(2)
        sort_name = c1.button("A to Z", key=f"sort_name_{key}")
        sort_gl = c2.button("By GL code", key=f"sort_gl_{key}")
        st.caption("A to Z sorts by the name. By GL code sorts by the code. A line with no code goes last. The totals do not change. The Excel sheet keeps this order.")
    else:
        sort_name = sort_gl = False
    nonce = int(st.session_state.get(f"_nonce_{key}") or 0)
    edited = st.data_editor(
        df,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key=f"grid_{key}_{nonce}",
        column_config={
                "Description": st.column_config.TextColumn("Description", width="medium"),
                "GL code": st.column_config.TextColumn("GL code", width="small", help="The same code as the financial statement and WeConnectU."),
                "Actual": st.column_config.NumberColumn("Actual", format="%.2f"),
                "% Increase": st.column_config.NumberColumn(
                    "% Increase",
                    format="%.2f",
                    help="Type 10 for +10%, then Save. We set Budgeted yearly = Actual × 1.10",
                ),
                "Budgeted yearly": st.column_config.NumberColumn(
                    "Budgeted yearly",
                    format="%.2f",
                    help="The full bill. Or type the rand amount then Save. We fill in the %.",
                ),
                "Next year": st.column_config.NumberColumn(
                    "Next year",
                    format="%.2f",
                    help=f"The {NOW_YEAR + 1} amount on the 10-year plan. It is not a % of this year.",
                ),
                "Budgeted this year": st.column_config.NumberColumn(
                    "Budgeted this year",
                    format="%.2f",
                    help="What the current budget allowed for this job. Comes from WeConnectU. Not next year.",
                ),
                "Over / under": st.column_config.NumberColumn(
                    "Over / under",
                    format="%.2f",
                    disabled=True,
                    help="Actual minus what was budgeted this year. Above zero means we spent more.",
                ),
                "Monthly": st.column_config.NumberColumn("Monthly", format="%.2f", disabled=True, help="Budgeted yearly, after cost recoveries and an insurance payout, minus the rand funded by the reserve. Recovery income does not reduce this."),
                "Insurance payout": st.column_config.NumberColumn("Insurance payout", format="%.2f"),
                "Cost recoveries": st.column_config.NumberColumn(
                    "Cost recoveries",
                    format="%.2f",
                    help="What some owners pay towards this same bill. Not income. The levy carries the bill minus this.",
                ),
                "Lowers the ordinary levy": st.column_config.CheckboxColumn(
                    "Lowers the ordinary levy",
                    help="Tick when this money pays running costs, so the ordinary levy is lower. Ordinary levies, the reserve levy and CSOS cannot be ticked.",
                ),
                "Goes to": st.column_config.SelectboxColumn(
                    "Goes to",
                    options=goes_to_options(st.session_state),
                    help="Where this money belongs. Reserve fund puts it into the reserve, even if WeConnectU did not. A project does the same. An expense takes it off that cost, like garden.",
                ),
                "Comes off this cost": st.column_config.SelectboxColumn(
                    "Comes off this cost",
                    options=cost_names,
                    help="Pick the cost this comes off. Blank is not used. A recovery and a fixed charge can come off the same bill, once each. Insurance on the owner invoice is a fixed charge, and Comes off the insurance cost.",
                ),
                "Funded by reserve": st.column_config.NumberColumn(
                    "Funded by reserve",
                    format="%.2f",
                    help="Rand the reserve pays. Leave 0 if the levy pays it. Type a part, or the full amount.",
                ),
                "Move to": st.column_config.SelectboxColumn(
                    "Move to",
                    options=["Stay", "Expenditure", "Repairs and maintenance", "Personnel", "Municipal", "Taxation", "Reserve fund", "Special projects"],
                    help="WeConnectU sometimes files a line in the wrong place. Choose a section and Save. The amounts move with it.",
                ),
                "Notes": st.column_config.TextColumn("Notes", width="large", help="Shows on the Excel Comments / Notes column. Click Save after typing."),
            },
            disabled=["Monthly", "Over / under"] if plan else ["Monthly"],
        )
    if sort_name or sort_gl:
        saved_rows = place_moved(key, save_editor(edited, items, rm, municipal=(key == "municipal"), plan=plan, keep_blank=(key == "projects")))
        if key == "levy":
            saved_rows = [r for r in saved_rows if family(r.get("desc") or "") != "reserve"] + hidden_reserve
        st.session_state.sections[key] = sort_lines(saved_rows, "gl" if sort_gl else "name")
        st.session_state[f"_nonce_{key}"] = nonce + 1
        apply_levy_lines(st.session_state)
        st.rerun()
    saved = st.button("Save this section", type="primary", key=f"save_{key}")
    if saved:
        saved_rows = place_moved(key, save_editor(edited, items, rm, municipal=(key == "municipal"), plan=plan, keep_blank=(key == "projects")))
        if key == "levy":
            saved_rows = [r for r in saved_rows if family(r.get("desc") or "") != "reserve"] + hidden_reserve
        if key in ("expenditure", "rm"):
            for it in saved_rows:
                rollup_breakdown(it)
        st.session_state.sections[key] = saved_rows
        st.session_state[f"_nonce_{key}"] = nonce + 1
        if key == "levy":
            for r in st.session_state.sections["levy"]:
                if is_ins_bill_line(r.get("desc") or "") and float(r.get("yearly") or 0) > 0.5:
                    st.session_state["_pending_insurance_bill"] = float(r["yearly"])
                    break
        if key == "tax":
            typed = float((st.session_state.sections.get("tax") or [{}])[0].get("yearly") or 0)
            if abs(typed - calculated_tax(st.session_state)) > 0.5:
                st.session_state["_unlock_tax"] = True
                st.session_state[f"_nonce_{key}"] = nonce + 1
                st.rerun()
        if key == "special":
            plan_rows = st.session_state.setdefault("ymp", [])
            for r in st.session_state.sections["special"]:
                desc = str(r.get("desc") or "").strip()
                if not desc:
                    continue
                hit = next((p for p in plan_rows if norm(p.get("desc") or "") == norm(desc)), None)
                years = (list((hit or {}).get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
                slot = budget_plan_year(st.session_state) - PLAN_BASE
                if 0 <= slot < PLAN_SLOTS:
                    years[slot] = float(r.get("yearly") or 0)
                if hit is None:
                    r["manual"] = True
                    spend = slot - 1
                    if 0 <= spend < PLAN_SLOTS:
                        years[spend] = float(r.get("this_budget") or 0)
                    plan_rows.append({
                        "desc": desc,
                        "years": years,
                        "first_cycle": "",
                        "freq": "",
                        "estimate": 0.0,
                        "note": r.get("note") or "Added on 10-year projects",
                    })
                else:
                    hit["years"] = years
                    hit["note"] = r.get("note") or ""
                r["note_edited"] = True
        apply_levy_lines(st.session_state)
        if plan:
            st.success(f"Saved. Spent last year is what was paid. This year is the {NOW_YEAR} plan. Next year is {NOW_YEAR + 1}. There is no %.")
        else:
            st.success("Saved. A new % sets Budgeted yearly = Actual × (1 + %). A new yearly amount sets the %.")
        st.rerun()
    def _line_total(it, field):
        parts = [s for s in (it.get("subs") or []) if str(s.get("desc") or "").strip()]
        if parts:
            return sum(abs(float(s.get(field) or 0)) for s in parts)
        return abs(float(it.get(field) or 0))
    _shown = [it for it in items if str(it.get("desc") or "").strip()]
    if _shown and not plan:
        _act = sum(_line_total(it, "actual") for it in _shown)
        _year = sum(_line_total(it, "yearly") for it in _shown)
        st.caption(f"Total actual {money(_act)}. Total budgeted yearly {money(_year)}. Monthly {money(_year / 12)}.")
    if key == "municipal":
        g, rec = municipal_gross_and_rec(st.session_state)
        st.caption(
            f"Add the city-bill lines {money(g)}, then subtract the recovered lines {money(rec)}. "
            f"Net in the levy = {money(g - rec)}. Do not add the recovered lines on top of the city bill."
        )
    elif key == "other":
        st.caption("Other income is shown. It does not lower the ordinary levy, and it is not part of the surplus.")
    elif key == "recoveries_other":
        linked = [r for r in st.session_state.sections.get("recoveries_other") or [] if (r.get("claim_against") or "").strip() and (float(r.get("yearly") or 0) > 0.5 or float(r.get("actual") or 0) > 0.5)]
        if linked:
            bits = []
            for r in linked:
                act = float(r.get("actual") or 0)
                y = float(r.get("yearly") or 0)
                bit = r.get("desc") or ""
                if act > 0.5:
                    bit += f" actual {money(act)} comes off {r.get('claim_against')} this year"
                if is_total_expense_claim(r.get("claim_against") or ""):
                    if y > 0.5:
                        bit += f"; budget {money(y)} comes off the expense total in the levy"
                elif y > 0.5:
                    bit += f"; budget {money(y)} comes out of the levy once" if act > 0.5 else f" budget {money(y)} comes out of the levy"
                bits.append(bit)
            st.caption(" · ".join(bits))
        else:
            st.caption("Pick Comes off, then Save. A municipal recovery comes off the city bill and is not added as income. If Comes off is blank, the amount is not used.")
    elif key == "fixed":
        missing = [
            (r.get("desc") or "a line")
            for r in st.session_state.sections.get("fixed") or []
            if float(r.get("yearly") or 0) > 0.5 and not (r.get("claim_against") or "").strip()
        ]
        if missing:
            st.warning("Comes off is blank, so these are not used: " + ", ".join(missing) + ". Pick the cost, then Save.")
        used = {}
        for r in st.session_state.sections.get("fixed") or []:
            if float(r.get("yearly") or 0) < 0.5:
                continue
            against = (r.get("claim_against") or "").strip()
            if not against:
                continue
            used[against] = used.get(against, 0.0) + float(r.get("yearly") or 0)
        if used:
            st.caption("Comes off these costs, so that rand is not in the ordinary levy again: " + "; ".join(f"{name} {money(amt)}" for name, amt in used.items()) + ".")
        else:
            st.caption("Pick Comes off, then Save. A blank line is not used. Insurance on the owner invoice is typed here, and Comes off the insurance cost.")
    else:
        if key in ("expenditure", "rm", "personnel", "tax", "projects"):
            off_bits = []
            for it in st.session_state.sections.get(key) or []:
                off = sum(abs(float(c.get("actual") or 0)) for c in claims_for_cost(st.session_state, it.get("desc") or ""))
                if off > 0.5:
                    gross = abs(float(it.get("actual") or 0))
                    off_bits.append(f"{it.get('desc')} {money(max(0.0, gross - off))} after recovery {money(off)}")
            if off_bits:
                st.caption("Actual on the sheet is already lower: " + "; ".join(off_bits) + ". Do not subtract it again.")
            gap_bits = []
            for it in st.session_state.sections.get(key) or []:
                parts = [s for s in (it.get("subs") or []) if str(s.get("desc") or "").strip()]
                if not parts:
                    continue
                gap_bits.append(
                    f"{it.get('desc')} is {money(sum(abs(float(s.get('actual') or 0)) for s in parts))} actual"
                    f" and {money(sum(abs(float(s.get('yearly') or 0)) for s in parts))} budgeted, from the breakdown"
                )
            if gap_bits:
                st.caption("Main account follows the breakdown. " + "; ".join(gap_bits) + ".")
            rows = st.session_state.sections.get(key) or []
            books = sum(cost_for_levy(st.session_state, r) for r in rows)
            in_levy = sum(line_in_levy(st.session_state, r) for r in rows)
            left = []
            for it in rows:
                full = cost_for_levy(st.session_state, it)
                kept = line_in_levy(st.session_state, it)
                if full - kept > 0.5:
                    left.append(f"{it.get('desc')} {money(full - kept)}")
            extra = (" Left out of the levy: " + "; ".join(left) + ".") if left else ""
            covered = any(
                float(r.get("yearly") or 0) > 0.5 and "insur" in ((r.get("desc") or "") + " " + (r.get("claim_against") or "")).lower()
                for r in st.session_state.sections.get("fixed") or []
            )
            if key == "expenditure" and not insurance_on_pq(st.session_state) and not covered and insurance_expense_amount(st.session_state) > 1:
                extra += " Insurance is in the levy. If owners pay it on the invoice, add it under Fixed monthly charges and Comes off this line."
            st.caption(f"On the books: {money(books)}. In the levy: {money(in_levy)}.{extra}")
        else:
            st.caption(f"Section net total: {money(sum_net(st.session_state.sections[key]))}  ·  Monthly total: {money(sum_net(st.session_state.sections[key]) / 12)}.")


def _xai_key() -> str:
    key = os.environ.get("XAI_API_KEY") or ""
    if key:
        return key
    try:
        return str(st.secrets.get("XAI_API_KEY") or "")
    except Exception:
        return ""


def _help_snapshot(state) -> str:
    ordinary_actual = prev_admin_contributions(state)
    yearly = float(reserve_contribution(state) or 0)
    return (
        f"Complex: {state.get('complex_name') or '(not typed)'}\n"
        f"Financial year on the screen: {state.get('fin_year') or '(not typed)'}\n"
        f"Current ordinary levy, all units, one month: {money(float(state.get('current_monthly_levy') or 0))}\n"
        f"Months covered by Actual: {int(state.get('actual_months') or 12)}\n"
        f"Scheme: {'HOA' if state.get('scheme_type') == 'hoa' else 'Body corporate'}\n"
        f"Reserve bank balance typed: {money(float(state.get('reserve_balance') or 0))}\n"
        f"Reserve choice: {state.get('reserve_mode') or 'amount'}\n"
        f"Reserve contribution for the budget year: {money(yearly)} ({money(yearly / 12)} a month)\n"
        f"Last year's ordinary levy in Actual: {money(ordinary_actual)}\n"
        f"Owners pay the reserve: {'inside the ordinary levy' if reserve_inside_levy(state) else 'on its own invoice line'}\n"
    )


def local_box_help(key: str, state) -> str:
    year = (state.get("fin_year") or "").strip() or "the year you typed above"
    levy_m = float(state.get("current_monthly_levy") or 0)
    months = int(state.get("actual_months") or 12)
    bal = float(state.get("reserve_balance") or 0)
    yearly = float(reserve_contribution(state) or 0)
    mode = state.get("reserve_mode") or "amount"
    if key == "name":
        return "Type the complex name as it should appear on the budget. This does not change any figure."
    if key == "year":
        return (
            "Type the **budget year you are preparing**, not the year that just ended. "
            "Example: year end 30 June, and you are doing 2026/2027, type **01-07-2026 / 30-06-2027**. "
            f"The screen currently says **{year}**."
        )
    if key == "levy_now":
        return (
            "This is what owners pay **this month**, ordinary levy only, all units added together. "
            "Not the year total. Not the reserve, CSOS, insurance or garden.\n\n"
            "Look at the billing run. Add only the ordinary levy column. "
            f"You have typed **{money(levy_m)}**. That fills **Pay now** on the PQ. It does not change the budget until the meeting agrees an increase."
        )
    if key == "months":
        return (
            "How many months are in the file you load into **Actual**.\n\n"
            "**12** means that file is a full year, such as 1 July 2025 to 30 June 2026. "
            "If the file is only 9 months of that year, type **9**. "
            "Do not type the months already gone in the new year. "
            f"You have typed **{months}**."
        )
    if key == "scheme":
        return (
            "Body corporate or HOA. Both can use Own amount, 15%, 25% or 100% of repairs. "
            "A body corporate also sees the Act’s minimum. An HOA follows its MOI or constitution. "
            "The note does not change the amount."
        )
    if key == "balance":
        return (
            "This is the **opening balance at the start of the year in the Actual column**. "
            "Not the closing balance at the end of that year, and not the balance in the bank today.\n\n"
            "Example: the Actual file is 2025/2026 and you are budgeting 2027/2028. "
            "Type what was in the reserve bank on the **first day of 2025/2026**.\n\n"
            "The sheet then adds what was collected in that year, adds the interest earned in that year, and subtracts what was spent. "
            "That gives the closing balance at the end of the Actual year. That closing figure is the start of the budget column.\n\n"
            "Do not type the contribution or the interest into this box. Those are the next lines, and they would be counted twice.\n\n"
            "If the budget skips a year, the sheet has no column for the year in between. "
            "Anything collected or spent in that in-between year is not in this sum.\n\n"
            f"You have typed **{money(bal)}**."
        )
    if key == "contrib":
        bits = (
            "This is the reserve for the **budget year**, the full year, not one month, and not last year.\n\n"
            "**Own amount** — type the yearly rand.\n\n"
            "**15% or 25%** — uses last year’s ordinary levy in the Actual column, after you load the file.\n\n"
            "**100% of repairs** — uses this year’s repair budget.\n\n"
            "If the billing run has a PQ reserve and an extra amount per owner, add the two months and multiply by 12 "
            "only when the new budget keeps both. The extra per owner is not split by PQ. This one box is. "
            "The R100 will not stay R100 each if you mix it in here."
        )
        if mode == "amount":
            bits += f"\n\nYou have typed **{money(yearly)}** for the year, which is **{money(yearly / 12)}** a month."
        else:
            bits += f"\n\nThe screen works that out as **{money(yearly)}** for the year."
        return bits
    if key == "bill":
        return (
            "**Extra line, split by each unit's PQ** — a bigger unit pays more. "
            "The reserve is not inside the ordinary levy.\n\n"
            "**Same amount for every unit** — every home pays the same rand. "
            "The reserve is still not inside the ordinary levy."
        )
    if key == "plan":
        return (
            "Leave this **off**. The reserve pays the 10-year jobs. "
            "Tick it only when this complex pays those jobs from the ordinary levy."
        )
    if key == "estate":
        return (
            "Use this only when owners also pay another estate.\n\n"
            "If they pay that estate themselves, leave it on **Owners pay the estate themselves**. "
            "It must not sit in our ordinary levy.\n\n"
            "If we collect it and pay the estate, type the yearly rand for the whole complex, "
            "and say if each unit pays the same rand or a share by PQ."
        )
    return "Type the figure for this box only. It will not change the other boxes."


def ask_grok_box(key: str, state) -> str:
    token = _xai_key()
    if not token:
        return ""
    question = local_box_help(key, state)
    payload = json.dumps({
        "model": "grok-4.5",
        "temperature": 0.2,
        "max_tokens": 320,
        "messages": [
            {
                "role": "system",
                "content": (
                    "You help a South African property manager fill in one sidebar box on a levy budget. "
                    "Use only the rules and the numbers given. Plain English. Short. "
                    "Do not change any figure. Do not invent a rand amount they did not type. "
                    "If two reserve charges are on the billing run, say the PQ one and the equal per-owner one "
                    "must not be mixed if the equal one must stay the same rand per owner. "
                    "The Actual column is the closed year. The contribution box is the new budget year."
                ),
            },
            {
                "role": "user",
                "content": "Numbers on the screen:\n" + _help_snapshot(state) + "\n\nRule for this box:\n" + question + "\n\nSay what to type in this box.",
            },
        ],
    }).encode()
    req = urllib.request.Request(
        "https://api.x.ai/v1/chat/completions",
        data=payload,
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {token}"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=25) as res:
            body = json.loads(res.read().decode())
        return ((body.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    except Exception:
        return ""


def box_help(key: str) -> None:
    with st.popover("?", help="What do I type in the box above?"):
        st.markdown(local_box_help(key, st.session_state))
        st.caption("This only explains the box. It does not change your figures.")
        if _xai_key():
            if st.button("Ask Grok", key=f"ask_{key}"):
                st.session_state[f"_help_ai_{key}"] = ask_grok_box(key, st.session_state) or "Grok could not answer just now. Use the note above."
            extra = st.session_state.get(f"_help_ai_{key}")
            if extra:
                st.write(extra)


_NOTE_SKIP = (
    "added from weconnectu",
    "breakdown only",
    "already inside",
    "admin levy. does not",
    "type the yearly amount",
    "this complex",
    "usually not budgeted",
    "based on taxable",
    "other income only",
    "first r50",
    "leave 0 if insurance",
    "own column on the owner",
    "same amount as csos",
    "not the master-estate",
    "master-estate",
    "only if this complex",
    "leave comes off blank",
    "pick legal",
    "we paid for the repair",
    "paid to the master",
)


def _useful_note(note: str) -> str:
    parts = [p.strip() for p in re.split(r"\s\|\s", note or "") if p.strip()]
    kept = []
    for p in parts:
        low = p.lower()
        if any(s in low for s in _NOTE_SKIP):
            continue
        kept.append(p)
    return " ".join(kept)


def _line_alive(r: dict) -> bool:
    if abs(float(r.get("actual") or 0)) > 0.5 or abs(float(r.get("yearly") or 0)) > 0.5:
        return True
    for sub in r.get("subs") or []:
        if abs(float(sub.get("actual") or 0)) > 0.5 or abs(float(sub.get("yearly") or 0)) > 0.5:
            return True
    return False


def _move_words(actual: float, yearly: float) -> str:
    if actual < 0.5 and yearly < 0.5:
        return "No amount"
    if actual < 0.5:
        return "New this year"
    if yearly < 0.5:
        return f"{money(actual)} less"
    diff = yearly - actual
    if abs(diff) < 0.5:
        return "The same as last year"
    if diff > 0:
        return f"{money(diff)} more"
    return f"{money(-diff)} less"


def _subs_sentence(r: dict) -> str:
    parts = []
    for sub in r.get("subs") or []:
        label = (sub.get("desc") or "Detail").strip()
        y = float(sub.get("yearly") or 0)
        a = float(sub.get("actual") or 0)
        if abs(y) > 0.5:
            parts.append(f"{label} {money(y)}")
        elif abs(a) > 0.5:
            parts.append(f"{label} was {money(a)} last year and is not in this budget")
    if not parts:
        return ""
    return "The split is already inside that total: " + "; ".join(parts) + ". Do not add the split again."


def _say(name: str, actual: float, yearly: float, where: str, note: str = "", extra: str = "", subs: str = "") -> str:
    if actual < 0.5 and yearly >= 0.5:
        lead = f"New guest. There was no {name} last year. This year it arrives at {money(yearly)}."
    elif yearly < 0.5 and actual >= 0.5:
        lead = f"Off the list. {name} was {money(actual)}. This budget is R 0.00, so that {money(actual)} does not have to be collected."
    elif actual < 0.5 and yearly < 0.5:
        lead = f"{name} is a blank. Nothing last year, nothing this year. It does not move the levy."
    else:
        diff = yearly - actual
        if abs(diff) < 0.5:
            move = "Same as last year. No drama."
        elif diff > 0:
            move = f"That is {money(diff)} more."
        else:
            move = f"That is {money(-diff)} less. Yes, less."
        lead = f"{name}. Last year {money(actual)}. This year {money(yearly)}. {move}"
    bits = [lead]
    if where:
        bits.append(where)
    if subs:
        bits.append(subs)
    if extra:
        bits.append(extra)
    if note:
        bits.append("The note on the sheet: " + note)
    return " ".join(bits)


def _cost_where(state: dict, r: dict) -> str:
    desc = r.get("desc") or ""
    d = desc.lower()
    if "csos" in d and "collect" not in d:
        return "Its own column on the invoice. It is not inside the ordinary levy."
    if insurance_on_pq(state) and "insur" in d and "claim" not in d and "payout" not in d:
        return "Owners pay this on the invoice. It is not inside the ordinary levy. The cost stays on the books."
    fund = funded_by_reserve(state, r)
    full = cost_net(state, r)
    if fund > 0.5 and full > 0.5 and fund >= full - 0.5:
        return "The reserve pays this. It is not inside the ordinary levy."
    if fund > 0.5:
        return f"The reserve pays {money(fund)}. The rest is inside the ordinary levy."
    aside = max(0.0, cost_for_levy(state, r) - line_in_levy(state, r))
    if aside > 0.5:
        return f"Owners pay {money(aside)} of this on the invoice, not by PQ. That part is not inside the ordinary levy. The cost stays on the books."
    return "Inside the ordinary levy."


def _levy_where(state: dict, r: dict) -> str:
    desc = r.get("desc") or ""
    f = family(desc)
    if f == "ordinary":
        return "This is the ordinary levy. It is what the costs need."
    if f == "reserve":
        if reserve_inside_levy(state):
            return "Inside the ordinary levy. There is no separate reserve column."
        return "Not inside the ordinary levy. Its own line on the invoice."
    if f in ("csos_inc", "csos_exp") or is_own_scheme_csos(desc):
        return "Its own column. Not inside the ordinary levy."
    if goes_to_reserve(r, state):
        return "This goes to the reserve fund. It is not ordinary levy income."
    if r.get("reduces_levy") and levy_line_can_reduce(desc):
        return "This lowers the ordinary levy."
    return "On the invoice. It does not lower the ordinary levy."


def _one(state: dict, r: dict, where: str, extra: str = "") -> dict | None:
    if not _line_alive(r):
        return None
    name = (r.get("desc") or "Line").strip()
    actual = float(r.get("actual") or 0)
    yearly = float(r.get("yearly") or 0)
    note = _useful_note(r.get("note") or "")
    subs = _subs_sentence(r)
    diff = yearly - actual
    if actual < 0.5 and yearly >= 0.5:
        tone, headline = "up", f"New. {money(yearly)}."
    elif yearly < 0.5 and actual >= 0.5:
        tone, headline = "down", f"Taken out. {money(actual)} less."
    elif abs(diff) < 0.5:
        tone, headline = "same", "Same as last year."
    elif diff > 0:
        tone, headline = "up", f"{money(diff)} more."
    else:
        tone, headline = "down", f"{money(-diff)} less."
    subs_rows = []
    for sub in r.get("subs") or []:
        label = str(sub.get("desc") or "").strip()
        if not label:
            continue
        subs_rows.append({
            "name": f"{name} — {label}",
            "actual": money(float(sub.get("actual") or 0)),
            "yearly": money(float(sub.get("yearly") or 0)),
        })
    pct = pct_from_amounts(actual, yearly)
    return {
        "name": name,
        "gl": r.get("gl") or "",
        "last": money(actual),
        "budget": money(yearly),
        "monthly": money(yearly / 12.0) if abs(yearly) > 0.5 else "",
        "pct": "" if actual < 0.5 else f"{pct:.1f}%",
        "note": note,
        "subs": subs_rows,
        "change": _move_words(actual, yearly),
        "where": where,
        "say": _say(name, actual, yearly, where, note, extra, subs),
        "headline": headline,
        "tone": tone,
        "impact": abs(diff),
    }


def _section(title: str, lines: list, intro: str = "") -> dict | None:
    lines = [x for x in lines if x]
    if not lines:
        return None
    return {"title": title, "lines": lines, "intro": intro}


def _equal_units(state: dict) -> int:
    rows = state.get("pq") or []
    if len(rows) < 2:
        return 0
    quotas = []
    for row in rows:
        quotas.append(float(row.get("PQ") or row.get("pq") or 0))
    if max(quotas) - min(quotas) > 0.0005:
        return 0
    return len(rows)


def _levy_story(state: dict, current_m: float) -> dict:
    """Split the new levy into running costs and a reserve that is hidden inside it."""
    units = _equal_units(state)
    total = ordinary_total(state)
    reserve = reserve_contribution(state) if reserve_inside_levy(state) else 0.0
    costs = max(0.0, total - reserve)
    levy_m = total / 12.0
    costs_m = costs / 12.0
    reserve_m = reserve / 12.0
    inside = reserve > 0.5
    if inside:
        say = (
            f"Do not let the one bigger number fool you. The running costs are {money(costs_m)} a month for the whole complex. "
            f"The reserve hiding inside that number is {money(reserve_m)} a month. Two stories. One levy. Do not add the percentages together."
        )
        if units and current_m > 0:
            say += (
                f" One unit pays {money(current_m / units)} now. "
                f"Next year that unit pays {money(levy_m / units)}. "
                f"Of that, {money(costs_m / units)} is the costs and {money(reserve_m / units)} is the reserve."
            )
    else:
        own = reserve_contribution(state)
        say = (
            f"The ordinary levy is the grocery run: {money(costs_m)} a month for the whole complex. "
            f"The reserve is the jar on the other shelf: {money(own / 12.0)} a month. It is not inside the levy, and its percentage is not added to the levy percentage."
        )
    shifts = []
    for key in ("municipal", "expenditure", "rm", "personnel", "tax", "projects"):
        for r in (state.get("sections") or {}).get(key) or []:
            if key == "municipal" and is_muni_recovery(r.get("desc") or "", r.get("is_recovery")):
                continue
            actual = float(r.get("actual") or 0)
            yearly = line_in_levy(state, r) if key != "municipal" else float(r.get("yearly") or 0)
            delta = yearly - actual
            if abs(delta) < 500:
                continue
            shifts.append({
                "name": (r.get("desc") or "Line").strip(),
                "delta": delta,
                "tone": "up" if delta > 0 else "down",
                "words": ("Up " if delta > 0 else "Down ") + (
                    f"{money(abs(delta) / 12.0 / units)} a month, one unit"
                    if units else f"{money(abs(delta) / 12.0)} a month, the whole complex"
                ),
            })
    shifts.sort(key=lambda x: abs(x["delta"]), reverse=True)
    ups = [x for x in shifts if x["delta"] > 0][:4]
    downs = [x for x in shifts if x["delta"] < 0][:3]
    shown = []
    for x in ups + downs:
        shown.append({"name": x["name"], "tone": x["tone"], "words": x["words"]})
    return {
        "inside": inside,
        "now": money(current_m),
        "costs": money(costs_m),
        "reserve": money(reserve_m),
        "levy": money(levy_m),
        "say": say,
        "shifts": shown,
    }


def _cell(text, yellow=False, num=False, pink=False) -> dict:
    return {"t": text, "yellow": bool(yellow), "num": bool(num), "pink": bool(pink)}


def _pr_grids(state: dict, approved: float, current_m: float) -> dict:
    """The three sheets, drawn into the presentation so Excel does not have to be open."""
    costs = ordinary_total(state)
    actual = ordinary_actual(state)
    months = max(1, int(state.get("actual_months") or 12))
    base = (actual / months * 12.0) if 0 < months < 12 and actual > 0.5 else actual
    increase = costs - base if base > 0.5 else costs
    agreed_levy = approved
    agreed_increase = agreed_levy - base if base > 0.5 else agreed_levy
    short = costs - agreed_levy
    reserve = reserve_contribution(state)
    last_r = 0.0
    for r in (state.get("sections") or {}).get("levy") or []:
        if family(r.get("desc") or "") == "reserve":
            last_r = float(r.get("actual") or 0)
    levy_rows = [
        ["Required Annual Levy", costs, False, "White. Leave it. This is what the bills add up to."],
        ["Required Increase in Levies", increase, False, "White. Leave it. How much more than last year’s ordinary levy."],
        ["Agreed increase — type the rand", agreed_increase, True, "Yellow. Leave it, or type 0 if the levy must stay the same."],
        ["Total Annual Levy for the Complex", agreed_levy, False, "White. Last year’s ordinary levy, plus the yellow rand."],
        ["Above zero means costs remain higher", short, False, "Pink if it is above zero. The bills have not gone down."],
    ]
    levy = {"headers": ["", "For the year", "A month", "What to do"], "rows": []}
    for name, year, yellow, note in levy_rows:
        pink = name == "Above zero means costs remain higher" and short > 0.5
        levy["rows"].append({"cells": [
            _cell(name),
            _cell(money(year), yellow=yellow, num=True, pink=pink),
            _cell(money(year / 12.0), yellow=yellow, num=True, pink=pink),
            _cell(note),
        ]})
    opening = float(state.get("reserve_balance") or 0)
    spent = municipal_paid_by_reserve(state)
    if not state.get("special_in_ordinary"):
        spent += sum(float(r.get("actual") or 0) for r in (state.get("sections") or {}).get("special") or [])
    nxt = reserve_project_spend(state)
    by = budget_calendar_year(state)
    fy_start, fy_end = financial_year_pair(state)
    actual_label = actual_year_label(state)
    budget_label = budget_year_label(state)
    plan_note = f"The {budget_label} plan. The {actual_label} column subtracts what was spent, not what was only budgeted."
    close_d = opening + last_r + reserve_interest(state, "actual") + float(state.get("reserve_paid_over_actual") or 0) - spent
    close_f = close_d + reserve + reserve_interest(state, "yearly") + float(state.get("reserve_paid_over_budget") or 0) - nxt
    reserve_grid = {"headers": ["", actual_label, budget_label, "What to do"], "rows": [
        {"cells": [_cell("Opening reserve balance"), _cell(money(opening), num=True), _cell(money(close_d), num=True), _cell("Locked. This is the first day of the actual year, not the year-end closing. Change it on the Reserve fund tab.")]},
        {"cells": [_cell("Reserve contributions"), _cell(money(last_r), num=True), _cell(money(reserve), num=True, yellow=True), _cell("The budget column is the yellow agreed reserve. Last year's contribution is locked.")]},
        {"cells": [_cell("Interest received"), _cell(money(reserve_interest(state, "actual")), num=True), _cell(money(reserve_interest(state, "yearly")), num=True), _cell("Bank and investment interest. Not interest on arrears. Added to the reserve. Not inside the opening.")]},
        {"cells": [_cell("Paid over, more than collected"), _cell(money(float(state.get("reserve_paid_over_actual") or 0)), num=True), _cell(money(float(state.get("reserve_paid_over_budget") or 0)), num=True), _cell("Moved into the reserve on top of what owners paid. Not a levy. It does not change what owners are charged.")]},
        {"cells": [_cell("Maintenance plan"), _cell(money(spent), num=True), _cell(money(nxt), num=True), _cell(plan_note)]},
        {"cells": [_cell("Closing reserve balance"), _cell(money(close_d), num=True), _cell(money(close_f), num=True), _cell("Actual year: opening + collected + interest − spent. The budget year starts from that closing, then subtracts the plan.")]},
        {"cells": [_cell("Overspent"), _cell(money(max(0.0, -close_d)), num=True, pink=close_d < -0.5), _cell(money(max(0.0, -close_f)), num=True, pink=close_f < -0.5), _cell("Above zero is the hole. Not added again.")]},
    ]}
    inside = reserve_inside_levy(state) and reserve > 0.5
    headers = ["Unit", "Ratio", "PQ", "Pay now"]
    if inside:
        headers += ["Ordinary levy", "Reserve fund"]
    headers += ["Will pay this year", "Levy change", "Reserve change", "Total change", "CSOS", "Total"]
    levy_m = agreed_levy / 12.0
    res_m = reserve / 12.0
    last_res_m = last_r / 12.0
    pay_m = current_m if current_m > 0.5 else (actual / 12.0 if actual > 0.5 else 0.0)
    pq_rows = []
    n_units = max(len(state.get("pq") or []), 1)
    equal_reserve = (state.get("reserve_bill") or "pq") == "equal"
    for u in state.get("pq") or []:
        ratio = unit_ratio(u)
        quota = unit_pq(u)
        paid = ratio * pay_m
        ordinary_share = ratio * (levy_m - res_m) if inside else ratio * levy_m
        reserve_share = (res_m / n_units) if equal_reserve else quota * res_m
        last_reserve_share = (last_res_m / n_units) if equal_reserve else quota * last_res_m
        will = ordinary_share + reserve_share if inside else ordinary_share
        levy_chg = ordinary_share - paid
        reserve_chg = reserve_share - last_reserve_share
        total_chg = levy_chg + reserve_chg
        csos = csos_monthly_for_levy(will) if state.get("auto_csos", True) else 0.0
        cells = [
            _cell(str(u.get("Unit") or "")),
            _cell(f"{ratio:.6f}", num=True),
            _cell(f"{quota:.6f}", num=True),
            _cell(money(paid), num=True),
        ]
        if inside:
            cells.append(_cell(money(ordinary_share), num=True))
            cells.append(_cell(money(reserve_share), num=True))
        cells.append(_cell(money(will), num=True))
        cells.append(_cell(money(levy_chg), num=True))
        cells.append(_cell(money(reserve_chg), num=True))
        cells.append(_cell(money(total_chg), num=True))
        cells.append(_cell(money(csos), num=True))
        cells.append(_cell(money(will + csos + (0 if inside else reserve_share)), num=True))
        pq_rows.append({"cells": cells})
    if not pq_rows:
        pq_rows.append({"cells": [_cell("No units yet. Load the PQ file and the rows will show here.")]})
    return {"levy": levy, "reserve": reserve_grid, "pq": {"headers": headers, "rows": pq_rows}}


def pr_pack(state: dict) -> dict:
    """Line-by-line notes for the PR. A section with nothing in it is left out."""
    s = state.get("sections") or {}
    name = (state.get("complex_name") or "This complex").strip()
    year = (state.get("fin_year") or "").strip()
    approved = approved_ordinary(state)
    new_m = approved / 12.0
    current_m = float(state.get("current_monthly_levy") or 0)
    if current_m <= 0:
        current_m = ordinary_actual(state) / 12.0
    diff = new_m - current_m
    if abs(diff) < 0.5:
        diff_words = "the same as now"
    elif diff > 0:
        diff_words = f"{money(diff)} more a month"
    else:
        diff_words = f"{money(-diff)} less a month"

    sections = []
    levy_lines = []
    for r in s.get("levy") or []:
        if family(r.get("desc") or "") == "reserve":
            continue
        levy_lines.append(_one(state, r, _levy_where(state, r)))
    block = _section(
        "Levy income",
        levy_lines,
        "Picture the grocery run. This is the money owners pay to keep the place going. "
        "One line at a time. If a line says it is not inside the levy, do not sneak it in again.",
    )
    if block:
        sections.append(block)

    other_lines = []
    other_actual = 0.0
    other_yearly = 0.0
    lowers = []
    for r in s.get("other") or []:
        if r.get("reduces_levy"):
            where = "Ticked to lower the ordinary levy. Owners are not asked to pay this again."
        else:
            where = "We do not use this to pay the bills. It does not change the levy."
        line = _one(state, r, where)
        if not line:
            continue
        actual = float(r.get("actual") or 0)
        yearly = float(r.get("yearly") or 0)
        other_actual += actual
        other_yearly += yearly
        if r.get("reduces_levy"):
            lowers.append(line["name"])
        elif yearly < 0.5 and actual > 0.5:
            line["headline"] = "Not budgeted. It does not change the levy."
            line["tone"] = "same"
            line["say"] = (
                f"{line['name']} came in last year at {money(actual)}. This budget is R 0.00 on purpose. "
                "We do not count on arrears, bank interest or penalties. "
                "Leaving it at R 0.00 does not make the levy higher or lower. We never used it to pay the bills."
            )
        other_lines.append(line)
    if other_yearly < 0.5 and other_actual > 0.5:
        other_intro = (
            f"Last year this little extra was {money(other_actual)}. This budget parks it at R 0.00. "
            "We do not count on arrears, bank interest or penalties. "
            "Leaving it out does not make the levy higher. We never used it to pay the bills."
        )
    elif lowers:
        other_intro = (
            "A small cheer. " + ", ".join(lowers) + " lowers the ordinary levy. "
            "Anything not ticked is just a note. It does not change what owners pay."
        )
    else:
        other_intro = "On the books, not in the levy. It does not change what owners pay unless a line says it does."
    block = _section("Other income", other_lines, other_intro)
    if block:
        sections.append(block)

    rec_lines = []
    for r in s.get("recoveries_other") or []:
        against = (r.get("claim_against") or "").strip()
        where = f"Comes off {against}. It is not extra income." if against else "A recovery. It is not extra income."
        rec_lines.append(_one(state, r, where))
    block = _section(
        "Recovery income",
        rec_lines,
        "Not a bonus. Each amount pays a cost that is already on the list. "
        "The cost stays. This recovery takes it off, so owners are not billed twice.",
    )
    if block:
        sections.append(block)

    muni_lines = []
    for r in s.get("municipal") or []:
        if is_muni_recovery(r.get("desc") or "", r.get("is_recovery")):
            where = "Owners pay this back. It comes off the city bill. It is not income."
        else:
            where = "City bill. What is not paid back stays in the ordinary levy."
        muni_lines.append(_one(state, r, where))
    block = _section("Municipal charges", muni_lines)
    if block:
        net = municipal_net(state)
        extra_lines = [{
            "name": "City bill after recoveries",
            "last": "",
            "budget": money(net),
            "change": "This is what goes into the levy",
            "headline": f"{money(net)} goes into the levy.",
            "tone": "same",
            "impact": 0,
            "where": "Next year's budget",
            "say": f"Next year's levy carries {money(net)} of the city bill, after what owners are expected to pay back. That is the budget, not this year's shortfall.",
        }]
        for gap in municipal_gaps(state, "actual"):
            g = float(gap.get("gap") or 0)
            if g > 0.5:
                extra_lines.append({
                    "name": f"{gap['name']} shortfall this year",
                    "last": money(g),
                    "budget": "",
                    "change": "This year's actuals",
                    "headline": f"Short by {money(g)} this year.",
                    "tone": "down",
                    "impact": g,
                    "where": "Already inside this year's net. Do not add it again.",
                    "say": (
                        f"This year {gap['name']} is short by {money(g)}. "
                        f"The city bill was {money(float(gap.get('gross') or 0))} and owners paid back {money(float(gap.get('rec') or 0))}. "
                        "That shortfall is already inside this year's net. Trustees should look at the meters, the billing, or raise what owners pay back."
                    ),
                })
            elif g < -0.5:
                extra_lines.append({
                    "name": f"{gap['name']} — check this",
                    "last": money(float(gap.get("gross") or 0)),
                    "budget": money(float(gap.get("rec") or 0)),
                    "change": "This year owners paid back more than the city line",
                    "headline": "Paid back more than the city line.",
                    "tone": "up",
                    "impact": abs(g),
                    "where": "Check before you say it is a saving",
                    "say": (
                        f"This year owners paid back {money(float(gap.get('rec') or 0))} for {gap['name']}, "
                        f"and the city line was {money(float(gap.get('gross') or 0))}. "
                        "If the city also charges that amount and it is missing from the list, the figures are too low."
                    ),
                })
        paid_m = municipal_paid_by_reserve(state)
        if paid_m > 0.5:
            ag, ar = municipal_split(state, "actual")
            still = ag - ar - paid_m
            extra_lines.append({
                "name": "Paid by the reserve",
                "last": money(paid_m),
                "budget": "",
                "change": "Already paid",
                "headline": f"The reserve paid {money(paid_m)}.",
                "tone": "down",
                "impact": paid_m,
                "where": "Off this year's municipal actual. The reserve carry-over is lower. Not in next year's levy.",
                "say": (
                    f"The reserve already paid {money(paid_m)} of the municipal account. "
                    f"The amount still owing on the actuals is {money(still)}. "
                    "That payment is not added again, and it is not in next year's levy. "
                    "The reserve carry-over is lower by the same rand."
                ),
            })
        block["lines"].extend(extra_lines)
        block["intro"] = (
            "The city bill, minus what owners paid back. What is left is what the levy must cover. "
            "A shortfall is already counted. Do not add it again. "
            "If the reserve already paid part of the municipal account, that rand is off the actual and the jar is lower. It is not in next year's levy."
        )
        sections.append(block)

    for key, title in (
        ("expenditure", "Expenditure"),
        ("rm", "Repairs and maintenance"),
        ("personnel", "Personnel"),
        ("tax", "Tax"),
        ("projects", "Special projects"),
    ):
        lines = []
        for r in s.get(key) or []:
            extra = ""
            if key == "tax" and abs(float(r.get("yearly") or 0)) < 0.5:
                other = other_income_yearly(state)
                if other <= 50000:
                    extra = f"Other income budgeted is {money(other)}. The first R 50,000.00 is free, so no tax is budgeted."
            lines.append(_one(state, r, _cost_where(state, r), extra))
        intros = {
            "Expenditure": (
                "The everyday bills. Not repairs, not wages. "
                "Yellow is next year. If a line is inside the levy, owners pay it there. If it says the invoice, it is extra and not in the levy."
            ),
            "Repairs and maintenance": (
                "Things that broke, or might. Yellow is next year. The jar pays a repair only when the line says so."
            ),
            "Personnel": (
                "The people who keep the place standing. Owners pay this inside the levy."
            ),
            "Tax": (
                "Tax on interest and other income, not on the levies. The first R 50,000.00 is free. Levies are not the taxman's snack."
            ),
            "Special projects": (
                "Jobs that cannot wait. They sit on this sheet, inside the ordinary levy, not in the jar and not on the 10-year plan. "
                "Yellow is the amount. Change it and the levy moves. A job that can wait stays on the reserve sheet. Do not pay for it twice."
            ),
        }
        block = _section(title, lines, intros.get(title, ""))
        if block:
            sections.append(block)

    fixed_lines = []
    for r in s.get("fixed") or []:
        fixed_lines.append(_one(
            state, r,
            "Same amount for each owner, on the invoice. Not inside the ordinary levy.",
        ))
    block = _section(
        "On the invoice, not in the levy",
        fixed_lines,
        "Same rand for every owner, on the invoice, on top of the levy. "
        "Not inside the ordinary levy. The cost stays on the books so we can still see what we pay.",
    )
    if block:
        sections.append(block)

    if state.get("has_master_hoa"):
        hoa = []
        for r in (s.get("hoa_income") or []) + (s.get("hoa_expense") or []):
            hoa.append(_one(state, r, "This is the other estate. It is not inside our ordinary levy."))
        block = _section(
            "Other estate",
            hoa,
            "This belongs to the other estate. It passes through. It is not our grocery run and we do not spend it.",
        )
        if block:
            sections.append(block)

    reserve_lines = []
    opening = float(state.get("reserve_balance") or 0)
    contrib = reserve_contribution(state)
    last_contrib = 0.0
    for r in s.get("levy") or []:
        if family(r.get("desc") or "") == "reserve":
            last_contrib = float(r.get("actual") or 0)
    reserve_lines.append({
        "name": "Already in the bank",
        "last": "",
        "budget": money(opening),
        "change": "Do not add the contribution into this",
        "headline": money(opening),
        "tone": "same",
        "impact": 0,
        "where": "Reserve bank account",
        "say": f"The opening balance is {money(opening)}. That is the reserve bank on the first day of the year in the Actual column, not the year-end closing and not today's balance. Do not add that year's contribution into it.",
    })
    reserve_lines.append({
        "name": "This year’s contribution",
        "last": money(last_contrib),
        "budget": money(contrib),
        "change": _move_words(last_contrib, contrib),
        "headline": (
            f"{money(contrib - last_contrib)} more." if contrib > last_contrib + 0.5
            else f"{money(last_contrib - contrib)} less." if last_contrib > contrib + 0.5
            else "Same as last year."
        ),
        "tone": "up" if contrib > last_contrib + 0.5 else "down" if last_contrib > contrib + 0.5 else "same",
        "impact": abs(contrib - last_contrib),
        "where": "Own line on the invoice" if not reserve_inside_levy(state) else "Inside the ordinary levy",
        "say": _say(
            "The reserve contribution",
            last_contrib,
            contrib,
            "Not inside the ordinary levy. Its own line on the invoice." if not reserve_inside_levy(state) else "Inside the ordinary levy.",
        ),
    })
    plan_from_levy = bool(state.get("special_in_ordinary"))
    plan_where = "Paid from the ordinary levy." if plan_from_levy else "Comes out of the reserve, not the ordinary levy."
    for r in s.get("special") or []:
        if not _line_alive(r) and float(r.get("this_budget") or 0) < 0.5:
            continue
        actual = float(r.get("actual") or 0)
        this_plan = float(r.get("this_budget") or 0)
        yearly = float(r.get("yearly") or 0)
        _fy_start, fy_end = financial_year_pair(state)
        shown_year = this_plan if fy_end <= NOW_YEAR else yearly
        if actual < 0.5 and shown_year < 0.5 and this_plan < 0.5:
            continue
        extra = ""
        if actual > 0.5 and shown_year > 0.5:
            extra = "Spent in the actual year, and it is on the budget you are preparing."
        elif actual > 0.5:
            extra = "Spent in the actual year. Not on the budget you are preparing."
        elif shown_year > 0.5:
            extra = "Not spent in the actual year. It is on the budget you are preparing."
        elif this_plan > 0.5:
            extra = "Budgeted in the actual year. Not spent, and not on the new budget."
        shown = dict(r)
        shown["yearly"] = shown_year
        line = _one(state, shown, plan_where, extra)
        if line:
            reserve_lines.append(line)
    if reserve_lines:
        sections.append({
            "title": "Reserve fund budget",
            "lines": reserve_lines,
            "intro": (
                "The jar for the big jobs. Not the monthly grocery run. "
                "Spent is what was already paid. A budget with nothing spent is not taken off. "
                + (
                    f"The {budget_year_label(state)} column takes off that year's jobs."
                )
                + " The opening is the first morning of the actual year, not today's bank app. Do not pour that year's contribution or interest into that opening figure."
            ),
        })

    close = (
        "Only the yellow numbers may change. Leave the yellow rand to keep the true increase. "
        "Type 0 on the agreed increase if the levy must stay exactly where it is. "
        "A smaller yellow rand does not shrink a bill. The meeting must name the bill that comes down, or say the jar pays it. "
        "The pink number is the gap. It is not added again. White cells are the calculator. Sit on your hands."
    )
    movers = []
    for sec in sections:
        if sec["title"] not in ("Municipal charges", "Expenditure", "Repairs and maintenance", "Personnel", "Tax", "Special projects"):
            continue
        for line in sec["lines"]:
            if float(line.get("impact") or 0) < 500:
                continue
            if line["name"].startswith("City bill"):
                continue
            movers.append(line)
    movers.sort(key=lambda x: float(x.get("impact") or 0), reverse=True)
    if "less" in diff_words:
        banner = f"Owners pay {diff_words}."
    elif "more" in diff_words:
        banner = f"Owners pay {diff_words}."
    else:
        banner = "Owners pay the same as now."
    return {
        "name": name,
        "year": year,
        "now": money(current_m),
        "new": money(new_m),
        "year_now": money(current_m * 12),
        "year_new": money(approved),
        "diff": diff_words,
        "banner": banner,
        "why": _levy_story(state, current_m),
        "remember": [
            {"name": x["name"], "headline": x.get("headline") or x.get("change") or "", "tone": x.get("tone") or "same"}
            for x in movers[:3]
        ],
        "show_pct": bool(state.get("show_pct")),
        "show_levy_pct": bool(state.get("show_levy_pct")),
        "costs_year": money(ordinary_total(state)),
        "costs_month": money(ordinary_total(state) / 12.0),
        "sections": sections,
        "close": close,
        "grids": _pr_grids(state, approved, current_m),
        "use_this_plan": budget_calendar_year(state) <= NOW_YEAR,
    }


def pr_slides(pack: dict) -> list:
    """A sit-beside walk of the workbook: budget, then reserve, then the PQ sheet."""
    why = pack.get("why") or {}
    inside = bool(why.get("inside"))
    reserve_where = (
        "It is inside the one levy owners pay. It is not a line under Levy Income. The PQ still shows the two parts."
        if inside else
        "It is not inside the ordinary levy. Changing this yellow rand does not change the levy. It changes the reserve sheet and the reserve column on the PQ."
    )

    def guide(sheet, title, lead, steps, say="", pic=""):
        return {"kind": "guide", "sheet": sheet, "title": title, "lead": lead, "steps": steps, "say": say, "pic": pic}

    slides = [
        {"kind": "title", "name": pack["name"], "year": pack.get("year") or "", "pic": "welcome"},
        guide(
            "The tour",
            "Three stops. Do not wander off.",
            "Excel can stay closed. The sheets are on these slides. We open Excel only at the end, to type the yellow number the meeting agreed.",
            [
                {"where": "1. The grocery run", "do": "BUDGET. What it costs, then what owners pay", "why": "Start at the yellow box at the top. That is the only levy number the meeting has to agree."},
                {"where": "2. The jar", "do": "RESERVE. Savings for the big jobs", "why": "Money already in the bank, what owners add this year, and the jobs the plan pays. Not the monthly levy. Its own percentage."},
                {"where": "3. The front doors", "do": "PQ. One envelope per unit", "why": "The sheet does the sums from the yellow number. Nobody types a unit by hand."},
            ],
            pic="welcome",
        ),
        guide(
            "Colours",
            "Four colours. One of them is the pen.",
            "If it is not yellow, sit on your hands. The sheet does the rest, and it is better at sums than we are.",
            [
                {"where": "Yellow", "do": "The only pen in the room", "why": "The agreed levy, the agreed reserve, and a bill only if the meeting changes that bill."},
                {"where": "White", "do": "The calculator. It has opinions.", "why": "Leave it. It moves when a yellow number moves."},
                {"where": "Pink", "do": "The sheet clearing its throat", "why": "A gap or a hole. Read it. Do not add it. Do not type on it."},
                {"where": "Pale blue", "do": "Already added up", "why": "Typing a total would count it twice. Please don't."},
            ],
            pic="pencil",
        ),
        guide(
            "BUDGET sheet",
            "Stop scrolling. The vote is at the top.",
            "Everything under this box is the shopping list. This box is the decision.",
            [
                {"where": "Required Annual Levy", "do": "White. The bills, added up.", "why": f"That is {pack.get('costs_year') or 'the yearly total'} for the year, {pack.get('costs_month') or 'the monthly total'} a month. Not the levy until the meeting agrees it."},
                {"where": "Required Increase in Levies", "do": "White. How much more the bills need.", "why": "More rands than owners pay now. Not last year's cash in the bank."},
                {"where": "Agreed increase", "do": "Yellow. This is the pen.", "why": "If the meeting chose a %, this cell is that %. Otherwise it is the rand. Type 0 if the levy must stay put."},
                {"where": "Total Annual Levy for the Complex", "do": "White. What they pay now, plus the yellow rand.", "why": "Type 0 and every unit on the PQ stays the same."},
                {"where": "Ordinary levy increase", "do": "The grocery-run percentage only.", "why": "It follows the yellow rand. It does not include the reserve. The jar has its own percentage on the Reserve sheet. Never add the two."},
                {"where": "Above zero means costs remain higher", "do": "Pink. A warning, not a second bill.", "why": "Above zero, the bills are still bigger than the levy. Below zero, the bills dropped and the levy was not cut."},
            ],
            "A smaller yellow rand does not shrink a bill. It only changes what owners pay. If it is short, name the bill that comes down, or say the jar pays it.",
            pic="pencil",
        ),
        guide(
            "RESERVE sheet",
            "Different shelf. Different percentage.",
            "The jar is not on the grocery sheet. The yellow agreed reserve is at the top of RESERVE.",
            [
                {"where": "Last year’s contribution", "do": "Locked. Hands off.", "why": "What owners paid into the jar in the actual year. Change it on the Reserve fund tab, not here."},
                {"where": "Opening reserve balance", "do": "Locked. The first morning of that year.", "why": "Not the year-end closing, and not today's bank app. Change it on the Reserve fund tab."},
                {"where": "Agreed reserve", "do": "Yellow. The only pen on this page.", "why": "If the meeting chose a %, this cell is that % of last year’s ordinary levy. Otherwise it is the rand. " + reserve_where},
                {"where": "Reserve increase", "do": "Above the meeting block. White.", "why": "This year’s jar compared with last year’s contribution. This page only. Not added to the ordinary levy percentage."},
            ],
            pic="split",
        ),
    ]
    levy_grid = (pack.get("grids") or {}).get("levy") or {}
    if levy_grid.get("rows"):
        slides.append({"kind": "grid", "sheet": "BUDGET sheet", "title": "The top of the budget", "lead": "This is the sheet. Yellow is where the meeting types. Excel does not have to be open.", "pic": "pencil", **levy_grid})
    slides.append({
        "kind": "number",
        "now": pack["now"],
        "new": pack["new"],
        "banner": pack.get("banner") or pack.get("diff") or "",
        "year_now": pack.get("year_now") or "",
        "year_new": pack.get("year_new") or "",
        "pic": "split",
    })
    if why.get("say"):
        slides.append({"kind": "why", "pic": "split", **{k: why[k] for k in ("inside", "now", "costs", "reserve", "levy", "say")}})
    if why.get("shifts"):
        slides.append({"kind": "shifts", "pic": "spend", "items": why["shifts"]})
    slides.append(guide(
        "BUDGET sheet",
        "Now the shopping list. One aisle at a time.",
        "Same order as the sheet. Last year is what already happened. Yellow is next year. Each month is that yellow number divided by 12, not a second charge.",
        [
            {"where": "Last year", "do": "What already happened", "why": "On the sheet this column is called Actual."},
            {"where": "Next year", "do": "Yellow, if the meeting changes that bill", "why": "On the sheet this column is called Budgeted Yearly. Leave it unless that bill must change."},
            {"where": "Each month", "do": "Next year divided by 12", "why": "Not a second charge."},
            {"where": "A note", "do": "Why the line moved", "why": "Read the note before you change the yellow amount."},
            {"where": "Special projects", "do": "Jobs that cannot wait", "why": "Still on this Budget sheet, after tax. Inside the ordinary levy. Not the reserve. Not the 10-year plan. A blank line is on the sheet so the meeting can add a job. Zero does not change the levy until they type a rand."},
        ],
        "One line at a time. What it is, what it was, what it will be. If a line says it is not in the levy, do not sneak it back in.",
        pic="levy",
    ))
    reserve_done = False
    for sec in pack["sections"]:
        is_reserve = sec["title"] == "Reserve fund budget"
        if is_reserve and not reserve_done:
            reserve_done = True
            slides.append(guide(
                "RESERVE sheet",
                "The jar, properly. Not the grocery run.",
                "Opening, what goes in, interest, what the plan takes out, and what is left.",
                [
                    {"where": "Opening reserve balance", "do": "Locked. Do not type on it.", "why": "The reserve bank balance on the first day of the actual year. Not the year-end closing, and not today's balance. Change it on the Reserve fund tab."},
                    {"where": "Reserve contributions", "do": "The budget column follows the yellow agreed reserve.", "why": reserve_where},
                    {"where": "Interest received", "do": "White. It follows Other Income.", "why": "Bank and investment interest earned in that year. It is added to the reserve. It is not interest on arrears, and it is not already inside the opening balance. Leave Lowers the levy off."},
                    {"where": "Maintenance plan", "do": "White. Leave it.", "why": "The actual year is the sum of Spent. The budget year is the sum of that year’s plan. One line, such as staircases, is not the total. Bank charges are not on this sheet."},
                    {"where": "Closing reserve balance", "do": "White. Leave it.", "why": "Actual year is opening, plus what was collected, plus interest, minus what was spent. The budget column starts from that figure and then subtracts the plan."},
                    {"where": "Overspent", "do": "Pink, only if it is above zero.", "why": "The hole. It is not added to the levy. Read it, do not type it."},
                ],
                "Then the jobs. First the actual year: what was budgeted, what was spent, and over or under. Under that, the yellow plan for the year you are budgeting. The meeting can change those yellow amounts. The closing takes off what was spent, not what was only hoped for.",
                pic="reserve",
            ))
            reserve_grid = (pack.get("grids") or {}).get("reserve") or {}
            if reserve_grid.get("rows"):
                slides.append({"kind": "grid", "sheet": "RESERVE sheet", "title": "The top of the reserve sheet", "lead": "Same rows as the Excel sheet. You do not need the file open.", "pic": "reserve", **reserve_grid})
        if sec["title"] == "Special projects":
            slides.append(guide(
                "BUDGET sheet",
                "Jobs that cannot wait. Still on the grocery sheet.",
                "After tax. Inside the ordinary levy. Not the jar. Not the 10-year plan.",
                [
                    {"where": "What it is", "do": "A job that must be done this year.", "why": "A gate motor, a pump, a repair that cannot wait. Not a saving for later."},
                    {"where": "Where the money comes from", "do": "The ordinary levy.", "why": "Owners pay it in the levy. It is not taken off the reserve."},
                    {"where": "Yellow", "do": "The name and Budgeted yearly.", "why": "A blank line is there so the meeting can add a job. Type the name and the rand. The levy moves when the rand is not zero. Leave it at zero if the job is not agreed."},
                    {"where": "Not this block", "do": "The 10-year plan.", "why": "A job for a later year stays on the RESERVE sheet. Do not add the same job here as well."},
                ],
                "Part of the grocery run, not the jar. If it can wait, it belongs on the 10-year plan. Do not pay for the same job twice.",
                pic="projects",
            ))
        slides.append({
            "kind": "section",
            "title": sec["title"],
            "count": len(sec["lines"]),
            "reserve": is_reserve,
            "pic": {
                "Levy income": "levy",
                "Other income": "other",
                "Recovery income": "recover",
                "Municipal charges": "muni",
                "Expenditure": "spend",
                "Repairs and maintenance": "repairs",
                "Personnel": "people",
                "Tax": "tax",
                "Special projects": "projects",
                "On the invoice, not in the levy": "doors",
                "Other estate": "doors",
                "Reserve fund budget": "reserve",
            }.get(sec["title"], ""),
            "say": sec.get("intro") or "",
            "rows": [
                {
                    "name": line.get("name") or "",
                    "gl": line.get("gl") or "",
                    "last": line.get("last") or "",
                    "pct": line.get("pct") or "",
                    "budget": line.get("budget") or "",
                    "monthly": line.get("monthly") or "",
                    "note": line.get("note") or "",
                    "subs": line.get("subs") or [],
                }
                for line in sec["lines"]
            ],
        })
        for line in sec["lines"]:
            slides.append({
                "kind": "line",
                "section": sec["title"],
                "reserve": is_reserve,
                "name": line.get("name") or "",
                "gl": line.get("gl") or "",
                "headline": line.get("headline") or line.get("change") or "",
                "tone": line.get("tone") or "same",
                "last": line.get("last") or "",
                "budget": line.get("budget") or "",
                "monthly": line.get("monthly") or "",
                "pct": line.get("pct") or "",
                "note": line.get("note") or "",
                "subs": line.get("subs") or [],
                "where": line.get("where") or "",
                "say": line.get("say") or "",
                "pic": {
                    "Levy income": "levy",
                    "Other income": "other",
                    "Recovery income": "recover",
                    "Municipal charges": "muni",
                    "Expenditure": "spend",
                    "Repairs and maintenance": "repairs",
                    "Personnel": "people",
                    "Tax": "tax",
                    "Special projects": "projects",
                    "On the invoice, not in the levy": "doors",
                    "Other estate": "doors",
                    "Reserve fund budget": "reserve",
                }.get(sec["title"], ""),
            })
    pq_steps = [
        {"where": "Pay now", "do": "White. Leave it.", "why": "What this unit pays today for the ordinary levy. It comes from the current levy on the left, shared by PQ. It is not last year’s cash in the bank."},
    ]
    if inside:
        pq_steps += [
            {"where": "Ordinary levy", "do": "White. Leave it.", "why": "This unit’s share of the running costs. It is part of the one levy, not a second charge."},
            {"where": "Reserve fund", "do": "White. Leave it.", "why": "The reserve that sits inside that same levy. There is no extra reserve line on the invoice."},
            {"where": "Will pay this year", "do": "White. Leave it.", "why": "Ordinary levy plus reserve. That is the one amount on the invoice. It follows the yellow rand."},
        ]
    else:
        pq_steps += [
            {"where": "Will pay this year", "do": "White. Leave it.", "why": "The new ordinary levy for this unit. If the yellow increase is 0, it is the same as Pay now."},
            {"where": "Reserve fund", "do": "Its own column, if they pay one.", "why": "Not inside the levy. It follows the yellow reserve amount. Owners see it as its own line."},
        ]
    pq_steps.append({"where": "Levy change", "do": "White. Leave it.", "why": "Will pay this year minus Pay now. Ordinary levy only. Say this number when they ask how much the levy itself moved."})
    pq_steps.append({"where": "Reserve change", "do": "White. Leave it.", "why": "This year’s reserve minus last year’s reserve, for this unit. If the reserve did not change, it is zero."})
    pq_steps.append({"where": "Total change", "do": "White. Leave it.", "why": "Levy change plus reserve change. This is how much more, or less, the unit pays for both. It is not added again into the invoice Total."})
    pq_steps.append({"where": "CSOS and the Total", "do": "White. Leave them.", "why": "CSOS is 2% of (the levy minus R500), never more than R40. The Total is the bill: levy, reserve, CSOS and any fixed charge. Do not type a unit."})
    slides.append(guide(
        "PQ sheet",
        "One front door at a time",
        "One row is one home. Nothing here is typed. Pay now, will pay, the changes, then the bill. The percentages are not on this page.",
        pq_steps,
        "The levy change is the grocery run only. The reserve change is the jar only. Total change adds those rands. It is not a percentage, and it is not added again into the bill on the right.",
        pic="doors",
    ))
    pq_grid = (pack.get("grids") or {}).get("pq") or {}
    if pq_grid.get("rows"):
        slides.append({
            "kind": "grid",
            "sheet": "PQ sheet",
            "title": "What each unit pays",
            "lead": "Every unit is on this slide. Scroll if you need to. Nothing here is typed. It follows the yellow rand.",
            "pic": "doors",
            **pq_grid,
        })
    slides.append({"kind": "close", "say": pack.get("close") or "", "pic": "done"})
    return slides


def pr_pack_html(pack: dict) -> str:
    import base64
    logo = ""
    path = Path(__file__).parent / "domus_logo.jpeg"
    if path.exists():
        logo = "data:image/jpeg;base64," + base64.b64encode(path.read_bytes()).decode("ascii")
    pics = {}
    art = Path(__file__).parent / "pr_art"
    if art.exists():
        for pic in sorted(art.glob("*.jpg")):
            pics[pic.stem] = "data:image/jpeg;base64," + base64.b64encode(pic.read_bytes()).decode("ascii")
    payload = json.dumps(pr_slides(pack), ensure_ascii=False)
    pics_json = json.dumps(pics)
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>Notes for the PR</title>
<style>
  html,body {{ margin:0; height:100%; background:#101614; color:#1a1a1a;
    font-family: Calibri, "Segoe UI", sans-serif; }}
  .deck {{ height:100%; display:flex; flex-direction:column; }}
  #stage {{ flex:1; min-height:0; padding:18px 18px 0; }}
  .slide {{ height:100%; background:#fff; position:relative; box-sizing:border-box;
    padding:36px 48px 28px 56px; display:flex; flex-direction:column; overflow:auto; }}
  .bar {{ position:absolute; left:0; top:0; bottom:0; width:12px; background:#7eebc8; }}
  .bar.up {{ background:#0d6b45; }}
  .bar.down {{ background:#9a3412; }}
  .top {{ display:flex; justify-content:space-between; align-items:flex-start; gap:16px; }}
  .kicker {{ letter-spacing:.16em; text-transform:uppercase; color:#5c6562; font-size:13px; font-weight:700; margin:0; }}
  img.logo {{ height:52px; }}
  h1 {{ font-size:46px; line-height:1.05; margin:14px 0 8px; font-weight:750; }}
  .sub {{ color:#5c6562; font-size:20px; margin:0; }}
  .banner {{ font-size:40px; font-weight:750; line-height:1.15; margin:8px 0 18px; }}
  .banner.up {{ color:#0d6b45; }}
  .banner.down {{ color:#9a3412; }}
  .nums {{ display:flex; gap:14px; margin-top:8px; }}
  .num {{ flex:1; background:#f3fbf7; padding:16px 18px; }}
  .num span {{ display:block; font-size:12px; letter-spacing:.08em; text-transform:uppercase; color:#5c6562; }}
  .num strong {{ display:block; font-size:28px; margin-top:6px; }}
  .explain {{ background:#f3fbf7; padding:14px 16px; font-size:20px; line-height:1.45; margin:8px 0 12px; }}
  .explain b {{ display:block; font-size:12px; letter-spacing:.1em; text-transform:uppercase; color:#0d6b45; margin-bottom:6px; }}
  .say, .explain {{ background:#f3fbf7; padding:14px 16px; font-size:20px; line-height:1.45; margin:8px 0 12px; }}
  .say b, .explain b {{ display:block; font-size:12px; letter-spacing:.1em; text-transform:uppercase; color:#0d6b45; margin-bottom:6px; }}
  .where {{ color:#5c6562; font-size:16px; margin:6px 0 0; }}
  h1.line {{ font-size:32px; margin-bottom:0; }}
  .banner.line {{ font-size:28px; margin:4px 0 8px; }}
  .sheet {{ overflow:auto; margin-top:8px; }}
  table {{ border-collapse:collapse; width:100%; font-size:14px; }}
  th {{ background:#1f4e79; color:#fff; text-align:left; padding:6px 8px; font-size:11px; letter-spacing:.04em; }}
  td {{ border:1px solid #d9d2c6; padding:6px 8px; vertical-align:top; }}
  td.num {{ text-align:right; white-space:nowrap; }}
  td.yellow, th.yellow {{ background:#ffe58a; color:#1a1a1a; }}
  tr.hot td {{ background:#e7f2ea; }}
  tr.hot td.yellow {{ background:#ffe58a; font-weight:700; }}
  tr.sub td {{ color:#666; font-style:italic; font-size:12px; background:#fafafa; }}
  .key {{ color:#5c6562; font-size:15px; margin:8px 0 0; }}
  .nav {{ display:flex; align-items:center; justify-content:space-between; color:#d7ebe3; padding:10px 18px 14px; font-size:14px; }}
  button {{ background:#7eebc8; color:#10211b; border:0; padding:8px 16px; font-weight:700; cursor:pointer; font-size:15px; }}
  button.ghost {{ background:transparent; color:#d7ebe3; }}
  .progress {{ height:4px; background:#24302b; }}
  .progress i {{ display:block; height:100%; background:#7eebc8; }}
  .hero {{ width:100%; height:auto; max-height:210px; object-fit:contain; object-position:center; background:#f7f3ea; border-radius:16px; margin:8px 0 12px; display:block; }}
  .hero.slim {{ max-height: 140px; margin-bottom: 8px; }}
  .hostbit {{ width:128px; height:78px; object-fit:contain; object-position:center; border-radius:12px; float:right; margin:0 0 8px 12px; background:#f7f3ea; border:3px solid #7eebc8; }}
</style></head>
<body>
<div class="deck">
  <div id="stage"></div>
  <div class="progress"><i id="bar"></i></div>
  <div class="nav">
    <span id="count"></span>
    <span>
      <button class="ghost" id="prev" type="button">Back</button>
      <button id="next" type="button">Next</button>
    </span>
  </div>
</div>
<script>
const SLIDES = {payload};
const PICS = {pics_json};
const SHOW_PCT = {"true" if pack.get("show_pct") else "false"};
const LOGO = {json.dumps(logo)};
let i = 0;
const stage = document.getElementById("stage");
function node(tag, cls, text) {{
  const n = document.createElement(tag);
  if (cls) n.className = cls;
  if (text != null) n.textContent = text;
  return n;
}}
function gridTable(s) {{
  const wrap = node("div", "sheet");
  const table = document.createElement("table");
  const head = document.createElement("tr");
  (s.headers || []).forEach(function(lab) {{
    const th = document.createElement("th");
    th.textContent = lab || "";
    head.appendChild(th);
  }});
  table.appendChild(head);
  (s.rows || []).forEach(function(row) {{
    const tr = document.createElement("tr");
    (row.cells || []).forEach(function(cell) {{
      const td = document.createElement("td");
      td.textContent = cell.t || "";
      let cls = "";
      if (cell.num) cls += " num";
      if (cell.yellow) cls += " yellow";
      td.className = cls.trim();
      if (cell.pink) td.style.background = "#f4cccc";
      tr.appendChild(td);
    }});
    table.appendChild(tr);
  }});
  wrap.appendChild(table);
  return wrap;
}}
function sheetTable(rows, reserve, highlight) {{
  const wrap = node("div", "sheet");
  const table = document.createElement("table");
  const head = document.createElement("tr");
  const labels = reserve
    ? ["What", "Account no.", "Already spent", "Next year", "Each month", "Note"]
    : ["What", "Account no.", "Last year"].concat(SHOW_PCT ? ["Up or down"] : []).concat(["Next year", "Each month", "Note"]);
  labels.forEach(function(lab) {{
    const th = document.createElement("th");
    th.textContent = lab;
    if (lab === "Next year") th.className = "yellow";
    head.appendChild(th);
  }});
  table.appendChild(head);
  function addRow(row, sub) {{
    const tr = document.createElement("tr");
    if (!sub && highlight && row.name === highlight) tr.className = "hot";
    if (sub) tr.className = "sub";
    function td(text, cls) {{
      const c = document.createElement("td");
      c.textContent = text || "";
      if (cls) c.className = cls;
      tr.appendChild(c);
    }}
    td(sub ? row.name : row.name, sub ? "desc" : "desc");
    td(sub ? "" : row.gl);
    td(sub ? row.actual : row.last, "num");
    if (!reserve && SHOW_PCT) td(sub ? "" : row.pct, "num");
    td(sub ? row.yearly : row.budget, "num yellow");
    td(sub ? "" : row.monthly, "num");
    td(sub ? "Already inside the line above" : row.note, "note");
    table.appendChild(tr);
  }}
  (rows || []).forEach(function(row) {{
    addRow(row, false);
    (row.subs || []).forEach(function(sub) {{ addRow(sub, true); }});
  }});
  wrap.appendChild(table);
  return wrap;
}}
function hero(name, slim) {{
  if (!name || !PICS[name]) return null;
  const img = document.createElement("img");
  img.className = slim ? "hero slim" : "hero";
  img.alt = "";
  img.src = PICS[name];
  return img;
}}
function hostBit(box) {{
  if (!PICS.host) return;
  const img = document.createElement("img");
  img.className = "hostbit";
  img.alt = "";
  img.src = PICS.host;
  box.insertBefore(img, box.firstChild);
}}
function render() {{
  const s = SLIDES[i];
  stage.replaceChildren();
  const slide = node("section", "slide");
  slide.appendChild(node("div", "bar " + (s.tone || "")));
  const top = node("div", "top");
  const kick = node("p", "kicker",
    s.kind === "guide" ? (s.sheet || "With you") :
    s.kind === "grid" ? (s.sheet || "The sheet") :
    s.kind === "title" ? "Notes for the PR" :
    s.kind === "number" ? "Start here" :
    s.kind === "remember" ? "Remember these" :
    s.kind === "section" ? "Next" :
    s.kind === "close" ? "If they say the levy is too high" :
    (s.section || ""));
  top.appendChild(kick);
  if (LOGO) {{
    const img = document.createElement("img");
    img.className = "logo";
    img.alt = "Domus";
    img.src = LOGO;
    top.appendChild(img);
  }}
  slide.appendChild(top);
  if (s.kind === "title") {{
    slide.appendChild(node("h1", "", s.name || "This complex"));
    if (s.year) slide.appendChild(node("p", "sub", s.year));
    const pic = hero(s.pic || "welcome");
    if (pic) slide.appendChild(pic);
    const say = node("div", "say");
    say.appendChild(node("b", "", "Pull up a chair"));
    say.appendChild(document.createTextNode("This is the budget, and nobody has to pretend they love spreadsheets. Three stops. By the last one you will know what owners pay, why it moved, and the one number you may touch. It is yellow. Everything else, sit on your hands."));
    slide.appendChild(say);
  }} else if (s.kind === "guide") {{
    slide.appendChild(node("h1", "", s.title || ""));
    if (s.lead) slide.appendChild(node("p", "sub", s.lead));
    const pic = hero(s.pic);
    if (pic) slide.appendChild(pic);
    (s.steps || []).forEach(function(step) {{
      const box = node("div", "num");
      box.style.marginTop = "10px";
      box.appendChild(node("span", "", step.where || ""));
      box.appendChild(node("strong", "", step.do || ""));
      if (step.why) box.appendChild(node("p", "key", step.why));
      slide.appendChild(box);
    }});
    if (s.say) {{
      const say = node("div", "say");
      say.appendChild(node("b", "", "The bit to remember"));
      say.appendChild(document.createTextNode(s.say));
      slide.appendChild(say);
    }}
  }} else if (s.kind === "grid") {{
    const h = node("h1", "", s.title || "The sheet");
    h.style.fontSize = "32px";
    slide.appendChild(h);
    if (s.lead) slide.appendChild(node("p", "sub", s.lead));
    const gpic = hero(s.pic, true);
    if (gpic) slide.appendChild(gpic);
    slide.appendChild(gridTable(s));
  }} else if (s.kind === "read") {{
    slide.appendChild(node("h1", "", "How to read a line"));
    const nums = node("div", "nums");
    [["Last year", "What already happened"], ["Next year", "What we need. This box is yellow."], ["Each month", "Next year, divided by 12. Not a second charge."]].forEach(function(pair) {{
      const box = node("div", "num");
      box.appendChild(node("span", "", pair[0]));
      box.appendChild(node("strong", "", pair[1]));
      nums.appendChild(box);
    }});
    slide.appendChild(nums);
    const say = node("div", "say");
    say.appendChild(node("b", "", "Only one number changes"));
    say.appendChild(document.createTextNode("In the meeting, only the yellow number may be typed over. Everything else is worked out. A lower yellow number does not make the bill smaller. Something else has to come down."));
    slide.appendChild(say);
  }} else if (s.kind === "number") {{
    const b = node("div", "banner " + (String(s.banner).includes("less") ? "down" : String(s.banner).includes("more") ? "up" : ""), s.banner);
    slide.appendChild(b);
    const npic = hero(s.pic || "split");
    if (npic) slide.appendChild(npic);
    const nums = node("div", "nums");
    [["Owners pay now", s.now + " a month"], ["This budget asks", s.new + " a month"], ["For the year", s.year_new]].forEach(function(pair) {{
      const box = node("div", "num");
      box.appendChild(node("span", "", pair[0]));
      box.appendChild(node("strong", "", pair[1]));
      nums.appendChild(box);
    }});
    slide.appendChild(nums);
    const say = node("div", "say");
    say.appendChild(node("b", "", "The bit to remember"));
    say.appendChild(document.createTextNode("This is the ordinary levy only. The jar has its own percentage, on its own sheet. We do not stir them into one soup."));
    slide.appendChild(say);
  }} else if (s.kind === "why") {{
    slide.appendChild(node("h1", "", s.inside ? "Two stories. One levy." : "The grocery run and the jar"));
    const wpic = hero(s.pic || "split");
    if (wpic) slide.appendChild(wpic);
    const nums = node("div", "nums");
    const boxes = s.inside
      ? [["Running costs", s.costs + " a month"], ["Reserve inside the levy", s.reserve + " a month"], ["Owners are asked", s.levy + " a month"]]
      : [["Owners pay now", s.now + " a month"], ["Running costs", s.costs + " a month"], ["Reserve, its own line", "Not in this levy"]];
    boxes.forEach(function(pair) {{
      const box = node("div", "num");
      box.appendChild(node("span", "", pair[0]));
      box.appendChild(node("strong", "", pair[1]));
      nums.appendChild(box);
    }});
    slide.appendChild(nums);
    const say = node("div", "say");
    say.appendChild(node("b", "", "The bit to remember"));
    say.appendChild(document.createTextNode(s.say || ""));
    slide.appendChild(say);
  }} else if (s.kind === "shifts") {{
    slide.appendChild(node("h1", "", "The plot twists"));
    const spic = hero(s.pic, true);
    if (spic) slide.appendChild(spic);
    slide.appendChild(node("p", "sub", "A jump usually has a saving standing next to it. Read them as a pair, or the story is only half true."));
    (s.items || []).forEach(function(it) {{
      const box = node("div", "num");
      box.style.marginTop = "10px";
      box.appendChild(node("span", "", it.name));
      const h = node("strong", "", it.words);
      h.style.color = it.tone === "down" ? "#9a3412" : "#0d6b45";
      box.appendChild(h);
      slide.appendChild(box);
    }});
  }} else if (s.kind === "remember") {{
    slide.appendChild(node("h1", "", "The lines that moved the most"));
    (s.items || []).forEach(function(it) {{
      const box = node("div", "num");
      box.style.marginTop = "12px";
      box.appendChild(node("span", "", it.name));
      const h = node("strong", it.tone || "", it.headline);
      if (it.tone === "up") h.style.color = "#0d6b45";
      if (it.tone === "down") h.style.color = "#9a3412";
      box.appendChild(h);
      slide.appendChild(box);
    }});
  }} else if (s.kind === "section") {{
    slide.appendChild(node("h1", "", s.title));
    const spic = hero(s.pic);
    if (spic) slide.appendChild(spic);
    if (s.say) {{
      const say = node("div", "explain");
      say.appendChild(node("b", "", "In one breath"));
      say.appendChild(document.createTextNode(s.say.replace(/^Say this\\.\\s*/, "")));
      slide.appendChild(say);
    }}
    slide.appendChild(sheetTable(s.rows || [], s.reserve, ""));
    slide.appendChild(node("p", "key", "Last year is what already happened. Yellow is next year. Each month is that yellow number divided by 12. It is not added again."));
  }} else if (s.kind === "close") {{
    const pic = hero(s.pic || "done");
    if (pic) slide.appendChild(pic);
    slide.appendChild(node("h1", "", "You made it. One rule."));
    const say = node("div", "say");
    say.appendChild(node("b", "", "The bit to remember"));
    say.appendChild(document.createTextNode(s.say || ""));
    slide.appendChild(say);
  }} else {{
    slide.appendChild(node("h1", "line", s.name));
    const lpic = hero(s.pic, true);
    if (lpic) slide.appendChild(lpic);
    slide.appendChild(node("div", "banner line " + (s.tone || ""), s.headline || ""));
    const say = node("div", "say");
    hostBit(say);
    say.appendChild(node("b", "", "The bit to remember"));
    say.appendChild(document.createTextNode(s.say || ""));
    slide.appendChild(say);
    slide.appendChild(sheetTable([s], s.reserve, s.name));
    slide.appendChild(node("p", "key", "Last year is what already happened. Yellow is next year. Each month is that yellow number divided by 12."));
  }}
  stage.appendChild(slide);
  document.getElementById("count").textContent = (i + 1) + " of " + SLIDES.length;
  document.getElementById("bar").style.width = ((i + 1) / SLIDES.length * 100) + "%";
  document.getElementById("next").textContent = i === SLIDES.length - 1 ? "That's the tour" : "Keep going";
}}
function go(n) {{ i = Math.max(0, Math.min(SLIDES.length - 1, n)); render(); }}
document.getElementById("next").onclick = function(e) {{ e.stopPropagation(); go(i + 1); }};
document.getElementById("prev").onclick = function(e) {{ e.stopPropagation(); go(i - 1); }};
stage.addEventListener("click", function() {{ go(i + 1); }});
document.addEventListener("keydown", function(e) {{
  if (e.key === "ArrowRight" || e.key === " ") {{ e.preventDefault(); go(i + 1); }}
  if (e.key === "ArrowLeft") go(i - 1);
}});
render();
</script>
</body></html>"""


def show_pr_notes(state: dict) -> None:
    pack = pr_pack(state)
    st.subheader("Notes for the PR")
    st.caption("A short illustrated tour of this budget. Click the picture, or use the arrow keys. Funny on purpose. The rands are still the rands. Download it and press F for full screen.")
    html_doc = pr_pack_html(pack)
    st.components.v1.html(html_doc, height=760, scrolling=False)
    safe = re.sub(r"\s+", "_", pack["name"] or "budget")
    st.download_button(
        "Download the presentation",
        data=html_doc.encode("utf-8"),
        file_name=f"PR_presentation_{safe}.html",
        mime="text/html",
        key="pr_notes_download",
    )


def main():
    init()
    st.session_state.auto_csos = True
    st.session_state.levy_approve_mode = "costs"
    if st.session_state.get("reserve_bill") not in ("pq", "equal"):
        st.session_state.reserve_bill = "pq"
    st.session_state.has_master_hoa = False
    apply_falcon_view_notes(st.session_state)
    pending = st.session_state.pop("_pending_insurance_bill", None)
    if pending is not None:
        st.session_state.insurance_bill_yearly = float(pending)
    logo = Path(__file__).parent / "domus_logo.jpeg"
    cols = st.columns([1, 5])
    with cols[0]:
        if logo.exists():
            st.image(str(logo), width=260)
    with cols[1]:
        st.title("Domus Property Management Budget")
        st.caption("Load the financial statement PDF (line names) then WeConnectU Excel (rands). Either order is fine.")

    straighten_plan(st.session_state)
    refresh_special(st.session_state, fill_only=True)
    if st.session_state.pop("_unlock_tax", False):
        st.session_state.tax_auto = False
    apply_levy_lines(st.session_state)
    s = st.session_state.sections
    ord_amt = ordinary_total(st.session_state)
    reserve = next((r for r in s["levy"] if "reserve" in r["desc"].lower()), None)
    ordinary_row = next((r for r in s["levy"] if "ordinary" in r["desc"].lower()), None)
    actual_year = float(ordinary_row["actual"]) if ordinary_row else 0.0
    months = max(1, int(st.session_state.get("actual_months") or 12))
    if months < 12 and actual_year > 0:
        actual_year_full = actual_year / months * 12
    else:
        actual_year_full = actual_year
    current_m = float(st.session_state.get("current_monthly_levy") or 0)
    approved = approved_ordinary(st.session_state)
    new_m = approved / 12
    shown_now = current_m if current_m > 0.5 else ((actual_year / 12) if actual_year > 0.5 else 0.0)
    _reserve_now = reserve_contribution(st.session_state)
    _reserve_in_levy = _reserve_now if reserve_inside_levy(st.session_state) else 0.0
    ordinary_only = max(0.0, approved - _reserve_in_levy)
    ordinary_only_m = ordinary_only / 12
    last_year_m = (actual_year_full / 12.0) if actual_year_full > 0.5 else 0.0
    levy_pct = 0.0 if last_year_m == 0 else (ordinary_only_m / last_year_m) * 100 - 100
    pay_now_pct = 0.0 if shown_now < 0.5 else (ordinary_only_m / shown_now) * 100 - 100

    if actual_year > 0 and ord_amt > 0 and 8 <= (ord_amt / actual_year) <= 15:
        st.error(
            f"Ordinary **Actual** looks like one month ({money(actual_year)}), but "
            f"**Budgeted yearly** is a full year ({money(ord_amt)}). "
            f"Put the full-year levy in Actual (about {money(actual_year * 12)}), "
            f"or type the current monthly total in the sidebar. "
            f"Trustees should compare {money(actual_year)} / month with {money(new_m)} / month."
        )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Last year’s levy, a month", money(last_year_m))
    m2.metric("Next year’s levy, a month", money(ordinary_only_m), delta=f"{levy_pct:+.1f}% vs last year")
    if current_m > 0.5 and abs(current_m - last_year_m) > 0.5:
        m3.metric("What they pay now, a month", money(current_m), delta=f"{pay_now_pct:+.1f}% from this debit")
    else:
        m3.metric("Approved levy for the year", money(ordinary_only))
    _last_reserve = 0.0
    for _rr in s.get("levy") or []:
        if family(_rr.get("desc") or "") == "reserve":
            _last_reserve = float(_rr.get("actual") or 0)
    _reserve_now = reserve_contribution(st.session_state)
    _reserve_pct = None if _last_reserve < 0.5 else (_reserve_now / _last_reserve) * 100 - 100
    m4.metric(
        "Reserve for the year",
        money(_reserve_now),
        delta=None if _reserve_pct is None else f"{_reserve_pct:+.1f}%",
    )
    st.caption(
        "Next year’s % is against last year’s ordinary levy. It is the same % as the budget sheet. "
        "It is not the change from this month’s debit. The reserve % stands on its own."
    )
    if current_m > 0.5 and last_year_m > current_m + 1:
        drop = (last_year_m - current_m) / last_year_m * 100.0
        st.warning(
            f"Owners already pay less than last year’s levy. Today’s debit is {money(current_m)} a month. "
            f"Last year’s levy was {money(last_year_m)} a month. That decrease is about {drop:.1f}%. "
            f"The {levy_pct:+.1f}% puts the new levy next to last year’s figure, not next to today’s debit. "
            f"From today’s debit the ordinary levy moves {pay_now_pct:+.1f}%. That is the levy change on the PQ."
        )
    xanadu_left = 0.0
    for r in (s.get("expenditure") or []) + (s.get("hoa_expense") or []):
        d = (r.get("desc") or "").lower()
        if "xanadu" in d or "eco park" in d:
            xanadu_left += float(r.get("yearly") or 0)
    if xanadu_left > 1:
        st.warning(
            f"An estate line of {money(xanadu_left)} is still on Expenditure. "
            "There is no second levy. If owners pay that estate themselves, set that line to 0."
        )
    with st.sidebar:
        with st.expander("How it works", expanded=False):
            st.markdown("""**Save a section after you change it.** Nothing is kept until Save. Opening this note does not change a figure.

### Left side — open one menu
1. **Keep your work.** Download the Excel, then Restore it here. The file comes back as it was saved. Lines are not added or removed. A breakdown stays under its main line and is not added again. Erase everything is in this menu. Download first.
2. **Complex Info.** The name, the logo and the financial year. The logo sits on the left of the Excel. Domus stays on the right. Restore does not keep the picture, so upload it again.
3. **Info Upload.** Every PDF and Excel: the financial statement, WeConnectU Actual vs Budget, the PQ file, the reserve file, and the 10-year plan. If every unit pays the same, type the number of units here instead of a PQ file.
4. **Financial.** The current ordinary levy for one month, the months in the Actual column, the reserve opening balance, what was collected, and how owners pay the reserve.
5. **Excel sheet.** Yes or No for the GL code, Monthly and Notes. On Download there are two % ticks: one for the % column in every section, and one for the % at the top. Neither changes the levy.

### Budget Explanation
Two budgets, kept apart. The ordinary levy is one. The reserve fund is the other. The two percentages are not added together. Each tab is explained there.

### Income
Levy income does not lower the ordinary levy. Another levy keeps its own %.
Tick **Do not show this section on the Excel sheet** under a section, such as Other Income, when that block must stay off the Excel. The figures stay in the app and still count.
Other income is shown. It does not lower the ordinary levy, and it is not in the surplus.
A municipal recovery is typed under Recovery income, with a GL code and Comes off. It comes off the city bill. It is not added as income.
A fixed charge is a set monthly amount, the same for every unit. Pick Comes off. If that is blank, the amount is not used. The supplier bill stays. Only the part owners are not already paying goes into the ordinary levy. Insurance on the owner invoice is a fixed charge: name it, type the amount, and Comes off the insurance cost. If insurance stays inside the ordinary levy, leave it on Expenditure only.
CSOS is always calculated. There is no tick. It is 2% of (that unit's monthly admin levy minus R500), maximum R40 a month. The admin levy is that unit's share of the ordinary levy by ratio.
The meeting choice is not on this screen. The levy shown is what the costs need.

### The other tabs
Municipal, expenditure, repairs, personnel, tax and special projects: type the amounts, then Save.
Type a GL code where the column is shown. The Excel uses the same code.
A breakdown adds up to the main line. The parts are not added again.
The reserve contribution, the interest and the jobs stay on the Reserve fund tab.
The 10-year plan is uploaded on the left, under Info Upload, and the jobs are checked on the Reserve fund tab.
On Download, **Show % in all the sections** adds the % column. **Show the % on top** puts the ordinary levy % above the meeting block. **Show the % on the AGM pack** is only the two short owner pages. Then Build Excel file.
""")

        with st.expander("1. Keep your work", expanded=False):
            st.caption("Download Excel, then Restore it here. The file comes back as it was saved. Lines are not added or removed. A breakdown stays a breakdown and is not added into the main line again. Upload the logo again after a restore.")
            rest = st.file_uploader("Restore this app’s Excel", type=["xlsx", "xlsm"], key="restore_xlsx")
            if rest and st.button("Restore my budget"):
                try:
                    data = restore_from_app_excel(rest)
                    st.session_state.sections = data["sections"]
                    if data.get("complex_name"):
                        st.session_state.complex_name = data["complex_name"]
                    if data.get("fin_year"):
                        st.session_state.fin_year = data["fin_year"]
                    if data.get("pq"):
                        st.session_state.pq = data["pq"]
                    if data.get("ymp"):
                        st.session_state.ymp = data["ymp"]
                    st.session_state.plan_base = data.get("plan_base")
                    if st.session_state.plan_base != PLAN_BASE:
                        st.session_state.plan_base = None
                    straighten_plan(st.session_state)
                    for k in (
                        "has_master_hoa", "insurance_mode", "insurance_bill_yearly", "auto_csos",
                        "reserve_mode", "reserve_pct", "reserve_amount", "reserve_balance", "reserve_paid_over_actual", "reserve_paid_over_budget", "reserve_bill", "scheme_type", "special_in_ordinary",
                        "current_monthly_levy", "actual_months", "tax_auto",
                        "levy_approve_mode", "levy_approved_pct", "levy_approved_amount",
                        "deck_copy", "facilities", "muni_paid_by_reserve",
                        "show_pct", "show_levy_pct", "show_gl_col", "show_monthly", "show_notes", "show_agm_pct",
                    ):
                        if k in data and data[k] is not None:
                            st.session_state[k] = data[k]
                    for hk, hv in (data.get("excel_hide") or {}).items():
                        if hk in EXCEL_SECTION_KEYS:
                            st.session_state[f"excel_hide_{hk}"] = bool(hv)
                    apply_levy_lines(st.session_state)
                    n_lines = sum(len(v) for v in st.session_state.sections.values())
                    st.session_state.msg = f"Budget restored ({n_lines} lines). Nothing was started over."
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not restore: {e}")



            st.divider()
            st.caption("This wipes the screen. Download Excel first if you still need the numbers.")
            if st.button("Erase everything"):
                for k in list(st.session_state.keys()):
                    del st.session_state[k]
                st.rerun()
        with st.expander("2. Complex Info", expanded=False):
            st.session_state.complex_name = st.text_input("Complex name", st.session_state.complex_name)
            box_help("name")
            logo_file = st.file_uploader(
                "Complex logo, if you have one",
                type=["png", "jpg", "jpeg"],
                key="complex_logo_file",
            )
            if logo_file is not None:
                st.session_state.complex_logo_bytes = logo_file.getvalue()
                st.session_state.complex_logo_name = logo_file.name
            if st.session_state.get("complex_logo_bytes"):
                st.caption("On the Excel the logo sits on the left. Domus stays on the right.")
                if st.button("Remove logo"):
                    st.session_state.complex_logo_bytes = None
                    st.session_state.complex_logo_name = ""
                    st.rerun()
            st.session_state.fin_year = st.text_input("Financial year", st.session_state.fin_year)
            box_help("year")

        with st.expander("3. Info Upload", expanded=False):
            st.caption(
                "1. Financial statement PDF — line names. "
                "2. WeConnectU Excel — last year’s rands. "
                "3. PQ Excel — each unit’s share."
            )
            pdf_up = st.file_uploader("Annual financial statement (PDF)", type=["pdf"], key="afs_pdf")
            if pdf_up and st.button("Load financial statement", type="primary"):
                try:
                    rows, name = extract_afs_pdf(pdf_up)
                    if not rows:
                        st.error(
                            "This PDF has no selectable text (it is a scan / picture). "
                            "Wait for the app to reboot with OCR, or load the WeConnectU Excel — that has the same lines. "
                            "Ask the auditor for a PDF you can highlight text in if OCR still fails."
                        )
                    else:
                        secs = sections_from_afs(rows)
                        st.session_state.afs_sections = secs
                        if name and not st.session_state.complex_name:
                            st.session_state.complex_name = name
                        if st.session_state.get("wcu_rows"):
                            secs, added = match_into(st.session_state.wcu_rows, secs)
                            st.session_state.msg = (
                                f"FS lines loaded ({len(rows)}). WeConnectU rands applied. Extra lines: {added}."
                            )
                        else:
                            st.session_state.sections = secs
                            st.session_state.msg = (
                                f"Loaded {len(rows)} lines from the financial statements. "
                                "Now load WeConnectU Excel to fill last year’s rands."
                            )
                        if st.session_state.get("wcu_rows"):
                            st.session_state.sections = secs
                        apply_levy_lines(st.session_state)
                        st.rerun()
                except Exception as e:
                    st.error(f"Could not read PDF: {e}")

            up = st.file_uploader("WeConnectU Actual vs Budget (Excel)", type=["xlsx", "xls", "xlsm"])
            if up and st.button("Load Excel"):
                try:
                    rows = extract_wcu(up)
                    if not rows:
                        st.error("No lines found. Export Options → Budget and Actuals.")
                    else:
                        st.session_state.wcu_rows = rows
                        base = st.session_state.get("afs_sections") or default_sections()
                        secs, added = match_into(rows, base)
                        st.session_state.sections = secs
                        source = "financial statement lines" if st.session_state.get("afs_sections") else "standard template"
                        st.session_state.msg = (
                            f"Loaded {len(rows)} WeConnectU lines onto the {source}. Extra lines: {added}. "
                            "10-year project Actual is what was spent. It lands on the Reserve fund tab. The budget year still comes from the 10-year plan."
                        )
                        apply_levy_lines(st.session_state)
                        st.rerun()
                except Exception as e:
                    st.error(f"Could not read file: {e}")

            pq_up = st.file_uploader(
                "PQ / unit ratios (Excel or CSV)",
                type=["csv", "xlsx", "xls", "xlsm"],
                key="pq_sidebar",
            )
            st.caption("WeConnectU’s unit file. Levies use the Ratio column. The reserve fund uses the PQ column. If a column is empty, both use the one that has numbers. If every unit pays the same, type the number of units.")
            if pq_up and st.button("Load PQs"):
                try:
                    records, msg = parse_pq_upload(pq_up)
                    st.session_state.pq = records
                    st.session_state.msg = msg
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not read PQ file: {e}")
            st.caption("No file? An HOA where every unit pays the same does not need PQs. Type the number of units, or paste the names.")
            st.number_input(
                "Units, if they all pay the same",
                min_value=0,
                step=1,
                key="equal_unit_count",
            )
            st.text_area(
                "Unit names, one per line (optional)",
                key="equal_unit_names",
                height=68,
                placeholder="Leave blank for Unit 1, Unit 2, ...",
            )
            if st.button("All units pay the same"):
                names = [ln.strip() for ln in str(st.session_state.get("equal_unit_names") or "").splitlines() if ln.strip()]
                records = equal_pq_records(int(st.session_state.get("equal_unit_count") or 0), names)
                if not records:
                    st.error("Type how many units, or paste one name per line.")
                else:
                    st.session_state.pq = records
                    st.session_state.msg = f"{len(records)} units. Each pays the same. Ratios add to 1."
                    st.rerun()


            st.caption("Upload this only if the complex has a reserve actual-vs-budget file. Expenditure is not changed.")
            st.markdown("**Reserve actual vs budget**")
            st.caption(
                "Upload the WeConnectU Actual vs Budget file when it has the reserve or 10-year section. "
                "This fills Budgeted and Spent on the Reserve fund tab. Expenditure is not changed."
            )
            reserve_wcu = st.file_uploader(
                "Reserve actual vs budget (Excel)",
                type=["xlsx", "xls", "xlsm"],
                key="reserve_actual_xlsx",
            )
            if reserve_wcu is not None and st.button("Load into reserve jobs", key="load_reserve_actuals"):
                try:
                    rows = extract_wcu(reserve_wcu)
                    n_res = apply_reserve_actuals(st.session_state, rows)
                    st.session_state["_nonce_reserve_jobs"] = int(st.session_state.get("_nonce_reserve_jobs") or 0) + 1
                    if n_res:
                        st.session_state.msg = (
                            f"Loaded {n_res} reserve jobs. Budgeted and Spent are on this tab. Expenditure was not changed."
                        )
                    else:
                        st.session_state.msg = (
                            "No reserve or 10-year lines were found in that file. "
                            "The job names need to match the plan, or the file needs a 10-year heading."
                        )
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not read that file: {e}")


            st.markdown("**10-year maintenance plan**")
            ymp_up = st.file_uploader("Upload 10-year plan Excel (or last year’s budget workbook)", type=["xlsx", "xls"], key="ymp_xlsx")
            if ymp_up and st.button("Load 10-year plan"):
                try:
                    xl = pd.ExcelFile(ymp_up)
                    named = [n for n in xl.sheet_names if re.search(r"ymp|10\s*year|ten\s*year|maintenance", n, re.I)]
                    parsed = []
                    for sheet in (named or xl.sheet_names):
                        trial = parse_ymp_sheet(pd.read_excel(xl, sheet_name=sheet, header=None), plan_start_year(st.session_state))
                        if len(trial) > len(parsed):
                            parsed = trial
                    if parsed:
                        st.session_state.ymp = [p for p in parsed if (p.get("desc") or "").strip()]
                        n = replace_plan(st.session_state, st.session_state.ymp)
                        st.session_state["ymp_nonce"] = int(st.session_state.get("ymp_nonce") or 0) + 1
                        st.success(f"Replaced the old plan. {len(st.session_state.ymp)} projects. Anything that was not in this file has been removed.")
                        st.rerun()
                    else:
                        st.error("Could not find the year headings 2025, 2026, 2027 on that sheet.")
                except Exception as e:
                    st.error(f"Could not read 10-year plan: {e}")
            paste = st.text_area("Paste the new plan here. This replaces the old plan.", height=160, key="ymp_paste")
            if st.button("Paste into plan") and paste.strip():
                if not re.search(r"20[2-4]\d", paste):
                    st.error(
                        "That paste has no year headings, so the columns cannot be read. "
                        "In Excel, start the copy on the row that says 2025  2026  2027, and copy down to the last project. "
                        "Do not copy only the bottom of the sheet. Do not copy the total row."
                    )
                else:
                    parsed = parse_ymp_paste(paste, plan_start_year(st.session_state))
                    good = [p for p in parsed if (p.get("desc") or "").strip()]
                    if good:
                        n = replace_plan(st.session_state, good)
                        st.session_state["ymp_nonce"] = int(st.session_state.get("ymp_nonce") or 0) + 1
                        st.success(f"Replaced the old plan with {len(good)} projects. The old projects are gone.")
                        st.rerun()
                    else:
                        st.error(
                            "The year headings were there, but no project amounts were found. "
                            "Copy from the 2025  2026  2027 row down to the last project, and keep the empty cells."
                        )

        with st.expander("4. Financial", expanded=False):
            st.session_state.current_monthly_levy = st.number_input(
                "Current ordinary levy — all units, one month",
                value=float(st.session_state.current_monthly_levy),
                min_value=0.0,
                step=100.0,
                help="What the whole complex pays now, for one month, ordinary levy only. This fills Pay now on the PQ. It is not last year's received levy.",
            )
            box_help("levy_now")
            st.session_state.actual_months = st.number_input(
                "Months covered by the Actual column",
                min_value=1,
                max_value=12,
                value=int(st.session_state.actual_months),
                help="12 means a full year. If the Actual column is only part of a year, put the months. The screen stretches it. Do not stretch unless you mean to.",
            )
            box_help("months")

            st.session_state.reserve_balance = st.number_input(
                "Reserve fund bank opening balance (start of the actual year)",
                value=float(st.session_state.get("reserve_balance") or 0),
                min_value=0.0,
                step=1000.0,
                help="The reserve bank balance on the first day of the year in the Actual column. Not the year-end closing, and not the balance today. Example: Actual is 2025/2026, so type the balance on the first day of 2025/2026. Interest earned during that year is the next block. Do not put it in this box.",
            )
            box_help("balance")
            reserve_line = next((r for r in (st.session_state.sections.get("levy") or []) if family(r.get("desc") or "") == "reserve"), None)
            if reserve_line is not None:
                reserve_line["actual"] = st.number_input(
                    "Collected in the actual year",
                    value=float(reserve_line.get("actual") or 0),
                    min_value=0.0,
                    step=1000.0,
                    help="What owners paid into the reserve last year. Not the bank balance.",
                )

            bill_now = st.session_state.get("reserve_bill") or "pq"
            if bill_now not in ("pq", "equal"):
                bill_now = "pq"
            st.session_state.reserve_bill = st.radio(
                "How do owners pay the reserve?",
                ["pq", "equal"],
                index=["pq", "equal"].index(bill_now),
                format_func=lambda x: {
                    "pq": "Extra line, split by each unit's PQ",
                    "equal": "Same amount for every unit",
                }[x],
            )
            box_help("bill")
            st.caption("The reserve is never inside the ordinary levy.")

        def _excel_yes_no(label, key, default=True, help_text=None):
            cur = st.session_state.get(key, default)
            if cur not in (True, False):
                st.session_state[key] = default if key not in st.session_state else bool(cur)
            elif key not in st.session_state:
                st.session_state[key] = default
            st.radio(
                label,
                [True, False],
                format_func=lambda v: "Yes" if v else "No",
                horizontal=True,
                key=key,
                help=help_text,
            )

        with st.expander("5. Excel sheet", expanded=False):
            st.caption("Yes shows that column on the Excel. No hides it. This does not change the levy. The two % choices are on the Download tab.")
            _excel_yes_no("Show the GL code on the Excel sheet?", "show_gl_col", True)
            _excel_yes_no("Show Monthly on the Excel sheet?", "show_monthly", True)
            _excel_yes_no("Show Notes on the Excel sheet?", "show_notes", True)

    if st.session_state.msg:
        st.success(st.session_state.msg)

    tabs = st.tabs([
        "Income", "Municipal", "Expenditure",
        "Repair & Maintenance", "Personnel", "Tax", "Special projects", "Reserve fund",
        "PQ / Levies", "Download",
        "Budget Explanation",
    ])

    with tabs[10]:
        st.subheader("Budget Explanation")
        st.markdown(
            "There are **two budgets**. They are worked out apart, and the two percentages are **not added together**."
        )
        _s = st.session_state
        _last = ordinary_actual(_s)
        _months = max(1, int(_s.get("actual_months") or 12))
        if 0 < _months < 12 and _last > 0.5:
            _last = _last / _months * 12.0
        _rows = [
            ("Municipal, after recoveries", municipal_in_levy(_s)),
            ("Expenditure", sum(line_in_levy(_s, r) for r in (_s.sections.get("expenditure") or []))),
            ("Repairs and maintenance", sum(line_in_levy(_s, r) for r in (_s.sections.get("rm") or []))),
            ("Personnel", sum(line_in_levy(_s, r) for r in (_s.sections.get("personnel") or []))),
            ("Tax", sum(line_in_levy(_s, r) for r in (_s.sections.get("tax") or []) if is_tax_account(r.get("desc") or ""))),
            ("Special projects", sum(line_in_levy(_s, r) for r in (_s.sections.get("projects") or []))),
        ]
        if _s.get("special_in_ordinary"):
            _rows.append(("10-year projects in the levy", sum_net(_s.sections.get("special") or [])))
        if reserve_inside_levy(_s):
            _rows.append(("Reserve inside the levy", reserve_contribution(_s)))
        _off_income = income_used(_s)
        _off_claims = sum(claim_off_amount(r) for r in total_expense_recoveries(_s))
        if _off_income > 0.5:
            _rows.append(("Income that lowers the levy", -_off_income))
        if _off_claims > 0.5:
            _rows.append(("Recovery off the expense total", -_off_claims))
        _this = ordinary_total(_s)
        _up = _this - _last if _last > 0.5 else _this
        _pct = (_up / _last) if _last > 0.5 else 0.0
        st.markdown("### Normal budget")
        st.caption("This is the ordinary levy. It is what the costs need. The reserve fund is not in this total, and it is not in this %.")
        st.metric("Last year’s ordinary levy", money(_last))
        st.dataframe(
            pd.DataFrame([{"What it is": name, "Amount": money(amount)} for name, amount in _rows if abs(amount) > 0.5 or name.startswith("Municipal")]),
            hide_index=True,
            use_container_width=True,
        )
        c1, c2, c3 = st.columns(3)
        c1.metric("This year’s ordinary levy", money(_this))
        c2.metric("Increase", money(_up))
        c3.metric("Ordinary levy %", f"{_pct * 100:.1f}%")
        st.caption("The percentage is (this year − last year) ÷ last year. The rand sets the %. The % does not set the rand.")
        st.markdown("""
**Income.** Levy income is the ordinary levy, CSOS and any other levy, such as a boathouse. The ordinary levy follows the costs. You do not type it, and nothing on that list lowers it. Another levy keeps its own %. CSOS is always 2% of (that unit’s monthly admin levy minus R500), maximum R40 a month. It is not in this %. Other income is rental, interest and penalties. It does not lower the levy and it is not in the surplus. Recovery income is what owners pay back, including electricity, water, sewerage and refuse. That comes off the city bill. It is not added as income. A fixed monthly charge is the same rand for every unit. Pick Comes off. If that is blank, the amount is not used.

**Municipal.** The city bill only. Recovered electricity, water, sewerage and refuse are typed under Recovery income. They are subtracted here. They are not listed again.

**Expenditure.** Management, insurance, security and the other running costs. Budgeted yearly is the full bill. A cost recovery, or a rand the reserve pays, comes off that line.

**Repair & Maintenance.** Jobs that sit in the ordinary levy. Not the 10-year plan. An insurance payout or a cost recovery comes off the job. A rand funded by the reserve is left out of the levy.

**Personnel.** Salaries and wages. A rand funded by the reserve is left out of the levy.

**Tax.** Tax on other income, not on the levies. The first R50,000 is free. The rest is at 27%, unless you type the tax yourself.

**Special projects.** Jobs that cannot wait. They are inside the ordinary levy. They are not the reserve fund and not the 10-year plan.
""")
        _res_last = last_reserve_paid(_s)
        _res_this = reserve_contribution(_s)
        _res_up = _res_this - _res_last if _res_last > 0.5 else _res_this
        _res_pct = (_res_up / _res_last) if _res_last > 0.5 else 0.0
        st.divider()
        st.markdown("### Reserve fund budget")
        st.caption("This is the savings account. It is not part of the ordinary levy. Its % stands on its own. Do not add it to the ordinary levy %.")
        r1, r2, r3 = st.columns(3)
        r1.metric("Collected last year", money(_res_last))
        r2.metric("This year’s contribution", money(_res_this))
        r3.metric("Reserve fund %", f"{_res_pct * 100:.1f}%")
        st.caption("The percentage is (this year − last year) ÷ last year, on the reserve contribution only.")
        st.markdown("""
**Reserve fund.** Type this year’s contribution here. Owners pay it as its own line: by each unit’s PQ, or the same amount for every unit. It is never inside the ordinary levy. The opening balance is the first day of the actual year. Interest on the reserve account is added here. Interest on the main account stays under Other income. The 10-year jobs are on this same tab: what was budgeted and spent in the current year, then the budgeted year. Spent comes off the reserve. The budgeted year does not go into the ordinary levy. Upload the plan on the left, under Info Upload.
""")
        st.divider()
        st.markdown("### Where you use both")
        st.markdown("""
**PQ / Levies.** The ordinary levy is split by Ratio. The reserve is split by PQ. CSOS is worked out per unit. If every unit pays the same, say so on the left instead of loading a file.

**Download.** Builds the Excel. Yellow cells are the rands. Build it again after you change a figure, or after you tick a section off the sheet.
""")

    with tabs[0]:
        st.info("Ordinary levies update when you save the cost sections. The reserve contribution is on the Reserve fund tab. It is not a row in this list.")
        if st.session_state.pq:
            own = scheme_csos_yearly(st.session_state, approved_ordinary(st.session_state))
            st.caption(f"CSOS is always calculated: 2% of (that unit's monthly admin levy minus R500), maximum R40 a month. This scheme's CSOS is {money(own)} a year ({money(own / 12)} a month). It is not in the ordinary levy %.")
        else:
            st.caption("CSOS is always calculated: 2% of (that unit's monthly admin levy minus R500), maximum R40 a month. Load the unit file to see this scheme's total. It is not in the ordinary levy %.")

        section_form(
            "levy",
            "Levy Income",
            "Ordinary levies, CSOS and any other levy such as a boathouse. Type the GL code. "
            "The ordinary levy follows the costs. It is not typed here, and nothing on this list lowers it. "
            "Another levy has its own %. It does not change the ordinary levy %. "
            "Add a row, then Save.",
            income=True,
        )
        st.divider()
        section_form(
            "other",
            "Other Income",
            "Rental, interest, penalties and the like. It does not lower the ordinary levy, and it is not part of the surplus. Tick the box above if it must stay off the Excel. Type the GL code, then Save.",
            income=True,
        )
        st.divider()
        section_form(
            "recoveries_other",
            "Recovery income",
            "Municipal recoveries go here: electricity, water, sewerage, refuse. Type the amount, the GL code and Comes off, then Save. "
            "A recovery is use billed back. It comes off that city bill. It is not added as income. "
            "A fixed monthly charge is the next list. Both can come off the same bill, once each. "
            "Do not type the same rand in both lists. "
            "If a claim is not split by job, pick Budgeted yearly — total expenses.",
            claims=True,
        )
        st.divider()
        section_form(
            "fixed",
            "Fixed monthly charges on the owner invoice",
            "A set monthly amount, the same for every unit, such as garden services or insurance on the owner invoice. "
            "Pick Comes off. If it is blank, the amount is not used. "
            "The supplier bill stays. Only the part owners are not already paying goes into the ordinary levy. "
            "Insurance on the invoice Comes off the insurance cost. Do not put a municipal recovery here.",
        )

    with tabs[1]:
        ag, ar = municipal_split(st.session_state, "actual")
        yg, yr = municipal_split(st.session_state, "yearly")
        st.markdown("**Last year — add the Actual column like this**")
        st.caption("The city bill only. Electricity, water, sewerage and refuse recovered from owners are under Recovery income. They are subtracted here and are not listed again.")
        a1, a2, a3 = st.columns(3)
        a1.metric("Actual city bill", money(ag))
        a2.metric("Actual recovered", money(ar))
        a3.metric("Actual net", money(ag - ar))
        for r in st.session_state.sections.get("municipal") or []:
            act = abs(float(r.get("actual") or 0))
            if act < 0.5:
                continue
            kind = "subtract" if is_muni_recovery(r.get("desc") or "", r.get("is_recovery")) else "add"
            if kind == "subtract":
                continue
            st.write(f"- {r.get('desc')}: Actual {money(act)} — **{kind}**")
        st.write(f"**{money(ag)} − {money(ar)} = {money(ag - ar)}**")
        st.session_state.muni_paid_by_reserve = st.number_input(
            "Already paid by the reserve",
            min_value=0.0,
            step=1000.0,
            value=float(st.session_state.get("muni_paid_by_reserve") or 0),
            help="The reserve paid this much of the municipal account. It comes off this year's actual only. Next year's levy does not change. The reserve carry-over is lower by the same rand.",
        )
        paid_m = municipal_paid_by_reserve(st.session_state)
        still = ag - ar - paid_m
        if paid_m > 0.5:
            st.caption(
                f"Actual still owing: {money(ag)} − {money(ar)} − reserve paid {money(paid_m)} = **{money(still)}**. "
                "This is not added to next year's levy. The reserve carry-over is lower by the same rand. "
                "Type the reserve bank balance before this payment. If the bank figure is already after the payment, put 0 here."
            )
        actual_gaps = municipal_gaps(st.session_state, "actual")
        under = [x for x in actual_gaps if x["gap"] > 1]
        over = [x for x in actual_gaps if x["gap"] < -1]
        if under:
            total_under = sum(x["gap"] for x in under)
            paid_m = municipal_paid_by_reserve(st.session_state)
            still_under = max(0.0, total_under - paid_m)
            if paid_m > 0.5:
                st.warning(
                    f"**This year's shortfall was {money(total_under)}.** The reserve already paid {money(paid_m)}, "
                    f"so the amount still owing is {money(still_under)}. It is not added again, and it is not in next year's levy."
                )
            else:
                st.warning(
                    f"**This year's shortfall {money(total_under)}** — on the actuals, the city bill is more than owners paid back. "
                    f"It is already inside the actual net. Do not add it again. Trustees should attend: meters, billing, or raise what owners pay back."
                )
            for x in under:
                st.write(
                    f"- **{x['name']}**: city {money(x['gross'])} − recovered {money(x['rec'])} = **shortfall {money(x['gap'])}** (actual)"
                )
        if over:
            st.info("This year owners paid back more than the city bill. That credit is already in the actual net.")
            for x in over:
                st.write(
                    f"- **{x['name']}**: recovered {money(x['rec'])} − city {money(x['gross'])} = **over {money(-x['gap'])}** (actual)"
                )
        if not under and not over and (ag > 1 or ar > 1):
            st.success("This year the recoveries match the city bill. There is no current shortfall.")
        budget_under = [x for x in municipal_gaps(st.session_state, "yearly") if x["gap"] > 1]
        if budget_under:
            st.caption("Budgeted yearly is what stays in the new levy. These lines are not added again.")
            for x in budget_under:
                st.write(
                    f"- **{x['name']}**: city {money(x['gross'])} − recovered {money(x['rec'])} = **{money(x['gap'])}** a year ({money(x['gap'] / 12)} a month)"
                )
        st.markdown("**This year — Budgeted yearly**")
        n1, n2, n3 = st.columns(3)
        n1.metric("Budget city bill", money(yg))
        n2.metric("Budget recovered", money(yr))
        special_m = municipal_from_special(st.session_state)
        net_in_levy = max(0.0, yg - yr - special_m)
        n3.metric("Budget net (in the levy)", money(net_in_levy))
        if special_m > 0.5:
            st.caption(
                f"Next year's levy uses {money(net_in_levy)}: "
                f"city bill {money(yg)} − recovered {money(yr)} − special levy {money(special_m)}. "
                "The special levy is not added again. The shortfall above is this year's actuals, not the new budget."
            )
        else:
            st.caption(
                f"Next year's levy uses the budget net: city bill {money(yg)} − recovered {money(yr)} = **{money(yg - yr)}**. "
                "The shortfall above is this year's actuals. It is not the new budget. "
                "Every line on this tab is a positive rand. Monthly = Budgeted yearly ÷ 12. "
                "We subtract the lines named recovered. Do not add them to the city bill."
            )
        gaps = municipal_gaps(st.session_state)
        missing_gross = [
            x["name"] for x in gaps
            if x["rec"] > 1 and x["gross"] < 1
        ]
        if missing_gross:
            st.warning(
                "Recovered with no city-bill line: "
                + ", ".join(missing_gross)
                + ". Add the city bill (for example Water) or those recoveries reduce the levy on their own."
            )
        odd_rec = []
        for r in st.session_state.sections.get("municipal") or []:
            act = abs(float(r.get("actual") or 0))
            y = abs(float(r.get("yearly") or 0))
            if act > 1000 and y < act * 0.25:
                odd_rec.append(f"{r.get('desc')}: last year {money(act)}, this year {money(y)}")
        if odd_rec:
            st.warning(
                "These municipal lines are far below last year. If that was not on purpose, set % to 0 and Save: "
                + "; ".join(odd_rec)
            )
        section_form(
            "municipal",
            "Municipal charges",
            "City bill on its own line. Any line with the word recovered is subtracted, including a sewer-plant rental. Type a positive rand, then Save. "
            "Use A to Z or By GL code to change the order. Move to sends a line that was filed in the wrong section.",
            reorder=True,
            move=True,
        )

    with tabs[2]:
        section_form(
            "expenditure",
            "Expenditure",
            "Operating costs except R&M, personnel and tax. "
            "Budgeted yearly is the full bill. Cost recoveries is what some owners pay towards that same bill. "
            "The levy carries the bill minus that. Recovery income comes off the Actual only, not this budget. "
            "Funded by reserve: type the rand the reserve pays. A part is allowed. Leave 0 if the levy pays it. "
            "Move to sends a line to another section. "
            "Use A to Z or By GL code to change the order. The amounts stay the same.",
            recover=True,
            reserve_tick=True,
            reorder=True,
            move=True,
        )
        subs_editor("expenditure")

    with tabs[3]:
        over_pay = [
            it for it in (st.session_state.sections.get("rm") or [])
            if float(it.get("insurance") or 0) > float(it.get("yearly") or 0) + 0.5
            and float(it.get("insurance") or 0) > 0.5
        ]
        if over_pay:
            st.error(
                "Insurance payout is bigger than Budgeted yearly on: "
                + ", ".join(it["desc"] for it in over_pay)
                + ". That column is a **deduction**, not the new budget. "
                "Put the fire / equipment amount in **Budgeted yearly**. Net in the levy is R0 on those lines."
            )
        both = []
        taken = claims_against(st.session_state)
        for it in st.session_state.sections.get("rm") or []:
            if float(it.get("insurance") or 0) > 0.5 and taken.get(norm(it.get("desc") or ""), 0) > 0.5:
                both.append(it.get("desc") or "")
        if both:
            st.warning(
                "These repairs have an insurance payout and recovery income: "
                + ", ".join(both)
                + ". Use only one, or the levy is reduced twice."
            )
        section_form(
            "rm",
            "Repair and Maintenance",
            "Budgeted yearly is the full job. Insurance payout is what the insurer pays. "
            "Cost recoveries is what some owners pay towards that same job. "
            "Recovery income comes off the Actual only, not this budget. "
            "Funded by reserve: type the rand. A part is allowed. Leave 0 if the levy pays the job. "
            "Move to sends a line to Expenditure or another section. "
            "Use A to Z or By GL code to change the order.",
            rm=True,
            recover=True,
            reserve_tick=True,
            reorder=True,
            move=True,
        )
        subs_editor("rm")

    with tabs[4]:
        section_form(
            "personnel",
            "Personnel",
            "Salaries, casuals, PAYE/UIF, bonuses. Funded by reserve: type a rand only if the reserve pays that line. "
            "Move to sends a line to another section. "
            "Use A to Z or By GL code to change the order.",
            reserve_tick=True,
            reorder=True,
            move=True,
        )

    with tabs[5]:
        other_inc, tax_est = estimate_income_tax(st.session_state)
        st.subheader("Income tax")
        st.markdown(
            f"""
**Levies are not taxed.** Interest, investment income and rent can be.

Estimate from Other Income on the Income tab: **{money(other_inc)}**.
The first **R50,000** of that income is exempt. The rest × **27%** = **{money(tax_est)}**.

This is a budget estimate (section 10(1)(e)), not a SARS assessment. If the auditor has a different figure, type that instead.
            """
        )
        if st.button("Put this estimate on the tax line"):
            found = False
            for r in st.session_state.sections["tax"]:
                if "tax" in (r.get("desc") or "").lower():
                    r["yearly"] = tax_est
                    a = float(r.get("actual") or 0)
                    r["pct"] = 0.0 if a == 0 else (tax_est / a) * 100 - 100
                    found = True
            if not found:
                rec = row("Taxation Payable", "Estimate: other income above R50,000 × 27%.")
                rec["yearly"] = tax_est
                st.session_state.sections["tax"].append(rec)
            apply_levy_lines(st.session_state)
            st.success(f"Tax line set to {money(tax_est)}. It is included in ordinary levies.")
            st.rerun()
        st.markdown(
            """
**When it is paid**

- Put **one yearly amount** in this budget. Owners do not pay SARS every month. The monthly column is only yearly ÷ 12, so the levy can fund it.
- If the estimate is **R0** (other income under R50,000), nothing is paid to SARS.
- If tax is payable, SARS usually wants **provisional tax**: one payment **six months** into the financial year, and one at **year-end**. A top-up can be due a few months after year-end if the estimate was short.
- Example for a **February** year-end: 31 August, 28 February, and a top-up by 30 September if needed.
- The tax return is filed **after** year-end, not when you finish this budget.

Confirm the dates and the amount with the auditor or tax practitioner.
            """
        )
        st.checkbox(
            "Calculate the tax from other income",
            key="tax_auto",
            help="Tick only when the tax must follow other income. Untick it to type the tax yourself.",
        )
        if st.session_state.tax_auto:
            st.caption(f"Budgeted yearly is the estimate, {money(tax_est)}. Untick the box to type your own tax. Use that when the income is not budgeted, but the tax still has to be.")
        else:
            current_tax = 0.0
            for r in st.session_state.sections.get("tax") or []:
                current_tax = float(r.get("yearly") or 0)
                break
            if "tax_typed" not in st.session_state:
                st.session_state.tax_typed = current_tax
            st.number_input(
                "Tax to budget for the year",
                min_value=0.0,
                step=100.0,
                key="tax_typed",
                help="The tax you want in the levy. It does not need other income.",
            )
            st.caption("Type the tax here, then Use this tax amount. Actual can stay what was paid this year, for example R46,000.")
            if st.button("Use this tax amount"):
                amount = float(st.session_state.tax_typed or 0)
                lines = st.session_state.sections.get("tax") or []
                if not lines:
                    lines = [row("Income tax", "Typed tax budget. Not calculated from income.")]
                    st.session_state.sections["tax"] = lines
                lines[0]["yearly"] = amount
                a = float(lines[0].get("actual") or 0)
                lines[0]["pct"] = 0.0 if a < 0.5 else (amount / a) * 100.0 - 100.0
                lines[0]["note"] = "Typed tax budget. Not calculated from other income."
                st.session_state["_nonce_tax"] = int(st.session_state.get("_nonce_tax") or 0) + 1
                apply_levy_lines(st.session_state)
                st.success(f"Tax budget is {money(amount)}. It is in the levy.")
                st.rerun()
        section_form(
            "tax",
            "Income Tax",
            "Other income only when the box above is ticked. Untick it and type Tax to budget when you must budget the tax without budgeting the income.",
            reserve_tick=True,
            move=True,
        )

    with tabs[6]:
        section_form(
            "projects",
            "Special projects",
            "Jobs that must be done now. They are part of the ordinary levy. They are not the reserve fund and not the 10-year plan. "
            "Add a row for each job the meeting might add, even if it is still blank. Save, then download. "
            "The blank line is on the Excel sheet. Yellow is the name and Budgeted yearly. Zero does not change the levy until a rand is typed.",
            reorder=True,
            move=True,
        )

    with tabs[7]:
        st.subheader("Reserve fund budget")
        st.caption(
            "This is the savings account. It is not Levy Income. "
            "Type this year’s contribution here. The yellow Agreed reserve on the Excel sheet follows this tab. "
            "Changing it does not change the ordinary levy. The reserve is never inside the ordinary levy."
        )
        st.session_state.scheme_type = st.radio(
            "What kind of scheme is this?",
            ["bc", "hoa"],
            format_func=lambda x: "Sectional title body corporate" if x == "bc" else "Homeowners association (HOA)",
            index=0 if st.session_state.get("scheme_type") != "hoa" else 1,
        )
        box_help("scheme")
        st.caption("The opening balance and what owners paid into the reserve are on the left.")

        st.markdown("**Paid over, more than collected**")
        st.caption(
            "Use this when more was moved into the reserve than owners paid. "
            "It is not a levy and it is not interest. It does not change what owners are charged. "
            "It is added to the reserve balance."
        )
        over1, over2 = st.columns(2)
        st.session_state.reserve_paid_over_actual = over1.number_input(
            "Already paid over — actual year",
            value=float(st.session_state.get("reserve_paid_over_actual") or 0),
            min_value=0.0,
            step=1000.0,
            help="Money already moved into the reserve on top of what owners paid in the actual year.",
        )
        st.session_state.reserve_paid_over_budget = over2.number_input(
            "To pay over — budget year",
            value=float(st.session_state.get("reserve_paid_over_budget") or 0),
            min_value=0.0,
            step=1000.0,
            help="Money you plan to move into the reserve next year, on top of the agreed contribution.",
        )
        st.markdown("**Interest received**")
        st.caption(
            "Bank and investment interest only. Not interest on arrears. "
            "Name the reserve bank Interest received — Reserve account. Name the other bank Interest received — Main account. "
            "Only the reserve account is added here. The main account stays on Other Income. "
            "Type what was earned in the actual year, and what you expect in the budget year. "
            "This is the same line as Other Income, so the tax still sees it. "
            "It is added on the reserve sheet. It is not inside the opening balance. Leave Lower the levies off."
        )
        interest_lines = reserve_interest_lines(st.session_state)
        if not interest_lines:
            st.caption("There is no interest line yet. Add it under Other Income, or add it here. It will not be added again after you delete it.")
            if st.button("Add interest line", key="add_interest_line"):
                added = row("Interest received — Reserve account", "Bank interest on the reserve account. Added on the reserve sheet. Not part of the ordinary levy.")
                st.session_state.sections.setdefault("other", []).append(added)
                st.session_state["_nonce_other"] = int(st.session_state.get("_nonce_other") or 0) + 1
                st.rerun()
        for line in interest_lines:
            name = line.get("desc") or "Interest received"
            ident = line.get("id") or norm(name)
            c1, c2 = st.columns(2)

            def _bind(label, key, field, col):
                current = round(float(line.get(field) or 0), 2)
                src = key + "_src"
                if key not in st.session_state:
                    st.session_state[key] = current
                    st.session_state[src] = current
                elif abs(float(st.session_state.get(key) or 0) - float(st.session_state.get(src) or 0)) > 0.009:
                    line[field] = round(float(st.session_state[key]), 2)
                    st.session_state[src] = line[field]
                    st.session_state["_interest_edited"] = True
                else:
                    st.session_state[key] = current
                    st.session_state[src] = current
                col.number_input(label, min_value=0.0, step=1.0, key=key)

            _bind(f"{name} — earned in the actual year", f"int_act_{ident}", "actual", c1)
            _bind(f"{name} — budget for the new year", f"int_year_{ident}", "yearly", c2)
            earned = float(line.get("actual") or 0)
            budgeted = float(line.get("yearly") or 0)
            line["pct"] = 0.0 if earned < 0.5 else (budgeted / earned) * 100.0 - 100.0
            line["edit_mode"] = "amount"
            line["reduces_levy"] = False
        if st.session_state.pop("_interest_edited", False):
            st.session_state["_nonce_other"] = int(st.session_state.get("_nonce_other") or 0) + 1
        mode_now = st.session_state.get("reserve_mode") or "amount"
        if mode_now in ("15pct", "legal", "pct15"):
            if float(st.session_state.get("reserve_pct") or 0) < 0.5:
                st.session_state.reserve_pct = 15.0
            mode_now = "pct"
        elif mode_now == "pct25":
            if float(st.session_state.get("reserve_pct") or 0) < 0.5:
                st.session_state.reserve_pct = 25.0
            mode_now = "pct"
        if mode_now not in ("amount", "pct", "rm100"):
            mode_now = "amount"
        st.session_state.reserve_mode = st.radio(
            "This year’s contribution",
            ["amount", "pct", "rm100"],
            index=["amount", "pct", "rm100"].index(mode_now),
            format_func=lambda x: {
                "amount": "Own amount",
                "pct": "A % on last year’s Reserve Fund",
                "rm100": "100% of this year’s Repairs and Maintenance",
            }[x],
        )
        if st.session_state.reserve_mode == "amount":
            st.session_state.reserve_amount = st.number_input(
                "Own amount for the year",
                value=float(st.session_state.reserve_amount or 0),
                step=1000.0,
                min_value=0.0,
            )
        elif st.session_state.reserve_mode == "pct":
            st.session_state.reserve_pct = st.number_input(
                "Agreed % (type 10 for 10%)",
                value=float(st.session_state.get("reserve_pct") or 10),
                step=0.5,
                help="10 means last year’s reserve contribution plus 10%. It does not mean 10% of that amount.",
            )
        box_help("contrib")
        if st.session_state.reserve_mode == "pct" and last_reserve_paid(st.session_state) < 1:
            st.warning("Type what owners paid into the reserve last year. The % uses that figure.")
        contrib = reserve_contribution(st.session_state)
        st.caption(f"This year’s contribution: {money(contrib)} ({money(contrib / 12)} a month).")
        if st.session_state.scheme_type == "hoa":
            st.caption("An HOA may use any of these. There is no automatic 15% or 25% rule. Use what the MOI or the members approved. This note does not change the amount.")
        else:
            rule = bc_reserve_rule(st.session_state)
            if rule["band"] != "unknown":
                st.caption(f"Body corporate note only: the Act’s minimum would be {money(rule['minimum'])}. That does not change the option you picked.")
            else:
                st.caption("Body corporate note only. The Act’s minimum shows once last year’s ordinary levy is on Income. The note does not change the amount.")
        bill_now = st.session_state.get("reserve_bill") or "pq"
        if bill_now not in ("pq", "equal"):
            bill_now = "pq"
        n_reserve_units = max(len(st.session_state.pq or []), 1)
        each_month = contrib / 12.0 / n_reserve_units
        if bill_now == "equal":
            st.caption(f"Every unit pays {money(each_month)} a month ({n_reserve_units} units). Change how owners pay on the left.")
        else:
            st.caption(f"Split by PQ, so units do not each pay {money(each_month)}. Change how owners pay on the left. The reserve is never inside the ordinary levy.")

        st.session_state.special_in_ordinary = st.checkbox(
            "Pay the 10-year projects from the ordinary levy",
            value=bool(st.session_state.special_in_ordinary),
            help="Leave this off. The reserve pays these jobs.",
        )
        box_help("plan")
        by = budget_calendar_year(st.session_state)
        fy_start, fy_end = financial_year_pair(st.session_state)
        actual_label = actual_year_label(st.session_state)
        budget_label = budget_year_label(st.session_state)
        st.caption("Upload the reserve actual-vs-budget file on the left, only if this complex has one.")

        st.markdown(f"**10-year maintenance plan — current year ({actual_label})**")
        st.caption(
            f"What {actual_label} allowed, and what the reserve spent. "
            "Change the amounts in the grid. Delete a row to remove that job from this year. Then Save."
        )
        current_rows = []
        budget_rows = []
        special_by = {}
        for old in st.session_state.sections.get("special") or []:
            key = norm(old.get("desc") or "")
            if key:
                special_by[key] = old
        seen_jobs = set()
        for p in st.session_state.get("ymp") or []:
            desc = str(p.get("desc") or "").strip()
            if not desc or _plan_header_word(desc):
                continue
            if re.search(r"\b(total|subtotal|sub-total|grand total)\b", desc, re.I):
                continue
            key = norm(desc)
            seen_jobs.add(key)
            old = special_by.get(key) or {}
            allowed = plan_amount(p.get("years") or [], fy_start - 1)
            spent = float(old.get("actual") or 0)
            nxt = plan_amount(p.get("years") or [], fy_start)
            if allowed > 0.5 or spent > 0.5:
                current_rows.append({"Job": desc, "Budgeted": allowed, "Spent": spent})
            if nxt > 0.5:
                budget_rows.append({"Job": desc, "Amount": nxt})
        for key, old in special_by.items():
            if key in seen_jobs or re.fullmatch(r"special project \d+|maintenance project \d+", key):
                continue
            desc = str(old.get("desc") or "").strip()
            if not desc:
                continue
            budgeted = float(old.get("actual_budget") if "actual_budget" in old else old.get("this_budget") or 0)
            spent = float(old.get("actual") or 0)
            nxt = float(old.get("yearly") or 0)
            if budgeted > 0.5 or spent > 0.5:
                current_rows.append({"Job": desc, "Budgeted": budgeted, "Spent": spent})
            if nxt > 0.5:
                budget_rows.append({"Job": desc, "Amount": nxt})
        current_keys = {norm(r["Job"]) for r in current_rows}
        budget_keys = {norm(r["Job"]) for r in budget_rows}
        reserve_nonce = int(st.session_state.get("_nonce_reserve_jobs") or 0)
        current_df = pd.DataFrame(current_rows, columns=["Job", "Budgeted", "Spent"])
        edited_current = st.data_editor(
            current_df,
            num_rows="dynamic",
            hide_index=True,
            use_container_width=True,
            key=f"reserve_current_{reserve_nonce}",
            column_config={
                "Job": st.column_config.TextColumn("Job"),
                "Budgeted": st.column_config.NumberColumn("Budgeted", format="%.2f", help=f"What {actual_label} allowed."),
                "Spent": st.column_config.NumberColumn("Spent", format="%.2f", help=f"What the reserve paid in {actual_label}. The closing subtracts this."),
            },
        )
        st.markdown(f"**10-year maintenance plan — budgeted year ({budget_label})**")
        st.caption(
            f"The jobs for {budget_label}. Change the amount, add a job, or delete a row to remove it. Then Save."
        )
        budget_df = pd.DataFrame(budget_rows, columns=["Job", "Amount"])
        edited_budget = st.data_editor(
            budget_df,
            num_rows="dynamic",
            hide_index=True,
            use_container_width=True,
            key=f"reserve_budget_{reserve_nonce}",
            column_config={
                "Job": st.column_config.TextColumn("Job"),
                "Amount": st.column_config.NumberColumn("Amount", format="%.2f", help=f"The {budget_label} amount. This is not taken off the current year."),
            },
        )
        if st.button("Save reserve jobs", type="primary"):
            plan_rows = st.session_state.setdefault("ymp", [])
            specials = st.session_state.sections.setdefault("special", [])
            year_idx = fy_start - PLAN_BASE
            start_idx = (fy_start - 1) - PLAN_BASE

            def _kept(frame):
                out = []
                for _, rec in frame.iterrows():
                    desc = str(rec.get("Job") or "").strip()
                    if not desc or desc.lower() in ("none", "nan"):
                        continue
                    out.append(rec)
                return out

            kept_current = _kept(edited_current)
            kept_budget = _kept(edited_budget)
            saved_current = {norm(str(r.get("Job") or "")): r for r in kept_current}
            saved_budget = {norm(str(r.get("Job") or "")): r for r in kept_budget}

            def _plan_for(desc):
                plan = next((p for p in plan_rows if norm(p.get("desc") or "") == norm(desc)), None)
                if plan is None:
                    plan = {"desc": desc, "years": [0.0] * PLAN_SLOTS, "first_cycle": "", "freq": "", "estimate": 0.0, "note": ""}
                    plan_rows.append(plan)
                plan["years"] = (list(plan.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
                return plan

            def _special_for(desc):
                hit = next((it for it in specials if norm(it.get("desc") or "") == norm(desc)), None)
                if hit is None:
                    hit = row(desc, "")
                    specials.append(hit)
                return hit

            for key in current_keys:
                if key in saved_current:
                    continue
                desc = next((r["Job"] for r in current_rows if norm(r["Job"]) == key), "")
                if not desc:
                    continue
                plan = next((p for p in plan_rows if norm(p.get("desc") or "") == key), None)
                if plan is not None and 0 <= start_idx < PLAN_SLOTS:
                    years = (list(plan.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
                    years[start_idx] = 0.0
                    plan["years"] = years
                hit = next((it for it in specials if norm(it.get("desc") or "") == key), None)
                if hit is not None:
                    hit["actual"] = 0.0
                    hit["actual_budget"] = 0.0
            for key in budget_keys:
                if key in saved_budget:
                    continue
                plan = next((p for p in plan_rows if norm(p.get("desc") or "") == key), None)
                if plan is not None and 0 <= year_idx < PLAN_SLOTS:
                    years = (list(plan.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
                    years[year_idx] = 0.0
                    plan["years"] = years
                hit = next((it for it in specials if norm(it.get("desc") or "") == key), None)
                if hit is not None:
                    hit["yearly"] = 0.0

            for rec in kept_current:
                desc = str(rec.get("Job") or "").strip()
                spent = abs(cell_num(rec.get("Spent")))
                budgeted = abs(cell_num(rec.get("Budgeted")))
                plan = _plan_for(desc)
                if 0 <= start_idx < PLAN_SLOTS:
                    plan["years"][start_idx] = budgeted
                hit = _special_for(desc)
                hit["actual"] = spent
                hit["actual_budget"] = budgeted
            for rec in kept_budget:
                desc = str(rec.get("Job") or "").strip()
                nxt = abs(cell_num(rec.get("Amount")))
                plan = _plan_for(desc)
                if 0 <= year_idx < PLAN_SLOTS:
                    plan["years"][year_idx] = nxt
                hit = _special_for(desc)
                hit["yearly"] = nxt
                if fy_start == NOW_YEAR:
                    hit["this_budget"] = nxt

            def _empty_plan(plan):
                return not any(abs(float(y or 0)) > 0.5 for y in (plan.get("years") or []))

            still = set(saved_current) | set(saved_budget)
            st.session_state["ymp"] = [
                p for p in plan_rows
                if norm(p.get("desc") or "") in still or not _empty_plan(p)
            ]
            st.session_state.sections["special"] = [
                it for it in specials
                if norm(it.get("desc") or "") in still
                or float(it.get("actual") or 0) > 0.5
                or float(it.get("yearly") or 0) > 0.5
                or float(it.get("actual_budget") or 0) > 0.5
            ]
            st.session_state["_nonce_reserve_jobs"] = reserve_nonce + 1
            st.session_state["_nonce_special"] = int(st.session_state.get("_nonce_special") or 0) + 1
            st.session_state["ymp_nonce"] = int(st.session_state.get("ymp_nonce") or 0) + 1
            st.session_state.msg = "Reserve jobs saved. A deleted row is removed from that year. Spent comes off the closing. The budgeted year does not."
            st.rerun()
        opening = float(st.session_state.reserve_balance or 0)
        last = float(reserve_line.get("actual") or 0) if reserve_line is not None else 0.0
        spent_last = municipal_paid_by_reserve(st.session_state)
        if not st.session_state.special_in_ordinary:
            spent_last += sum(max(0.0, float(r.get("actual") or 0)) for r in (st.session_state.sections.get("special") or []))
        paid_over_actual = float(st.session_state.get("reserve_paid_over_actual") or 0)
        paid_over_budget = float(st.session_state.get("reserve_paid_over_budget") or 0)
        close_last = opening + last + reserve_interest(st.session_state, "actual") + paid_over_actual - spent_last
        plan = reserve_project_spend(st.session_state)
        close_next = close_last + contrib + reserve_interest(st.session_state, "yearly") + paid_over_budget - plan
        st.markdown(
            f"**Same totals as the reserve sheet**\n\n"
            f"- Opening at the start of the actual year: {money(opening)}\n"
            f"- Collected last year: {money(last)}\n"
            f"- Paid over, more than collected: {money(paid_over_actual)}\n"
            f"- Interest earned last year: {money(reserve_interest(st.session_state, 'actual'))}\n"
            f"- Spent in the actual year: {money(spent_last)}\n"
            f"- Left after last year: {money(close_last)}\n"
            f"- This year’s contribution: {money(contrib)}\n"
            f"- To pay over this year: {money(paid_over_budget)}\n"
            f"- Interest budgeted this year: {money(reserve_interest(st.session_state, 'yearly'))}\n"
            f"- This year’s plan: {money(plan)}\n"
            f"- Left after this year: {money(close_next)}"
        )
        st.caption("The opening box is the first day of the Actual year, not the year-end closing and not the balance today. Interest is added on its own line. It is not already inside the opening. Spent is what was paid. The plan for the budget year is not taken off the actual year.")

    with tabs[8]:
        st.subheader("PQ / levy schedule")
        st.caption("Levies use Ratio. The reserve uses PQ. If the file has only one column, both use it, and the message says so. Both columns should add to 1.")
        pq_here = st.file_uploader(
            "Upload unit ratios",
            type=["xlsx", "xls", "xlsm", "csv"],
            key="pq_tab_file",
        )
        if pq_here is not None:
            sig = f"{pq_here.name}:{getattr(pq_here, 'size', 0)}"
            if st.session_state.get("_pq_sig") != sig:
                try:
                    records, msg = parse_pq_upload(pq_here)
                    st.session_state.pq = records
                    st.session_state["_pq_sig"] = sig
                    st.session_state.msg = msg
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not read this ratio file: {e}")
        if not st.session_state.pq:
            st.info("No PQs loaded yet. On the left, load a unit file, or type how many units and click All units pay the same.")
        else:
            prev = pd.DataFrame(st.session_state.pq)
            if "Unit" not in prev.columns:
                prev = prev.rename(columns={prev.columns[0]: "Unit"})
            bills = pq_bill_lines(st.session_state)
            extra_cols = []
            n_units = max(len(prev), 1)
            for name, yearly, split in bills:
                if split != "count":
                    continue
                kind = facility_kind(name) or ""
                label = "Boathouse no." if kind == "boathouse" else "Boatport no."
                prev[label] = prev["Unit"].map(lambda u, k=kind: facility_qty(st.session_state, k, u))
                extra_cols.append(label)
            for name, yearly, split in bills:
                col = str(name)
                if col in ("Unit", "PQ"):
                    col = f"{name} levy"
                monthly = float(yearly or 0) / 12
                if name == "CSOS":
                    levy_base = approved_ordinary(st.session_state) / 12.0
                    prev[col] = (prev["PQ"].astype(float) * levy_base).map(csos_monthly_for_levy)
                elif split == "equal":
                    prev[col] = monthly / n_units
                elif split == "count":
                    kind = facility_kind(name) or ""
                    slots = facility_slots(st.session_state, kind)
                    qty = prev["Unit"].map(lambda u, k=kind: facility_qty(st.session_state, k, u))
                    prev[col] = 0.0 if slots < 1 else qty.astype(float) / slots * monthly
                else:
                    prev[col] = prev["PQ"].astype(float) * monthly
                extra_cols.append(col)
            if extra_cols:
                prev["Total monthly"] = prev[extra_cols].sum(axis=1)
            current_m = float(st.session_state.get("current_monthly_levy") or 0)
            last_year = ordinary_actual(st.session_state)
            last_m = current_m if current_m > 0.5 else ((last_year / 12.0) if last_year > 0.5 else 0.0)
            new_ordinary_m = approved_ordinary(st.session_state) / 12.0
            inside = reserve_inside_levy(st.session_state) and reserve_contribution(st.session_state) > 0.5
            reserve_m = reserve_contribution(st.session_state) / 12.0 if inside else 0.0
            prev["Pay now"] = prev["PQ"].astype(float) * last_m
            reserve_new_m = reserve_contribution(st.session_state) / 12.0
            reserve_old = 0.0
            for rr in st.session_state["sections"].get("levy") or []:
                if family(rr.get("desc") or "") == "reserve":
                    reserve_old = float(rr.get("actual") or 0)
            reserve_old_m = reserve_old / 12.0
            if inside:
                prev["Ordinary levy"] = prev["PQ"].astype(float) * (new_ordinary_m - reserve_m)
                prev["Reserve fund"] = prev["PQ"].astype(float) * reserve_m
                prev["Will pay this year"] = prev["Ordinary levy"] + prev["Reserve fund"]
                prev["Levy change"] = prev["Ordinary levy"] - prev["Pay now"]
                extra_cols = [c for c in extra_cols if c != "Levies"]
            else:
                prev["Will pay this year"] = prev["PQ"].astype(float) * new_ordinary_m
                prev["Levy change"] = prev["Will pay this year"] - prev["Pay now"]
            prev["Reserve change"] = (
                (reserve_new_m - reserve_old_m) / n_units
                if st.session_state.get("reserve_bill") == "equal"
                else prev["PQ"].astype(float) * (reserve_new_m - reserve_old_m)
            )
            csos_change = 0.0
            if "CSOS" in prev.columns:
                csos_change = prev["CSOS"] - prev["Pay now"].map(csos_monthly_for_levy)
            extra_change = 0.0
            for name, yearly, split in bills:
                if name in ("Levies", "Reserve Fund", "CSOS") or name not in prev.columns:
                    continue
                actual_m = 0.0
                for key in ("levy", "fixed", "hoa_income"):
                    for rr in st.session_state["sections"].get(key) or []:
                        desc = rr.get("desc") or ""
                        if desc == name or (name == "Insurance" and "insur" in desc.lower() and "claim" not in desc.lower()):
                            actual_m = float(rr.get("actual") or 0) / 12.0
                if split == "equal":
                    extra_change = extra_change + (prev[name] - actual_m / n_units)
                else:
                    extra_change = extra_change + (prev[name] - prev["PQ"].astype(float) * actual_m)
            prev["Total increase"] = prev["Levy change"] + prev["Reserve change"] + csos_change + extra_change
            if inside:
                ordered = ["Unit", "PQ", "Pay now", "Ordinary levy", "Reserve fund", "Will pay this year", "Levy change", "Reserve change", "Total increase"] + extra_cols
            else:
                ordered = ["Unit", "PQ", "Pay now", "Will pay this year", "Levy change", "Reserve change", "Total increase"] + extra_cols
            if extra_cols or inside:
                parts = (["Will pay this year"] if inside else []) + extra_cols
                prev["Total monthly"] = prev[parts].sum(axis=1) if parts else 0.0
                ordered.append("Total monthly")
            prev = prev[ordered]
            show = prev.copy()
            if show.columns.duplicated().any():
                show.columns = _dedupe_headers([str(c) for c in show.columns])
            if "PQ" in show.columns:
                show["PQ"] = show["PQ"].astype(float).round(6)
            money_cols = ["Pay now", "Will pay this year", "Levy change", "Reserve change", "Total increase"] + extra_cols
            if inside:
                money_cols += ["Ordinary levy", "Reserve fund", "Total monthly"]
            elif extra_cols:
                money_cols.append("Total monthly")
            for c in money_cols:
                if c in show.columns:
                    show[c] = show[c].astype(float).round(2)
            st.dataframe(show, use_container_width=True, hide_index=True)
            levy_sum = sum(float(y or 0) for _, y, _s in bills)
            if levy_sum < 1:
                st.warning(
                    "PQ shares are loaded, but levy rands are still 0. "
                    "Load the financial statement and WeConnectU Excel on the left, "
                    "then Save the cost tabs so ordinary / reserve / CSOS fill in."
                )
            else:
                st.caption("Monthly column totals: " + " · ".join(f"{n} {money(y/12)}" for n, y, _s in bills))
            st.caption(f"{len(prev)} units. PQ total {float(prev['PQ'].sum()):.6f} (should be about 1.000).")
            if inside:
                st.caption(
                    f"The reserve is inside the levy. Ordinary levy is {money(new_ordinary_m - reserve_m)} a month. "
                    f"Reserve fund is {money(reserve_m)} a month. "
                    f"Will pay this year is those two added: {money(new_ordinary_m)} a month for the whole complex. "
                    "That is the one levy. It is not a second charge."
                )
            elif current_m > 0.5:
                st.caption(
                    f"Pay now is the ordinary levy only ({money(current_m)} for the whole complex). "
                    f"Will pay this year is the new ordinary levy only ({money(new_ordinary_m)} for the whole complex). "
                    "Reserve, CSOS and insurance stay in their own columns. These two columns do not change the budget."
                )
            else:
                st.caption("Type the current ordinary levy on the left to fill Pay now. It does not change the budget.")

    if False:
        st.subheader("10-year maintenance plan")
        st.caption(
            "Upload and paste are on the left. Check or type the plan in this grid, including the year headings. "
            "100 000,00 means one hundred thousand. 10 000,00 means ten thousand, not one million. "
            "The comma is the cents. Paste the original plan, not a sheet this app already saved. "
            "The year on the left is the budget year, not the actual year. "
            f"For {budget_year_label(st.session_state)}, the spend year is {actual_year_label(st.session_state)}. "
            "A July to June complex shows 2025/2026 and 2026/2027. A January to December complex shows 2026 and 2027. "
            "First cycle is the year the job starts. Frequency is not a year. 10 means every 10 years. "
            "Current estimate is the whole project cost. It is not one of the year columns. "
            "Save writes the spend year and the budget year to the Reserve fund tab and to the Excel sheet. "
            "Spent, on the Reserve fund tab, is what was paid. The closing subtracts Spent, not the plan amount."
        )
        st.caption("Upload or paste the plan on the left. Check it in the grid below, then Save.")
        ymp_rows = []
        ylabels = [year_heading(st.session_state, y) for y in plan_column_years(st.session_state)]
        col_years = plan_column_years(st.session_state)
        for p in st.session_state.ymp:
            if not (p.get("desc") or "").strip() and not any(abs(float(y or 0)) > 0.5 for y in (p.get("years") or [])):
                continue
            rec = {
                "Project": p.get("desc") or "",
                "First cycle": p.get("first_cycle") or "",
                "Frequency": p.get("freq") or "",
                "Current estimate": cents_text(p.get("estimate") or 0),
            }
            years = p.get("years") or [0] * PLAN_SLOTS
            for i, cal in enumerate(col_years):
                rec[ylabels[i]] = cents_text(plan_amount(years, cal))
            rec["Note"] = p.get("note") or ""
            ymp_rows.append(rec)
        if not ymp_rows:
            ymp_rows = [{"Project": "", "First cycle": "", "Frequency": "", "Current estimate": "0,00", "Note": "", **{y: "0,00" for y in ylabels}}]
        nonce = int(st.session_state.get("ymp_nonce") or 0)
        year_cols = {
            y: st.column_config.TextColumn(y, help="100 000,00 means one hundred thousand. The comma is the cents. Do not drop it.")
            for y in ylabels
        }
        ed = st.data_editor(
            pd.DataFrame(ymp_rows),
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key=f"ymp_grid_{nonce}",
            column_config={
                "Project": st.column_config.TextColumn("Project", width="large", help="The full name. Click the cell if it looks cut off."),
                "Current estimate": st.column_config.TextColumn("Current estimate", help="100 000,00 means one hundred thousand."),
                "Note": st.column_config.TextColumn("Note", width="large", help="The words that sat to the right of the years, such as a prediction note."),
                **year_cols,
            },
        )
        st.caption("Scroll to the right for the later years. Click a project name to see the full words. The note from the right of the plan is in the Note column.")
        if st.button("Save 10-year plan", type="primary"):
            kept = []
            old_by_name = {norm(p.get("desc") or ""): p for p in (st.session_state.ymp or [])}
            for _, r in ed.iterrows():
                desc = clean_note(r.get("Project"))
                years = [0.0] * PLAN_SLOTS
                prev = old_by_name.get(norm(desc or ""))
                if prev:
                    years = (list(prev.get("years") or []) + [0.0] * PLAN_SLOTS)[:PLAN_SLOTS]
                for i, cal in enumerate(col_years):
                    idx = cal - PLAN_BASE
                    if 0 <= idx < PLAN_SLOTS:
                        years[idx] = cell_num(r.get(ylabels[i]))
                if not desc and not any(abs(y) > 0.5 for y in years):
                    continue
                kept.append({
                    "desc": desc,
                    "first_cycle": clean_note(r.get("First cycle")),
                    "freq": clean_note(r.get("Frequency")),
                    "estimate": cell_num(r.get("Current estimate")),
                    "years": years,
                    "note": clean_note(r.get("Note")),
                })
            n = replace_plan(st.session_state, kept)
            st.session_state["ymp_nonce"] = nonce + 1
            st.success(f"Saved {len(kept)} projects. The Reserve fund tab and the reserve sheet use this plan. Deleted rows stay deleted.")
            st.rerun()

    if False:
        show_pr_notes(st.session_state)

    with tabs[9]:
        st.subheader("Download Excel")
        st.caption("Budget, Reserve, PQ, 10-year plan and two short AGM pages. Yellow cells are Budgeted Yearly. The levy follows the rand.")
        st.checkbox(
            "Show % in all the sections",
            key="show_pct",
            help="Adds the % column on every line in every section. The % follows the rand. It does not change the levy.",
        )
        st.checkbox(
            "Show the % on top",
            key="show_levy_pct",
            help="Puts the ordinary levy increase % above the meeting block on the Budget sheet. The reserve % stays at the top of the Reserve sheet. It does not change the levy.",
        )
        st.checkbox(
            "Rand value",
            key="show_rand_value",
            help="The amounts on the sheet stay in rand. Leave this on. It does not change the levy.",
        )
        st.checkbox(
            "Include the estimate for 10 months",
            key="show_estimate_note",
            help="Adds a notice on the Budget sheet: the Actual column is an estimate, based on 10 months. It does not change the levy.",
        )
        st.checkbox(
            "Show the % on the AGM pack",
            key="show_agm_pct",
            help="The AGM pack is two short pages for the owners, filled from this complex. Tick this to show the ordinary levy % and the reserve %. Untick it and only the rand is shown. It does not change the levy.",
        )
        if not st.session_state.complex_name:
            st.warning("Type the complex name in the sidebar first.")
        elif st.button("Build Excel file", type="primary"):
            xls = generate_excel(st.session_state)
            st.session_state["xlsx"] = xls.getvalue()
            st.session_state["_xlsx_pct"] = bool(st.session_state.get("show_pct"))
            st.session_state["_xlsx_levy_pct"] = bool(st.session_state.get("show_levy_pct"))
            st.session_state["_xlsx_note"] = bool(st.session_state.get("show_estimate_note"))
            st.session_state["_xlsx_agm_pct"] = bool(st.session_state.get("show_agm_pct", True))
            st.session_state["_xlsx_gl"] = bool(st.session_state.get("show_gl_col", True))
            st.session_state["_xlsx_monthly"] = bool(st.session_state.get("show_monthly", True))
            st.session_state["_xlsx_notes"] = bool(st.session_state.get("show_notes", True))
            st.session_state["_xlsx_hide"] = tuple(bool(st.session_state.get("excel_hide_" + k)) for k in EXCEL_SECTION_KEYS)
            st.session_state["_xlsx_decision"] = (
                st.session_state.get("levy_approve_mode") or "costs",
                round(float(st.session_state.get("levy_approved_pct") or 0), 4),
                round(float(st.session_state.get("levy_approved_amount") or 0), 2),
                round(float(st.session_state.get("current_monthly_levy") or 0), 2),
                st.session_state.get("reserve_mode") or "amount",
                round(float(st.session_state.get("reserve_amount") or 0), 2),
            )
        built = st.session_state.get("xlsx")
        decision_now = (
            st.session_state.get("levy_approve_mode") or "costs",
            round(float(st.session_state.get("levy_approved_pct") or 0), 4),
            round(float(st.session_state.get("levy_approved_amount") or 0), 2),
            round(float(st.session_state.get("current_monthly_levy") or 0), 2),
            st.session_state.get("reserve_mode") or "amount",
            round(float(st.session_state.get("reserve_amount") or 0), 2),
        )
        stale = built and (
            st.session_state.get("_xlsx_pct") != bool(st.session_state.get("show_pct"))
            or st.session_state.get("_xlsx_levy_pct") != bool(st.session_state.get("show_levy_pct"))
            or st.session_state.get("_xlsx_note") != bool(st.session_state.get("show_estimate_note"))
            or st.session_state.get("_xlsx_agm_pct") != bool(st.session_state.get("show_agm_pct", True))
            or st.session_state.get("_xlsx_gl") != bool(st.session_state.get("show_gl_col", True))
            or st.session_state.get("_xlsx_monthly") != bool(st.session_state.get("show_monthly", True))
            or st.session_state.get("_xlsx_notes") != bool(st.session_state.get("show_notes", True))
            or st.session_state.get("_xlsx_hide") != tuple(bool(st.session_state.get("excel_hide_" + k)) for k in EXCEL_SECTION_KEYS)
            or st.session_state.get("_xlsx_decision") != decision_now
        )
        if stale:
            st.info("A sheet choice changed. Click Build Excel file again, then download. The file already waiting is the previous one.")
        elif built:
            name = re.sub(r"\s+", "_", st.session_state.complex_name)
            st.download_button(
                "Download budget Excel",
                data=st.session_state["xlsx"],
                file_name=f"Budget_{name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    if False:
        st.subheader("After the meeting")
        st.caption(
            "This does not change the other tabs. It builds a copy. "
            "The levy becomes what the meeting agreed. Only Repairs and Maintenance moves, so the two sides match. "
            "Management fees, insurance, the city bill, salaries, CSOS and the reserve stay as they are."
        )
        use_upload = st.radio(
            "Which budget?",
            ["screen", "file"],
            format_func=lambda x: "The budget on this screen" if x == "screen" else "Upload an Excel from this app",
            key="meeting_source",
        )
        uploaded_budget = None
        if use_upload == "file":
            uploaded_budget = st.file_uploader(
                "Excel previously downloaded from this app",
                type=["xlsx"],
                key="meeting_upload",
            )
        meet_mode = st.radio(
            "What did the meeting agree?",
            ["costs", "hold", "pct", "amount"],
            format_func=lambda x: {
                "costs": "What the costs need",
                "hold": "Same as last year’s ordinary levy (no increase)",
                "pct": "A % on last year’s levies",
                "amount": "A rand amount for the year",
            }[x],
            key="meeting_mode",
        )
        meet_pct = 0.0
        meet_amount = 0.0
        if meet_mode == "pct":
            meet_pct = st.number_input(
                "Agreed % (type 10 for 10%)",
                step=0.5,
                key="meeting_pct",
                help="10 means last year’s ordinary levy plus 10%. Repairs move by the difference.",
            )
        elif meet_mode == "amount":
            meet_amount = st.number_input(
                "Agreed amount for the year",
                min_value=0.0,
                step=1000.0,
                key="meeting_amount",
            )
        source_state = None
        source_error = ""
        if use_upload == "file":
            if uploaded_budget is None:
                source_error = "Upload the Excel first."
            else:
                try:
                    source_state = restore_from_app_excel(uploaded_budget.getvalue())
                except Exception:
                    source_error = "That file could not be read. Use an Excel downloaded from this app."
        else:
            source_state = st.session_state
        if source_error:
            st.warning(source_error)
        elif source_state is not None:
            try:
                _copy, _report = meeting_balance_copy(source_state, meet_mode, meet_pct, meet_amount)
            except Exception:
                st.error("This budget could not be copied. Save the other tabs first, then open this tab again.")
                _copy, _report = None, None
            if _report is not None:
                c1, c2, c3 = st.columns(3)
                c1.metric("Last year’s levy", money(_report["last"]))
                c2.metric("What the costs need", money(_report["costs"]))
                c3.metric("Levy on the copy", money(_report["agreed"]))
                repair_move = sum(r["change"] for r in _report["rows"])
                if meet_mode == "costs" or abs(_report["gap"]) < 0.5:
                    st.caption("Repairs stay as they are. The meeting took what the costs need, or the levy already matches.")
                elif repair_move < -0.5:
                    st.caption(f"Repairs go down by {money(abs(repair_move))}. The other costs do not change.")
                elif repair_move > 0.5:
                    st.caption(f"Repairs go up by {money(repair_move)}. The other costs do not change.")
                if abs(_report["short"]) > 1:
                    st.warning(
                        f"Repairs are not large enough to take the whole difference. "
                        f"{money(abs(_report['short']))} is still unmatched. The copy shows that gap."
                    )
                if _report["rows"]:
                    st.dataframe(
                        pd.DataFrame(_report["rows"]),
                        hide_index=True,
                        column_config={
                            "line": "Repair line",
                            "before": st.column_config.NumberColumn("Before", format="R %.2f"),
                            "after": st.column_config.NumberColumn("After", format="R %.2f"),
                            "change": st.column_config.NumberColumn("Change", format="R %.2f"),
                        },
                    )
                if st.button("Build the WeConnectU copy", type="primary", key="meeting_build"):
                    packed = generate_excel(_copy)
                    packed = stamp_calculated_values(packed)
                    packed = add_wcu_list(packed, _copy)
                    st.session_state["meeting_xlsx"] = packed.getvalue()
                if st.session_state.get("meeting_xlsx"):
                    who = (source_state.get("complex_name") if isinstance(source_state, dict) else st.session_state.complex_name) or "budget"
                    who = re.sub(r"\s+", "_", str(who))
                    st.download_button(
                        "Download the copy",
                        data=st.session_state["meeting_xlsx"],
                        file_name=f"WeConnectU_{who}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="meeting_download",
                    )


if __name__ == "__main__":
    main()
