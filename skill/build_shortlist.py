"""
Investor Shortlist Builder
==========================

Generates a branded Excel investor shortlist (2 tabs: Cover page + 31-column
Investors table with full transaction pipeline).

All sensitive config (Dropcontact API key, local DB paths, branding) is loaded
from `config.yaml` in the same folder as this script. See `config.example.yaml`
for the schema.

Repo : https://github.com/hectelion-sa/claude-investor-shortlist
License: MIT
"""
from __future__ import annotations

import json
import os
import sys
import time
import urllib.parse
import urllib.request
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import yaml  # type: ignore
except ImportError:
    print("ERROR: PyYAML not installed. Run: python -m pip install pyyaml", file=sys.stderr)
    raise

try:
    import openpyxl  # type: ignore
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: python -m pip install openpyxl", file=sys.stderr)
    raise


__version__ = "1.0.0"


# ============================================================================
# Configuration loading
# ============================================================================

DEFAULT_BRAND = {
    "firm_name": "Your Firm Name",
    "firm_tagline": "Independent M&A advisory",
    "primary_color": "182E4E",
    "secondary_color": "0E2841",
    "accent_pale": "DCEAF7",
    "accent_green": "6FCF9A",
    "accent_orange": "FFC000",
    "accent_grey": "F2F2F2",
    "alert_red": "C00000",
    "border_grey": "D9D9D9",
    "font_family": "Cardo",
    "logo_path": "",
}


def load_config(config_path: str | Path | None = None) -> dict[str, Any]:
    """Load config.yaml from the script folder (or a custom path).

    Returns a dict with sensible defaults filled in. Missing keys never crash —
    they fall back to DEFAULT_BRAND and empty lists.
    """
    if config_path is None:
        config_path = Path(__file__).parent / "config.yaml"
    config_path = Path(config_path)

    if not config_path.exists():
        # Fall back to config.example.yaml in the same folder
        example_path = config_path.parent / "config.example.yaml"
        if example_path.exists():
            print(
                f"WARNING: {config_path.name} not found, loading {example_path.name} (defaults only).",
                file=sys.stderr,
            )
            config_path = example_path
        else:
            print(
                f"ERROR: neither {config_path.name} nor config.example.yaml found in {config_path.parent}.",
                file=sys.stderr,
            )
            return {"brand": DEFAULT_BRAND.copy()}

    with open(config_path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f) or {}

    # Fill brand defaults
    brand = cfg.get("brand", {}) or {}
    for k, v in DEFAULT_BRAND.items():
        brand.setdefault(k, v)
    cfg["brand"] = brand

    # Ensure list-typed fields exist
    cfg.setdefault("local_databases", [])
    cfg.setdefault("dropcontact", {})
    cfg["dropcontact"].setdefault("poll_interval_seconds", 15)
    cfg["dropcontact"].setdefault("max_poll_attempts", 40)
    cfg.setdefault("outlook", {"scan_contacts": False, "extra_contact_folders": []})
    cfg.setdefault("output", {})
    cfg["output"].setdefault("default_folder", str(Path.home() / "Documents" / "Shortlists"))
    cfg["output"].setdefault(
        "filename_template", "{client} - Investisseurs - Shortlist - {mandate} - Draft - {date}.xlsx"
    )
    cfg.setdefault("defaults", {})
    cfg["defaults"].setdefault("prepared_by_initials", "")

    return cfg


def get_dropcontact_api_key(config: dict[str, Any]) -> str:
    """Resolve Dropcontact API key from config.yaml or env var.

    Order of precedence: env DROPCONTACT_API_KEY > config['dropcontact']['api_key'].
    Returns empty string if neither is set — caller decides whether to skip
    enrichment or abort.
    """
    env_key = os.environ.get("DROPCONTACT_API_KEY", "").strip()
    if env_key:
        return env_key
    return (config.get("dropcontact") or {}).get("api_key", "").strip()


# ============================================================================
# 31-column layout
# ============================================================================

COLUMNS = [
    ("#",                                                                    4),
    ("Category",                                                            24),
    ("Investor",                                                            34),
    ("Country",                                                             10),
    ("City / Region",                                                       20),
    ("Type",                                                                30),
    ("Focus / Specialty",                                                   50),
    ("Civ.",                                                                 6),
    ("First name",                                                          14),
    ("Last name",                                                           18),
    ("Title / Role",                                                        32),
    ("Email",                                                               42),
    ("Phone",                                                               18),
    ("Website",                                                             24),
    ("Score",                                                                7),
    ("Type",                                                                14),  # pipeline: Hot/Warm/Cold lead
    ("Status",                                                              14),  # Not contacted / Contacted / etc
    ("Contacted by",                                                        12),
    ("Last contact",                                                        14),
    ("First intent email sent",                                             14),
    ("Email date",                                                          14),
    ("Teaser sent",                                                         12),
    ("NDA sent",                                                            12),
    ("Teaser & NDA date",                                                   16),
    ("IM and process letter sent",                                          18),
    ("IM & process letter date",                                            18),
    ("Management presentation (pitch) date",                                18),
    ("MBO/LOI reception date",                                              18),
    ("Dataroom opening",                                                    16),
    ("Signing",                                                             12),
    ("Closing",                                                             12),
]


# ============================================================================
# Dropcontact API
# ============================================================================

def call_dropcontact_batch(
    contacts: list[dict[str, str]],
    api_key: str,
    poll_interval: int = 15,
    max_attempts: int = 40,
) -> list[dict[str, str]]:
    """Enrich a batch of {first_name, last_name, company, website} contacts.

    Returns a list of dicts with {email, qualification, phone}. Empty list if
    api_key missing or API call fails.
    """
    if not api_key:
        return []
    if not contacts:
        return []

    payload = json.dumps({"data": contacts, "siren": False}).encode("utf-8")
    req = urllib.request.Request(
        "https://api.dropcontact.io/batch",
        data=payload,
        headers={"Content-Type": "application/json", "X-Access-Token": api_key},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            result = json.loads(resp.read().decode("utf-8"))
    except Exception as e:
        print(f"WARNING: Dropcontact request failed: {e}", file=sys.stderr)
        return []

    request_id = result.get("request_id")
    if not request_id:
        return []

    poll_result: dict[str, Any] = {}
    for _ in range(max_attempts):
        time.sleep(poll_interval)
        poll_req = urllib.request.Request(
            f"https://api.dropcontact.io/batch/{request_id}",
            headers={"X-Access-Token": api_key},
            method="GET",
        )
        try:
            with urllib.request.urlopen(poll_req, timeout=30) as resp:
                poll_result = json.loads(resp.read().decode("utf-8"))
        except Exception as e:
            print(f"WARNING: Dropcontact poll failed: {e}", file=sys.stderr)
            continue
        if poll_result.get("success") or poll_result.get("data"):
            break

    enriched: list[dict[str, str]] = []
    for item in poll_result.get("data", []):
        dc_emails = item.get("email", [])
        if isinstance(dc_emails, dict):
            dc_emails = [dc_emails]
        elif isinstance(dc_emails, str):
            dc_emails = [{"email": dc_emails, "qualification": "?"}]
        email = dc_emails[0].get("email", "") if dc_emails else ""
        qual = dc_emails[0].get("qualification", "Non trouvé") if dc_emails else "Non trouvé"
        phones = item.get("phone", [])
        if isinstance(phones, list) and phones:
            phone = phones[0].get("number", "") if isinstance(phones[0], dict) else str(phones[0])
        else:
            phone = ""
        enriched.append({"email": email, "qualification": qual, "phone": phone})
    return enriched


def linkedin_search_url(first: str, last: str, company: str) -> str:
    """Generate a LinkedIn people search URL — useful as a verification fallback."""
    if not first or not last:
        return ""
    keywords = f"{first} {last} {company}".strip()
    return f"https://www.linkedin.com/search/results/people/?keywords={urllib.parse.quote(keywords)}"


# ============================================================================
# Excel — Cover page
# ============================================================================

def build_cover_sheet(ws, config: dict[str, Any], brand: dict[str, str]) -> None:
    """Minimal cover page: 6 lines (B2 / B5 / B6 / B8 / B9 / B10).

    No statistics, sources or legend — those go in the post-generation chat
    summary, not in the file.
    """
    ws.sheet_view.showGridLines = False

    primary = brand["primary_color"]
    secondary = brand["secondary_color"]
    font = brand["font_family"]

    ws["B2"] = brand["firm_name"]
    ws["B2"].font = Font(name=font, size=14, color=primary, italic=True)

    ws["B5"] = f"{config['client']} — {config['mandate']}"
    ws["B5"].font = Font(name=font, size=25, color=primary)

    ws["B6"] = config.get("subtitle", "Investor shortlist")
    ws["B6"].font = Font(name=font, size=18, color=secondary, italic=True)

    ws["B8"] = f"Prepared for: {config['prepared_for']}"
    ws["B8"].font = Font(name=font, size=11, color=secondary)

    ws["B9"] = f"Date: {config['date']}"
    ws["B9"].font = Font(name=font, size=11, color=secondary)

    ws["B10"] = config.get("targets_line", "")
    ws["B10"].font = Font(name=font, size=11, color=secondary)

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 70


# ============================================================================
# Excel — Investors table
# ============================================================================

def build_investors_sheet(
    ws,
    config: dict[str, Any],
    brand: dict[str, str],
    investors: list[dict[str, Any]],
) -> None:
    """31-column investor table with the transaction pipeline.

    Columns 1-15 are populated from the `investors` list.
    Columns 16-31 are left empty (filled manually as the deal progresses).
    """
    ws.sheet_view.showGridLines = False

    primary = brand["primary_color"]
    secondary = brand["secondary_color"]
    font = brand["font_family"]
    border_grey = brand["border_grey"]

    ws.cell(row=1, column=2, value=f"Investor shortlist — {config['client']} ({config['mandate']})").font = Font(
        name=font, size=18, color=primary
    )
    ws.cell(row=2, column=2, value=config.get("subtitle2", "")).font = Font(
        name=font, size=11, color=secondary, italic=True
    )

    HEADER_ROW = 4
    thin = Side(border_style="thin", color=border_grey)
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor=primary)
    header_font = Font(name=font, size=11, color="FFFFFF", bold=True)
    header_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for i, (h, w) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=HEADER_ROW, column=i, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border_thin
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[HEADER_ROW].height = 32

    data_font = Font(name=font, size=10, color="000000")
    data_font_bold = Font(name=font, size=10, color=primary, bold=True)
    score_fills = {
        5: PatternFill("solid", fgColor=brand["accent_green"]),
        4: PatternFill("solid", fgColor=brand["accent_pale"]),
        3: PatternFill("solid", fgColor=brand["accent_grey"]),
        2: PatternFill("solid", fgColor=brand["accent_orange"]),
        0: PatternFill("solid", fgColor=brand["alert_red"]),
    }
    initials = config.get("prepared_by_initials", "")

    for ridx, inv in enumerate(investors, start=HEADER_ROW + 1):
        vals_main = [
            inv.get("n", ridx - HEADER_ROW),
            inv.get("category", ""),
            inv.get("name", ""),
            inv.get("country", ""),
            inv.get("city", ""),
            inv.get("type", ""),
            inv.get("focus", ""),
            inv.get("civ", ""),
            inv.get("first_name", ""),
            inv.get("last_name", ""),
            inv.get("title", ""),
            inv.get("email", ""),
            inv.get("phone", ""),
            inv.get("website", ""),
            inv.get("score", 3),
        ]
        # Pipeline cols 16-31: empty at creation, except "Contacted by" defaults to initials
        vals_pipeline: list[Any] = [""] * 16
        vals_pipeline[2] = initials  # col 18 = "Contacted by"

        for cidx, v in enumerate(vals_main + vals_pipeline, start=1):
            cell = ws.cell(row=ridx, column=cidx, value=v)
            cell.font = data_font
            cell.border = border_thin
            cell.alignment = Alignment(vertical="top", wrap_text=True)

            if cidx == 3:  # Investor
                cell.font = data_font_bold
            if cidx == 12 and v:  # Email
                cell.hyperlink = f"mailto:{v}"
                cell.font = Font(name=font, size=10, color="0563C1", underline="single")
            if cidx == 14 and v:  # Website
                site = str(v).strip()
                if site:
                    cell.hyperlink = site if site.startswith("http") else f"https://{site}"
                    cell.font = Font(name=font, size=10, color="0563C1", underline="single")
            if cidx == 15:  # Score
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name=font, size=10, color=primary, bold=True)
                try:
                    score_val = int(v) if isinstance(v, (int, float)) else 0
                except (ValueError, TypeError):
                    score_val = 0
                fill = score_fills.get(score_val)
                if fill:
                    cell.fill = fill
                if score_val == 0:
                    cell.font = Font(name=font, size=10, color="FFFFFF", bold=True)

        ws.row_dimensions[ridx].height = 70

    ws.freeze_panes = ws.cell(row=HEADER_ROW + 1, column=4)


# ============================================================================
# Stats summary (returned to caller — NOT written to file)
# ============================================================================

def compute_stats(investors: list[dict[str, Any]]) -> dict[str, Any]:
    """Return enrichment statistics for the post-generation chat summary."""
    by_cat: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"n": 0, "scores": [], "nominative": 0, "catch": 0, "standard": 0}
    )
    for inv in investors:
        c = by_cat[inv.get("category", "Other")]
        c["n"] += 1
        if inv.get("score"):
            c["scores"].append(inv["score"])
        qual = (inv.get("qual") or "").lower()
        if "nominat" in qual:
            c["nominative"] += 1
        elif "catch" in qual:
            c["catch"] += 1
        elif "standard" in qual:
            c["standard"] += 1

    total = len(investors)
    nominative = sum(d["nominative"] for d in by_cat.values())
    catch = sum(d["catch"] for d in by_cat.values())
    standard = sum(d["standard"] for d in by_cat.values())
    clarifier = sum(
        1 for inv in investors if "clarif" in (inv.get("qual") or "").lower()
    )
    operational = nominative + catch
    pct_operational = round(100 * operational / max(1, total))

    return {
        "total": total,
        "nominative": nominative,
        "catch": catch,
        "standard": standard,
        "clarifier": clarifier,
        "operational": operational,
        "pct_operational": pct_operational,
        "by_category": dict(by_cat),
    }


# ============================================================================
# Main entry point
# ============================================================================

def build_shortlist(
    config: dict[str, Any],
    investors: list[dict[str, Any]],
    out_path: str | Path,
    brand_override: dict[str, str] | None = None,
) -> tuple[str, dict[str, Any]]:
    """Generate the Excel shortlist.

    Args:
        config: dict with keys: client, mandate, prepared_for, date, subtitle (opt),
                subtitle2 (opt), targets_line (opt), prepared_by_initials (opt).
        investors: list of dicts with keys: n, category, name, country, city, type,
                   focus, civ, first_name, last_name, title, email, phone, website,
                   score, qual (qualification — for stats).
        out_path: absolute path to write the .xlsx
        brand_override: optional dict to override brand defaults

    Returns:
        (output_path, stats_dict)
    """
    # Load brand (from config.yaml in script folder, unless override provided)
    if brand_override is not None:
        brand = {**DEFAULT_BRAND, **brand_override}
    else:
        cfg = load_config()
        brand = cfg.get("brand", DEFAULT_BRAND.copy())

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws_cover = wb.active
    ws_cover.title = "Cover page"
    build_cover_sheet(ws_cover, config, brand)

    ws_inv = wb.create_sheet("Investors")
    build_investors_sheet(ws_inv, config, brand, investors)

    wb.save(out_path)
    stats = compute_stats(investors)
    return str(out_path), stats


# ============================================================================
# Example usage (smoke test)
# ============================================================================

if __name__ == "__main__":
    print(f"build_shortlist version {__version__}")
    print()
    print("Smoke test — generating a placeholder file with 1 row…")

    cfg = {
        "client": "Example SA",
        "mandate": "Fundraise",
        "prepared_for": "Mr John Doe, CEO Example SA",
        "date": datetime.now().strftime("%d %b %Y"),
        "subtitle": "Investor shortlist — Series A (test)",
        "subtitle2": "Smoke test",
        "targets_line": "Targets: 1 placeholder investor",
        "prepared_by_initials": "XYZ",
    }
    sample = [
        {
            "n": 1, "category": "VC Tech CH", "name": "Test Capital",
            "country": "🇨🇭 Switzerland", "city": "Zurich", "type": "Early-stage VC",
            "focus": "Series A SaaS B2B", "civ": "Mr", "first_name": "Jane",
            "last_name": "Doe", "title": "Managing Partner",
            "email": "jane.doe@testcapital.example", "qual": "Nominative",
            "phone": "+41 44 000 00 00", "website": "testcapital.example", "score": 5,
        },
    ]
    out = str(Path.home() / "Documents" / "investor_shortlist_smoke.xlsx")
    path, stats = build_shortlist(cfg, sample, out)
    print(f"OK — wrote: {path}")
    print(f"Stats: {stats['operational']}/{stats['total']} operational emails ({stats['pct_operational']}%)")
