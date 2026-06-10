"""
Citation Campaign Tracker Builder
Migrates audit data into a styled agency .xlsx workbook with three sheets:
  1. Source of Truth  – canonical NAP, Config A phone plan, seed, categories, descriptions
  2. Cleanup Tracker  – every listing classified (Tier, Phone Found, Seed Covers?, Disposition, Priority)
  3. Build / Aggregators / Summary – baseline accuracy
"""

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import json, sys, os

# ── Palette ───────────────────────────────────────────────────────────────────
NAVY      = "1F3864"
TEAL      = "2E75B6"
MINT      = "D9EAD3"
GOLD      = "FFE599"
RED_LIGHT = "FCE4D6"
GREY_ROW  = "F2F2F2"
WHITE     = "FFFFFF"
GREEN     = "00B050"
RED       = "C00000"
ORANGE    = "ED7D31"

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(border_style=style, color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def hdr_font(color=WHITE, bold=True, size=11):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def body_font(bold=False, color="000000", size=10):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

# ── Helpers ────────────────────────────────────────────────────────────────────
def set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def freeze(ws, cell="A2"):
    ws.freeze_panes = cell

def write_header_row(ws, row_num, headers, fill_color, font_color=WHITE, height=22):
    ws.row_dimensions[row_num].height = height
    for col_idx, (label, width) in enumerate(headers, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=label)
        cell.fill = fill(fill_color)
        cell.font = hdr_font(color=font_color)
        cell.alignment = center()
        cell.border = border()
        ws.column_dimensions[get_column_letter(col_idx)].width = width

def style_row(ws, row_num, num_cols, row_fill, font_color="000000"):
    for c in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=c)
        cell.fill = fill(row_fill)
        cell.font = body_font(color=font_color)
        cell.alignment = left()
        cell.border = border()

# ── Sheet 1 – Source of Truth ─────────────────────────────────────────────────
def build_source_of_truth(wb, sot: dict):
    ws = wb.create_sheet("Source of Truth")
    ws.sheet_view.showGridLines = False

    # Title banner
    ws.merge_cells("A1:G1")
    t = ws["A1"]
    t.value = "SOURCE OF TRUTH — Canonical NAP & Campaign Config"
    t.fill = fill(NAVY)
    t.font = Font(name="Calibri", bold=True, color=WHITE, size=14)
    t.alignment = center()
    ws.row_dimensions[1].height = 30

    # NAP Section header
    ws.merge_cells("A2:G2")
    s = ws["A2"]
    s.value = "CANONICAL NAP"
    s.fill = fill(TEAL)
    s.font = hdr_font()
    s.alignment = center()
    ws.row_dimensions[2].height = 18

    nap_fields = [
        ("Business Legal Name", sot.get("business_name", "")),
        ("DBA / Brand Name",    sot.get("dba", "")),
        ("Street Address",      sot.get("street", "")),
        ("City",                sot.get("city", "")),
        ("State",               sot.get("state", "")),
        ("ZIP Code",            sot.get("zip", "")),
        ("Primary Phone",       sot.get("primary_phone", "")),
        ("Website URL",         sot.get("website", "")),
    ]
    for i, (label, value) in enumerate(nap_fields, start=3):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        ws.cell(row=i, column=1, value=label).fill = fill(MINT)
        ws.cell(row=i, column=1).font = body_font(bold=True)
        ws.cell(row=i, column=1).border = border()
        ws.cell(row=i, column=1).alignment = left()
        v = ws.cell(row=i, column=2, value=value)
        v.fill = fill(row_fill)
        v.font = body_font()
        v.border = border()
        v.alignment = left()
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=7)

    next_row = len(nap_fields) + 3 + 1

    # Config A Phone Plan
    ws.merge_cells(f"A{next_row}:G{next_row}")
    h = ws.cell(row=next_row, column=1, value="CONFIG A — PHONE PLAN")
    h.fill = fill(TEAL)
    h.font = hdr_font()
    h.alignment = center()
    ws.row_dimensions[next_row].height = 18
    next_row += 1

    phone_headers = [
        ("Label", 22), ("Tracking Number", 22), ("Forward To", 22),
        ("Use Case", 30), ("Active?", 12), ("Notes", 40),
    ]
    write_header_row(ws, next_row, phone_headers, NAVY)
    next_row += 1

    for i, plan in enumerate(sot.get("phone_plan", [])):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        row = [
            plan.get("label", ""),
            plan.get("tracking_number", ""),
            plan.get("forward_to", ""),
            plan.get("use_case", ""),
            plan.get("active", "Yes"),
            plan.get("notes", ""),
        ]
        for c, val in enumerate(row, start=1):
            cell = ws.cell(row=next_row, column=c, value=val)
            cell.fill = fill(row_fill)
            cell.font = body_font()
            cell.border = border()
            cell.alignment = left()
        next_row += 1

    next_row += 1

    # Seed & Categories
    ws.merge_cells(f"A{next_row}:G{next_row}")
    h2 = ws.cell(row=next_row, column=1, value="SEED & CATEGORY CONFIG")
    h2.fill = fill(TEAL)
    h2.font = hdr_font()
    h2.alignment = center()
    ws.row_dimensions[next_row].height = 18
    next_row += 1

    config_fields = [
        ("Primary Seed Keyword",    sot.get("primary_seed", "")),
        ("Secondary Seeds",         ", ".join(sot.get("secondary_seeds", []))),
        ("Primary Category",        sot.get("primary_category", "")),
        ("Additional Categories",   ", ".join(sot.get("additional_categories", []))),
        ("Short Description (160)", sot.get("short_description", "")),
        ("Long Description",        sot.get("long_description", "")),
    ]
    for i, (label, value) in enumerate(config_fields, start=next_row):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        lbl = ws.cell(row=i, column=1, value=label)
        lbl.fill = fill(MINT)
        lbl.font = body_font(bold=True)
        lbl.border = border()
        lbl.alignment = left()
        v = ws.cell(row=i, column=2, value=value)
        v.fill = fill(row_fill)
        v.font = body_font()
        v.border = border()
        v.alignment = left()
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=7)
        ws.row_dimensions[i].height = 40 if label == "Long Description" else 18

    ws.column_dimensions["A"].width = 28
    freeze(ws, "A3")


# ── Sheet 2 – Cleanup Tracker ─────────────────────────────────────────────────
def build_cleanup_tracker(wb, listings: list):
    ws = wb.create_sheet("Cleanup Tracker")
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:M1")
    t = ws["A1"]
    t.value = "CLEANUP TRACKER — Full Listing Audit"
    t.fill = fill(NAVY)
    t.font = Font(name="Calibri", bold=True, color=WHITE, size=14)
    t.alignment = center()
    ws.row_dimensions[1].height = 30

    headers = [
        ("#",              5),
        ("Platform / Directory", 28),
        ("Listing Name Found",   30),
        ("Tier",                 10),
        ("Phone Found",          20),
        ("Matches Config A?",    18),
        ("Seed Covers?",         16),
        ("Address Match?",       16),
        ("Disposition",          22),
        ("Priority",             14),
        ("URL / Profile Link",   38),
        ("Claimed?",             12),
        ("Notes",                40),
    ]
    write_header_row(ws, 2, headers, TEAL)
    freeze(ws, "A3")

    # Data validations
    dv_tier = DataValidation(type="list", formula1='"Tier 1,Tier 2,Tier 3"', allow_blank=True)
    dv_disp = DataValidation(type="list", formula1='"Update,Claim & Update,Delete,Suppress,Monitor,Already Correct"', allow_blank=True)
    dv_prio = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=True)
    dv_yn   = DataValidation(type="list", formula1='"Yes,No,Partial,N/A"', allow_blank=True)
    for dv in [dv_tier, dv_disp, dv_prio, dv_yn]:
        ws.add_data_validation(dv)

    TIER_COLORS = {"Tier 1": "D9EAD3", "Tier 2": GOLD, "Tier 3": "FCE4D6"}
    PRIO_COLORS = {"High": "C00000", "Medium": ORANGE, "Low": GREEN}
    DISP_FILLS  = {
        "Update":          "FFF2CC",
        "Claim & Update":  "D9EAD3",
        "Delete":          "FCE4D6",
        "Suppress":        "FCE4D6",
        "Monitor":         "DAE8FC",
        "Already Correct": "D9EAD3",
    }

    for i, listing in enumerate(listings, start=3):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        style_row(ws, i, len(headers), row_fill)

        tier      = listing.get("tier", "")
        prio      = listing.get("priority", "")
        disp      = listing.get("disposition", "")
        phone_ok  = listing.get("matches_config_a", "")
        seed_ok   = listing.get("seed_covers", "")
        addr_ok   = listing.get("address_match", "")

        row_vals = [
            i - 2,
            listing.get("platform", ""),
            listing.get("listing_name", ""),
            tier,
            listing.get("phone_found", ""),
            phone_ok,
            seed_ok,
            addr_ok,
            disp,
            prio,
            listing.get("url", ""),
            listing.get("claimed", ""),
            listing.get("notes", ""),
        ]
        for c, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=i, column=c, value=val)
            cell.font = body_font()
            cell.border = border()
            cell.alignment = left()

        # Tier color
        if tier in TIER_COLORS:
            ws.cell(row=i, column=4).fill = fill(TIER_COLORS[tier])

        # Disposition color
        if disp in DISP_FILLS:
            ws.cell(row=i, column=9).fill = fill(DISP_FILLS[disp])

        # Priority color + bold
        if prio in PRIO_COLORS:
            pc = ws.cell(row=i, column=10)
            pc.fill = fill(PRIO_COLORS[prio])
            pc.font = body_font(bold=True, color=WHITE)

        # Yes/No coloring for match columns (6, 7, 8)
        for col_idx, val in [(6, phone_ok), (7, seed_ok), (8, addr_ok)]:
            cell = ws.cell(row=i, column=col_idx)
            if str(val).lower() in ("yes", "true"):
                cell.fill = fill("D9EAD3")
            elif str(val).lower() in ("no", "false"):
                cell.fill = fill("FCE4D6")

        # Attach dropdowns
        dv_tier.add(ws.cell(row=i, column=4))
        dv_disp.add(ws.cell(row=i, column=9))
        dv_prio.add(ws.cell(row=i, column=10))
        for col_idx in [6, 7, 8, 12]:
            dv_yn.add(ws.cell(row=i, column=col_idx))


# ── Sheet 3 – Build / Aggregators / Summary ───────────────────────────────────
def build_summary(wb, listings: list, sot: dict):
    ws = wb.create_sheet("Build · Aggregators · Summary")
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:F1")
    t = ws["A1"]
    t.value = "BUILD / AGGREGATORS / SUMMARY — Baseline Accuracy"
    t.fill = fill(NAVY)
    t.font = Font(name="Calibri", bold=True, color=WHITE, size=14)
    t.alignment = center()
    ws.row_dimensions[1].height = 30

    # ── Accuracy snapshot ─────────────────────────────────────────────────────
    ws.merge_cells("A2:F2")
    h = ws["A2"]
    h.value = "BASELINE ACCURACY SNAPSHOT"
    h.fill = fill(TEAL)
    h.font = hdr_font()
    h.alignment = center()

    total     = len(listings)
    correct   = sum(1 for l in listings if l.get("disposition") == "Already Correct")
    update    = sum(1 for l in listings if l.get("disposition") in ("Update", "Claim & Update"))
    delete    = sum(1 for l in listings if l.get("disposition") in ("Delete", "Suppress"))
    unclaimed = sum(1 for l in listings if str(l.get("claimed", "")).lower() == "no")
    phone_ok  = sum(1 for l in listings if str(l.get("matches_config_a", "")).lower() == "yes")
    seed_ok   = sum(1 for l in listings if str(l.get("seed_covers", "")).lower() == "yes")

    pct = lambda n: f"{round(n/total*100, 1)}%" if total else "N/A"

    snapshot = [
        ("Total Listings Audited",            total,             ""),
        ("Already Correct",                   correct,           pct(correct)),
        ("Need Update / Claim & Update",      update,            pct(update)),
        ("Flagged for Deletion / Suppression",delete,            pct(delete)),
        ("Unclaimed Listings",                unclaimed,         pct(unclaimed)),
        ("Phone Matches Config A",            phone_ok,          pct(phone_ok)),
        ("Seed Keyword Covered",              seed_ok,           pct(seed_ok)),
    ]

    snap_headers = [("Metric", 42), ("Count", 14), ("% of Total", 16)]
    write_header_row(ws, 3, snap_headers, NAVY, height=18)

    for i, (metric, count, pct_val) in enumerate(snapshot, start=4):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        for c, val in enumerate([metric, count, pct_val], start=1):
            cell = ws.cell(row=i, column=c, value=val)
            cell.fill = fill(row_fill)
            cell.font = body_font(bold=(c == 1))
            cell.border = border()
            cell.alignment = left() if c == 1 else center()

    # highlight baseline accuracy row
    acc_row = 5  # "Already Correct" row
    for c in range(1, 4):
        ws.cell(row=acc_row, column=c).fill = fill(MINT)

    next_row = 4 + len(snapshot) + 2

    # ── Tier Breakdown ────────────────────────────────────────────────────────
    ws.merge_cells(f"A{next_row}:F{next_row}")
    h2 = ws.cell(row=next_row, column=1, value="TIER BREAKDOWN")
    h2.fill = fill(TEAL)
    h2.font = hdr_font()
    h2.alignment = center()
    next_row += 1

    tier_headers = [("Tier", 14), ("Total", 12), ("Correct", 12),
                    ("Need Work", 14), ("Accuracy %", 16), ("Aggregator?", 16)]
    write_header_row(ws, next_row, tier_headers, NAVY, height=18)
    next_row += 1

    AGGREGATORS = {"Tier 1"}  # adjust if Tier 2 platforms also feed aggregators
    TIER_FILL   = {"Tier 1": MINT, "Tier 2": GOLD, "Tier 3": RED_LIGHT}

    for tier in ["Tier 1", "Tier 2", "Tier 3"]:
        t_listings = [l for l in listings if l.get("tier") == tier]
        t_total    = len(t_listings)
        t_correct  = sum(1 for l in t_listings if l.get("disposition") == "Already Correct")
        t_work     = t_total - t_correct
        t_pct      = pct(t_correct) if t_total else "N/A"
        is_agg     = "Yes" if tier in AGGREGATORS else "No"

        row_vals = [tier, t_total, t_correct, t_work, t_pct, is_agg]
        rf = TIER_FILL.get(tier, WHITE)
        for c, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=next_row, column=c, value=val)
            cell.fill = fill(rf)
            cell.font = body_font(bold=(c == 1))
            cell.border = border()
            cell.alignment = center() if c > 1 else left()
        next_row += 1

    next_row += 1

    # ── Aggregator Feed Status ────────────────────────────────────────────────
    ws.merge_cells(f"A{next_row}:F{next_row}")
    h3 = ws.cell(row=next_row, column=1, value="AGGREGATOR FEED STATUS")
    h3.fill = fill(TEAL)
    h3.font = hdr_font()
    h3.alignment = center()
    next_row += 1

    agg_headers = [("Aggregator", 28), ("Submission Status", 22), ("Last Submitted", 18),
                   ("Accepted?", 14), ("Propagated?", 14), ("Notes", 36)]
    write_header_row(ws, next_row, agg_headers, NAVY, height=18)
    next_row += 1

    aggregators = sot.get("aggregators", [
        {"name": "Data Axle",      "status": "", "last_submitted": "", "accepted": "", "propagated": "", "notes": ""},
        {"name": "Neustar/Localeze","status": "", "last_submitted": "", "accepted": "", "propagated": "", "notes": ""},
        {"name": "Foursquare",     "status": "", "last_submitted": "", "accepted": "", "propagated": "", "notes": ""},
        {"name": "GPS/NavAds",     "status": "", "last_submitted": "", "accepted": "", "propagated": "", "notes": ""},
    ])
    for i, agg in enumerate(aggregators):
        row_fill = GREY_ROW if i % 2 == 0 else WHITE
        row_vals = [
            agg.get("name", ""),
            agg.get("status", ""),
            agg.get("last_submitted", ""),
            agg.get("accepted", ""),
            agg.get("propagated", ""),
            agg.get("notes", ""),
        ]
        for c, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=next_row, column=c, value=val)
            cell.fill = fill(row_fill)
            cell.font = body_font()
            cell.border = border()
            cell.alignment = left()
        next_row += 1

    ws.column_dimensions["A"].width = 42
    freeze(ws, "A4")


# ── Main ──────────────────────────────────────────────────────────────────────
def build_tracker(data: dict, output_path: str = "citation_tracker.xlsx"):
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    build_source_of_truth(wb, data.get("source_of_truth", {}))
    build_cleanup_tracker(wb, data.get("listings", []))
    build_summary(wb, data.get("listings", []), data.get("source_of_truth", {}))

    wb.save(output_path)
    print(f"✓ Tracker saved → {output_path}")


# ── Sample / CLI entry ─────────────────────────────────────────────────────────
SAMPLE_DATA = {
    "source_of_truth": {
        "business_name":        "Acme Plumbing LLC",
        "dba":                  "Acme Plumbing",
        "street":               "123 Main St",
        "city":                 "Austin",
        "state":                "TX",
        "zip":                  "78701",
        "primary_phone":        "(512) 555-0100",
        "website":              "https://acmeplumbing.com",
        "primary_seed":         "plumber Austin TX",
        "secondary_seeds":      ["emergency plumber Austin", "drain cleaning Austin TX"],
        "primary_category":     "Plumber",
        "additional_categories":["Drain Service", "Water Heater Installation"],
        "short_description":    "Licensed Austin plumbers — repairs, drain cleaning & water heater install. Call 24/7.",
        "long_description":     "Acme Plumbing has served Austin homeowners since 2005. We specialize in residential plumbing repairs, emergency drain clearing, water heater installation and replacement, and full re-pipe services. All technicians are licensed by the Texas State Board of Plumbing Examiners. Same-day appointments available.",
        "phone_plan": [
            {"label": "GMB / Google",       "tracking_number": "(512) 555-0101", "forward_to": "(512) 555-0100", "use_case": "Google Business Profile", "active": "Yes", "notes": "Config A primary"},
            {"label": "Yelp",               "tracking_number": "(512) 555-0102", "forward_to": "(512) 555-0100", "use_case": "Yelp listing",            "active": "Yes", "notes": ""},
            {"label": "Tier 1 Directories", "tracking_number": "(512) 555-0103", "forward_to": "(512) 555-0100", "use_case": "BBB, YP, Angi, etc.",     "active": "Yes", "notes": "Shared across Tier 1"},
            {"label": "Tier 2 Directories", "tracking_number": "(512) 555-0104", "forward_to": "(512) 555-0100", "use_case": "Tier 2 citations",        "active": "Yes", "notes": ""},
        ],
        "aggregators": [
            {"name": "Data Axle",       "status": "Submitted", "last_submitted": "2025-05-01", "accepted": "Yes", "propagated": "Partial", "notes": "Still pushing to downstream"},
            {"name": "Neustar/Localeze","status": "Submitted", "last_submitted": "2025-05-01", "accepted": "Yes", "propagated": "Yes",     "notes": ""},
            {"name": "Foursquare",      "status": "Pending",   "last_submitted": "2025-05-15", "accepted": "No",  "propagated": "No",      "notes": "Awaiting confirmation email"},
            {"name": "GPS/NavAds",      "status": "Not Started","last_submitted": "",           "accepted": "",    "propagated": "",        "notes": ""},
        ],
    },
    "listings": [
        {"platform": "Google Business Profile",  "listing_name": "Acme Plumbing LLC",    "tier": "Tier 1", "phone_found": "(512) 555-0101", "matches_config_a": "Yes", "seed_covers": "Yes", "address_match": "Yes", "disposition": "Already Correct",  "priority": "Low",    "url": "https://g.page/acmeplumbing", "claimed": "Yes", "notes": ""},
        {"platform": "Yelp",                     "listing_name": "Acme Plumbing",        "tier": "Tier 1", "phone_found": "(512) 555-0102", "matches_config_a": "Yes", "seed_covers": "Yes", "address_match": "Yes", "disposition": "Already Correct",  "priority": "Low",    "url": "https://yelp.com/biz/acme",   "claimed": "Yes", "notes": ""},
        {"platform": "Better Business Bureau",   "listing_name": "Acme Plumbing LLC",    "tier": "Tier 1", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "Yes", "address_match": "Yes", "disposition": "Update",           "priority": "High",   "url": "https://bbb.org/acme",        "claimed": "Yes", "notes": "Update to Config A tracking #"},
        {"platform": "Yellow Pages / YP.com",    "listing_name": "Acme Plumbing",        "tier": "Tier 1", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "Yes", "disposition": "Update",           "priority": "High",   "url": "https://yp.com/acme",         "claimed": "No",  "notes": "Claim first, then update phone & categories"},
        {"platform": "Angi (Angie's List)",       "listing_name": "Acme Plumbing LLC",    "tier": "Tier 1", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "Yes", "address_match": "Yes", "disposition": "Claim & Update",   "priority": "High",   "url": "https://angi.com/acme",       "claimed": "No",  "notes": ""},
        {"platform": "Apple Maps",               "listing_name": "Acme Plumbing",        "tier": "Tier 1", "phone_found": "(512) 555-9999", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "No",  "disposition": "Update",           "priority": "High",   "url": "",                            "claimed": "No",  "notes": "Wrong phone & old address — likely stale aggregator data"},
        {"platform": "Bing Places",              "listing_name": "Acme Plumbing LLC",    "tier": "Tier 1", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "Yes", "address_match": "Yes", "disposition": "Claim & Update",   "priority": "High",   "url": "https://bingplaces.com",      "claimed": "No",  "notes": ""},
        {"platform": "Facebook Business",        "listing_name": "Acme Plumbing",        "tier": "Tier 1", "phone_found": "(512) 555-0101", "matches_config_a": "Yes", "seed_covers": "Yes", "address_match": "Yes", "disposition": "Already Correct",  "priority": "Low",    "url": "https://facebook.com/acme",   "claimed": "Yes", "notes": ""},
        {"platform": "HomeAdvisor",              "listing_name": "Acme Plumbing LLC",    "tier": "Tier 2", "phone_found": "(512) 555-0104", "matches_config_a": "Yes", "seed_covers": "Yes", "address_match": "Yes", "disposition": "Already Correct",  "priority": "Low",    "url": "https://homeadvisor.com",     "claimed": "Yes", "notes": ""},
        {"platform": "Houzz",                    "listing_name": "Acme Plumbing",        "tier": "Tier 2", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "Yes", "disposition": "Update",           "priority": "Medium", "url": "https://houzz.com/pro/acme",  "claimed": "No",  "notes": ""},
        {"platform": "Thumbtack",                "listing_name": "Acme Plumbing LLC",    "tier": "Tier 2", "phone_found": "(512) 555-0104", "matches_config_a": "Yes", "seed_covers": "Yes", "address_match": "Yes", "disposition": "Already Correct",  "priority": "Low",    "url": "https://thumbtack.com/acme",  "claimed": "Yes", "notes": ""},
        {"platform": "MantaMedia",               "listing_name": "Acme Plumbing",        "tier": "Tier 2", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "No",  "disposition": "Update",           "priority": "Medium", "url": "https://manta.com/c/acme",    "claimed": "No",  "notes": "Old address on file"},
        {"platform": "CitySearch",               "listing_name": "Acme Plumbing",        "tier": "Tier 2", "phone_found": "",               "matches_config_a": "N/A", "seed_covers": "No",  "address_match": "No",  "disposition": "Claim & Update",   "priority": "Medium", "url": "",                            "claimed": "No",  "notes": "Stub listing — no phone or address"},
        {"platform": "ShowMeLocal",              "listing_name": "Acme Plumbing LLC",    "tier": "Tier 3", "phone_found": "(512) 555-9000", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "No",  "disposition": "Delete",           "priority": "Low",    "url": "",                            "claimed": "No",  "notes": "Duplicate with wrong info — suppress or delete"},
        {"platform": "2findlocal",               "listing_name": "Acme Plmbing",         "tier": "Tier 3", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "Yes", "disposition": "Delete",           "priority": "Low",    "url": "",                            "claimed": "No",  "notes": "Misspelled name — delete"},
        {"platform": "GetFave",                  "listing_name": "Acme Plumbing",        "tier": "Tier 3", "phone_found": "(512) 555-0100", "matches_config_a": "No",  "seed_covers": "No",  "address_match": "Yes", "disposition": "Monitor",          "priority": "Low",    "url": "",                            "claimed": "No",  "notes": "Low authority — monitor only"},
    ]
}

if __name__ == "__main__":
    if len(sys.argv) == 2:
        with open(sys.argv[1]) as f:
            data = json.load(f)
    else:
        data = SAMPLE_DATA

    out = sys.argv[2] if len(sys.argv) > 2 else "citation_tracker.xlsx"
    build_tracker(data, out)
