#!/usr/bin/env python3
"""
Clean and reorganise leads_midlands.xlsx:
- Drop rows with no email AND no phone
- Section 1: Has email (sorted alphabetically by name)
- Section 2: Phone only (sorted alphabetically by name)
- Clear formatting so it's ready for outreach
"""

import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

INPUT  = "/Users/luxx/EMF LEADS/leads_midlands.xlsx"
OUTPUT = "/Users/luxx/EMF LEADS/leads_midlands_CLEAN.xlsx"

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

# Only accept real top-level domains
VALID_TLDS = {
    "com", "co", "uk", "org", "net", "io", "me", "info", "biz",
    "shop", "store", "online", "website", "eu", "gb",
}

# Real second-level UK domains
VALID_SLD_UK = {"co.uk", "org.uk", "net.uk", "me.uk", "ltd.uk", "gov.uk", "ac.uk"}

# English words that appear after @ due to regex false-positives (e.g. celebr@ions)
WORD_FRAGMENT_TLDS = {
    "this", "and", "see", "more", "very", "each", "posted", "doing",
    "please", "article", "the", "ion", "ions", "tion", "tions",
    "ing", "ment", "ness", "ance", "ence", "ation", "lol", "ate",
}

JUNK_FRAGMENTS = [
    "sentry", "example", "schema", "pixel", "wixpress",
    "yourname", "youremail", "name@", "email@", "noreply",
    ".png", ".jpg", ".jpeg", ".gif", ".svg",
]


def is_valid_email(e):
    if not e:
        return False
    e = e.strip().lower()
    if not EMAIL_RE.match(e):
        return False
    if any(j in e for j in JUNK_FRAGMENTS):
        return False
    if len(e) > 80:
        return False

    parts = e.split("@")
    if len(parts) != 2:
        return False

    local, domain = parts

    # Local part must be at least 2 characters
    if len(local) < 2:
        return False

    # Domain must have at least one dot
    if "." not in domain:
        return False

    domain_parts = domain.split(".")
    tld = domain_parts[-1]

    # TLD must be a real one, not an English word fragment
    if tld in WORD_FRAGMENT_TLDS:
        return False

    # Check it's a known TLD or co.uk style
    sld_tld = ".".join(domain_parts[-2:])
    if tld not in VALID_TLDS and sld_tld not in VALID_SLD_UK:
        return False

    # Domain name itself must be at least 2 chars
    if len(domain_parts[0]) < 2:
        return False

    return True


# ---------------------------------------------------------------------------
# Read source
# ---------------------------------------------------------------------------
wb_in = openpyxl.load_workbook(INPUT)
ws_in = wb_in.active
headers = [c.value for c in ws_in[1]]

rows_with_email = []
rows_phone_only = []
dropped = 0

for row in ws_in.iter_rows(min_row=2, values_only=True):
    d = dict(zip(headers, row))

    # Validate emails — only keep confirmed, properly formatted ones
    raw_emails = str(d.get("Email") or "")
    valid_emails = [
        e.strip() for e in raw_emails.split(";")
        if is_valid_email(e.strip())
    ]
    d["Email"] = "; ".join(valid_emails)

    has_email = bool(valid_emails)
    has_phone = bool(str(d.get("Phone") or "").strip())

    if has_email:
        rows_with_email.append(d)
    elif has_phone:
        rows_phone_only.append(d)
    else:
        dropped += 1

# Sort both sections A-Z by name
rows_with_email.sort(key=lambda x: str(x.get("Name") or "").lower())
rows_phone_only.sort(key=lambda x: str(x.get("Name") or "").lower())

print(f"With email:  {len(rows_with_email)}")
print(f"Phone only:  {len(rows_phone_only)}")
print(f"Dropped:     {dropped} (no contact info)")


# ---------------------------------------------------------------------------
# Build clean Excel
# ---------------------------------------------------------------------------
OUTPUT_COLS = ["Name", "Email", "Phone", "Website", "Address", "Business Type", "Location", "Rating", "Outreach Done", "Notes"]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Leads"

# Styles
header_fill    = PatternFill("solid", fgColor="1F4E79")
header_font    = Font(color="FFFFFF", bold=True, size=11)
section_fill_a = PatternFill("solid", fgColor="375623")  # dark green — has email
section_fill_b = PatternFill("solid", fgColor="7B3F00")  # dark brown — phone only
section_font   = Font(color="FFFFFF", bold=True, size=11)
email_row_fill = PatternFill("solid", fgColor="E2EFDA")  # light green
phone_row_fill = PatternFill("solid", fgColor="FFF2CC")  # light yellow
alt_email_fill = PatternFill("solid", fgColor="C6EFCE")
alt_phone_fill = PatternFill("solid", fgColor="FFEB9C")
center         = Alignment(horizontal="center", vertical="center")
left           = Alignment(horizontal="left",   vertical="center", wrap_text=True)

def write_header(ws, row_num):
    for ci, col in enumerate(OUTPUT_COLS, 1):
        cell = ws.cell(row=row_num, column=ci, value=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center

def write_section_banner(ws, row_num, text, fill):
    ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=len(OUTPUT_COLS))
    cell = ws.cell(row=row_num, column=1, value=text)
    cell.fill = fill
    cell.font = section_font
    cell.alignment = center

def write_row(ws, row_num, d, base_fill, alt_fill_style, is_alt):
    fill = alt_fill_style if is_alt else base_fill
    for ci, col in enumerate(OUTPUT_COLS, 1):
        cell = ws.cell(row=row_num, column=ci, value=str(d.get(col) or ""))
        cell.fill = fill
        cell.alignment = left

# Row 1: column headers
write_header(ws, 1)
current_row = 2

# Section 1: confirmed emails
write_section_banner(
    ws, current_row,
    f"CONFIRMED EMAILS — {len(rows_with_email)} leads",
    section_fill_a
)
current_row += 1

for i, d in enumerate(rows_with_email):
    write_row(ws, current_row, d, email_row_fill, alt_email_fill, i % 2 == 1)
    current_row += 1

# Gap row
current_row += 1

# Section 2: phone only
write_section_banner(
    ws, current_row,
    f"PHONE / WEBSITE ONLY — {len(rows_phone_only)} leads (no email found)",
    section_fill_b
)
current_row += 1

for i, d in enumerate(rows_phone_only):
    write_row(ws, current_row, d, phone_row_fill, alt_phone_fill, i % 2 == 1)
    current_row += 1

# Column widths
col_widths = {
    "Name": 30, "Email": 35, "Phone": 18, "Website": 35,
    "Address": 40, "Business Type": 12, "Location": 16,
    "Rating": 8, "Outreach Done": 14, "Notes": 25,
}
for ci, col in enumerate(OUTPUT_COLS, 1):
    ws.column_dimensions[ws.cell(row=1, column=ci).column_letter].width = col_widths.get(col, 20)

ws.row_dimensions[1].height = 20
ws.freeze_panes = "A2"

wb.save(OUTPUT)
print(f"\nSaved → {OUTPUT}")
print(f"Total usable leads: {len(rows_with_email) + len(rows_phone_only)}")
