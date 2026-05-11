#!/usr/bin/env python3
"""
EMF Leads Generator — Book Shops & Gift Stores (Full UK)
Searches Google Maps Places API and scrapes emails from each business website.

Usage:
  python3 leads_generator.py --api-key KEY                          # full UK, 10k cap
  python3 leads_generator.py --api-key KEY --region scotland        # one region only
  python3 leads_generator.py --api-key KEY --max-total 5000         # smaller run
  python3 leads_generator.py --api-key KEY --resume                 # continue last run
"""

import argparse
import csv
import json
import os
import re
import sys
import time
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

PLACES_API_BASE = "https://maps.googleapis.com/maps/api/place"

# ---------------------------------------------------------------------------
# Full UK location list, organised by region
# ---------------------------------------------------------------------------
UK_LOCATIONS = {
    "london": [
        "Central London", "East London", "North London", "South London", "West London",
        "Canary Wharf London", "Camden London", "Hackney London", "Islington London",
        "Shoreditch London", "Brixton London", "Notting Hill London", "Greenwich London",
        "Hampstead London", "Richmond London", "Wimbledon London", "Croydon",
        "Kingston upon Thames", "Bromley", "Barnet",
    ],
    "south_east": [
        "Brighton", "Hove", "Eastbourne", "Hastings", "Worthing", "Chichester",
        "Southampton", "Portsmouth", "Winchester", "Basingstoke", "Bournemouth",
        "Poole", "Christchurch", "Oxford", "Reading", "Slough", "Windsor",
        "Guildford", "Woking", "Farnham", "Aldershot", "Canterbury", "Maidstone",
        "Tunbridge Wells", "Folkestone", "Dover", "Margate", "Ramsgate",
        "Sevenoaks", "Tonbridge", "Crawley", "Horsham", "Lewes", "Reigate",
        "Aylesbury", "High Wycombe", "Milton Keynes", "Luton", "St Albans",
        "Hertford", "Stevenage", "Watford", "Hemel Hempstead",
    ],
    "south_west": [
        "Bristol", "Bath", "Exeter", "Plymouth", "Torquay", "Paignton",
        "Taunton", "Yeovil", "Bridgwater", "Weston-super-Mare", "Cheltenham",
        "Gloucester", "Stroud", "Cirencester", "Chippenham", "Salisbury",
        "Swindon", "Frome", "Wells", "Glastonbury", "Barnstaple", "Bideford",
        "Truro", "Falmouth", "Penzance", "St Ives Cornwall", "Newquay",
        "Bodmin", "Launceston", "Okehampton", "Totnes", "Dartmouth", "Kingsbridge",
    ],
    "east_of_england": [
        "Cambridge", "Norwich", "Ipswich", "Colchester", "Chelmsford",
        "Southend-on-Sea", "Basildon", "Harlow", "Peterborough", "Ely",
        "King's Lynn", "Great Yarmouth", "Lowestoft", "Bury St Edmunds",
        "Newmarket", "Huntingdon", "Bedford", "Dunstable", "Hitchin",
        "Bishops Stortford", "Braintree", "Brentwood", "Clacton-on-Sea",
    ],
    "east_midlands": [
        "Nottingham", "Leicester", "Derby", "Lincoln", "Northampton",
        "Coventry", "Loughborough", "Mansfield", "Newark", "Grantham",
        "Melton Mowbray", "Hinckley", "Kettering", "Wellingborough",
        "Corby", "Market Harborough", "Stamford", "Boston Lincolnshire",
        "Skegness", "Chesterfield",
    ],
    "west_midlands": [
        "Birmingham", "Wolverhampton", "Walsall", "West Bromwich", "Dudley",
        "Stoke-on-Trent", "Worcester", "Hereford", "Shrewsbury", "Telford",
        "Lichfield", "Stafford", "Tamworth", "Burton upon Trent", "Redditch",
        "Kidderminster", "Stratford-upon-Avon", "Leamington Spa", "Rugby",
        "Nuneaton", "Solihull", "Sutton Coldfield", "Bromsgrove",
    ],
    "yorkshire": [
        "Leeds", "Sheffield", "Bradford", "Hull", "York", "Harrogate",
        "Wakefield", "Huddersfield", "Halifax", "Doncaster", "Rotherham",
        "Barnsley", "Scarborough", "Whitby", "Middlesbrough", "Stockton-on-Tees",
        "Darlington", "Hartlepool", "Skipton", "Ripon", "Beverley", "Grimsby",
        "Scunthorpe", "Bridlington",
    ],
    "north_west": [
        "Manchester", "Liverpool", "Salford", "Bolton", "Wigan", "Warrington",
        "Stockport", "Oldham", "Rochdale", "Bury", "Blackburn", "Burnley",
        "Preston", "Blackpool", "Lancaster", "Carlisle", "Chester", "Crewe",
        "Macclesfield", "Altrincham", "Sale", "Cheadle", "Wilmslow",
        "Kendal", "Barrow-in-Furness", "Workington", "Whitehaven",
    ],
    "north_east": [
        "Newcastle upon Tyne", "Gateshead", "Sunderland", "Durham", "Hexham",
        "Morpeth", "Alnwick", "Berwick-upon-Tweed",
    ],
    "wales": [
        "Cardiff", "Swansea", "Newport", "Wrexham", "Bangor Wales",
        "Aberystwyth", "Llandudno", "Colwyn Bay", "Rhyl", "Merthyr Tydfil",
        "Bridgend", "Barry", "Penarth", "Pontypridd", "Caerphilly",
        "Carmarthen", "Haverfordwest", "Tenby", "Brecon", "Abergavenny",
        "Monmouth", "Llandrindod Wells",
    ],
    "scotland": [
        "Edinburgh", "Glasgow", "Aberdeen", "Dundee", "Inverness", "Stirling",
        "Perth Scotland", "St Andrews", "Dunfermline", "Kirkcaldy", "Falkirk",
        "Livingston", "Hamilton", "Motherwell", "Ayr", "Kilmarnock",
        "Dumfries", "Galashiels", "Hawick", "Oban", "Fort William",
        "Aviemore", "Elgin", "Forres", "Nairn", "Thurso", "Wick",
        "Ullapool", "Stornoway", "Portree Skye",
    ],
    "northern_ireland": [
        "Belfast", "Derry", "Lisburn", "Newry", "Armagh", "Ballymena",
        "Coleraine", "Bangor Northern Ireland", "Antrim",
    ],
}

SEARCH_QUERIES = {
    "bookshop": ["independent bookshop", "book shop", "bookstore"],
    "gift":     ["gift shop", "gift store", "gifts and cards"],
}

CONTACT_PATHS = [
    "/contact", "/contact-us", "/contact.html", "/contact.php",
    "/about", "/about-us", "/wholesale", "/trade", "/stockists",
    "/info", "/get-in-touch", "/reach-us", "/hello",
]

OBFUSCATED_RE = re.compile(
    r"[a-zA-Z0-9._%+\-]+\s*[\[\({\s]?(?:at|@)[\]\)}\s]?\s*"
    r"[a-zA-Z0-9.\-]+\s*[\[\({\s]?(?:dot|\.)[\]\)}\s]?\s*[a-zA-Z]{2,}",
    re.IGNORECASE,
)
RAW_EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

JUNK_FRAGMENTS = [
    "sentry", "example", "schema", "pixel", "wixpress", "@2x",
    "yourname", "youremail", "name@", "email@", "user@",
    "info@example", "test@", "support@wix", "noreply@",
    ".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp",
]

# Real TLDs — anything not in here gets rejected
VALID_TLDS = {
    "com", "co", "uk", "org", "net", "io", "me", "info", "biz",
    "shop", "store", "online", "website", "eu", "gb",
}
VALID_SLD_UK = {"co.uk", "org.uk", "net.uk", "me.uk", "ltd.uk", "gov.uk", "ac.uk"}

# English word fragments that appear after @ due to regex false-positives
WORD_FRAGMENT_TLDS = {
    "this", "and", "see", "more", "very", "each", "posted", "doing",
    "please", "article", "the", "ion", "ions", "tion", "tions",
    "ing", "ment", "ness", "ance", "ence", "ation", "lol", "ate",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
}

CSV_FIELDS = [
    "Name", "Address", "Phone", "Website", "Email",
    "Rating", "Reviews", "Status", "Region", "Location",
    "Business Type", "Outreach Done", "Notes",
]


# ---------------------------------------------------------------------------
# Email scraping
# ---------------------------------------------------------------------------

def clean_email(raw):
    e = raw.lower().strip()
    e = re.sub(r"\s*[\[\(]?\s*at\s*[\]\)]?\s*", "@", e)
    e = re.sub(r"\s*[\[\(]?\s*dot\s*[\]\)]?\s*", ".", e)
    e = re.sub(r"\s+", "", e)
    match = RAW_EMAIL_RE.search(e)
    if not match:
        return None
    email = match.group(0)
    if any(j in email for j in JUNK_FRAGMENTS):
        return None
    if len(email) > 80:
        return None

    parts = email.split("@")
    if len(parts) != 2:
        return None
    local, domain = parts

    # Local part must be at least 2 characters
    if len(local) < 2:
        return None

    # Domain must have a dot
    if "." not in domain:
        return None

    domain_parts = domain.split(".")
    tld = domain_parts[-1]
    sld_tld = ".".join(domain_parts[-2:])

    # Reject English word fragments masquerading as TLDs
    if tld in WORD_FRAGMENT_TLDS:
        return None

    # Must be a recognised TLD
    if tld not in VALID_TLDS and sld_tld not in VALID_SLD_UK:
        return None

    # Domain name itself must be at least 2 chars
    if len(domain_parts[0]) < 2:
        return None

    return email


def _decode_cf_email(encoded):
    try:
        key = int(encoded[:2], 16)
        result = "".join(
            chr(int(encoded[i:i+2], 16) ^ key)
            for i in range(2, len(encoded), 2)
        )
        return clean_email(result)
    except Exception:
        return None


def extract_emails_from_html(html, base_url=""):
    emails = set()
    soup = BeautifulSoup(html, "html.parser")

    # 1. mailto: links — most reliable
    for tag in soup.find_all("a", href=True):
        href = tag["href"]
        if href.lower().startswith("mailto:"):
            e = clean_email(href[7:].split("?")[0].strip())
            if e:
                emails.add(e)

    # 2. data-email attributes
    for tag in soup.find_all(attrs={"data-email": True}):
        e = clean_email(tag["data-email"])
        if e:
            emails.add(e)

    # 3. Cloudflare email protection
    for tag in soup.find_all("span", class_="__cf_email__"):
        encoded = tag.get("data-cfemail", "")
        if encoded:
            e = _decode_cf_email(encoded)
            if e:
                emails.add(e)

    # 4. Regex on visible text + obfuscated patterns
    text = soup.get_text(separator=" ")
    for raw in RAW_EMAIL_RE.findall(text):
        e = clean_email(raw)
        if e:
            emails.add(e)
    for raw in OBFUSCATED_RE.findall(text):
        e = clean_email(raw)
        if e:
            emails.add(e)

    return emails


def fetch_page(url, timeout=10):
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
        if resp.status_code == 200 and "text/html" in resp.headers.get("content-type", ""):
            return resp.text
    except Exception:
        pass
    return None


def scrape_emails(website):
    if not website:
        return []
    parsed = urlparse(website)
    base = f"{parsed.scheme}://{parsed.netloc}"
    all_emails = set()

    html = fetch_page(website)
    if html:
        all_emails.update(extract_emails_from_html(html, website))
        soup = BeautifulSoup(html, "html.parser")
        contact_links = set()
        for tag in soup.find_all("a", href=True):
            href = tag["href"].lower()
            if any(w in href for w in ["contact", "about", "wholesale", "trade", "info", "hello"]):
                full = urljoin(base, tag["href"])
                if full.startswith(base):
                    contact_links.add(full)
        for link in list(contact_links)[:5]:
            page = fetch_page(link)
            if page:
                all_emails.update(extract_emails_from_html(page, link))

    if not all_emails:
        for path in CONTACT_PATHS:
            page = fetch_page(urljoin(base, path))
            if page:
                found = extract_emails_from_html(page)
                all_emails.update(found)
                if found:
                    break

    return sorted(all_emails)


# ---------------------------------------------------------------------------
# Google Maps helpers
# ---------------------------------------------------------------------------

# Google types that are clearly NOT bookshops or gift shops
EXCLUDED_TYPES = {
    "restaurant", "food", "bar", "cafe", "bakery", "meal_takeaway",
    "meal_delivery", "night_club", "lodging", "hotel", "gym",
    "hospital", "doctor", "dentist", "pharmacy", "school", "university",
    "church", "place_of_worship", "park", "transit_station", "airport",
    "gas_station", "car_dealer", "car_repair", "parking", "bank",
    "atm", "insurance_agency", "real_estate_agency", "laundry",
    "hair_care", "beauty_salon", "spa", "funeral_home", "cemetery",
}

# For bookshop searches: must have one of these Google types
BOOKSHOP_TYPES = {"book_store", "store", "shopping", "establishment"}

# For gift searches: must have store/shopping type, not food/service
GIFT_REQUIRED = {"store", "shopping", "establishment", "point_of_interest"}

# Known UK chains to exclude — not worth cold outreach for wholesale
CHAIN_NAMES = {
    # Bookshop chains
    "waterstones", "wh smith", "w.h. smith", "whsmith", "the works",
    "foyles", "blackwells", "blackwell's", "oxfam books", "amnesty books",
    # Gift & card chains
    "card factory", "cardfactory", "clinton cards", "clintons", "hallmark",
    "paperchase", "scribbler", "flying tiger", "tiger stores",
    "the range", "b&m", "b&m bargains", "home bargains", "poundland",
    "oliver bonas", "cath kidston", "joules", "white stuff", "fat face",
    "seasalt", "boden", "hobbycraft", "the entertainer", "thorntons",
    "hotel chocolat", "lush", "the body shop", "boots", "superdrug",
    "next", "primark", "marks & spencer", "m&s", "john lewis",
    "tk maxx", "tkmaxx", "homesense", "dunelm", "laura ashley",
    "paperchase", "WHSmith", "amazon", "waterstones",
    "swarovski", "pandora", "accessorize", "monsoon", "menkind", "yankee candle", "sports direct", "flannels", "river island", "the fragrance shop", "hmv", "argos", "cex", "max spielmann",
    "ryman", "the white company", "smyths toys", "ann summers", "footasylum", "clinique",
    # Department stores that have gift sections
    "debenhams", "house of fraser", "selfridges", "harrods", "liberty",
    # Charities — not wholesale targets
    "age uk", "oxfam", "british heart foundation", "cancer research",
    "sue ryder", "scope", "barnardos", "barnardo's", "mind charity",
    "salvation army", "hospice", "rspca", "shelter",
    # Libraries — not shops
    "library", "lending library", "public library",
}


def is_chain(name):
    """Return True if the business name matches a known chain."""
    name_lower = name.lower().strip()
    return any(chain in name_lower for chain in CHAIN_NAMES)


def is_relevant(place, btype, max_reviews=350):
    """Return True if place is a relevant independent shop."""
    types = set(place.get("types", []))

    # Wrong business category
    if types & EXCLUDED_TYPES:
        return False

    # Known chain
    if is_chain(place.get("name", "")):
        return False

    # Too many reviews — strong signal it's a chain or tourist trap, not an indie
    review_count = place.get("user_ratings_total", 0) or 0
    if review_count > max_reviews:
        return False

    if btype == "bookshop":
        return bool(types & BOOKSHOP_TYPES)
    if btype == "gift":
        return bool(types & GIFT_REQUIRED)
    return True


def text_search(query, api_key, page_token=None):
    params = {"query": query, "key": api_key, "language": "en"}
    if page_token:
        params["pagetoken"] = page_token
    r = requests.get(f"{PLACES_API_BASE}/textsearch/json", params=params, timeout=15)
    r.raise_for_status()
    return r.json()


def place_details(place_id, api_key):
    params = {
        "place_id": place_id,
        "fields": "name,formatted_address,formatted_phone_number,website,rating,user_ratings_total,business_status",
        "key": api_key,
    }
    r = requests.get(f"{PLACES_API_BASE}/details/json", params=params, timeout=15)
    r.raise_for_status()
    return r.json().get("result", {})


def search_places(query, api_key, btype, max_results=60, max_reviews=500):
    results, page_token = [], None
    while len(results) < max_results:
        data = text_search(query, api_key, page_token)
        status = data.get("status")
        if status == "ZERO_RESULTS":
            break
        if status != "OK":
            print(f"\n  [API] {status} — {data.get('error_message', '')}")
            break
        relevant = [p for p in data.get("results", []) if is_relevant(p, btype, max_reviews)]
        results.extend(relevant)
        page_token = data.get("next_page_token")
        if not page_token:
            break
        time.sleep(2)
    return results[:max_results]


# ---------------------------------------------------------------------------
# Checkpoint (resume support)
# ---------------------------------------------------------------------------

def load_checkpoint(path):
    if os.path.exists(path):
        with open(path) as f:
            return json.load(f)
    return {"done_queries": [], "seen_ids": []}


def save_checkpoint(path, done_queries, seen_ids):
    with open(path, "w") as f:
        json.dump({"done_queries": list(done_queries), "seen_ids": list(seen_ids)}, f)


# ---------------------------------------------------------------------------
# CSV helpers (append mode — data saved as we go)
# ---------------------------------------------------------------------------

def init_csv(path):
    if not os.path.exists(path):
        with open(path, "w", newline="", encoding="utf-8") as f:
            csv.DictWriter(f, fieldnames=CSV_FIELDS).writeheader()


def append_csv(path, leads):
    with open(path, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        for lead in leads:
            writer.writerow({k: lead.get(k, "") for k in CSV_FIELDS})


# ---------------------------------------------------------------------------
# Excel export (run at end over completed CSV)
# ---------------------------------------------------------------------------

def csv_to_excel(csv_path, xlsx_path):
    if not EXCEL_AVAILABLE:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Leads"

    header_fill   = PatternFill("solid", fgColor="1F4E79")
    header_font   = Font(color="FFFFFF", bold=True)
    alt_fill      = PatternFill("solid", fgColor="D6E4F0")
    email_fill    = PatternFill("solid", fgColor="E2EFDA")
    no_email_fill = PatternFill("solid", fgColor="FCE4D6")

    with open(csv_path, encoding="utf-8") as f:
        rows = list(csv.reader(f))

    if not rows:
        return

    cols = rows[0]
    email_col = cols.index("Email") + 1 if "Email" in cols else None

    for ci, col in enumerate(cols, 1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for ri, row in enumerate(rows[1:], 2):
        has_email = bool(row[email_col - 1].strip()) if email_col else False
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            if email_col and ci == email_col:
                cell.fill = email_fill if has_email else no_email_fill
            elif ri % 2 == 0:
                cell.fill = alt_fill

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 55)

    ws.freeze_panes = "A2"
    wb.save(xlsx_path)

    with open(csv_path, encoding="utf-8") as f:
        total = sum(1 for _ in f) - 1
    with_email = sum(
        1 for r in rows[1:] if email_col and r[email_col - 1].strip()
    )
    print(f"  Excel → {xlsx_path}  ({with_email}/{total} have email)")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def parse_args():
    p = argparse.ArgumentParser(
        description="Full-UK book shop & gift store leads generator with email scraping"
    )
    p.add_argument("--api-key", required=True, help="Google Maps Places API key")
    p.add_argument(
        "--region", nargs="+",
        choices=list(UK_LOCATIONS.keys()) + ["all"],
        default=["all"],
        help=(
            "Regions to search (default: all). Choices: "
            + ", ".join(UK_LOCATIONS.keys())
        ),
    )
    p.add_argument(
        "--types", nargs="+", choices=["bookshop", "gift"], default=["bookshop", "gift"],
    )
    p.add_argument(
        "--max-total", type=int, default=10000,
        help="Stop after this many unique leads (default: 10000)",
    )
    p.add_argument(
        "--max-reviews", type=int, default=500,
        help="Skip businesses with more than this many Google reviews — filters out chains (default: 350)",
    )
    p.add_argument(
        "--no-emails", action="store_true",
        help="Skip email scraping (much faster)",
    )
    p.add_argument(
        "--emails-only", action="store_true",
        help="Only save leads where an email was found — skips phone-only results",
    )
    p.add_argument(
        "--resume", action="store_true",
        help="Resume a previous run from checkpoint",
    )
    p.add_argument("--output", default="leads", help="Output filename prefix (default: leads)")
    return p.parse_args()


def main():
    args = parse_args()
    api_key       = args.api_key
    csv_path      = f"{args.output}.csv"
    xlsx_path     = f"{args.output}.xlsx"
    checkpoint    = f"{args.output}_checkpoint.json"

    # Build region list
    if "all" in args.region:
        regions = UK_LOCATIONS
    else:
        regions = {r: UK_LOCATIONS[r] for r in args.region if r in UK_LOCATIONS}

    # Resume or fresh start
    if args.resume and os.path.exists(checkpoint):
        state = load_checkpoint(checkpoint)
        done_queries = set(tuple(q) for q in state["done_queries"])
        seen_ids     = set(state["seen_ids"])
        print(f"Resuming — {len(seen_ids)} leads already collected, {len(done_queries)} queries done.")
    else:
        done_queries = set()
        seen_ids     = set()
        if os.path.exists(csv_path) and not args.resume:
            os.remove(csv_path)

    init_csv(csv_path)
    total_collected = len(seen_ids)

    try:
        for region_name, locations in regions.items():
            if total_collected >= args.max_total:
                break
            print(f"\n{'='*60}")
            print(f"  Region: {region_name.upper().replace('_', ' ')}  ({len(locations)} locations)")
            print(f"{'='*60}")

            for location in locations:
                if total_collected >= args.max_total:
                    print(f"\n  Reached {args.max_total} lead limit — stopping.")
                    break

                print(f"\n  [{total_collected}/{args.max_total}] {location}")

                for btype in args.types:
                    for query_term in SEARCH_QUERIES[btype]:
                        query_key = (location, btype, query_term)
                        if query_key in done_queries:
                            continue

                        query = f"{query_term} in {location} UK"
                        places = search_places(query, api_key, btype, max_reviews=args.max_reviews)
                        new_places = [p for p in places if p["place_id"] not in seen_ids]

                        if new_places:
                            batch = []
                            for i, place in enumerate(new_places, 1):
                                if total_collected >= args.max_total:
                                    break

                                name = place.get("name", "")[:45]
                                sys.stdout.write(f"\r    {btype} | {query_term} | {i}/{len(new_places)} — {name:<45}")
                                sys.stdout.flush()

                                try:
                                    details = place_details(place["place_id"], api_key)
                                    website = details.get("website", "")
                                    emails  = [] if args.no_emails else scrape_emails(website)

                                    lead = {
                                        "Name":          details.get("name", place.get("name", "")),
                                        "Address":       details.get("formatted_address", ""),
                                        "Phone":         details.get("formatted_phone_number", ""),
                                        "Website":       website,
                                        "Email":         "; ".join(emails),
                                        "Rating":        details.get("rating", ""),
                                        "Reviews":       details.get("user_ratings_total", ""),
                                        "Status":        details.get("business_status", ""),
                                        "Region":        region_name,
                                        "Location":      location,
                                        "Business Type": btype,
                                        "Outreach Done": "",
                                        "Notes":         "",
                                    }
                                    if args.emails_only and not lead["Email"]:
                                        seen_ids.add(place["place_id"])
                                    else:
                                        batch.append(lead)
                                        seen_ids.add(place["place_id"])
                                        total_collected += 1
                                except Exception as e:
                                    sys.stdout.write(f"\n    [skip] {name}: {e}\n")

                                time.sleep(0.1)

                            if batch:
                                append_csv(csv_path, batch)
                            print()

                        done_queries.add(query_key)
                        save_checkpoint(checkpoint, done_queries, seen_ids)
                        time.sleep(0.2)

    except KeyboardInterrupt:
        print(f"\n\nInterrupted — progress saved. Run with --resume to continue.")

    print(f"\nDone. {total_collected} leads saved to {csv_path}")
    if total_collected > 0:
        csv_to_excel(csv_path, xlsx_path)

    # Clean up checkpoint if fully complete
    if total_collected < args.max_total and os.path.exists(checkpoint):
        os.remove(checkpoint)
        print("  Checkpoint cleared (run complete).")


if __name__ == "__main__":
    main()
