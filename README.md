# EMF Leads Generator

Finds independent book shops and gift stores via Google Maps for wholesale cold outreach.

---

## Setup

```bash
pip install -r requirements.txt
```

You need a **Google Maps Places API key**:
1. Go to https://console.cloud.google.com/
2. Create a project → Enable **Places API**
3. Create an API key under Credentials
4. (Optional) Restrict the key to "Places API" only for safety

---

## Usage

### Basic — search one city
```bash
python leads_generator.py \
  --api-key YOUR_KEY_HERE \
  --locations "Bristol"
```

### Multiple cities, both business types
```bash
python leads_generator.py \
  --api-key YOUR_KEY_HERE \
  --locations "Bristol" "Bath" "Cardiff" "Exeter" "Cheltenham" \
  --types bookshop gift \
  --output my_leads
```

### With email scraping (slower, but richer data)
```bash
python leads_generator.py \
  --api-key YOUR_KEY_HERE \
  --locations "Bristol" "Bath" \
  --scrape-emails \
  --output leads_with_emails
```

---

## Output

Produces two files:
- `leads.csv` — plain spreadsheet, import anywhere
- `leads.xlsx` — colour-coded Excel file with freeze panes

Columns:
| Column | Description |
|--------|-------------|
| Name | Business name |
| Address | Full address |
| Phone | Phone number |
| Website | Website URL |
| Email | Found email(s) — only with `--scrape-emails` |
| Rating | Google Maps star rating |
| Reviews | Number of reviews |
| Status | OPERATIONAL / CLOSED_TEMPORARILY / etc. |
| Outreach Done | Blank — fill in as you contact each lead |
| Notes | Blank — your notes |
| Location | The city you searched |
| Business Type | bookshop / gift |

---

## Cost

Google Maps Places API pricing (as of 2024):
- Text Search: ~$0.032 per request (20 results per page)
- Place Details: ~$0.017 per request
- Each city + business type combo = ~3–9 API calls total
- Searching 5 cities, both types ≈ ~$1–3 total

Google gives $200 free credit per month — so small searches are free.

---

## Tips for cold outreach

1. **Filter by rating ≥ 4.0** — established shops more likely to buy wholesale
2. **Filter out national chains** — look for independents (fewer reviews, local addresses)
3. **Email subject line idea**: "Wholesale enquiry — [Your Book Title] for [Shop Name]"
4. **Follow up by phone** if no email reply within a week
