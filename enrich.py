"""
BizBuySell detail-page enricher
Visits each listing's detail page and adds:
  employees, seller_financing, absentee_owner, home_based, franchise,
  year_established, inventory, ffe, real_estate, building_sf, monthly_rent,
  reason_for_selling, support_training, financing_notes,
  ebitda, gross_revenue (if missing from search page)

Run:
    python3 enrich.py
    python3 enrich.py --start 200       # resume from listing 200
    python3 enrich.py --limit 100       # only enrich 100 listings
"""

import argparse
import json
import os
import subprocess
import time
from datetime import datetime
from typing import Dict, Optional

import pandas as pd

DATA_FILE = "bizbuysell_data.json"
ENRICHED_FILE = "bizbuysell_enriched.json"


def run_js(js: str) -> str:
    safe = js.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ").replace("\r", "")
    script = f'tell application "Google Chrome"\nexecute active tab of front window javascript "{safe}"\nend tell'
    result = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=30)
    return result.stdout.strip()


def navigate_to(url: str) -> None:
    script = f'tell application "Google Chrome"\nset URL of active tab of front window to "{url}"\nend tell'
    subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)


def page_state(url: str) -> str:
    """Return 'ok', 'error', or 'loading'."""
    listing_id = url.rstrip("/").split("/")[-1]
    js = (
        f"(function(){{"
        f"var t=document.body?document.body.innerText:'';"
        f"if(t.includes('Detailed Information')&&window.location.href.includes('{listing_id}'))return 'ok';"
        f"if(t.includes('HTTP ERROR')||t.includes(\"isn't working\")||t.includes('Access Denied'))return 'error';"
        f"return 'loading';"
        f"}})()"
    )
    return run_js(js).strip()


def wait_for_detail_page(url: str, timeout: int = 12) -> bool:
    """Wait for detail content; bail out immediately on 500/error pages."""
    for _ in range(timeout):
        state = page_state(url)
        if state == "ok":
            return True
        if state == "error":
            return False
        time.sleep(1)
    return False


DETAIL_JS = (
    "(function() {"
    "  var txt = document.body.innerText;"
    "  function between(label, nextLabel) {"
    "    var start = txt.indexOf(label + '\\n');"
    "    if (start < 0) return '';"
    "    start += label.length + 1;"
    "    var end = nextLabel ? txt.indexOf(nextLabel, start) : start + 500;"
    "    if (end < 0) end = start + 500;"
    "    return txt.slice(start, end).trim();"
    "  }"
    "  function yesNo(section, keywords) {"
    "    var s = section.toLowerCase();"
    "    for (var i=0; i<keywords.length; i++) { if (s.includes(keywords[i])) return 'Yes'; }"
    "    return '';"
    "  }"
    "  function firstLine(s) { return s.split('\\n')[0].trim(); }"
    "  var inv = firstLine(between('Inventory:', 'Furniture'));"
    "  var ffe = firstLine(between('Furniture, Fixtures, & Equipment (FF&E):', 'Employees:'));"
    "  var emp = between('Employees:', 'Facilities:') || between('Employees:', 'Competition:') || between('Employees:', 'Financing:');"
    "  var fin = between('Financing:', 'Support & Training:') || between('Financing:', 'Reason for Selling:');"
    "  var rawReason = between('Reason for Selling:', 'Franchise:') || between('Reason for Selling:', 'Business Location') || between('Reason for Selling:', 'Location:');"
    "  var reason = rawReason.split('Business Loc')[0].split('Contact Form')[0].split('Full Name')[0].trim();"
    "  var franchise = between('Franchise:', 'Business Location') || between('Franchise:', 'Location:');"
    "  var support = between('Support & Training:', 'Reason for Selling:');"
    "  var realEstate = between('Real Estate:', 'Building SF:') || between('Real Estate:', 'Contact Form') || between('Real Estate:', 'Full Name');"
    "  var buildingSF = between('Building SF:', 'Contact Form') || between('Building SF:', 'Full Name');"
    "  var rent = between('Monthly Rent:', 'Building SF:') || between('Lease Expiration:', 'Building SF:') || '';"
    "  var sellerFin = yesNo(fin, ['seller financing', 'seller will finance', 'seller carry', 'owner financing', 'owner will finance']);"
    "  if (!sellerFin) sellerFin = yesNo(txt, ['seller financing available', 'owner financing available']);"
    "  var absentee = yesNo(txt, ['absentee owner', 'absentee-owned', 'no owner involvement', 'owner not involved']);"
    "  var homeBased = yesNo(txt, ['home-based', 'home based', 'operate from home', 'run from home']);"
    "  var estRow = txt.match(/Established:\\s*([\\d]{4})/);"
    "  var established = estRow ? estRow[1] : '';"
    "  var ebitdaMatch = txt.match(/EBITDA:\\s*([\\$\\d,\\.]+)/);"
    "  var ebitda = ebitdaMatch ? ebitdaMatch[1] : '';"
    "  var revMatch = txt.match(/Gross Revenue:\\s*([\\$\\d,\\.]+)/);"
    "  var grossRev = revMatch ? revMatch[1] : '';"
    "  var cfMatch = txt.match(/Cash Flow(?:\\s*\\(SDE\\))?:\\s*([\\$\\d,\\.]+)/);"
    "  var cashFlow = cfMatch ? cfMatch[1] : '';"
    "  var askMatch = txt.match(/Asking Price:\\s*([\\$\\d,\\.]+)/);"
    "  var askPrice = askMatch ? askMatch[1] : '';"
    "  return JSON.stringify({"
    "    employees: emp.slice(0,100),"
    "    seller_financing: sellerFin,"
    "    absentee_owner: absentee,"
    "    home_based: homeBased,"
    "    franchise: franchise ? 'Yes' : '',"
    "    year_established: established,"
    "    inventory: inv.slice(0,80),"
    "    ffe: ffe.slice(0,80),"
    "    real_estate: realEstate.slice(0,100),"
    "    building_sf: buildingSF.slice(0,40),"
    "    monthly_rent: rent.slice(0,80),"
    "    reason_for_selling: reason.slice(0,200),"
    "    financing_notes: fin.slice(0,200),"
    "    support_training: support.slice(0,200),"
    "    ebitda: ebitda,"
    "    gross_revenue: grossRev,"
    "    sde_cash_flow: cashFlow,"
    "    asking_price: askPrice"
    "  });"
    "})()"
)


def scrape_detail(url: str, retries: int = 2) -> Optional[Dict]:
    for attempt in range(retries):
        navigate_to(url)
        time.sleep(1.5)
        if wait_for_detail_page(url, timeout=12):
            raw = run_js(DETAIL_JS)
            try:
                return json.loads(raw)
            except json.JSONDecodeError:
                pass
        if page_state(url) == "error":
            return None  # 500/gone — skip immediately, no retry
        if attempt < retries - 1:
            print(f"  Slow load, retrying...")
            time.sleep(3)
    return None


def save_excel(records, path: str) -> None:
    col_order = [
        "listing_id", "title",
        "asking_price", "sde_cash_flow", "gross_revenue", "ebitda",
        "seller_financing", "absentee_owner", "home_based", "franchise",
        "employees", "year_established",
        "inventory", "ffe", "real_estate", "building_sf", "monthly_rent",
        "location", "reason_for_selling", "financing_notes",
        "support_training", "description", "url",
    ]
    df = pd.DataFrame(records)
    extra = [c for c in df.columns if c not in col_order]
    ordered = [c for c in col_order if c in df.columns] + extra
    df = df[ordered]
    df.to_excel(path, index=False, engine="openpyxl")
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from openpyxl.styles import Font, PatternFill, Alignment
        wb = load_workbook(path)
        ws = wb.active
        fill = PatternFill("solid", fgColor="1F4E79")
        font = Font(bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center")
        # Make URL column clickable hyperlinks
        url_col_idx = None
        for col_idx, cell in enumerate(ws[1], 1):
            if str(cell.value or "").lower() == "url":
                url_col_idx = col_idx
                break
        if url_col_idx:
            from openpyxl.styles import Font as XFont
            link_font = XFont(color="0563C1", underline="single")
            col_letter = get_column_letter(url_col_idx)
            for row in ws.iter_rows(min_row=2, min_col=url_col_idx, max_col=url_col_idx):
                for cell in row:
                    if cell.value and str(cell.value).startswith("http"):
                        cell.hyperlink = str(cell.value)
                        cell.value = "View Listing"
                        cell.font = link_font

        for col_idx, col in enumerate(ws.columns, 1):
            w = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(w + 4, 55)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(path)
    except Exception:
        pass


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--start", type=int, default=0, help="Resume from index N")
    parser.add_argument("--limit", type=int, default=None, help="Only enrich N listings")
    args = parser.parse_args()

    # Load base data
    records = json.load(open(DATA_FILE))

    # Load any existing enrichment progress
    enriched_map: Dict[str, Dict] = {}
    if os.path.exists(ENRICHED_FILE):
        enriched = json.load(open(ENRICHED_FILE))
        enriched_map = {r["url"]: r for r in enriched}
        print(f"Resuming — {len(enriched_map)} already enriched")

    output = f"bizbuysell_full_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    total = len(records)
    end_idx = min(total, args.start + args.limit) if args.limit else total

    print(f"Enriching {end_idx - args.start} listings (indices {args.start}–{end_idx-1})")
    print(f"Output: {output}\n")

    for i, rec in enumerate(records[args.start:end_idx], start=args.start):
        url = rec.get("url", "")
        if not url:
            continue

        # Skip if already successfully enriched (retry failures)
        existing = enriched_map.get(url, {})
        if existing.get("enriched") == "Yes":
            continue

        print(f"[{i+1}/{total}] {rec.get('title','')[:55]}")
        detail = scrape_detail(url)

        merged = dict(rec)
        if detail:
            for k, v in detail.items():
                if v:  # only overwrite with non-empty values
                    merged[k] = v
            merged["enriched"] = "Yes"
        else:
            print(f"  WARNING: failed to load detail page")
            merged["enriched"] = "Failed"

        enriched_map[url] = merged

        # Save checkpoint every 25 listings
        if (i + 1) % 25 == 0:
            all_enriched = list(enriched_map.values())
            json.dump(all_enriched, open(ENRICHED_FILE, "w"))
            save_excel(all_enriched, output)
            print(f"  Checkpoint saved ({len(all_enriched)} records)")

        time.sleep(2.5)

    # Final save
    all_enriched = list(enriched_map.values())
    json.dump(all_enriched, open(ENRICHED_FILE, "w"))
    save_excel(all_enriched, output)

    sf_count = sum(1 for r in all_enriched if r.get("seller_financing") == "Yes")
    absentee_count = sum(1 for r in all_enriched if r.get("absentee_owner") == "Yes")
    print(f"\nDone! {len(all_enriched)} listings enriched → {output}")
    print(f"  Seller financing available: {sf_count}")
    print(f"  Absentee/remote owner:      {absentee_count}")


if __name__ == "__main__":
    main()
