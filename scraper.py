"""
BizBuySell Scraper — AppleScript/Chrome edition
Controls your open Chrome window to scrape listings into Excel + live dashboard.

Run:
    python3 scraper.py
    python3 scraper.py --max-pages 5
    python3 scraper.py --state CA
"""

import argparse
import json
import os
import re
import subprocess
import time
from datetime import datetime
from typing import List, Dict, Optional

import pandas as pd

BASE_URL = "https://www.bizbuysell.com"
SEARCH_URL = "https://www.bizbuysell.com/businesses-for-sale/"
DATA_FILE = "bizbuysell_data.json"


# ── AppleScript helpers ────────────────────────────────────────────────────────

def run_js(js: str) -> str:
    """Execute JavaScript in the front Chrome tab via AppleScript."""
    # AppleScript strings can't contain literal newlines or unescaped double quotes
    safe_js = js.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ").replace("\r", "")
    script = f'tell application "Google Chrome"\nexecute active tab of front window javascript "{safe_js}"\nend tell'
    result = subprocess.run(
        ["osascript", "-e", script],
        capture_output=True, text=True, timeout=30
    )
    return result.stdout.strip()


def navigate_to(url: str) -> None:
    """Navigate the front Chrome tab to a URL."""
    script = f'''tell application "Google Chrome"
        set URL of active tab of front window to "{url}"
    end tell'''
    subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)


def get_current_url() -> str:
    script = '''tell application "Google Chrome"
        get URL of active tab of front window
    end tell'''
    result = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    return result.stdout.strip()


def wait_for_listings(timeout: int = 15) -> bool:
    """Wait until listings are visible on the page."""
    for _ in range(timeout):
        count = run_js("document.querySelectorAll('a.diamond').length")
        if count.strip().isdigit() and int(count.strip()) > 0:
            return True
        time.sleep(1)
    return False


def wait_for_pagination(timeout: int = 10) -> bool:
    """Scroll to bottom to trigger lazy load, then wait for the Next button."""
    run_js("window.scrollTo(0, document.body.scrollHeight)")
    time.sleep(1.5)
    js = "document.querySelector('a.bbsPager_next') ? '1' : '0'"
    for _ in range(timeout):
        if run_js(js).strip() == "1":
            return True
        time.sleep(1)
    return False


# ── Data extraction ────────────────────────────────────────────────────────────

EXTRACT_JS = (
    "(function() {"
    " var items = Array.from(document.querySelectorAll('a.diamond'));"
    " return JSON.stringify(items.map(function(a) {"
    "  function txt(sel) { var el = a.querySelector(sel); return el ? el.innerText.trim() : ''; }"
    "  var priceEl = a.querySelector('.asking-price') || a.querySelector('.show-on-mobile.asking-price');"
    "  var price = priceEl ? priceEl.innerText.replace(/\\s+/g,' ').trim() : '';"
    "  var cfEl = a.querySelector('[class*=cash-flow]') || a.querySelector('[class*=cashflow]');"
    "  var cf = cfEl ? cfEl.innerText.replace(/\\s+/g,' ').trim() : '';"
    "  var revEl = a.querySelector('[class*=revenue]') || a.querySelector('[class*=Revenue]');"
    "  var rev = revEl ? revEl.innerText.replace(/\\s+/g,' ').trim() : '';"
    "  var finEl = a.querySelector('.finance');"
    "  var finText = finEl ? finEl.innerText.replace(/\\s+/g,' ').trim() : '';"
    "  var img = a.querySelector('img');"
    "  var imgSrc = img ? img.src : '';"
    "  var idMatch = imgSrc.match(/listings\\/\\d+\\/(\\d+)\\//); var imgId = idMatch ? idMatch[1] : '';"
    "  var urlMatch = a.href.match(/\\/(\\d+)\\/?$/); var listingId = urlMatch ? urlMatch[1] : imgId;"
    "  return { listing_id: listingId, url: a.href,"
    "   title: txt('.title') || txt('h3') || txt('h2'),"
    "   location: txt('.location'), asking_price: price,"
    "   sde_cash_flow: cf, gross_revenue: rev, finance_block: finText,"
    "   description: txt('.description') };"
    " }).filter(function(r) { return r.title; }));"
    "})()"
)


def extract_page_listings() -> List[Dict]:
    raw = run_js(EXTRACT_JS)
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return []


def get_total_pages() -> int:
    """Get total pages from the pagination control."""
    js = (
        "(function() {"
        " var items = Array.from(document.querySelectorAll('.ngx-pagination li'));"
        " var nums = items.map(function(li){ return parseInt(li.innerText.trim()); }).filter(function(n){ return !isNaN(n); });"
        " if (nums.length) return Math.max.apply(null, nums);"
        " var el = document.querySelector('[class*=result-count], .result-count');"
        " if (el) return el.innerText;"
        " return 0;"
        "})()"
    )
    result = run_js(js).strip()
    try:
        return int(result)
    except ValueError:
        match = re.search(r"([\d,]+)", result)
        if match:
            return int(match.group(1).replace(",", "")) // 57 + 1
    return 999


def click_next_page() -> bool:
    """Click the Next page button. Returns True if found and clicked."""
    js = (
        "(function() {"
        " var nextBtn = document.querySelector('a.bbsPager_next');"
        " if (!nextBtn) { var links = Array.from(document.querySelectorAll('.ngx-pagination a')); nextBtn = links.find(function(el){ return el.innerText.trim() === 'Next'; }); }"
        " if (nextBtn) { nextBtn.click(); return 'clicked'; }"
        " return 'not_found';"
        "})()"
    )
    result = run_js(js)
    return result.strip() == "clicked"


def wait_for_page_change(prev_first_title: str, timeout: int = 12) -> bool:
    """Wait until the first listing title changes (page has turned)."""
    for _ in range(timeout):
        time.sleep(1)
        js = "document.querySelector('a.diamond .title') ? document.querySelector('a.diamond .title').innerText.trim() : ''"
        new_title = run_js(js).strip()
        if new_title and new_title != prev_first_title:
            return True
    return False


# ── Dashboard ──────────────────────────────────────────────────────────────────

DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>BizBuySell Deals Dashboard</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; background: #0f172a; color: #e2e8f0; }
  header { background: #1e293b; padding: 20px 32px; border-bottom: 1px solid #334155; display: flex; align-items: center; gap: 16px; }
  header h1 { font-size: 1.4rem; font-weight: 700; color: #f8fafc; }
  .badge { background: #3b82f6; color: #fff; border-radius: 20px; padding: 3px 12px; font-size: 0.8rem; font-weight: 600; }
  .status { margin-left: auto; font-size: 0.8rem; color: #94a3b8; }
  .controls { padding: 16px 32px; background: #1e293b; border-bottom: 1px solid #334155; display: flex; gap: 12px; align-items: center; flex-wrap: wrap; }
  input[type=text] { background: #0f172a; border: 1px solid #334155; color: #e2e8f0; padding: 8px 14px; border-radius: 8px; font-size: 0.85rem; width: 260px; }
  input::placeholder { color: #64748b; }
  .table-wrap { overflow-x: auto; padding: 24px 32px; }
  table { width: 100%; border-collapse: collapse; font-size: 0.82rem; }
  th { background: #1e293b; color: #94a3b8; font-weight: 600; text-transform: uppercase; letter-spacing: .05em; font-size: 0.72rem; padding: 10px 14px; text-align: left; position: sticky; top: 0; white-space: nowrap; }
  td { padding: 10px 14px; border-bottom: 1px solid #1e293b; vertical-align: top; }
  tr:hover td { background: #1e293b; }
  .price { color: #34d399; font-weight: 700; white-space: nowrap; }
  .cf { color: #60a5fa; white-space: nowrap; }
  .loc { color: #fbbf24; white-space: nowrap; }
  .title-cell a { color: #f8fafc; text-decoration: none; font-weight: 500; }
  .title-cell a:hover { color: #60a5fa; }
  .desc { color: #94a3b8; max-width: 320px; font-size: 0.78rem; line-height: 1.4; }
  .empty { text-align: center; padding: 60px; color: #64748b; }
  .spinner { display: inline-block; width: 14px; height: 14px; border: 2px solid #334155; border-top-color: #60a5fa; border-radius: 50%; animation: spin .8s linear infinite; margin-right: 6px; }
  @keyframes spin { to { transform: rotate(360deg); } }
</style>
</head>
<body>
<header>
  <h1>BizBuySell Deals</h1>
  <span class="badge" id="count">0 listings</span>
  <span class="status" id="status"><span class="spinner"></span> Scraping...</span>
</header>
<div class="controls">
  <input type="text" id="search" placeholder="Filter by title, location, price..." oninput="render()">
</div>
<div class="table-wrap">
  <table>
    <thead>
      <tr>
        <th>#</th>
        <th>Business</th>
        <th>Location</th>
        <th>Asking Price</th>
        <th>SDE / Cash Flow</th>
        <th>Revenue</th>
        <th>Description</th>
      </tr>
    </thead>
    <tbody id="tbody"></tbody>
  </table>
  <div class="empty" id="empty" style="display:none">No results match your filter.</div>
</div>
<script>
let allData = [];

function money(s) {
  return s ? s.replace(/^(Asking Price:|Cash Flow:|Revenue:|EBITDA:)/i, '').trim() : '';
}

function render() {
  const q = document.getElementById('search').value.toLowerCase();
  const rows = allData.filter(r =>
    !q || JSON.stringify(r).toLowerCase().includes(q)
  );
  const tbody = document.getElementById('tbody');
  document.getElementById('empty').style.display = rows.length === 0 ? '' : 'none';
  tbody.innerHTML = rows.map((r, i) => `
    <tr>
      <td style="color:#64748b">${i+1}</td>
      <td class="title-cell"><a href="${r.url||'#'}" target="_blank">${r.title||''}</a></td>
      <td class="loc">${r.location||''}</td>
      <td class="price">${money(r.asking_price)}</td>
      <td class="cf">${money(r.sde_cash_flow)}</td>
      <td class="cf">${money(r.gross_revenue)}</td>
      <td class="desc">${(r.description||'').slice(0,180)}</td>
    </tr>`).join('');
}

async function poll() {
  try {
    const r = await fetch('bizbuysell_data.json?t=' + Date.now());
    if (r.ok) {
      allData = await r.json();
      document.getElementById('count').textContent = allData.length + ' listings';
      render();
    }
  } catch(e) {}
}

// Poll every 5 seconds
poll();
setInterval(poll, 5000);

// Mark done when scraper finishes
async function checkDone() {
  try {
    const r = await fetch('scraper_done.flag?t=' + Date.now());
    if (r.ok) {
      document.getElementById('status').textContent = '✓ Complete';
      return;
    }
  } catch(e) {}
  setTimeout(checkDone, 3000);
}
checkDone();
</script>
</body>
</html>
"""


def write_dashboard() -> None:
    with open("dashboard.html", "w") as f:
        f.write(DASHBOARD_HTML)


def save_checkpoint(records: List[Dict]) -> None:
    with open(DATA_FILE, "w") as f:
        json.dump(records, f)


def save_excel(records: List[Dict], path: str) -> None:
    if not records:
        return
    col_order = [
        "listing_id", "title", "asking_price", "sde_cash_flow", "gross_revenue",
        "location", "description", "finance_block", "url",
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
        for col_idx, col in enumerate(ws.columns, 1):
            w = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(w + 4, 60)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(path)
    except Exception:
        pass


# ── Main ───────────────────────────────────────────────────────────────────────

def build_page_url(base: str, page: int) -> str:
    if page == 1:
        return base
    sep = "&" if "?" in base else "?"
    return f"{base}{sep}pg={page}"


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--max-pages", type=int, default=None)
    parser.add_argument("--state", default=None)
    parser.add_argument("--output", default=None)
    args = parser.parse_args()

    start_url = SEARCH_URL
    if args.state:
        start_url = f"{BASE_URL}/businesses-for-sale/{args.state.upper()}/"

    output = args.output or f"bizbuysell_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    # Write dashboard and open it
    write_dashboard()
    subprocess.Popen(
        ["python3", "-m", "http.server", "8765"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
    )
    time.sleep(1)
    subprocess.Popen(["open", "http://localhost:8765/dashboard.html"])

    print("=" * 60)
    print("BizBuySell Scraper")
    print(f"URL       : {start_url}")
    print(f"Dashboard : http://localhost:8765/dashboard.html")
    print(f"Output    : {output}")
    print("=" * 60)
    print("\nNavigating Chrome to BizBuySell...")

    navigate_to(start_url)
    time.sleep(3)

    if not wait_for_listings(timeout=20):
        print("ERROR: No listings appeared on page 1. Is Chrome showing BizBuySell?")
        return

    total_pages = get_total_pages()
    max_pages = args.max_pages or total_pages
    print(f"Estimated pages: ~{total_pages} | Scraping up to: {max_pages}\n")

    all_records: List[Dict] = []
    seen_ids: set = set()

    for page_num in range(1, max_pages + 1):
        print(f"[Page {page_num}/{max_pages}]", end=" ", flush=True)

        if not wait_for_listings(timeout=15):
            print("No listings visible — stopping.")
            break

        # Get first title to detect page turn
        first_title = run_js(
            "document.querySelector('a.diamond .title') ? document.querySelector('a.diamond .title').innerText.trim() : ''"
        ).strip()

        listings = extract_page_listings()
        new = [r for r in listings if r.get("listing_id") not in seen_ids and r.get("title")]
        for r in new:
            key = r.get("listing_id") or r.get("url", "")
            if key:
                seen_ids.add(key)
        all_records.extend(new)

        print(f"+{len(new)} listings (total: {len(all_records)})")

        save_checkpoint(all_records)
        save_excel(all_records, output)

        if page_num >= max_pages:
            break

        # Wait for pagination to render, then click Next
        wait_for_pagination(timeout=10)
        clicked = click_next_page()
        if not clicked:
            print("  No Next button found — done.")
            break

        changed = wait_for_page_change(first_title, timeout=12)
        if not changed:
            print("  Page didn't change after clicking Next — stopping.")
            break

        time.sleep(0.5)

    # Mark done
    with open("scraper_done.flag", "w") as f:
        f.write("done")

    save_excel(all_records, output)
    print(f"\n{'='*60}")
    print(f"Done! {len(all_records)} listings saved to {output}")
    print(f"Dashboard: http://localhost:8765/dashboard.html")


if __name__ == "__main__":
    main()
