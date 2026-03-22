"""
LEGO Manual Downloader
======================
Reads product codes from an Excel spreadsheet and downloads building
instruction PDFs from lego.com into an output folder.

Usage:
    python lego_manual_downloader.py <spreadsheet.xlsx> --api-key YOUR_KEY [options]

Options:
    --api-key   Brickset API key (free at brickset.com/tools/webservices/requestkey)  [REQUIRED]
    --column    Column name (or index) that contains product codes  [default: auto-detect]
    --sheet     Sheet name or index to read                         [default: 0]
    --out-dir   Folder to save downloaded PDFs                      [default: ./lego_manuals]
    --delay     Seconds to wait between requests                    [default: 1.0]
"""

import argparse # for command-line argument parsing
import json # for parsing API responses
import re # for validating product codes and API keys
import sys # for exiting with error codes
import time #
from pathlib import Path # for handling file paths

import pandas as pd # for reading Excel spreadsheets
import requests # for making HTTP requests to the Brickset API and downloading PDFs

import os # for checking file existence and creating directories

# ──────────────────────────────────────────────────────────────────────────────
"""Helper functions for validating product codes, querying the Brickset API,
and downloading PDFs."""


def is_valid_set_number(code: str) -> bool:
    """
    Valid formats: "75192", "75192-1", "10300-2"
    Invalid: "DeathStar", "", "75192; DROP TABLE", "../../etc"
    """
    return bool(re.match(r'^\d{4,6}(-\d+)?$', code)) # Validates that the code is 4-6 digits, optionally followed by a hyphen and more digits



# ── LEGO API helpers ──────────────────────────────────────────────────────────

"""The LEGO website does not offer a public API, but the Brickset API provides a way to query set information and instruction manuals. We will use the
Brickset API v3 to get the official set name and the list of instruction PDFs for each product code. The API requires an API key, which can be obtained for free by registering at https://brickset.com/tools/webservices/requestkey."""

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.lego.com/",
}


def get_set_name(product_code: str, api_key: str) -> str:
    """
    Query the Brickset getSets API to get the official set name.
    Returns the name string, or the product code itself as a fallback.

    e.g. "75192" → "Millennium Falcon"
    """
    set_number = product_code if "-" in product_code else f"{product_code}-1"
    api_url = (
        f"https://brickset.com/api/v3.asmx/getSets"
        f"?apiKey={api_key}&userHash=&params={{%27setNumber%27:%27{set_number}%27}}"
    )
    try:
        resp = requests.get(api_url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()
        sets = data.get("sets", [])
        if sets:
            return sets[0].get("name", product_code)
    except (requests.RequestException, json.JSONDecodeError, KeyError):
        pass
    return product_code  # fallback to the code if anything goes wrong


def get_manual_urls(product_code: str, api_key: str, debug: bool = False) -> list[dict]:
    """
    Query the Brickset API for a set number and return a list of
    instruction PDF entries, each with keys: 'url', 'description'.

    Brickset API docs: https://brickset.com/article/52664/api-version-3-documentation
    Free API key:      https://brickset.com/tools/webservices/requestkey
    """
    # Brickset expects set numbers in "XXXXX-1" format — append -1 if missing
    set_number = product_code if "-" in product_code else f"{product_code}-1"

    api_url = (
        f"https://brickset.com/api/v3.asmx/getInstructions2"
        f"?apiKey={api_key}&setNumber={set_number}"
    )
    try:
        resp = requests.get(api_url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()
    except requests.HTTPError as exc:
        if exc.response.status_code == 404:
            return []
        raise
    except (requests.RequestException, json.JSONDecodeError) as exc:
        print(f"  [warn] API request failed for {product_code}: {exc}")
        return []

    if data.get("status") != "success":
        print(f"  [warn] Brickset API error for {product_code}: {data.get('message', 'unknown error')}")
        return []

    if debug:
        print(f"\n  ── DEBUG: raw instructions for {product_code} ──")
        for i, item in enumerate(data.get("instructions", []), 1):
            print(f"  [{i}] {json.dumps(item, indent=6)}")
        print(f"  ── END DEBUG ──\n")

    results = []
    for item in data.get("instructions", []):
        url = item.get("URL", "")
        description = item.get("description", "")

        if not url.lower().endswith(".pdf"):
            if debug:
                print(f"  [filter] NOT A PDF — skipped: {url}")
            continue

        if "_" in url:
            if debug:
                print(f"  [filter] HAS UNDERSCORE — skipped: {url}")
            continue

        if debug:
            print(f"  [filter] KEPT: {url}")
        results.append({"url": url, "description": description})

    if debug:
        print(f"  [filter] {len(results)} URL(s) kept out of {len(data.get('instructions', []))} total\n")

    return results


# ── Download helper ───────────────────────────────────────────────────────────
"""Downloads a PDF from a URL and saves it to the specified path. Handles errors and returns True on success."""

def download_pdf(url: str, dest_path: Path) -> bool:
    """Download a single PDF. Returns True on success."""
    try:
        if not url.startswith(('https://', 'http://')):
            raise ValueError(f"Invalid URL scheme: {url}")
        with requests.get(url, headers=HEADERS, stream=True, timeout=30) as r:
            r.raise_for_status()
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            with open(dest_path, "wb") as f:
                for chunk in r.iter_content(chunk_size=8192):
                    f.write(chunk)
        return True
    except (requests.RequestException, ValueError) as exc:
        print(f"  [error] Failed to download {url}: {exc}")
        return False


# ── Spreadsheet reader ────────────────────────────────────────────────────────

def load_product_codes(xlsx_path: str, sheet, column) -> list[str]:
    """Read the spreadsheet and return a de-duplicated list of product codes."""
    df = pd.read_excel(xlsx_path, sheet_name=sheet, dtype=str) ## Read all cells as strings to avoid issues with numeric codes being read as floats
    df.columns = df.columns.str.strip()# Remove leading/trailing whitespace from column names

    if column is None:
        # Auto-detect: look for a column whose name hints at product / set codes
        hints = ["product code", "set number", "set no", "item number",
                 "sku", "product", "code", "set"]
        col = None
        for hint in hints:
            matches = [c for c in df.columns if hint in c.lower()]
            if matches:
                col = matches[0]
                break
        if col is None:
            col = df.columns[0]
        print(f"  Auto-detected column: '{col}'")
    elif isinstance(column, int):
        col = df.columns[column]
    else:
        col = column

    codes = (
        df[col] # Read the specified column
        .dropna() ## Drop empty cells
        .str.strip()# Remove leading/trailing whitespace
        .str.replace(r"\s+", "", regex=True)  # remove internal spaces
        .unique()# Get unique values
        .tolist()# Convert to list
    )
    valid_codes   = [c for c in codes if is_valid_set_number(c)] # Filter out invalid codes
    invalid_codes = [c for c in codes if not is_valid_set_number(c)] # Collect invalid codes for reporting

    if invalid_codes:
        print(f"  [warn] Skipping {len(invalid_codes)} invalid code(s):")
        for code in invalid_codes:
            print(f"    ✗ '{code}'  — not a valid set number (expected 4-6 digits)")

    print(f"  ✓ {len(valid_codes)} valid code(s) ready to download")
    return valid_codes


def is_valid_set_number(code: str) -> bool:
    """
    Valid formats: "75192", "75192-1", "10300-2"
    Invalid: "DeathStar", "", "75192; DROP TABLE", "../../etc"
    """
    return bool(re.match(r'^\d{4,6}(-\d+)?$', code))

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Download LEGO building instruction PDFs from an Excel spreadsheet."
    )
    parser.add_argument("xlsx", help="Path to the Excel file")
    parser.add_argument(
        "--column",
        default=None,
        help="Column name or integer index containing product codes (default: auto-detect)",
    )
    parser.add_argument(
        "--sheet",
        default=0,
        help="Sheet name or integer index (default: 0 = first sheet)",
    )
    parser.add_argument(
        "--out-dir",
        default="lego_manuals",
        help="Output directory for downloaded PDFs (default: ./lego_manuals)",
    )
    parser.add_argument(
        "--api-key",
        required=True,
        help="Brickset API key (free at https://brickset.com/tools/webservices/requestkey)",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=1.0,
        help="Seconds to wait between API requests (default: 1.0)",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Print raw API response for the first set to see real field names/values",
    )
    args = parser.parse_args()

    if not os.path.isfile(args.xlsx):
        print(f"[error] Excel file not found: {args.xlsx}")
        sys.exit(1)
    
    if not args.xlsx.lower().endswith((".xlsx", ".xls")):
        print(f"[error] Invalid file type: {args.xlsx}. Please provide an Excel file (.xlsx or .xls).")
        sys.exit(1)
    
    # Validate API key format: alphanumeric segments separated by hyphens
    # e.g. "2-we34-Twe3-W3wId"
    if not re.match(r'^[A-Za-z0-9]+(-[A-Za-z0-9]+)+$', args.api_key):
        print(f"[error] API key format looks wrong: '{args.api_key}'")
        print(f"        Expected format: segments of letters/numbers separated by hyphens")
        print(f"        Example: 2-we34-Twe3-W3wId")
        sys.exit(1)

    out_dir = Path(args.out_dir).resolve()
    cwd = Path.cwd().resolve()
    
    if not str(out_dir).startswith(str(cwd)):
       print(f"[error] Output directory must be inside the current folder")
       sys.exit(1)
    
    out_dir.mkdir(parents=True, exist_ok=True)

    # Try to parse --column as an integer index
    column = args.column # This can be None (auto-detect), an integer index, or a string column name
    if column is not None:
        try:
            column = int(column)
        except ValueError:
            pass  # keep as string column name

    # Try to parse --sheet as an integer
    sheet = args.sheet # This can be a string sheet name or an integer index
    try:
        sheet = int(sheet)
    except ValueError:
        pass

    print(f"\n📂 Reading: {args.xlsx}")
    try:
        codes = load_product_codes(args.xlsx, sheet, column)
    except Exception as exc:
        print(f"[error] Could not read spreadsheet: {exc}")
        sys.exit(1)

    print(f"🔍 Found {len(codes)} unique product code(s): {', '.join(codes[:10])}"
          + (" …" if len(codes) > 10 else ""))
    print(f"💾 Saving PDFs to: {out_dir.resolve()}\n")

    total_downloaded = 0
    total_failed = 0

    for idx, code in enumerate(codes):
        print(f"▶ Product {code}")

        set_name = get_set_name(code, args.api_key) # Get the official set name for nicer filenames
        safe_name = set_name.replace("/", "-").replace(":", "-").strip(" .") # Sanitize name for filesystem (remove slashes, colons, trim whitespace/dots)
        print(f"  Set name: {set_name}")

        manuals = get_manual_urls(code, args.api_key, debug=(args.debug and idx == 0)) # Get the list of instruction PDFs for this product code

        if not manuals:
            print(f"  [skip] No instruction PDFs found for {code}")
            total_failed += 1
            time.sleep(args.delay)
            continue

        for i, manual in enumerate(manuals, start=1): # Some sets have multiple manuals (e.g. different volumes or languages), so we append " 1", " 2", etc. to the filename if there are multiple PDFs for the same set.
            url = manual["url"] # The direct URL to the PDF file
            suffix = f" {i}" if len(manuals) > 1 else "" # Add a suffix if there are multiple manuals for the same set
            filename = f"{safe_name}{suffix}.pdf" # Construct the filename using the sanitized set name and suffix
            dest = out_dir / filename # The full path where the PDF will be saved

            if dest.exists():
                print(f"  [skip] Already exists: {filename}")
                total_downloaded += 1
                continue

            print(f"  ↓ Downloading ({i}/{len(manuals)}): {filename}")
            if download_pdf(url, dest):
                size_kb = dest.stat().st_size // 1024
                print(f"    ✓ Saved {filename} ({size_kb} KB)")
                total_downloaded += 1
            else:
                total_failed += 1

        time.sleep(args.delay)

    print(f"\n{'─'*50}")
    print(f"✅ Downloaded: {total_downloaded} file(s)")
    print(f"❌ Failed/not found: {total_failed} product(s)")
    print(f"📁 Output folder: {out_dir.resolve()}")


if __name__ == "__main__":
    main()
