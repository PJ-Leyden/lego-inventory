"""Fill an Excel sheet of LEGO barcodes with set information.

    python lego_lookup.py mysets.xlsx --column Barcode
    python lego_lookup.py --manual-entry               (scan into scanned_sets.xlsx)
    python lego_lookup.py mysets.xlsx --manual-entry   (scan into your own sheet)

1. UPCitemdb (free, no key) turns the barcode into a product title.
2. Brickset (free key, optional) turns the set number into full set details.
   Get a key: https://brickset.com/tools/webservices/requestkey
   Then paste it into settings.json, in the same folder as this script.

Results go to <name>_enriched.xlsx. Lookups are cached in lego_cache.json,
so you can stop and re-run without repeating them.

With --manual-entry, each barcode you type or scan is added as a new row and
saved straight into the file. Type q to finish.
"""

import argparse
import json
import re
import sys
import time
from collections import deque
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook

SETTINGS_FILE = Path(__file__).with_name("settings.json")

UPC_URL ="https://api.upcitemdb.com/prod/trial/lookup"
BRICKSET_URL = "https://brickset.com/api/v3.asmx/getSets"
UPC_DELAY = 10  # seconds between calls on the free plan (which also allows 100 a day)

OUTPUT_COLUMNS = [
    "Set Number", "Set Name", "Theme", "Subtheme", "Year", "Pieces", "Minifigs",
    "UK Price", "US Price", "Image URL", "Brickset URL", "Lookup Status",
]


class LimitReached(Exception):
    """An API will not answer any more requests for now."""


def clean_barcode(value):
    """Return the barcode as a digit string, or None if it isn't one."""
    if value is None:
        return None
    if isinstance(value, float):
        value = int(value)
    digits = re.sub(r"[\s-]", "", str(value))
    if not digits.isdigit() or not 8 <= len(digits) <= 14:
        return None
    # Excel drops leading zeros from numbers; UPC codes are 12 digits.
    return digits.zfill(12)


def same_barcode(a, b):
    return bool(a and b) and str(a).lstrip("0") == str(b).lstrip("0")


def set_number_candidates(*texts):
    """Numbers in a product title that could be the set number, likeliest first."""
    found = []
    for text in texts:
        for match in re.finditer(r"(?<![\d.,$£€])\d{4,7}(?![\d.,])", text or ""):
            after = text[match.end():match.end() + 12].lower()
            if re.match(r"[\s-]*(pieces?|pcs?|pc)\b", after):
                continue
            if match.group() not in found:
                found.append(match.group())
    # Years look like set numbers, so try them last.
    return sorted(found, key=is_year)


def is_year(number):
    return bool(re.fullmatch(r"(19|20)\d\d", number))


def ask_user(label, barcode, options, scans=None):
    """Show each possible set and return the one picked, or None to skip."""
    print(f"\n{label}: barcode {barcode} could be more than one set.")
    default = None
    for i, (number, item, found, confirmed) in enumerate(options, 1):
        if found:
            price = ((found.get("LEGOCom") or {}).get("UK") or {}).get("retailPrice")
            details = [f"{label_}: {value}" for label_, value in (
                ("Theme", found.get("theme")), ("Year", found.get("year")),
                ("Pieces", found.get("pieces")), ("Minifigs", found.get("minifigs")),
                ("UK price", price)) if value not in (None, "")]
            print(f"  {i}) {number}  {found.get('name')}")
            print(f"       {', '.join(details)}")
            print(f"       {found.get('bricksetURL') or ''}")
            if confirmed:
                print("       Barcode matches on Brickset")
        else:
            print(f"  {i}) {number}")
            print(f"       https://brickset.com/sets/{number}-1")
        print(f"       Listing: {item.get('title')}")

    confirmed = [i for i, option in enumerate(options, 1) if option[3]]
    if len(confirmed) == 1:
        default = confirmed[0]
    hint = f", Enter for {default}" if default else ""
    while True:
        try:
            answer = input(f"Choose 1-{len(options)}, or s to skip{hint}: ").strip().lower()
        except EOFError:
            return None
        if answer == "" and default:
            return options[default - 1]
        if answer == "s":
            return None
        if scans is not None and len(answer) >= 8 and answer.isdecimal():
            scans.append(answer)  # a new scan arrived while we were asking
            print(f"Saved {answer} to look up next.")
            continue
        if answer.isdecimal() and 1 <= int(answer) <= len(options):
            return options[int(answer) - 1]


class Lookup:
    def __init__(self, cache_path, brickset_key):
        self.cache_path = cache_path
        self.key = brickset_key
        self.cache = json.loads(cache_path.read_text("utf-8")) if cache_path.exists() else {}
        self.last_upc_call = 0.0
        self.scans = None  # barcodes waiting their turn, in manual entry mode

    def save_to_cache(self, key, value):
        self.cache[key] = value
        self.cache_path.write_text(json.dumps(self.cache, indent=1), "utf-8")
        return value

    def upc_items(self, barcode):
        key = f"upc:{barcode}"
        if key in self.cache:
            cached = self.cache[key]
            if isinstance(cached, dict):  # saved by an earlier version of this script
                return [cached] if cached else []
            return cached
        for attempt in range(3):
            time.sleep(max(0, self.last_upc_call + UPC_DELAY - time.time()))
            response = requests.get(UPC_URL, params={"upc": barcode}, timeout=30)
            self.last_upc_call = time.time()
            if response.status_code != 429:
                break
            if response.json().get("code") == "EXCEED_LIMIT":
                raise LimitReached("UPCitemdb daily limit reached")
            time.sleep(60)
        else:
            raise LimitReached("UPCitemdb keeps refusing requests")
        if response.status_code == 404:
            return self.save_to_cache(key, [])
        if response.status_code == 400:
            return []  # rejected as an invalid barcode
        response.raise_for_status()
        return self.save_to_cache(key, response.json().get("items") or [])

    def brickset_set(self, number):
        key = f"brickset:{number}"
        if key in self.cache:
            return self.cache[key]
        full = number if "-" in number else f"{number}-1"
        response = requests.post(
            BRICKSET_URL,
            data={"apiKey": self.key, "userHash": "",
                "params": json.dumps({"setNumber": full})},
            timeout=30,
        )
        response.raise_for_status()
        body = response.json()
        if body.get("status") != "success":
            raise LimitReached(f"Brickset: {body.get('message')}")
        sets = body.get("sets") or []
        return self.save_to_cache(key, sets[0] if sets else {})

    def describe(self, barcode, known_number=None, label="Row"):
        """Return {column name: value} for one row."""
        choice_key = f"choice:{barcode}"
        chosen_by_user = False
        items = []
        numbers = {}  # possible set number -> the listing it came from
        if known_number:
            numbers = {known_number: {}}
        else:
            items = self.upc_items(barcode)
            if not items:
                return {"Lookup Status": "Barcode not found"}
            for item in items:
                for number in set_number_candidates(item.get("title"), item.get("model"),
                                                    item.get("description")):
                    numbers.setdefault(number, item)
            choice = self.cache.get(choice_key)
            if choice:  # picked on an earlier run, so don't ask again
                numbers = {choice: numbers.get(choice, items[0])}
                chosen_by_user = True

        options = []  # (number, listing, Brickset set, barcode confirmed)
        for number in sorted(numbers, key=is_year)[:5]:
            found = self.brickset_set(number) if self.key else {}
            if self.key and not found:
                continue
            codes = (found.get("barcode") or {}).values()
            confirmed = any(same_barcode(barcode, code) for code in codes)
            options.append((number, numbers[number], found, confirmed))
        # Ignore numbers that are probably just a year in the title.
        options = [o for o in options if o[3] or not is_year(o[0])] or options

        option = options[0] if options else None
        if len(options) > 1:
            option = ask_user(label, barcode, options, self.scans)
            if option is None:
                return {"Lookup Status": "Skipped: more than one possible set"}
            self.save_to_cache(choice_key, option[0])
            chosen_by_user = True

        if option and option[2]:
            found, confirmed = option[2], option[3]
            if confirmed:
                return from_brickset(found, "OK")
            if chosen_by_user:
                return from_brickset(found, "OK (chosen by you)")
            return from_brickset(found, "Check: barcode not confirmed by Brickset")

        number = option[0] if option else next(iter(numbers), None)
        item = option[1] if option else (items[0] if items else {})
        return {
            "Set Number": number,
            "Set Name": item.get("title"),
            "Image URL": (item.get("images") or [None])[0],
            "Lookup Status": ("Check: set not found on Brickset" if self.key
                              else "Basic info only (no Brickset key)"),
        }

def from_brickset(s, status):
    prices = s.get("LEGOCom") or {}
    variant = s.get("numberVariant")
    return {
        "Set Number": f"{s.get('number')}-{variant}" if variant else s.get("number"),
        "Set Name": s.get("name"),
        "Theme": s.get("theme"),
        "Subtheme": s.get("subtheme"),
        "Year": s.get("year"),
        "Pieces": s.get("pieces"),
        "Minifigs": s.get("minifigs"),
        "UK Price": (prices.get("UK") or {}).get("retailPrice"),
        "US Price": (prices.get("US") or {}).get("retailPrice"),
        "Image URL": (s.get("image") or {}).get("imageURL"),
        "Brickset URL": s.get("bricksetURL"),
        "Lookup Status": status,
    }


def load_brickset_key(path=SETTINGS_FILE):
    """Return the key from the settings file, or "" if there isn't one."""
    if not path.exists():
        return ""
    try:
        settings = json.loads(path.read_text("utf-8-sig"))
        return str(settings.get("brickset_api_key") or "").strip()
    except (ValueError, AttributeError):
        sys.exit(f"{path.name} is not valid. It should look like: "
                 '{"brickset_api_key": "your-key"}')


def header_map(sheet):
    return {str(c.value).strip().lower(): c.column for c in sheet[1] if c.value is not None}


def add_columns(sheet, headers, names):
    """Add any of these headings the sheet doesn't have yet."""
    next_col = sheet.max_column + 1 if headers else 1
    for name in names:
        if name.lower() not in headers:
            sheet.cell(row=1, column=next_col, value=name)
            headers[name.lower()] = next_col
            next_col += 1


def save(book, path):
    try:
        book.save(path)
        return True
    except PermissionError:
        print(f"Could not save {path}. Close it in Excel.")
        return False


def manual_entry(book, sheet, path, column, lookup):
    """Add a row for each barcode typed or scanned, saving after every one."""
    headers = header_map(sheet)
    add_columns(sheet, headers, [column, *OUTPUT_COLUMNS])
    barcode_col = headers[column.lower()]
    # The row each barcode is already on, to point out repeat scans.
    seen = {}
    last_row = 1
    for cells in sheet.iter_rows(min_row=2):
        if any(c.value is not None for c in cells):
            last_row = cells[0].row
            code = clean_barcode(cells[barcode_col - 1].value)
            if code:
                seen[code] = last_row

    lookup.scans = deque()
    saved = True
    print("Scan or type a barcode, then Enter. Type q to finish.")
    try:
        while True:
            raw = lookup.scans.popleft() if lookup.scans else input("Barcode: ")
            raw = raw.strip()
            if raw.lower() == "q":
                break
            if not raw:
                continue
            barcode = clean_barcode(raw)
            if not barcode:
                print(f"'{raw}' is not a barcode, try again.")
                continue

            row = last_row + 1
            if barcode in seen:
                print(f"Already on row {seen[barcode]}, adding another copy.")
            try:
                result = lookup.describe(barcode, label=f"Row {row}")
            except LimitReached as error:
                print(f"{error}. Keeping the barcode to look up later.")
                result = {"Lookup Status": "Not looked up: limit reached"}
            except (requests.RequestException, ValueError) as error:
                result = {"Lookup Status": f"Error: {type(error).__name__}"}

            sheet.cell(row=row, column=barcode_col, value=barcode)
            for name, value in result.items():
                if value not in (None, ""):
                    sheet.cell(row=row, column=headers[name.lower()], value=value)
            last_row = seen[barcode] = row
            saved = save(book, path)
            print(f"Row {row}: {barcode} -> Set {result.get('Set Number') or 'unknown'}  "
                  f"{result.get('Set Name') or ''} [{result['Lookup Status']}]")
    except (KeyboardInterrupt, EOFError):
        print()

    while not saved:
        input("Press Enter to try saving again.")
        saved = save(book, path)
    print(f"Finished. Results are in {path}")


def process(sheet, column, lookup):
    headers = header_map(sheet)
    if column.lower() not in headers:
        sys.exit(f"No column called '{column}'. Columns found: {', '.join(headers)}")
    barcode_col = headers[column.lower()]

    add_columns(sheet, headers, OUTPUT_COLUMNS)

    def cell(row, name):
        return sheet.cell(row=row, column=headers[name.lower()])

    for row in range(2, sheet.max_row + 1):
        raw = sheet.cell(row=row, column=barcode_col).value
        if raw is None:
            continue
        if str(cell(row, "Lookup Status").value or "").startswith("OK"):
            continue
        barcode = clean_barcode(raw)
        # A set number you typed in yourself (no status yet, or a failed one) is trusted.
        status = str(cell(row, "Lookup Status").value or "")
        typed = cell(row, "Set Number").value
        known = str(typed).strip() if typed and status in ("", "Barcode not found") else None

        if not barcode:
            result = {"Lookup Status": "Invalid barcode"}
        else:
            try:
                result = lookup.describe(barcode, known, f"Row {row}")
            except LimitReached as error:
                print(f"Stopping at row {row}: {error}. Run again later to continue.")
                return
            except (requests.RequestException, ValueError) as error:
                result = {"Lookup Status": f"Error: {type(error).__name__}"}

        for name, value in result.items():
            if value not in (None, ""):
                cell(row, name).value = value
        print(f"Row {row}: {raw} -> {result.get('Set Name') or ''} [{result['Lookup Status']}]")


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("file", type=Path, nargs="?", help="Excel file (.xlsx or .xlsm)")
    parser.add_argument("--column", default="Barcode", help="header of the barcode column")
    parser.add_argument("--sheet", help="sheet name (default: the first one)")
    parser.add_argument("--manual-entry", action="store_true",
                        help="scan or type barcodes instead of reading them from the sheet")
    args = parser.parse_args()
    if not args.file:
        if not args.manual_entry:
            parser.error("give an Excel file, or use --manual-entry")
        args.file = Path("scanned_sets.xlsx")

    if args.manual_entry and not args.file.exists():
        book = Workbook()
        if args.sheet:
            book.active.title = args.sheet
    else:
        book = load_workbook(args.file, keep_vba=args.file.suffix.lower() == ".xlsm")
    sheet = book[args.sheet] if args.sheet else book.worksheets[0]
    lookup = Lookup(args.file.with_name("lego_cache.json"), load_brickset_key())

    if args.manual_entry:
        manual_entry(book, sheet, args.file, args.column, lookup)
        return

    stem = args.file.stem
    output = args.file if stem.endswith("_enriched") else args.file.with_name(
        f"{stem}_enriched{args.file.suffix}")
    try:
        process(sheet, args.column, lookup)
    except KeyboardInterrupt:
        print("Interrupted, saving what we have.")

    if not save(book, output):
        sys.exit("Run again once the file is closed.")
    print(f"Saved {output}")


if __name__ == "__main__":
    main()
