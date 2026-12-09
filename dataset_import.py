"""Create a dataset in Guardium Insights / DDR and load rows from an .xlsx file (default fake_AD_sample.xlsx).

Uses the REST API only:
  POST /api/v3/integrations/datasets                 (EcosystemService_CreateDataset)
  POST /api/v3/integrations/datasets/{dataset_name}  (EcosystemService_DataInsert)

Requires: pip install openpyxl

Usage:
  python3 ad_import.py [--dry-run]

The script guides you through these steps:
  1. choose the data center (US or EU)
  2. paste the API key's encoded token (hidden as you type); it is tested before continuing
  3. choose the action: create a dataset, insert rows, or both
  4. choose the .xlsx file (default fake_AD_sample.xlsx in the script's own folder, offered only if it is there;
     or your own path), then the dataset name (suggested from the file name, e.g. FAKE_AD_SAMPLE, or your own)

The token is the "encoded" value of a Guardium API key, with or without the leading "Basic ".
--dry-run prints the requests that would be sent and sends nothing (the token is still tested).
"""
import argparse
import datetime
import getpass
import json
import os
import re
import ssl
import urllib.error
import urllib.parse
import urllib.request

import openpyxl

# ---------------------------------------------------------------------------
# Connection (set interactively by main(); the placeholders are only defaults)
# ---------------------------------------------------------------------------
DATA_CENTERS = {
    "1": "https://guardium.security.ibm.com/",
    "2": "https://eu.guardium.security.ibm.com/",
}
GUARDIUM_URL = "https://YOUR_GUARDIUM_HOST"
ENCODED_TOKEN = "YOUR_ENCODED_TOKEN"  # "Basic xxxx" or just "xxxx"

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
DATASET_NAME = "AD_IMPORT"  # must satisfy normalize_dataset_name() below

# Dataset names are backend tables in Redshift, so they follow Redshift's standard-identifier rules
# (https://docs.aws.amazon.com/redshift/latest/dg/r_names.html), restricted to the conservative form
# the existing Guardium tables use (ANALYTIC_OUTLIERS_SUMMARY, EFULL_SQL, ...):
#   - UPPERCASE letters, digits and underscores only (no spaces, quotes, hyphens or "$")
#   - starts with a letter or underscore, 1-127 characters
#   - not a Redshift reserved word
MAX_NAME_LENGTH = 127
REDSHIFT_RESERVED_WORDS = frozenset({
    "AES128", "AES256", "ALL", "ALLOWOVERWRITE", "ANALYSE", "ANALYZE", "AND", "ANY", "ARRAY", "AS", "ASC",
    "AUTHORIZATION", "AZ64", "BACKUP", "BETWEEN", "BINARY", "BLANKSASNULL", "BOTH", "BYTEDICT", "BZIP2",
    "CASE", "CAST", "CHECK", "COLLATE", "COLUMN", "CONSTRAINT", "CREATE", "CREDENTIALS", "CROSS",
    "CURRENT_DATE", "CURRENT_TIME", "CURRENT_TIMESTAMP", "CURRENT_USER", "CURRENT_USER_ID", "DEFAULT",
    "DEFERRABLE", "DEFLATE", "DEFRAG", "DELTA", "DELTA32K", "DESC", "DISABLE", "DISTINCT", "DO", "ELSE",
    "EMPTYASNULL", "ENABLE", "ENCODE", "ENCRYPT", "ENCRYPTION", "END", "EXCEPT", "EXPLICIT", "FALSE", "FOR",
    "FOREIGN", "FREEZE", "FROM", "FULL", "GLOBALDICT256", "GLOBALDICT64K", "GRANT", "GROUP", "GZIP",
    "HAVING", "IDENTITY", "IGNORE", "ILIKE", "IN", "INITIALLY", "INNER", "INTERSECT", "INTERVAL", "INTO",
    "IS", "ISNULL", "JOIN", "LEADING", "LEFT", "LIKE", "LIMIT", "LOCALTIME", "LOCALTIMESTAMP", "LUN",
    "LUNS", "LZO", "LZOP", "MINUS", "MOSTLY16", "MOSTLY32", "MOSTLY8", "NATURAL", "NEW", "NOT", "NOTNULL",
    "NULL", "NULLS", "OFF", "OFFLINE", "OFFSET", "OID", "OLD", "ON", "ONLY", "OPEN", "OR", "ORDER", "OUTER",
    "OVERLAPS", "PARALLEL", "PARTITION", "PERCENT", "PERMISSIONS", "PIVOT", "PLACING", "PRIMARY", "RAW",
    "READRATIO", "RECOVER", "REFERENCES", "REJECTLOG", "RESORT", "RESPECT", "RESTORE", "RIGHT", "SELECT",
    "SESSION_USER", "SIMILAR", "SNAPSHOT", "SOME", "SYSDATE", "SYSTEM", "TABLE", "TAG", "TDES", "TEXT255",
    "TEXT32K", "THEN", "TIMESTAMP", "TO", "TOP", "TRAILING", "TRUE", "TRUNCATECOLUMNS", "UNION", "UNIQUE",
    "UNNEST", "UNPIVOT", "USER", "USING", "VERBOSE", "VERSION", "WALLET", "WHEN", "WHERE", "WITH",
    "WITHOUT",
})


def normalize_dataset_name(raw):
    """Return `raw` as a valid dataset (Redshift table) name, or raise ValueError saying what is wrong.

    Surrounding whitespace is trimmed, letters are uppercased, and inner spaces become underscores.
    """
    name = re.sub(r"\s+", "_", str(raw).strip()).upper()
    if not name:
        raise ValueError("The name is empty.")
    if len(name) > MAX_NAME_LENGTH:
        raise ValueError(f"The name is {len(name)} characters; the maximum is {MAX_NAME_LENGTH}.")
    if not re.fullmatch(r"[A-Z0-9_]+", name):
        bad = sorted(set(re.sub(r"[A-Z0-9_]", "", name)))
        raise ValueError(f"Only letters, digits and underscores are allowed (found: {' '.join(bad)}).")
    if name[0].isdigit():
        raise ValueError("The name must start with a letter or underscore, not a digit.")
    if name in REDSHIFT_RESERVED_WORDS:
        raise ValueError(f"{name} is a Redshift reserved word; add a prefix, for example AD_{name}.")
    return name

XLSX_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fake_AD_sample.xlsx")  # next to this script
SHEET_NAME = "AD_Sample_Scrubbed"  # the Field_Notes sheet is documentation, not data
BATCH_SIZE = 1000  # insert limit per request, per the reference script's docstring (not in the spec)
VERIFY_TLS = True

# Every column is TEXT except the Active Directory FILETIME columns below, which are created as
# TIMESTAMP so reports can filter and sort on them. Column types and sizes offered by the Guardium
# "Create dataset" page (read from its UI; the OpenAPI specs list only the first five types):
SUPPORTED_COLUMN_TYPES = ("TEXT", "TIMESTAMP", "DATE", "INTEGER", "FLOAT", "BOOLEAN", "JSON")
ALLOWED_TEXT_SIZES = (32, 256, 1024, 4096)  # bytes; the UI default is 256
MIN_TEXT_SIZE = 256  # never go below the UI default, so later loads with slightly longer values still fit

# Columns holding Windows FILETIME (100-ns ticks since 1601-01-01 UTC) as an 18-digit string.
# They become TIMESTAMP columns; values are sent as ISO 8601 UTC, e.g. 2025-01-01T15:04:05Z.
FILETIME_COLUMNS = ("pwdLastSet", "lastLogon")
TIMESTAMP_COLUMN_SIZE = "10"  # from the reference repo's README; not verified against the API
FILETIME_NEVER = (0, 9223372036854775807)  # AD uses 0 and 2^63-1 for "never"


# ---------------------------------------------------------------------------
# Spreadsheet
# ---------------------------------------------------------------------------
def column_name(name):
    """Return a spreadsheet header as a column name: kept as typed, except that all-uppercase names are lowercased.

    `sAMAccountName`, `memberOf`, `source_extract` and `_id` are unchanged; `LOB` -> `lob`. Surrounding whitespace is
    trimmed. Mixed case and camelCase are fine; the user only wants to avoid all-caps names.
    """
    name = name.strip()
    return name.lower() if name.isupper() else name


def read_spreadsheet(path=XLSX_PATH, sheet_name=SHEET_NAME):
    """Return (headers, rows). rows is a list of dicts keyed by header; all values are strings.

    Headers are converted with column_name(); a ValueError is raised if two headers become the same name.
    Reads `sheet_name`, or the first sheet if the workbook has no sheet of that name.
    Empty cells and whitespace-only cells (e.g. mobile = " ") become "". Fully blank rows are skipped.
    """
    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = workbook[sheet_name] if sheet_name in workbook.sheetnames else workbook[workbook.sheetnames[0]]
    rows_iter = ws.iter_rows(values_only=True)
    headers = [column_name(str(h)) for h in next(rows_iter) if h is not None]
    if len({h.lower() for h in headers}) != len(headers):
        raise ValueError(f"Column names clash (names are compared ignoring case): {headers}")

    rows = []
    for raw in rows_iter:
        row = {h: ("" if v is None else str(v).strip()) for h, v in zip(headers, raw)}
        if any(row.values()):
            rows.append(row)
    return headers, rows


# ---------------------------------------------------------------------------
# REST helpers
# ---------------------------------------------------------------------------
def auth_header():
    """Value for the `authorization` header: the encoded API key, prefixed with 'Basic ' if missing."""
    token = ENCODED_TOKEN.strip()
    return token if token.lower().startswith("basic ") else f"Basic {token}"


def _request(method, path, payload=None):
    url = GUARDIUM_URL.rstrip("/") + path
    request = urllib.request.Request(
        url,
        data=None if payload is None else json.dumps(payload).encode("utf-8"),
        method=method,
        headers={"accept": "application/json", "content-type": "application/json", "authorization": auth_header()},
    )
    global VERIFY_TLS
    while True:
        context = None if VERIFY_TLS else ssl._create_unverified_context()
        try:
            with urllib.request.urlopen(request, context=context, timeout=60) as response:
                return json.loads(response.read().decode("utf-8") or "{}")
        except urllib.error.HTTPError as err:
            raise RuntimeError(f"{method} {url} failed: HTTP {err.code} {err.read().decode('utf-8', 'replace')}") from err
        except urllib.error.URLError as err:
            if VERIFY_TLS and isinstance(err.reason, ssl.SSLCertVerificationError):
                print(f"\n  WARNING: the certificate presented by {GUARDIUM_URL} is not trusted ({err.reason.verify_message}).")
                print("  Continuing WITHOUT certificate verification: your API token could be exposed to an impostor server.")
                VERIFY_TLS = False
                continue
            raise RuntimeError(f"{method} {url} failed: {err.reason}") from err


def _post(path, payload, dry_run=False):
    if dry_run:
        print(f"[dry-run] POST {GUARDIUM_URL.rstrip('/') + path}")
        print(json.dumps(payload, indent=2)[:1500])
        return {}
    return _request("POST", path, payload)


def list_dataset_names():
    """Read-only call; also serves as the connection/token test. Returns the dataset names (first 100)."""
    result = _request("GET", "/api/v3/integrations/datasets?limit=100")
    return [r.get("dataset_name") for r in result.get("records", [])]


# ---------------------------------------------------------------------------
# Timestamps
# ---------------------------------------------------------------------------
def is_timestamp_column(name):
    return name.lower() in {c.lower() for c in FILETIME_COLUMNS}


def filetime_to_iso(value):
    """'134233872836687572' -> '2026-...Z'. Returns "" for blank or 'never' values; raises ValueError if not a number."""
    value = value.strip()
    if not value:
        return ""
    ticks = int(value)
    if ticks in FILETIME_NEVER:
        return ""
    moment = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc) + datetime.timedelta(microseconds=ticks // 10)
    return moment.strftime("%Y-%m-%dT%H:%M:%SZ")


def convert_timestamps(rows):
    """Replace FILETIME strings with ISO 8601 UTC in the timestamp columns.

    Blank or 'never' values are removed from the row (no key is sent). Raises ValueError naming the row and column
    if a value is not a FILETIME number.
    """
    converted = []
    for number, row in enumerate(rows, start=1):  # position among the rows being sent
        new_row = {}
        for key, value in row.items():
            if is_timestamp_column(key):
                try:
                    value = filetime_to_iso(value)
                except ValueError:
                    raise ValueError(f"Entry {number}, column {key}: '{value}' is not a Windows FILETIME number") from None
                if not value:
                    continue
            new_row[key] = value
        converted.append(new_row)
    return converted


# ---------------------------------------------------------------------------
# 1) Create the dataset
# ---------------------------------------------------------------------------
def text_size_for(max_bytes):
    """Smallest allowed TEXT size (at least MIN_TEXT_SIZE) that holds `max_bytes`; the largest size if none does."""
    for size in ALLOWED_TEXT_SIZES:
        if size >= max(max_bytes, MIN_TEXT_SIZE):
            return size
    return ALLOWED_TEXT_SIZES[-1]


def max_value_bytes(headers, rows):
    """Longest UTF-8 value, in bytes, for each column."""
    return {h: max((len(r[h].encode("utf-8")) for r in rows), default=0) for h in headers}


def oversized_columns(headers, rows):
    """{column: (longest bytes, number of rows over the limit)} for values that exceed the largest TEXT size."""
    limit = ALLOWED_TEXT_SIZES[-1]
    longest = max_value_bytes(headers, rows)
    return {h: (longest[h], sum(1 for r in rows if len(r[h].encode("utf-8")) > limit))
            for h in headers if longest[h] > limit}


def build_column_definitions(headers, rows):
    longest = max_value_bytes(headers, rows)
    columns = []
    for name in headers:
        if is_timestamp_column(name):
            column_type, size = "TIMESTAMP", TIMESTAMP_COLUMN_SIZE
        else:
            column_type, size = "TEXT", str(text_size_for(longest[name]))
        columns.append({"column_name": name, "column_type": column_type, "column_size": size, "allow_null": True})
    return columns


def apply_size_handling(rows, skip_rows=(), truncate=False):
    """Drop the rows at `skip_rows` (0-based) and/or cut every value to the largest TEXT size, on a UTF-8 boundary."""
    limit = ALLOWED_TEXT_SIZES[-1]
    rows = [r for i, r in enumerate(rows) if i not in skip_rows]
    if truncate:
        rows = [{k: v.encode("utf-8")[:limit].decode("utf-8", "ignore") for k, v in r.items()} for r in rows]
    return rows


def create_dataset(dataset_name=DATASET_NAME, xlsx_path=XLSX_PATH, dry_run=False, skip_rows=(), truncate=False):
    """Create the dataset with one TEXT column per spreadsheet column."""
    dataset_name = normalize_dataset_name(dataset_name)
    headers, rows = read_spreadsheet(xlsx_path)
    rows = apply_size_handling(rows, skip_rows, truncate)
    payload = {
        "is_new": True,
        "detail": {
            "dataset_name": dataset_name,
            "description": f"Imported from {os.path.basename(xlsx_path)}",
            "columns": build_column_definitions(headers, rows),
        },
    }
    result = _post("/api/v3/integrations/datasets", payload, dry_run)
    print(f"Create dataset {dataset_name}: {len(headers)} columns" + ("" if dry_run else f" -> {result}"))
    return result


# ---------------------------------------------------------------------------
# 2) Insert rows
# ---------------------------------------------------------------------------
def build_entries(rows):
    return [{"entry": row} for row in rows]


def insert_rows(dataset_name=DATASET_NAME, xlsx_path=XLSX_PATH, dry_run=False, skip_rows=(), truncate=False):
    """Insert every spreadsheet row, in batches of BATCH_SIZE. Returns the total reported inserted."""
    dataset_name = normalize_dataset_name(dataset_name)
    _, rows = read_spreadsheet(xlsx_path)
    rows = convert_timestamps(apply_size_handling(rows, skip_rows, truncate))
    entries = build_entries(rows)
    total = 0
    for start in range(0, len(entries), BATCH_SIZE):
        batch = entries[start:start + BATCH_SIZE]
        payload = {"dataset_name": dataset_name, "entries": batch}
        result = _post(f"/api/v3/integrations/datasets/{dataset_name}", payload, dry_run)
        if dry_run:
            total += len(batch)
            continue
        inserted = result.get("entries_inserted", 0)
        if inserted != len(batch):
            raise RuntimeError(f"Batch at row {start}: sent {len(batch)}, server reported {inserted}: {result}")
        total += inserted
    print(f"Insert into {dataset_name}: {total} of {len(entries)} rows" + (" (dry-run)" if dry_run else ""))
    return total


# ---------------------------------------------------------------------------
# Interactive guide
# ---------------------------------------------------------------------------
def _choose(title, options):
    """Print a numbered menu and return the key of the chosen option. Ctrl+C / Ctrl+D quits."""
    print(f"\n{title}")
    for key, label in options.items():
        print(f"  {key}) {label}")
    while True:
        choice = input("Enter a number: ").strip()
        if choice in options:
            return choice
        print(f"  Please enter one of: {', '.join(options)}")


def normalize_base_url(raw):
    """'host', 'https://host/' or 'https://host:8443/any/path' -> 'https://host[:port]'. Raises ValueError if unusable."""
    url = raw.strip().strip("'\"")
    if not url:
        raise ValueError("nothing entered")
    if "://" not in url:
        url = "https://" + url
    parts = urllib.parse.urlsplit(url)
    if parts.scheme not in ("https", "http"):
        raise ValueError(f"unsupported scheme '{parts.scheme}' (use https)")
    try:
        host_ok = bool(parts.hostname) and " " not in parts.netloc
        parts.port  # raises ValueError for a bad port
    except ValueError:
        host_ok = False
    if not host_ok:
        raise ValueError("could not find a valid host name")
    return f"{parts.scheme}://{parts.netloc}"


def prompt_data_center():
    global GUARDIUM_URL
    options = {**DATA_CENTERS, str(len(DATA_CENTERS) + 1): "Enter a custom URL"}
    choice = _choose("Step 1 of 4 - Which data center are you using?", options)
    if choice in DATA_CENTERS:
        GUARDIUM_URL = DATA_CENTERS[choice]
    else:
        print("  Enter the base URL of your Guardium Insights / Data Security Center, for example")
        print("  https://my-tenant.example.com. Anything after the host name (a path) is ignored.")
        while True:
            try:
                GUARDIUM_URL = normalize_base_url(input("Base URL: "))
                break
            except ValueError as err:
                print(f"  Invalid URL: {err}")
        if GUARDIUM_URL.startswith("http://"):
            print("  Warning: http:// sends your token unencrypted. Use https:// unless you are sure.")
    print(f"Using {GUARDIUM_URL}")


def prompt_token(max_attempts=3):
    """Ask for the encoded token (hidden) and test it. Returns the dataset names seen on the tenant."""
    global ENCODED_TOKEN
    print("\nStep 2 of 4 - API key encoded token")
    print('Paste the "encoded" value of your API key (with or without the leading "Basic "). Input is hidden.')
    for attempt in range(1, max_attempts + 1):
        ENCODED_TOKEN = getpass.getpass("Encoded token: ").strip()
        if not ENCODED_TOKEN:
            print("  No token entered.")
            continue
        print("Testing the token (read-only request)...")
        try:
            names = list_dataset_names()
        except RuntimeError as err:
            print(f"  Token test failed: {err}")
            if attempt < max_attempts:
                print("  Check the token, and that it was issued on the data center you chose, then try again.")
            continue
        print(f"  OK - authenticated; {len(names)} dataset(s) visible.")
        return names
    raise SystemExit("Could not authenticate. Check the data center choice and the token, then run the script again.")


def prompt_yes_no(question):
    """Ask a yes/no question; re-prompts until the answer is y/yes or n/no."""
    while True:
        answer = input(f"{question} (y/n): ").strip().lower()
        if answer in ("y", "yes"):
            return True
        if answer in ("n", "no"):
            return False
        print("  Please answer y or n.")


def prompt_action():
    return _choose(
        "Step 3 of 4 - What do you want to do?",
        {
            "1": "Create a dataset (columns from the spreadsheet)",
            "2": "Insert the spreadsheet rows into a dataset",
            "3": "Both: create, then insert",
            "4": "Quit",
        },
    )


def suggest_dataset_name(xlsx_path):
    """Dataset name suggested by the file name: 'fake_AD_sample.xlsx' -> 'FAKE_AD_SAMPLE'.

    Characters other than letters and digits become underscores. If the result is not a valid name (for example it
    starts with a digit or is a reserved word), 'DS_' is put in front. Returns None if no valid name can be made.
    """
    stem = re.sub(r"[^A-Za-z0-9]+", "_", os.path.splitext(os.path.basename(xlsx_path))[0]).strip("_")
    if not stem:
        return None
    for candidate in (stem, f"DS_{stem}"):
        try:
            return normalize_dataset_name(candidate)
        except ValueError:
            continue
    return None


def prompt_dataset_name(existing_names, action, xlsx_path):
    """Offer a dataset name suggested by the file name, or a custom one. Warns if the choice looks wrong for the action."""
    suggested = suggest_dataset_name(xlsx_path)
    options = {"1": f"Use the suggested name '{suggested}' (from the file name)", "2": "Enter a different name"}
    if suggested is None:
        print("\nStep 4 of 4 - Dataset name\n  No valid name can be made from the file name.")
        choice = "2"
    else:
        choice = _choose("Step 4 of 4 - Dataset name", options)
    if choice == "1":
        name = suggested
    else:
        print("  Rules: UPPERCASE letters, digits and underscores; no spaces; start with a letter or underscore;")
        print("  up to 127 characters; not a Redshift reserved word. Spaces and lowercase are fixed for you.")
        while True:
            try:
                name = normalize_dataset_name(input("Dataset name: "))
                break
            except ValueError as err:
                print(f"  Invalid name: {err}")
        print(f"  Using '{name}'.")

    if action in ("1", "3") and name in existing_names:
        print(f"  Note: a dataset named {name} already exists on this tenant; creating it may fail.")
    if action == "2" and name not in existing_names:
        print(f"  Note: no dataset named {name} was found on this tenant; the insert will fail unless it exists.")
    return name


def list_xlsx_in_cwd():
    """.xlsx files in the working directory (not recursive), skipping Excel lock files like ~$x.xlsx."""
    return sorted(
        f for f in os.listdir(os.getcwd())
        if f.lower().endswith(".xlsx") and not f.startswith("~$") and os.path.isfile(f)
    )


def prompt_xlsx_path():
    """Offer the default spreadsheet if it exists, or another path. Re-prompts until the file exists."""
    default = os.path.normpath(XLSX_PATH)
    if os.path.isfile(default):
        choice = _choose(
            "Spreadsheet file",
            {"1": f"Use the default file: {default}", "2": "Enter a different path"},
        )
    else:
        print(f"\nSpreadsheet file\n  The default file was not found: {default}")
        choice = "2"
    if choice == "1":
        path = default
    else:
        candidates = list_xlsx_in_cwd()
        if candidates:
            print(f"\n  .xlsx files in the working directory ({os.getcwd()}):")
            for i, name in enumerate(candidates, 1):
                print(f"    {i}) {name}")
            prompt = "Enter a number from the list, or a path to the .xlsx file: "
        else:
            print(f"\n  No .xlsx files found in the working directory ({os.getcwd()}).")
            prompt = "Path to the .xlsx file: "
        print(f"  Tip: a relative path is resolved from {os.getcwd()}. An absolute path or ~/... works from anywhere.")
        while True:
            answer = input(prompt).strip().strip("'\"")
            if answer.isdigit() and 1 <= int(answer) <= len(candidates):
                answer = candidates[int(answer) - 1]
            path = os.path.abspath(os.path.expanduser(answer))
            if os.path.isfile(path) and path.lower().endswith(".xlsx"):
                break
            print(f"  Not found, or not an .xlsx file: {path}")
            if not os.path.isabs(os.path.expanduser(answer)):
                print(f"  (Relative path '{answer}' was resolved from {os.getcwd()}.)")
    if not os.path.isfile(path):
        raise RuntimeError(f"Spreadsheet not found: {path}")
    headers, rows = read_spreadsheet(path)
    print(f"  {os.path.basename(path)}: {len(headers)} columns, {len(rows)} data row(s).")
    return path


def check_value_sizes(path):
    """Look for values longer than the largest TEXT column (4096 bytes).

    Prints which column and rows are affected, then asks what to do.
    Returns (rows_to_skip, truncate), or None if the user chooses to quit.
    """
    headers, rows = read_spreadsheet(path)
    limit = ALLOWED_TEXT_SIZES[-1]
    too_long = oversized_columns(headers, rows)
    if not too_long:
        print(f"  All values fit the column sizes (largest TEXT size is {limit} bytes).")
        return set(), False

    print(f"\n  Some values are longer than the largest TEXT size ({limit} bytes):")
    bad_rows = set()
    for col, (longest, count) in too_long.items():
        print(f"    column {col}: longest value {longest} bytes, {count} row(s) over the limit")
        for i, row in enumerate(rows):
            if len(row[col].encode("utf-8")) > limit:
                bad_rows.add(i)
                ident = row.get("sAMAccountName") or row.get("cn") or f"row {i + 1}"
                print(f"      row {i + 1} ({ident}): {len(row[col].encode('utf-8'))} bytes")
    choice = _choose(
        "What should happen to those rows?",
        {
            "1": f"Skip them ({len(bad_rows)} row(s) will not be loaded)",
            "2": f"Cut the long values to {limit} bytes (data is lost; cut at a whole character)",
            "3": "Quit so I can fix the spreadsheet",
        },
    )
    if choice == "3":
        return None
    return (bad_rows, False) if choice == "1" else (set(), True)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--dry-run", action="store_true", help="print the requests, send nothing")
    args = parser.parse_args()

    try:
        prompt_data_center()
        existing = prompt_token()
        first_pass = True
        while True:  # after each action, ask whether to import more data; if so, back to step 3
            action = prompt_action()
            if action == "4":
                print("Nothing done." if first_pass else "Done.")
                return
            path = prompt_xlsx_path()
            name = prompt_dataset_name(existing, action, path)
            handling = check_value_sizes(path)
            if handling is None:
                print("Nothing done. Fix the spreadsheet and run the script again.")
                return
            skip_rows, truncate = handling
            if action in ("1", "3"):
                create_dataset(name, path, dry_run=args.dry_run, skip_rows=skip_rows, truncate=truncate)
            if action in ("2", "3"):
                insert_rows(name, path, dry_run=args.dry_run, skip_rows=skip_rows, truncate=truncate)
            first_pass = False
            if not prompt_yes_no("\nDo you want to import more data?"):
                print("Done.")
                return
            existing = list_dataset_names()  # pick up a dataset that was just created
    except (KeyboardInterrupt, EOFError):
        raise SystemExit("\nCancelled.")
    except RuntimeError as err:
        raise SystemExit(f"\nError: {err}")


if __name__ == "__main__":
    main()
