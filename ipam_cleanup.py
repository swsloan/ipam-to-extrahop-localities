#!/usr/bin/env python3
"""
ipam_cleanup.py - Turn an IPAM export (subnets and their descriptions, from
any IPAM or network-documentation tool) into a network-locality import file
for ExtraHop RevealX.

Input: a .csv or .xlsx file. By default the script looks for these headers
(any order, any case):
    Id, Address, CIDR, Type, Display Name, ParentId, Group Description, VLAN, Location
Only Address is required. If your export names its columns differently, map
them with --column, for example:
    --column "Address=Network" --column "CIDR=Prefix Length"
    --column "Group Description=Comment"

What it does:
  * If there is a Type column, keeps only rows whose Type is "Subnet" (or the
    value given with --subnet-type). Other rows, such as groups or
    supernets, are skipped and counted. Without a Type column every row is
    treated as a subnet.
  * Builds each network from the Address and CIDR columns. Address can also
    hold the whole network, such as 10.1.2.0/24.
  * Names each network locality from Group Description. If that is blank it
    uses Display Name. If both are blank it asks you for a name (or skips the
    row when run with --non-interactive).
  * Merges subnets that end up with the same name into one locality with
    several CIDR blocks.
  * Writes a short notes column from Display Name, Group Description, VLAN
    and Location, leaving out values that repeat the name, the subnet or each
    other. The import script uses it as the description of the locality and
    of its device group.

Output (CSV, UTF-8, opens in Excel):
  * <output>                 one row per network locality, for review and for
                             extrahop_import.py
  * <output>_issues.csv      rows that were skipped or need attention

Requires Python 3.8+. Reading .xlsx needs the openpyxl package; .csv needs
nothing beyond the standard library.
"""

import argparse
import csv
import ipaddress
import os
import re
import sys
from collections import OrderedDict

EXPECTED_HEADERS = [
    "Id", "Address", "CIDR", "Type", "Display Name", "ParentId",
    "Group Description", "VLAN", "Location",
]
REQUIRED_HEADERS = ["Address"]

OUTPUT_COLUMNS = [
    "name", "locality_type", "networks", "cidr_count", "merged",
    "notes", "warnings", "source_ids",
]
ISSUE_COLUMNS = ["source_id", "address", "cidr", "type", "issue"]

# The ExtraHop UI refuses to save a network locality whose description is
# longer than 255 characters. The REST API accepts longer text on create, but
# the locality then can't be edited in the UI until the text is shortened.
MAX_DESCRIPTION = 255


# --------------------------------------------------------------------------
# Reading the input
# --------------------------------------------------------------------------

def cell_to_text(value):
    """Return a cell value as clean text. Whole floats lose their '.0'."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())  # trims and collapses whitespace/newlines


def read_csv_rows(path):
    raw = None
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            with open(path, newline="", encoding=encoding) as handle:
                raw = handle.read()
            break
        except UnicodeDecodeError:
            continue
    if raw is None:
        sys.exit(f"ERROR: could not decode {path} as UTF-8 or Windows-1252.")
    try:
        dialect = csv.Sniffer().sniff(raw[:8192], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    return list(csv.reader(raw.splitlines(keepends=True), dialect))


def read_xlsx_rows(path, sheet_name=None):
    try:
        import openpyxl
    except ImportError:
        sys.exit(
            "ERROR: reading .xlsx needs the openpyxl package "
            "(pip install openpyxl).\n"
            "Alternatively, open the file in Excel and use "
            "File > Save As > 'CSV UTF-8 (Comma delimited)', then run this "
            "script on the .csv."
        )
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name:
        if sheet_name not in workbook.sheetnames:
            sys.exit(f"ERROR: sheet '{sheet_name}' not found. "
                     f"Sheets: {', '.join(workbook.sheetnames)}")
        sheet = workbook[sheet_name]
    else:
        sheet = workbook[workbook.sheetnames[0]]
    rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    workbook.close()
    return rows


def load_records(path, sheet_name=None, column_map=None):
    """Return (records, columns_found). Each record is a dict keyed by the
    expected field names. column_map maps a field name to the header used in
    this export, for fields whose header differs."""
    column_map = column_map or {}
    header_for = {f: column_map.get(f, f) for f in EXPECTED_HEADERS}
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        rows = read_xlsx_rows(path, sheet_name)
    elif ext in (".csv", ".txt"):
        rows = read_csv_rows(path)
    else:
        sys.exit(f"ERROR: unsupported file type '{ext}'. Use .csv or .xlsx.")

    # The header row is the first row that contains the Address header.
    address_header = header_for["Address"].lower()
    header_index = None
    for i, row in enumerate(rows):
        cells = [cell_to_text(c).lower() for c in row]
        if address_header in cells:
            header_index = i
            break
    if header_index is None:
        sys.exit(f"ERROR: no header row with a '{header_for['Address']}' column "
                 f"was found. If the export calls it something else, use "
                 f"--column \"Address=<header>\".")

    header_cells = [cell_to_text(c).lower() for c in rows[header_index]]
    column_of = {}
    for name in EXPECTED_HEADERS:
        if header_for[name].lower() in header_cells:
            column_of[name] = header_cells.index(header_for[name].lower())
    for field, header in column_map.items():
        if field in EXPECTED_HEADERS and field not in column_of:
            print(f"Note: --column {field}={header}: no '{header}' column in the file.")
    absent = [h for h in EXPECTED_HEADERS if h not in column_of]
    if absent:
        print(f"Note: these columns are not in the file and will be treated "
              f"as blank: {', '.join(absent)}")

    records = []
    for row_number, row in enumerate(rows[header_index + 1:],
                                     start=header_index + 2):
        if not any(cell_to_text(c) for c in row):
            continue  # blank line
        record = {"_row": row_number}
        for name in EXPECTED_HEADERS:
            idx = column_of.get(name)
            record[name] = cell_to_text(row[idx]) if idx is not None and idx < len(row) else ""
        records.append(record)
    return records, set(column_of)


# --------------------------------------------------------------------------
# Building localities
# --------------------------------------------------------------------------

def source_label(record):
    return record["Id"] or f"row {record['_row']}"


def parse_network(record):
    """Return (network, warning) or (None, error) for a record."""
    address = record["Address"].replace(" ", "")
    prefix = record["CIDR"].replace(" ", "").lstrip("/")
    if not address:
        return None, "Address is blank"
    if "/" in address:  # the Address column holds the whole network
        address, _, own_prefix = address.partition("/")
        prefix = prefix or own_prefix
    if not prefix:
        return None, "CIDR is blank"
    try:
        strict = ipaddress.ip_network(f"{address}/{prefix}", strict=True)
        return strict, ""
    except ValueError:
        pass
    try:
        loose = ipaddress.ip_network(f"{address}/{prefix}", strict=False)
    except ValueError as exc:
        return None, f"not a valid network ({exc})"
    return loose, (f"{address}/{prefix} has host bits set; "
                   f"used {loose.with_prefixlen}")


def _letters_digits(text):
    """Lower-case text with only letters and digits, so that 'V100_LAB_ADMIN'
    and 'V100-LAB_ADMIN' compare as the same."""
    return re.sub(r"[^0-9a-z]", "", text.lower())


def restates_network(text, network):
    """True if text only repeats the subnet, for example '10.20.30.x',
    '10.20.30.0/24' or '10.20.30.0 /24'."""
    compact = text.replace(" ", "").lower()
    address = str(network.network_address)
    if compact in (address, network.with_prefixlen):
        return True
    match = re.fullmatch(r"([0-9.]+?)\.x(/\d+)?", compact)
    return bool(match and address.startswith(match.group(1) + "."))


def build_description(name, items):
    """Build a short description for one locality: its name, then only the
    details that don't repeat the name, the CIDR blocks or another field.
    Returns (description, warning); the description is never longer than
    MAX_DESCRIPTION characters, and warning says what was cut, if anything.

    items: list of (network, record) pairs."""
    # VLAN or Location shared by every subnet is stated once.
    shared = []
    shared_fields = set()
    for field in ("VLAN", "Location"):
        values = {record[field] for _, record in items}
        if len(values) == 1 and "" not in values:
            shared.append(f"{field}: {values.pop()}")
            shared_fields.add(field)

    details = OrderedDict()  # CIDR -> list of details for that subnet
    name_key = _letters_digits(name)
    for network, record in items:
        bits = details.setdefault(network.with_prefixlen, [])
        group_desc, display = record["Group Description"], record["Display Name"]
        if group_desc and _letters_digits(group_desc) != name_key:
            bits.append(f"Group Description: {group_desc}")
        if (display
                and _letters_digits(display) not in (name_key, _letters_digits(group_desc))
                and not restates_network(display, network)):
            bits.append(f"Display Name: {display}")
        for field in ("VLAN", "Location"):
            if field not in shared_fields and record[field]:
                bits.append(f"{field}: {record[field]}")
        # Duplicate rows for the same CIDR: keep each detail once.
        details[network.with_prefixlen] = list(OrderedDict.fromkeys(bits))

    # The description starts with the name the locality was given (from
    # Group Description, Display Name or the prompt), without the prefix the
    # import script adds.
    if len(details) == 1:
        text = "; ".join([name] + shared + next(iter(details.values())))
        if len(text) <= MAX_DESCRIPTION:
            return text, ""
        return (text[:MAX_DESCRIPTION - 3].rstrip() + "...",
                f"description cut to {MAX_DESCRIPTION} characters")

    head = ["; ".join([name] + shared)]
    entries = [f"{cidr}: {'; '.join(bits)}" for cidr, bits in details.items() if bits]
    text = " | ".join(head + entries)
    if len(text) <= MAX_DESCRIPTION:
        return text, ""
    # Too long: keep as many whole subnet entries as fit, then say how many
    # were left out.
    for keep in range(len(entries) - 1, -1, -1):
        left_out = len(entries) - keep
        text = " | ".join(head + entries[:keep] + [f"+{left_out} more subnets"])
        if len(text) <= MAX_DESCRIPTION:
            return text, (f"description cut to {MAX_DESCRIPTION} characters: "
                          f"details for {left_out} subnets left out")
    text = " | ".join(head + [f"+{len(entries)} subnets with details"])
    return (text[:MAX_DESCRIPTION - 3].rstrip() + "..." if len(text) > MAX_DESCRIPTION
            else text), f"description cut to {MAX_DESCRIPTION} characters"


def ask_for_name(record, network, interactive):
    if not interactive:
        return ""
    print()
    print(f"Subnet {network.with_prefixlen} (Id {record['Id'] or '-'}, "
          f"VLAN {record['VLAN'] or '-'}, Location {record['Location'] or '-'}) "
          f"has no Group Description or Display Name.")
    try:
        return " ".join(input("  Enter a locality name (blank to skip): ").split())
    except EOFError:
        return ""


def find_cross_locality_overlaps(entries):
    """entries: list of (network, locality_key). Returns a dict
    locality_key -> set of warning strings, for networks that are the same as,
    or overlap, a network in a different locality."""
    warnings = {}
    by_version = {}
    for network, key in entries:
        by_version.setdefault(network.version, []).append(
            (int(network.network_address), int(network.broadcast_address),
             network, key))
    for items in by_version.values():
        items.sort(key=lambda item: (item[0], -item[1]))
        active = []  # items whose range may still overlap later ones
        for start, end, network, key in items:
            active = [a for a in active if a[1] >= start]
            for _, _, other_net, other_key in active:
                if other_key == key:
                    continue
                if other_net == network:
                    text = "same CIDR"
                else:
                    text = "overlaps"
                warnings.setdefault(key, set()).add(
                    f"{network.with_prefixlen} {text} {other_net.with_prefixlen} "
                    f"in locality '{other_key[1]}'")
                warnings.setdefault(other_key, set()).add(
                    f"{other_net.with_prefixlen} {text} {network.with_prefixlen} "
                    f"in locality '{key[1]}'")
            active.append((start, end, network, key))
    return warnings


def is_kept(row_type, subnet_types):
    """subnet_types is None when the export has no Type column: keep every
    row. Otherwise keep rows whose Type is one of subnet_types."""
    return subnet_types is None or row_type.casefold() in subnet_types


def build_localities(records, interactive, default_type, subnet_types):
    localities = OrderedDict()   # key -> dict
    issues = []
    type_counts = {}

    for record in records:
        row_type = record["Type"] if subnet_types is not None else "(no Type column)"
        type_counts[row_type or "(blank)"] = type_counts.get(row_type or "(blank)", 0) + 1
        if not is_kept(record["Type"], subnet_types):
            continue

        network, problem = parse_network(record)
        if network is None:
            issues.append([source_label(record), record["Address"],
                           record["CIDR"], row_type, f"skipped: {problem}"])
            continue
        if problem:
            issues.append([source_label(record), record["Address"],
                           record["CIDR"], row_type, f"warning: {problem}"])

        name = record["Group Description"] or record["Display Name"]
        if not name:
            name = ask_for_name(record, network, interactive)
            if not name:
                issues.append([source_label(record), record["Address"],
                               record["CIDR"], row_type,
                               "skipped: no Group Description or Display Name, "
                               "and no name was entered"])
                continue

        key = (name.casefold(), name)
        existing = next((k for k in localities if k[0] == key[0]), None)
        if existing:
            key = existing
        else:
            localities[key] = {"name": name, "networks": [], "items": [],
                               "ids": [], "warnings": []}
        locality = localities[key]

        if network in locality["networks"]:
            locality["warnings"].append(
                f"{network.with_prefixlen} listed more than once (Id "
                f"{record['Id'] or '-'}); kept once")
        else:
            locality["networks"].append(network)
        locality["items"].append((network, record))
        locality["ids"].append(record["Id"] or f"row{record['_row']}")

    # Overlaps inside a locality (for example a /16 and a /24 in it).
    for locality in localities.values():
        nets = locality["networks"]
        for i, a in enumerate(nets):
            for b in nets[i + 1:]:
                if a.version == b.version and a.overlaps(b):
                    locality["warnings"].append(
                        f"{a.with_prefixlen} overlaps {b.with_prefixlen} "
                        f"inside this locality")

    # Same or overlapping CIDRs in different localities.
    entries = [(net, key) for key, loc in localities.items()
               for net in loc["networks"]]
    for key, texts in find_cross_locality_overlaps(entries).items():
        localities[key]["warnings"].extend(sorted(texts))

    rows = []
    for locality in localities.values():
        description, cut = build_description(locality["name"], locality["items"])
        if cut:
            locality["warnings"].append(cut)
        nets = sorted(locality["networks"],
                      key=lambda n: (n.version, int(n.network_address), n.prefixlen))
        rows.append({
            "name": locality["name"],
            "locality_type": default_type,
            "networks": ", ".join(n.with_prefixlen for n in nets),
            "cidr_count": len(nets),
            "merged": "Yes" if len(nets) > 1 else "No",
            "notes": description,
            "warnings": " | ".join(locality["warnings"]),
            "source_ids": ", ".join(locality["ids"]),
        })
    rows.sort(key=lambda r: r["name"].casefold())
    return rows, issues, type_counts


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert an IPAM export into an ExtraHop "
                    "network-locality import CSV.")
    parser.add_argument("input", help="IPAM export (.csv or .xlsx)")
    parser.add_argument("--column", action="append", default=[],
                        metavar="FIELD=HEADER",
                        help="use HEADER from the export for FIELD, where FIELD "
                             "is one of: " + ", ".join(EXPECTED_HEADERS) +
                             ". Repeat for each column that is named differently.")
    parser.add_argument("--subnet-type", action="append", metavar="VALUE",
                        help="Type value that marks a subnet row (default: "
                             "Subnet). Repeat to keep several values. Ignored "
                             "if the export has no Type column.")
    parser.add_argument("-o", "--output", default="network_localities.csv",
                        help="output CSV (default: network_localities.csv)")
    parser.add_argument("--sheet", help="worksheet name for .xlsx input "
                                        "(default: first sheet)")
    parser.add_argument("--type", dest="default_type", default="Internal",
                        choices=["Internal", "External"],
                        help="locality_type written for every locality "
                             "(default: Internal). Edit the column per row "
                             "afterwards if some should differ.")
    parser.add_argument("--non-interactive", action="store_true",
                        help="do not prompt for missing names; skip those rows "
                             "and list them in the issues file")
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        sys.exit(f"ERROR: input file not found: {args.input}")

    interactive = not args.non_interactive and sys.stdin.isatty()
    if not args.non_interactive and not sys.stdin.isatty():
        print("Note: no terminal attached, so rows with no name will be "
              "skipped instead of prompted for.")

    column_map = {}
    fields = {f.casefold(): f for f in EXPECTED_HEADERS}
    for item in args.column:
        field, sep, header = item.partition("=")
        field = fields.get(field.strip().casefold())
        if not sep or not field or not header.strip():
            sys.exit(f"ERROR: --column '{item}' should be FIELD=HEADER, where "
                     f"FIELD is one of: {', '.join(EXPECTED_HEADERS)}")
        column_map[field] = header.strip()

    records, found = load_records(args.input, args.sheet, column_map)
    if "Type" in found:
        subnet_types = {v.strip().casefold() for v in (args.subnet_type or ["Subnet"])}
    else:
        subnet_types = None
        print("Note: no Type column, so every row is treated as a subnet.")
    rows, issues, type_counts = build_localities(
        records, interactive, args.default_type, subnet_types)

    with open(args.output, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=OUTPUT_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)

    issues_path = os.path.splitext(args.output)[0] + "_issues.csv"
    with open(issues_path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(ISSUE_COLUMNS)
        writer.writerows(issues)

    subnet_rows = sum(v for k, v in type_counts.items()
                      if subnet_types is None or k.casefold() in subnet_types)
    merged = [r for r in rows if r["merged"] == "Yes"]
    warned = [r for r in rows if r["warnings"]]
    skipped = [i for i in issues if i[4].startswith("skipped")]

    print()
    print(f"Rows read:            {len(records)}")
    for row_type, count in sorted(type_counts.items()):
        marker = ("kept" if subnet_types is None or row_type.casefold() in subnet_types
                  else "ignored")
        print(f"  {row_type:<20}{count:>6}  ({marker})")
    print(f"Subnet rows skipped:  {len(skipped)}  (see {issues_path})")
    print(f"Network localities:   {len(rows)}  from {subnet_rows - len(skipped)} subnets")
    print(f"  merged (2+ CIDRs):  {len(merged)}")
    print(f"  with warnings:      {len(warned)}")
    if merged:
        print()
        print("Merged localities (review these before importing):")
        for r in merged[:40]:
            print(f"  {r['name']}  [{r['cidr_count']} CIDRs]: {r['networks']}")
        if len(merged) > 40:
            print(f"  ... and {len(merged) - 40} more. Filter the merged column "
                  f"for 'Yes' in {args.output} to see them all.")
    print()
    print(f"Wrote {args.output}")
    print(f"Wrote {issues_path}")
    print("Review the file (names, merges, locality_type, warnings) before "
          "running extrahop_import.py.")


if __name__ == "__main__":
    main()
