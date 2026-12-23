#!/usr/bin/env python3
"""
extrahop_import.py - Create ExtraHop network localities and matching dynamic
device groups from the CSV written by ipam_cleanup.py.

Works with RevealX Enterprise (a console or sensor, authenticated with an API
key) and RevealX 360 (authenticated with REST API credentials: an ID and a
secret, exchanged for a temporary access token).

For each row of the input CSV it:
  1. Creates a network locality named <prefix><name> with the row's CIDR
     blocks, Internal or External from locality_type, and the notes column as
     the description (no description if notes is blank).
  2. Creates a dynamic device group with the same name and description,
     whose filter matches devices in that network locality
     (network_locality_id = the new ID).

Before creating anything it reads the existing network localities and device
groups, so nothing is duplicated:
  * Same name and same CIDR blocks as an existing locality: skipped, and the
    existing locality is used for the device group.
  * Same name but different CIDR blocks: created under the next free name,
    "<name> (2)", "<name> (3)", and so on.
  * A CIDR block that already belongs to a locality with the other
    classification (Internal vs External) is left out, because ExtraHop does
    not allow it. Overlaps with same-classification localities are reported
    as warnings only.
  * A device group whose name is already taken by a different group is
    skipped and reported.

Every run writes a JSON log of what it created. --rollback <log> deletes only
those objects.

Usage:
    python3 extrahop_import.py network_localities.csv --dry-run
    python3 extrahop_import.py network_localities.csv
    python3 extrahop_import.py --rollback import_log_20270106-101500.json

Credentials are read from environment variables if set, otherwise you are
prompted for them (secrets are hidden as you type). They are never written
to the log.
    RevealX Enterprise: EXTRAHOP_API_KEY
    RevealX 360:        EXTRAHOP_API_ID and EXTRAHOP_API_SECRET

Requires Python 3.8+ and the requests package.
"""

import argparse
import csv
import datetime
import getpass
import ipaddress
import json
import os
import re
import sys
import time

try:
    import requests
except ImportError:
    sys.exit("ERROR: this script needs the requests package "
             "(pip install requests).")

TIMEOUT = 60
REQUIRED_COLUMNS = ["name", "networks"]
# The ExtraHop UI won't save a network locality description longer than this.
MAX_DESCRIPTION = 255


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

def ask(prompt, default=None):
    suffix = f" [{default}]" if default else ""
    try:
        value = input(f"{prompt}{suffix}: ").strip()
    except EOFError:
        value = ""
    return value or (default or "")


def ask_yes_no(prompt, default=False):
    hint = "Y/n" if default else "y/N"
    answer = ask(f"{prompt} ({hint})").lower()
    if not answer:
        return default
    return answer in ("y", "yes")


def normalize_base_url(value):
    value = value.strip()
    if not re.match(r"^https?://", value, re.I):
        value = "https://" + value
    value = value.rstrip("/")
    # Accept the RevealX 360 token endpoint as shown on the API Access page.
    value = re.sub(r"/oauth2/token$", "", value, flags=re.I)
    value = re.sub(r"/api/v1$", "", value, flags=re.I)
    return value + "/api/v1"


def parse_networks(values):
    """Return (set of normalized CIDR strings, list of problems)."""
    result, problems = set(), []
    for raw in values:
        text = str(raw).strip()
        if not text:
            continue
        try:
            result.add(ipaddress.ip_network(text, strict=False).with_prefixlen)
        except ValueError:
            problems.append(f"'{text}' is not a valid IP address or CIDR block")
    return result, problems


def parse_external(value):
    text = (value or "").strip().lower()
    if text in ("", "internal", "false", "no", "0", "int"):
        return False
    if text in ("external", "true", "yes", "1", "ext"):
        return True
    raise ValueError(f"locality_type '{value}' is not Internal or External")


def kind(external):
    return "External" if external else "Internal"


def sort_cidrs(cidrs):
    def key(text):
        net = ipaddress.ip_network(text)
        return (net.version, int(net.network_address), net.prefixlen)
    return sorted(cidrs, key=key)


# --------------------------------------------------------------------------
# REST client
# --------------------------------------------------------------------------

class ApiError(Exception):
    pass


PLATFORMS = {"enterprise": "RevealX Enterprise", "360": "RevealX 360"}


class ExtraHopClient:
    """REST client. platform is "enterprise" (API key) or "360" (API ID and
    secret, exchanged for a bearer token that is renewed before it expires)."""

    def __init__(self, base_url, verify, platform, api_key=None,
                 client_id=None, client_secret=None):
        self.base_url = base_url
        self.platform = platform
        self.session = requests.Session()
        self.session.headers.update({
            "Accept": "application/json",
            "Content-Type": "application/json",
        })
        if platform == "enterprise":
            self.session.headers["Authorization"] = f"ExtraHop apikey={api_key}"
        self.client_id = client_id
        self.client_secret = client_secret
        self.token_expires = 0.0
        # verify is passed on every request, because requests ignores
        # session.verify when REQUESTS_CA_BUNDLE is set in the environment.
        self.verify = verify

    def refresh_token(self):
        """RevealX 360: get a new access token. Tokens last 10 minutes."""
        token_url = self.base_url[:-len("/api/v1")] + "/oauth2/token"
        response = requests.post(
            token_url, auth=(self.client_id, self.client_secret),
            data={"grant_type": "client_credentials"},
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            timeout=TIMEOUT, verify=self.verify)
        if response.status_code >= 400:
            raise ApiError(f"token request to {token_url} failed: HTTP "
                           f"{response.status_code} {response.text.strip()[:300]}")
        body = response.json()
        self.session.headers["Authorization"] = f"Bearer {body['access_token']}"
        # Renew a minute early so a long run never sends an expired token.
        self.token_expires = time.time() + int(body.get("expires_in", 600)) - 60

    def request(self, method, path, **kwargs):
        url = self.base_url + path
        renewed = False
        for attempt in range(4):
            if self.platform == "360" and time.time() >= self.token_expires:
                self.refresh_token()
            response = self.session.request(method, url, timeout=TIMEOUT,
                                            verify=self.verify, **kwargs)
            if (response.status_code == 401 and self.platform == "360"
                    and not renewed):
                self.token_expires = 0  # token rejected: get a new one, once
                renewed = True
                continue
            if response.status_code in (429, 502, 503, 504) and attempt < 3:
                time.sleep(2 ** attempt)
                continue
            return response
        return response

    def check(self, response, action):
        if response.status_code >= 400:
            detail = response.text.strip()[:500]
            raise ApiError(f"{action} failed: HTTP {response.status_code} {detail}")
        return response

    @staticmethod
    def id_from_response(response):
        location = response.headers.get("Location", "")
        match = re.search(r"/(\d+)/?$", location)
        if match:
            return int(match.group(1))
        try:
            body = response.json()
            if isinstance(body, dict) and "id" in body:
                return int(body["id"])
        except ValueError:
            pass
        return None

    # Endpoints used by this script
    def get_system(self):
        return self.check(self.request("GET", "/extrahop"), "GET /extrahop").json()

    def list_localities(self):
        return self.check(self.request("GET", "/networklocalities"),
                          "GET /networklocalities").json()

    def list_device_groups(self):
        return self.check(self.request("GET", "/devicegroups",
                                       params={"type": "all"}),
                          "GET /devicegroups").json()

    def create_locality(self, body):
        response = self.check(self.request("POST", "/networklocalities", json=body),
                              f"POST /networklocalities '{body['name']}'")
        new_id = self.id_from_response(response)
        if new_id is None:  # fall back to looking it up by name
            for loc in self.list_localities():
                if loc.get("name") == body["name"]:
                    return loc["id"]
            raise ApiError(f"created locality '{body['name']}' but could not find its ID")
        return new_id

    def create_device_group(self, body):
        response = self.check(self.request("POST", "/devicegroups", json=body),
                              f"POST /devicegroups '{body['name']}'")
        new_id = self.id_from_response(response)
        if new_id is None:
            for group in self.list_device_groups():
                if group.get("name") == body["name"]:
                    return group["id"]
            raise ApiError(f"created device group '{body['name']}' but could not find its ID")
        return new_id

    def get_object(self, kind_path, object_id):
        response = self.request("GET", f"/{kind_path}/{object_id}")
        if response.status_code == 404:
            return None
        return self.check(response, f"GET /{kind_path}/{object_id}").json()

    def delete_object(self, kind_path, object_id):
        response = self.request("DELETE", f"/{kind_path}/{object_id}")
        if response.status_code == 404:
            return False
        self.check(response, f"DELETE /{kind_path}/{object_id}")
        return True


def ask_platform():
    print("Which ExtraHop platform?")
    print("  1) RevealX Enterprise (console or sensor, API key)")
    print("  2) RevealX 360 (REST API credentials: ID and secret)")
    while True:
        answer = ask("Enter 1 or 2").strip().lower()
        if answer in ("1", "enterprise", "e"):
            return "enterprise"
        if answer in ("2", "360"):
            return "360"
        if not answer:
            sys.exit("ERROR: no platform chosen.")


def hidden(prompt):
    try:
        return getpass.getpass(prompt).strip()
    except EOFError:
        return ""


def connect(host_arg, platform, insecure, ca_bundle, interactive):
    """Prompt for anything missing, verify the connection, and return a
    client plus the system details."""
    platform = platform or ask_platform()
    if platform == "360":
        host = host_arg or ask("RevealX 360 API endpoint (from Administration > "
                               "API Access, for example "
                               "https://example.api.cloud.extrahop.com/oauth2/token)")
    else:
        host = host_arg or ask("ExtraHop console hostname or URL "
                               "(for example extrahop.example.com)")
    if not host:
        sys.exit("ERROR: no hostname given.")
    base_url = normalize_base_url(host)

    credentials = {}
    if platform == "360":
        client_id = os.environ.get("EXTRAHOP_API_ID", "")
        client_secret = os.environ.get("EXTRAHOP_API_SECRET", "")
        if client_id and client_secret:
            print("Using the API ID and secret from the EXTRAHOP_API_ID and "
                  "EXTRAHOP_API_SECRET environment variables.")
        else:
            client_id = client_id or ask("API credential ID")
            client_secret = client_secret or hidden("API credential secret (input is hidden): ")
        if not client_id or not client_secret:
            sys.exit("ERROR: the API credential ID and secret are both needed.")
        credentials = {"client_id": client_id, "client_secret": client_secret}
    else:
        api_key = os.environ.get("EXTRAHOP_API_KEY", "")
        if api_key:
            print("Using the API key from the EXTRAHOP_API_KEY environment variable.")
        else:
            api_key = hidden("API key (input is hidden): ")
        if not api_key:
            sys.exit("ERROR: no API key given.")
        credentials = {"api_key": api_key}

    if insecure:
        verify = False
    elif ca_bundle:
        verify = ca_bundle
    else:
        verify = True

    def warn_insecure():
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        print("WARNING: TLS certificate verification is OFF for this run. "
              "Use only on a network you trust.")

    if verify is False:
        warn_insecure()

    client = ExtraHopClient(base_url, verify, platform, **credentials)

    def probe():
        if platform == "360":
            # RevealX 360 has no /extrahop endpoint: getting a token and
            # reading the network localities proves the connection works.
            client.refresh_token()
            count = len(client.list_localities())
            return {"hostname": base_url.split("/")[2], "platform": PLATFORMS[platform],
                    "network_localities": count}
        system = client.get_system()
        system["platform"] = f"{system.get('platform', '')} ({PLATFORMS[platform]})".strip()
        return system

    print(f"Connecting to {base_url} ({PLATFORMS[platform]}) ...")
    try:
        system = probe()
    except requests.exceptions.SSLError as exc:
        print(f"\nThe TLS certificate could not be verified:\n  {exc}\n")
        print("This is expected if the console uses a self-signed certificate.")
        if not interactive or not ask_yes_no(
                "Connect without certificate verification (insecure)?"):
            sys.exit("Stopped. Re-run with --ca-bundle <file> to trust the "
                     "console's certificate, or --insecure to skip verification.")
        client.verify = False
        warn_insecure()
        try:
            system = probe()
        except (requests.exceptions.RequestException, ApiError) as exc2:
            sys.exit(f"ERROR: connection failed: {exc2}")
    except requests.exceptions.ConnectionError as exc:
        sys.exit(f"ERROR: could not reach {base_url}: {exc}")
    except requests.exceptions.Timeout:
        sys.exit(f"ERROR: timed out connecting to {base_url}")
    except ApiError as exc:
        text = str(exc)
        if "token request" in text:
            sys.exit("ERROR: RevealX 360 did not issue an access token. Check the "
                     f"API endpoint, ID and secret.\n  {text}")
        if "HTTP 401" in text or "HTTP 403" in text:
            sys.exit("ERROR: the credentials were rejected (HTTP 401/403). Check "
                     "them, and that they have full write (or System and Access "
                     "Administration) privileges.")
        if "HTTP 404" in text:
            sys.exit(f"ERROR: {base_url} did not answer the API request (HTTP 404). "
                     f"Check the hostname.")
        sys.exit(f"ERROR: {text}")

    print("Connection successful.")
    for field in ("hostname", "display_host", "platform", "version", "network_localities"):
        if system.get(field) not in (None, ""):
            print(f"  {field:<19}{system[field]}")
    return client, system


# --------------------------------------------------------------------------
# Import
# --------------------------------------------------------------------------

def read_input(path):
    with open(path, newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        columns = [c.strip().lower() for c in (reader.fieldnames or [])]
        missing = [c for c in REQUIRED_COLUMNS if c not in columns]
        if missing:
            sys.exit(f"ERROR: {path} is missing column(s): {', '.join(missing)}")
        rows = []
        for line, row in enumerate(reader, start=2):
            row = {(k or "").strip().lower(): (v or "").strip() for k, v in row.items()}
            if not any(row.values()):
                continue
            row["_line"] = line
            rows.append(row)
    return rows


def existing_locality_index(localities):
    index = []
    for loc in localities:
        nets = loc.get("networks") or []
        if not nets and loc.get("network"):
            nets = [loc["network"]]
        parsed, _ = parse_networks(nets)
        index.append({
            "id": loc.get("id"),
            "name": loc.get("name") or "",
            "external": bool(loc.get("external")),
            "networks": parsed,
            "nets": [ipaddress.ip_network(c) for c in parsed],
        })
        index[-1]["ranges"] = [(n.version, int(n.network_address),
                                int(n.broadcast_address), n) for n in index[-1]["nets"]]
    return index


class Log:
    """JSON log of what a run created (used by --rollback), plus a CSV of
    the result for every input row.

    The JSON file is rewritten atomically after each object is created, so
    it stays readable even if the run is interrupted."""

    RESULT_COLUMNS = ["line", "name", "type", "networks", "locality",
                      "device_group", "error", "notes"]

    def __init__(self, path, base_url, system, dry_run, input_file, prefix):
        self.path = path
        self.results_path = os.path.splitext(path)[0] + "_results.csv"
        self.data = {
            "tool": "extrahop_import.py",
            "started": datetime.datetime.now().isoformat(timespec="seconds"),
            "base_url": base_url,
            "platform": None,
            "system": {k: system.get(k) for k in ("hostname", "platform", "version")},
            "dry_run": dry_run,
            "input_file": os.path.abspath(input_file),
            "prefix": prefix,
            "results_file": os.path.abspath(self.results_path),
            "created_localities": [],
            "created_device_groups": [],
        }
        self.save()
        self._results = open(self.results_path, "w", newline="", encoding="utf-8-sig")
        self._writer = csv.DictWriter(self._results, fieldnames=self.RESULT_COLUMNS)
        self._writer.writeheader()

    def save(self):
        temp = self.path + ".tmp"
        with open(temp, "w", encoding="utf-8") as handle:
            json.dump(self.data, handle, indent=2)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temp, self.path)

    def add_created(self, section, item):
        self.data[section].append(item)
        self.save()

    def add_result(self, result):
        row = {k: result.get(k, "") for k in self.RESULT_COLUMNS}
        row["networks"] = ", ".join(result.get("networks", []))
        row["notes"] = " | ".join(result.get("notes", []))
        self._writer.writerow(row)
        self._results.flush()

    def close(self, counts):
        self.data["finished"] = datetime.datetime.now().isoformat(timespec="seconds")
        self.data["counts"] = counts
        self.save()
        self._results.close()


def plan_locality(name, networks, external, existing):
    """Decide what to do with one locality.

    Returns (action, final_name, existing_id), where action is "create" or
    "reuse"."""
    taken = {loc["name"].casefold(): loc for loc in existing}
    counter = 1
    candidate = name
    while True:
        match = taken.get(candidate.casefold())
        if match is None:
            return "create", candidate, None
        if match["networks"] == networks and match["external"] == external:
            return "reuse", match["name"], match["id"]
        counter += 1
        candidate = f"{name} ({counter})"


def run_import(client, system, args):
    rows = read_input(args.input)
    if not rows:
        sys.exit("ERROR: the input file has no rows.")

    prefix = args.prefix
    if prefix is None:
        print()
        print("A prefix is added to the front of every locality and device "
              "group name, so they are easy to find and filter.")
        print("Include any separator you want, for example 'IPAM - '. "
              "Leave blank for no prefix.")
        try:
            prefix = input("Prefix: ")
        except EOFError:
            prefix = ""
    prefix = prefix.lstrip()

    print("\nReading existing network localities and device groups ...")
    localities = existing_locality_index(client.list_localities())
    groups = client.list_device_groups()
    group_by_name = {g.get("name", "").casefold(): g for g in groups}
    print(f"  {len(localities)} network localities, {len(groups)} device groups")

    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    log_path = args.log or (f"import_log_{stamp}{'_dryrun' if args.dry_run else ''}.json")
    log = Log(log_path, client.base_url, system, args.dry_run, args.input, prefix)
    log.data["platform"] = client.platform
    log.save()

    mode = "DRY RUN - nothing will be changed" if args.dry_run else "LIVE"
    print(f"\n{mode}. {len(rows)} localities in {args.input}.")
    if not args.dry_run and not args.yes:
        if not ask_yes_no(f"Create these on {client.base_url}?"):
            sys.exit("Stopped. Nothing was changed.")

    counts = {"loc_created": 0, "loc_reused": 0, "loc_renamed": 0,
              "loc_skipped": 0, "dg_created": 0, "dg_exists": 0,
              "dg_conflict": 0, "errors": 0, "cidrs_dropped": 0}

    for row in rows:
        base_name = " ".join(row.get("name", "").split())
        result = {"line": row["_line"], "input_name": base_name,
                  "name": f"{prefix}{base_name}"}
        notes = []
        try:
            if not base_name:
                raise ValueError("name is blank")
            external = parse_external(row.get("locality_type", ""))
            description = " ".join(row.get("notes", "").split())
            if len(description) > MAX_DESCRIPTION:
                notes.append(f"notes cut from {len(description)} to "
                             f"{MAX_DESCRIPTION} characters for the description")
                description = description[:MAX_DESCRIPTION - 3].rstrip() + "..."
            networks, problems = parse_networks(row.get("networks", "").split(","))
            if problems:
                notes.extend(problems)
            if not networks:
                raise ValueError("no valid CIDR blocks")

            # A CIDR already in a locality with the other classification
            # (Internal vs External) is not allowed, so leave it out.
            keep = set()
            for cidr in networks:
                clash = next((loc for loc in localities
                              if loc["external"] != external and cidr in loc["networks"]),
                             None)
                if clash:
                    notes.append(f"left out {cidr}: already in {kind(clash['external'])} "
                                 f"locality '{clash['name']}' (id {clash['id']})")
                    counts["cidrs_dropped"] += 1
                    continue
                keep.add(cidr)
            if not keep:
                raise ValueError("every CIDR block conflicts with an existing locality")

            full_name = f"{prefix}{base_name}"
            action, final_name, locality_id = plan_locality(
                full_name, keep, external, localities)
            result.update({"name": final_name, "type": kind(external),
                           "networks": sort_cidrs(keep)})

            # Report the same or overlapping CIDRs in other localities.
            for cidr in sort_cidrs(keep):
                net = ipaddress.ip_network(cidr)
                version, start = net.version, int(net.network_address)
                end = int(net.broadcast_address)
                for loc in localities:
                    if action == "reuse" and loc["id"] == locality_id:
                        continue
                    for o_version, o_start, o_end, other_net in loc["ranges"]:
                        if o_version == version and o_start <= end and start <= o_end:
                            relation = ("same CIDR as" if other_net == net
                                        else "overlaps")
                            notes.append(f"{cidr} {relation} {other_net.with_prefixlen} "
                                         f"in {kind(loc['external'])} locality "
                                         f"'{loc['name']}'")

            if action == "reuse":
                counts["loc_reused"] += 1
                result["locality"] = f"exists (id {locality_id}), skipped"
            else:
                if final_name != full_name:
                    counts["loc_renamed"] += 1
                    notes.append(f"'{full_name}' already exists with different "
                                 f"CIDR blocks; using '{final_name}'")
                body = {
                    "name": final_name,
                    "external": external,
                    "networks": sort_cidrs(keep),
                }
                if description:
                    body["description"] = description
                if args.dry_run:
                    locality_id = None
                    result["locality"] = "would create"
                else:
                    locality_id = client.create_locality(body)
                    log.add_created("created_localities", {"id": locality_id, "name": final_name})
                    result["locality"] = f"created (id {locality_id})"
                counts["loc_created"] += 1
                # Track it so later rows see it.
                localities.append({"id": locality_id, "name": final_name,
                                   "external": external, "networks": set(keep),
                                   "nets": [ipaddress.ip_network(c) for c in keep]})
                nets = localities[-1]["nets"]
                localities[-1]["ranges"] = [(n.version, int(n.network_address),
                                             int(n.broadcast_address), n) for n in nets]

            # Dynamic device group with the same name.
            group = group_by_name.get(final_name.casefold())
            if group:
                gfilter = group.get("filter") or {}
                same = (group.get("dynamic") and gfilter.get("field") == "network_locality_id"
                        and str(gfilter.get("operand")) == str(locality_id))
                if same:
                    counts["dg_exists"] += 1
                    result["device_group"] = f"exists (id {group.get('id')}), skipped"
                else:
                    counts["dg_conflict"] += 1
                    result["device_group"] = (f"NOT created: a different device group "
                                              f"named '{group.get('name')}' exists "
                                              f"(id {group.get('id')})")
            else:
                group_body = {
                    "name": final_name,
                    "dynamic": True,
                    "filter": {"field": "network_locality_id",
                               "operand": locality_id, "operator": "="},
                }
                if description:
                    group_body["description"] = description
                if args.dry_run:
                    result["device_group"] = "would create"
                else:
                    group_id = client.create_device_group(group_body)
                    log.add_created("created_device_groups", {"id": group_id, "name": final_name,
                                                      "locality_id": locality_id})
                    result["device_group"] = f"created (id {group_id})"
                    group_body["id"] = group_id
                counts["dg_created"] += 1
                group_by_name[final_name.casefold()] = group_body

        except (ValueError, ApiError, requests.exceptions.RequestException) as exc:
            counts["errors"] += 1
            if isinstance(exc, ValueError):
                counts["loc_skipped"] += 1
            result["error"] = str(exc)

        result["notes"] = notes
        log.add_result(result)
        status = result.get("error") or (f"locality {result.get('locality')}; "
                                         f"device group {result.get('device_group')}")
        print(f"  [{row['_line']}] {result.get('name', base_name)}: {status}")
        for note in notes:
            print(f"        - {note}")

    log.close(counts)

    verb = "Would create" if args.dry_run else "Created"
    print("\nSummary")
    print(f"  {verb} network localities: {counts['loc_created']} "
          f"({counts['loc_renamed']} under a new name)")
    print(f"  Localities that already existed (skipped): {counts['loc_reused']}")
    print(f"  {verb} device groups:      {counts['dg_created']}")
    print(f"  Device groups that already existed:   {counts['dg_exists']}")
    print(f"  Device groups not created (name taken): {counts['dg_conflict']}")
    print(f"  CIDR blocks left out (classification clash): {counts['cidrs_dropped']}")
    print(f"  Rows with errors: {counts['errors']}")
    print(f"\nLog written to {log_path}")
    print(f"Per-row results written to {log.results_path}")
    if not args.dry_run and (counts["loc_created"] or counts["dg_created"]):
        print(f"To undo this run: python3 {os.path.basename(sys.argv[0])} "
              f"--rollback {log_path}")


# --------------------------------------------------------------------------
# Rollback
# --------------------------------------------------------------------------

def run_rollback(client, args):
    with open(args.rollback, encoding="utf-8") as handle:
        data = json.load(handle)
    if data.get("dry_run"):
        sys.exit("ERROR: that log is from a dry run; it created nothing.")
    if data.get("base_url") and data["base_url"] != client.base_url:
        print(f"WARNING: the log was written for {data['base_url']}, "
              f"but you are connected to {client.base_url}.")
        if not ask_yes_no("Continue anyway?"):
            sys.exit("Stopped. Nothing was changed.")

    groups = data.get("created_device_groups", [])
    localities = data.get("created_localities", [])
    print(f"\nThe log lists {len(groups)} device groups and "
          f"{len(localities)} network localities created by that run.")
    if not groups and not localities:
        return
    if args.dry_run:
        print("DRY RUN - nothing will be deleted.")
    elif not args.yes and not ask_yes_no(
            "Delete them? This cannot be undone"):
        sys.exit("Stopped. Nothing was changed.")

    def remove(kind_path, items, label):
        for item in items:
            current = client.get_object(kind_path, item["id"])
            if current is None:
                print(f"  {label} {item['id']} '{item['name']}': already gone")
                continue
            if current.get("name") != item["name"]:
                print(f"  {label} {item['id']}: name is now '{current.get('name')}', "
                      f"not '{item['name']}'; left alone")
                continue
            if args.dry_run:
                print(f"  {label} {item['id']} '{item['name']}': would delete")
                continue
            client.delete_object(kind_path, item["id"])
            print(f"  {label} {item['id']} '{item['name']}': deleted")

    # Device groups first, because they refer to the localities.
    remove("devicegroups", groups, "device group")
    remove("networklocalities", localities, "network locality")
    print("Rollback finished.")


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Create ExtraHop network localities and matching dynamic "
                    "device groups from the ipam_cleanup.py output.")
    parser.add_argument("input", nargs="?",
                        help="CSV written by ipam_cleanup.py")
    parser.add_argument("--platform", choices=["enterprise", "360"],
                        help="enterprise (RevealX Enterprise, API key) or 360 "
                             "(RevealX 360, API ID and secret). Prompted if omitted")
    parser.add_argument("--host", help="console hostname or URL; for RevealX 360 the "
                                       "API endpoint (prompted if omitted)")
    parser.add_argument("--prefix", help="name prefix (prompted if omitted; "
                                         "use --prefix '' for none)")
    parser.add_argument("--dry-run", action="store_true",
                        help="show what would be created or deleted; change nothing")
    parser.add_argument("--insecure", action="store_true",
                        help="skip TLS certificate verification (self-signed "
                             "certificates)")
    parser.add_argument("--ca-bundle", help="PEM file to trust for the console's "
                                            "certificate, instead of --insecure")
    parser.add_argument("--log", help="log file name (default: "
                                      "import_log_<timestamp>.json)")
    parser.add_argument("--rollback", metavar="LOG",
                        help="delete the objects listed in a log from an earlier run")
    parser.add_argument("--yes", action="store_true",
                        help="do not ask for confirmation before changing anything")
    args = parser.parse_args()

    if args.rollback:
        if not os.path.isfile(args.rollback):
            sys.exit(f"ERROR: log file not found: {args.rollback}")
    elif not args.input:
        parser.error("give the input CSV, or --rollback LOG")
    elif not os.path.isfile(args.input):
        sys.exit(f"ERROR: input file not found: {args.input}")

    interactive = sys.stdin.isatty()
    host, platform = args.host, args.platform
    if args.rollback:
        with open(args.rollback, encoding="utf-8") as handle:
            logged = json.load(handle)
        if not host and logged.get("base_url"):
            host = logged["base_url"]
            print(f"Using the console from the log: {host}")
        if not platform and logged.get("platform") in PLATFORMS:
            platform = logged["platform"]

    client, system = connect(host, platform, args.insecure, args.ca_bundle, interactive)
    try:
        if args.rollback:
            run_rollback(client, args)
        else:
            run_import(client, system, args)
    except ApiError as exc:
        sys.exit(f"ERROR: {exc}")
    except KeyboardInterrupt:
        sys.exit("\nInterrupted. Anything created so far is in the log, "
                 "so --rollback can still remove it.")


if __name__ == "__main__":
    main()
