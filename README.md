# IPAM export to ExtraHop network localities

Two Python scripts that load the subnets from an IPAM export into ExtraHop RevealX Enterprise or RevealX 360. The export can come from any IPAM or network-documentation tool that can save its subnets as a spreadsheet or CSV. Each subnet ends up in a **network locality**, and each locality gets a **dynamic device group** with the same name. A device group that stays empty points to a subnet ExtraHop doesn't see, which may be one that was never added to the SPAN.

| Script | What it does |
|---|---|
| `ipam_cleanup.py` | Reads the IPAM export and writes `network_localities.csv` for you to review. Makes no API calls. |
| `extrahop_import.py` | Reads the reviewed CSV and creates the network localities and device groups through the REST API. Also undoes a run. |

## Requirements

- Python 3.8 or later.
- The `requests` package for `extrahop_import.py` (`pip install requests`).
- The `openpyxl` package, but only if you give `ipam_cleanup.py` an `.xlsx` file (`pip install openpyxl`). To avoid it, save the export from Excel as **CSV UTF-8 (Comma delimited)**.
- Network localities are a system setting, so the credentials need full write privileges:
  - **RevealX Enterprise:** an API key for the console, from a user with full write privileges. If sensors are connected to the console, transfer management of the sensors to the console so the localities are synchronized to them. Otherwise localities must be configured on each sensor and console separately.
  - **RevealX 360:** REST API credentials (an ID and a secret) with full write or System and Access Administration privileges. Create them under **System Settings > All Administration > API Access**. The REST API must be enabled on that page. The API endpoint is listed there as well. Localities are synchronized to all connected sensors.

## Step 1: Clean up the export

```
python3 ipam_cleanup.py "IPAM export.xlsx"
```

Options:

- `-o FILE` names the output (default `network_localities.csv`).
- `--sheet NAME` picks a worksheet (default: the first one).
- `--type External` writes External instead of Internal for every row.
- `--non-interactive` skips unnamed subnets instead of asking for a name.
- `--column FIELD=HEADER` and `--subnet-type VALUE` handle exports with other column names (see below).

### Columns

The script works with these fields: `Id, Address, CIDR, Type, Display Name, ParentId, Group Description, VLAN, Location`. Only `Address` is required. Any other field missing from the export is treated as blank.

| Field | Used for |
|---|---|
| `Address` | Network address, or the whole network such as `10.1.2.0/24` |
| `CIDR` | Prefix length, when `Address` holds only the address |
| `Type` | Which rows are subnets. If there is no Type column, every row is treated as a subnet |
| `Group Description` | Locality name (first choice) |
| `Display Name` | Locality name when Group Description is blank |
| `VLAN`, `Location` | Added to the description |
| `Id` | Shown in `source_ids` to find the row during review |

The headers are matched by name, in any order and any case. If the export names a column differently, map it with `--column`, once for each column. For example, for an export with the columns `Network, Comment, VLAN ID, Site`:

```
python3 ipam_cleanup.py export.csv --column "Address=Network" --column "Group Description=Comment" --column "VLAN=VLAN ID" --column "Location=Site"
```

If the Type column marks subnets with a value other than `Subnet`, give that value with `--subnet-type`. Repeat it for several values, for example `--subnet-type Network --subnet-type "IPv4 Network"`.

### What the script does

1. If there is a Type column, it keeps only subnet rows. Other rows, such as `Group` and `Supernet`, are counted and ignored.
2. It builds each network from **Address** and **CIDR**, not from the Display Name text. If the address has host bits set (for example `10.60.0.5/24`), it uses the network address (`10.60.0.0/24`) and lists a warning in the issues file.
3. It names the locality from **Group Description**. If that is blank, it uses **Display Name**. If both are blank, it asks you for a name. Leave the answer blank to skip the subnet.
4. Subnets that end up with the same name are **merged** into one locality with several CIDR blocks. The match ignores case and extra spaces.

### Output: `network_localities.csv`

One row per network locality. Open it in Excel and review it before Step 2.

| Column | Meaning | Edit it? |
|---|---|---|
| `name` | Locality name (the prefix is added in Step 2) | Yes |
| `locality_type` | `Internal` or `External`. Internal by default | Yes |
| `networks` | CIDR blocks, separated by commas | Yes |
| `cidr_count` | Number of CIDR blocks | No (informational) |
| `merged` | `Yes` if more than one subnet was merged | No (informational) |
| `notes` | Short description, built as described below. Becomes the description of the locality and of its device group | Optional |
| `warnings` | Duplicate CIDRs, CIDRs that are the same as or overlap one in another locality, and descriptions that were cut to fit | No (informational) |
| `source_ids` | Values from the export's Id column, or `row<N>` (the spreadsheet row) when Id is blank, to find the rows during review | No (informational) |

The `notes` column starts with the locality's name, without the prefix added in Step 2. After the name it gives only details that aren't shown elsewhere. It leaves out:

- Group Description, when the locality is named from it.
- Display Name, when it matches the name or the Group Description (ignoring case, `_` and `-`), or only repeats the subnet (for example `10.20.30.x` or `10.20.30.0/24`).
- Empty fields.
- CIDR blocks, which the locality already shows. For a merged locality, a CIDR appears only to label details that belong to that one subnet.

For a merged locality, a VLAN or Location shared by all its subnets is given once, after the name.

Descriptions are at most 255 characters, because the ExtraHop UI won't save a network locality with a longer one. If a merged locality's details don't fit, the script keeps as many whole subnet entries as fit, ends with `+N more subnets`, and adds a warning. `extrahop_import.py` also cuts any `notes` cell over 255 characters, for example one edited by hand.

Examples:

| Locality | `notes` |
|---|---|
| Network management (four subnets, no other details) | `Network management` |
| VLAN0120_GUEST_WIFI | `VLAN0120_GUEST_WIFI; VLAN: 120; Location: Building A` |
| V200_LAB_SERVERS | `V200_LAB_SERVERS; VLAN: 200` |
| Cloud workloads | `Cloud workloads; Display Name: Production VPC - 10.50.0.0 /16` |
| A merged locality whose subnets have different VLANs | `Lab; Location: HQ \| 10.1.1.0/24: VLAN: 11 \| 10.1.2.0/24: Display Name: Printers; VLAN: 12` |

## Step 2: Dry run

```
python3 extrahop_import.py network_localities.csv --dry-run
```

The script prompts for:

1. **Platform**: RevealX Enterprise or RevealX 360. Give `--platform enterprise` or `--platform 360` to skip the question.
2. **Where to connect**:
   - RevealX Enterprise: the console's hostname or URL, for example `extrahop.example.com`.
   - RevealX 360: the API endpoint from the API Access page, for example `https://example.api.cloud.extrahop.com/oauth2/token`. You can paste it as shown; `/oauth2/token` is removed.
3. **Credentials**. Secrets are hidden as you type. To avoid the prompts, set environment variables for the session. Don't put credentials on the command line, where they are saved in shell history.
   - RevealX Enterprise: the API key, or `EXTRAHOP_API_KEY`.
   - RevealX 360: the API credential ID and secret, or `EXTRAHOP_API_ID` and `EXTRAHOP_API_SECRET`.
4. **Prefix**, added to the front of every locality and device group name, for example `IPAM - `. Include the separator you want. Leave it blank for no prefix.

It then checks the connection:

- **RevealX Enterprise:** it calls `GET /api/v1/extrahop` and prints the console's hostname and firmware version.
- **RevealX 360:** it gets an access token and reads the network localities. RevealX 360 tokens last 10 minutes, and the script gets a new one before the old one expires.

It reads the existing network localities and device groups and reports what it would do with each row. Nothing is changed.

### Certificates

The script verifies the TLS certificate by default. If a console uses a self-signed certificate, you have three choices:

- Answer `y` at the prompt that appears when verification fails.
- Run with `--ca-bundle console-cert.pem` to trust that certificate. This is preferred.
- Run with `--insecure` to skip verification for the run.

## Step 3: Import

```
python3 extrahop_import.py network_localities.csv
```

You get the same prompts, then a confirmation before anything is created. For each row the script:

1. Creates a network locality named `<prefix><name>` with the row's CIDR blocks, Internal or External, and the `notes` text as its description. If `notes` is blank, no description is set.
2. Creates a dynamic device group with the same name and the same description. Its filter is `network_locality_id = <the new locality's ID>`. The REST API filters device groups by locality ID, not by locality name, so the group follows the locality even if the locality is renamed later.

Each run writes two files:

- `import_log_<date-time>.json`: what was created, and on which system, used for rollback.
- `import_log_<date-time>_results.csv`: the result and notes for every row.

Credentials are not written to either file.

Other options: `--platform`, `--host`, `--prefix` (use `--prefix ""` for none), `--log FILE`, and `--yes` to skip the confirmation.

### How existing objects are handled

| Situation | What the script does |
|---|---|
| A locality with the same name and the same CIDR blocks exists | Skips it, and uses the existing locality for the device group |
| A locality with the same name but different CIDR blocks exists | Creates the new one as `<name> (2)`, or `(3)` and so on, and notes the new name |
| A CIDR block is already in a locality with the other classification (Internal vs External) | Leaves that CIDR block out and notes it. ExtraHop does not allow the same address in an Internal and an External locality. If every CIDR block in the row is left out, the row is skipped |
| A CIDR block is the same as, or overlaps, one in a locality with the same classification | Creates it and notes the overlap. ExtraHop allows the same address in several localities of the same classification |
| A device group with the same name exists and already matches this locality | Skips it |
| A device group with the same name exists but is a different group | Doesn't create the group, and notes it. Rename one of them and rerun |

Because of these rules you can rerun the import after a failure or an edit. Rows already done are skipped.

## Undo a run

```
python3 extrahop_import.py --rollback import_log_<date-time>.json --dry-run
python3 extrahop_import.py --rollback import_log_<date-time>.json
```

Rollback deletes only the device groups and localities listed in that log, device groups first. It skips any object that has been deleted already or whose name has changed since. It connects to the system recorded in the log, using the platform recorded there, and asks for the credentials and for confirmation. The log is saved after each object is created, so rollback still works when a run was interrupted.

## After the import

Open **Assets > Device Groups** and filter on the prefix. A group with no devices means one of three things:

- the subnet isn't reaching the sensor (check that it is in the SPAN or the packet broker's feed),
- the subnet isn't in use, or
- its devices aren't being discovered by IP address.

Check which one it is before you ask the network team to add the subnet to the SPAN.

When the work is finished, rotate or remove the API key or API credentials.

## Examples

Clean up the export once. Its output is used by all the examples below.

```
python3 ipam_cleanup.py "IPAM export.xlsx"
```

### RevealX Enterprise

Dry run:

```
python3 extrahop_import.py network_localities.csv --platform enterprise --host extrahop.example.com --prefix "IPAM - " --dry-run
```

Import (asks for the API key, then for confirmation):

```
python3 extrahop_import.py network_localities.csv --platform enterprise --host extrahop.example.com --prefix "IPAM - "
```

Roll back that import, using the log file name printed at the end of the run:

```
python3 extrahop_import.py --rollback import_log_20270106-101500.json
```

### RevealX 360

Dry run:

```
python3 extrahop_import.py network_localities.csv --platform 360 --host https://example.api.cloud.extrahop.com/oauth2/token --prefix "IPAM - " --dry-run
```

Import (asks for the API credential ID and secret, then for confirmation):

```
python3 extrahop_import.py network_localities.csv --platform 360 --host https://example.api.cloud.extrahop.com/oauth2/token --prefix "IPAM - "
```

Roll back that import:

```
python3 extrahop_import.py --rollback import_log_20270106-101500.json
```

## Documentation

ExtraHop documentation, version 26.4:

- [ExtraHop REST API Guide](https://docs.extrahop.com/26.4/rest-api-guide/) (last modified 2026-11-06)
- [RevealX 360 REST API Guide](https://docs.extrahop.com/26.4/rx360-rest-api/) (last modified 2026-12-02)
- [Specify a network locality](https://docs.extrahop.com/26.4/network-localities-specify/) (last modified 2026-08-01)
- [Update network localities](https://docs.extrahop.com/26.4/update-network-localities/) (last modified 2026-08-01)
- [Create a device group through the REST API](https://docs.extrahop.com/26.4/rest-create-device-group/) (last modified 2026-10-23)
