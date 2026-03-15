## `parse_zpa_logs.py` — How it works (ZPA traffic logs → update config workbook)

This document explains the implemented script:
- `scripts/parse_zpa_logs.py`

### Purpose

`parse_zpa_logs.py` reads a **Zscaler traffic export workbook** (logs) and updates a **ZPA config workbook** (the output produced by `zpa_config.py`) by filling “last hit” and “hit count” information on destination-object tabs.

It updates the config workbook **in-place**.

### What it updates

This script updates only these object tabs in-place:

- `FQDNs`
- `wildcards`
- `IPs`

It does **not** write migration verdicts (`migrate*`). That logic is handled only by `scripts/optimiz_zpa.py`.

### CLI arguments

- `-I` / `--input` (required): path to the **config workbook** to update (XLSX). Updated in-place.
- `-L` / `--logs` (required): path to the **logs workbook** (XLSX).

Example:

```bash
python parse_zpa_logs.py ^
  -I "c:\path\to\zpa_config.xlsx" ^
  -L "c:\path\to\zpa_logs.xlsx"
```

### Logs workbook requirements

The logs workbook must contain these sheet names (exact):

- `AppDomainsTCPPortsTraffic`
- `AppDomainsUDPPortsTraffic`


The script reads rows with `values_only=True` and uses fixed column indexes (0-based) for key fields:

- `DomainName` is read from column index `3` (4th column)
- `Port From` from index `4`
- `Port To` from index `5`
- `Hits` from index `6`
- `LastHit` from index `7`

If any required row fields are missing/NULL/unparseable, that log row is skipped.
### WEB vs non-web logic

The script defines:

- `WEB_PORTS = {80, 443, 8080, 8443, 6443, 8000, 8008, 8081, 8888, 9443}`

For **TCP** rows:
- If the TCP port range intersects any `WEB_PORTS`, the traffic is counted as **web**.
- Otherwise it is counted as **non-web**.

For **UDP** rows:
- All UDP traffic is treated as **non-web**.

The helper `range_intersects_web(p_from, p_to)` checks intersection by scanning `WEB_PORTS_SORTED`.

### Parsing helpers (important behaviors)

#### `parse_last_hit(v) -> date | None`

Normalizes log “last hit” values to a `date`:
- Accepts Excel `datetime` / `date` objects from `openpyxl`
- Accepts strings:
  - `YYYY-MM-DD`
  - `YYYY-MM-DD HH:MM:SS`
  - `YYYY-MM-DDTHH:MM:SSZ`
- Treats empty and `NULL` as no value

#### `to_int(v) -> int | None`

Converts values to int via `int(float(s))`. `NULL` and non-numeric are ignored.

#### `port_label(proto, from, to)`

Outputs a normalized label:
- `tcp:443`
- `tcp:3207-3209`
- `udp:53`

These are stored in the object tab port column (`ports` or `log_ports`) joined with ` || `.

### Domain traffic aggregation (`build_domain_traffic`)

Builds a dict keyed by **domain string** (exact string as in logs) with:

- `web_last` (date)
- `web_hits` (int)
- `nonweb_last` (date)
- `nonweb_hits` (int)
- `ports` (set of `tcp:*` / `udp:*` strings)

For each domain:
- Tracks **max** (latest) web last-hit date and non-web last-hit date
- Sums hit counters separately for web and non-web

### Config workbook update logic (`update_tab`)

For each of the tabs `FQDNs`, `wildcards`, `IPs`, the script:

For each row (starting row 2):
- Reads the key from the key column
- Looks up traffic for that key

If no traffic exists for that key:
- Clears managed cells:
  - `ports`/`log_ports`
  - `web_last_hit`/`last_web_hit`
  - optional `web_hit_count`
  - `last_hit`
  - `hit_count`

If traffic exists:
- `ports`/`log_ports` = sorted, ` || ` joined port labels
- `web_last_hit`/`last_web_hit` = web last-hit formatted as `YYYY-MM-DD`
- `web_hit_count` is updated only if the column exists
- `last_hit` = non-web last-hit formatted as `YYYY-MM-DD`
- `hit_count` = non-web hit count

### Schema compatibility notes (important)

The script supports object tab aliases:
- `ports` or `log_ports`
- `web_last_hit` or `last_web_hit`

Migration columns are intentionally untouched.

### Stats refresh

After updates, this script refreshes the `stats` tab so counts stay synchronized for downstream steps.

### Output

The script saves the config workbook back to the same `-I/--input` path and prints:
- number of domains with hits
- updated workbook path

