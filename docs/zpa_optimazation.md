## `optimiz_zpa.py` — Optimization + migration decision stage (spec / prompt)

This document describes the implemented behavior of `scripts/optimiz_zpa.py`.

### Purpose

`optimiz_zpa.py` reads the enriched workbook produced by:

1) `zpa_config.py` (creates base tabs + placeholders)
2) `parse_zpa_logs.py` (fills last-hit data)

Then it computes:
- **Object-level migration decisions** for `FQDNs`, `IPs`, `wildcards`
- **Rule-level and App-level migration decisions** for `rules` and `applications`

The key concept:
- “Web usage” (URL-category style migration) is driven by **web_last_hit**
- “Non-web usage” (address-object style migration) is driven by **last_hit**

### CLI arguments

- `-I` / `--input` (required): workbook path to update in-place
- `--last-n-days` (optional): integer number of days, default `180`

Example:

```bash
python optimiz_zpa.py -I "c:\\path\\to\\zpa_config.xlsx" --last-n-days 180
```

### Date window logic

Let:
- `today = current date` (local is acceptable, but be consistent)
- `cutoff_date = today - last_n_days`

For any “last hit” date column:
- If blank/NULL/unparseable → treat as “not used”
- If date < cutoff_date → treat as “not used”
- Else → “used within window”

### Object tabs: `FQDNs`, `IPs`, `wildcards`

Each of these tabs must contain these columns (exact names assumed):
- `web_last_hit`
- `last_hit`
- `migrate_as_url_category`
- `migrate_as_addr_obj`
- `migrate`

Rules:

1) Set `migrate_as_url_category`:
   - `yes` if `web_last_hit` is within window
   - else `no`

2) Set `migrate_as_addr_obj`:
   - `yes` if `last_hit` is within window
   - else `no`

3) Set `migrate`:
   - `yes` if either `migrate_as_url_category == yes` OR `migrate_as_addr_obj == yes`
   - else `no`

### Rule/App tabs: `rules` and `applications`

These tabs **do not** use `migrate_as_addr_obj` / `migrate_as_url_category` directly because an app/rule can reference many objects with different behaviors.

Instead, they use three migration flags:
- `migrate_as_web`
- `migrate_as_noneweb`
- `migrate_as_noneweb_wildcard`

And a final:
- `migrate`

#### Inputs required to compute rule/app verdicts

For each `applications` row, this script reads referenced objects from:
- FQDN list (`FQDNs`, fallback `domain_names`)
- IP list (`IPs`, fallback `IP_subnet`)
- wildcard list (`wildcard`)

For each `rules` row, this script reads:
- `FQDNs`/`domain_names`
- `IPs`/`IP_subnet`
- `wildcard`

For lookups, build dictionaries from object tabs:
- `FQDNs` by key `FQDN`
- `IPs` by key `addr`
- `wildcards` by key `wildcard`

Each lookup row must provide:
- `migrate_as_addr_obj`
- `migrate_as_url_category`

#### App/Rule migration derivation rules (exact)

For a given app or rule:

- If **any referenced FQDN or IP** object has `migrate_as_addr_obj == yes`:
  - set `migrate_as_noneweb = yes`
  - else `no`

- If **any referenced wildcard** object has `migrate_as_addr_obj == yes`:
  - set `migrate_as_noneweb_wildcard = yes`
  - else `no`

- If **any referenced FQDN or IP or wildcard** object has `migrate_as_url_category == yes`:
  - set `migrate_as_web = yes`
  - else `no`

- Finally:
  - `migrate = yes` if any of `migrate_as_web`, `migrate_as_noneweb`, `migrate_as_noneweb_wildcard` is `yes`
  - else `migrate = no`

### Output behavior

- Update workbook **in-place**
- Do not change header order
- Use lowercase `yes` / `no` strings consistently
- Print a short summary:
  - last_n_days used
  - number of rows updated per tab

### Additional implemented outputs

This script also creates/recreates an `optimized` tab with columns:
- `name`
- `object_type`
- `optimized_type`
- `reason`

Current logic writes `optimized_type = removed` for items with migration verdict `no`.

This script also refreshes `stats`, including:
- removed counters (`*_removed`)
- final counters (`*_final`)
- `optimized_rows`

