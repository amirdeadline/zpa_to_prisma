# ZPA Migration Pipeline Documentation

This document is the full operational and schema reference for the workbook pipeline in this workspace.

It is written so a human engineer or an AI agent can execute and maintain the workflow without additional context.

## 1) Scope and Goal

The pipeline converts ZPA JSON exports plus ZPA traffic logs into a single Excel workbook that supports:

- inventory of apps/rules/objects/connectors
- hit visibility from traffic logs
- migration verdicts based on a configurable date window
- optimization report (`optimized` tab)
- overall counts and rollout tracking (`stats` tab)

## 2) Repository Conventions

- `docs/`: documentation
- `docs/plans/`: planning/runbook documents
- `scripts/`: all pipeline scripts
- `outputs/`: generated workbooks and script outputs
- `logs/`: runtime logs for scripts

### Log naming standard

All scripts write logs to `logs/` using:

`yyyy-mm-dd hh-mm-{log_name}.log`

Examples:
- `2026-03-15 12-42-zpa_config.log`
- `2026-03-15 12-45-optimiz_zpa.log`

## 3) Scripts and Execution Order

Run in this order:

1. `scripts/zpa_config.py`
2. `scripts/zpa_user_groups.py`
3. `scripts/parse_zpa_logs.py`
4. `scripts/optimiz_zpa.py`

## 4) Dependencies

Install from workspace root:

```powershell
python -m pip install -r requirements.txt
```

Required external package:
- `openpyxl`

## 5) Input Data

### 5.1 Config JSON input folder (for `zpa_config.py`)

Required:
- `object-application-segments.json`
- `access-policy.json`

Optional/used when present:
- `object-segment-groups.json`
- `object-posture.json`
- `object-scimgroup.json` (stream parsed)
- `object-app-connectors.json`
- `object-app-connector-groups.json`
- `object-servers.json` (fallback counts)
- `object-server-groups.json` (fallback counts)

### 5.2 Traffic workbook (for `parse_zpa_logs.py`)

Required sheets:
- `AppDomainsTCPPortsTraffic`
- `AppDomainsUDPPortsTraffic`

Expected columns by index (0-based):
- domain: `3`
- port from: `4`
- port to: `5`
- hits: `6`
- last hit: `7`

## 6) Commands

### 6.1 Build baseline workbook

```powershell
python scripts/zpa_config.py -I "C:\path\to\zpa_config_results"
```

Optional explicit output:

```powershell
python scripts/zpa_config.py -I "C:\path\to\zpa_config_results" -O "outputs\my_zpa_config.xlsx"
```

### 6.2 Convert user-group IDs to names

```powershell
python scripts/zpa_user_groups.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx"
```

### 6.3 Apply traffic stats

```powershell
python scripts/parse_zpa_logs.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx" -L "C:\path\to\Zscaler_Traffic.xlsx"
```

### 6.4 Compute migration + optimized report

```powershell
python scripts/optimiz_zpa.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx" --last-n-days 360
```

## 7) Global Data Standards

### 7.1 Multi-value separator

Workbook multi-value fields use:

- ` || `

### 7.2 Date/timestamp formats

- Config `creationTime`/`modifiedTime` values are normalized to `YYYY-MM-DD`.
- Log-derived last-hit fields are written as `YYYY-MM-DD`.

### 7.3 Migration verdict values

- Lowercase string flags: `yes` / `no`

## 8) Output Workbook Tabs and Schemas

## `applications`

Columns (in order):

1. `name`
2. `description`
3. `creationTime`
4. `modifiedTime`
5. `type`
6. `# fqdns`
7. `#IPs`
8. `# wildcards`
9. `FQDNs`
10. `IPs`
11. `wildcard`
12. `tcp_ports`
13. `udp_ports`
14. `user groups`
15. `Posture`
16. `rule`
17. `tags`
18. `web_last_hit`
19. `web_hit_count`
20. `last_hit`
21. `hit_count`
22. `migrate`
23. `migrate_as_web`
24. `migrate_as_noneweb`
25. `migrate_as_noneweb_wildcard`

Notes:
- `zpa_config.py` writes user-group IDs.
- `zpa_user_groups.py` replaces IDs with names.
- Unknown user-group IDs are removed from cells and logged in `Errors`.

## `rules`

Columns:

1. `ruleOrder`
2. `name`
3. `description`
4. `disabled`
5. `priority`
6. `creationTime`
7. `action`
8. `applications`
9. `user groups`
10. `postures`
11. `type`
12. `FQDNs`
13. `IPs`
14. `wildcard`
15. `# fqdns`
16. `#IPs`
17. `# wildcards`
18. `tcp_ports`
19. `udp_ports`
20. `web_last_hit`
21. `web_hit_count`
22. `last_hit`
23. `hit_count`
24. `migrate`
25. `migrate_as_web`
26. `migrate_as_noneweb`
27. `migrate_as_noneweb_wildcard`

`disabled` is copied from access policy JSON (`disabled`, typically `0`/`1` string).

## `FQDNs`

1. `FQDN`
2. `creationTime`
3. `applications`
4. `rules`
5. `app_type`
6. `ports`
7. `web_last_hit`
8. `web_hit_count`
9. `last_hit`
10. `hit_count`
11. `migrate`
12. `migrate_as_addr_obj`
13. `migrate_as_url_category`

## `wildcards`

1. `wildcard`
2. `creationTime`
3. `applications`
4. `rules`
5. `app_type`
6. `ports`
7. `web_last_hit`
8. `web_hit_count`
9. `last_hit`
10. `hit_count`
11. `migrate`
12. `migrate_as_addr_obj`
13. `migrate_as_url_category`

## `IPs`

1. `addr`
2. `creationTime`
3. `applications`
4. `rules`
5. `app_type`
6. `ports`
7. `web_last_hit`
8. `web_hit_count`
9. `last_hit`
10. `hit_count`
11. `migrate`
12. `migrate_as_addr_obj`
13. `migrate_as_url_category`

## `UserGroups`

1. `Id`
2. `CreationTime`
3. `ModifiedTime`
4. `Name`
5. `IdpId`
6. `IdpGroupId`
7. `InternalId`
8. `Group defined in rules`

## `connectors`

1. `name`
2. `modifiedTime`
3. `creationTime`
4. `enabled`
5. `connectorType`
6. `platformDetail`
7. `appConnectorGroupName`

Source: `object-app-connectors.json`.

## `Errors`

1. `tab`
2. `object_key`
3. `object_name`
4. `row_index`
5. `error_type`
6. `error_message`
7. `context`

Includes write faults and missing user-group mapping records.

## `optimized`

Created by `optimiz_zpa.py`.

1. `name`
2. `object_type`
3. `optimized_type`
4. `reason`

Current `optimized_type` values:
- `removed` (aggregate logic can be added later)

## `stats`

1. `metric`
2. `count`
3. `notes`

Metrics currently written:
- `apps`
- `rules`
- `fqdns`
- `ips`
- `wildcards`
- `nonweb_wildcards`
- `usergroups`
- `connectors`
- `connector groups`
- `errors`
- `optimized_rows`
- `fqdns_removed`
- `ips_removed`
- `wildcards_removed`
- `rules_removed`
- `apps_removed`
- `fqdns_final`
- `ips_final`
- `wildcards_final`
- `rules_final`
- `apps_final`

Interpretation:
- `*_removed` = rows with migration verdict `no`
- `*_final` = original count minus removed count

## 9) Script Responsibilities

### `zpa_config.py`

- Builds baseline workbook and inventory tabs.
- Creates `stats`.
- Does not convert user-group IDs to names.

### `zpa_user_groups.py`

- Replaces IDs with names in app/rule `user groups`.
- Logs missing mappings to `Errors`.
- Removes unmapped IDs from app/rule lists.
- Refreshes `stats`.

### `parse_zpa_logs.py`

- Updates only hit/last-hit/port fields in object tabs.
- Does not set migration verdict columns.
- Refreshes `stats`.

### `optimiz_zpa.py`

- Computes migration verdicts.
- Creates `optimized`.
- Refreshes `stats`.

## 10) Troubleshooting

- `PermissionError` on workbook path: close workbook in Excel and rerun.
- Missing sheet/column errors: verify workbook schema was generated by `zpa_config.py`.
- Large `object-scimgroup.json`: handled by streaming parser in `zpa_config.py`.

## 11) Recommended Handover Checklist

Before handing to a human or AI operator:

- Confirm all scripts exist in `scripts/`.
- Confirm `requirements.txt` is installed.
- Confirm pipeline order is followed.
- Confirm `stats` and `optimized` tabs exist after final step.
- Confirm log files were generated in `logs/`.
