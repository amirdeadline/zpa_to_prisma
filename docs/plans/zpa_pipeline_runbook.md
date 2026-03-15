# ZPA Pipeline Runbook

## Folder convention

- `docs/`: all reference documents.
- `docs/plans/`: planning/runbook documents.
- `scripts/`: executable pipeline scripts.
- `outputs/`: generated script outputs (default output location).
- `logs/`: script runtime logs.

## Log file naming

All scripts write logs to `logs/` with this format:

`yyyy-mm-dd hh-mm-{log_name}.log`

Examples:

- `2026-03-15 11-06-zpa_config.log`
- `2026-03-15 11-07-parse_zpa_logs.log`
- `2026-03-15 11-08-optimiz_zpa.log`

## Setup

Install dependencies from workspace root:

```powershell
python -m pip install -r requirements.txt
```

## Script 1: Build base workbook

Creates the base ZPA workbook from JSON exports.

```powershell
python scripts/zpa_config.py -I "C:\path\to\zpa-json-folder"
```

Optional explicit output:

```powershell
python scripts/zpa_config.py -I "C:\path\to\zpa-json-folder" -O "outputs\custom_name.xlsx"
```

If `-O` is omitted, workbook is created in `outputs/`.

## Script 2: Apply traffic logs

Updates object tabs in-place (`FQDNs`, `wildcards`, `IPs`) using traffic workbook data.

```powershell
python scripts/parse_zpa_logs.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx" -L "C:\path\to\Zscaler_Traffic.xlsx"
```

## Script 2.5: Replace user-group IDs with names

Converts `applications.user groups` and `rules.user groups` from IDs to names using `UserGroups` (`Id` -> `Name`) mapping.

```powershell
python scripts/zpa_user_groups.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx"
```

Unknown IDs are:
- removed from the app/rule cell
- appended to `Errors`

## Script 3: Compute migration flags + optimized report

Updates object/app/rule migration fields in-place and creates `optimized` report tab.

```powershell
python scripts/optimiz_zpa.py -I "outputs\zpa_config-YYYYMMDD-HHMMSS.xlsx" --last-n-days 180
```

## Recommended execution order

1. `zpa_config.py`
2. `zpa_user_groups.py`
3. `parse_zpa_logs.py`
4. `optimiz_zpa.py`

## Expected artifacts

- Workbook outputs: `outputs/`
- Runtime logs: `logs/`
- Workbook tabs include: `applications`, `rules`, `FQDNs`, `wildcards`, `IPs`, `UserGroups`, `connectors`, `Errors`, `optimized` (after step 4), and `stats`.
