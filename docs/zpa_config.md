## `zpa_config.py` — Build baseline ZPA workbook

This document describes the implemented behavior of `scripts/zpa_config.py`.

## Purpose

`zpa_config.py` parses ZPA export JSON files and creates the baseline Excel workbook used by the rest of the pipeline.

It creates object, app, rule, user-group, connector, error, and stats tabs.

## CLI

- `-I` / `--input` (required): folder containing ZPA JSON export files
- `-O` / `--output` (optional): output workbook path

If `-O` is omitted, output is created in `outputs/` as:
- `zpa_config-YYYYMMDD-HHMMSS.xlsx`

If save fails because the file is locked, an alternate file is written:
- `zpa_config (update-pending YYYYMMDD-HHMMSS).xlsx`

## Input files used

Required:
- `object-application-segments.json`
- `access-policy.json`

Optional (used if present):
- `object-segment-groups.json`
- `object-posture.json`
- `object-scimgroup.json`
- `object-app-connectors.json`
- `object-app-connector-groups.json`
- `object-servers.json` (fallback count source)
- `object-server-groups.json` (fallback count source)

## Normalization and formatting

- Multi-value separator in workbook cells: ` || `
- `creationTime` / `modifiedTime` output format: `YYYY-MM-DD` (from epoch sec/ms or parseable timestamp strings)
- Application name normalization:
  - trim
  - remove leading `az ` (case-insensitive)
  - only if the resulting value starts with `APM-<digits>`, normalize to `APM<digits>`

## Domain/object classification

For each `domainNames` entry in `object-application-segments.json`:

- Contains `*` -> `wildcard`
- Matches IP range (`A-B`) -> `ip`
- Parseable as IP or CIDR -> `ip`
- Otherwise -> `fqdn` (lowercased)

These values are the only source for object inventory in:
- `FQDNs`
- `wildcards`
- `IPs`

## Output tabs

`zpa_config.py` creates/recreates these tabs:

- `applications`
- `rules`
- `FQDNs`
- `wildcards`
- `IPs`
- `UserGroups`
- `connectors`
- `Errors`
- `stats`

## Key schema updates implemented

- In `applications` and `rules`:
  - `FQDNs` (not `domain_names`)
  - `IPs` (not `IP_subnet`)
  - `user groups` stores IDs at this stage
- Added `description` in both `applications` and `rules`
- Added `disabled` in `rules`
- Added `connectors` tab with connector inventory

## Notes about user-group names

`zpa_config.py` intentionally keeps user-group IDs in app/rule rows.

ID -> name replacement happens later in:
- `scripts/zpa_user_groups.py`

## Logging

Writes runtime log file to `logs/`:
- `yyyy-mm-dd hh-mm-zpa_config.log`

