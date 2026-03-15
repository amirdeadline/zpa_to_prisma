#!/usr/bin/env python3
"""Replace user-group IDs with names in applications/rules tabs."""

from __future__ import annotations

import argparse
import logging
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook

TAB_VALUE_SEPARATOR = " || "
ERROR_HEADERS = [
    "tab",
    "object_key",
    "object_name",
    "row_index",
    "error_type",
    "error_message",
    "context",
]
STATS_HEADERS = ["metric", "count", "notes"]


def setup_logger(log_name: str) -> logging.Logger:
    script_dir = Path(__file__).resolve().parent
    root_dir = script_dir.parent
    logs_dir = root_dir / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d %H-%M")
    log_path = logs_dir / f"{stamp}-{log_name}.log"

    logger = logging.getLogger(log_name)
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    logger.propagate = False
    logger.addHandler(logging.FileHandler(log_path, encoding="utf-8"))
    logger.addHandler(logging.StreamHandler())
    logger.info("log_file=%s", log_path)
    return logger


def log_progress(logger: logging.Logger, label: str, current: int, total: int) -> None:
    if total <= 0:
        return
    step = max(1, total // 20)  # ~5% increments
    if current == 1 or current == total or current % step == 0:
        pct = int((current * 100) / total)
        logger.info("%s: %d/%d (%d%%)", label, current, total, pct)


def join_sorted(values: Iterable[Any]) -> Optional[str]:
    uniq = {str(v).strip() for v in values if v is not None and str(v).strip()}
    if not uniq:
        return None
    return TAB_VALUE_SEPARATOR.join(sorted(uniq, key=lambda x: x.lower()))


def header_map(ws) -> Dict[str, int]:
    return {
        str(ws.cell(row=1, column=c).value).strip(): c
        for c in range(1, ws.max_column + 1)
        if ws.cell(row=1, column=c).value is not None
    }


def split_group_values(v: Any) -> list[str]:
    s = str(v or "").strip()
    if not s:
        return []
    return [p.strip() for p in re.split(r"\|\|", s) if p.strip()]


def ensure_errors_sheet(wb):
    if "Errors" in wb.sheetnames:
        ws = wb["Errors"]
        # If sheet exists but is empty, seed headers.
        if ws.max_row == 1 and all(ws.cell(row=1, column=c).value is None for c in range(1, 8)):
            ws.append(ERROR_HEADERS)
        return ws
    ws = wb.create_sheet("Errors")
    ws.append(ERROR_HEADERS)
    return ws


def ensure_sheet(wb, name: str, headers):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.append(list(headers))
    return ws


def to_int_safe(v: Any) -> Optional[int]:
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def count_nonempty_key_rows(ws, key_header: str) -> int:
    h = header_map(ws)
    key_col = h.get(key_header)
    if not key_col:
        return 0
    count = 0
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row=row, column=key_col).value or "").strip():
            count += 1
    return count


def count_nonweb_wildcards(ws_wildcards) -> int:
    h = header_map(ws_wildcards)
    key_col = h.get("wildcard")
    type_col = h.get("app_type")
    if not key_col or not type_col:
        return 0
    count = 0
    for row in range(2, ws_wildcards.max_row + 1):
        key = str(ws_wildcards.cell(row=row, column=key_col).value or "").strip()
        if not key:
            continue
        app_type = str(ws_wildcards.cell(row=row, column=type_col).value or "").strip().lower()
        if app_type in {"nonweb", "both"}:
            count += 1
    return count


def count_migrate_no(ws, key_header: str) -> int:
    h = header_map(ws)
    key_col = h.get(key_header)
    migrate_col = h.get("migrate")
    if not key_col or not migrate_col:
        return 0
    count = 0
    for row in range(2, ws.max_row + 1):
        key = str(ws.cell(row=row, column=key_col).value or "").strip()
        if not key:
            continue
        verdict = str(ws.cell(row=row, column=migrate_col).value or "").strip().lower()
        if verdict == "no":
            count += 1
    return count


def rebuild_stats_sheet(wb) -> None:
    existing: Dict[str, int] = {}
    if "stats" in wb.sheetnames:
        old = wb["stats"]
        for row in old.iter_rows(min_row=2, values_only=True):
            if not row or row[0] is None:
                continue
            metric = str(row[0]).strip()
            val = to_int_safe(row[1] if len(row) > 1 else None)
            if metric and val is not None:
                existing[metric] = val

    ws_apps = wb["applications"] if "applications" in wb.sheetnames else None
    ws_rules = wb["rules"] if "rules" in wb.sheetnames else None
    ws_fqdn = wb["FQDNs"] if "FQDNs" in wb.sheetnames else None
    ws_ips = wb["IPs"] if "IPs" in wb.sheetnames else None
    ws_wc = wb["wildcards"] if "wildcards" in wb.sheetnames else None
    ws_usergroups = wb["UserGroups"] if "UserGroups" in wb.sheetnames else None
    ws_connectors = wb["connectors"] if "connectors" in wb.sheetnames else None
    ws_errors = wb["Errors"] if "Errors" in wb.sheetnames else None
    ws_optimized = wb["optimized"] if "optimized" in wb.sheetnames else None
    apps_count = count_nonempty_key_rows(ws_apps, "name") if ws_apps else 0
    rules_count = count_nonempty_key_rows(ws_rules, "name") if ws_rules else 0
    fqdns_count = count_nonempty_key_rows(ws_fqdn, "FQDN") if ws_fqdn else 0
    ips_count = count_nonempty_key_rows(ws_ips, "addr") if ws_ips else 0
    wildcards_count = count_nonempty_key_rows(ws_wc, "wildcard") if ws_wc else 0
    fqdns_removed = count_migrate_no(ws_fqdn, "FQDN") if ws_fqdn else 0
    ips_removed = count_migrate_no(ws_ips, "addr") if ws_ips else 0
    wildcards_removed = count_migrate_no(ws_wc, "wildcard") if ws_wc else 0
    rules_removed = count_migrate_no(ws_rules, "name") if ws_rules else 0
    apps_removed = count_migrate_no(ws_apps, "name") if ws_apps else 0
    connectors_count = (
        count_nonempty_key_rows(ws_connectors, "name")
        if ws_connectors
        else existing.get("connectors", 0)
    )
    connector_groups_count = existing.get("connector groups", 0)

    stats_rows = [
        ["apps", apps_count, "application rows (original count)"],
        ["rules", rules_count, "rule rows (original count)"],
        ["fqdns", fqdns_count, "FQDN objects (original count)"],
        ["ips", ips_count, "IP objects (original count)"],
        ["wildcards", wildcards_count, "wildcard objects (original count)"],
        [
            "nonweb_wildcards",
            count_nonweb_wildcards(ws_wc) if ws_wc else 0,
            "wildcards where app_type is nonweb/both",
        ],
        [
            "usergroups",
            count_nonempty_key_rows(ws_usergroups, "Id") if ws_usergroups else 0,
            "user groups",
        ],
        ["connectors", connectors_count, "connector count from config export"],
        ["connector groups", connector_groups_count, "connector group count from config export"],
        ["errors", (ws_errors.max_row - 1) if ws_errors and ws_errors.max_row > 1 else 0, "error rows"],
        [
            "optimized_rows",
            (ws_optimized.max_row - 1) if ws_optimized and ws_optimized.max_row > 1 else 0,
            "entries in optimized tab",
        ],
        [
            "fqdns_removed",
            fqdns_removed,
            "FQDN rows with migrate=no",
        ],
        ["ips_removed", ips_removed, "IP rows with migrate=no"],
        [
            "wildcards_removed",
            wildcards_removed,
            "wildcard rows with migrate=no",
        ],
        ["rules_removed", rules_removed, "rule rows with migrate=no"],
        ["apps_removed", apps_removed, "application rows with migrate=no"],
        ["fqdns_final", max(fqdns_count - fqdns_removed, 0), "FQDN objects after optimization"],
        ["ips_final", max(ips_count - ips_removed, 0), "IP objects after optimization"],
        [
            "wildcards_final",
            max(wildcards_count - wildcards_removed, 0),
            "wildcard objects after optimization",
        ],
        ["rules_final", max(rules_count - rules_removed, 0), "rules after optimization"],
        ["apps_final", max(apps_count - apps_removed, 0), "applications after optimization"],
    ]
    ws_stats = ensure_sheet(wb, "stats", STATS_HEADERS)
    for row in stats_rows:
        ws_stats.append(row)


def convert_user_groups_sheet(
    ws,
    ug_col: int,
    id_to_name: Dict[str, str],
    tab_name: str,
    logger: logging.Logger,
) -> tuple[int, int, List[Tuple[str, int, str]]]:
    updated = 0
    unknown = 0
    unknown_details: List[Tuple[str, int, str]] = []
    total = max(0, ws.max_row - 1)
    for idx, row in enumerate(range(2, ws.max_row + 1), start=1):
        log_progress(logger, f"update {tab_name} user groups", idx, total)
        raw = ws.cell(row=row, column=ug_col).value
        text = str(raw or "").strip()
        if not text or text == "ALL_USERS":
            continue
        ids = split_group_values(text)
        if not ids:
            continue
        names = []
        for gid in ids:
            mapped = id_to_name.get(gid)
            if mapped is None:
                unknown += 1
                unknown_details.append((tab_name, row, gid))
            else:
                names.append(mapped)
        ws.cell(row=row, column=ug_col).value = join_sorted(names)
        updated += 1
    return updated, unknown, unknown_details


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Replace user-group IDs with names using UserGroups Id->Name mapping."
    )
    parser.add_argument("-I", "--input", required=True, help="Workbook path to update in-place.")
    args = parser.parse_args()

    logger = setup_logger("zpa_user_groups")
    input_path = Path(args.input).resolve()
    if not input_path.exists():
        raise FileNotFoundError(input_path)

    wb = None
    try:
        wb = load_workbook(input_path)
        for tab in ("applications", "rules", "UserGroups"):
            if tab not in wb.sheetnames:
                raise ValueError(f"tab {tab} does not exists")

        ws_apps = wb["applications"]
        ws_rules = wb["rules"]
        ws_scim = wb["UserGroups"]
        ws_errors = ensure_errors_sheet(wb)

        app_h = header_map(ws_apps)
        rule_h = header_map(ws_rules)
        scim_h = header_map(ws_scim)

        app_ug_col = app_h.get("user groups")
        rule_ug_col = rule_h.get("user groups")
        scim_id_col = scim_h.get("Id")
        scim_name_col = scim_h.get("Name")
        if not app_ug_col or not rule_ug_col:
            raise ValueError("column user groups does not exists")
        if not scim_id_col or not scim_name_col:
            raise ValueError("column Id or Name does not exists in UserGroups")

        id_to_name: Dict[str, str] = {}
        total_scim = max(0, ws_scim.max_row - 1)
        for idx, row in enumerate(range(2, ws_scim.max_row + 1), start=1):
            log_progress(logger, "build user-group map", idx, total_scim)
            gid = str(ws_scim.cell(row=row, column=scim_id_col).value or "").strip()
            gname = str(ws_scim.cell(row=row, column=scim_name_col).value or "").strip()
            if gid and gname:
                id_to_name[gid] = gname

        apps_updated, apps_unknown, apps_unknown_rows = convert_user_groups_sheet(
            ws_apps, app_ug_col, id_to_name, "applications", logger
        )
        rules_updated, rules_unknown, rules_unknown_rows = convert_user_groups_sheet(
            ws_rules, rule_ug_col, id_to_name, "rules", logger
        )
        total_unknown = apps_unknown + rules_unknown
        unknown_rows = apps_unknown_rows + rules_unknown_rows
        total_err = len(unknown_rows)
        for idx, (tab_name, row_idx, gid) in enumerate(unknown_rows, start=1):
            log_progress(logger, "write missing-group errors", idx, total_err)
            ws_errors.append(
                [
                    tab_name,
                    gid,
                    None,
                    row_idx,
                    "MissingUserGroupMapping",
                    f"No name mapping for user group id '{gid}'",
                    "zpa_user_groups replace ids with names",
                ]
            )
        rebuild_stats_sheet(wb)
        wb.save(input_path)
    finally:
        if wb is not None:
            wb.close()
    logger.info(
        "updated_rows=applications:%d rules:%d unknown_ids:%d",
        apps_updated,
        rules_updated,
        total_unknown,
    )
    print(
        f"updated_rows=applications:{apps_updated} rules:{rules_updated} unknown_ids:{total_unknown}"
    )
    print(f"updated_workbook={input_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
