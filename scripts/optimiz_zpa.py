#!/usr/bin/env python3
"""Compute migration flags for ZPA workbook tabs."""

from __future__ import annotations

import argparse
import logging
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Iterable, Optional, Set

from openpyxl import load_workbook

OPTIMIZED_HEADERS = ["name", "object_type", "optimized_type", "reason"]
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


def header_map(ws) -> Dict[str, int]:
    mapping: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        key = ws.cell(row=1, column=col).value
        if isinstance(key, str) and key.strip():
            mapping[key.strip()] = col
    return mapping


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


def parse_date_value(v: Any) -> Optional[date]:
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if not s or s.upper() == "NULL":
        return None
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%SZ"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def within_window(v: Any, cutoff: date) -> bool:
    d = parse_date_value(v)
    return bool(d and d >= cutoff)


def split_csv(v: Any) -> Set[str]:
    s = str(v or "").strip()
    if not s:
        return set()
    return {p.strip() for p in re.split(r"\|\||,", s) if p.strip()}


def object_lookup(ws, key_col_name: str) -> Dict[str, Dict[str, str]]:
    h = header_map(ws)
    key_col = h[key_col_name]
    addr_col = h["migrate_as_addr_obj"]
    url_col = h["migrate_as_url_category"]
    lookup: Dict[str, Dict[str, str]] = {}
    for row in range(2, ws.max_row + 1):
        key = str(ws.cell(row=row, column=key_col).value or "").strip()
        if not key:
            continue
        lookup[key] = {
            "addr": str(ws.cell(row=row, column=addr_col).value or "").strip().lower(),
            "url": str(ws.cell(row=row, column=url_col).value or "").strip().lower(),
        }
    return lookup


def update_object_tab(ws, cutoff: date, key_col_name: str, logger: logging.Logger) -> int:
    h = header_map(ws)
    key_col = h[key_col_name]
    web_last_col = h["web_last_hit"]
    last_col = h["last_hit"]
    url_col = h["migrate_as_url_category"]
    addr_col = h["migrate_as_addr_obj"]
    migrate_col = h["migrate"]
    updated = 0
    total = max(0, ws.max_row - 1)
    for idx, row in enumerate(range(2, ws.max_row + 1), start=1):
        log_progress(logger, f"optimize {ws.title}", idx, total)
        if not str(ws.cell(row=row, column=key_col).value or "").strip():
            continue
        url_yes = within_window(ws.cell(row=row, column=web_last_col).value, cutoff)
        addr_yes = within_window(ws.cell(row=row, column=last_col).value, cutoff)
        ws.cell(row=row, column=url_col).value = "yes" if url_yes else "no"
        ws.cell(row=row, column=addr_col).value = "yes" if addr_yes else "no"
        ws.cell(row=row, column=migrate_col).value = "yes" if url_yes or addr_yes else "no"
        updated += 1
    return updated


def build_optimized_rows_for_objects(ws, key_col_name: str, last_n_days: int) -> list[list[str]]:
    h = header_map(ws)
    key_col = h[key_col_name]
    addr_col = h["migrate_as_addr_obj"]
    url_col = h["migrate_as_url_category"]
    rows: list[list[str]] = []
    for row in range(2, ws.max_row + 1):
        name = str(ws.cell(row=row, column=key_col).value or "").strip()
        if not name:
            continue
        addr_v = str(ws.cell(row=row, column=addr_col).value or "").strip().lower()
        url_v = str(ws.cell(row=row, column=url_col).value or "").strip().lower()
        if addr_v == "no":
            rows.append(
                [
                    name,
                    "address object",
                    "removed",
                    f"no hit for last {last_n_days} day in log",
                ]
            )
        if url_v == "no":
            rows.append(
                [
                    name,
                    "url_category",
                    "removed",
                    f"no hit for last {last_n_days} day in log",
                ]
            )
    return rows


def update_app_or_rule_tab(
    ws,
    fqdn_map: Dict[str, Dict[str, str]],
    ip_map: Dict[str, Dict[str, str]],
    wc_map: Dict[str, Dict[str, str]],
    logger: logging.Logger,
) -> int:
    h = header_map(ws)
    fqdn_col = h.get("FQDNs", h.get("domain_names"))
    ip_col = h.get("IPs", h.get("IP_subnet"))
    wc_col = h["wildcard"]
    web_col = h["migrate_as_web"]
    noneweb_col = h["migrate_as_noneweb"]
    noneweb_wc_col = h["migrate_as_noneweb_wildcard"]
    migrate_col = h["migrate"]
    if fqdn_col is None or ip_col is None:
        raise KeyError("Missing FQDNs/domain_names or IPs/IP_subnet column")
    updated = 0
    total = max(0, ws.max_row - 1)
    for idx, row in enumerate(range(2, ws.max_row + 1), start=1):
        log_progress(logger, f"optimize {ws.title}", idx, total)
        fqdn_keys = split_csv(ws.cell(row=row, column=fqdn_col).value)
        ip_keys = split_csv(ws.cell(row=row, column=ip_col).value)
        wc_keys = split_csv(ws.cell(row=row, column=wc_col).value)

        addr_yes_main = any(fqdn_map.get(k, {}).get("addr") == "yes" for k in fqdn_keys) or any(
            ip_map.get(k, {}).get("addr") == "yes" for k in ip_keys
        )
        addr_yes_wc = any(wc_map.get(k, {}).get("addr") == "yes" for k in wc_keys)
        web_yes = (
            any(fqdn_map.get(k, {}).get("url") == "yes" for k in fqdn_keys)
            or any(ip_map.get(k, {}).get("url") == "yes" for k in ip_keys)
            or any(wc_map.get(k, {}).get("url") == "yes" for k in wc_keys)
        )

        ws.cell(row=row, column=web_col).value = "yes" if web_yes else "no"
        ws.cell(row=row, column=noneweb_col).value = "yes" if addr_yes_main else "no"
        ws.cell(row=row, column=noneweb_wc_col).value = "yes" if addr_yes_wc else "no"
        ws.cell(row=row, column=migrate_col).value = (
            "yes" if web_yes or addr_yes_main or addr_yes_wc else "no"
        )
        updated += 1
    return updated


def build_optimized_rows_for_tab(ws, object_type: str, last_n_days: int) -> list[list[str]]:
    h = header_map(ws)
    name_col = h["name"]
    migrate_col = h["migrate"]
    rows: list[list[str]] = []
    for row in range(2, ws.max_row + 1):
        name = str(ws.cell(row=row, column=name_col).value or "").strip()
        if not name:
            continue
        migrate_v = str(ws.cell(row=row, column=migrate_col).value or "").strip().lower()
        if migrate_v == "no":
            rows.append(
                [
                    name,
                    object_type,
                    "removed",
                    f"no hit for last {last_n_days} day in log",
                ]
            )
    return rows


def main() -> int:
    parser = argparse.ArgumentParser(description="Compute migration columns for ZPA workbook.")
    parser.add_argument("-I", "--input", required=True, help="Workbook path to update in-place.")
    parser.add_argument("--last-n-days", type=int, default=180, help="Usage window in days.")
    args = parser.parse_args()

    logger = setup_logger("optimiz_zpa")
    input_path = Path(args.input).resolve()
    if not input_path.exists():
        raise FileNotFoundError(input_path)

    wb = None
    try:
        wb = load_workbook(input_path)
        cutoff = date.today() - timedelta(days=args.last_n_days)

        updated = {}
        updated["FQDNs"] = update_object_tab(wb["FQDNs"], cutoff, "FQDN", logger)
        updated["IPs"] = update_object_tab(wb["IPs"], cutoff, "addr", logger)
        updated["wildcards"] = update_object_tab(wb["wildcards"], cutoff, "wildcard", logger)

        fqdn_map = object_lookup(wb["FQDNs"], "FQDN")
        ip_map = object_lookup(wb["IPs"], "addr")
        wc_map = object_lookup(wb["wildcards"], "wildcard")

        updated["rules"] = update_app_or_rule_tab(wb["rules"], fqdn_map, ip_map, wc_map, logger)
        updated["applications"] = update_app_or_rule_tab(
            wb["applications"], fqdn_map, ip_map, wc_map, logger
        )

        ws_optimized = ensure_sheet(wb, "optimized", OPTIMIZED_HEADERS)
        optimized_rows: list[list[str]] = []
        optimized_rows.extend(build_optimized_rows_for_objects(wb["FQDNs"], "FQDN", args.last_n_days))
        optimized_rows.extend(build_optimized_rows_for_objects(wb["IPs"], "addr", args.last_n_days))
        optimized_rows.extend(
            build_optimized_rows_for_objects(wb["wildcards"], "wildcard", args.last_n_days)
        )
        optimized_rows.extend(build_optimized_rows_for_tab(wb["rules"], "rule", args.last_n_days))
        optimized_rows.extend(
            build_optimized_rows_for_tab(wb["applications"], "app", args.last_n_days)
        )
        total_opt = len(optimized_rows)
        for idx_opt, r in enumerate(optimized_rows, start=1):
            log_progress(logger, "write optimized tab", idx_opt, total_opt)
            ws_optimized.append(r)

        rebuild_stats_sheet(wb)
        wb.save(input_path)
    finally:
        if wb is not None:
            wb.close()
    logger.info("last_n_days=%s cutoff=%s", args.last_n_days, cutoff.isoformat())
    logger.info("updated_rows=%s", ", ".join(f"{k}:{v}" for k, v in updated.items()))
    logger.info("optimized_rows=%d", len(optimized_rows))
    print(f"last_n_days={args.last_n_days}")
    print(", ".join(f"{k}:{v}" for k, v in updated.items()))
    print(f"optimized_rows={len(optimized_rows)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
