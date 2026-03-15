#!/usr/bin/env python3
"""Apply traffic-log hit metrics to ZPA object tabs."""

from __future__ import annotations

import argparse
import logging
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Optional

from openpyxl import load_workbook

WEB_PORTS = {80, 443, 8080, 8443, 6443, 8000, 8008, 8081, 8888, 9443}
WEB_PORTS_SORTED = sorted(WEB_PORTS)
TAB_VALUE_SEPARATOR = " || "
STATS_HEADERS = ["metric", "count", "notes"]

LOG_SHEETS = ("AppDomainsTCPPortsTraffic", "AppDomainsUDPPortsTraffic")
KEY_COL = 3
PORT_FROM_COL = 4
PORT_TO_COL = 5
HITS_COL = 6
LAST_HIT_COL = 7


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


def to_int(v: Any) -> Optional[int]:
    if v in (None, ""):
        return None
    s = str(v).strip()
    if not s or s.upper() == "NULL":
        return None
    try:
        return int(float(s))
    except ValueError:
        return None


def parse_last_hit(v: Any) -> Optional[date]:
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


def range_intersects_web(p_from: int, p_to: int) -> bool:
    if p_from > p_to:
        p_from, p_to = p_to, p_from
    for port in WEB_PORTS_SORTED:
        if port < p_from:
            continue
        if port > p_to:
            break
        return True
    return False


def port_label(proto: str, p_from: int, p_to: int) -> str:
    if p_from == p_to:
        return f"{proto}:{p_from}"
    return f"{proto}:{p_from}-{p_to}"


def required_col_index(header_map: Dict[str, int], name: str) -> int:
    if name not in header_map:
        raise ValueError(f"column {name} does not exists")
    return header_map[name]


def normalize_domain_key(v: Any) -> Optional[str]:
    s = str(v or "").strip()
    if not s or s.upper() == "NULL":
        return None
    return s


def ingest_rows(ws, proto: str, traffic: Dict[str, Dict[str, Any]], logger: logging.Logger) -> None:
    total = max(0, ws.max_row - 1)
    for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
        log_progress(logger, f"read {ws.title} ({proto})", idx, total)
        if len(row) <= LAST_HIT_COL:
            continue
        domain = normalize_domain_key(row[KEY_COL])
        p_from = to_int(row[PORT_FROM_COL])
        p_to = to_int(row[PORT_TO_COL])
        hits = to_int(row[HITS_COL])
        last_hit = parse_last_hit(row[LAST_HIT_COL])
        if not domain or p_from is None or p_to is None or hits is None or last_hit is None:
            continue

        rec = traffic[domain]
        rec["ports"].add(port_label(proto, p_from, p_to))
        is_web = proto == "tcp" and range_intersects_web(p_from, p_to)
        if is_web:
            if rec["web_last"] is None or last_hit > rec["web_last"]:
                rec["web_last"] = last_hit
            rec["web_hits"] += hits
        else:
            if rec["nonweb_last"] is None or last_hit > rec["nonweb_last"]:
                rec["nonweb_last"] = last_hit
            rec["nonweb_hits"] += hits


def build_domain_traffic(log_wb, logger: logging.Logger) -> Dict[str, Dict[str, Any]]:
    for tab_name in LOG_SHEETS:
        if tab_name not in log_wb.sheetnames:
            raise ValueError(f"tab {tab_name} does not exists")

    traffic: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {
            "web_last": None,
            "web_hits": 0,
            "nonweb_last": None,
            "nonweb_hits": 0,
            "ports": set(),
        }
    )

    ingest_rows(log_wb[LOG_SHEETS[0]], "tcp", traffic, logger)
    ingest_rows(log_wb[LOG_SHEETS[1]], "udp", traffic, logger)
    return traffic


def header_map(ws) -> Dict[str, int]:
    mapping: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        name = ws.cell(row=1, column=col).value
        if isinstance(name, str) and name.strip():
            mapping[name.strip()] = col
    return mapping


def to_int_safe(v: Any) -> Optional[int]:
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def ensure_sheet(wb, name: str, headers):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.append(list(headers))
    return ws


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


def update_tab(
    ws,
    key_header: str,
    traffic: Dict[str, Dict[str, Any]],
    logger: logging.Logger,
) -> int:
    headers = header_map(ws)
    key_col = required_col_index(headers, key_header)
    log_ports_col = headers.get("log_ports", headers.get("ports"))
    web_last_col = headers.get("web_last_hit", headers.get("last_web_hit"))
    web_hit_col = headers.get("web_hit_count")
    last_hit_col = required_col_index(headers, "last_hit")
    hit_count_col = required_col_index(headers, "hit_count")
    if log_ports_col is None:
        raise ValueError("column ports does not exists")
    if web_last_col is None:
        raise ValueError("column web_last_hit does not exists")

    updated = 0
    total = max(0, ws.max_row - 1)
    for idx, row in enumerate(range(2, ws.max_row + 1), start=1):
        log_progress(logger, f"update {ws.title}", idx, total)
        key = normalize_domain_key(ws.cell(row=row, column=key_col).value)
        if not key:
            continue
        rec = traffic.get(key)
        if rec is None:
            ws.cell(row=row, column=log_ports_col).value = None
            ws.cell(row=row, column=web_last_col).value = None
            if web_hit_col:
                ws.cell(row=row, column=web_hit_col).value = None
            ws.cell(row=row, column=last_hit_col).value = None
            ws.cell(row=row, column=hit_count_col).value = None
            continue

        ws.cell(row=row, column=log_ports_col).value = TAB_VALUE_SEPARATOR.join(
            sorted(rec["ports"])
        )
        ws.cell(row=row, column=web_last_col).value = (
            rec["web_last"].strftime("%Y-%m-%d") if rec["web_last"] else None
        )
        if web_hit_col:
            ws.cell(row=row, column=web_hit_col).value = rec["web_hits"] or None
        ws.cell(row=row, column=last_hit_col).value = (
            rec["nonweb_last"].strftime("%Y-%m-%d") if rec["nonweb_last"] else None
        )
        ws.cell(row=row, column=hit_count_col).value = rec["nonweb_hits"] or None
        updated += 1
    return updated


def main() -> int:
    parser = argparse.ArgumentParser(description="Update ZPA config workbook from log workbook.")
    parser.add_argument("-I", "--input", required=True, help="Path to zpa_config workbook.")
    parser.add_argument("-L", "--logs", required=True, help="Path to traffic logs workbook.")
    args = parser.parse_args()

    logger = setup_logger("parse_zpa_logs")
    input_path = Path(args.input).resolve()
    logs_path = Path(args.logs).resolve()
    if not input_path.exists():
        raise FileNotFoundError(input_path)
    if not logs_path.exists():
        raise FileNotFoundError(logs_path)

    config_wb = None
    log_wb = None
    try:
        config_wb = load_workbook(input_path)
        log_wb = load_workbook(logs_path, data_only=True)

        traffic = build_domain_traffic(log_wb, logger)
        logger.info("domains_with_hits=%d", len(traffic))

        updated_counts = {
            "FQDNs": update_tab(config_wb["FQDNs"], "FQDN", traffic, logger),
            "wildcards": update_tab(config_wb["wildcards"], "wildcard", traffic, logger),
            "IPs": update_tab(config_wb["IPs"], "addr", traffic, logger),
        }
        rebuild_stats_sheet(config_wb)
        config_wb.save(input_path)
    finally:
        if log_wb is not None:
            log_wb.close()
        if config_wb is not None:
            config_wb.close()

    logger.info(
        "updated_rows=%s",
        ", ".join(f"{tab}:{count}" for tab, count in updated_counts.items()),
    )
    print(f"domains_with_hits={len(traffic)}")
    print(f"updated_workbook={input_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
