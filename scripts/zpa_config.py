#!/usr/bin/env python3
"""Build a base ZPA workbook from JSON exports."""

from __future__ import annotations

import argparse
import ipaddress
import json
import logging
import re
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, Iterator, List, Optional, Set, Tuple

from openpyxl import Workbook
from openpyxl.styles import PatternFill

WEB_PORTS = {80, 443, 8080, 8443, 6443, 8000, 8008, 8081, 8888, 9443}
TAB_VALUE_SEPARATOR = " || "
IP_RANGE_RE = re.compile(r"^\s*([0-9A-Fa-f:.]+)\s*-\s*([0-9A-Fa-f:.]+)\s*$")
APM_RE = re.compile(r"\bAPM-(\d+)")
RED_FILL = PatternFill(fill_type="solid", fgColor="FFFF0000")


APPLICATION_HEADERS = [
    "name",
    "description",
    "creationTime",
    "modifiedTime",
    "type",
    "# fqdns",
    "#IPs",
    "# wildcards",
    "FQDNs",
    "IPs",
    "wildcard",
    "tcp_ports",
    "udp_ports",
    "user groups",
    "Posture",
    "rule",
    "tags",
    "web_last_hit",
    "web_hit_count",
    "last_hit",
    "hit_count",
    "migrate",
    "migrate_as_web",
    "migrate_as_noneweb",
    "migrate_as_noneweb_wildcard",
]

RULE_HEADERS = [
    "ruleOrder",
    "name",
    "description",
    "disabled",
    "priority",
    "creationTime",
    "action",
    "applications",
    "user groups",
    "postures",
    "type",
    "FQDNs",
    "IPs",
    "wildcard",
    "# fqdns",
    "#IPs",
    "# wildcards",
    "tcp_ports",
    "udp_ports",
    "web_last_hit",
    "web_hit_count",
    "last_hit",
    "hit_count",
    "migrate",
    "migrate_as_web",
    "migrate_as_noneweb",
    "migrate_as_noneweb_wildcard",
]

OBJECT_HEADERS = [
    None,  # key header is set per tab
    "creationTime",
    "applications",
    "rules",
    "app_type",
    "ports",
    "web_last_hit",
    "web_hit_count",
    "last_hit",
    "hit_count",
    "migrate",
    "migrate_as_addr_obj",
    "migrate_as_url_category",
]

USER_GROUP_HEADERS = [
    "Id",
    "CreationTime",
    "ModifiedTime",
    "Name",
    "IdpId",
    "IdpGroupId",
    "InternalId",
    "Group defined in rules",
]

ERROR_HEADERS = [
    "tab",
    "object_key",
    "object_name",
    "row_index",
    "error_type",
    "error_message",
    "context",
]
CONNECTORS_HEADERS = [
    "name",
    "modifiedTime",
    "creationTime",
    "enabled",
    "connectorType",
    "platformDetail",
    "appConnectorGroupName",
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


def normalize_name(name: Any) -> str:
    s = str(name or "").strip()
    if s.lower().startswith("az "):
        s = s[3:]
    if s.upper().startswith("APM-"):
        return re.sub(r"^APM-(\d+)", r"APM\1", s, flags=re.IGNORECASE)
    return s


def split_multi(val: Any) -> List[str]:
    out: List[str] = []
    if val is None:
        return out
    if isinstance(val, list):
        for item in val:
            out.extend(split_multi(item))
        return out
    if isinstance(val, str):
        for chunk in re.split(r"[,\n]", val):
            item = chunk.strip()
            if item:
                out.append(item)
        return out
    s = str(val).strip()
    if s:
        out.append(s)
    return out


def join_sorted(values: Iterable[Any]) -> Optional[str]:
    uniq = {str(v).strip() for v in values if v is not None and str(v).strip()}
    if not uniq:
        return None
    return TAB_VALUE_SEPARATOR.join(sorted(uniq, key=lambda x: x.lower()))


def to_int(v: Any) -> Optional[int]:
    try:
        return int(v)
    except (TypeError, ValueError):
        try:
            return int(float(str(v).strip()))
        except (TypeError, ValueError):
            return None


def parse_epoch_to_date_string(v: Any) -> Any:
    if v in (None, ""):
        return None
    iv = to_int(v)
    if iv is None:
        text = str(v).strip()
        for fmt in ("%Y-%m-%d %H:%M:%S UTC", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%SZ"):
            try:
                return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
            except ValueError:
                continue
        return v
    if iv >= 10**12:
        iv = iv // 1000
    try:
        dt = datetime.fromtimestamp(iv, tz=timezone.utc)
    except (OverflowError, OSError, ValueError):
        return v
    return dt.strftime("%Y-%m-%d")


def parse_creation_time_cmp(v: Any) -> Optional[float]:
    if v in (None, ""):
        return None
    iv = to_int(v)
    if iv is not None:
        if iv >= 10**12:
            iv = iv // 1000
        return float(iv)
    text = str(v).strip()
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S UTC", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%SZ"):
        try:
            dt = datetime.strptime(text, fmt)
            if fmt.endswith("UTC") or text.endswith("Z"):
                dt = dt.replace(tzinfo=timezone.utc)
                return dt.timestamp()
            return dt.replace(tzinfo=timezone.utc).timestamp()
        except ValueError:
            continue
    return None


def port_label(a: int, b: int) -> str:
    return str(a) if a == b else f"{a}-{b}"


def port_label_proto(proto: str, a: int, b: int) -> str:
    return f"{proto}:{port_label(a, b)}"


def parse_port_ranges(app: Dict[str, Any], key_range: str, key_ranges: str) -> List[Tuple[int, int]]:
    parsed: List[Tuple[int, int]] = []
    obj_ranges = app.get(key_range)
    if isinstance(obj_ranges, list) and obj_ranges:
        for item in obj_ranges:
            if not isinstance(item, dict):
                continue
            a = to_int(item.get("from"))
            b = to_int(item.get("to"))
            if a is None or b is None:
                continue
            parsed.append((a, b))
        return parsed

    flat = app.get(key_ranges)
    if isinstance(flat, list):
        ints = [to_int(x) for x in flat]
        ints = [x for x in ints if x is not None]
        for i in range(0, len(ints) - 1, 2):
            parsed.append((ints[i], ints[i + 1]))
    return parsed


def is_web_range(a: int, b: int) -> bool:
    return a == b and a in WEB_PORTS


def classify_app_type(tcp_ranges: List[Tuple[int, int]], udp_ranges: List[Tuple[int, int]]) -> str:
    has_tcp_web = any(is_web_range(a, b) for a, b in tcp_ranges)
    has_tcp_nonweb = any(not is_web_range(a, b) for a, b in tcp_ranges)
    has_udp = bool(udp_ranges)
    if has_tcp_web and (has_tcp_nonweb or has_udp):
        return "both"
    if has_tcp_web and not has_tcp_nonweb and not has_udp:
        return "web"
    return "nonweb"


def parse_destination(entry: str) -> Tuple[str, str]:
    e = entry.strip()
    if "*" in e:
        return "wildcard", e
    m = IP_RANGE_RE.match(e)
    if m:
        try:
            start = str(ipaddress.ip_address(m.group(1).strip()))
            end = str(ipaddress.ip_address(m.group(2).strip()))
            return "ip", f"{start}-{end}"
        except ValueError:
            return "fqdn", e.lower()
    try:
        if "/" in e:
            return "ip", str(ipaddress.ip_network(e, strict=False))
        return "ip", str(ipaddress.ip_address(e))
    except ValueError:
        return "fqdn", e.lower()


def ensure_sheet(wb: Workbook, name: str, headers: List[str]):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.append(headers)
    return ws


def worksheet_headers(ws) -> Dict[str, int]:
    return {
        str(ws.cell(row=1, column=c).value).strip(): c
        for c in range(1, ws.max_column + 1)
        if ws.cell(row=1, column=c).value is not None
    }


def to_int_safe(v: Any) -> Optional[int]:
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def count_nonempty_key_rows(ws, key_header: str) -> int:
    h = worksheet_headers(ws)
    key_col = h.get(key_header)
    if not key_col:
        return 0
    count = 0
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row=row, column=key_col).value or "").strip():
            count += 1
    return count


def count_nonweb_wildcards(ws_wildcards) -> int:
    h = worksheet_headers(ws_wildcards)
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
    h = worksheet_headers(ws)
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


def rebuild_stats_sheet(wb: Workbook, source_counts: Optional[Dict[str, int]] = None) -> None:
    source_counts = source_counts or {}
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
        else source_counts.get("connectors", existing.get("connectors", 0))
    )
    connector_groups_count = source_counts.get(
        "connector groups", existing.get("connector groups", 0)
    )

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


def highlight_row_red(ws, row_idx: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        ws.cell(row=row_idx, column=col).fill = RED_FILL


def log_error(errors_ws, tab: str, object_key: Any, object_name: Any, row_index: Any, err: Exception, context: str):
    errors_ws.append(
        [tab, object_key, object_name, row_index, type(err).__name__, str(err), context]
    )


def load_json_list(path: Path, required: bool = False) -> List[Dict[str, Any]]:
    if not path.exists():
        if required:
            raise FileNotFoundError(f"required file not found: {path.name}")
        return []
    with path.open("r", encoding="utf-8") as fh:
        payload = json.load(fh)
    items = payload.get("list", [])
    return items if isinstance(items, list) else []


def iter_json_list_objects(path: Path, list_key: str = "list") -> Iterator[Dict[str, Any]]:
    key_pattern = re.compile(rf'"{re.escape(list_key)}"\s*:\s*\[')
    with path.open("r", encoding="utf-8") as fh:
        buffer = ""
        found = False
        while not found:
            chunk = fh.read(8192)
            if not chunk:
                return
            buffer += chunk
            m = key_pattern.search(buffer)
            if m:
                found = True
                buffer = buffer[m.end() :]
            elif len(buffer) > 32768:
                buffer = buffer[-32768:]

        def char_iter(initial: str) -> Iterator[str]:
            for c in initial:
                yield c
            while True:
                blk = fh.read(8192)
                if not blk:
                    break
                for cc in blk:
                    yield cc

        it = char_iter(buffer)
        for ch in it:
            if ch.isspace() or ch == ",":
                continue
            if ch == "]":
                return
            if ch != "{":
                continue

            obj_buf = ["{"]
            depth = 1
            in_string = False
            escaped = False
            for c in it:
                obj_buf.append(c)
                if escaped:
                    escaped = False
                    continue
                if c == "\\" and in_string:
                    escaped = True
                    continue
                if c == '"':
                    in_string = not in_string
                    continue
                if in_string:
                    continue
                if c == "{":
                    depth += 1
                elif c == "}":
                    depth -= 1
                    if depth == 0:
                        break
            try:
                yield json.loads("".join(obj_buf))
            except json.JSONDecodeError:
                continue


def safe_append_row(
    ws,
    errors_ws,
    tab: str,
    row_values: List[Any],
    fallback_key: Any,
    fallback_name: Any,
    context: str,
) -> None:
    try:
        ws.append(row_values)
    except Exception as err:  # pragma: no cover - defensive path
        fallback = [fallback_key] + [None] * (len(row_values) - 1)
        ws.append(fallback)
        row_idx = ws.max_row
        highlight_row_red(ws, row_idx, len(row_values))
        log_error(errors_ws, tab, fallback_key, fallback_name, row_idx, err, context)


def rule_order_value(rule: Dict[str, Any], idx: int) -> int:
    for key in ("ruleOrder", "policyOrder", "order"):
        val = to_int(rule.get(key))
        if val is not None:
            return val
    return idx + 1


def build_segment_group_map(input_dir: Path) -> Dict[str, Set[str]]:
    mapping: Dict[str, Set[str]] = defaultdict(set)
    for group in load_json_list(input_dir / "object-segment-groups.json"):
        gid = str(group.get("id") or "").strip()
        if not gid:
            continue
        for app in group.get("applications", []) or []:
            if isinstance(app, dict):
                app_id = str(app.get("id") or "").strip()
                if app_id:
                    mapping[gid].add(app_id)
    return mapping


def build_posture_map(input_dir: Path) -> Dict[str, str]:
    posture_map: Dict[str, str] = {}
    for posture in load_json_list(input_dir / "object-posture.json"):
        name = normalize_name(posture.get("name"))
        if not name:
            continue
        for key in ("postureUdid", "id"):
            raw = posture.get(key)
            if raw:
                posture_map[str(raw)] = name
    return posture_map


def main() -> int:
    parser = argparse.ArgumentParser(description="Build ZPA config workbook from JSON exports.")
    parser.add_argument("-I", "--input", required=True, help="Folder containing ZPA JSON exports.")
    parser.add_argument("-O", "--output", help="Output XLSX path.")
    args = parser.parse_args()

    logger = setup_logger("zpa_config")

    input_dir = Path(args.input).resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        raise NotADirectoryError(f"input folder not found: {input_dir}")

    script_dir = Path(__file__).resolve().parent
    root_dir = script_dir.parent
    outputs_dir = root_dir / "outputs"
    outputs_dir.mkdir(parents=True, exist_ok=True)
    now_stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    output_path = (
        Path(args.output).resolve()
        if args.output
        else outputs_dir / f"zpa_config-{now_stamp}.xlsx"
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)

    apps_data = load_json_list(input_dir / "object-application-segments.json", required=True)
    policy_data = load_json_list(input_dir / "access-policy.json", required=True)
    seg_group_map = build_segment_group_map(input_dir)
    posture_map = build_posture_map(input_dir)
    app_connector_groups = load_json_list(input_dir / "object-app-connector-groups.json")
    server_groups = load_json_list(input_dir / "object-server-groups.json")
    app_connectors = load_json_list(input_dir / "object-app-connectors.json")
    servers = load_json_list(input_dir / "object-servers.json")
    source_counts = {
        "connector groups": len(app_connector_groups) if app_connector_groups else len(server_groups),
        "connectors": len(app_connectors) if app_connectors else len(servers),
    }
    logger.info("loaded app_segments=%d rules=%d", len(apps_data), len(policy_data))

    app_rows: Dict[str, Dict[str, Any]] = {}
    total_apps = len(apps_data)
    for idx_app, app in enumerate(apps_data, start=1):
        log_progress(logger, "parse applications", idx_app, total_apps)
        app_id = str(app.get("id") or "").strip()
        if not app_id:
            continue
        name = normalize_name(app.get("name") or app_id)
        domain_names: Set[str] = set()
        wildcards: Set[str] = set()
        ip_subnets: Set[str] = set()
        for item in split_multi(app.get("domainNames")):
            dtype, dval = parse_destination(item)
            if dtype == "fqdn":
                domain_names.add(dval)
            elif dtype == "wildcard":
                wildcards.add(dval)
            else:
                ip_subnets.add(dval)

        tcp_ranges = parse_port_ranges(app, "tcpPortRange", "tcpPortRanges")
        udp_ranges = parse_port_ranges(app, "udpPortRange", "udpPortRanges")
        app_type = classify_app_type(tcp_ranges, udp_ranges)

        tcp_labels = [port_label(a, b) for a, b in tcp_ranges]
        udp_labels = [port_label(a, b) for a, b in udp_ranges]
        app_rows[app_id] = {
            "app_id": app_id,
            "name": name,
            "description": app.get("description"),
            "creationTime": parse_epoch_to_date_string(app.get("creationTime")),
            "modifiedTime": parse_epoch_to_date_string(app.get("modifiedTime")),
            "type": app_type,
            "domain_names_set": domain_names,
            "ip_subnets_set": ip_subnets,
            "wildcards_set": wildcards,
            "domain_names": join_sorted(domain_names),
            "IP_subnet": join_sorted(ip_subnets),
            "wildcard": join_sorted(wildcards),
            "tcp_ports": join_sorted(tcp_labels),
            "udp_ports": join_sorted(udp_labels),
            "tcp_labels_set": set(tcp_labels),
            "udp_labels_set": set(udp_labels),
            "port_labels_proto_set": {
                port_label_proto("tcp", a, b) for a, b in tcp_ranges
            }
            | {port_label_proto("udp", a, b) for a, b in udp_ranges},
            "tags": join_sorted(split_multi(app.get("tags"))),
        }

    app_rules: Dict[str, Set[str]] = defaultdict(set)
    app_scim: Dict[str, Set[str]] = defaultdict(set)
    app_posture: Dict[str, Set[str]] = defaultdict(set)
    app_all_users: Dict[str, bool] = defaultdict(bool)
    scim_used: Set[str] = set()
    rule_records: List[Dict[str, Any]] = []

    total_rules = len(policy_data)
    for idx, rule in enumerate(policy_data):
        log_progress(logger, "parse access-policy rules", idx + 1, total_rules)
        rule_name = normalize_name(rule.get("name") or f"rule_{idx + 1}")
        action = str(rule.get("action") or "").upper()
        referenced_apps: Set[str] = set()
        rule_scim: Set[str] = set()
        rule_posture: Set[str] = set()

        for condition in rule.get("conditions", []) or []:
            negated = bool(condition.get("negated"))
            for operand in condition.get("operands", []) or []:
                otype = str(operand.get("objectType") or "").upper()
                rhs_vals = split_multi(operand.get("rhs"))
                if otype == "APP":
                    referenced_apps.update(rhs_vals)
                elif otype == "APP_GROUP":
                    for gid in rhs_vals:
                        referenced_apps.update(seg_group_map.get(gid, set()))
                elif otype == "SCIM_GROUP":
                    rule_scim.update(rhs_vals)
                elif otype == "POSTURE":
                    lhs_vals = split_multi(operand.get("lhs"))
                    if not lhs_vals and operand.get("lhs") is not None:
                        lhs_vals = [str(operand.get("lhs"))]
                    if not lhs_vals:
                        lhs_vals = [str(operand.get("name") or operand.get("lhs") or "").strip()]
                    for lhs in lhs_vals:
                        base = posture_map.get(lhs) or str(operand.get("name") or lhs).strip()
                        if not base:
                            continue
                        rule_posture.add(f"NOT {base}" if negated else base)

        for app_id in referenced_apps:
            app_rules[app_id].add(rule_name)
            if action == "ALLOW":
                app_scim[app_id].update(rule_scim)
                app_posture[app_id].update(rule_posture)
                if not rule_scim:
                    app_all_users[app_id] = True
        if action == "ALLOW":
            scim_used.update(rule_scim)

        rule_records.append(
            {
                "ruleOrder": rule_order_value(rule, idx),
                "index": idx + 1,
                "name": rule_name,
                "description": rule.get("description"),
                "disabled": rule.get("disabled"),
                "priority": rule.get("priority"),
                "creationTime": parse_epoch_to_date_string(rule.get("creationTime")),
                "action": action,
                "customMsg": rule.get("customMsg"),
                "modifiedTime": parse_epoch_to_date_string(rule.get("modifiedTime")),
                "app_ids": referenced_apps,
                "scim": rule_scim,
                "postures": rule_posture,
            }
        )

    for app_id, row in app_rows.items():
        row["rule"] = join_sorted(app_rules.get(app_id, set()))
        if app_all_users.get(app_id):
            row["user groups"] = "ALL_USERS"
        else:
            row["user groups"] = join_sorted(app_scim.get(app_id, set()))
        row["Posture"] = join_sorted(app_posture.get(app_id, set()))

    def new_agg_bucket() -> Dict[str, Any]:
        return {
            "apps": set(),
            "rules": set(),
            "types": set(),
            "ports": set(),
            "creation_cmp": None,
            "creation_raw": None,
        }

    fqdn_agg: Dict[str, Dict[str, Any]] = defaultdict(new_agg_bucket)
    wc_agg: Dict[str, Dict[str, Any]] = defaultdict(new_agg_bucket)
    ip_agg: Dict[str, Dict[str, Any]] = defaultdict(new_agg_bucket)

    for app_id, app in app_rows.items():
        app_name = app["name"]
        app_rule_names = app_rules.get(app_id, set())
        creation_raw = app.get("creationTime")
        creation_cmp = parse_creation_time_cmp(creation_raw)

        for key, agg in (
            (app["domain_names_set"], fqdn_agg),
            (app["wildcards_set"], wc_agg),
            (app["ip_subnets_set"], ip_agg),
        ):
            for dest in key:
                bucket = agg[dest]
                bucket["apps"].add(app_name)
                bucket["rules"].update(app_rule_names)
                bucket["types"].add(app["type"])
                bucket["ports"].update(app["port_labels_proto_set"])
                if creation_cmp is not None and (
                    bucket["creation_cmp"] is None or creation_cmp > bucket["creation_cmp"]
                ):
                    bucket["creation_cmp"] = creation_cmp
                    bucket["creation_raw"] = creation_raw

    wb = Workbook()
    if wb.active in wb.worksheets:
        wb.remove(wb.active)

    ws_apps = ensure_sheet(wb, "applications", APPLICATION_HEADERS)
    ws_rules = ensure_sheet(wb, "rules", RULE_HEADERS)
    ws_fqdn = ensure_sheet(wb, "FQDNs", ["FQDN"] + OBJECT_HEADERS[1:])
    ws_wc = ensure_sheet(wb, "wildcards", ["wildcard"] + OBJECT_HEADERS[1:])
    ws_ip = ensure_sheet(wb, "IPs", ["addr"] + OBJECT_HEADERS[1:])
    ws_scim = ensure_sheet(wb, "UserGroups", USER_GROUP_HEADERS)
    ws_connectors = ensure_sheet(wb, "connectors", CONNECTORS_HEADERS)
    ws_errors = ensure_sheet(wb, "Errors", ERROR_HEADERS)

    sorted_app_ids = sorted(app_rows.keys())
    total_app_rows = len(sorted_app_ids)
    for idx_row, app_id in enumerate(sorted_app_ids, start=1):
        log_progress(logger, "write applications tab", idx_row, total_app_rows)
        app = app_rows[app_id]
        row = [
            app["name"],
            app.get("description"),
            app.get("creationTime"),
            app.get("modifiedTime"),
            app["type"],
            len(app["domain_names_set"]),
            len(app["ip_subnets_set"]),
            len(app["wildcards_set"]),
            app["domain_names"],
            app["IP_subnet"],
            app["wildcard"],
            app["tcp_ports"],
            app["udp_ports"],
            app.get("user groups"),
            app.get("Posture"),
            app.get("rule"),
            app.get("tags"),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
        safe_append_row(
            ws_apps,
            ws_errors,
            "applications",
            row,
            app_id,
            app["name"],
            "write app row",
        )

    def agg_type(types: Set[str]) -> Optional[str]:
        if not types:
            return None
        if len(types) == 1:
            return next(iter(types))
        return "both"

    sorted_rule_records = sorted(rule_records, key=lambda r: (r["ruleOrder"], r["index"]))
    total_rule_rows = len(sorted_rule_records)
    for idx_rule_row, rec in enumerate(sorted_rule_records, start=1):
        log_progress(logger, "write rules tab", idx_rule_row, total_rule_rows)
        app_ids = rec["app_ids"]
        apps = [app_rows[a] for a in app_ids if a in app_rows]
        all_fqdn = set().union(*(a["domain_names_set"] for a in apps)) if apps else set()
        all_ip = set().union(*(a["ip_subnets_set"] for a in apps)) if apps else set()
        all_wc = set().union(*(a["wildcards_set"] for a in apps)) if apps else set()
        all_tcp = set().union(*(a["tcp_labels_set"] for a in apps)) if apps else set()
        all_udp = set().union(*(a["udp_labels_set"] for a in apps)) if apps else set()

        user_groups = (
            "ALL_USERS"
            if rec["action"] == "ALLOW" and not rec["scim"]
            else join_sorted(rec["scim"])
        )
        row = [
            rec["ruleOrder"],
            rec["name"],
            rec.get("description"),
            rec.get("disabled"),
            rec["priority"],
            rec["creationTime"],
            rec["action"],
            join_sorted(a["name"] for a in apps),
            user_groups,
            join_sorted(rec["postures"]),
            agg_type({a["type"] for a in apps}),
            join_sorted(all_fqdn),
            join_sorted(all_ip),
            join_sorted(all_wc),
            len(all_fqdn),
            len(all_ip),
            len(all_wc),
            join_sorted(all_tcp),
            join_sorted(all_udp),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
        safe_append_row(
            ws_rules,
            ws_errors,
            "rules",
            row,
            rec["ruleOrder"],
            rec["name"],
            "write rule row",
        )

    sorted_fqdns = sorted(fqdn_agg.keys(), key=lambda x: x.lower())
    for idx_fqdn, fqdn in enumerate(sorted_fqdns, start=1):
        log_progress(logger, "write FQDNs tab", idx_fqdn, len(sorted_fqdns))
        bucket = fqdn_agg[fqdn]
        row = [
            fqdn,
            bucket["creation_raw"],
            join_sorted(bucket["apps"]),
            join_sorted(bucket["rules"]),
            agg_type(bucket["types"]),
            join_sorted(bucket["ports"]),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
        safe_append_row(ws_fqdn, ws_errors, "FQDNs", row, fqdn, fqdn, "write fqdn row")

    sorted_wildcards = sorted(wc_agg.keys(), key=lambda x: x.lower())
    for idx_wc, wc in enumerate(sorted_wildcards, start=1):
        log_progress(logger, "write wildcards tab", idx_wc, len(sorted_wildcards))
        bucket = wc_agg[wc]
        row = [
            wc,
            bucket["creation_raw"],
            join_sorted(bucket["apps"]),
            join_sorted(bucket["rules"]),
            agg_type(bucket["types"]),
            join_sorted(bucket["ports"]),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
        safe_append_row(ws_wc, ws_errors, "wildcards", row, wc, wc, "write wildcard row")

    sorted_ips = sorted(ip_agg.keys(), key=lambda x: x.lower())
    for idx_ip, addr in enumerate(sorted_ips, start=1):
        log_progress(logger, "write IPs tab", idx_ip, len(sorted_ips))
        bucket = ip_agg[addr]
        row = [
            addr,
            bucket["creation_raw"],
            join_sorted(bucket["apps"]),
            join_sorted(bucket["rules"]),
            agg_type(bucket["types"]),
            join_sorted(bucket["ports"]),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
        safe_append_row(ws_ip, ws_errors, "IPs", row, addr, addr, "write ip row")

    scim_path = input_dir / "object-scimgroup.json"
    if scim_path.exists():
        scim_count = 0
        for group in iter_json_list_objects(scim_path):
            scim_count += 1
            if scim_count == 1 or scim_count % 5000 == 0:
                logger.info("write UserGroups tab: processed %d rows", scim_count)
            gid = str(group.get("id") or "").strip()
            gname = normalize_name(group.get("name") or gid)
            row = [
                gid,
                parse_epoch_to_date_string(group.get("creationTime")),
                parse_epoch_to_date_string(group.get("modifiedTime")),
                gname,
                group.get("idpId"),
                group.get("idpGroupId"),
                group.get("internalId"),
                "yes" if gid in scim_used else "no",
            ]
            safe_append_row(ws_scim, ws_errors, "UserGroups", row, gid, gname, "write scim row")

    for connector in app_connectors:
        cid = str(connector.get("id") or "").strip()
        cname = connector.get("name")
        row = [
            cname,
            parse_epoch_to_date_string(connector.get("modifiedTime")),
            parse_epoch_to_date_string(connector.get("creationTime")),
            connector.get("enabled"),
            connector.get("connectorType"),
            connector.get("platformDetail"),
            connector.get("appConnectorGroupName"),
        ]
        safe_append_row(
            ws_connectors,
            ws_errors,
            "connectors",
            row,
            cid,
            cname,
            "write connector row",
        )

    rebuild_stats_sheet(wb, source_counts=source_counts)

    try:
        try:
            wb.save(output_path)
        except PermissionError:
            alt = output_path.parent / f"zpa_config (update-pending {now_stamp}).xlsx"
            wb.save(alt)
            output_path = alt
    finally:
        wb.close()

    logger.info("workbook_saved=%s", output_path)
    print(output_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
