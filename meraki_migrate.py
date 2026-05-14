#!/usr/bin/env python3
"""
Meraki Device Migration Tool

Migrates Cisco Meraki devices from one organization to another within the
same Dashboard account. Backs up device-level config, performs the cross-org
move (remove -> unclaim -> claim -> add to network), re-applies the captured
config, validates the result, and emails a run report with backup attachments.

Usage:
    python meraki_migrate.py
"""

from __future__ import annotations

import getpass
import json
import logging
import os
import re
import smtplib
import socket
import sys
import time
import zipfile
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    XLSX_AVAILABLE = True
except ImportError:
    XLSX_AVAILABLE = False


# =============================================================================
# CONSTANTS
# =============================================================================

VERSION = "1.0.0"

# ─────────────────────────────────────────────────────────────────────────
# 📧  MAIL CONFIG  —  EDIT THESE BEFORE RUNNING
# ─────────────────────────────────────────────────────────────────────────
# Replace the example.com placeholders below with your real SMTP relay and
# the address you want automated reports to be sent FROM. The receiver
# email is prompted at runtime so it is NOT set here.
MAIL_CONFIG: Dict[str, Any] = {
    "sender":       "automation-noreply@example.com",
    "sender_name":  "Meraki Migration Automation",
    "subject_precheck": "Meraki Device Migration Pre-Validation",
    "subject_backup":   "Meraki Device Migration Backup",
    "subject_summary":  "Meraki Device Migration Summary",
    "smtp_server":  "smtp.example.com",
    "smtp_port":    25,
}

MERAKI_BASE_URL = "https://api.meraki.com/api/v1"
RATE_LIMIT_FLOOR_SEC = 0.1
HTTP_TIMEOUT_SEC = 30

CLAIM_RETRY_DELAY_SEC = 120          # 2 minutes between attempts
CLAIM_RETRY_MAX_ATTEMPTS = 15        # 10 attempts before prompting operator

RESTORE_RETRY_DELAY_SEC = 120        # 1 minute between restore attempts
RESTORE_RETRY_MAX_ATTEMPTS = 15       # retries for 404 on device endpoint after claim

# Email attachment safety: total attachment size cap. If exceeded, attachments
# are zipped (single archive) before sending so the relay does not reject the
# message on size grounds.
MAX_EMAIL_ATTACHMENT_SIZE_MB = 10
MAX_EMAIL_ATTACHMENT_SIZE = MAX_EMAIL_ATTACHMENT_SIZE_MB * 1024 * 1024

# Window used for "connected clients" pre-check (seconds). 1 hour by default.
PRECHECK_CLIENT_TIMESPAN_SEC = 3600

RUN_TS = datetime.now()
RUN_TS_DIR = RUN_TS.strftime("%Y-%m-%d_%H-%M")
RUN_TS_SUBJECT = RUN_TS.strftime("%I:%M %p - %d-%m-%Y")  # e.g., 02:32 PM - 09-05-2026

# ─────────────────────────────────────────────────────────────────────────
# 📁  OUTPUT PATHS  —  edit if you prefer different locations
# ─────────────────────────────────────────────────────────────────────────
# Per-run backup JSON files and the Excel migration report land in:
#     <BACKUP_DIR_BASE>/<run-timestamp>/
# The run log lands in:
#     <LOG_DIR>/migration_<run-timestamp>.log
BACKUP_DIR_BASE: Path = Path("./backups")
LOG_DIR: Path = Path("./logs")
BACKUP_DIR: Path = BACKUP_DIR_BASE / RUN_TS_DIR

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


class C:
    """ANSI color codes (Linux + Win10+ with VT enabled)."""
    RESET = "\033[0m"
    BOLD = "\033[1m"
    RED = "\033[31m"
    GREEN = "\033[32m"
    YELLOW = "\033[33m"
    BLUE = "\033[34m"
    CYAN = "\033[36m"
    GRAY = "\033[90m"


BANNER = r"""
============================================================================
  __  __ _____ ____      _    _  _____   __  __ ___ ____ ____
 |  \/  | ____|  _ \    / \  | |/ /_ _| |  \/  |_ _/ ___|  _ \
 | |\/| |  _| | |_) |  / _ \ | ' / | |  | |\/| || | |  _| |_) |
 | |  | | |___|  _ <  / ___ \| . \ | |  | |  | || | |_| |  _ <
 |_|  |_|_____|_| \_\/_/   \_\_|\_|___| |_|  |_|___\____|_| \_\

        MERAKI DEVICE MIGRATION TOOL  v{ver}
        Cross-Org migrate  -  Backup  -  Re-apply  -  Validate
============================================================================
"""


# =============================================================================
# Reporter — captures progress for terminal, log file, and email body
# =============================================================================

class Reporter:
    """
    Single sink for all user-facing progress.

    Writes to terminal (with color) and a logger; also accumulates plain-text
    lines so the run report can be embedded in the outgoing email.
    """

    def __init__(self, log: logging.Logger):
        self.log = log
        self.global_lines: List[str] = []
        self.device_lines: Dict[str, List[str]] = {}
        self._current_serial: Optional[str] = None

    def begin_device(self, serial: str) -> None:
        self._current_serial = serial
        self.device_lines.setdefault(serial, [])

    def end_device(self) -> None:
        self._current_serial = None

    def _emit(self, level: str, plain: str, colored: str) -> None:
        print(colored)
        getattr(self.log, level)(plain)
        if self._current_serial:
            self.device_lines[self._current_serial].append(plain)
        else:
            self.global_lines.append(plain)

    def info(self, msg: str) -> None:
        self._emit("info", f"ℹ️  [INFO] {msg}", f"ℹ️  {C.CYAN}[INFO]{C.RESET} {msg}")

    def step(self, msg: str) -> None:
        self._emit("info", f"🔍 [STEP] {msg}", f"🔍 {C.BLUE}[STEP]{C.RESET} {C.BOLD}{msg}{C.RESET}")

    def ok(self, msg: str) -> None:
        self._emit("info", f"✅ [ OK ] {msg}", f"✅ {C.GREEN}[ OK ]{C.RESET} {msg}")

    def warn(self, msg: str) -> None:
        self._emit("warning", f"⚠️  [WARN] {msg}", f"⚠️  {C.YELLOW}[WARN]{C.RESET} {msg}")

    def error(self, msg: str) -> None:
        self._emit("error", f"❌ [FAIL] {msg}", f"❌ {C.RED}[FAIL]{C.RESET} {msg}")

    def header(self, msg: str) -> None:
        bar = "-" * len(msg)
        self._emit("info", f"\n{msg}\n{bar}", f"\n{C.BOLD}{msg}{C.RESET}\n{C.GRAY}{bar}{C.RESET}")


# =============================================================================
# Meraki API client (thin wrapper over requests)
# =============================================================================

class MerakiClient:
    """Minimal Meraki Dashboard API v1 client. No SDK dependency."""

    def __init__(self, api_key: str):
        self.session = requests.Session()
        self.session.headers.update({
            "X-Cisco-Meraki-API-Key": api_key,
            "Content-Type": "application/json",
            "Accept": "application/json",
            "User-Agent": f"meraki-migrate/{VERSION}",
        })
        retry = Retry(
            total=5,
            backoff_factor=1.0,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=["GET", "POST", "PUT", "DELETE"],
            respect_retry_after_header=True,
        )
        adapter = HTTPAdapter(max_retries=retry)
        self.session.mount("https://", adapter)

    def _request(
        self,
        method: str,
        path: str,
        params: Optional[Dict[str, Any]] = None,
        body: Optional[Dict[str, Any]] = None,
    ) -> Any:
        url = f"{MERAKI_BASE_URL}{path}"
        time.sleep(RATE_LIMIT_FLOOR_SEC)
        resp = self.session.request(
            method=method,
            url=url,
            params=params,
            json=body,
            timeout=HTTP_TIMEOUT_SEC,
        )
        if not resp.ok:
            detail = resp.text[:500]
            raise MerakiAPIError(
                f"{method} {path} -> HTTP {resp.status_code}: {detail}"
            )
        if resp.status_code == 204 or not resp.content:
            return None
        try:
            return resp.json()
        except ValueError:
            return resp.text

    # --- Org / network listing ---

    def list_organizations(self) -> List[Dict[str, Any]]:
        return self._request("GET", "/organizations")

    def list_networks(self, org_id: str) -> List[Dict[str, Any]]:
        return self._request("GET", f"/organizations/{org_id}/networks")

    def list_org_devices(self, org_id: str, serial: Optional[str] = None) -> List[Dict[str, Any]]:
        params = {"serial": serial} if serial else None
        return self._request("GET", f"/organizations/{org_id}/devices", params=params)

    def list_network_devices(self, network_id: str) -> List[Dict[str, Any]]:
        return self._request("GET", f"/networks/{network_id}/devices")

    # --- Device-level config ---

    def get_device(self, serial: str) -> Dict[str, Any]:
        return self._request("GET", f"/devices/{serial}")

    def update_device(self, serial: str, body: Dict[str, Any]) -> Dict[str, Any]:
        return self._request("PUT", f"/devices/{serial}", body=body)

    # --- MS switch ports ---

    def get_switch_ports(self, serial: str) -> List[Dict[str, Any]]:
        return self._request("GET", f"/devices/{serial}/switch/ports")

    def update_switch_port(self, serial: str, port_id: str, body: Dict[str, Any]) -> Dict[str, Any]:
        return self._request("PUT", f"/devices/{serial}/switch/ports/{port_id}", body=body)

    # --- MR radio settings ---

    def get_wireless_radio_settings(self, serial: str) -> Dict[str, Any]:
        return self._request("GET", f"/devices/{serial}/wireless/radio/settings")

    def update_wireless_radio_settings(self, serial: str, body: Dict[str, Any]) -> Dict[str, Any]:
        return self._request("PUT", f"/devices/{serial}/wireless/radio/settings", body=body)

    # --- Move operations ---

    def remove_device_from_network(self, network_id: str, serial: str) -> None:
        self._request(
            "POST",
            f"/networks/{network_id}/devices/remove",
            body={"serial": serial},
        )

    def release_devices(self, org_id: str, serials: List[str]) -> None:
        self._request(
            "POST",
            f"/organizations/{org_id}/inventory/release",
            body={"serials": serials},
        )

    def claim_into_org(self, org_id: str, serials: List[str]) -> Any:
        return self._request(
            "POST",
            f"/organizations/{org_id}/inventory/claim",
            body={"serials": serials},
        )

    def claim_into_network(self, network_id: str, serials: List[str]) -> Any:
        return self._request(
            "POST",
            f"/networks/{network_id}/devices/claim",
            body={"serials": serials},
        )

    # --- Pre-validation: stacks, clients, statuses ---

    def list_switch_stacks(self, network_id: str) -> List[Dict[str, Any]]:
        """Return switch stacks defined in a network (empty list if none)."""
        try:
            return self._request("GET", f"/networks/{network_id}/switch/stacks") or []
        except MerakiAPIError as e:
            # Networks that do not contain MS devices return 400/404. Treat as empty.
            if "HTTP 400" in str(e) or "HTTP 404" in str(e):
                return []
            raise

    def get_device_clients(self, serial: str, timespan: int = 3600) -> List[Dict[str, Any]]:
        """Clients seen by the device in the last `timespan` seconds."""
        return self._request(
            "GET",
            f"/devices/{serial}/clients",
            params={"timespan": timespan},
        ) or []

    def get_org_device_statuses(
        self, org_id: str, serials: Optional[List[str]] = None
    ) -> List[Dict[str, Any]]:
        """Online / offline status & last-seen for org devices."""
        params: Dict[str, Any] = {"perPage": 1000}
        if serials:
            params["serials[]"] = serials
        return self._request("GET", f"/organizations/{org_id}/devices/statuses", params=params) or []


class MerakiAPIError(Exception):
    pass


# =============================================================================
# Device-level config: backup & restore (type-aware)
# =============================================================================

# Fields backed up & restored for ALL device types.
COMMON_DEVICE_FIELDS = ["name", "tags", "address", "lat", "lng", "notes", "floorPlanId"]

# Fields present on switch port GET that are not writable on PUT.
# Filtered out before restore to avoid 400 errors and from validation diffs.
SWITCH_PORT_READONLY_FIELDS = {"linkNegotiationCapabilities"}


def device_family(model: str) -> str:
    """Return the Meraki device family from a model string ('MS220-8P' -> 'MS')."""
    if not model:
        return ""
    if model.startswith("MS"):
        return "MS"
    if model.startswith("MR"):
        return "MR"
    if model.startswith("MX"):
        return "MX"
    if model.startswith("MV"):
        return "MV"
    if model.startswith("MT"):
        return "MT"
    if model.startswith("MG"):
        return "MG"
    if model.startswith("Z"):
        return "Z"
    return model[:2].upper()


def backup_device_config(client: MerakiClient, serial: str, model: str, reporter: Reporter) -> Dict[str, Any]:
    """
    Capture the device-level config that would be wiped on unclaim.
    Returns a dict suitable for JSON serialization and later re-apply.
    """
    backup: Dict[str, Any] = {
        "serial": serial,
        "model": model,
        "captured_at": datetime.now().isoformat(timespec="seconds"),
        "common": {},
        "switch_ports": None,
        "wireless_radio": None,
    }

    reporter.info(f"Fetching device-level config for {serial} ({model})...")
    device = client.get_device(serial)
    backup["common"] = {k: device.get(k) for k in COMMON_DEVICE_FIELDS}

    family = device_family(model)
    if family == "MS":
        reporter.info("Backing up switch port configurations...")
        ports = client.get_switch_ports(serial)
        backup["switch_ports"] = ports
        reporter.ok(f"Captured {len(ports)} switch port configurations")
    elif family == "MR":
        reporter.info("Backing up per-AP radio settings...")
        try:
            radio = client.get_wireless_radio_settings(serial)
            backup["wireless_radio"] = radio
            reporter.ok("Captured per-AP radio settings")
        except MerakiAPIError as e:
            reporter.warn(f"Radio settings unavailable (skipping): {e}")
    else:
        reporter.info(f"No type-specific backup needed for {family or 'unknown'} family")

    return backup


def _is_404(e: MerakiAPIError) -> bool:
    """Return True if the API error is an HTTP 404."""
    return "HTTP 404" in str(e)


def restore_device_config(client: MerakiClient, backup: Dict[str, Any], reporter: Reporter) -> None:
    """Re-apply a previously captured backup to the device (now in destination org).

    Meraki cloud propagation can leave the individual /devices/{serial} endpoint
    returning 404 for 1-5 minutes after a device appears in the network list.
    We retry the entire restore block on 404 up to RESTORE_RETRY_MAX_ATTEMPTS
    times, waiting RESTORE_RETRY_DELAY_SEC between each attempt.
    """
    serial = backup["serial"]
    model = backup.get("model", "")
    family = device_family(model)

    for attempt in range(1, RESTORE_RETRY_MAX_ATTEMPTS + 1):
        try:
            _restore_device_config_once(client, backup, serial, family, reporter, attempt)
            return  # success — exit retry loop
        except MerakiAPIError as e:
            if _is_404(e) and attempt < RESTORE_RETRY_MAX_ATTEMPTS:
                reporter.warn(
                    f"Device endpoint not ready yet (attempt {attempt}/"
                    f"{RESTORE_RETRY_MAX_ATTEMPTS}) -- "
                    f"waiting {RESTORE_RETRY_DELAY_SEC}s for Meraki propagation..."
                )
                time.sleep(RESTORE_RETRY_DELAY_SEC)
            else:
                raise  # non-404 error or final attempt -- bubble up to phase3


def _restore_device_config_once(
    client: MerakiClient,
    backup: Dict[str, Any],
    serial: str,
    family: str,
    reporter: Reporter,
    attempt: int,
) -> None:
    """Single restore attempt -- called by restore_device_config retry wrapper."""
    if attempt > 1:
        reporter.info(f"Restore attempt {attempt}/{RESTORE_RETRY_MAX_ATTEMPTS}...")

    common = {k: v for k, v in (backup.get("common") or {}).items() if v is not None}
    if common:
        reporter.info("Re-applying common device-level fields (name, tags, address, etc.)...")
        client.update_device(serial, common)
        reporter.ok("Common fields applied")

    if family == "MS" and backup.get("switch_ports"):
        ports = backup["switch_ports"]
        reporter.info(f"Re-applying {len(ports)} switch port configurations...")
        applied = 0
        failed = 0
        for port in ports:
            port_id = str(port.get("portId"))
            body = {
                k: v for k, v in port.items()
                if k != "portId"
                and k not in SWITCH_PORT_READONLY_FIELDS
                and v is not None
            }
            try:
                client.update_switch_port(serial, port_id, body)
                applied += 1
            except MerakiAPIError as e:
                if _is_404(e):
                    # 404 on a port means device endpoint still propagating --
                    # raise so outer retry loop can wait and retry the whole restore
                    raise
                failed += 1
                reporter.warn(f"Port {port_id} restore failed: {e}")
        reporter.ok(f"Switch ports re-applied: {applied} ok, {failed} failed")

    if family == "MR" and backup.get("wireless_radio"):
        reporter.info("Re-applying per-AP radio settings...")
        radio = backup["wireless_radio"]
        body = {k: v for k, v in radio.items() if k != "serial" and v is not None}
        try:
            client.update_wireless_radio_settings(serial, body)
            reporter.ok("Radio settings re-applied")
        except MerakiAPIError as e:
            reporter.warn(f"Radio settings restore failed: {e}")


def validate_restore(client: MerakiClient, backup: Dict[str, Any], reporter: Reporter) -> Tuple[str, List[str]]:
    """
    Re-fetch the device and diff against backup.
    Returns (status, diffs) where status is 'PASS' / 'PARTIAL' / 'FAIL'.
    """
    serial = backup["serial"]
    diffs: List[str] = []

    try:
        live = client.get_device(serial)
    except MerakiAPIError as e:
        return "FAIL", [f"Device fetch failed: {e}"]

    for field in COMMON_DEVICE_FIELDS:
        expected = (backup.get("common") or {}).get(field)
        actual = live.get(field)
        if expected is None and actual in (None, "", []):
            continue
        if expected != actual:
            diffs.append(f"{field}: expected {expected!r}, got {actual!r}")

    family = device_family(backup.get("model", ""))
    if family == "MS" and backup.get("switch_ports"):
        try:
            live_ports = {str(p["portId"]): p for p in client.get_switch_ports(serial)}
            for orig in backup["switch_ports"]:
                pid = str(orig.get("portId"))
                live_port = live_ports.get(pid)
                if not live_port:
                    diffs.append(f"port {pid}: missing on device")
                    continue
                for k, v in orig.items():
                    if k == "portId" or k in SWITCH_PORT_READONLY_FIELDS:
                        continue
                    if live_port.get(k) != v:
                        diffs.append(f"port {pid}.{k}: expected {v!r}, got {live_port.get(k)!r}")
        except MerakiAPIError as e:
            diffs.append(f"Switch port re-fetch failed: {e}")

    if not diffs:
        return "PASS", []
    has_core_field_diff = any(
        d.startswith(tuple(f"{f}:" for f in COMMON_DEVICE_FIELDS))
        for d in diffs
    )
    if has_core_field_diff:
        return "FAIL", diffs
    return "PARTIAL", diffs


# =============================================================================
# Bulk move helpers (release / claim / claim-into-network)
#
# Each helper attempts a SINGLE batched API call for all serials. If the bulk
# call fails, it falls back to per-serial calls so a single bad serial does
# not block the rest of the batch. Returns the set of serials that succeeded.
# =============================================================================

def bulk_release(
    client: MerakiClient,
    org_id: str,
    serials: List[str],
    reporter: Reporter,
) -> set:
    """Release serials from a source org (bulk preferred, per-serial fallback)."""
    if not serials:
        return set()
    try:
        client.release_devices(org_id, serials)
        reporter.ok(f"Released {len(serials)} device(s) from source org in one batch")
        return set(serials)
    except MerakiAPIError as e:
        reporter.warn(f"Bulk release failed: {e}; falling back to per-device release")
        ok_set = set()
        for s in serials:
            try:
                client.release_devices(org_id, [s])
                reporter.ok(f"Released {s}")
                ok_set.add(s)
            except MerakiAPIError as e2:
                reporter.error(f"Release failed for {s}: {e2}")
        return ok_set


def bulk_claim_org(
    client: MerakiClient,
    org_id: str,
    serials: List[str],
    reporter: Reporter,
) -> set:
    """Claim serials into a destination org.

    Attempts a single batched call first. On ANY failure (transient 400
    'already claimed', propagation delays, 500, etc.) falls back to
    per-device claim with a retry loop: retries every CLAIM_RETRY_DELAY_SEC
    for up to CLAIM_RETRY_MAX_ATTEMPTS attempts regardless of the error
    message, then prompts the operator to [R]etry another cycle or [A]bort.

    Note: 'already claimed' from Meraki does NOT mean the device is in the
    destination org -- it means the cloud propagation has not completed yet.
    All errors are treated as transient and retried unconditionally.
    """
    if not serials:
        return set()

    # --- Attempt bulk first ---
    try:
        client.claim_into_org(org_id, serials)
        reporter.ok(f"Claimed {len(serials)} device(s) into destination org in one batch")
        return set(serials)
    except MerakiAPIError as e:
        reporter.warn(
            f"Bulk claim into org failed: {e}; "
            f"falling back to per-device claim with retry"
        )

    # --- Per-device claim with retry loop ---
    ok_set: set = set()
    pending = list(serials)

    while pending:
        for attempt in range(1, CLAIM_RETRY_MAX_ATTEMPTS + 1):
            still_failing: List[str] = []
            for s in pending:
                try:
                    client.claim_into_org(org_id, [s])
                    reporter.ok(f"Claimed {s} into destination org (attempt {attempt})")
                    ok_set.add(s)
                except MerakiAPIError as e2:
                    # ANY error is treated as transient -- Meraki propagation can
                    # surface as 400 'already claimed', 409, 500, etc. Retry always.
                    still_failing.append(s)
                    reporter.warn(
                        f"Claim attempt {attempt}/{CLAIM_RETRY_MAX_ATTEMPTS} "
                        f"failed for {s}: {e2}"
                    )

            pending = still_failing
            if not pending:
                break

            if attempt < CLAIM_RETRY_MAX_ATTEMPTS:
                reporter.warn(
                    f"Still pending claim for {sorted(pending)} -- "
                    f"waiting {CLAIM_RETRY_DELAY_SEC}s before "
                    f"attempt {attempt + 1}/{CLAIM_RETRY_MAX_ATTEMPTS}..."
                )
                time.sleep(CLAIM_RETRY_DELAY_SEC)
            else:
                elapsed_min = (CLAIM_RETRY_MAX_ATTEMPTS * CLAIM_RETRY_DELAY_SEC) // 60
                reporter.error(
                    f"Exhausted {CLAIM_RETRY_MAX_ATTEMPTS} claim attempts "
                    f"({elapsed_min} min) -- still pending: {sorted(pending)}"
                )
                choice = input(
                    f"\n{len(pending)} device(s) still not claimed after "
                    f"{CLAIM_RETRY_MAX_ATTEMPTS} attempts ({elapsed_min} min).\n"
                    f"  [R] Retry another {CLAIM_RETRY_MAX_ATTEMPTS} attempts\n"
                    f"  [A] Abort and mark remaining as FAIL\n"
                    f"Choice: "
                ).strip().lower()

                if choice.startswith("r"):
                    reporter.info(
                        f"Operator chose to retry another "
                        f"{CLAIM_RETRY_MAX_ATTEMPTS} attempts"
                    )
                    break
                else:
                    reporter.error(
                        f"Operator chose to abort. "
                        f"Marking as FAIL: {sorted(pending)}"
                    )
                    return ok_set

    return ok_set


def bulk_claim_network(
    client: MerakiClient,
    network_id: str,
    serials: List[str],
    reporter: Reporter,
) -> set:
    """Add serials to a destination network (bulk preferred, per-serial fallback)."""
    if not serials:
        return set()
    try:
        client.claim_into_network(network_id, serials)
        reporter.ok(f"Added {len(serials)} device(s) to destination network in one batch")
        return set(serials)
    except MerakiAPIError as e:
        reporter.warn(f"Bulk add-to-network failed: {e}; falling back to per-device add")
        ok_set = set()
        for s in serials:
            try:
                client.claim_into_network(network_id, [s])
                reporter.ok(f"Added {s} to destination network")
                ok_set.add(s)
            except MerakiAPIError as e2:
                reporter.error(f"Add-to-network failed for {s}: {e2}")
        return ok_set


def wait_for_all_visible(
    client: MerakiClient,
    serials: List[str],
    dest_network_id: str,
    reporter: Reporter,
) -> set:
    """
    Poll the destination network until every given serial is visible.

    Single batched poll for the entire group: each attempt fetches the
    destination network's device list ONCE and removes any newly-seen serial
    from the pending set. This is dramatically faster than polling per device
    when migrating multiple devices at once.

    On exhausting CLAIM_RETRY_MAX_ATTEMPTS attempts, prompts the operator
    [R]etry another batch / [Q]uit and mark remaining serials FAIL.

    Returns the set of serials that became visible.
    """
    pending = set(serials)
    visible: set = set()
    if not pending:
        return visible

    while pending:
        for attempt in range(1, CLAIM_RETRY_MAX_ATTEMPTS + 1):
            reporter.info(
                f"Visibility attempt {attempt}/{CLAIM_RETRY_MAX_ATTEMPTS}: "
                f"{len(pending)} pending {sorted(pending)}"
            )
            try:
                live = client.list_network_devices(dest_network_id)
                live_serials = {d.get("serial") for d in live}
                newly_visible = pending & live_serials
                for s in newly_visible:
                    reporter.ok(f"{s} confirmed visible in destination network")
                visible |= newly_visible
                pending -= newly_visible
                if not pending:
                    return visible
                reporter.warn(
                    f"Still pending: {sorted(pending)}; waiting "
                    f"{CLAIM_RETRY_DELAY_SEC}s before next attempt"
                )
            except MerakiAPIError as e:
                reporter.warn(f"Visibility check error: {e} (will retry)")

            if attempt < CLAIM_RETRY_MAX_ATTEMPTS:
                time.sleep(CLAIM_RETRY_DELAY_SEC)

        elapsed_min = (CLAIM_RETRY_MAX_ATTEMPTS * CLAIM_RETRY_DELAY_SEC) // 60
        reporter.error(
            f"Exhausted {CLAIM_RETRY_MAX_ATTEMPTS} attempts "
            f"({elapsed_min} min); still pending: {sorted(pending)}"
        )
        choice = input(
            f"\n{len(pending)} device(s) still not visible after "
            f"{CLAIM_RETRY_MAX_ATTEMPTS} attempts ({elapsed_min} min). "
            f"[R]etry another {CLAIM_RETRY_MAX_ATTEMPTS} attempts / "
            f"[Q]uit and mark remaining FAIL? "
        ).strip().lower()
        if choice.startswith("r"):
            reporter.info(f"Operator chose to retry another {CLAIM_RETRY_MAX_ATTEMPTS} attempts")
            continue
        reporter.error(f"Operator chose to abandon: {sorted(pending)}")
        return visible


# =============================================================================
# Email
# =============================================================================

def _esc(s: str) -> str:
    """Escape angle brackets so log lines render as text in HTML."""
    return s.replace("<", "&lt;").replace(">", "&gt;")


def _email_chrome_open(title: str) -> str:
    return f"""<!DOCTYPE html>
<html><body style="font-family:Arial,sans-serif;color:#202124;margin:0;padding:0;background:#fafafa">
<div style="max-width:900px;margin:0 auto;background:#fff;border:1px solid #e0e0e0">
  <div style="background:#1a73e8;color:#fff;padding:16px 20px">
    <h2 style="margin:0">{title}</h2>
    <div style="font-size:13px;opacity:0.9">Run timestamp: {RUN_TS.strftime('%Y-%m-%d %H:%M:%S')}</div>
  </div>
  <div style="padding:20px">
"""


def _email_chrome_close() -> str:
    hostname = socket.gethostname()
    return f"""
  </div>
  <div style="background:#f1f3f4;color:#5f6368;font-size:11px;padding:12px 20px;border-top:1px solid #e0e0e0">
    Automated message &mdash; please do not reply.<br>
    Generated by Meraki Device Migration Tool v{VERSION} on host <code>{hostname}</code>
    at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}.
  </div>
</div>
</body></html>"""


def build_backup_email_html(
    state: Dict[str, Dict[str, Any]],
    reporter: Reporter,
    src_org_name: str,
    dest_org_name: str,
    dest_network_name: str,
) -> Tuple[str, str]:
    """
    Email sent at the END of Phase 1.

    Carries the captured device-level configuration backups (combined +
    per-device JSON attachments) so the operator has a copy before the
    cross-org move begins. Body lists the devices that were backed up and
    notes that a summary email will follow.
    """
    rows_html = []
    for serial, st in state.items():
        backup_status = "BACKED_UP" if st["status"] == "BACKED_UP" else "BACKUP FAILED"
        color = "#1e8e3e" if backup_status == "BACKED_UP" else "#d93025"
        rows_html.append(
            "<tr>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;font-family:monospace'>{serial}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{st.get('model','')}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{src_org_name}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;color:{color};font-weight:bold'>{backup_status}</td>"
            "</tr>"
        )

    per_device_blocks = []
    for serial, lines in reporter.device_lines.items():
        log_html = "<br>".join(_esc(l) for l in lines)
        per_device_blocks.append(
            f"<h3 style='margin-top:24px;color:#1a73e8'>Device {serial} &mdash; Backup Log</h3>"
            "<pre style='background:#f5f5f5;border:1px solid #e0e0e0;padding:10px;"
            "font-family:Consolas,Monaco,monospace;font-size:12px;white-space:pre-wrap'>"
            f"{log_html}</pre>"
        )

    setup_log_html = "<br>".join(_esc(l) for l in reporter.global_lines)

    html = _email_chrome_open("Meraki Device Migration &mdash; Pre-Migration Backup") + f"""
    <p>Hello,</p>
    <p>The Meraki Device Migration Tool has captured pre-migration device-level
    configuration backups for the devices listed below. The migration is now
    proceeding to the cross-organization move phase. A separate summary email
    will follow upon completion of the run.</p>

    <p><b>Source organization:</b> {src_org_name}<br>
       <b>Destination organization:</b> {dest_org_name}<br>
       <b>Destination network:</b> {dest_network_name}</p>

    <h3 style="color:#1a73e8">Backup Status</h3>
    <table style="border-collapse:collapse;width:100%;font-size:13px">
      <thead style="background:#f1f3f4">
        <tr>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Serial</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Model</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Source Org</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Backup Status</th>
        </tr>
      </thead>
      <tbody>{''.join(rows_html)}</tbody>
    </table>

    <h3 style="color:#1a73e8;margin-top:24px">Setup &amp; Phase 1 Log</h3>
    <pre style="background:#f5f5f5;border:1px solid #e0e0e0;padding:10px;
    font-family:Consolas,Monaco,monospace;font-size:12px;white-space:pre-wrap">{setup_log_html}</pre>

    {''.join(per_device_blocks)}

    <p style="margin-top:24px">The captured backup JSON files are attached to this email.
    A combined <code>combined_backup.json</code> contains all devices in this run, and
    each device has its own <code>&lt;serial&gt;_backup.json</code>. Should manual
    restoration ever be required, these files are the authoritative source.</p>

    <p>Regards,<br><b>Meraki Device Migration Tool</b></p>
""" + _email_chrome_close()

    plain_lines = [
        "Meraki Device Migration - Pre-Migration Backup",
        f"Run timestamp: {RUN_TS.strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        f"Source organization     : {src_org_name}",
        f"Destination organization: {dest_org_name}",
        f"Destination network     : {dest_network_name}",
        "",
        "Backup Status:",
    ]
    for serial, st in state.items():
        backup_status = "BACKED_UP" if st["status"] == "BACKED_UP" else "BACKUP FAILED"
        plain_lines.append(
            f"  {serial}  {st.get('model',''):<10}  {src_org_name}  [{backup_status}]"
        )
    plain_lines += ["", "Setup & Phase 1 Log:"] + reporter.global_lines
    for serial, lines in reporter.device_lines.items():
        plain_lines += ["", f"-- Device {serial} (backup log) --"] + lines
    plain_lines += [
        "",
        "Combined and per-device backup JSON files are attached.",
        "",
        f"Automated message generated by Meraki Device Migration Tool v{VERSION}.",
    ]
    return html, "\n".join(plain_lines)


def build_summary_email_html(
    summary: List[Dict[str, Any]],
    reporter: Reporter,
    src_org_name: str,
    dest_org_name: str,
    dest_network_name: str,
    stats: Dict[str, Any],
) -> Tuple[str, str]:
    """
    Email sent at the END of the run.

    Carries overall statistics, the final per-device status table with PASS /
    PARTIAL / FAIL outcomes, the setup + bulk-move log, and the per-device
    restore + validation logs. No JSON attachments — those went out with the
    Phase 1 email.
    """
    status_color = {
        "PASS":    "#1e8e3e",
        "PARTIAL": "#f9ab00",
        "FAIL":    "#d93025",
        "SKIPPED": "#5f6368",
    }

    # Statistics block
    stats_rows = "".join(
        f"<tr><td style='padding:4px 12px;border:1px solid #ddd'><b>{k}</b></td>"
        f"<td style='padding:4px 12px;border:1px solid #ddd'>{v}</td></tr>"
        for k, v in stats.items()
    )

    rows_html = []
    for row in summary:
        color = status_color.get(row["status"], "#5f6368")
        rows_html.append(
            "<tr>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;font-family:monospace'>{row['serial']}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{row.get('model','')}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{src_org_name}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{dest_org_name}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{dest_network_name}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;color:{color};font-weight:bold'>{row['status']}</td>"
            "</tr>"
        )

    per_device_blocks = []
    for serial, lines in reporter.device_lines.items():
        diffs = next((s.get("diffs", []) for s in summary if s["serial"] == serial), [])
        diff_html = ""
        if diffs:
            diff_html = (
                "<div style='margin-top:6px;color:#5f6368'><b>Notes / validation differences:</b><ul>"
                + "".join(f"<li><code>{_esc(str(d))}</code></li>" for d in diffs)
                + "</ul></div>"
            )
        log_html = "<br>".join(_esc(l) for l in lines)
        per_device_blocks.append(
            f"<h3 style='margin-top:24px;color:#1a73e8'>Device {serial} &mdash; Full Log</h3>"
            "<pre style='background:#f5f5f5;border:1px solid #e0e0e0;padding:10px;"
            "font-family:Consolas,Monaco,monospace;font-size:12px;white-space:pre-wrap'>"
            f"{log_html}</pre>{diff_html}"
        )

    setup_log_html = "<br>".join(_esc(l) for l in reporter.global_lines)

    html = _email_chrome_open("Meraki Device Migration &mdash; Run Summary") + f"""
    <p>Hello,</p>
    <p>The Meraki Device Migration Tool has completed the run started at
    {RUN_TS.strftime('%Y-%m-%d %H:%M:%S')}. Overall statistics and per-device
    results are below. The pre-migration backup files were sent in a separate
    email at the end of Phase 1.</p>

    <h3 style="color:#1a73e8">Run Statistics</h3>
    <table style="border-collapse:collapse;font-size:13px">
      <tbody>{stats_rows}</tbody>
    </table>

    <h3 style="color:#1a73e8;margin-top:24px">Per-Device Result</h3>
    <table style="border-collapse:collapse;width:100%;font-size:13px">
      <thead style="background:#f1f3f4">
        <tr>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Serial</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Model</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Source Org</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Dest Org</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Dest Network</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Status</th>
        </tr>
      </thead>
      <tbody>{''.join(rows_html)}</tbody>
    </table>

    <h3 style="color:#1a73e8;margin-top:24px">Setup &amp; Bulk Move Log</h3>
    <pre style="background:#f5f5f5;border:1px solid #e0e0e0;padding:10px;
    font-family:Consolas,Monaco,monospace;font-size:12px;white-space:pre-wrap">{setup_log_html}</pre>

    {''.join(per_device_blocks)}

    <p>Regards,<br><b>Meraki Device Migration Tool</b></p>
""" + _email_chrome_close()

    plain_lines = [
        "Meraki Device Migration - Run Summary",
        f"Run timestamp: {RUN_TS.strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "Run Statistics:",
    ]
    for k, v in stats.items():
        plain_lines.append(f"  {k:<28}: {v}")
    plain_lines += ["", "Per-Device Result:"]
    for row in summary:
        plain_lines.append(
            f"  {row['serial']}  {row.get('model',''):<10}  "
            f"{src_org_name} -> {dest_org_name} / {dest_network_name}  [{row['status']}]"
        )
    plain_lines += ["", "Setup & Bulk Move Log:"] + reporter.global_lines
    for serial, lines in reporter.device_lines.items():
        plain_lines += ["", f"-- Device {serial} --"] + lines
    plain_lines += [
        "",
        f"Automated message generated by Meraki Device Migration Tool v{VERSION}.",
    ]
    return html, "\n".join(plain_lines)



# =============================================================================
# Excel migration report builder
# =============================================================================

def build_migration_excel(
    state: Dict[str, Dict[str, Any]],
    src_org_name: str,
    dest_org_name: str,
    dest_network_name: str,
) -> Optional[Path]:
    """
    Build an Excel workbook with one sheet per device (named by hostname/serial).
    Each sheet has two tables side-by-side: BEFORE (backed-up config) and
    AFTER (live config from destination org) for common fields and switch ports.
    Returns the Path to the saved file, or None if openpyxl is unavailable.
    """
    if not XLSX_AVAILABLE:
        return None

    wb = Workbook()
    wb.remove(wb.active)  # remove default blank sheet

    # --- Styles ---
    HDR_BEFORE = PatternFill("solid", fgColor="1F4E79")   # dark blue
    HDR_AFTER  = PatternFill("solid", fgColor="375623")   # dark green
    HDR_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    PASS_FILL  = PatternFill("solid", fgColor="C6EFCE")
    FAIL_FILL  = PatternFill("solid", fgColor="FFC7CE")
    WARN_FILL  = PatternFill("solid", fgColor="FFEB9C")
    SKIP_FILL  = PatternFill("solid", fgColor="D9D9D9")  # grey for SKIPPED
    LABEL_FONT = Font(name="Calibri", bold=True, size=10)
    DATA_FONT  = Font(name="Calibri", size=10)
    TITLE_FONT = Font(name="Calibri", bold=True, size=12)
    thin = Side(style="thin", color="BFBFBF")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    RIGHT  = Alignment(horizontal="right",  vertical="center")

    def _cell(ws, row, col, value="", fill=None, font=None, align=None, border=None, fmt=None):
        c = ws.cell(row=row, column=col, value=value)
        if fill:   c.fill   = fill
        if font:   c.font   = font
        if align:  c.alignment = align
        if border: c.border = border
        if fmt:    c.number_format = fmt
        return c

    def _hdr_row(ws, row, cols, labels, fill):
        for col, label in zip(cols, labels):
            _cell(ws, row, col, label, fill=fill, font=HDR_FONT, align=CENTER, border=BORDER)

    for serial, st in state.items():
        backup = st.get("backup") or {}
        status = st.get("status", "FAIL")
        model  = st.get("model", "")
        common_before = backup.get("common") or {}
        ports_before  = backup.get("switch_ports") or []

        # Sheet name: use device name if available, else serial (max 31 chars)
        sheet_name = (common_before.get("name") or serial)[:31]
        # Sanitise illegal Excel sheet name chars
        for ch in r'\/?*[]':
            sheet_name = sheet_name.replace(ch, "_")
        ws = wb.create_sheet(title=sheet_name)
        ws.column_dimensions["A"].width = 3  # left margin

        # ── Title row ──
        ws.merge_cells("B1:N1")
        _cell(ws, 1, 2,
              f"Migration Report  |  {serial}  ({model})  |  "
              f"{src_org_name}  →  {dest_org_name}  /  {dest_network_name}",
              font=TITLE_FONT, align=LEFT)
        ws.row_dimensions[1].height = 22

        # ── Status badge ──
        status_fill = (
            PASS_FILL if status == "PASS" else
            WARN_FILL if status == "PARTIAL" else
            SKIP_FILL if status == "SKIPPED" else
            FAIL_FILL
        )
        ws.merge_cells("B2:N2")
        _cell(ws, 2, 2, f"Status: {status}  |  Run: {RUN_TS.strftime('%Y-%m-%d %H:%M')}",
              fill=status_fill, font=LABEL_FONT, align=LEFT, border=BORDER)
        ws.row_dimensions[2].height = 18

        row = 4  # content starts at row 4

        # ══════════════════════════════════════════════
        # SECTION 1 — Common device fields
        # ══════════════════════════════════════════════
        ws.merge_cells(f"B{row}:N{row}")
        _cell(ws, row, 2, "COMMON DEVICE FIELDS", font=LABEL_FONT, align=LEFT)
        ws.row_dimensions[row].height = 16
        row += 1

        common_headers_before = ["Field", "BEFORE Value"]
        common_headers_after  = ["Field", "AFTER Value"]
        _hdr_row(ws, row, [2, 3],    common_headers_before, HDR_BEFORE)
        _hdr_row(ws, row, [5, 6],    common_headers_after,  HDR_AFTER)
        ws.row_dimensions[row].height = 18
        row += 1

        diffs = st.get("diffs") or []
        diff_fields = {d.split(":")[0].strip() for d in diffs if ":" in d}

        for field in COMMON_DEVICE_FIELDS:
            before_val = common_before.get(field, "")
            # after value: read from diffs if FAIL/PARTIAL, else same as before (PASS)
            after_val = before_val
            if status in ("PARTIAL", "FAIL"):
                for d in diffs:
                    if d.startswith(f"{field}:"):
                        m = re.search(r"got (.+)$", d)
                        if m:
                            after_val = m.group(1).strip().strip("'\"")
                        break

            highlight = FAIL_FILL if field in diff_fields else None
            _cell(ws, row, 2, field,       font=LABEL_FONT, align=LEFT,  border=BORDER)
            _cell(ws, row, 3, str(before_val) if before_val is not None else "",
                  fill=highlight, font=DATA_FONT, align=LEFT, border=BORDER)
            _cell(ws, row, 5, field,       font=LABEL_FONT, align=LEFT,  border=BORDER)
            _cell(ws, row, 6, str(after_val) if after_val is not None else "",
                  fill=highlight, font=DATA_FONT, align=LEFT, border=BORDER)
            ws.row_dimensions[row].height = 15
            row += 1

        row += 1  # blank separator

        # ══════════════════════════════════════════════
        # SECTION 2 — Switch ports (MS only)
        # ══════════════════════════════════════════════
        if ports_before:
            ws.merge_cells(f"B{row}:N{row}")
            _cell(ws, row, 2, "SWITCH PORT CONFIGURATIONS", font=LABEL_FONT, align=LEFT)
            ws.row_dimensions[row].height = 16
            row += 1

            port_fields = ["portId", "name", "enabled", "type", "vlan", "voiceVlan",
                           "allowedVlans", "poeEnabled", "isolationEnabled",
                           "rstpEnabled", "stpGuard", "linkNegotiation", "accessPolicyType"]

            before_cols = list(range(2, 2 + len(port_fields)))
            after_cols  = list(range(2 + len(port_fields) + 1, 2 + len(port_fields) + 1 + len(port_fields)))

            _hdr_row(ws, row, before_cols, [f"BEFORE {f}" for f in port_fields], HDR_BEFORE)
            _hdr_row(ws, row, after_cols,  [f"AFTER {f}"  for f in port_fields], HDR_AFTER)
            ws.row_dimensions[row].height = 30
            row += 1

            # build after-port lookup from diffs
            after_port_map: Dict[str, Dict[str, str]] = {}
            for d in diffs:
                m = re.match(r"port (\S+)\.(\S+): expected .+, got (.+)$", d)
                if m:
                    pid, fld, val = m.group(1), m.group(2), m.group(3).strip().strip("'\"")
                    after_port_map.setdefault(pid, {})[fld] = val

            for port in ports_before:
                pid = str(port.get("portId", ""))
                port_diffs = after_port_map.get(pid, {})
                for ci, field in enumerate(port_fields):
                    b_val = port.get(field, "")
                    a_val = port_diffs.get(field, b_val)  # if no diff, same as before
                    highlight = FAIL_FILL if field in port_diffs else None
                    _cell(ws, row, before_cols[ci], str(b_val) if b_val is not None else "",
                          font=DATA_FONT, align=LEFT, border=BORDER)
                    _cell(ws, row, after_cols[ci],  str(a_val) if a_val is not None else "",
                          fill=highlight, font=DATA_FONT, align=LEFT, border=BORDER)
                ws.row_dimensions[row].height = 15
                row += 1

        # ── Column widths ──
        col_widths = {2: 22, 3: 28, 5: 22, 6: 28}
        for col, w in col_widths.items():
            ws.column_dimensions[get_column_letter(col)].width = w
        # auto-width for port columns
        if ports_before:
            for ci in range(len(port_fields)):
                ws.column_dimensions[get_column_letter(before_cols[ci])].width = 18
                ws.column_dimensions[get_column_letter(after_cols[ci])].width  = 18

        ws.freeze_panes = "B5"

    if not wb.sheetnames:
        return None

    xlsx_path = BACKUP_DIR / "migration_report.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path

def _total_attachment_bytes(paths: List[Path]) -> int:
    """Sum on-disk size of all existing attachment files."""
    return sum(p.stat().st_size for p in paths if p.exists())


def _zip_attachments(paths: List[Path], zip_basename: str) -> Optional[Path]:
    """
    Compress all existing attachments into a single ZIP file under BACKUP_DIR.

    Returns the Path to the zip (which itself becomes the new lone attachment)
    or None if there is nothing to zip.
    """
    existing = [p for p in paths if p.exists()]
    if not existing:
        return None
    zip_path = BACKUP_DIR / f"{zip_basename}.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for p in existing:
            zf.write(p, arcname=p.name)
    return zip_path


def send_email(
    receiver: str,
    cc: str,
    bcc: str,
    subject: str,
    html_body: str,
    text_body: str,
    attachments: List[Path],
    reporter: Reporter,
    zip_basename: str = "attachments",
) -> None:
    # --- Attachment size safety: if total > limit, zip into one archive ---
    if attachments:
        total = _total_attachment_bytes(attachments)
        if total > MAX_EMAIL_ATTACHMENT_SIZE:
            reporter.warn(
                f"Attachments total {total / (1024*1024):.2f} MB exceeds "
                f"{MAX_EMAIL_ATTACHMENT_SIZE_MB} MB limit; zipping into one archive..."
            )
            zip_path = _zip_attachments(attachments, zip_basename)
            if zip_path:
                zip_mb = zip_path.stat().st_size / (1024 * 1024)
                if zip_path.stat().st_size <= MAX_EMAIL_ATTACHMENT_SIZE:
                    reporter.ok(
                        f"Zipped attachments to {zip_path.name} ({zip_mb:.2f} MB)"
                    )
                else:
                    reporter.warn(
                        f"Zipped size {zip_mb:.2f} MB still exceeds "
                        f"{MAX_EMAIL_ATTACHMENT_SIZE_MB} MB limit; attempting send anyway"
                    )
                attachments = [zip_path]
            else:
                reporter.warn("Zipping produced no archive; sending email without attachments")
                attachments = []

    msg = MIMEMultipart("mixed")
    msg["From"] = f"{MAIL_CONFIG['sender_name']} <{MAIL_CONFIG['sender']}>"
    msg["To"] = receiver
    if cc:
        msg["Cc"] = cc
    msg["Subject"] = subject

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(text_body, "plain", "utf-8"))
    alt.attach(MIMEText(html_body, "html", "utf-8"))
    msg.attach(alt)

    for path in attachments:
        if not path.exists():
            continue
        with open(path, "rb") as f:
            part = MIMEApplication(f.read(), Name=path.name)
        part["Content-Disposition"] = f'attachment; filename="{path.name}"'
        msg.attach(part)

    recipients = [receiver]
    if cc:
        recipients += [c.strip() for c in cc.split(",") if c.strip()]
    if bcc:
        recipients += [b.strip() for b in bcc.split(",") if b.strip()]

    reporter.info(
        f"Connecting to SMTP relay {MAIL_CONFIG['smtp_server']}:{MAIL_CONFIG['smtp_port']}..."
    )
    with smtplib.SMTP(MAIL_CONFIG["smtp_server"], MAIL_CONFIG["smtp_port"], timeout=30) as smtp:
        smtp.sendmail(MAIL_CONFIG["sender"], recipients, msg.as_string())
    reporter.ok(f"Email sent to {receiver}" + (f" (cc: {cc})" if cc else ""))


# =============================================================================
# Interactive prompts
# =============================================================================

def prompt_yes_no(question: str, default_no: bool = True) -> bool:
    suffix = "[y/N]" if default_no else "[Y/n]"
    ans = input(f"{question} {suffix}: ").strip().lower()
    if not ans:
        return not default_no
    return ans.startswith("y")


def prompt_email(label: str, allow_blank: bool = False) -> str:
    while True:
        val = input(f"{label}: ").strip()
        if allow_blank and not val:
            return ""
        if EMAIL_RE.match(val):
            return val
        # allow comma-separated for cc/bcc
        if allow_blank and "," in val:
            parts = [p.strip() for p in val.split(",") if p.strip()]
            if all(EMAIL_RE.match(p) for p in parts):
                return val
        print(f"  {C.YELLOW}Invalid email format, try again.{C.RESET}")


def prompt_serials() -> List[str]:
    """
    Collect serials via paste. User pastes a block (one per line) and presses
    ENTER on a blank line to finish. No per-line prompt prefix, so paste flows
    through the terminal without visual interruption.
    """
    print(f"\n{C.BOLD}Device serial(s) to migrate{C.RESET}")
    print("  Paste ALL serial numbers below (one per line),")
    print("  then press ENTER on a blank line to finish.")
    print(f"  Example: {C.GRAY}Q2HP-XXXX-YYYY{C.RESET}")
    print()

    raw_lines: List[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "":
            if raw_lines:
                break
            print(f"{C.YELLOW}At least one serial required. Paste serials, then ENTER on blank line.{C.RESET}")
            continue
        raw_lines.append(line.strip().upper())

    seen = set()
    serials: List[str] = []
    bad: List[str] = []
    for s in raw_lines:
        if s in seen:
            continue
        seen.add(s)
        serials.append(s)
        if not re.match(r"^[A-Z0-9]{4}-[A-Z0-9]{4}-[A-Z0-9]{4}$", s):
            bad.append(s)

    print(f"  {C.GREEN}Captured {len(serials)} unique serial(s).{C.RESET}")
    if bad:
        print(f"  {C.YELLOW}Format warning (expected XXXX-XXXX-XXXX) for: {', '.join(bad)}{C.RESET}")
    return serials


def prompt_org_choice(orgs: List[Dict[str, Any]], label: str) -> Dict[str, Any]:
    print(f"\n{C.BOLD}Select {label} organization{C.RESET}")
    for i, org in enumerate(orgs, 1):
        print(f"  {i:>3}. {org['name']}  {C.GRAY}(id={org['id']}){C.RESET}")
    while True:
        ans = input(f"Enter number for {label} org: ").strip()
        if ans.isdigit() and 1 <= int(ans) <= len(orgs):
            return orgs[int(ans) - 1]
        print(f"  {C.YELLOW}Enter a number 1..{len(orgs)}.{C.RESET}")


def prompt_dest_network(client: MerakiClient, dest_org_id: str) -> Dict[str, Any]:
    networks = client.list_networks(dest_org_id)
    if not networks:
        print(f"{C.RED}Destination org has no networks. Aborting.{C.RESET}")
        sys.exit(1)
    name_lookup = {n["name"].lower(): n for n in networks}

    for attempt in range(2):
        name = input(f"\nDestination network name (in destination org): ").strip()
        if name and name.lower() in name_lookup:
            return name_lookup[name.lower()]
        # Show suggestions
        if attempt == 0:
            print(f"{C.YELLOW}No network named {name!r} found in destination org.{C.RESET}")
            similar = [n["name"] for n in networks if name and name.lower() in n["name"].lower()]
            if similar:
                print(f"  Similar names: {', '.join(similar[:8])}")
            print(f"  Total networks in dest org: {len(networks)}. Try again.")
    print(f"{C.RED}Network name still does not match. Closing tool as designed.{C.RESET}")
    sys.exit(1)


# =============================================================================
# Phase orchestration
#
# Migration runs in FOUR phases:
#
#   Phase 0 (per device): pre-validation fact gathering (read-only).
#                         Detects stack-member switches -> marked SKIPPED.
#                         Flags ports that reference network/org-level
#                         access policies, port schedules, or adaptive policy
#                         groups (these will not migrate cleanly).
#   Phase 1 (per device): locate in source org + backup config + write JSON
#                         Runs for ALL eligible devices INCLUDING SKIPPED
#                         ones (we still want their backup on file).
#   Phase 2 (batched):    remove-from-net  ->  bulk release
#                                            ->  bulk claim into dest org
#                                            ->  bulk add to dest network
#                                            ->  single batched visibility wait
#                         Devices with state[s]["skip_reason"] set are
#                         excluded from the batch.
#   Phase 3 (per device): re-apply config + validate. Skips SKIPPED.
# =============================================================================

# --------------------------------------------------------------------------
# Phase 0 — Pre-validation
# --------------------------------------------------------------------------

def _fmt(v: Any) -> str:
    """Format a value for display, mapping None/empty to 'N/A'."""
    if v is None or v == "":
        return "N/A"
    return str(v)


def phase0_pre_validation(
    client: MerakiClient,
    serials: List[str],
    src_org: Dict[str, Any],
    state: Dict[str, Dict[str, Any]],
    reporter: Reporter,
) -> None:
    """
    Read-only pre-validation. Populates state[s]["pre_validation"] for every
    serial. Detects switch-stack membership -> state[s]["skip_reason"] is set
    (the device will still be backed up but will NOT be migrated). Devices
    that are not MS or MR are marked FAIL early.
    """
    reporter.header(f"Phase 0/3: Pre-Validation Fact Gathering ({len(serials)} device(s))")

    # Single batched call for online/offline status across the run.
    statuses_by_serial: Dict[str, Dict[str, Any]] = {}
    try:
        statuses = client.get_org_device_statuses(src_org["id"], serials=serials)
        for s in statuses:
            statuses_by_serial[s.get("serial", "")] = s
    except MerakiAPIError as e:
        reporter.warn(f"Could not fetch org device statuses (best-effort): {e}")

    # Cache stacks per network to avoid repeating calls when multiple
    # switches share a source network.
    stacks_by_network: Dict[str, List[Dict[str, Any]]] = {}
    # Cache network-name lookup
    networks_by_id: Dict[str, str] = {}

    for serial in serials:
        reporter.begin_device(serial)
        pv: Dict[str, Any] = {
            "status_online": None,
            "firmware": None,
            "last_reported_at": None,
            "current_network_id": None,
            "current_network_name": None,
            "address": None,
            "lat": None,
            "lng": None,
            "tags": None,
            "client_count_1h": None,
            "is_stack_member": False,
            "stack_name": None,
            "policy_concerns": [],  # list of {portId, field, value}
            # MS-specific
            "ms_port_total": None,
            "ms_port_summary": None,  # {access:N, trunk:N, disabled:N}
            "ms_voice_vlan_ports": 0,
            # MR-specific
            "mr_radio_summary": None,
            "mr_tags": None,
        }
        try:
            reporter.step(f"Gathering facts for {serial}")
            matches = client.list_org_devices(src_org["id"], serial=serial)
            if not matches:
                reporter.error(f"{serial} not found in {src_org['name']}")
                state[serial]["status"] = "FAIL"
                state[serial]["diffs"] = [f"Not found in source org {src_org['name']}"]
                state[serial]["pre_validation"] = pv
                continue

            dev = matches[0]
            model = dev.get("model", "")
            family = device_family(model)

            state[serial]["model"] = model
            state[serial]["src_net_id"] = dev.get("networkId")

            if family not in ("MS", "MR"):
                reporter.error(
                    f"{serial} is {model} ({family or 'unknown'} family) — "
                    f"this tool supports MS switches and MR APs only"
                )
                state[serial]["status"] = "FAIL"
                state[serial]["diffs"] = [
                    f"Unsupported device family {family or 'unknown'} for model {model}"
                ]
                state[serial]["pre_validation"] = pv
                continue

            pv["firmware"]            = dev.get("firmware")
            pv["current_network_id"]  = dev.get("networkId")
            pv["address"]             = dev.get("address")
            pv["lat"]                 = dev.get("lat")
            pv["lng"]                 = dev.get("lng")
            pv["tags"]                = dev.get("tags")

            status_rec = statuses_by_serial.get(serial)
            if status_rec:
                pv["status_online"] = status_rec.get("status") == "online"
                pv["last_reported_at"] = status_rec.get("lastReportedAt")

            # Resolve network name from cached list (cheap; one call per src network)
            if pv["current_network_id"] and pv["current_network_id"] not in networks_by_id:
                try:
                    nets = client.list_networks(src_org["id"])
                    for n in nets:
                        networks_by_id[n["id"]] = n["name"]
                except MerakiAPIError as e:
                    reporter.warn(f"Could not list networks for name resolution: {e}")
            pv["current_network_name"] = networks_by_id.get(pv["current_network_id"]) or pv["current_network_id"]

            # Connected clients (best-effort)
            try:
                clients = client.get_device_clients(serial, PRECHECK_CLIENT_TIMESPAN_SEC)
                pv["client_count_1h"] = len(clients) if isinstance(clients, list) else 0
            except MerakiAPIError as e:
                reporter.warn(f"Could not fetch clients for {serial}: {e}")

            # MS — stack membership + port summary + policy concerns
            if family == "MS":
                src_net = pv["current_network_id"]
                if src_net:
                    if src_net not in stacks_by_network:
                        try:
                            stacks_by_network[src_net] = client.list_switch_stacks(src_net)
                        except MerakiAPIError as e:
                            reporter.warn(f"Could not list switch stacks for net {src_net}: {e}")
                            stacks_by_network[src_net] = []
                    for stack in stacks_by_network[src_net]:
                        if serial in (stack.get("serials") or []):
                            pv["is_stack_member"] = True
                            pv["stack_name"] = stack.get("name") or "<unnamed>"
                            state[serial]["skip_reason"] = f"Stack member: {pv['stack_name']}"
                            reporter.warn(
                                f"{serial} is a member of switch stack '{pv['stack_name']}' — "
                                f"migration will be SKIPPED (backup will still be captured)"
                            )
                            break

                try:
                    ports = client.get_switch_ports(serial)
                    pv["ms_port_total"] = len(ports)
                    summary = {"access": 0, "trunk": 0, "disabled": 0}
                    for p in ports:
                        if p.get("enabled") is False:
                            summary["disabled"] += 1
                        elif p.get("type") == "trunk":
                            summary["trunk"] += 1
                        else:
                            summary["access"] += 1
                        if p.get("voiceVlan"):
                            pv["ms_voice_vlan_ports"] += 1
                        port_id = p.get("portId")
                        for fld in ("accessPolicyNumber", "portScheduleId", "adaptivePolicyGroupId"):
                            if p.get(fld) not in (None, "", 0):
                                pv["policy_concerns"].append({
                                    "portId": port_id,
                                    "field": fld,
                                    "value": p.get(fld),
                                })
                    pv["ms_port_summary"] = summary
                except MerakiAPIError as e:
                    reporter.warn(f"Could not fetch switch ports for {serial}: {e}")

            # MR — radio settings summary + tags
            if family == "MR":
                pv["mr_tags"] = dev.get("tags")
                try:
                    radio = client.get_wireless_radio_settings(serial)
                    if isinstance(radio, dict):
                        pv["mr_radio_summary"] = {
                            "rfProfileId":          radio.get("rfProfileId"),
                            "twoFourGhz_channel":  (radio.get("twoFourGhzSettings") or {}).get("channel"),
                            "twoFourGhz_power":    (radio.get("twoFourGhzSettings") or {}).get("targetPower"),
                            "fiveGhz_channel":     (radio.get("fiveGhzSettings") or {}).get("channel"),
                            "fiveGhz_channel_width": (radio.get("fiveGhzSettings") or {}).get("channelWidth"),
                            "fiveGhz_power":       (radio.get("fiveGhzSettings") or {}).get("targetPower"),
                        }
                except MerakiAPIError as e:
                    reporter.warn(f"Could not fetch radio settings for {serial}: {e}")

            online_str = "online" if pv["status_online"] else (
                "offline" if pv["status_online"] is False else "unknown"
            )
            reporter.ok(
                f"Pre-validation done for {serial} ({model}, {online_str}, "
                f"clients/1h={_fmt(pv['client_count_1h'])})"
            )
            if pv["policy_concerns"]:
                reporter.warn(
                    f"{serial} has {len(pv['policy_concerns'])} port(s) referencing "
                    f"access-policy / port-schedule / adaptive-policy IDs that will "
                    f"NOT migrate cleanly to the destination network"
                )

        except Exception as e:
            reporter.error(f"Pre-validation error for {serial}: {e}")
            state[serial]["status"] = "FAIL"
            state[serial]["diffs"] = [f"Pre-validation failed: {e}"]
        finally:
            state[serial]["pre_validation"] = pv
            reporter.end_device()


# --------------------------------------------------------------------------
# Pre-flight policy-concern banner (item B)
# --------------------------------------------------------------------------

def collect_policy_concerns(state: Dict[str, Dict[str, Any]]) -> List[Tuple[str, Dict[str, Any]]]:
    """Return [(serial, concern_dict), ...] for every flagged port across all devices."""
    out: List[Tuple[str, Dict[str, Any]]] = []
    for s, st in state.items():
        pv = st.get("pre_validation") or {}
        for c in (pv.get("policy_concerns") or []):
            out.append((s, c))
    return out


def confirm_policy_concerns(state: Dict[str, Dict[str, Any]]) -> bool:
    """
    If any device has policy-using ports, print a loud red warning and require
    an explicit Y/N from the operator. Returns True to proceed, False to abort.

    If no concerns, returns True immediately without prompting.
    """
    concerns = collect_policy_concerns(state)
    if not concerns:
        return True

    print(f"\n{C.RED}{C.BOLD}{'='*78}{C.RESET}")
    print(f"{C.RED}{C.BOLD}  WARNING — PORTS WITH NETWORK/ORG-LEVEL REFERENCES{C.RESET}")
    print(f"{C.RED}{C.BOLD}{'='*78}{C.RESET}")
    print(
        f"{C.YELLOW}The following ports reference IDs that exist in the SOURCE network/org\n"
        f"but will NOT exist in the destination. After migration these ports will\n"
        f"fall back to their default (no access policy, no schedule, no adaptive\n"
        f"policy group). This is a SILENT SECURITY REGRESSION if those policies\n"
        f"were enforcing 802.1X, MAC-auth, sticky-MAC, or similar.{C.RESET}\n"
    )
    # Group by serial for readable output
    by_serial: Dict[str, List[Dict[str, Any]]] = {}
    for s, c in concerns:
        by_serial.setdefault(s, []).append(c)
    for s, items in by_serial.items():
        print(f"{C.BOLD}  {s}{C.RESET}  ({len(items)} affected port(s))")
        for c in items[:10]:
            print(f"    port {c['portId']:>3} :: {c['field']} = {c['value']}")
        if len(items) > 10:
            print(f"    ... and {len(items) - 10} more")
    print(f"\n{C.RED}{C.BOLD}{'='*78}{C.RESET}")
    return prompt_yes_no("Proceed with migration ANYWAY despite the policy regressions above?")


# --------------------------------------------------------------------------
# Pre-check email builder
# --------------------------------------------------------------------------

def build_precheck_email_html(
    state: Dict[str, Dict[str, Any]],
    reporter: Reporter,
    src_org_name: str,
    dest_org_name: str,
    dest_network_name: str,
) -> Tuple[str, str]:
    """
    Pre-validation email sent BEFORE the operator confirms the migration.
    Contains the pre-flight facts gathered in Phase 0 so the operator can
    review on email/phone before committing to the destructive operation.
    """
    total_concerns = 0
    total_stack_skips = 0
    rows = []
    for serial, st in state.items():
        pv = st.get("pre_validation") or {}
        model = st.get("model", "")
        online = pv.get("status_online")
        online_str = "Online" if online else ("Offline" if online is False else "Unknown")
        online_color = "#1e8e3e" if online else ("#d93025" if online is False else "#5f6368")
        concerns = pv.get("policy_concerns") or []
        total_concerns += len(concerns)
        is_stack = pv.get("is_stack_member")
        if is_stack:
            total_stack_skips += 1
        decision = "SKIP (stack)" if is_stack else ("MIGRATE" if st["status"] == "PENDING" else st["status"])
        decision_color = "#f9ab00" if is_stack else ("#1e8e3e" if decision == "MIGRATE" else "#d93025")
        rows.append(
            "<tr>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;font-family:monospace'>{serial}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{model}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;color:{online_color};font-weight:bold'>{online_str}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{_fmt(pv.get('firmware'))}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd'>{_fmt(pv.get('current_network_name'))}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;text-align:right'>{_fmt(pv.get('client_count_1h'))}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;text-align:right'>{len(concerns)}</td>"
            f"<td style='padding:6px 10px;border:1px solid #ddd;color:{decision_color};font-weight:bold'>{decision}</td>"
            "</tr>"
        )

    # Per-device detail blocks
    detail_blocks = []
    for serial, st in state.items():
        pv = st.get("pre_validation") or {}
        model = st.get("model", "")
        family = device_family(model)
        lines: List[str] = []
        lines.append(f"<b>Model:</b> {_fmt(model)}")
        lines.append(f"<b>Firmware:</b> {_fmt(pv.get('firmware'))}")
        lines.append(f"<b>Status:</b> {'online' if pv.get('status_online') else ('offline' if pv.get('status_online') is False else 'unknown')}")
        lines.append(f"<b>Last reported:</b> {_fmt(pv.get('last_reported_at'))}")
        lines.append(f"<b>Current network:</b> {_fmt(pv.get('current_network_name'))}")
        lines.append(f"<b>Address:</b> {_fmt(pv.get('address'))}")
        lines.append(f"<b>Lat / Lng:</b> {_fmt(pv.get('lat'))}  /  {_fmt(pv.get('lng'))}")
        lines.append(f"<b>Tags:</b> {_fmt(pv.get('tags'))}")
        lines.append(f"<b>Clients (last 1h):</b> {_fmt(pv.get('client_count_1h'))}")

        if family == "MS":
            lines.append(f"<b>Stack member:</b> {'YES (' + (pv.get('stack_name') or '<unnamed>') + ')' if pv.get('is_stack_member') else 'no'}")
            psum = pv.get("ms_port_summary") or {}
            lines.append(
                f"<b>Ports:</b> total={_fmt(pv.get('ms_port_total'))} "
                f"(access={_fmt(psum.get('access'))}, trunk={_fmt(psum.get('trunk'))}, "
                f"disabled={_fmt(psum.get('disabled'))})"
            )
            lines.append(f"<b>Ports with voice VLAN:</b> {_fmt(pv.get('ms_voice_vlan_ports'))}")

            concerns = pv.get("policy_concerns") or []
            if concerns:
                items_html = "".join(
                    f"<li><code>port {c['portId']} :: {c['field']} = {c['value']}</code></li>"
                    for c in concerns[:50]
                )
                lines.append(
                    f"<b style='color:#d93025'>Policy concerns ({len(concerns)} port(s)):</b>"
                    f"<ul style='margin:4px 0 0 16px'>{items_html}"
                    + (f"<li>... and {len(concerns) - 50} more</li>" if len(concerns) > 50 else "")
                    + "</ul>"
                )

        if family == "MR":
            r = pv.get("mr_radio_summary") or {}
            lines.append(
                f"<b>Radio (2.4 GHz):</b> ch={_fmt(r.get('twoFourGhz_channel'))}, "
                f"power={_fmt(r.get('twoFourGhz_power'))}"
            )
            lines.append(
                f"<b>Radio (5 GHz):</b> ch={_fmt(r.get('fiveGhz_channel'))}, "
                f"width={_fmt(r.get('fiveGhz_channel_width'))}, power={_fmt(r.get('fiveGhz_power'))}"
            )
            lines.append(f"<b>RF Profile ID:</b> {_fmt(r.get('rfProfileId'))}")

        detail_blocks.append(
            f"<h3 style='margin-top:24px;color:#1a73e8'>Device {serial}</h3>"
            f"<div style='background:#f5f5f5;border:1px solid #e0e0e0;padding:10px;"
            f"font-family:Consolas,Monaco,monospace;font-size:12px;line-height:1.6'>"
            + "<br>".join(lines)
            + "</div>"
        )

    html = _email_chrome_open("Meraki Device Migration &mdash; Pre-Validation") + f"""
    <p>Hello,</p>
    <p>The Meraki Device Migration Tool has gathered pre-validation facts about the
    devices selected for migration. <b>No destructive action has been taken yet.</b>
    Please review the table below and the per-device detail blocks. The operator
    will be prompted in the terminal to confirm before the migration proceeds.</p>

    <p><b>Source organization:</b> {src_org_name}<br>
       <b>Destination organization:</b> {dest_org_name}<br>
       <b>Destination network:</b> {dest_network_name}</p>

    <p><b>Total devices:</b> {len(state)} &nbsp;|&nbsp;
       <b style="color:#f9ab00">Will SKIP (stack members):</b> {total_stack_skips} &nbsp;|&nbsp;
       <b style="color:#d93025">Ports with policy concerns:</b> {total_concerns}</p>

    <h3 style="color:#1a73e8">Per-Device Snapshot</h3>
    <table style="border-collapse:collapse;width:100%;font-size:13px">
      <thead style="background:#f1f3f4">
        <tr>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Serial</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Model</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Status</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Firmware</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Current Network</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:right">Clients (1h)</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:right">Policy Concerns</th>
          <th style="padding:6px 10px;border:1px solid #ddd;text-align:left">Decision</th>
        </tr>
      </thead>
      <tbody>{''.join(rows)}</tbody>
    </table>

    {''.join(detail_blocks)}

    <p style="margin-top:24px">If anything above looks wrong, decline the
    confirmation prompt in the operator terminal &mdash; nothing has been changed yet.</p>

    <p>Regards,<br><b>Meraki Device Migration Tool</b></p>
""" + _email_chrome_close()

    # Plain-text fallback
    plain: List[str] = [
        "Meraki Device Migration - Pre-Validation",
        f"Run timestamp: {RUN_TS.strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        f"Source organization     : {src_org_name}",
        f"Destination organization: {dest_org_name}",
        f"Destination network     : {dest_network_name}",
        "",
        f"Total devices: {len(state)} | Stack-member skips: {total_stack_skips} | Policy concerns: {total_concerns}",
        "",
        "Per-Device Snapshot:",
    ]
    for serial, st in state.items():
        pv = st.get("pre_validation") or {}
        model = st.get("model", "")
        online_str = "online" if pv.get("status_online") else ("offline" if pv.get("status_online") is False else "unknown")
        is_stack = pv.get("is_stack_member")
        decision = "SKIP(stack)" if is_stack else ("MIGRATE" if st["status"] == "PENDING" else st["status"])
        plain.append(
            f"  {serial}  {model:<10}  {online_str:<8}  "
            f"clients/1h={_fmt(pv.get('client_count_1h'))}  "
            f"concerns={len(pv.get('policy_concerns') or [])}  "
            f"[{decision}]"
        )
    plain += [
        "",
        "No destructive action has occurred yet. The operator must confirm at the terminal prompt.",
        "",
        f"Automated message generated by Meraki Device Migration Tool v{VERSION}.",
    ]
    return html, "\n".join(plain)


def phase1_locate_and_backup(
    client: MerakiClient,
    serials: List[str],
    src_org: Dict[str, Any],
    state: Dict[str, Dict[str, Any]],
    reporter: Reporter,
) -> None:
    """
    Backup every device that survived Phase 0 (status == PENDING).
    Stack-member skips also flow through here — we always capture their backup,
    we just won't migrate them in Phase 2.
    """
    eligible = [s for s, st in state.items() if st["status"] == "PENDING"]
    reporter.header(f"Phase 1/3: Locate & Backup ({len(eligible)} device(s))")
    if not eligible:
        reporter.warn("No devices eligible for backup (all marked FAIL in Phase 0).")
        return

    for serial in eligible:
        reporter.begin_device(serial)
        try:
            # Model + src_net_id were already resolved in Phase 0; only re-fetch
            # if Phase 0 didn't populate them (shouldn't happen in normal flow).
            if not state[serial].get("model"):
                reporter.step(f"Locating {serial} in source org")
                matches = client.list_org_devices(src_org["id"], serial=serial)
                if not matches:
                    reporter.error(f"{serial} not found in {src_org['name']}")
                    state[serial]["status"] = "FAIL"
                    state[serial]["diffs"] = [f"Not found in source org {src_org['name']}"]
                    continue
                dev = matches[0]
                state[serial]["model"] = dev.get("model", "")
                state[serial]["src_net_id"] = dev.get("networkId")

            reporter.ok(
                f"Backing up {serial} ({state[serial]['model']}); "
                f"src network id={state[serial]['src_net_id'] or 'NONE'}"
            )

            reporter.step(f"Backing up device-level config for {serial}")
            backup = backup_device_config(client, serial, state[serial]["model"], reporter)
            backup_path = BACKUP_DIR / f"{serial}_backup.json"
            backup_path.write_text(json.dumps(backup, indent=2, default=str))
            state[serial]["backup"] = backup
            state[serial]["backup_path"] = str(backup_path)
            state[serial]["status"] = "BACKED_UP"
            reporter.ok(f"Backup written to {backup_path}")

            if state[serial].get("skip_reason"):
                reporter.warn(
                    f"Backup captured for {serial} but migration will be skipped "
                    f"(reason: {state[serial]['skip_reason']})"
                )

        except MerakiAPIError as e:
            reporter.error(f"API error during backup of {serial}: {e}")
            state[serial]["status"] = "FAIL"
            state[serial]["diffs"] = [f"Backup failed: {e}"]
        except Exception as e:
            reporter.error(f"Unexpected error during backup of {serial}: {e}")
            state[serial]["status"] = "FAIL"
            state[serial]["diffs"] = [f"Backup failed: {e}"]
        finally:
            reporter.end_device()


def phase2_bulk_move(
    client: MerakiClient,
    state: Dict[str, Dict[str, Any]],
    src_org: Dict[str, Any],
    dest_org: Dict[str, Any],
    dest_network: Dict[str, Any],
    reporter: Reporter,
) -> None:
    """
    Bulk cross-org move for every backed-up device. Performs:
      remove-from-source-network (per-serial — networks may differ)
      -> bulk release from source org
      -> bulk claim into destination org
      -> bulk add to destination network
      -> single batched visibility wait
    Updates state[serial]['status'] for any device that drops out.
    """
    # Movable = BACKED_UP and NO skip_reason set. Stack-member skips are
    # marked SKIPPED here so they show up correctly in the final summary.
    skipped_now = [
        s for s, st in state.items()
        if st["status"] == "BACKED_UP" and st.get("skip_reason")
    ]
    for s in skipped_now:
        state[s]["status"] = "SKIPPED"
        state[s]["diffs"] = state[s].get("diffs") or []
        state[s]["diffs"].append(state[s]["skip_reason"])
        reporter.warn(
            f"{s} marked SKIPPED — not eligible for cross-org move "
            f"({state[s]['skip_reason']})"
        )

    movable = [s for s, st in state.items() if st["status"] == "BACKED_UP"]
    reporter.header(f"Phase 2/3: Cross-Org Move ({len(movable)} device(s), batched)")
    if not movable:
        reporter.warn("No devices eligible for move; skipping phase 2.")
        return

    # 2a — remove from source network (per-serial; src networks may differ)
    reporter.step("Removing devices from their source networks")
    for serial in movable:
        src_net_id = state[serial]["src_net_id"]
        if not src_net_id:
            reporter.info(f"{serial} has no source network; skipping remove")
            continue
        try:
            client.remove_device_from_network(src_net_id, serial)
            reporter.ok(f"Removed {serial} from source network {src_net_id}")
        except MerakiAPIError as e:
            reporter.warn(
                f"Remove failed for {serial}: {e} "
                f"(continuing — release may still succeed)"
            )

    # 2b — bulk release from source org
    reporter.step(f"Bulk releasing {len(movable)} device(s) from source org")
    released = bulk_release(client, src_org["id"], movable, reporter)
    for s in movable:
        if s not in released:
            state[s]["status"] = "FAIL"
            state[s]["diffs"].append("Failed to release from source org")

    # 2c — bulk claim into dest org
    to_claim = sorted(released)
    if not to_claim:
        reporter.warn("No devices to claim; skipping remaining phase-2 steps.")
        return
    reporter.step(f"Bulk claiming {len(to_claim)} device(s) into destination org")
    claimed = bulk_claim_org(client, dest_org["id"], to_claim, reporter)
    for s in to_claim:
        if s not in claimed:
            state[s]["status"] = "FAIL"
            state[s]["diffs"].append("Failed to claim into destination org")

    # 2d — bulk add to dest network
    to_add = sorted(claimed)
    if not to_add:
        reporter.warn("No devices to add to destination network; skipping.")
        return
    reporter.step(f"Bulk adding {len(to_add)} device(s) to destination network '{dest_network['name']}'")
    added = bulk_claim_network(client, dest_network["id"], to_add, reporter)
    for s in to_add:
        if s not in added:
            state[s]["status"] = "FAIL"
            state[s]["diffs"].append("Failed to add to destination network")

    # 2e — single batched visibility wait
    to_wait = sorted(added)
    if not to_wait:
        reporter.warn("No devices to wait for; skipping visibility check.")
        return
    reporter.step(f"Waiting for {len(to_wait)} device(s) to become visible in destination network")
    visible = wait_for_all_visible(client, to_wait, dest_network["id"], reporter)
    for s in to_wait:
        if s in visible:
            state[s]["status"] = "READY_TO_RESTORE"
        else:
            state[s]["status"] = "FAIL"
            state[s]["diffs"].append(
                "Not visible in destination network after retries (operator quit)"
            )


def phase3_restore_and_validate(
    client: MerakiClient,
    state: Dict[str, Dict[str, Any]],
    reporter: Reporter,
) -> None:
    """Re-apply backup config and validate, per device."""
    ready = [s for s, st in state.items() if st["status"] == "READY_TO_RESTORE"]
    reporter.header(f"Phase 3/3: Re-apply Configuration ({len(ready)} device(s))")
    if not ready:
        reporter.warn("No devices ready for restore.")
        return

    for serial in ready:
        reporter.begin_device(serial)
        try:
            backup = state[serial]["backup"]
            reporter.step(f"Re-applying captured device-level config for {serial}")
            restore_device_config(client, backup, reporter)

            reporter.step(f"Validating restored configuration for {serial}")
            status, diffs = validate_restore(client, backup, reporter)
            state[serial]["status"] = status
            state[serial]["diffs"] = diffs
            if status == "PASS":
                reporter.ok(f"Validation PASS for {serial}")
            elif status == "PARTIAL":
                reporter.warn(f"Validation PARTIAL for {serial} ({len(diffs)} differences)")
            else:
                reporter.error(f"Validation FAIL for {serial}")
        except MerakiAPIError as e:
            reporter.error(f"API error during restore of {serial}: {e}")
            state[serial]["status"] = "FAIL"
            state[serial]["diffs"] = [f"Restore failed: {e}"]
        except Exception as e:
            reporter.error(f"Unexpected error during restore of {serial}: {e}")
            state[serial]["status"] = "FAIL"
            state[serial]["diffs"] = [f"Restore failed: {e}"]
        finally:
            reporter.end_device()


# =============================================================================
# Main
# =============================================================================

def setup_logging() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_file = LOG_DIR / f"migration_{RUN_TS_DIR}.log"
    logger = logging.getLogger("meraki_migrate")
    logger.setLevel(logging.DEBUG)
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s %(message)s"))
    logger.addHandler(fh)
    return logger


def enable_windows_ansi() -> None:
    if os.name == "nt":
        os.system("")  # triggers VT enabling on Win10+


def print_summary_table(summary: List[Dict[str, Any]]) -> None:
    print(f"\n{C.BOLD}=== Final Summary ==={C.RESET}")
    print(f"{'Serial':<18} {'Model':<14} {'Status':<10} Reason")
    print(f"{'-'*18} {'-'*14} {'-'*10} {'-'*40}")
    for row in summary:
        color = {
            "PASS": C.GREEN, "PARTIAL": C.YELLOW, "FAIL": C.RED, "SKIPPED": C.CYAN,
        }.get(row["status"], C.RESET)
        reason = row.get("skip_reason") or (
            "; ".join((row.get("diffs") or [])[:1]) if row["status"] in ("FAIL", "PARTIAL") else ""
        )
        print(
            f"{row['serial']:<18} {row.get('model',''):<14} "
            f"{color}{row['status']:<10}{C.RESET} {reason}"
        )


def main() -> int:
    enable_windows_ansi()
    print(BANNER.format(ver=VERSION))

    log = setup_logging()
    reporter = Reporter(log)
    reporter.info(f"Run started at {RUN_TS.isoformat(timespec='seconds')}")
    reporter.info(f"Backup directory: {BACKUP_DIR.resolve()}")
    reporter.info(f"Log file: {LOG_DIR.resolve() / f'migration_{RUN_TS_DIR}.log'}")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)

    # --- Step 1: API key ---
    api_key = getpass.getpass("\nEnter your Meraki Dashboard API key (input hidden): ").strip()
    if not api_key:
        reporter.error("No API key provided. Exiting.")
        return 1
    client = MerakiClient(api_key)

    # --- Step 2: Validate key + list orgs ---
    try:
        orgs = client.list_organizations()
    except MerakiAPIError as e:
        reporter.error(f"Could not list organizations (bad key?): {e}")
        return 1
    if not orgs:
        reporter.error("API key returned zero organizations. Cannot proceed.")
        return 1
    reporter.ok(f"API key valid. {len(orgs)} organization(s) accessible.")

    # --- Step 3: Receiver email ---
    receiver = prompt_email("\nReceiver email for backup report")
    cc = prompt_email("CC (comma-separated, blank to skip)", allow_blank=True)
    bcc = prompt_email("BCC (comma-separated, blank to skip)", allow_blank=True)

    # --- Step 4: Serials ---
    serials = prompt_serials()
    reporter.info(f"Operator entered {len(serials)} serial(s): {', '.join(serials)}")

    # --- Step 5: Source / destination org ---
    src_org = prompt_org_choice(orgs, "SOURCE")
    while True:
        dest_org = prompt_org_choice(orgs, "DESTINATION")
        if dest_org["id"] != src_org["id"]:
            break
        print(f"  {C.YELLOW}Destination must differ from source. Pick again.{C.RESET}")
    reporter.info(f"Source org: {src_org['name']} (id={src_org['id']})")
    reporter.info(f"Destination org: {dest_org['name']} (id={dest_org['id']})")

    # --- Step 6: Destination network ---
    dest_network = prompt_dest_network(client, dest_org["id"])
    reporter.info(f"Destination network: {dest_network['name']} (id={dest_network['id']})")

    # --- Step 7: Initialize per-device state ---
    state: Dict[str, Dict[str, Any]] = {
        s: {
            "serial": s,
            "model": "",
            "src_net_id": None,
            "backup": None,
            "backup_path": None,
            "status": "PENDING",
            "diffs": [],
            "skip_reason": None,
            "pre_validation": None,
        }
        for s in serials
    }

    # --- Step 8: Phase 0 — Pre-validation fact gathering ---
    phase0_pre_validation(client, serials, src_org, state, reporter)

    # --- Step 9: Email 0 — Pre-validation snapshot ---
    reporter.header("Sending pre-validation email")
    subject0 = f"{MAIL_CONFIG['subject_precheck']} - {RUN_TS_SUBJECT}"
    html0, text0 = build_precheck_email_html(
        state=state,
        reporter=reporter,
        src_org_name=src_org["name"],
        dest_org_name=dest_org["name"],
        dest_network_name=dest_network["name"],
    )
    try:
        send_email(
            receiver, cc, bcc, subject0, html0, text0, [], reporter,
            zip_basename="precheck"
        )
    except Exception as e:
        reporter.error(f"Failed to send pre-validation email: {e}")
        if not prompt_yes_no(
            "Pre-validation email failed to send. Continue without it?",
            default_no=True,
        ):
            reporter.warn("Operator chose to abort after pre-validation email failure.")
            return 1

    # --- Step 10: Pre-flight summary + policy-concern warning + confirm ---
    pv_total   = len(state)
    pv_skip    = sum(1 for st in state.values() if st.get("skip_reason"))
    pv_fail    = sum(1 for st in state.values() if st["status"] == "FAIL")
    pv_pending = sum(1 for st in state.values() if st["status"] == "PENDING")

    print(f"\n{C.BOLD}Pre-flight summary:{C.RESET}")
    print(f"  Devices                  : {pv_total}")
    print(f"  Will migrate             : {pv_pending}")
    print(f"  Will SKIP (stack member) : {pv_skip}")
    print(f"  Pre-validation FAIL      : {pv_fail}")
    print(f"  Source org               : {src_org['name']}")
    print(f"  Destination org          : {dest_org['name']}")
    print(f"  Destination network      : {dest_network['name']}")
    print(f"  Report email             : {receiver}" + (f" (cc {cc})" if cc else ""))
    print(
        f"\n{C.GRAY}Tip: the pre-validation email has been sent. Review it on your inbox\n"
        f"before confirming below.{C.RESET}"
    )

    # B — loud red warning if any port has policy references
    if not confirm_policy_concerns(state):
        reporter.warn("Operator aborted at policy-concern warning. Exiting.")
        return 0

    if pv_pending == 0:
        reporter.warn(
            "No devices remain eligible for migration after Phase 0. Exiting."
        )
        return 0

    if not prompt_yes_no("\nProceed with migration?"):
        reporter.warn("Operator declined to proceed. Exiting.")
        return 0

    # --- Step 11: Phase 1 — Locate & Backup ---
    phase1_locate_and_backup(client, serials, src_org, state, reporter)

    # --- Step 8b: Write combined backup JSON (everything captured in Phase 1) ---
    combined_path = BACKUP_DIR / "combined_backup.json"
    combined = {
        "run_timestamp": RUN_TS.isoformat(timespec="seconds"),
        "source_org": src_org["name"],
        "destination_org": dest_org["name"],
        "destination_network": dest_network["name"],
        "devices": [],
    }
    for s, st in state.items():
        if st["backup_path"] and Path(st["backup_path"]).exists():
            combined["devices"].append(json.loads(Path(st["backup_path"]).read_text()))
    combined_path.write_text(json.dumps(combined, indent=2, default=str))
    reporter.info(f"Combined backup written to {combined_path}")

    # --- Step 8c: Email 1 — Backup captured (sent before Phase 2 begins) ---
    reporter.header("Sending Phase 1 backup email")
    subject1 = f"{MAIL_CONFIG['subject_backup']} - {RUN_TS_SUBJECT}"
    html1, text1 = build_backup_email_html(
        state=state,
        reporter=reporter,
        src_org_name=src_org["name"],
        dest_org_name=dest_org["name"],
        dest_network_name=dest_network["name"],
    )
    backup_attachments = [combined_path] + [
        Path(st["backup_path"]) for st in state.values() if st["backup_path"]
    ]
    backup_email_ok = True
    try:
        send_email(
            receiver, cc, bcc, subject1, html1, text1, backup_attachments, reporter,
            zip_basename=f"backups_{RUN_TS_DIR}",
        )
    except Exception as e:
        backup_email_ok = False
        reporter.error(f"Failed to send Phase 1 backup email: {e}")

    # A — if the backup email did not get delivered, the operator does not have
    # the pre-migration backup in hand. Prompt to abort BEFORE any destructive
    # action runs in Phase 2.
    if not backup_email_ok:
        print(
            f"\n{C.RED}{C.BOLD}{'='*78}{C.RESET}"
            f"\n{C.RED}{C.BOLD}  Phase 1 backup email FAILED to send.{C.RESET}"
            f"\n{C.YELLOW}  Local backup JSON files are still in:"
            f"\n    {BACKUP_DIR}{C.RESET}"
            f"\n{C.YELLOW}  Continuing now will start the destructive cross-org move"
            f"\n  WITHOUT the operator having an emailed copy of the backups.{C.RESET}"
            f"\n{C.RED}{C.BOLD}{'='*78}{C.RESET}"
        )
        if not prompt_yes_no(
            "Continue into Phase 2 anyway (without backup email confirmation)?",
            default_no=True,
        ):
            reporter.warn("Operator aborted after backup-email failure. Exiting.")
            return 1

    # --- Step 8d: Phase 2 + Phase 3 ---
    phase2_bulk_move(client, state, src_org, dest_org, dest_network, reporter)
    phase3_restore_and_validate(client, state, reporter)

    summary: List[Dict[str, Any]] = [
        {
            "serial": s,
            "model": st["model"],
            "status": st["status"] if st["status"] in ("PASS", "PARTIAL", "FAIL", "SKIPPED") else "FAIL",
            "diffs": st["diffs"],
            "backup_path": st["backup_path"],
            "skip_reason": st.get("skip_reason"),
        }
        for s, st in state.items()
    ]

    # --- Step 9: Email 2 — Run summary (statistics + per-device results) ---
    end_ts = datetime.now()
    duration = end_ts - RUN_TS
    duration_str = str(duration).split(".")[0]  # drop microseconds
    counts = {
        "PASS":    sum(1 for r in summary if r["status"] == "PASS"),
        "PARTIAL": sum(1 for r in summary if r["status"] == "PARTIAL"),
        "FAIL":    sum(1 for r in summary if r["status"] == "FAIL"),
        "SKIPPED": sum(1 for r in summary if r["status"] == "SKIPPED"),
    }
    stats = {
        "Total Devices": len(summary),
        "PASS": counts["PASS"],
        "PARTIAL": counts["PARTIAL"],
        "FAIL": counts["FAIL"],
        "SKIPPED (manual attention)": counts["SKIPPED"],
        "Source Organization": src_org["name"],
        "Destination Organization": dest_org["name"],
        "Destination Network": dest_network["name"],
        "Run Started": RUN_TS.strftime("%Y-%m-%d %H:%M:%S"),
        "Run Completed": end_ts.strftime("%Y-%m-%d %H:%M:%S"),
        "Run Duration": duration_str,
    }

    # Build Excel migration report and attach to summary email
    xlsx_path = None
    if XLSX_AVAILABLE:
        try:
            xlsx_path = build_migration_excel(
                state, src_org["name"], dest_org["name"], dest_network["name"]
            )
            if xlsx_path:
                reporter.ok(f"Excel migration report saved to {xlsx_path}")
        except Exception as e:
            reporter.warn(f"Excel report generation failed (non-fatal): {e}")
    else:
        reporter.warn("openpyxl not installed -- Excel report skipped. Run: pip3 install openpyxl")

    reporter.header("Sending run summary email")
    subject2 = f"{MAIL_CONFIG['subject_summary']} - {RUN_TS_SUBJECT}"
    html2, text2 = build_summary_email_html(
        summary=summary,
        reporter=reporter,
        src_org_name=src_org["name"],
        dest_org_name=dest_org["name"],
        dest_network_name=dest_network["name"],
        stats=stats,
    )
    summary_attachments = [xlsx_path] if xlsx_path else []
    try:
        send_email(
            receiver, cc, bcc, subject2, html2, text2, summary_attachments, reporter,
            zip_basename=f"summary_{RUN_TS_DIR}",
        )
    except Exception as e:
        reporter.error(f"Failed to send run summary email: {e}")

    # --- Step 10: Final terminal summary ---
    print_summary_table(summary)
    print(f"\nBackups saved to: {BACKUP_DIR.resolve()}")
    print(f"Log file:         {LOG_DIR.resolve() / f'migration_{RUN_TS_DIR}.log'}")
    print(
        f"Run duration:     {duration_str}   "
        f"(PASS={counts['PASS']}, PARTIAL={counts['PARTIAL']}, "
        f"FAIL={counts['FAIL']}, SKIPPED={counts['SKIPPED']})"
    )
    if counts["SKIPPED"]:
        print(
            f"{C.YELLOW}NOTE: {counts['SKIPPED']} device(s) were SKIPPED (e.g., stack members) — "
            f"these require manual attention to migrate.{C.RESET}"
        )

    has_fail = counts["FAIL"] > 0
    return 2 if has_fail else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print(f"\n{C.YELLOW}Interrupted by operator.{C.RESET}")
        sys.exit(130)
