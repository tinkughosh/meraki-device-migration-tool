# Meraki Device Migration Tool — Design

## Purpose

A single-file Python CLI that migrates Cisco Meraki **switches (MS)** and
**access points (MR)** from one organization to another within the same
Meraki Dashboard account. The tool gathers pre-validation facts, captures
device-level configuration, performs the cross-org move (remove → unclaim →
claim → add to network), re-applies the captured configuration, validates
the result, and emails three reports (pre-validation, backup, summary) to a
recipient chosen by the operator.

## Supported device families

- **MS** — switches (port config, stack detection)
- **MR** — access points (per-AP radio settings)

Any other family (MX, MV, MT, MG, Z-series) is rejected at Phase 0 with a
clear FAIL reason; the tool does not attempt the move.

## High-level flow

The migration runs in **four phases**, with three operator confirmations and
three emails. See [`flowchart.md`](flowchart.md) for the diagram.

| Phase | Mode | What it does |
|---|---|---|
| **Phase 0** — Pre-Validation | per device (read-only) | Gather facts (status, firmware, clients, port counts, stack membership, policy references). No destructive action. |
| → Email #1 (pre-validation) | — | Operator reviews the snapshot on their phone/laptop before confirming. |
| → Operator confirm | terminal | Loud red banner if any port references network/org-level access-policy / port-schedule / adaptive-policy IDs. Then the normal "Proceed? [y/N]". |
| **Phase 1** — Backup | per device | Captures common device fields + (MS) switch port configs / (MR) radio settings. Writes JSON per device + a combined JSON. **Stack members are still backed up.** |
| → Email #2 (backup) | — | Sends the JSON backups as attachments. Auto-zips into a single archive if total size exceeds the configured limit (default 10 MB). If sending fails, the operator is prompted to abort BEFORE any destructive action. |
| **Phase 2** — Cross-org move | batched | Removes from source network, bulk-releases from source org, bulk-claims into destination org, bulk-adds to destination network, polls until visible. **Stack members are excluded from the batch and marked SKIPPED.** |
| **Phase 3** — Restore | per device | Re-applies the captured config. Retries on transient 404 (post-claim propagation). Validates with a re-fetch + diff. |
| → Email #3 (summary) | — | Statistics block (PASS/PARTIAL/FAIL/SKIPPED counts, duration) + per-device result table + per-device logs + Excel migration report attachment. |

## Per-device status outcomes

| Status | Meaning |
|---|---|
| `PASS` | All backed-up keys match the re-fetched values. |
| `PARTIAL` | Common metadata matches but some MS port or MR radio field drifted (logged with field-level diff). Common cause: port referenced an access policy / schedule / adaptive-policy ID that doesn't exist in the destination network. |
| `FAIL` | Device not found, backup failed, release/claim failed, validation core-field diff, or operator quit during retries. Requires manual attention. |
| `SKIPPED` | Stack member — backup captured, but migration deliberately not attempted. Requires manual attention. |

## Retry & resilience

| Operation | Retry policy | Why |
|---|---|---|
| Bulk claim into destination org | Per-serial loop with 2 min delay × `CLAIM_RETRY_MAX_ATTEMPTS` attempts. On exhaustion: operator prompt `[R]` retry / `[A]` abort. Treats every error as transient (including `"already claimed"`). | Meraki cloud propagation is eventually consistent. The string "already claimed" right after a release does NOT mean the device is in the destination org; it means the cloud has not finished moving it from the inventory layer yet. |
| Destination-network visibility wait | Single batched poll for the whole group with 2 min × `CLAIM_RETRY_MAX_ATTEMPTS` attempts. `[R]` retry / `[Q]` quit on exhaustion. | Same reason as above; one wait covers the whole batch instead of N. |
| Restore (`PUT /devices/{serial}`) | Retries on HTTP 404 specifically, 60-120 s × `RESTORE_RETRY_MAX_ATTEMPTS` attempts. Non-404 errors bubble up immediately. | The individual device endpoint can 404 for 1-5 minutes after the device first appears in `list_network_devices`. |

## Configuration

Edit the two blocks near the top of `meraki_migrate.py`:

- `MAIL_CONFIG` — SMTP sender, server, port, and the static subject prefixes.
- `BACKUP_DIR_BASE` and `LOG_DIR` — where per-run output lands.

The Meraki Dashboard API key is **never** read from a file — it is always
prompted via `getpass` at run start, so it never lands on disk. The
receiver email (and optional CC / BCC) is prompted at runtime too.

## Things NOT touched (by design)

These fields survive an unclaim or live at the network level and are
deliberately ignored:

- Switch management IP / static IP configuration
- DHCP-assigned management VLAN tag
- Network-level firewall rules, SSIDs, VLANs, group policies
- Org-level licenses, admins, SAML

## Things flagged but NOT auto-rewritten

Ports that reference IDs scoped to the source network/org will surface as
`PARTIAL` after restore. The pre-validation banner flags these BEFORE the
operator confirms the migration:

- `accessPolicyNumber` — references a network-level access policy
- `portScheduleId` — references a network-level port schedule
- `adaptivePolicyGroupId` — references an org-level adaptive policy group

These references do not exist in the destination and cannot be cleanly
remapped automatically. The pre-validation email + banner give the operator
the data needed to plan a manual follow-up.

## File layout

```
.
├── meraki_migrate.py           # main script — edit MAIL_CONFIG + paths at top
├── requirements.txt            # requests, openpyxl
├── docs/
│   ├── design.md               # this file
│   └── flowchart.md            # Mermaid flowchart
└── examples/
    └── terminal-output.md      # annotated example run
```

Runtime output (paths configurable via `BACKUP_DIR_BASE` and `LOG_DIR`
near the top of the script):

```
<BACKUP_DIR_BASE>/<run-timestamp>/<serial>_backup.json
<BACKUP_DIR_BASE>/<run-timestamp>/combined_backup.json
<BACKUP_DIR_BASE>/<run-timestamp>/migration_report.xlsx
<LOG_DIR>/migration_<run-timestamp>.log
```
