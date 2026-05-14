# 🚀 Meraki Device Migration Tool

> A single-file Python CLI that safely migrates Cisco Meraki **switches (MS)**
> and **access points (MR)** between organizations in the same Meraki Dashboard
> account — with pre-validation, backups, retries on eventually-consistent
> claim/restore APIs, and emailed reports at every checkpoint.

![Python](https://img.shields.io/badge/python-3.8%2B-blue.svg)
![License](https://img.shields.io/badge/license-MIT-green.svg)
![Status](https://img.shields.io/badge/status-production--ready-brightgreen.svg)

---

## ✨ Features

- 🛡️  **Phase 0 pre-validation** — gathers facts about every device (online
  status, firmware, port counts, stack membership, connected clients, ports
  that reference network/org-level policies) **before** any destructive action.
- 📧 **Three emails per run** — pre-validation, pre-migration backup, and
  final summary. Operator can review the pre-validation report on their
  phone before confirming the migration.
- 💾 **Cross-org device backup** — captures every device-level field that
  unclaim wipes (name, tags, address, lat/lng, notes; per-port config for MS;
  radio settings for MR). Backups are emailed AND saved on disk.
- 🔄 **Batched cross-org move** — bulk release / claim / add-to-network in
  one call per phase. The slow Meraki cloud-propagation wait amortizes
  across the whole batch instead of being paid per device.
- 🔁 **Aggressive retry on the two flaky operations** — bulk claim (treats
  every error including `"already claimed"` as transient) and post-claim
  config restore (retries on transient 404 while the new device endpoint
  propagates).
- ⏭ **Stack-member safety** — Meraki switch stacks are detected
  automatically; stack members are backed up but **not migrated** (would
  break the stack). They surface as `SKIPPED` for manual handling.
- ⚠️  **Pre-flight security warning** — ports referencing access policies,
  port schedules, or adaptive policy groups will not migrate cleanly. The
  tool surfaces every affected port in red and requires explicit
  confirmation before proceeding.
- 📦 **Attachment safety** — emails auto-zip into a single archive if
  attachments exceed the configured size limit (default 10 MB).
- 📊 **Excel migration report** — workbook with one sheet per device showing
  BEFORE / AFTER for every restored field, with diff cells highlighted.
- ✅ **Validation built in** — every device is re-fetched after restore and
  diffed against the captured backup. Result is one of PASS / PARTIAL /
  FAIL / SKIPPED.

---

## 📦 Install

```bash
git clone https://github.com/tinkughosh/meraki-device-migration-tool.git
cd meraki-device-migration-tool

pip install -r requirements.txt
```

Python ≥ 3.8. Dependencies: `requests`, `openpyxl`.

## ⚙️ Configure

Open [`meraki_migrate.py`](meraki_migrate.py) and edit the two blocks near
the top of the file:

```python
# ─────────────────────────────────────────────────────────────────────────
# 📧  MAIL CONFIG  —  EDIT THESE BEFORE RUNNING
# ─────────────────────────────────────────────────────────────────────────
MAIL_CONFIG: Dict[str, Any] = {
    "sender":       "automation-noreply@example.com",   # ← your sender address
    "sender_name":  "Meraki Migration Automation",      # ← display name
    "subject_precheck": "Meraki Device Migration Pre-Validation",
    "subject_backup":   "Meraki Device Migration Backup",
    "subject_summary":  "Meraki Device Migration Summary",
    "smtp_server":  "smtp.example.com",                 # ← your SMTP relay
    "smtp_port":    25,
}

# ─────────────────────────────────────────────────────────────────────────
# 📁  OUTPUT PATHS  —  edit if you prefer different locations
# ─────────────────────────────────────────────────────────────────────────
BACKUP_DIR_BASE: Path = Path("./backups")
LOG_DIR: Path = Path("./logs")
```

That's the entire configuration surface. The Meraki Dashboard **API key
is never read from any file** — it is always prompted via `getpass` at
run start so it never lands on disk. The receiver email is prompted at
runtime too.

## ▶️ Run

```bash
python3 meraki_migrate.py
```

The script is fully interactive — paste the serials, pick the source and
destination orgs from the listed options, type the destination network name,
confirm, and watch the phases run.

📄 See [`examples/terminal-output.md`](examples/terminal-output.md) for an
annotated example run.

---

## 🗺️  Flow

Migration runs in **four phases** with three confirmations and three emails:

```mermaid
flowchart LR
    A([🚀 Banner + API key]) --> B[🛡️ Phase 0<br/>Pre-Validation]
    B --> C[📧 Email #1<br/>Pre-Validation]
    C --> D{⚠️ Policy<br/>warnings?}
    D -->|y / n| E{Proceed?}
    E -->|no| X([⛔ Abort])
    E -->|yes| F[💾 Phase 1<br/>Locate & Backup]
    F --> G[📧 Email #2<br/>Backup w/ attachments]
    G --> H[🔄 Phase 2<br/>Cross-Org Move]
    H --> I[🎯 Phase 3<br/>Re-apply & Validate]
    I --> J[📊 Build Excel report]
    J --> K[📧 Email #3<br/>Summary]
    K --> L([🏁 Final Summary])

    style A fill:#1a73e8,stroke:#0f4ba8,color:#fff
    style L fill:#1e8e3e,stroke:#155b27,color:#fff
    style X fill:#d93025,stroke:#8b1c14,color:#fff
    style B fill:#fce8b2,color:#000
    style F fill:#cfe2f3,color:#000
    style H fill:#d9ead3,color:#000
    style I fill:#ead1dc,color:#000
```

📄 Detailed diagram in [`docs/flowchart.md`](docs/flowchart.md). Full design
write-up in [`docs/design.md`](docs/design.md).

---

## 🎬 Example terminal output

```text
🛡️  Phase 0/3: Pre-Validation Fact Gathering (2 device(s))
----------------------------------------------------------
🔍 [STEP] Gathering facts for Q2LP-AAAA-1111
✅ [ OK ] Pre-validation done for Q2LP-AAAA-1111 (MS220-48, online, clients/1h=24)
⚠️  [WARN] Q2LP-AAAA-1111 has 2 port(s) referencing access-policy / port-schedule / adaptive-policy IDs that will NOT migrate cleanly to the destination network
🔍 [STEP] Gathering facts for Q2HP-STAK-2222
⚠️  [WARN] Q2HP-STAK-2222 is a member of switch stack 'Core-Stack-A' — migration will be SKIPPED (backup will still be captured)
✅ [ OK ] Pre-validation done for Q2HP-STAK-2222 (MS425-32, online, clients/1h=128)

📧 Sending pre-validation email
✅ [ OK ] Email sent to netops@example.com

==============================================================================
🔴 WARNING — PORTS WITH NETWORK/ORG-LEVEL REFERENCES
==============================================================================
  Q2LP-AAAA-1111  (2 affected port(s))
    port   7 :: accessPolicyNumber = 3
    port   8 :: accessPolicyNumber = 3
Proceed with migration ANYWAY despite the policy regressions above? [y/N]: y

Proceed with migration? [y/N]: y
```

📄 Full annotated trace in [`examples/terminal-output.md`](examples/terminal-output.md).

---

## 📁 What gets written to disk

Per run (timestamp = `YYYY-MM-DD_HH-MM` from when the script started):

```
<backup_dir>/<timestamp>/
    <serial>_backup.json        # one per device, including SKIPPED ones
    combined_backup.json        # everything in one file
    migration_report.xlsx       # BEFORE/AFTER workbook, one sheet per device
<log_dir>/
    migration_<timestamp>.log   # full structured log of the run
```

## 🔄 Status outcomes

| Status | Meaning |
|---|---|
| 🟢 `PASS` | All backed-up keys match re-fetched values after restore. |
| 🟡 `PARTIAL` | Common metadata matches but some port / radio field drifted (common cause: a port referenced a source-network-only access policy or schedule). |
| 🔴 `FAIL` | Device not found, backup failed, claim or release failed, validation core-field diff, or operator aborted during retries. Needs manual attention. |
| ⚪ `SKIPPED` | Stack member — backup captured, but the migration was deliberately not attempted. Needs manual handling outside this tool. |

## 🔁 Retry policy

| Operation | Policy |
|---|---|
| Bulk claim into destination org | Up to 15 attempts × 2 min apart. Every error treated as transient (including `"already claimed"`). On exhaustion: operator prompt `[R]` retry / `[A]` abort. |
| Visibility wait (post-claim) | Single batched poll for the whole group. Same 15 × 2 min, then `[R]` / `[Q]` prompt. |
| Per-device restore | Up to 15 attempts × 2 min apart, retried on HTTP 404 only (post-claim endpoint propagation window). |

## 🛡️ Things this tool deliberately does NOT do

- Touch the switch management IP / DHCP-assigned management VLAN (these
  survive an unclaim).
- Migrate any network-level config (firewall rules, SSIDs, VLANs, group
  policies). Those live on the network, not the device.
- Auto-rewrite references to network/org-level access policies, port
  schedules, or adaptive policy groups. Those IDs don't exist in the
  destination — the tool flags them in the pre-validation email and the
  pre-flight banner so an operator can plan the remap manually.
- Migrate switch stack members (would break the stack). Backup is still
  captured.
- Create networks in the destination org. The destination network must
  exist with the correct name before the run.

## 📝 License

MIT — see [`LICENSE`](LICENSE).

## 🙋 Issues / contributions

Issues and pull requests welcome. For production runs, please read the
"deliberately does NOT do" section above and the [design doc](docs/design.md)
first.
