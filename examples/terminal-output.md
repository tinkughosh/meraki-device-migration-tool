# Example Terminal Output

A representative trace for a 2-device run mixing one regular MS switch (with
access-policy ports — triggers the pre-flight warning) and one MS switch that
is a stack member (gets backed up but SKIPPED).

> Org names, serials, and network names below are illustrative — they do not
> reflect any real environment.

```text
============================================================================
  __  __ _____ ____      _    _  _____   __  __ ___ ____ ____
 |  \/  | ____|  _ \    / \  | |/ /_ _| |  \/  |_ _/ ___|  _ \
 | |\/| |  _| | |_) |  / _ \ | ' / | |  | |\/| || | |  _| |_) |
 | |  | | |___|  _ <  / ___ \| . \ | |  | |  | || | |_| |  _ <
 |_|  |_|_____|_| \_\/_/   \_\_|\_|___| |_|  |_|___\____|_| \_\

        MERAKI DEVICE MIGRATION TOOL  v1.0.0
        Cross-Org migrate  -  Backup  -  Re-apply  -  Validate
============================================================================

ℹ️  [INFO] Run started at 2026-05-15T01:32:11
ℹ️  [INFO] Backup directory: /opt/meraki-migrate/backups/2026-05-15_01-32
ℹ️  [INFO] Log file: /opt/meraki-migrate/logs/migration_2026-05-15_01-32.log

🔐 Enter your Meraki Dashboard API key (input hidden): ****************
✅ [ OK ] API key valid. 3 organization(s) accessible.

📧 Receiver email for backup report: netops@example.com
📧 CC (comma-separated, blank to skip):
📧 BCC (comma-separated, blank to skip):

📋 Device serial(s) to migrate
  Paste ALL serial numbers below (one per line),
  then press ENTER on a blank line to finish.
  Example: Q2HP-XXXX-YYYY

Q2LP-AAAA-1111
Q2HP-STAK-2222

  ✅ Captured 2 unique serial(s).
ℹ️  [INFO] Operator entered 2 serial(s): Q2LP-AAAA-1111, Q2HP-STAK-2222

🏢 Select SOURCE organization
    1. Acme Logistics — North America
    2. Acme Logistics — EMEA
    3. Acme Lab
Enter number for SOURCE org: 3

🏢 Select DESTINATION organization
    1. Acme Logistics — North America
    2. Acme Logistics — EMEA
    3. Acme Lab
Enter number for DESTINATION org: 1
ℹ️  [INFO] Source org: Acme Lab
ℹ️  [INFO] Destination org: Acme Logistics — North America

🌐 Destination network name (in destination org): NA-DC-North
ℹ️  [INFO] Destination network: NA-DC-North


🛡️  Phase 0/3: Pre-Validation Fact Gathering (2 device(s))
----------------------------------------------------------
🔍 [STEP] Gathering facts for Q2LP-AAAA-1111
✅ [ OK ] Pre-validation done for Q2LP-AAAA-1111 (MS220-48, online, clients/1h=24)
⚠️  [WARN] Q2LP-AAAA-1111 has 2 port(s) referencing access-policy / port-schedule / adaptive-policy IDs that will NOT migrate cleanly to the destination network
🔍 [STEP] Gathering facts for Q2HP-STAK-2222
⚠️  [WARN] Q2HP-STAK-2222 is a member of switch stack 'Core-Stack-A' — migration will be SKIPPED (backup will still be captured)
✅ [ OK ] Pre-validation done for Q2HP-STAK-2222 (MS425-32, online, clients/1h=128)


📧 Sending pre-validation email
-------------------------------
ℹ️  [INFO] Connecting to SMTP relay smtp.example.com:25...
✅ [ OK ] Email sent to netops@example.com

Pre-flight summary:
  Devices                  : 2
  Will migrate             : 1
  Will SKIP (stack member) : 1
  Pre-validation FAIL      : 0
  Source org               : Acme Lab
  Destination org          : Acme Logistics — North America
  Destination network      : NA-DC-North
  Report email             : netops@example.com

💡 Tip: the pre-validation email has been sent. Review it on your inbox
   before confirming below.

==============================================================================
🔴 WARNING — PORTS WITH NETWORK/ORG-LEVEL REFERENCES
==============================================================================
The following ports reference IDs that exist in the SOURCE network/org
but will NOT exist in the destination. After migration these ports will
fall back to their default (no access policy, no schedule, no adaptive
policy group). This is a SILENT SECURITY REGRESSION if those policies
were enforcing 802.1X, MAC-auth, sticky-MAC, or similar.

  Q2LP-AAAA-1111  (2 affected port(s))
    port   7 :: accessPolicyNumber = 3
    port   8 :: accessPolicyNumber = 3

==============================================================================
Proceed with migration ANYWAY despite the policy regressions above? [y/N]: y

Proceed with migration? [y/N]: y


💾 Phase 1/3: Locate & Backup (2 device(s))
-------------------------------------------
✅ [ OK ] Backing up Q2LP-AAAA-1111 (MS220-48); src network id=L_aaaaaaaa
🔍 [STEP] Backing up device-level config for Q2LP-AAAA-1111
ℹ️  [INFO] Fetching device-level config for Q2LP-AAAA-1111 (MS220-48)...
ℹ️  [INFO] Backing up switch port configurations...
✅ [ OK ] Captured 52 switch port configurations
✅ [ OK ] Backup written to /opt/meraki-migrate/backups/2026-05-15_01-32/Q2LP-AAAA-1111_backup.json
✅ [ OK ] Backing up Q2HP-STAK-2222 (MS425-32); src network id=L_aaaaaaaa
🔍 [STEP] Backing up device-level config for Q2HP-STAK-2222
ℹ️  [INFO] Fetching device-level config for Q2HP-STAK-2222 (MS425-32)...
ℹ️  [INFO] Backing up switch port configurations...
✅ [ OK ] Captured 32 switch port configurations
✅ [ OK ] Backup written to /opt/meraki-migrate/backups/2026-05-15_01-32/Q2HP-STAK-2222_backup.json
⚠️  [WARN] Backup captured for Q2HP-STAK-2222 but migration will be skipped (reason: Stack member: Core-Stack-A)
ℹ️  [INFO] Combined backup written to /opt/meraki-migrate/backups/2026-05-15_01-32/combined_backup.json


📧 Sending Phase 1 backup email
-------------------------------
ℹ️  [INFO] Connecting to SMTP relay smtp.example.com:25...
✅ [ OK ] Email sent to netops@example.com

⚠️  [WARN] Q2HP-STAK-2222 marked SKIPPED — not eligible for cross-org move (Stack member: Core-Stack-A)

🔄 Phase 2/3: Cross-Org Move (1 device(s), batched)
---------------------------------------------------
🔍 [STEP] Removing devices from their source networks
✅ [ OK ] Removed Q2LP-AAAA-1111 from source network L_aaaaaaaa
🔍 [STEP] Bulk releasing 1 device(s) from source org
✅ [ OK ] Released 1 device(s) from source org in one batch
🔍 [STEP] Bulk claiming 1 device(s) into destination org
✅ [ OK ] Claimed 1 device(s) into destination org in one batch
🔍 [STEP] Bulk adding 1 device(s) to destination network 'NA-DC-North'
✅ [ OK ] Added 1 device(s) to destination network in one batch
🔍 [STEP] Waiting for 1 device(s) to become visible in destination network
ℹ️  [INFO] Visibility attempt 1/15: 1 pending ['Q2LP-AAAA-1111']
⚠️  [WARN] Still pending: ['Q2LP-AAAA-1111']; waiting 120s before next attempt
ℹ️  [INFO] Visibility attempt 2/15: 1 pending ['Q2LP-AAAA-1111']
✅ [ OK ] Q2LP-AAAA-1111 confirmed visible in destination network


🎯 Phase 3/3: Re-apply Configuration (1 device(s))
--------------------------------------------------
🔍 [STEP] Re-applying captured device-level config for Q2LP-AAAA-1111
ℹ️  [INFO] Re-applying common device-level fields (name, tags, address, etc.)...
✅ [ OK ] Common fields applied
ℹ️  [INFO] Re-applying 52 switch port configurations...
⚠️  [WARN] Port 7 restore failed: PUT /devices/Q2LP-AAAA-1111/switch/ports/7 -> HTTP 400: {"errors":["Access policy 3 not found"]}
⚠️  [WARN] Port 8 restore failed: PUT /devices/Q2LP-AAAA-1111/switch/ports/8 -> HTTP 400: {"errors":["Access policy 3 not found"]}
✅ [ OK ] Switch ports re-applied: 50 ok, 2 failed
🔍 [STEP] Validating restored configuration for Q2LP-AAAA-1111
⚠️  [WARN] Validation PARTIAL for Q2LP-AAAA-1111 (4 differences)

✅ [ OK ] Excel migration report saved to /opt/meraki-migrate/backups/2026-05-15_01-32/migration_report.xlsx

📧 Sending run summary email
----------------------------
ℹ️  [INFO] Connecting to SMTP relay smtp.example.com:25...
✅ [ OK ] Email sent to netops@example.com

🏁 === Final Summary ===
Serial             Model          Status     Reason
------------------ -------------- ---------- ----------------------------------------
Q2LP-AAAA-1111     MS220-48       PARTIAL    port 7.accessPolicyNumber: expected 3, got None
Q2HP-STAK-2222     MS425-32       SKIPPED    Stack member: Core-Stack-A

Backups saved to: /opt/meraki-migrate/backups/2026-05-15_01-32
Log file:         /opt/meraki-migrate/logs/migration_2026-05-15_01-32.log
Run duration:     0:08:14   (PASS=0, PARTIAL=1, FAIL=0, SKIPPED=1)
⚠️  NOTE: 1 device(s) were SKIPPED (e.g., stack members) — these require manual attention to migrate.
```

## What to notice

| Marker | Meaning |
|---|---|
| 🔍 `[STEP]` | A discrete step is starting |
| ✅ `[ OK ]` | Step succeeded |
| ⚠️  `[WARN]` | Non-fatal issue worth attention |
| ❌ `[FAIL]` | Step failed; per-device flow may be marked FAIL |
| ℹ️  `[INFO]` | Informational |
| 🛡️  Phase 0 | Read-only pre-validation |
| 💾 Phase 1 | Backup — captures even devices that will be skipped |
| 🔄 Phase 2 | Cross-org move — the only destructive phase |
| 🎯 Phase 3 | Re-apply config + validate |
| 🏁 Final Summary | One row per device with PASS / PARTIAL / FAIL / SKIPPED |

## Three emails per run

1. **Pre-Validation** — sent at the end of Phase 0, BEFORE any destructive
   action. Read this on your phone, then return to the terminal to confirm.
2. **Backup** — sent at the end of Phase 1, BEFORE Phase 2. Carries the
   per-device + combined JSON backups (auto-zipped if oversized).
3. **Summary** — sent at the end of Phase 3. Carries the Excel migration
   report (BEFORE / AFTER per device, with diff highlighting).
