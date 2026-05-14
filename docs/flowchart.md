# Flowchart

```mermaid
flowchart TD
    A([🚀 Start: print banner]) --> B[🔐 Prompt API key getpass]
    B --> C{🌐 Validate key<br/>list orgs}
    C -->|❌ 401 / no orgs| X1([⛔ Exit 1])
    C -->|✅ OK| D[📧 Prompt receiver / CC / BCC]
    D --> E[📋 Paste serials block]
    E --> F[🏢 Pick SOURCE org]
    F --> G[🏢 Pick DESTINATION org]
    G --> H[🌐 Type destination network name]
    H --> I[🛡️ Phase 0: Pre-Validation<br/>per device, read-only]
    I --> J[📧 Send Email #1: Pre-Validation]
    J --> K{⚠️ Any port policy<br/>references?}
    K -->|yes| L[🔴 Loud warning + Y/N]
    K -->|no| M[Pre-flight summary]
    L -->|N| X2([⛔ Operator aborted])
    L -->|y| M
    M --> N{Proceed?<br/>Y/N}
    N -->|N| X3([⛔ Operator declined])
    N -->|y| O[💾 Phase 1: Locate &amp; Backup<br/>per device incl. SKIPPED]
    O --> P[📧 Send Email #2: Backup<br/>auto-zip if >10MB]
    P --> Q{📧 Email sent?}
    Q -->|❌ no| R[🔴 Banner + Y/N abort prompt]
    Q -->|✅ yes| S[🔄 Phase 2: Cross-org move<br/>batched, stack members SKIPPED]
    R -->|N| X4([⛔ Operator aborted])
    R -->|y| S
    S --> S1[🗑️  Remove from source network]
    S1 --> S2[📤 Bulk release from source org]
    S2 --> S3[📥 Bulk claim into dest org<br/>15 attempts × 2 min retry]
    S3 --> S4[➕ Bulk add to dest network]
    S4 --> S5[👀 Batched visibility wait<br/>15 attempts × 2 min]
    S5 --> T[🎯 Phase 3: Re-apply &amp; Validate<br/>per device]
    T --> T1[PUT common fields name/tags/address]
    T1 --> T2[PUT MS switch ports<br/>OR MR radio settings]
    T2 --> T3[🔍 Re-fetch &amp; diff vs backup]
    T3 --> U[📊 Build Excel migration report]
    U --> V[📧 Send Email #3: Summary]
    V --> W([🏁 Print final summary table<br/>PASS / PARTIAL / FAIL / SKIPPED])

    style A  fill:#1a73e8,stroke:#0f4ba8,color:#fff
    style W  fill:#1e8e3e,stroke:#155b27,color:#fff
    style X1 fill:#d93025,stroke:#8b1c14,color:#fff
    style X2 fill:#d93025,stroke:#8b1c14,color:#fff
    style X3 fill:#d93025,stroke:#8b1c14,color:#fff
    style X4 fill:#d93025,stroke:#8b1c14,color:#fff
    style I  fill:#fce8b2,stroke:#e8a317,color:#000
    style O  fill:#cfe2f3,stroke:#3c78d8,color:#000
    style S  fill:#d9ead3,stroke:#6aa84f,color:#000
    style T  fill:#ead1dc,stroke:#a64d79,color:#000
```

## Phase legend

| Color | Phase |
|---|---|
| 🟡 Yellow | Phase 0 — Pre-Validation (read-only fact gathering) |
| 🔵 Blue | Phase 1 — Locate &amp; Backup |
| 🟢 Green | Phase 2 — Cross-Org Move (the destructive phase) |
| 🟣 Purple | Phase 3 — Re-apply &amp; Validate |
| 🔴 Red | Exit / abort paths |

## Decision points (operator interaction)

1. **After Phase 0** — Pre-validation email is sent. If any port has policy
   references, a red banner fires and asks for explicit `y`.
2. **Before Phase 1** — "Proceed with migration? [y/N]"
3. **If Email #2 send fails** — banner + `[y/N]` to either proceed without
   the emailed backup or abort before any destructive action.
4. **During claim retry exhaustion** — `[R]` retry another batch / `[A]` abort.
5. **During visibility wait exhaustion** — `[R]` retry / `[Q]` quit and mark
   remaining FAIL.
