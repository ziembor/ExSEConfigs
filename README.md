# Microsoft Exchange Server (SE) configuration export

PowerShell script for **Exchange Management Shell (EMS)** / Exchange Server Subscription Edition. It collects key organization, Mailbox, and Edge Transport configuration and writes structured files (primarily **JSON**).

> **Note:** This project was not run against a live Exchange instance in the CI/agent environment. Validation requires EMS on the customer side.

## Overview

`Export-ExchangeConfig.ps1` dumps org / mailbox / edge configuration from Exchange Management Shell into `export-YYYYMMDD-HHMMSS/{org,mailbox,edge,meta}/`. Primary format is JSON (`ConvertTo-Json`); optional Clixml and a minimal pure-PowerShell YAML emitter. Secrets (credentials, private keys, password-like properties) are redacted; certificate thumbprints are kept. Run with Organization Management or View-Only Organization Management. Use `-DryRun` without Exchange to generate the folder schema. Edge subscription objects are visible from Mailbox EMS; local Edge agents/connectors should be collected **on** the Edge server.

---

## Requirements

| Item | Description |
|------|-------------|
| Environment | Exchange Management Shell (local or remote EMS session) |
| Permissions | **Organization Management** or **View-Only Organization Management** |
| PowerShell | Windows PowerShell 5.1+ (EMS) |
| Exchange | Exchange Server SE (and typically 2019/2016 with EMS — best-effort) |

## How to run

```powershell
# In Exchange Management Shell:
cd C:\path\to\exchange-config-export

# JSON export (default)
.\Export-ExchangeConfig.ps1 -OutputPath C:\ExchangeExports

# JSON + Clixml + YAML
.\Export-ExchangeConfig.ps1 -OutputPath C:\ExchangeExports -Format All

# Server filter
.\Export-ExchangeConfig.ps1 -ComputerName 'MBX01' -Format Json

# Dry-run (no Get-* calls — folder structure + placeholders only)
.\Export-ExchangeConfig.ps1 -DryRun -OutputPath .\sample-exports
```

### Parameters

| Parameter | Description |
|-----------|-------------|
| `OutputPath` | Base output directory (default `.\exports`) |
| `Format` | `Json` (default), `Xml`, `Yaml`, `All` (array accepted) |
| `ComputerName` / `Server` | Optional Exchange server name filter |
| `DryRun` / `-WhatIf` | Simulation without EMS cmdlet calls |
| `Depth` | JSON/YAML serialization depth (default 6) |

## Output layout

```text
exports/
  export-YYYYMMDD-HHMMSS/
    INDEX.json
    meta/
      environment.json
      manifest.json          # section index, errors, ISO 8601 timestamps, Exchange version
    org/
      organization-config.json
      accepted-domains.json
      email-address-policies.json
      remote-domains.json
      transport-config.json
      send-connectors.json
      receive-connectors-org.json
      address-lists.json
      federation-hybrid-auth.json
      certificates.json
      retention-journaling-filtering.json
      dag-availability.json
    mailbox/
      exchange-servers.json
      mailbox-databases.json
      virtual-directories.json
      server-transport.json
      mailbox-services-auth.json
    edge/
      edge-subscriptions.json
      edge-local-transport.json
```

With `-Format Xml`, `.clixml` files are written; with `Yaml`, `.yaml` files (lightweight emitter, no external modules).

## Edge vs Mailbox — where to run

| Section | Where to run | Notes |
|---------|--------------|-------|
| `org/*` | Mailbox / Management Shell | Requires organization visibility |
| `mailbox/*` | Mailbox / Management Shell | Optional `-ComputerName` filter |
| `edge/edge-subscriptions` | **Mailbox** with an active Edge Subscription | `Get-EdgeSubscription` |
| `edge/edge-local-transport` | **On the Edge server** | Agents, local connectors, Edge accepted domains |

**With Edge Subscription:** run once from Mailbox (full org + mailbox + `edge-subscriptions`), and optionally again locally on Edge (`edge-local-transport`).

**Without Edge Subscription:** run on Edge to collect local transport; from Mailbox the subscription section will error/skip (isolated try/catch — the rest of the export continues).

## Security (secrets)

The script does **not** dump:

- passwords / `SecureString` / `PSCredential.Password`
- certificate private keys
- properties whose names suggest secrets (`password`, `secret`, `token`, `connectionstring`, …)

**Allowed:** certificate thumbprints, subject/issuer, service mappings (IIS, SMTP, IMAP, …).

Treat the export folder as confidential (it may contain topology, internal URLs, and policies).

## Manifest

`meta/manifest.json` includes:

- ISO 8601 timestamps (UTC)
- Exchange version (best-effort)
- section list with status (`ok` / `error` / `dry-run`)
- file paths and error messages for missing cmdlets/roles

## Later stage: TOM

See [TOM-OUTLINE.md](./TOM-OUTLINE.md) — JSON → Technical Operational Manual section map and analyzer/prompt stub.

## Repository contents

```text
exchange-config-export/
  Export-ExchangeConfig.ps1   # main script
  samples/                    # sample schema after -DryRun
  tools/
    New-TomPrompt.ps1         # TOM generator prompt stub
TOM-OUTLINE.md
README.md
```

## License / usage

Intended for configuration review and operational documentation in your own infrastructure. Run according to your organization’s security policy.
