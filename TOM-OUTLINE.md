# TOM Outline — Technical Operational Manual (Exchange)

Describes how a **future agent / generator** should consume the export from `Export-ExchangeConfig.ps1` and assemble a Technical Operational Manual (TOM).  
**This stage does not generate a full TOM** — only the map and input contract.

## Input

Export directory:

```text
export-YYYYMMDD-HHMMSS/
  INDEX.json
  meta/manifest.json
  meta/environment.json
  org/*.json
  mailbox/*.json
  edge/*.json
```

The generator should:

1. Read `meta/manifest.json` and reject / flag sections with status `error` or `dry-run`.
2. Treat JSON as the source of truth; Clixml/YAML are optional.
3. Not reconstruct redacted fields (`[REDACTED]`) — in the TOM write “value not exported / secret”.

## JSON → TOM section map

| TOM section | JSON sources | Target content |
|-------------|--------------|----------------|
| 1. Document metadata | `meta/environment.json`, `meta/manifest.json` | Collection date, Exchange version, host, who collected, scope (filters) |
| 2. Architecture / topology | `mailbox/exchange-servers.json`, `org/dag-availability.json`, `edge/*` | Server roles, site, DAG, Edge (subscription or standalone) |
| 3. Organization configuration | `org/organization-config.json`, `accepted-domains`, `email-address-policies`, `remote-domains` | Org name, domains, address policies |
| 4. Transport | `org/transport-config.json`, `send-connectors`, `receive-connectors-org`, `mailbox/server-transport` | Routing, connectors, limits |
| 5. Address lists / GAL | `org/address-lists.json` | AL, GAL, OAB (high-level) |
| 6. Hybrid / federation / auth | `org/federation-hybrid-auth.json`, `mailbox/mailbox-services-auth.json` | Best-effort; empty = “not detected / N/A” |
| 7. Certificates | `org/certificates.json` | Thumbprint, subject, validity, Services — **no** keys |
| 8. Retention / journaling / filtering | `org/retention-journaling-filtering.json` | Policies, rules, filters (if available) |
| 9. Mailbox / databases | `mailbox/mailbox-databases.json` | DB, copies, mount status |
| 10. Client access (CAS) | `mailbox/virtual-directories.json` | OWA/ECP/EAS/OAB/EWS/MAPI/Autodiscover URLs, auth methods |
| 11. Edge Transport | `edge/edge-subscriptions.json`, `edge/edge-local-transport.json` | Subscription vs local Edge; agents; connectors |
| 12. HA / DR | `org/dag-availability.json`, `mailbox/mailbox-databases.json` | DAG, DAG networks, DB copies — basis for runbooks |
| 13. Operational runbooks | analysis output + templates | Service restart, DB failover, cert renewal, Edge resubscription, checklists |

## TOM authoring rules

- Language: **English** (EMS terms stay as-is).
- Each section: short **as-is** state description + object table + “export gaps” from the manifest.
- Do not invent values missing from JSON.
- Security warnings: internal URLs, topology — classify per customer policy.

## Tool stubs

- `exchange-config-export/tools/New-TomPrompt.ps1` — builds a prompt / checklist for a bot that generates TOM from an export folder.
- Optionally later: Markdown renderer (`Build-TomDraft.ps1`) that reads only `ok` status.

## Export “completeness” criteria for TOM

Minimum `ok` sections before a useful TOM:

- `organization-config`, `accepted-domains`, `transport-config`
- `exchange-servers`, `mailbox-databases`, `virtual-directories`
- `send-connectors` + receive connectors
- `certificates`
- Edge: either `edge-subscriptions` or `edge-local-transport` (depending on topology)

Hybrid/retention sections may be empty without blocking TOM — mark as N/A.
