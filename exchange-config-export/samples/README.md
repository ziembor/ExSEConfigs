# Sample export schema (DryRun)

The `export-DRYRUN-SAMPLE/` folder mirrors the structure produced by:

```powershell
.\Export-ExchangeConfig.ps1 -DryRun -Format Json -OutputPath .\samples
```

JSON files contain placeholders (`"DryRun": true`), not data from a live Exchange.
This agent / VM did **not** run the script against Exchange Server.
