#Requires -Version 5.1
<#
.SYNOPSIS
    Export key Microsoft Exchange Server (SE / EMS) configuration to structured files.

.DESCRIPTION
    Collects organization-, Mailbox-, and Edge Transport-level configuration
    (with Edge Subscription or standalone). Each section is isolated with try/catch —
    a missing role or cmdlet does not abort the whole run.

    SECRETS: the script does NOT dump credentials, private keys, or clear-text passwords.
    Certificate thumbprints are allowed.

    RUN REQUIREMENTS:
    - Exchange Management Shell (EMS) or a session with the Exchange snap-in/module loaded.
    - Permissions: Organization Management or View-Only Organization Management
      (for reading most org objects). Some Edge sections require running
      locally on the Edge Transport server.

    EDGE vs MAILBOX:
    - "org" and "mailbox" sections — run from Mailbox / Management Shell.
    - Edge Subscription / Get-EdgeSubscription — visible from Mailbox with an active subscription.
    - Local Edge connectors/agents without subscription — run ON the Edge server.

.PARAMETER OutputPath
    Base export directory. Default: .\exports

.PARAMETER Format
    Json (default), Xml (Export-Clixml), Yaml (lightweight PS emitter, best-effort), All.

.PARAMETER ComputerName
    Optional Exchange server name filter (wildcard or exact name).

.PARAMETER Server
    Alias for ComputerName — server name/filter.

.PARAMETER WhatIf
    Simulation: builds folder structure and DryRun manifest without Get-* calls.

.PARAMETER DryRun
    Same as WhatIf (semantic alias).

.PARAMETER Depth
    ConvertTo-Json depth (default 6).

.EXAMPLE
    .\Export-ExchangeConfig.ps1 -OutputPath C:\ExchangeExports -Format Json

.EXAMPLE
    .\Export-ExchangeConfig.ps1 -DryRun -Format All

.EXAMPLE
    .\Export-ExchangeConfig.ps1 -ComputerName 'MBX*' -Format Json,Xml
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter()]
    [string]$OutputPath = (Join-Path -Path (Get-Location) -ChildPath 'exports'),

    [Parameter()]
    [ValidateSet('Json', 'Xml', 'Yaml', 'All')]
    [string[]]$Format = @('Json'),

    [Parameter()]
    [Alias('Server')]
    [string]$ComputerName,

    [Parameter()]
    [switch]$DryRun,

    [Parameter()]
    [ValidateRange(2, 20)]
    [int]$Depth = 6
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

#region Helpers — YAML / sanitize / invoke / export

function Test-IsDryRun {
    return [bool]($DryRun -or $WhatIfPreference)
}

function Get-NormalizedFormats {
    param([string[]]$Requested)
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($f in $Requested) {
        if ($f -eq 'All') {
            [void]$set.Add('Json')
            [void]$set.Add('Xml')
            [void]$set.Add('Yaml')
        }
        else {
            [void]$set.Add($f)
        }
    }
    if ($set.Count -eq 0) { [void]$set.Add('Json') }
    return @($set)
}

function ConvertTo-SafeObject {
    <#
    .SYNOPSIS
        Removes / masks properties that look like secrets.
    #>
    param(
        [Parameter(ValueFromPipeline = $true)]
        $InputObject,
        [int]$MaxDepth = 8,
        [int]$CurrentDepth = 0
    )

    begin {
        $secretNamePattern = '(?i)(password|passwd|pwd|secret|credential|privatekey|private.?key|securestring|connectionstring|apikey|api.?key|token|cleartext)'
    }

    process {
        if ($null -eq $InputObject) { return $null }
        if ($CurrentDepth -ge $MaxDepth) {
            return '[max-depth]'
        }

        if ($InputObject -is [System.Management.Automation.PSCredential]) {
            return [pscustomobject]@{
                UserName        = $InputObject.UserName
                Password        = '[REDACTED]'
                _SanitizedNote  = 'PSCredential password removed'
            }
        }

        if ($InputObject -is [SecureString]) {
            return '[REDACTED:SecureString]'
        }

        # Primitive / string
        if ($InputObject -is [string] -or $InputObject -is [ValueType]) {
            return $InputObject
        }

        # Collections (but not dictionaries / PSObjects treated as objects)
        if ($InputObject -is [System.Collections.IEnumerable] -and
            -not ($InputObject -is [hashtable]) -and
            -not ($InputObject -is [System.Collections.IDictionary]) -and
            -not ($InputObject -is [string])) {
            $list = @()
            foreach ($item in $InputObject) {
                $list += ,(ConvertTo-SafeObject -InputObject $item -MaxDepth $MaxDepth -CurrentDepth ($CurrentDepth + 1))
            }
            return $list
        }

        # Hashtable / dictionary
        if ($InputObject -is [System.Collections.IDictionary]) {
            $h = [ordered]@{}
            foreach ($key in $InputObject.Keys) {
                $keyStr = [string]$key
                if ($keyStr -match $secretNamePattern) {
                    $h[$keyStr] = '[REDACTED]'
                }
                else {
                    $h[$keyStr] = ConvertTo-SafeObject -InputObject $InputObject[$key] -MaxDepth $MaxDepth -CurrentDepth ($CurrentDepth + 1)
                }
            }
            return $h
        }

        # PSObject / other objects — project properties
        try {
            $props = $InputObject.PSObject.Properties
        }
        catch {
            return [string]$InputObject
        }

        $out = [ordered]@{}
        foreach ($p in $props) {
            if ($null -eq $p -or [string]::IsNullOrWhiteSpace($p.Name)) { continue }
            # Skip methods / script properties that may throw
            if ($p.MemberType -band [System.Management.Automation.PSMemberTypes]::Method) { continue }

            $name = $p.Name
            if ($name -match $secretNamePattern) {
                $out[$name] = '[REDACTED]'
                continue
            }

            # Certificate private key presence flag only — never dump key material
            if ($name -eq 'HasPrivateKey' -or $name -eq 'PrivateKey') {
                if ($name -eq 'PrivateKey') {
                    $out['PrivateKey'] = '[REDACTED:never-exported]'
                    try {
                        $out['HasPrivateKey'] = [bool]$InputObject.HasPrivateKey
                    }
                    catch { $out['HasPrivateKey'] = $null }
                }
                else {
                    try { $out[$name] = $p.Value } catch { $out[$name] = $null }
                }
                continue
            }

            try {
                $val = $p.Value
            }
            catch {
                $out[$name] = "[error-reading-property: $($_.Exception.Message)]"
                continue
            }

            # Avoid serializing huge binary blobs
            if ($val -is [byte[]]) {
                $out[$name] = "[byte[$($val.Length)] omitted]"
                continue
            }

            $out[$name] = ConvertTo-SafeObject -InputObject $val -MaxDepth $MaxDepth -CurrentDepth ($CurrentDepth + 1)
        }
        return [pscustomobject]$out
    }
}

function ConvertTo-SimpleYaml {
    <#
    .SYNOPSIS
        Minimal YAML emitter (subset) with no external modules.
        Best-effort — complex objects may be simplified.
    #>
    param(
        $InputObject,
        [int]$Indent = 0,
        [int]$MaxDepth = 8
    )

    if ($Indent -gt ($MaxDepth * 2)) { return ((' ' * $Indent) + '...') }

    $pad = ' ' * $Indent
    if ($null -eq $InputObject) { return "${pad}null" }

    if ($InputObject -is [bool]) {
        return $pad + ($(if ($InputObject) { 'true' } else { 'false' }))
    }

    if ($InputObject -is [int] -or $InputObject -is [long] -or $InputObject -is [double] -or $InputObject -is [decimal]) {
        return "$pad$InputObject"
    }

    if ($InputObject -is [datetime]) {
        return "$pad$(($InputObject.ToUniversalTime().ToString('o')))"
    }

    if ($InputObject -is [string]) {
        $s = $InputObject -replace '\\', '\\\\' -replace '"', '\"' -replace "`r", '' -replace "`n", '\n'
        return "${pad}`"$s`""
    }

    if ($InputObject -is [System.Collections.IDictionary] -or
        ($InputObject -is [psobject] -and $InputObject.PSObject.Properties.Count -ge 0 -and
         -not ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string] -or $InputObject -is [hashtable])))) {

        # Treat PSCustomObject / hashtable as mapping
        $isDict = $InputObject -is [System.Collections.IDictionary]
        $lines = New-Object System.Collections.Generic.List[string]

        $keys = if ($isDict) { @($InputObject.Keys) } else { @($InputObject.PSObject.Properties.Name) }
        if ($keys.Count -eq 0) { return "${pad}{}" }

        foreach ($k in $keys) {
            $v = if ($isDict) { $InputObject[$k] } else { $InputObject.$k }
            $key = [string]$k
            if ($null -eq $v -or $v -is [ValueType] -or $v -is [string] -or $v -is [datetime] -or $v -is [bool]) {
                $rendered = ConvertTo-SimpleYaml -InputObject $v -Indent 0 -MaxDepth $MaxDepth
                [void]$lines.Add("${pad}${key}: $rendered")
            }
            elseif ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string]) -and -not ($v -is [System.Collections.IDictionary])) {
                [void]$lines.Add("${pad}${key}:")
                $arr = @($v)
                if ($arr.Count -eq 0) {
                    [void]$lines.Add("${pad}  []")
                }
                else {
                    foreach ($item in $arr) {
                        if ($item -is [ValueType] -or $item -is [string] -or $null -eq $item -or $item -is [bool] -or $item -is [datetime]) {
                            $ir = ConvertTo-SimpleYaml -InputObject $item -Indent 0 -MaxDepth $MaxDepth
                            [void]$lines.Add("${pad}  - $ir")
                        }
                        else {
                            [void]$lines.Add("${pad}  -")
                            $nested = ConvertTo-SimpleYaml -InputObject $item -Indent ($Indent + 4) -MaxDepth $MaxDepth
                            foreach ($nl in ($nested -split "`n")) {
                                [void]$lines.Add($nl)
                            }
                        }
                    }
                }
            }
            else {
                [void]$lines.Add("${pad}${key}:")
                $nested = ConvertTo-SimpleYaml -InputObject $v -Indent ($Indent + 2) -MaxDepth $MaxDepth
                foreach ($nl in ($nested -split "`n")) {
                    [void]$lines.Add($nl)
                }
            }
        }
        return ($lines -join "`n")
    }

    if ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string])) {
        $lines = New-Object System.Collections.Generic.List[string]
        $arr = @($InputObject)
        if ($arr.Count -eq 0) { return "${pad}[]" }
        foreach ($item in $arr) {
            if ($item -is [ValueType] -or $item -is [string] -or $null -eq $item -or $item -is [bool] -or $item -is [datetime]) {
                $ir = ConvertTo-SimpleYaml -InputObject $item -Indent 0 -MaxDepth $MaxDepth
                [void]$lines.Add("${pad}- $ir")
            }
            else {
                [void]$lines.Add("${pad}-")
                $nested = ConvertTo-SimpleYaml -InputObject $item -Indent ($Indent + 2) -MaxDepth $MaxDepth
                foreach ($nl in ($nested -split "`n")) {
                    [void]$lines.Add($nl)
                }
            }
        }
        return ($lines -join "`n")
    }

    return "$pad`"$(([string]$InputObject) -replace '"', '\"')`""
}

function Get-ExchangeEnvironmentInfo {
    $info = [ordered]@{
        CollectedAtUtc     = [datetime]::UtcNow.ToString('o')
        MachineName        = $env:COMPUTERNAME
        UserName           = $env:USERNAME
        PowerShellVersion  = $PSVersionTable.PSVersion.ToString()
        IsDryRun           = Test-IsDryRun
        ExchangeVersion    = $null
        ExchangeSnapins    = @()
        ExchangeModule     = $null
        Notes              = @()
    }

    try {
        $snap = Get-PSSnapin -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'Exchange' }
        if ($snap) {
            $info.ExchangeSnapins = @($snap | ForEach-Object { $_.Name })
        }
    }
    catch { }

    try {
        $mod = Get-Module -Name '*Exchange*' -ErrorAction SilentlyContinue
        if ($mod) {
            $info.ExchangeModule = @($mod | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Version = $_.Version.ToString() } })
        }
    }
    catch { }

    # Best-effort version probes
    foreach ($cmd in @('Get-ExchangeServer', 'Get-OrganizationConfig')) {
        if (Get-Command -Name $cmd -ErrorAction SilentlyContinue) {
            try {
                if ($cmd -eq 'Get-ExchangeServer') {
                    $srv = @(Get-ExchangeServer -ErrorAction Stop | Select-Object -First 1)
                    if ($srv) {
                        $info.ExchangeVersion = $srv[0].AdminDisplayVersion.ToString()
                    }
                }
            }
            catch {
                $info.Notes += "Version probe via $cmd failed: $($_.Exception.Message)"
            }
            break
        }
    }

    if (-not (Get-Command -Name 'Get-OrganizationConfig' -ErrorAction SilentlyContinue) -and -not (Test-IsDryRun)) {
        $info.Notes += 'EMS cmdlets not detected. Run from Exchange Management Shell or remote EMS session.'
    }

    return [pscustomobject]$info
}

function Invoke-ExportSection {
    <#
    .SYNOPSIS
        Runs a section collector scriptblock; saves output and updates the manifest.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$SectionId,

        [Parameter(Mandatory)]
        [string]$Category, # org | mailbox | edge | meta

        [Parameter(Mandatory)]
        [string]$Description,

        [Parameter(Mandatory)]
        [scriptblock]$Script,

        [Parameter()]
        [string]$RequiresNote,

        [Parameter()]
        [string[]]$Formats,

        [Parameter(Mandatory)]
        [string]$CategoryPath,

        [Parameter(Mandatory)]
        [System.Collections.IList]$ManifestSections
    )

    $started = [datetime]::UtcNow
    $entry = [ordered]@{
        Id            = $SectionId
        Category      = $Category
        Description   = $Description
        RequiresNote  = $RequiresNote
        Status        = 'pending'
        StartedAtUtc  = $started.ToString('o')
        FinishedAtUtc = $null
        DurationMs    = $null
        Files         = @()
        Error         = $null
        ItemCount     = 0
        SkippedReason = $null
    }

    Write-Host "[$Category/$SectionId] $Description" -ForegroundColor Cyan

    if (Test-IsDryRun) {
        $entry.Status = 'dry-run'
        $entry.SkippedReason = 'DryRun/WhatIf — cmdlet not invoked'
        $placeholder = [pscustomobject]@{
            Section     = $SectionId
            DryRun      = $true
            Description = $Description
            SchemaHint  = 'Live run populates this file with sanitized EMS objects'
        }
        $files = Save-ExportData -BasePath $CategoryPath -Name $SectionId -Data $placeholder -Formats $Formats
        $entry.Files = $files
        $entry.FinishedAtUtc = [datetime]::UtcNow.ToString('o')
        $entry.DurationMs = [int]([datetime]::UtcNow - $started).TotalMilliseconds
        [void]$ManifestSections.Add([pscustomobject]$entry)
        return
    }

    try {
        $raw = & $Script
        $safe = ConvertTo-SafeObject -InputObject $raw -MaxDepth $Depth
        $count = 0
        if ($null -eq $safe) {
            $count = 0
        }
        elseif ($safe -is [System.Collections.IEnumerable] -and -not ($safe -is [string]) -and -not ($safe -is [System.Collections.IDictionary]) -and -not ($safe.PSObject.TypeNames -contains 'System.Management.Automation.PSCustomObject' -and $safe -isnot [array])) {
            $count = @($safe).Count
        }
        elseif ($safe -is [array]) {
            $count = $safe.Count
        }
        else {
            $count = 1
        }

        $files = Save-ExportData -BasePath $CategoryPath -Name $SectionId -Data $safe -Formats $Formats
        $entry.Files = $files
        $entry.ItemCount = $count
        $entry.Status = 'ok'
    }
    catch {
        $entry.Status = 'error'
        $entry.Error = $_.Exception.Message
        Write-Warning "[$Category/$SectionId] $($_.Exception.Message)"
        $errObj = [pscustomobject]@{
            Section = $SectionId
            Error   = $_.Exception.Message
            Type    = $_.Exception.GetType().FullName
        }
        $files = Save-ExportData -BasePath $CategoryPath -Name "$SectionId.error" -Data $errObj -Formats @('Json')
        $entry.Files = $files
    }

    $entry.FinishedAtUtc = [datetime]::UtcNow.ToString('o')
    $entry.DurationMs = [int]([datetime]::UtcNow - $started).TotalMilliseconds
    [void]$ManifestSections.Add([pscustomobject]$entry)
}

function Save-ExportData {
    param(
        [string]$BasePath,
        [string]$Name,
        [object]$Data,
        [string[]]$Formats
    )

    $written = @()
    if (-not (Test-Path -LiteralPath $BasePath)) {
        New-Item -ItemType Directory -Path $BasePath -Force | Out-Null
    }

    foreach ($fmt in $Formats) {
        switch ($fmt) {
            'Json' {
                $path = Join-Path $BasePath "$Name.json"
                try {
                    $json = $Data | ConvertTo-Json -Depth $Depth -Compress:$false
                    # UTF-8 without BOM for broader tooling compatibility
                    $utf8 = New-Object System.Text.UTF8Encoding $false
                    [System.IO.File]::WriteAllText($path, $json, $utf8)
                    $written += $path
                }
                catch {
                    Write-Warning "JSON write failed for ${Name}: $($_.Exception.Message)"
                }
            }
            'Xml' {
                $path = Join-Path $BasePath "$Name.clixml"
                try {
                    $Data | Export-Clixml -Path $path -Depth $Depth -ErrorAction Stop
                    $written += $path
                }
                catch {
                    Write-Warning "Clixml write failed for ${Name}: $($_.Exception.Message)"
                }
            }
            'Yaml' {
                $path = Join-Path $BasePath "$Name.yaml"
                try {
                    $yaml = ConvertTo-SimpleYaml -InputObject $Data -Indent 0 -MaxDepth $Depth
                    $utf8 = New-Object System.Text.UTF8Encoding $false
                    [System.IO.File]::WriteAllText($path, $yaml, $utf8)
                    $written += $path
                }
                catch {
                    Write-Warning "YAML write failed for ${Name}: $($_.Exception.Message)"
                }
            }
        }
    }
    return $written
}

function Select-ServerFilter {
    param($Servers)
    if ([string]::IsNullOrWhiteSpace($ComputerName)) {
        return @($Servers)
    }
    return @($Servers | Where-Object {
            $_.Name -like $ComputerName -or
            $_.Fqdn -like $ComputerName -or
            ($_.AdminDisplayVersion -and $_.Name -eq $ComputerName)
        })
}

#endregion

#region Bootstrap

$script:Formats = Get-NormalizedFormats -Requested $Format
$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$exportRoot = Join-Path -Path $OutputPath -ChildPath "export-$runStamp"
$paths = @{
    Root    = $exportRoot
    Org     = Join-Path $exportRoot 'org'
    Mailbox = Join-Path $exportRoot 'mailbox'
    Edge    = Join-Path $exportRoot 'edge'
    Meta    = Join-Path $exportRoot 'meta'
}

Write-Host "=== Export-ExchangeConfig ===" -ForegroundColor Green
Write-Host "Output : $exportRoot"
Write-Host "Formats: $($script:Formats -join ', ')"
Write-Host "DryRun : $(Test-IsDryRun)"

foreach ($p in $paths.Values) {
    if (-not (Test-Path -LiteralPath $p)) {
        New-Item -ItemType Directory -Path $p -Force | Out-Null
    }
}

$manifestSections = New-Object System.Collections.Generic.List[object]
$envInfo = Get-ExchangeEnvironmentInfo
Save-ExportData -BasePath $paths.Meta -Name 'environment' -Data $envInfo -Formats $script:Formats | Out-Null

#endregion

#region Organization

Invoke-ExportSection -SectionId 'organization-config' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Organization configuration (Get-OrganizationConfig)' `
    -RequiresNote 'Mailbox/Management Shell; Organization Management / View-Only' `
    -Script {
        Get-OrganizationConfig
    }

Invoke-ExportSection -SectionId 'accepted-domains' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Accepted Domains' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script { Get-AcceptedDomain }

Invoke-ExportSection -SectionId 'email-address-policies' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Email Address Policies' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script { Get-EmailAddressPolicy }

Invoke-ExportSection -SectionId 'remote-domains' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Remote Domains' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script { Get-RemoteDomain }

Invoke-ExportSection -SectionId 'transport-config' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Transport Config (org)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script { Get-TransportConfig }

Invoke-ExportSection -SectionId 'send-connectors' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Send Connectors (org-wide)' `
    -RequiresNote 'Mailbox/Management Shell; Edge subscription connectors also appear here when subscribed' `
    -Script { Get-SendConnector }

Invoke-ExportSection -SectionId 'receive-connectors-org' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Receive Connectors (all visible)' `
    -RequiresNote 'Mailbox/Management Shell — lists all visible receive connectors' `
    -Script {
        if ($ComputerName) {
            Get-ReceiveConnector -Server $ComputerName -ErrorAction SilentlyContinue
            if (-not $?) { Get-ReceiveConnector | Where-Object { $_.Server -like $ComputerName -or $_.Identity -like "*$ComputerName*" } }
        }
        else {
            Get-ReceiveConnector
        }
    }

Invoke-ExportSection -SectionId 'address-lists' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Address Lists / GAL (high-level)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        [pscustomobject]@{
            AddressLists      = @(Get-AddressList -ErrorAction SilentlyContinue | Select-Object Name, DisplayName, RecipientFilter, RecipientFilterApplied, Container, Identity)
            GlobalAddressList = @(Get-GlobalAddressList -ErrorAction SilentlyContinue | Select-Object Name, RecipientFilter, RecipientFilterApplied, Identity)
            OfflineAddressBook = @(Get-OfflineAddressBook -ErrorAction SilentlyContinue | Select-Object Name, AddressLists, VirtualDirectories, Identity, GeneratingMailbox)
        }
    }

Invoke-ExportSection -SectionId 'federation-hybrid-auth' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Federation / Hybrid / Auth (best-effort)' `
    -RequiresNote 'Mailbox/Management Shell; cmdlets may be absent without hybrid' `
    -Script {
        $result = [ordered]@{
            FederationTrust          = $null
            FederatedOrganizationId  = $null
            OrganizationRelationship = $null
            IntraOrganizationConnector = $null
            HybridConfiguration      = $null
            AuthServer               = $null
            AuthConfig               = $null
            AvailabilityAddressSpace = $null
            SharingPolicy            = $null
            Errors                   = @()
        }
        $map = @{
            FederationTrust            = 'Get-FederationTrust'
            FederatedOrganizationId    = 'Get-FederatedOrganizationIdentifier'
            OrganizationRelationship   = 'Get-OrganizationRelationship'
            IntraOrganizationConnector = 'Get-IntraOrganizationConnector'
            HybridConfiguration        = 'Get-HybridConfiguration'
            AuthServer                 = 'Get-AuthServer'
            AuthConfig                 = 'Get-AuthConfig'
            AvailabilityAddressSpace   = 'Get-AvailabilityAddressSpace'
            SharingPolicy              = 'Get-SharingPolicy'
        }
        foreach ($key in $map.Keys) {
            $cmd = $map[$key]
            if (Get-Command -Name $cmd -ErrorAction SilentlyContinue) {
                try {
                    $result[$key] = @( & $cmd -ErrorAction Stop )
                }
                catch {
                    $result.Errors += "$cmd : $($_.Exception.Message)"
                }
            }
            else {
                $result.Errors += "$cmd : cmdlet not available"
            }
        }
        [pscustomobject]$result
    }

Invoke-ExportSection -SectionId 'certificates' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Exchange certificates inventory (thumbprints OK; no private keys)' `
    -RequiresNote 'Mailbox/Management Shell; Get-ExchangeCertificate' `
    -Script {
        $certs = @()
        $servers = @()
        try { $servers = Select-ServerFilter -Servers (Get-ExchangeServer) } catch { $servers = @() }

        if ($servers.Count -gt 0) {
            foreach ($s in $servers) {
                try {
                    $certs += @(Get-ExchangeCertificate -Server $s.Name -ErrorAction Stop |
                        Select-Object @{n='Server';e={$s.Name}}, Thumbprint, Subject, Issuer, NotBefore, NotAfter, Status, Services, IsSelfSigned, HasPrivateKey, CertificateDomains, FriendlyName)
                }
                catch {
                    $certs += [pscustomobject]@{ Server = $s.Name; Error = $_.Exception.Message }
                }
            }
        }
        else {
            # Local / Edge fallback
            $certs = @(Get-ExchangeCertificate -ErrorAction Stop |
                Select-Object Thumbprint, Subject, Issuer, NotBefore, NotAfter, Status, Services, IsSelfSigned, HasPrivateKey, CertificateDomains, FriendlyName)
        }
        $certs
    }

Invoke-ExportSection -SectionId 'retention-journaling-filtering' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Retention, journaling, malware/content filtering (best-effort)' `
    -RequiresNote 'Mailbox/Management Shell; some cmdlets depend on version/roles' `
    -Script {
        $r = [ordered]@{
            RetentionPolicy        = $null
            RetentionPolicyTag     = $null
            JournalRule            = $null
            MalwareFilteringServer = $null
            MalwareFilteringPolicy = $null
            ContentFilterConfig    = $null
            ContentFilterPhrase    = $null
            SenderFilterConfig     = $null
            RecipientFilterConfig  = $null
            SenderReputationConfig = $null
            AttachmentFilterEntry  = $null
            Errors                 = @()
        }
        $map = @{
            RetentionPolicy        = 'Get-RetentionPolicy'
            RetentionPolicyTag     = 'Get-RetentionPolicyTag'
            JournalRule            = 'Get-JournalRule'
            MalwareFilteringServer = 'Get-MalwareFilteringServer'
            MalwareFilteringPolicy = 'Get-MalwareFilteringPolicy'
            ContentFilterConfig    = 'Get-ContentFilterConfig'
            ContentFilterPhrase    = 'Get-ContentFilterPhrase'
            SenderFilterConfig     = 'Get-SenderFilterConfig'
            RecipientFilterConfig  = 'Get-RecipientFilterConfig'
            SenderReputationConfig = 'Get-SenderReputationConfig'
            AttachmentFilterEntry  = 'Get-AttachmentFilterEntry'
        }
        foreach ($key in $map.Keys) {
            $cmd = $map[$key]
            if (Get-Command $cmd -ErrorAction SilentlyContinue) {
                try { $r[$key] = @( & $cmd -ErrorAction Stop ) }
                catch { $r.Errors += "$cmd : $($_.Exception.Message)" }
            }
            else {
                $r.Errors += "$cmd : cmdlet not available"
            }
        }
        [pscustomobject]$r
    }

Invoke-ExportSection -SectionId 'dag-availability' -Category 'org' -CategoryPath $paths.Org -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'DAG / Database Availability (org objects)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $r = [ordered]@{
            DatabaseAvailabilityGroup      = $null
            DatabaseAvailabilityGroupNetwork = $null
            Errors                         = @()
        }
        if (Get-Command Get-DatabaseAvailabilityGroup -ErrorAction SilentlyContinue) {
            try { $r.DatabaseAvailabilityGroup = @(Get-DatabaseAvailabilityGroup -Status -ErrorAction Stop) }
            catch {
                try { $r.DatabaseAvailabilityGroup = @(Get-DatabaseAvailabilityGroup -ErrorAction Stop) }
                catch { $r.Errors += $_.Exception.Message }
            }
        }
        else { $r.Errors += 'Get-DatabaseAvailabilityGroup not available' }

        if (Get-Command Get-DatabaseAvailabilityGroupNetwork -ErrorAction SilentlyContinue) {
            try { $r.DatabaseAvailabilityGroupNetwork = @(Get-DatabaseAvailabilityGroupNetwork -ErrorAction Stop) }
            catch { $r.Errors += $_.Exception.Message }
        }
        [pscustomobject]$r
    }

#endregion

#region Mailbox servers

Invoke-ExportSection -SectionId 'exchange-servers' -Category 'mailbox' -CategoryPath $paths.Mailbox -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Exchange servers / Mailbox role inventory' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $all = @(Get-ExchangeServer)
        $filtered = Select-ServerFilter -Servers $all
        $filtered | Select-Object Name, Fqdn, ServerRole, Edition, AdminDisplayVersion, Site, IsMailboxServer, IsClientAccessServer, IsUnifiedMessagingServer, IsHubTransportServer, IsEdgeServer, OrganizationalUnit, WhenCreated, WhenChanged
    }

Invoke-ExportSection -SectionId 'mailbox-databases' -Category 'mailbox' -CategoryPath $paths.Mailbox -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Mailbox databases and copies (high-level mount status)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $dbs = @(Get-MailboxDatabase -Status -ErrorAction SilentlyContinue)
        if (-not $dbs) { $dbs = @(Get-MailboxDatabase -ErrorAction Stop) }
        if ($ComputerName) {
            $dbs = @($dbs | Where-Object { $_.Server -like $ComputerName -or $_.MountedOnServer -like $ComputerName })
        }
        $copies = @()
        if (Get-Command Get-MailboxDatabaseCopyStatus -ErrorAction SilentlyContinue) {
            foreach ($db in $dbs) {
                try {
                    $copies += @(Get-MailboxDatabaseCopyStatus -Identity $db.Name -ErrorAction SilentlyContinue |
                        Select-Object Name, Status, MailboxServer, ActiveCopy, CopyQueueLength, ReplayQueueLength, ContentIndexState, Identity)
                }
                catch { }
            }
        }
        [pscustomobject]@{
            Databases = @($dbs | Select-Object Name, Server, Mounted, MountedOnServer, EdbFilePath, LogFolderPath, CircularLoggingEnabled, MasterServerOrAvailabilityGroup, MasterType, PreferServerForAutoActivation, ReplicationType, Guid)
            Copies    = $copies
        }
    }

Invoke-ExportSection -SectionId 'virtual-directories' -Category 'mailbox' -CategoryPath $paths.Mailbox -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'OWA/ECP/ActiveSync/OAB/EWS/Powershell/Autodiscover virtual directories (URLs summary)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $serverParam = @{}
        # Many Get-*VirtualDirectory accept -Server
        $collect = {
            param($Cmdlet, $Select)
            if (-not (Get-Command $Cmdlet -ErrorAction SilentlyContinue)) { return @() }
            try {
                if ($ComputerName) {
                    return @( & $Cmdlet -Server $ComputerName -ErrorAction Stop | Select-Object $Select )
                }
                return @( & $Cmdlet -ErrorAction Stop | Select-Object $Select )
            }
            catch {
                try { return @( & $Cmdlet -ErrorAction Stop | Select-Object $Select ) }
                catch { return @([pscustomobject]@{ Cmdlet = $Cmdlet; Error = $_.Exception.Message }) }
            }
        }

        $common = @(
            'Server', 'Name', 'InternalUrl', 'ExternalUrl',
            'InternalAuthenticationMethods', 'ExternalAuthenticationMethods',
            'BasicAuthentication', 'WindowsAuthentication', 'DigestAuthentication',
            'AdfsAuthentication', 'OAuthAuthentication', 'Identity'
        )

        [pscustomobject]@{
            OwaVirtualDirectory          = & $collect 'Get-OwaVirtualDirectory' $common
            EcpVirtualDirectory          = & $collect 'Get-EcpVirtualDirectory' $common
            ActiveSyncVirtualDirectory   = & $collect 'Get-ActiveSyncVirtualDirectory' ($common + @('RemoteDocumentsActionForUnknownServers'))
            OabVirtualDirectory          = & $collect 'Get-OabVirtualDirectory' ($common + @('OfflineAddressBooks', 'RequireSSL', 'PollInterval'))
            WebServicesVirtualDirectory  = & $collect 'Get-WebServicesVirtualDirectory' ($common + @('MRSProxyEnabled'))
            PowerShellVirtualDirectory   = & $collect 'Get-PowerShellVirtualDirectory' $common
            AutodiscoverVirtualDirectory = & $collect 'Get-AutodiscoverVirtualDirectory' $common
            MAPIVirtualDirectory         = & $collect 'Get-MapiVirtualDirectory' $common
            ClientAccessService          = $(
                if (Get-Command Get-ClientAccessService -ErrorAction SilentlyContinue) {
                    if ($ComputerName) { @(Get-ClientAccessService -Identity $ComputerName -ErrorAction SilentlyContinue) }
                    else { @(Get-ClientAccessService -ErrorAction SilentlyContinue) }
                }
                else { @() }
            )
        }
    }

Invoke-ExportSection -SectionId 'server-transport' -Category 'mailbox' -CategoryPath $paths.Mailbox -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Server transport settings and mailbox-server receive connectors' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $servers = @()
        try { $servers = Select-ServerFilter -Servers (Get-ExchangeServer | Where-Object { $_.ServerRole -match 'Mailbox|HubTransport' -or $_.IsMailboxServer }) }
        catch { }

        $transportService = @()
        $frontend = @()
        $recv = @()

        foreach ($s in $servers) {
            if (Get-Command Get-TransportService -ErrorAction SilentlyContinue) {
                try { $transportService += @(Get-TransportService -Identity $s.Name -ErrorAction SilentlyContinue) } catch { }
            }
            if (Get-Command Get-FrontendTransportService -ErrorAction SilentlyContinue) {
                try { $frontend += @(Get-FrontendTransportService -Identity $s.Name -ErrorAction SilentlyContinue) } catch { }
            }
            try { $recv += @(Get-ReceiveConnector -Server $s.Name -ErrorAction SilentlyContinue) } catch { }
        }

        if ($servers.Count -eq 0) {
            if (Get-Command Get-TransportService -ErrorAction SilentlyContinue) {
                try { $transportService = @(Get-TransportService) } catch { }
            }
            if (Get-Command Get-FrontendTransportService -ErrorAction SilentlyContinue) {
                try { $frontend = @(Get-FrontendTransportService) } catch { }
            }
        }

        [pscustomobject]@{
            TransportService         = $transportService
            FrontendTransportService = $frontend
            ReceiveConnectors        = $recv
        }
    }

Invoke-ExportSection -SectionId 'mailbox-services-auth' -Category 'mailbox' -CategoryPath $paths.Mailbox -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Client access / authentication related settings (best-effort)' `
    -RequiresNote 'Mailbox/Management Shell' `
    -Script {
        $r = [ordered]@{
            OutlookProvider     = $null
            OutlookAnywhere     = $null
            ActiveSyncMailboxPolicy = $null
            MobileDeviceMailboxPolicy = $null
            OauthHttpClient = $null
            PartnerApplication = $null
            Errors = @()
        }
        $map = @{
            OutlookProvider           = 'Get-OutlookProvider'
            OutlookAnywhere           = 'Get-OutlookAnywhere'
            ActiveSyncMailboxPolicy   = 'Get-ActiveSyncMailboxPolicy'
            MobileDeviceMailboxPolicy = 'Get-MobileDeviceMailboxPolicy'
            PartnerApplication        = 'Get-PartnerApplication'
        }
        foreach ($k in $map.Keys) {
            $cmd = $map[$k]
            if (Get-Command $cmd -ErrorAction SilentlyContinue) {
                try {
                    if ($ComputerName -and $cmd -in @('Get-OutlookAnywhere')) {
                        $r[$k] = @( & $cmd -Server $ComputerName -ErrorAction Stop )
                    }
                    else {
                        $r[$k] = @( & $cmd -ErrorAction Stop )
                    }
                }
                catch { $r.Errors += "$cmd : $($_.Exception.Message)" }
            }
            else { $r.Errors += "$cmd : not available" }
        }
        [pscustomobject]$r
    }

#endregion

#region Edge Transport

Invoke-ExportSection -SectionId 'edge-subscriptions' -Category 'edge' -CategoryPath $paths.Edge -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Edge Subscriptions and subscribed Edge servers' `
    -RequiresNote 'Run from Mailbox/Management Shell with an active Edge Subscription (Get-EdgeSubscription). On Edge itself Get-EdgeSubscription usually does not apply.' `
    -Script {
        $subs = @()
        if (Get-Command Get-EdgeSubscription -ErrorAction SilentlyContinue) {
            $subs = @(Get-EdgeSubscription -ErrorAction Stop)
        }
        else {
            throw 'Get-EdgeSubscription cmdlet not available in this shell'
        }

        $edgeSend = @()
        try {
            $edgeSend = @(Get-SendConnector -ErrorAction SilentlyContinue | Where-Object {
                    $_.Name -match 'Edge|to Internet|Inbound from' -or
                    $_.SourceTransportServers -match 'Edge' -or
                    $_.IsScopedConnector -eq $false
                } | Select-Object Name, Identity, Enabled, AddressSpaces, SourceTransportServers, SmartHosts, DnsRoutingEnabled, IsScopedConnector, ConnectedDomains)
        }
        catch { }

        [pscustomobject]@{
            EdgeSubscriptions          = $subs
            RelatedSendConnectorsHint  = $edgeSend
            Note                       = 'RelatedSendConnectorsHint is heuristic; full send connector dump is under org/send-connectors'
        }
    }

Invoke-ExportSection -SectionId 'edge-local-transport' -Category 'edge' -CategoryPath $paths.Edge -Formats $script:Formats -ManifestSections $manifestSections `
    -Description 'Standalone / local Edge transport settings (agents, connectors, accepted domains)' `
    -RequiresNote 'BEST run LOCALLY on the Edge Transport server (with or without subscription). From Mailbox shell, local Edge objects may be invisible.' `
    -Script {
        $r = [ordered]@{
            IsLikelyEdgeShell    = $false
            TransportAgents      = $null
            ReceiveConnectors    = $null
            SendConnectors       = $null
            AcceptedDomains      = $null
            TransportConfig      = $null
            EdgeSyncServiceConfig = $null
            Errors               = @()
            ExecutionHint        = 'Run on Edge server for complete local picture'
        }

        try {
            $local = Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction SilentlyContinue
            if ($local -and ($local.ServerRole -match 'Edge' -or $local.IsEdgeServer)) {
                $r.IsLikelyEdgeShell = $true
            }
        }
        catch { }

        $probes = @{
            TransportAgents       = 'Get-TransportAgent'
            ReceiveConnectors     = 'Get-ReceiveConnector'
            SendConnectors        = 'Get-SendConnector'
            AcceptedDomains       = 'Get-AcceptedDomain'
            TransportConfig       = 'Get-TransportConfig'
            EdgeSyncServiceConfig = 'Get-EdgeSyncServiceConfig'
        }
        foreach ($k in $probes.Keys) {
            $cmd = $probes[$k]
            if (Get-Command $cmd -ErrorAction SilentlyContinue) {
                try { $r[$k] = @( & $cmd -ErrorAction Stop ) }
                catch { $r.Errors += "$cmd : $($_.Exception.Message)" }
            }
            else {
                $r.Errors += "$cmd : not available"
            }
        }
        [pscustomobject]$r
    }

#endregion

#region Manifest

$finished = [datetime]::UtcNow
$manifest = [pscustomobject][ordered]@{
    SchemaVersion   = '1.0.0'
    Tool            = 'Export-ExchangeConfig.ps1'
    CollectedAtUtc  = $envInfo.CollectedAtUtc
    FinishedAtUtc   = $finished.ToString('o')
    ExportRoot      = $exportRoot
    Formats         = $script:Formats
    ComputerNameFilter = $ComputerName
    IsDryRun        = Test-IsDryRun
    Environment     = $envInfo
    Sections        = @($manifestSections)
    Summary         = [pscustomobject]@{
        Total     = $manifestSections.Count
        Ok        = @($manifestSections | Where-Object Status -eq 'ok').Count
        Error     = @($manifestSections | Where-Object Status -eq 'error').Count
        DryRun    = @($manifestSections | Where-Object Status -eq 'dry-run').Count
    }
    SecretsPolicy   = 'Credentials, SecureString, private keys and password-like properties are redacted. Certificate thumbprints are retained.'
}

# Always write manifest as JSON (+ other formats)
Save-ExportData -BasePath $paths.Meta -Name 'manifest' -Data $manifest -Formats $script:Formats | Out-Null
# Always ensure JSON manifest exists even if Format=Xml only
if ($script:Formats -notcontains 'Json') {
    Save-ExportData -BasePath $paths.Meta -Name 'manifest' -Data $manifest -Formats @('Json') | Out-Null
}

$index = [pscustomobject][ordered]@{
    ExportRoot = $exportRoot
    Manifest   = (Join-Path $paths.Meta 'manifest.json')
    Categories = @{
        org     = $paths.Org
        mailbox = $paths.Mailbox
        edge    = $paths.Edge
        meta    = $paths.Meta
    }
    Summary    = $manifest.Summary
}
$utf8 = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText((Join-Path $exportRoot 'INDEX.json'), ($index | ConvertTo-Json -Depth 5), $utf8)

Write-Host ""
Write-Host "Done. Manifest: $(Join-Path $paths.Meta 'manifest.json')" -ForegroundColor Green
Write-Host "Index   : $(Join-Path $exportRoot 'INDEX.json')"
Write-Host "Summary : OK=$($manifest.Summary.Ok) Error=$($manifest.Summary.Error) DryRun=$($manifest.Summary.DryRun) / Total=$($manifest.Summary.Total)"

#endregion
