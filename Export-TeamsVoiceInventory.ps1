<#
.SYNOPSIS
    Exports all Teams Auto Attendants and Call Queues, including linked resource accounts,
    phone numbers and the links between Auto Attendants and Call Queues.

.DESCRIPTION
    Uses only cmdlets from the MicrosoftTeams PowerShell module (no Graph API):
      - Get-CsAutoAttendant
      - Get-CsCallQueue
      - Get-CsOnlineApplicationInstance   (resource accounts)
      - Get-CsOnlineUser                  (only to resolve user targets to a readable name)

    Output: one Excel file (ImportExcel module) with the worksheets:
      - Summary          - totals and points of attention
      - AutoAttendants   - one row per AA, with resource account(s), phone number(s) and linked Call Queues
      - CallQueues       - one row per CQ, with resource account(s), phone number(s) and the AA(s) that call it
      - AA_Links         - one row per menu option in an AA (where does each option go)
    If ImportExcel is not installed, the script falls back to three CSV files.
    Install it with: Install-Module ImportExcel -Scope CurrentUser

.PARAMETER OutputPath
    Folder where the output is saved. Default: .\TeamsVoiceExport_<date>

.PARAMETER SkipConnect
    Skip Connect-MicrosoftTeams (use this if you are already connected).

.EXAMPLE
    .\Export-TeamsVoiceInventory.ps1
    .\Export-TeamsVoiceInventory.ps1 -OutputPath C:\Temp\TeamsExport -SkipConnect
.NOTES
    Author  : Mitchell Bakker
    Version : 1.0
    Date    : 02-12-2026
  
    Prerequisites:
      - MicrosoftTeams PowerShell module installed
      - ImportExcel module installed, or permissions via powershell to let script install it automatically
      - Connected to Teams via Connect-MicrosoftTeams
      - Sufficient admin permissions to read AA/CQ/Resource Account configuration
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path (Get-Location) ("TeamsVoiceExport_{0:yyyyMMdd_HHmm}" -f (Get-Date))),
    [switch]$SkipConnect
)

$ErrorActionPreference = 'Stop'

# --- Module and connection ----------------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) {
    throw "Module 'MicrosoftTeams' is not installed. Install it with: Install-Module MicrosoftTeams -Scope CurrentUser"
}
Import-Module MicrosoftTeams

if (-not $SkipConnect) {
    Connect-MicrosoftTeams | Out-Null
}

if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath | Out-Null
}

# --- Helper functions ---------------------------------------------------------------------
function Get-AllPaged {
    # Retrieves all results in blocks of 100 (Get-CsAutoAttendant / Get-CsCallQueue are paged).
    param([Parameter(Mandatory)][scriptblock]$Command, [int]$PageSize = 100)
    $all  = New-Object System.Collections.ArrayList
    $skip = 0
    do {
        $page = @(& $Command $PageSize $skip)
        foreach ($p in $page) { [void]$all.Add($p) }
        $skip += $page.Count
    } while ($page.Count -eq $PageSize)
    return $all.ToArray()
}

$raCache   = @{}
$userCache = @{}

function Get-RA {
    param($Id)
    $k = "$Id".ToLower()
    if (-not $raCache.ContainsKey($k)) {
        try   { $raCache[$k] = Get-CsOnlineApplicationInstance -Identity $k -ErrorAction Stop }
        catch { $raCache[$k] = $null }
    }
    return $raCache[$k]
}

function Format-RA {
    # Turns a list of resource account ObjectIds into readable text with the UPN(s)
    param($Ids)
    $out = @()
    foreach ($id in @($Ids)) {
        if (-not $id) { continue }
        $ra = Get-RA $id
        if ($ra) { $out += "$($ra.UserPrincipalName)" }
        else     { $out += "$id (not found)" }
    }
    return ($out -join '; ')
}

function Format-RAPhone {
    # Returns the phone number(s) assigned to the resource account(s) (empty if there are none)
    param($Ids)
    $out = @()
    foreach ($id in @($Ids)) {
        if (-not $id) { continue }
        $ra = Get-RA $id
        if ($ra -and $ra.PhoneNumber) { $out += ("$($ra.PhoneNumber)" -replace '^tel:', '') }
    }
    return ($out -join '; ')
}

function Get-UserName {
    param($Id)
    $k = "$Id".ToLower()
    if (-not $userCache.ContainsKey($k)) {
        try   { $userCache[$k] = (Get-CsOnlineUser -Identity $k -ErrorAction Stop).UserPrincipalName }
        catch { $userCache[$k] = $k }
    }
    return $userCache[$k]
}

# --- Retrieve data ------------------------------------------------------------------------
Write-Host "Retrieving Auto Attendants..." -ForegroundColor Cyan
$allAA = Get-AllPaged { param($first, $skip) Get-CsAutoAttendant -First $first -Skip $skip -WarningAction SilentlyContinue }
Write-Host "  $($allAA.Count) found"

Write-Host "Retrieving Call Queues..." -ForegroundColor Cyan
$allCQ = Get-AllPaged { param($first, $skip) Get-CsCallQueue -First $first -Skip $skip -WarningAction SilentlyContinue }
Write-Host "  $($allCQ.Count) found"

# --- Lookup tables ------------------------------------------------------------------------
# Resource account ObjectId -> AA / CQ  and  Identity -> AA / CQ
$raToAA = @{}; $raToCQ = @{}; $aaById = @{}; $cqById = @{}

foreach ($aa in $allAA) {
    $aaById["$($aa.Identity)".ToLower()] = $aa
    foreach ($id in @($aa.ApplicationInstances)) { if ($id) { $raToAA["$id".ToLower()] = $aa } }
}
foreach ($cq in $allCQ) {
    $cqById["$($cq.Identity)".ToLower()] = $cq
    foreach ($id in @($cq.ApplicationInstances)) { if ($id) { $raToCQ["$id".ToLower()] = $cq } }
}

function Resolve-Target {
    # Translates a CallTarget (Type + Id) into a readable description of the target.
    param($Target)

    $type = "$($Target.Type)"
    $id   = "$($Target.Id)".ToLower()
    $res  = [ordered]@{ Kind = $type; Name = "$($Target.Id)"; ResourceAccounts = ''; PhoneNumbers = ''; CQ = $null; AA = $null }

    if ($type -in 'ApplicationEndpoint', 'ConfigurationEndpoint') {
        $cq = $null; $aa = $null
        if     ($raToCQ.ContainsKey($id)) { $cq = $raToCQ[$id] }
        elseif ($cqById.ContainsKey($id)) { $cq = $cqById[$id] }
        elseif ($raToAA.ContainsKey($id)) { $aa = $raToAA[$id] }
        elseif ($aaById.ContainsKey($id)) { $aa = $aaById[$id] }

        if ($cq) {
            $res.Kind = 'CallQueue'; $res.Name = $cq.Name; $res.CQ = $cq
            $res.ResourceAccounts = Format-RA $cq.ApplicationInstances
            $res.PhoneNumbers     = Format-RAPhone $cq.ApplicationInstances
        }
        elseif ($aa) {
            $res.Kind = 'AutoAttendant'; $res.Name = $aa.Name; $res.AA = $aa
            $res.ResourceAccounts = Format-RA $aa.ApplicationInstances
            $res.PhoneNumbers     = Format-RAPhone $aa.ApplicationInstances
        }
        else {
            $ra = Get-RA $id
            if ($ra) {
                $res.Name = $ra.UserPrincipalName
                $res.ResourceAccounts = Format-RA @($id)
                $res.PhoneNumbers     = Format-RAPhone @($id)
            }
        }
    }
    elseif ($type -eq 'User') {
        $res.Name = Get-UserName $id
    }
    elseif ($type -eq 'SharedVoicemail') {
        $res.Kind = 'SharedVoicemail'
        $res.Name = "$($Target.Id)"
    }
    elseif ($type -in 'ExternalPstn', 'Phone') {
        $res.Kind = 'PhoneNumber'
        $res.Name = ("$($Target.Id)" -replace '^tel:', '')
    }
    return [pscustomobject]$res
}

function Format-Target {
    param($Target)
    if (-not $Target) { return '' }
    $r = Resolve-Target $Target
    return "$($r.Kind): $($r.Name)"
}

# --- Process Auto Attendants --------------------------------------------------------------
Write-Host "Analyzing Auto Attendants..." -ForegroundColor Cyan
$aaRows    = New-Object System.Collections.ArrayList
$linkRows  = New-Object System.Collections.ArrayList
$cqInbound = @{}   # CQ Identity -> list of AA names that forward to it

foreach ($aa in $allAA) {

    # All call flows: default + others (after hours, holidays)
    $flows = @()
    if ($aa.DefaultCallFlow) { $flows += [pscustomobject]@{ Name = 'Default'; Flow = $aa.DefaultCallFlow } }
    foreach ($cf in @($aa.CallFlows)) {
        if ($cf) { $flows += [pscustomobject]@{ Name = "$($cf.Name)"; Flow = $cf } }
    }

    $linkedCQ = New-Object System.Collections.ArrayList
    $linkedAA = New-Object System.Collections.ArrayList

    foreach ($f in $flows) {
        foreach ($opt in @($f.Flow.Menu.MenuOptions)) {
            if (-not $opt -or -not $opt.CallTarget) { continue }

            $t = Resolve-Target $opt.CallTarget

            $dtmf = "$($opt.DtmfResponse)"

            [void]$linkRows.Add([pscustomobject][ordered]@{
                AutoAttendant          = $aa.Name
                CallFlow               = $f.Name
                MenuOption             = $dtmf
                Action                 = "$($opt.Action)"
                TargetType             = $t.Kind
                TargetName             = $t.Name
                TargetResourceAccounts = $t.ResourceAccounts
                TargetPhoneNumbers     = $t.PhoneNumbers
            })

            if ($t.Kind -eq 'CallQueue') {
                if (-not $linkedCQ.Contains($t.Name)) { [void]$linkedCQ.Add($t.Name) }
                $key = "$($t.CQ.Identity)".ToLower()
                if (-not $cqInbound.ContainsKey($key)) { $cqInbound[$key] = New-Object System.Collections.ArrayList }
                if (-not $cqInbound[$key].Contains($aa.Name)) { [void]$cqInbound[$key].Add($aa.Name) }
            }
            elseif ($t.Kind -eq 'AutoAttendant') {
                if (-not $linkedAA.Contains($t.Name)) { [void]$linkedAA.Add($t.Name) }
            }
        }
    }

    $raCount = @($aa.ApplicationInstances | Where-Object { $_ }).Count

    [void]$aaRows.Add([pscustomobject][ordered]@{
        Name                    = $aa.Name
        Identity                = "$($aa.Identity)"
        Language                = "$($aa.LanguageId)"
        TimeZone                = "$($aa.TimeZoneId)"
        HasResourceAccount      = if ($raCount -gt 0) { 'Yes' } else { 'No' }
        ResourceAccounts        = Format-RA $aa.ApplicationInstances
        PhoneNumbers            = Format-RAPhone $aa.ApplicationInstances
        LinkedToCallQueue       = if ($linkedCQ.Count -gt 0) { 'Yes' } else { 'No' }
        LinkedCallQueues        = ($linkedCQ -join '; ')
        LinkedAutoAttendants    = ($linkedAA -join '; ')
    })
}

# --- Process Call Queues ------------------------------------------------------------------
Write-Host "Analyzing Call Queues..." -ForegroundColor Cyan
$cqRows = New-Object System.Collections.ArrayList

foreach ($cq in $allCQ) {
    $key     = "$($cq.Identity)".ToLower()
    $inbound = if ($cqInbound.ContainsKey($key)) { @($cqInbound[$key]) } else { @() }
    $raCount = @($cq.ApplicationInstances | Where-Object { $_ }).Count

    $overflowTarget = ''
    $timeoutTarget  = ''
    $noAgentTarget  = ''
    if ($cq.OverflowActionTarget) { $overflowTarget = Format-Target $cq.OverflowActionTarget }
    if ($cq.TimeoutActionTarget)  { $timeoutTarget  = Format-Target $cq.TimeoutActionTarget }
    if ($cq.NoAgentActionTarget)  { $noAgentTarget  = Format-Target $cq.NoAgentActionTarget }

    [void]$cqRows.Add([pscustomobject][ordered]@{
        Name                       = $cq.Name
        Identity                   = "$($cq.Identity)"
        Language                   = "$($cq.LanguageId)"
        RoutingMethod              = "$($cq.RoutingMethod)"
        AgentCount                 = @($cq.Agents).Count
        DistributionListCount      = @($cq.DistributionLists | Where-Object { $_ }).Count
        HasResourceAccount         = if ($raCount -gt 0) { 'Yes' } else { 'No' }
        ResourceAccounts           = Format-RA $cq.ApplicationInstances
        PhoneNumbers               = Format-RAPhone $cq.ApplicationInstances
        LinkedToAutoAttendant      = if ($inbound.Count -gt 0) { 'Yes' } else { 'No' }
        CalledByAutoAttendants     = ($inbound -join '; ')
        OverflowAction             = "$($cq.OverflowAction)"
        OverflowTarget             = $overflowTarget
        TimeoutAction              = "$($cq.TimeoutAction)"
        TimeoutTarget              = $timeoutTarget
        NoAgentAction              = "$($cq.NoAgentAction)"
        NoAgentTarget              = $noAgentTarget
    })
}

# --- Export -------------------------------------------------------------------------------
$aaSorted   = @($aaRows   | Sort-Object Name)
$cqSorted   = @($cqRows   | Sort-Object Name)
$linkSorted = @($linkRows | Sort-Object AutoAttendant, CallFlow, MenuOption)

# --- Summary ------------------------------------------------------------------------------
$aaNoRA   = @($aaRows | Where-Object { $_.HasResourceAccount -eq 'No' }).Count
$cqNoRA   = @($cqRows | Where-Object { $_.HasResourceAccount -eq 'No' }).Count
$aaWithCQ = @($aaRows | Where-Object { $_.LinkedToCallQueue -eq 'Yes' }).Count
$cqNoAA   = @($cqRows | Where-Object { $_.LinkedToAutoAttendant -eq 'No' }).Count

$summary = @(
    [pscustomobject]@{ Item = 'Export date';                                  Value = (Get-Date -Format 'yyyy-MM-dd HH:mm') }
    [pscustomobject]@{ Item = 'Auto Attendants total';                        Value = $aaRows.Count }
    [pscustomobject]@{ Item = 'Auto Attendants without resource account';     Value = $aaNoRA }
    [pscustomobject]@{ Item = 'Auto Attendants forwarding to a Call Queue';    Value = $aaWithCQ }
    [pscustomobject]@{ Item = 'Call Queues total';                            Value = $cqRows.Count }
    [pscustomobject]@{ Item = 'Call Queues without resource account';          Value = $cqNoRA }
    [pscustomobject]@{ Item = 'Call Queues not called by any Auto Attendant';  Value = $cqNoAA }
)

Write-Host ""
Write-Host "================ Summary ================" -ForegroundColor Green
$summary | ForEach-Object { Write-Host ("{0,-45}: {1}" -f $_.Item, $_.Value) }
Write-Host ""

if (Get-Module -ListAvailable -Name ImportExcel) {
    Import-Module ImportExcel
    $xlsx = Join-Path $OutputPath ("TeamsVoiceInventory_{0:yyyyMMdd_HHmm}.xlsx" -f (Get-Date))
    if (Test-Path $xlsx) { Remove-Item $xlsx -Force }

    $common = @{ Path = $xlsx; AutoSize = $true; FreezeTopRow = $true; BoldTopRow = $true; TableStyle = 'Medium2' }

    $summary | Export-Excel @common -WorksheetName 'Summary' -TableName 'tblSummary'
    if ($aaSorted.Count   -gt 0) { $aaSorted   | Export-Excel @common -WorksheetName 'AutoAttendants' -TableName 'tblAutoAttendants' }
    if ($cqSorted.Count   -gt 0) { $cqSorted   | Export-Excel @common -WorksheetName 'CallQueues'     -TableName 'tblCallQueues' }
    if ($linkSorted.Count -gt 0) { $linkSorted | Export-Excel @common -WorksheetName 'AA_Links'       -TableName 'tblAALinks' }

    Write-Host "Excel file saved: $xlsx" -ForegroundColor Green
}
else {
    Write-Warning "Module 'ImportExcel' not found: falling back to CSV export. Install it with: Install-Module ImportExcel -Scope CurrentUser"
    $enc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
    $aaSorted   | Export-Csv -Path (Join-Path $OutputPath 'AutoAttendants.csv') -Delimiter ';' -NoTypeInformation -Encoding $enc
    $cqSorted   | Export-Csv -Path (Join-Path $OutputPath 'CallQueues.csv')     -Delimiter ';' -NoTypeInformation -Encoding $enc
    $linkSorted | Export-Csv -Path (Join-Path $OutputPath 'AA_Links.csv')       -Delimiter ';' -NoTypeInformation -Encoding $enc
    Write-Host "CSV files saved in: $OutputPath" -ForegroundColor Green
}
