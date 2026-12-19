<#
.SYNOPSIS
    Fordeler brukere fra en kildegruppe i tre ring-grupper (A, B, C) for gradvis utrulling av policies
    (Conditional Access, Intune-profiler osv.).

.DESCRIPTION
    - Henter alle brukere i kildegruppen (direkte eller transitive medlemmer).
    - Sorterer brukerne deterministisk på en SHA256-hash av objekt-ID-en. Rekkefølgen er altså
      pseudotilfeldig, men den blir lik hver gang, så nye kjøringer gir samme ring.
    - Brukere som allerede er i en ring, blir der. Manuelle flyttinger respekteres.
    - Bare nye brukere legges til, i batcher på 20 via Graph.
    - Valgfritt: fjerner brukere fra ringene når de ikke lenger er i kildegruppen (-RemoveStale).
    - Støtter -WhatIf og skriver en CSV-logg.

.PARAMETER SourceGroup
    Kildegruppe (displayName eller ObjectId).

.PARAMETER GroupA / GroupB / GroupC
    Ring-gruppene (displayName eller ObjectId). Må være tildelte (ikke dynamiske) sikkerhetsgrupper.

.PARAMETER Distribution
    Prosentfordeling for A, B og C. Må summere til 100. Standard er 10/30/60 (pilot / tidlig / bred).

.EXAMPLE
    .\Split-GroupIntoRings.ps1 -SourceGroup "SG-All-Users" -WhatIf

.EXAMPLE
    .\Split-GroupIntoRings.ps1 -SourceGroup "SG-All-Users" -GroupA "SG-CA-Ring-A" -GroupB "SG-CA-Ring-B" `
        -GroupC "SG-CA-Ring-C" -Distribution 5,25,70 -CreateMissingGroups -RemoveStale
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$SourceGroup,

    [string]$GroupA = 'SG-Rollout-Ring-A',
    [string]$GroupB = 'SG-Rollout-Ring-B',
    [string]$GroupC = 'SG-Rollout-Ring-C',

    [ValidateCount(3, 3)]
    [int[]]$Distribution = @(10, 30, 60),

    # Ta med brukere i nestede grupper under kildegruppen
    [switch]$Transitive,

    # Hopp over deaktiverte kontoer
    [switch]$ExcludeDisabled,

    # Opprett ring-gruppene hvis de ikke finnes
    [switch]$CreateMissingGroups,

    # Fjern brukere fra ringene som ikke lenger er medlem av kildegruppen
    [switch]$RemoveStale,

    [string]$LogPath = (Join-Path $PWD "RingAssignment_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv")
)

$ErrorActionPreference = 'Stop'

if (($Distribution | Measure-Object -Sum).Sum -ne 100) {
    throw "Distribution må summere til 100 (fikk $($Distribution -join '/'))."
}

#region Tilkobling
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Groups)) {
    throw "Microsoft.Graph-modulen mangler. Installer med: Install-Module Microsoft.Graph -Scope CurrentUser"
}

$scopes = @('GroupMember.ReadWrite.All', 'User.Read.All')
if ($CreateMissingGroups) { $scopes += 'Group.ReadWrite.All' }

$ctx = Get-MgContext
$missingScopes = if ($ctx) { $scopes | Where-Object { $_ -notin $ctx.Scopes } } else { $scopes }
if (-not $ctx -or ($ctx.AuthType -eq 'Delegated' -and $missingScopes)) {
    Connect-MgGraph -Scopes $scopes -NoWelcome
}
#endregion

#region Hjelpefunksjoner
function Get-StableHash {
    param([string]$Id)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Id.ToLowerInvariant()))
        return [BitConverter]::ToUInt64($bytes, 0)
    }
    finally { $sha.Dispose() }
}

function Find-Group {
    param([string]$NameOrId)
    if ($NameOrId -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
        return Get-MgGroup -GroupId $NameOrId -Property Id, DisplayName, GroupTypes, SecurityEnabled
    }
    $escaped = $NameOrId.Replace("'", "''")
    $found = @(Get-MgGroup -Filter "displayName eq '$escaped'" -All -Property Id, DisplayName, GroupTypes, SecurityEnabled)
    if ($found.Count -gt 1) { throw "Flere grupper heter '$NameOrId'. Bruk ObjectId i stedet." }
    if ($found.Count -eq 1) { return $found[0] }
    return $null
}

function Add-MembersBatch {
    param([string]$GroupId, [string[]]$UserIds)
    for ($i = 0; $i -lt $UserIds.Count; $i += 20) {
        $chunk = $UserIds[$i..([Math]::Min($i + 19, $UserIds.Count - 1))]
        $body = @{
            'members@odata.bind' = @($chunk | ForEach-Object { "https://graph.microsoft.com/v1.0/directoryObjects/$_" })
        }
        try {
            Update-MgGroup -GroupId $GroupId -BodyParameter $body
        }
        catch {
            # Hvis batchen feiler (f.eks. én bruker er allerede medlem), prøver vi én og én
            Write-Warning "Batch feilet ($($_.Exception.Message)). Prøver én og én."
            foreach ($uid in $chunk) {
                try { New-MgGroupMember -GroupId $GroupId -DirectoryObjectId $uid }
                catch { Write-Warning "Kunne ikke legge til $uid i $GroupId : $($_.Exception.Message)" }
            }
        }
    }
}
#endregion

#region Grupper
$src = Find-Group $SourceGroup
if (-not $src) { throw "Fant ikke kildegruppen '$SourceGroup'." }
Write-Host "Kildegruppe: $($src.DisplayName) ($($src.Id))" -ForegroundColor Cyan

$ringDefs = [ordered]@{ A = $GroupA; B = $GroupB; C = $GroupC }
$rings = [ordered]@{}
$createdAny = $false

foreach ($key in $ringDefs.Keys) {
    $name = $ringDefs[$key]
    $g = Find-Group $name

    if (-not $g) {
        if (-not $CreateMissingGroups) {
            throw "Fant ikke ring-gruppen '$name'. Bruk -CreateMissingGroups for å opprette den."
        }
        if ($PSCmdlet.ShouldProcess($name, 'Opprett sikkerhetsgruppe')) {
            $nick = ($name -replace '[^a-zA-Z0-9]', '')
            if ($nick.Length -gt 60) { $nick = $nick.Substring(0, 60) }
            $g = New-MgGroup -DisplayName $name -MailEnabled:$false -MailNickname $nick `
                -SecurityEnabled:$true -Description "Utrullingsring $key fra $($src.DisplayName)"
            $createdAny = $true
            Write-Host "Opprettet $name ($($g.Id))" -ForegroundColor Green
        }
        else {
            # WhatIf: simuler en tom gruppe
            $g = [pscustomobject]@{ Id = "WHATIF-$key"; DisplayName = $name; GroupTypes = @() }
        }
    }

    if ($g.GroupTypes -contains 'DynamicMembership') {
        throw "Ring-gruppen '$($g.DisplayName)' er dynamisk. Den må være en tildelt gruppe."
    }
    $rings[$key] = $g
}

if ($createdAny) {
    Write-Host 'Venter 15 sekunder på replikering av nye grupper...'
    Start-Sleep -Seconds 15
}
#endregion

#region Hent medlemmer
Write-Host 'Henter brukere i kildegruppen...'
$props = 'Id', 'UserPrincipalName', 'DisplayName', 'AccountEnabled'
$sourceUsers = if ($Transitive) {
    Get-MgGroupTransitiveMemberAsUser -GroupId $src.Id -All -Property $props
}
else {
    Get-MgGroupMemberAsUser -GroupId $src.Id -All -Property $props
}
$sourceUsers = @($sourceUsers | Sort-Object Id -Unique)
if ($ExcludeDisabled) { $sourceUsers = @($sourceUsers | Where-Object AccountEnabled) }
Write-Host "Fant $($sourceUsers.Count) brukere i kildegruppen."

# Eksisterende ring-medlemskap: userId -> ringnøkkel
$existing = @{}
$ringMembers = @{}
foreach ($key in $rings.Keys) {
    $ringMembers[$key] = @()
    if ($rings[$key].Id -like 'WHATIF-*') { continue }
    $ringMembers[$key] = @(Get-MgGroupMemberAsUser -GroupId $rings[$key].Id -All -Property Id, UserPrincipalName)
    foreach ($m in $ringMembers[$key]) {
        if ($existing.ContainsKey($m.Id)) {
            Write-Warning "$($m.UserPrincipalName) er i både ring $($existing[$m.Id]) og ring $key."
        }
        else { $existing[$m.Id] = $key }
    }
}
#endregion

#region Fordeling
# Sorter deterministisk på hash og del opp etter posisjon. Det gir en nøyaktig fordeling, også i små grupper.
$sorted = $sourceUsers | Sort-Object { Get-StableHash $_.Id }
$total = $sorted.Count
$cutA = [Math]::Round($total * $Distribution[0] / 100)
$cutB = $cutA + [Math]::Round($total * $Distribution[1] / 100)

$log = [System.Collections.Generic.List[object]]::new()
$toAdd = @{ A = [System.Collections.Generic.List[string]]::new()
            B = [System.Collections.Generic.List[string]]::new()
            C = [System.Collections.Generic.List[string]]::new() }

for ($i = 0; $i -lt $total; $i++) {
    $u = $sorted[$i]
    $target = if ($i -lt $cutA) { 'A' } elseif ($i -lt $cutB) { 'B' } else { 'C' }

    if ($existing.ContainsKey($u.Id)) {
        $log.Add([pscustomobject]@{ UPN = $u.UserPrincipalName; Id = $u.Id; Ring = $existing[$u.Id]; Action = 'Uendret' })
    }
    else {
        $toAdd[$target].Add($u.Id)
        $log.Add([pscustomobject]@{ UPN = $u.UserPrincipalName; Id = $u.Id; Ring = $target; Action = 'LagtTil' })
    }
}

foreach ($key in $rings.Keys) {
    $ids = $toAdd[$key]
    if ($ids.Count -eq 0) { continue }
    if ($PSCmdlet.ShouldProcess($rings[$key].DisplayName, "Legg til $($ids.Count) brukere")) {
        Add-MembersBatch -GroupId $rings[$key].Id -UserIds $ids.ToArray()
    }
    else {
        $log | Where-Object { $_.Ring -eq $key -and $_.Action -eq 'LagtTil' } | ForEach-Object { $_.Action = 'WhatIf-LagtTil' }
    }
}
#endregion

#region Opprydding
if ($RemoveStale) {
    $sourceIds = [System.Collections.Generic.HashSet[string]]::new([string[]]$sourceUsers.Id)
    foreach ($key in $rings.Keys) {
        foreach ($m in $ringMembers[$key] | Where-Object { -not $sourceIds.Contains($_.Id) }) {
            if ($PSCmdlet.ShouldProcess("$($m.UserPrincipalName) i $($rings[$key].DisplayName)", 'Fjern medlem')) {
                Remove-MgGroupMemberDirectoryObjectByRef -GroupId $rings[$key].Id -DirectoryObjectId $m.Id
                $action = 'Fjernet'
            }
            else { $action = 'WhatIf-Fjernet' }
            $log.Add([pscustomobject]@{ UPN = $m.UserPrincipalName; Id = $m.Id; Ring = $key; Action = $action })
        }
    }
}
#endregion

#region Oppsummering
$log | Export-Csv -Path $LogPath -NoTypeInformation -Encoding UTF8 -Delimiter ';'

Write-Host "`nOppsummering:" -ForegroundColor Cyan
$log | Group-Object Ring, Action | Sort-Object Name |
    Select-Object @{ n = 'Ring / Handling'; e = { $_.Name } }, Count | Format-Table -AutoSize
Write-Host "Logg: $LogPath"
#endregion