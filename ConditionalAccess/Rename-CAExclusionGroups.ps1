<#
.SYNOPSIS
    Gir CA-unntaksgruppene nye navn etter mønsteret fra Externals:
        CA-Exclusions-<ID>-<Persona>-<Kontroll>      f.eks. CA-Exclusions-CA100-Admins-PhishResistantMFA
    Én unntaksgruppe per regel.

.DESCRIPTION
    1. Leser alle CA-regler og tar backup (JSON) til en mappe.
    2. Lager en plan per regel i kartet ($Map):
         RENAME  Gruppen brukes bare av denne regelen (eller dette er første regel som bruker den): nytt navn.
         CLONE   Gruppen deles med andre regler: ny gruppe med samme medlemmer og eiere, regelen pekes om.
                 Gamle gruppen beholdes for de andre reglene (som får sin egen kopi eller nytt navn).
                 Brukes gruppen av en regel utenfor kartet (Externals, CA900 osv.) blir originalen stående urørt.
         CREATE  Regelen har ingen unntaksgruppe (krever -CreateMissing). Tom gruppe opprettes og kobles på.
         OK      Regelen har allerede gruppen med riktig navn.
    3. Viser planen og lagrer den som CSV. Med -PlanOnly stopper scriptet her.
    4. Utfører steg for steg:  [Enter] = utfør   [S] = hopp over   [Q] = avslutt

    Regelen oppdateres i én PATCH (ny gruppe inn, gammel ut), så det er ingen periode uten unntak.
    Scriptet kan kjøres flere ganger; ferdige steg vises som OK.

.PARAMETER PlanOnly
    Lag bare planen (anbefalt første kjøring).

.PARAMETER CreateMissing
    Opprett og koble på tomme unntaksgrupper for regler som mangler (f.eks. ServiceAccounts).

.PARAMETER AddBreakGlass
    Legg til break glass-gruppen som unntak der den mangler.

.PARAMETER FixPolicyNames
    Rett opp regelnavn: duplikat CA104 (AttackSurfaceReduction) -> CA105, og CA503-GuestAdmins -> CA503-ExternalAdmins.

.EXAMPLE
    .\Rename-CAExclusionGroups.ps1 -PlanOnly
    .\Rename-CAExclusionGroups.ps1 -CreateMissing -AddBreakGlass -FixPolicyNames
#>
[CmdletBinding()]
param(
    [string]$OldGroupPattern     = '^CA-Persona-.+-Exclusions$',
    [string]$NewGroupFormat      = 'CA-Exclusions-{0}-{1}-{2}',   # {0}=ID {1}=Persona {2}=Kontroll
    [string]$BreakGlassGroupName = 'CA-BreakGlassAccounts',
    [switch]$PlanOnly,
    [switch]$CreateMissing,
    [switch]$AddBreakGlass,
    [switch]$FixPolicyNames,
    [string]$OutputFolder = ".\CA-ExclusionRename-$(Get-Date -Format 'yyyyMMdd-HHmm')"
)

$ErrorActionPreference = 'Stop'

# --- Kart: regel -> nytt gruppenavn --------------------------------------------
# Prefix = starten på regelnavnet slik det står i tenanten. Juster Control-navnene fritt.
# Externals (CA3xx) og SvcAccountsExternal er bevisst utelatt.
$Map = @(
    # Global
    @{ Prefix = 'CA001-';                              Id = 'CA001'; Persona = 'Global';         Control = 'BlockNonPersonas' }
    @{ Prefix = 'CA002-';                              Id = 'CA002'; Persona = 'Global';         Control = 'BlockVariousApps' }
    @{ Prefix = 'CA003-';                              Id = 'CA003'; Persona = 'Global';         Control = 'BlockLegacyAuth' }
    @{ Prefix = 'CA004-';                              Id = 'CA004'; Persona = 'Global';         Control = 'IntuneEnrollmentMFA' }
    @{ Prefix = 'CA005-';                              Id = 'CA005'; Persona = 'Global';         Control = 'BlockDeviceCode' }
    # Admins
    @{ Prefix = 'CA100-';                              Id = 'CA100'; Persona = 'Admins';         Control = 'PhishResistantMFA' }
    @{ Prefix = 'CA101-';                              Id = 'CA101'; Persona = 'Admins';         Control = 'CompliantOrHybrid' }
    @{ Prefix = 'CA102-';                              Id = 'CA102'; Persona = 'Admins';         Control = 'CombinedRegistration' }
    @{ Prefix = 'CA103-';                              Id = 'CA103'; Persona = 'Admins';         Control = 'MFAMediumHighRisk' }
    @{ Prefix = 'CA104-Admins-DataProtection';         Id = 'CA104'; Persona = 'Admins';         Control = 'SessionPolicy' }
    @{ Prefix = 'CA104-Admins-AttackSurfaceReduction'; Id = 'CA105'; Persona = 'Admins';         Control = 'BlockUnknownPlatforms'; FixFrom = 'CA104-'; FixTo = 'CA105-' }
    @{ Prefix = 'CA105-Admins-AttackSurfaceReduction'; Id = 'CA105'; Persona = 'Admins';         Control = 'BlockUnknownPlatforms' }   # etter omnummerering
    # Internals
    @{ Prefix = 'CA200-';                              Id = 'CA200'; Persona = 'Internals';      Control = 'MFA' }
    @{ Prefix = 'CA201-';                              Id = 'CA201'; Persona = 'Internals';      Control = 'ManagedDevice' }
    @{ Prefix = 'CA202-';                              Id = 'CA202'; Persona = 'Internals';      Control = 'CombinedRegistration' }
    @{ Prefix = 'CA203-';                              Id = 'CA203'; Persona = 'Internals';      Control = 'HighUserRisk' }
    @{ Prefix = 'CA204-';                              Id = 'CA204'; Persona = 'Internals';      Control = 'HighSignInRisk' }
    @{ Prefix = 'CA205-';                              Id = 'CA205'; Persona = 'Internals';      Control = 'AppProtection' }
    @{ Prefix = 'CA206-';                              Id = 'CA206'; Persona = 'Internals';      Control = 'BlockUnknownPlatforms' }
    # Guests
    @{ Prefix = 'CA400-';                              Id = 'CA400'; Persona = 'Guests';         Control = 'MFA' }
    @{ Prefix = 'CA401-';                              Id = 'CA401'; Persona = 'Guests';         Control = 'TermsOfUse' }
    @{ Prefix = 'CA402-';                              Id = 'CA402'; Persona = 'Guests';         Control = 'MFAMediumHighRisk' }
    @{ Prefix = 'CA403-';                              Id = 'CA403'; Persona = 'Guests';         Control = 'BlockNonGuestApps' }
    @{ Prefix = 'CA404-';                              Id = 'CA404'; Persona = 'Guests';         Control = 'SessionPolicy' }
    # ExternalAdmins
    @{ Prefix = 'CA500-';                              Id = 'CA500'; Persona = 'ExternalAdmins'; Control = 'PhishResistantMFA' }
    @{ Prefix = 'CA501-';                              Id = 'CA501'; Persona = 'ExternalAdmins'; Control = 'TrustedLocation' }
    @{ Prefix = 'CA502-';                              Id = 'CA502'; Persona = 'ExternalAdmins'; Control = 'MFAMediumHighRisk' }
    @{ Prefix = 'CA503-';                              Id = 'CA503'; Persona = 'ExternalAdmins'; Control = 'SessionPolicy'; FixFrom = 'CA503-GuestAdmins-'; FixTo = 'CA503-ExternalAdmins-' }
    @{ Prefix = 'CA504-';                              Id = 'CA504'; Persona = 'ExternalAdmins'; Control = 'TermsOfUse' }
    @{ Prefix = 'CA505-';                              Id = 'CA505'; Persona = 'ExternalAdmins'; Control = 'BlockUnknownPlatforms' }
    # ServiceAccounts
    @{ Prefix = 'CA600-';                              Id = 'CA600'; Persona = 'SvcAccounts';    Control = 'BlockUntrustedLocation' }
    @{ Prefix = 'CA602-';                              Id = 'CA602'; Persona = 'SvcAccounts';    Control = 'BlockHighUserRisk' }
    @{ Prefix = 'CA603-';                              Id = 'CA603'; Persona = 'SvcAccounts';    Control = 'BlockHighSignInRisk' }
)

# --- Hjelpefunksjoner ----------------------------------------------------------
function Confirm-Step {
    param([string]$Title, [string[]]$Details)
    Write-Host ""
    Write-Host "=== $Title ===" -ForegroundColor Cyan
    foreach ($d in $Details) { Write-Host "  $d" }
    do { $a = Read-Host "[Enter] utfør   [S] hopp over   [Q] avslutt" } until ($a -in @('', 's', 'q'))
    if ($a -eq 'q') { Write-Host "Avsluttet. Planen og backup ligger i $OutputFolder"; exit }
    return ($a -eq '')
}

function Invoke-WithRetry {
    param([scriptblock]$Action, [int]$Tries = 6)
    for ($i = 1; $i -le $Tries; $i++) {
        try { return & $Action }
        catch {
            if ($i -eq $Tries) { throw }
            Write-Host "  Venter på replikering ($i/$Tries) ..." -ForegroundColor DarkGray
            Start-Sleep -Seconds 10
        }
    }
}

function Get-All {
    param([string]$Uri)
    $out = [System.Collections.Generic.List[object]]::new()
    while ($Uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $Uri
        foreach ($v in @($r.value)) { if ($v) { $out.Add($v) } }
        $Uri = $r.'@odata.nextLink'
    }
    $out
}

$groupCache = @{}
function Get-Group {
    param([string]$Id)
    if (-not $groupCache.ContainsKey($Id)) {
        try {
            $groupCache[$Id] = Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups/${Id}?`$select=id,displayName,description,groupTypes,membershipRule,isAssignableToRole"
        } catch { $groupCache[$Id] = $null }
    }
    $groupCache[$Id]
}

function Find-GroupByName {
    param([string]$Name)
    $n = $Name.Replace("'", "''")
    @((Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups?`$filter=displayName eq '$n'&`$select=id,displayName").value)
}

function Test-PimGroup {
    param([string]$GroupId)
    try {
        $r = Invoke-MgGraphRequest -Method GET -Uri "v1.0/identityGovernance/privilegedAccess/group/eligibilitySchedules?`$filter=groupId eq '$GroupId'"
        return (@($r.value).Count -gt 0)
    } catch { return $null }
}

function New-ExclusionGroup {
    param([string]$Name, [string]$Description, $Source)
    $nick = ($Name -replace '[^A-Za-z0-9]', '')
    if ($nick.Length -gt 64) { $nick = $nick.Substring(0, 64) }
    $body = @{
        displayName     = $Name
        description     = $Description
        mailEnabled     = $false
        mailNickname    = $nick
        securityEnabled = $true
    }
    if ($Source -and ($Source.groupTypes -contains 'DynamicMembership')) {
        $body.groupTypes = @('DynamicMembership')
        $body.membershipRule = $Source.membershipRule
        $body.membershipRuleProcessingState = 'On'
    }
    if ($Source -and $Source.isAssignableToRole) { $body.isAssignableToRole = $true }
    Invoke-MgGraphRequest -Method POST -Uri 'v1.0/groups' -Body ($body | ConvertTo-Json -Depth 5)
}

function Copy-GroupRefs {
    param([string]$FromId, [string]$ToId, [ValidateSet('members', 'owners')][string]$Kind)
    $items = Get-All "v1.0/groups/$FromId/$Kind`?`$select=id"
    foreach ($it in $items) {
        $ref = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($it.id)" } | ConvertTo-Json
        Invoke-WithRetry {
            try { Invoke-MgGraphRequest -Method POST -Uri "v1.0/groups/$ToId/$Kind/`$ref" -Body $ref | Out-Null }
            catch { if ($_.Exception.Message -match 'already exist') { return }; throw }
        }
    }
    $items.Count
}

function Update-PolicyExcludeGroups {
    param([string]$PolicyId, [string[]]$Add = @(), [string[]]$Remove = @())
    $p = Invoke-MgGraphRequest -Method GET -Uri "v1.0/identity/conditionalAccess/policies/$PolicyId"
    $list = [System.Collections.Generic.List[string]]::new()
    foreach ($g in @($p.conditions.users.excludeGroups)) { if ($g -and $g -notin $Remove) { $list.Add($g) } }
    foreach ($g in $Add) { if ($g -notin $list) { $list.Add($g) } }
    $p.conditions.users.excludeGroups = [string[]]@($list)
    $body = @{ conditions = $p.conditions } | ConvertTo-Json -Depth 30
    Invoke-WithRetry { Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/identity/conditionalAccess/policies/$PolicyId" -Body $body | Out-Null }

    # Kontroll
    $check = Invoke-MgGraphRequest -Method GET -Uri "v1.0/identity/conditionalAccess/policies/$PolicyId"
    $now = @($check.conditions.users.excludeGroups)
    $ok = (@($Add | Where-Object { $_ -notin $now }).Count -eq 0) -and (@($Remove | Where-Object { $_ -in $now }).Count -eq 0)
    if ($ok) { Write-Host "  Regelen er oppdatert." -ForegroundColor Green }
    else     { Write-Warning "  Regelen ser ikke ut som forventet. Sjekk i portalen." }
}

# --- Tilkobling og backup ------------------------------------------------------
Connect-MgGraph -NoWelcome -Scopes @(
    'Policy.Read.All',
    'Policy.ReadWrite.ConditionalAccess',
    'Group.ReadWrite.All',
    'Directory.Read.All',
    'Application.Read.All',
    'PrivilegedEligibilitySchedule.Read.AzureADGroup'
)

New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
$policies = Get-All 'v1.0/identity/conditionalAccess/policies'
$policies | ConvertTo-Json -Depth 30 | Set-Content -Path (Join-Path $OutputFolder 'policies-backup.json') -Encoding UTF8
Write-Host "Backup av $($policies.Count) regler: $OutputFolder\policies-backup.json" -ForegroundColor DarkGray

# --- Finn reglene i kartet -----------------------------------------------------
$mapped = foreach ($m in $Map) {
    $hits = @($policies | Where-Object { $_.displayName.StartsWith($m.Prefix) })
    if ($hits.Count -eq 0) { continue }   # f.eks. CA105-prefiks før omnummerering
    if ($hits.Count -gt 1) {
        Write-Warning "Flere regler starter med '$($m.Prefix)': $($hits.displayName -join ', '). Hoppes over."
        continue
    }
    [pscustomobject]@{ Map = $m; Policy = $hits[0] }
}
$mappedIds = @($mapped.Policy.id)

foreach ($m in $Map) {
    if (-not ($policies | Where-Object { $_.displayName.StartsWith($m.Prefix) }) -and $m.Prefix -notlike 'CA105-*' -and $m.Prefix -notlike 'CA104-Admins-Attack*') {
        Write-Warning "Fant ingen regel som starter med '$($m.Prefix)'"
    }
}
$unmappedPersona = $policies | Where-Object { $_.displayName -match '^CA[0-6]\d\d-' -and $_.displayName -notmatch '^CA3\d\d-' -and $_.id -notin $mappedIds }
foreach ($u in $unmappedPersona) { Write-Warning "Ikke i kartet (røres ikke): $($u.displayName)" }

# Hvilke regler bruker hvilken gruppe (alle regler i tenanten)
$usage = @{}
foreach ($p in $policies) {
    foreach ($g in @($p.conditions.users.excludeGroups)) {
        if (-not $g) { continue }
        if (-not $usage.ContainsKey($g)) { $usage[$g] = [System.Collections.Generic.List[object]]::new() }
        $usage[$g].Add($p)
    }
}

$bg = @(Find-GroupByName $BreakGlassGroupName)
if ($bg.Count -ne 1) { Write-Warning "Fant ikke entydig gruppe '$BreakGlassGroupName'. Break glass-sjekken hoppes over." }

# --- Lag plan ------------------------------------------------------------------
$plan = [System.Collections.Generic.List[object]]::new()
$renamed = @{}

foreach ($e in $mapped) {
    $p = $e.Policy; $m = $e.Map
    $newName = $NewGroupFormat -f $m.Id, $m.Persona, $m.Control
    $excluded = @(@($p.conditions.users.excludeGroups) | Where-Object { $_ } | ForEach-Object { Get-Group $_ } | Where-Object { $_ })
    $row = [ordered]@{
        Policy = $p.displayName; PolicyId = $p.id; State = $p.state
        Action = ''; OldGroup = ''; OldGroupId = ''; NewGroup = $newName; SharedWith = ''; Note = ''
    }

    if ($excluded | Where-Object { $_.displayName -eq $newName }) {
        $row.Action = 'OK'
    } else {
        $old = @($excluded | Where-Object { $_.displayName -match $OldGroupPattern })
        $existing = @(Find-GroupByName $newName)

        if ($old.Count -gt 1) {
            $row.Action = 'MANUELL'; $row.OldGroup = ($old.displayName -join '; ')
            $row.Note = 'Flere gamle unntaksgrupper på samme regel'
        } elseif ($old.Count -eq 0) {
            $row.Action = if ($CreateMissing) { 'CREATE' } else { 'MANGLER' }
            if ($existing.Count -gt 0) { $row.Action = 'KONFLIKT'; $row.Note = "Gruppen $newName finnes allerede, men er ikke koblet til regelen" }
        } else {
            $g = $old[0]
            $row.OldGroup = $g.displayName; $row.OldGroupId = $g.id
            $users = @($usage[$g.id])
            $row.SharedWith = (@($users | Where-Object { $_.id -ne $p.id }).displayName -join '; ')
            $outside = @($users | Where-Object { $_.id -notin $mappedIds })

            if ($existing.Count -gt 0) {
                $row.Action = 'KONFLIKT'; $row.Note = "Gruppen $newName finnes allerede"
            } elseif ($outside.Count -eq 0 -and -not $renamed.ContainsKey($g.id)) {
                $row.Action = 'RENAME'; $renamed[$g.id] = $newName
            } else {
                $row.Action = 'CLONE'
                if ($outside.Count -gt 0) { $row.Note = 'Brukes også utenfor kartet, originalen beholdes' }
                if ($g.groupTypes -contains 'DynamicMembership') { $row.Note += ' Dynamisk gruppe: regelen kopieres.' }
                $pim = Test-PimGroup $g.id
                if ($pim) { $row.Note += ' PIM-eligibility på originalen kopieres IKKE.' }
                elseif ($null -eq $pim) { $row.Note += ' Kunne ikke sjekke PIM.' }
            }
        }
    }
    $plan.Add([pscustomobject]$row)

    if ($bg.Count -eq 1 -and ($bg[0].id -notin @($p.conditions.users.excludeGroups))) {
        $plan.Add([pscustomobject][ordered]@{
            Policy = $p.displayName; PolicyId = $p.id; State = $p.state
            Action = if ($AddBreakGlass) { 'BREAKGLASS' } else { 'BREAKGLASS-MANGLER' }
            OldGroup = ''; OldGroupId = $bg[0].id; NewGroup = $BreakGlassGroupName; SharedWith = ''; Note = ''
        })
    }

    if ($FixPolicyNames -and $m.FixFrom -and $p.displayName.StartsWith($m.FixFrom)) {
        $plan.Add([pscustomobject][ordered]@{
            Policy = $p.displayName; PolicyId = $p.id; State = $p.state
            Action = 'POLICYNAME'; OldGroup = ''; OldGroupId = ''
            NewGroup = $m.FixTo + $p.displayName.Substring($m.FixFrom.Length); SharedWith = ''; Note = 'Nytt regelnavn'
        })
    }
}

$planFile = Join-Path $OutputFolder 'plan.csv'
$plan | Export-Csv -Path $planFile -NoTypeInformation -Encoding UTF8 -Delimiter ';'
$plan | Format-Table Action, Policy, OldGroup, NewGroup, Note -AutoSize -Wrap
Write-Host "Plan lagret: $planFile" -ForegroundColor DarkGray

if ($PlanOnly) { Write-Host "PlanOnly: ingen endringer gjort."; return }

# --- Utfør ---------------------------------------------------------------------
foreach ($r in $plan) {
    $desc = "Unntak for CA-regel: $($r.Policy)"
    switch ($r.Action) {

        'RENAME' {
            if (Confirm-Step "Nytt navn på gruppe" @("Fra: $($r.OldGroup)", "Til: $($r.NewGroup)", "Regel: $($r.Policy) [$($r.State)]")) {
                $body = @{ displayName = $r.NewGroup; description = $desc } | ConvertTo-Json
                Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/groups/$($r.OldGroupId)" -Body $body | Out-Null
                Write-Host "  Gruppen har fått nytt navn." -ForegroundColor Green
            }
        }

        'CLONE' {
            $details = @("Ny gruppe: $($r.NewGroup)", "Kopierer medlemmer og eiere fra: $($r.OldGroup)",
                         "Regel: $($r.Policy) [$($r.State)] pekes om til ny gruppe", "Gamle gruppen brukes fortsatt av: $($r.SharedWith)")
            if ($r.Note) { $details += "Merk: $($r.Note)" }
            if (Confirm-Step "Ny unntaksgruppe (kopi)" $details) {
                $src = Get-Group $r.OldGroupId
                $new = New-ExclusionGroup -Name $r.NewGroup -Description $desc -Source $src
                Write-Host "  Opprettet $($new.displayName) ($($new.id))" -ForegroundColor Green
                if (-not ($src.groupTypes -contains 'DynamicMembership')) {
                    $n = Copy-GroupRefs -FromId $r.OldGroupId -ToId $new.id -Kind members
                    Write-Host "  Kopierte $n medlemmer."
                }
                $o = Copy-GroupRefs -FromId $r.OldGroupId -ToId $new.id -Kind owners
                Write-Host "  Kopierte $o eiere."
                Update-PolicyExcludeGroups -PolicyId $r.PolicyId -Add @($new.id) -Remove @($r.OldGroupId)
            }
        }

        'CREATE' {
            if (Confirm-Step "Ny tom unntaksgruppe" @("Gruppe: $($r.NewGroup)", "Kobles som unntak på: $($r.Policy) [$($r.State)]")) {
                $new = New-ExclusionGroup -Name $r.NewGroup -Description $desc -Source $null
                Write-Host "  Opprettet $($new.displayName) ($($new.id))" -ForegroundColor Green
                Update-PolicyExcludeGroups -PolicyId $r.PolicyId -Add @($new.id)
            }
        }

        'BREAKGLASS' {
            if (Confirm-Step "Legg til break glass som unntak" @("Gruppe: $BreakGlassGroupName", "Regel: $($r.Policy) [$($r.State)]")) {
                Update-PolicyExcludeGroups -PolicyId $r.PolicyId -Add @($r.OldGroupId)
            }
        }

        'POLICYNAME' {
            if (Confirm-Step "Nytt regelnavn" @("Fra: $($r.Policy)", "Til: $($r.NewGroup)")) {
                $body = @{ displayName = $r.NewGroup } | ConvertTo-Json
                Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/identity/conditionalAccess/policies/$($r.PolicyId)" -Body $body | Out-Null
                Write-Host "  Regelen har fått nytt navn." -ForegroundColor Green
            }
        }

        default {
            if ($r.Action -ne 'OK') {
                Write-Host ""
                Write-Host "--- $($r.Action): $($r.Policy) $($r.Note)" -ForegroundColor Yellow
            }
        }
    }
}

Write-Host ""
Write-Host "Ferdig. Kjør med -PlanOnly på nytt for å se status. Backup: $OutputFolder" -ForegroundColor Cyan
Write-Host "Gamle grupper som ikke lenger brukes av noen regel kan slettes manuelt etter kontroll."
