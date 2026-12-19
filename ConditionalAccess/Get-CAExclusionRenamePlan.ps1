<#
.SYNOPSIS
    KUN LESING. Lager planen for nye navn på CA-unntaksgruppene, uten å endre noe i tenanten.
    Mønster: CA-Exclusions-<ID>-<Persona>-<Kontroll>, én gruppe per regel.

.DESCRIPTION
    Leser CA-regler og grupper, og viser hva Rename-CAExclusionGroups.ps1 ville gjort:
        RENAME      Gruppen brukes bare av denne regelen (eller dette er første regel som bruker den): får nytt navn.
        CLONE       Gruppen deles med andre regler: ny gruppe med samme medlemmer, regelen pekes om.
        CREATE      Regelen har ingen unntaksgruppe (opprettes med -CreateMissing i endringsscriptet).
        OK          Regelen har allerede gruppen med riktig navn.
        KONFLIKT    Ønsket gruppenavn finnes allerede som en annen gruppe.
        MANUELL     Flere gamle unntaksgrupper på samme regel.
        BREAKGLASS  Break glass-gruppen mangler som unntak.
        POLICYNAME  Foreslått retting av regelnavn.

    Lagrer:
        plan.csv              planen
        policies-backup.json  øyeblikksbilde av alle CA-regler (nyttig som referanse før endring)

.PERMISSIONS
    Delegerte Graph-rettigheter (kun lesing):
        Policy.Read.All                                    CA-regler
        GroupMember.Read.All                               gruppenavn, typer og medlemsantall
        PrivilegedEligibilitySchedule.Read.AzureADGroup    PIM for Groups-sjekk (utelates med -SkipPimCheck)
    Entra-rolle for den som kjører: Global Reader holder (alternativt Security Reader + Groups-lesing).

.EXAMPLE
    .\Get-CAExclusionRenamePlan.ps1
    .\Get-CAExclusionRenamePlan.ps1 -SkipPimCheck -TenantId kunde.onmicrosoft.com
#>
[CmdletBinding()]
param(
    [string]$TenantId,
    [string]$ClientId,            # egen app-registrering med kun leserettigheter (anbefalt)
    [switch]$AllowWriteScopes,    # ikke spør hvis tokenet har skriverettigheter
    [switch]$UseDeviceCode,       # pålogging med device code (krever unntak fra CA005)
    [string]$OldGroupPattern     = '^CA-Persona-.+-Exclusions$',
    [string]$NewGroupFormat      = 'CA-Exclusions-{0}-{1}-{2}',   # {0}=ID {1}=Persona {2}=Kontroll
    [string]$BreakGlassGroupName = 'CA-BreakGlassAccounts',
    [switch]$SkipPimCheck,
    [string]$OutputFolder = ".\CA-ExclusionPlan-$(Get-Date -Format 'yyyyMMdd-HHmm')"
)

$ErrorActionPreference = 'Stop'

# --- Kart: regel -> nytt gruppenavn (samme som i Rename-CAExclusionGroups.ps1) ---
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
    @{ Prefix = 'CA105-Admins-AttackSurfaceReduction'; Id = 'CA105'; Persona = 'Admins';         Control = 'BlockUnknownPlatforms' }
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

# --- Hjelpefunksjoner (kun GET) -------------------------------------------------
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
            $groupCache[$Id] = Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups/${Id}?`$select=id,displayName,groupTypes,isAssignableToRole"
        } catch { $groupCache[$Id] = $null }
    }
    $groupCache[$Id]
}

function Find-GroupByName {
    param([string]$Name)
    $n = $Name.Replace("'", "''")
    @((Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups?`$filter=displayName eq '$n'&`$select=id,displayName").value)
}

function Get-MemberCount {
    param([string]$GroupId)
    try {
        Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups/$GroupId/members/`$count" -Headers @{ ConsistencyLevel = 'eventual' } -OutputType PSObject
    } catch { '?' }
}

function Test-PimGroup {
    param([string]$GroupId)
    if ($SkipPimCheck) { return $null }
    try {
        $r = Invoke-MgGraphRequest -Method GET -Uri "v1.0/identityGovernance/privilegedAccess/group/eligibilitySchedules?`$filter=groupId eq '$GroupId'"
        return (@($r.value).Count -gt 0)
    } catch { return $null }
}

function New-Row {
    param($Policy, [string]$Action, [string]$OldGroup = '', [string]$OldGroupId = '', [string]$New = '',
          [string]$Members = '', [string]$SharedWith = '', [string]$Note = '')
    [pscustomobject][ordered]@{
        Policy = $Policy.displayName; PolicyId = $Policy.id; State = $Policy.state
        Action = $Action; OldGroup = $OldGroup; OldGroupId = $OldGroupId; NewGroup = $New
        Members = $Members; SharedWith = $SharedWith; Note = $Note.Trim()
    }
}

# --- Tilkobling (kun lesing) ---------------------------------------------------
$scopes = @('Policy.Read.All', 'GroupMember.Read.All')
if (-not $SkipPimCheck) { $scopes += 'PrivilegedEligibilitySchedule.Read.AzureADGroup' }

Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null   # ikke gjenbruk en eldre sesjon

$connect = @{ Scopes = $scopes; NoWelcome = $true; ContextScope = 'Process' }
if ($TenantId) { $connect.TenantId = $TenantId }
if ($ClientId) { $connect.ClientId = $ClientId }
if ($UseDeviceCode) { $connect.UseDeviceCode = $true }
Connect-MgGraph @connect

$ctx = Get-MgContext
Write-Host "Tenant: $($ctx.TenantId)   Konto: $($ctx.Account)   App: $($ctx.ClientId)" -ForegroundColor DarkGray
Write-Host "Rettigheter i token: $($ctx.Scopes -join ', ')" -ForegroundColor DarkGray

$writeScopes = @($ctx.Scopes | Where-Object { $_ -match 'ReadWrite|\.Write|AccessAsUser' })
if ($writeScopes) {
    Write-Warning "Tokenet har skriverettigheter fra tidligere samtykke: $($writeScopes -join ', ')"
    Write-Warning "Scriptet gjør kun GET-kall, men bruk -ClientId med en egen lese-app eller en konto med Global Reader for å være helt sikker."
    if (-not $AllowWriteScopes) {
        $a = Read-Host "Fortsette likevel? [J/N]"
        if ($a -notin @('j', 'J')) { Disconnect-MgGraph | Out-Null; return }
    }
}

New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
$policies = Get-All 'v1.0/identity/conditionalAccess/policies'
$policies | ConvertTo-Json -Depth 30 | Set-Content -Path (Join-Path $OutputFolder 'policies-backup.json') -Encoding UTF8

# --- Finn reglene i kartet -----------------------------------------------------
$mapped = foreach ($m in $Map) {
    $hits = @($policies | Where-Object { $_.displayName.StartsWith($m.Prefix) })
    if ($hits.Count -eq 0) {
        if ($m.Prefix -notlike 'CA105-*' -and $m.Prefix -notlike 'CA104-Admins-Attack*') {
            Write-Warning "Fant ingen regel som starter med '$($m.Prefix)'"
        }
        continue
    }
    if ($hits.Count -gt 1) {
        Write-Warning "Flere regler starter med '$($m.Prefix)': $($hits.displayName -join ', '). Hoppes over."
        continue
    }
    [pscustomobject]@{ Map = $m; Policy = $hits[0] }
}
$mappedIds = @($mapped.Policy.id)

$unmapped = $policies | Where-Object { $_.displayName -match '^CA[0-6]\d\d-' -and $_.displayName -notmatch '^CA3\d\d-' -and $_.id -notin $mappedIds }
foreach ($u in $unmapped) { Write-Warning "Ikke i kartet (røres ikke): $($u.displayName)" }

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
    $newName  = $NewGroupFormat -f $m.Id, $m.Persona, $m.Control
    $excluded = @(@($p.conditions.users.excludeGroups) | Where-Object { $_ } | ForEach-Object { Get-Group $_ } | Where-Object { $_ })

    if ($excluded | Where-Object { $_.displayName -eq $newName }) {
        $plan.Add((New-Row $p 'OK' -New $newName))
    } else {
        $old      = @($excluded | Where-Object { $_.displayName -match $OldGroupPattern })
        $existing = @(Find-GroupByName $newName)

        if ($old.Count -gt 1) {
            $plan.Add((New-Row $p 'MANUELL' -OldGroup ($old.displayName -join '; ') -New $newName -Note 'Flere gamle unntaksgrupper på samme regel'))
        } elseif ($old.Count -eq 0) {
            if ($existing.Count -gt 0) {
                $plan.Add((New-Row $p 'KONFLIKT' -New $newName -Note 'Gruppen finnes allerede, men er ikke koblet til regelen'))
            } else {
                $plan.Add((New-Row $p 'CREATE' -New $newName -Note 'Ingen unntaksgruppe i dag. Krever -CreateMissing.'))
            }
        } else {
            $g       = $old[0]
            $users   = @($usage[$g.id])
            $shared  = (@($users | Where-Object { $_.id -ne $p.id }).displayName -join '; ')
            $outside = @($users | Where-Object { $_.id -notin $mappedIds })
            $count   = "$(Get-MemberCount $g.id)"
            $note    = ''
            if ($g.groupTypes -contains 'DynamicMembership') { $note += 'Dynamisk gruppe. ' }
            if ($g.isAssignableToRole) { $note += 'Rolletildelbar gruppe. ' }

            if ($existing.Count -gt 0) {
                $plan.Add((New-Row $p 'KONFLIKT' $g.displayName $g.id $newName $count $shared 'Ønsket navn finnes allerede'))
            } elseif ($outside.Count -eq 0 -and -not $renamed.ContainsKey($g.id)) {
                $renamed[$g.id] = $newName
                $plan.Add((New-Row $p 'RENAME' $g.displayName $g.id $newName $count $shared $note))
            } else {
                if ($outside.Count -gt 0) { $note += 'Brukes også utenfor kartet, originalen beholdes. ' }
                $pim = Test-PimGroup $g.id
                if ($pim) { $note += 'PIM-eligibility kopieres IKKE til ny gruppe. ' }
                elseif ($null -eq $pim -and -not $SkipPimCheck) { $note += 'Kunne ikke sjekke PIM. ' }
                $plan.Add((New-Row $p 'CLONE' $g.displayName $g.id $newName $count $shared $note))
            }
        }
    }

    if ($bg.Count -eq 1 -and ($bg[0].id -notin @($p.conditions.users.excludeGroups))) {
        $plan.Add((New-Row $p 'BREAKGLASS' -OldGroupId $bg[0].id -New $BreakGlassGroupName -Note 'Mangler som unntak'))
    }

    if ($m.FixFrom -and $p.displayName.StartsWith($m.FixFrom)) {
        $plan.Add((New-Row $p 'POLICYNAME' -New ($m.FixTo + $p.displayName.Substring($m.FixFrom.Length)) -Note 'Foreslått nytt regelnavn'))
    }
}

# --- Resultat ------------------------------------------------------------------
$planFile = Join-Path $OutputFolder 'plan.csv'
$plan | Export-Csv -Path $planFile -NoTypeInformation -Encoding UTF8 -Delimiter ';'

$plan | Format-Table Action, Policy, OldGroup, NewGroup, Members, Note -AutoSize -Wrap

Write-Host ""
Write-Host "Oppsummering:" -ForegroundColor Cyan
$plan | Group-Object Action | Sort-Object Name | ForEach-Object { Write-Host ("  {0,-11} {1}" -f $_.Name, $_.Count) }

$cloneOnly = @($plan | Where-Object Action -eq 'CLONE' | Select-Object -ExpandProperty OldGroupId -Unique |
    Where-Object { -not $renamed.ContainsKey($_) -and -not (@($usage[$_]) | Where-Object { $_.id -notin $mappedIds }) })
if ($cloneOnly) {
    Write-Host ""
    Write-Host "Grupper som ikke brukes av noen regel etter endring (kan slettes etter kontroll):" -ForegroundColor Yellow
    foreach ($id in $cloneOnly) { Write-Host "  $((Get-Group $id).displayName)" }
}

Write-Host ""
Write-Host "Plan: $planFile" -ForegroundColor DarkGray
Write-Host "Øyeblikksbilde av regler: $(Join-Path $OutputFolder 'policies-backup.json')" -ForegroundColor DarkGray
Write-Host "Ingen endringer er gjort." -ForegroundColor Green
