<#
.SYNOPSIS
    Utfører gruppedelen av planen fra Get-CAExclusionRenamePlan.ps1. CA-reglene endrer du selv.

.DESCRIPTION
    Leser plan.csv og går gjennom stegene i denne rekkefølgen, med bekreftelse på hvert steg:
        1. RENAME      Scriptet gir gruppen nytt navn. Ingen endring i CA-regelen trengs.
        2. CLONE       Scriptet oppretter ny gruppe og kopierer medlemmer og eiere.
                       Deretter viser det hva du skal endre i CA-regelen, og venter til du er ferdig.
        3. CREATE      Scriptet oppretter tom gruppe. Du kobler den på regelen.
        4. BREAKGLASS  Kun instruks: legg til break glass-gruppen som unntak.
        5. POLICYNAME  Kun instruks: gi regelen nytt navn.
    OK, KONFLIKT og MANUELL vises, men utføres ikke.

    Alle CA-endringer skrives også til ca-endringer.txt, så du har en sjekkliste.
    Status per steg logges til utfort.csv. Scriptet kan kjøres på nytt: ferdige grupper oppdages og gjenbrukes.

    Tastene:  [Enter] = utfør / ferdig   [S] = hopp over   [Q] = avslutt

.PERMISSIONS
    Graph (delegert):  Group.ReadWrite.All
    Entra-rolle:       Groups Administrator
                       (rolletildelbare grupper krever i tillegg Privileged Role Administrator)

.EXAMPLE
    .\Invoke-CAExclusionGroupChanges.ps1 -PlanFile .\CA-ExclusionPlan-20261023-0840\plan.csv -TenantId <tenant> -UseDeviceCode
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$PlanFile,
    [string]$TenantId,
    [string]$ClientId,
    [switch]$UseDeviceCode,
    [string]$BreakGlassGroupName = 'CA-BreakGlassAccounts'
)

$ErrorActionPreference = 'Stop'

if (-not (Test-Path $PlanFile)) { throw "Finner ikke $PlanFile" }
$plan     = Import-Csv -Path $PlanFile -Delimiter ';' -Encoding UTF8
$workDir  = Split-Path -Parent (Resolve-Path $PlanFile)
$caList   = Join-Path $workDir 'ca-endringer.txt'
$logFile  = Join-Path $workDir 'utfort.csv'

# --- Hjelpefunksjoner ----------------------------------------------------------
function Read-Choice {
    param([string]$Prompt)
    do { $a = Read-Host $Prompt } until ($a -in @('', 's', 'q'))
    if ($a -eq 'q') { Write-Host "Avsluttet. Logg: $logFile"; exit }
    return ($a -eq '')
}

function Show-Step {
    param([string]$Title, [string[]]$Details)
    Write-Host ""
    Write-Host "=== $Title ===" -ForegroundColor Cyan
    foreach ($d in $Details) { Write-Host "  $d" }
}

function Write-Log {
    param($Row, [string]$Status, [string]$NewGroupId = '')
    [pscustomobject]@{
        Time = (Get-Date -Format 's'); Action = $Row.Action; Policy = $Row.Policy
        OldGroup = $Row.OldGroup; NewGroup = $Row.NewGroup; NewGroupId = $NewGroupId; Status = $Status
    } | Export-Csv -Path $logFile -Append -NoTypeInformation -Encoding UTF8 -Delimiter ';'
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

function Get-Group {
    param([string]$Id)
    try { Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups/${Id}?`$select=id,displayName,description,groupTypes,membershipRule,isAssignableToRole" }
    catch { $null }
}

function Find-GroupByName {
    param([string]$Name)
    $n = $Name.Replace("'", "''")
    @((Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups?`$filter=displayName eq '$n'&`$select=id,displayName").value)
}

function New-ExclusionGroup {
    param([string]$Name, [string]$Description, $Source)
    $nick = ($Name -replace '[^A-Za-z0-9]', '')
    if ($nick.Length -gt 64) { $nick = $nick.Substring(0, 64) }
    $body = @{
        displayName = $Name; description = $Description
        mailEnabled = $false; mailNickname = $nick; securityEnabled = $true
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

function Get-Count {
    param([string]$GroupId, [string]$Kind)
    @(Get-All "v1.0/groups/$GroupId/$Kind`?`$select=id").Count
}

# Viser CA-instruks og venter til brukeren har gjort endringen
function Request-CAChange {
    param($Row, [string[]]$Instructions)
    $lines = @("[$($Row.Action)] $($Row.Policy)") + @($Instructions | ForEach-Object { "    $_" }) + @('')
    Add-Content -Path $caList -Encoding UTF8 -Value $lines
    Write-Host ""
    Write-Host "  >> Gjør dette i Entra-portalen (Protection > Conditional Access > Policies):" -ForegroundColor Yellow
    Write-Host "     Regel: $($Row.Policy)" -ForegroundColor Yellow
    foreach ($i in $Instructions) { Write-Host "     - $i" -ForegroundColor Yellow }
    Write-Host "     Lagre regelen." -ForegroundColor Yellow
    return (Read-Choice "[Enter] = ferdig i portalen   [S] = gjør det senere   [Q] = avslutt")
}

# --- Tilkobling ----------------------------------------------------------------
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
$connect = @{ Scopes = @('Group.ReadWrite.All'); NoWelcome = $true; ContextScope = 'Process' }
if ($TenantId)      { $connect.TenantId = $TenantId }
if ($ClientId)      { $connect.ClientId = $ClientId }
if ($UseDeviceCode) { $connect.UseDeviceCode = $true }
Connect-MgGraph @connect

$ctx = Get-MgContext
Write-Host "Tenant: $($ctx.TenantId)   Konto: $($ctx.Account)" -ForegroundColor DarkGray
Write-Host "Plan: $PlanFile ($($plan.Count) rader)" -ForegroundColor DarkGray
Add-Content -Path $caList -Encoding UTF8 -Value @("CA-endringer $(Get-Date -Format 'yyyy-MM-dd HH:mm')  ($($ctx.Account))", '')

$order = @{ RENAME = 1; CLONE = 2; CREATE = 3; BREAKGLASS = 4; POLICYNAME = 5 }
$rows  = $plan | Sort-Object { if ($order.ContainsKey($_.Action)) { $order[$_.Action] } else { 9 } }

# --- Utfør ---------------------------------------------------------------------
foreach ($r in $rows) {
    $desc = "Unntak for CA-regel: $($r.Policy)"

    switch ($r.Action) {

        'RENAME' {
            $g = Get-Group $r.OldGroupId
            if (-not $g) { Write-Warning "Finner ikke gruppen $($r.OldGroup) ($($r.OldGroupId)). Hopper over."; Write-Log $r 'Feil: finnes ikke'; continue }
            if ($g.displayName -eq $r.NewGroup) { Write-Host "OK: $($r.NewGroup) har allerede riktig navn." -ForegroundColor DarkGray; Write-Log $r 'Allerede gjort' $g.id; continue }
            if ($g.displayName -ne $r.OldGroup) { Write-Warning "Gruppen heter nå '$($g.displayName)', ikke '$($r.OldGroup)'. Hopper over."; Write-Log $r 'Feil: navn endret'; continue }
            if (Find-GroupByName $r.NewGroup) { Write-Warning "En annen gruppe heter allerede $($r.NewGroup). Hopper over."; Write-Log $r 'Feil: navnekonflikt'; continue }

            Show-Step "RENAME" @("Fra: $($r.OldGroup)", "Til: $($r.NewGroup)", "Regel: $($r.Policy) (ingen endring i regelen trengs)")
            if (Read-Choice "[Enter] utfør   [S] hopp over   [Q] avslutt") {
                $body = @{ displayName = $r.NewGroup; description = $desc } | ConvertTo-Json
                Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/groups/$($r.OldGroupId)" -Body $body | Out-Null
                Write-Host "  Gruppen har fått nytt navn." -ForegroundColor Green
                Write-Log $r 'Utført' $r.OldGroupId
            } else { Write-Log $r 'Hoppet over' }
        }

        'CLONE' {
            $src = Get-Group $r.OldGroupId
            if (-not $src) { Write-Warning "Finner ikke kildegruppen $($r.OldGroup). Hopper over."; Write-Log $r 'Feil: kilde finnes ikke'; continue }
            $existing = @(Find-GroupByName $r.NewGroup)

            $details = @("Ny gruppe: $($r.NewGroup)", "Kopierer medlemmer og eiere fra: $($src.displayName)", "Regel: $($r.Policy) [$($r.State)]")
            if ($r.Note) { $details += "Merk: $($r.Note)" }
            if ($existing.Count -gt 0) { $details += "Gruppen finnes allerede: kopierer bare medlemmer som mangler." }
            Show-Step "CLONE" $details

            if (-not (Read-Choice "[Enter] utfør   [S] hopp over   [Q] avslutt")) { Write-Log $r 'Hoppet over'; continue }

            if ($existing.Count -gt 0) { $new = $existing[0] }
            else {
                if ($src.isAssignableToRole) { Write-Warning "Kildegruppen er rolletildelbar. Krever Privileged Role Administrator." }
                $new = New-ExclusionGroup -Name $r.NewGroup -Description $desc -Source $src
                Write-Host "  Opprettet $($new.displayName) ($($new.id))" -ForegroundColor Green
            }

            if ($src.groupTypes -contains 'DynamicMembership') {
                Write-Host "  Dynamisk gruppe: medlemsregelen er kopiert, medlemmer fylles automatisk."
            } else {
                $n = Copy-GroupRefs -FromId $src.id -ToId $new.id -Kind members
                $check = Get-Count $new.id 'members'
                Write-Host "  Medlemmer: $n i kilde, $check i ny gruppe."
                if ($check -lt $n) { Write-Warning "  Ikke alle medlemmer er synlige ennå. Sjekk gruppen før du endrer regelen." }
            }
            $o = Copy-GroupRefs -FromId $src.id -ToId $new.id -Kind owners
            Write-Host "  Kopierte $o eiere."
            Write-Log $r 'Gruppe klar' $new.id

            $done = Request-CAChange $r @(
                "Users > Exclude > Users and groups: LEGG TIL '$($r.NewGroup)'",
                "Samme sted: FJERN '$($r.OldGroup)'",
                "(Legg til og fjern i samme redigering, så det ikke blir en periode uten unntak.)"
            )
            Write-Log $r ($(if ($done) { 'CA endret' } else { 'CA gjenstår' })) $new.id
        }

        'CREATE' {
            $existing = @(Find-GroupByName $r.NewGroup)
            Show-Step "CREATE" @("Ny tom gruppe: $($r.NewGroup)", "Regel: $($r.Policy) [$($r.State)]")
            if (-not (Read-Choice "[Enter] utfør   [S] hopp over   [Q] avslutt")) { Write-Log $r 'Hoppet over'; continue }

            if ($existing.Count -gt 0) { $new = $existing[0]; Write-Host "  Gruppen finnes allerede, gjenbrukes." }
            else {
                $new = New-ExclusionGroup -Name $r.NewGroup -Description $desc -Source $null
                Write-Host "  Opprettet $($new.displayName) ($($new.id))" -ForegroundColor Green
            }
            Write-Log $r 'Gruppe klar' $new.id

            $done = Request-CAChange $r @("Users > Exclude > Users and groups: LEGG TIL '$($r.NewGroup)'")
            Write-Log $r ($(if ($done) { 'CA endret' } else { 'CA gjenstår' })) $new.id
        }

        'BREAKGLASS' {
            Show-Step "BREAKGLASS" @("Regel: $($r.Policy) [$($r.State)] mangler break glass som unntak")
            $done = Request-CAChange $r @("Users > Exclude > Users and groups: LEGG TIL '$BreakGlassGroupName'")
            Write-Log $r ($(if ($done) { 'CA endret' } else { 'CA gjenstår' }))
        }

        'POLICYNAME' {
            Show-Step "POLICYNAME" @("Fra: $($r.Policy)", "Til: $($r.NewGroup)")
            $done = Request-CAChange $r @("Endre navn på regelen til '$($r.NewGroup)'")
            Write-Log $r ($(if ($done) { 'CA endret' } else { 'CA gjenstår' }))
        }

        'OK' { }

        default {
            Write-Host ""
            Write-Host "--- $($r.Action): $($r.Policy)  $($r.Note)  (utføres ikke)" -ForegroundColor Yellow
            Write-Log $r "Ikke utført ($($r.Action))"
        }
    }
}

# --- Oppsummering --------------------------------------------------------------
Write-Host ""
Write-Host "Ferdig." -ForegroundColor Cyan
$log = Import-Csv -Path $logFile -Delimiter ';' -Encoding UTF8 | Group-Object Policy, Action | ForEach-Object { $_.Group[-1] }
$pending = @($log | Where-Object Status -in @('CA gjenstår', 'Gruppe klar'))
if ($pending) {
    Write-Host "CA-endringer som gjenstår:" -ForegroundColor Yellow
    $pending | ForEach-Object { Write-Host "  [$($_.Action)] $($_.Policy)" }
}
Write-Host "Sjekkliste: $caList"
Write-Host "Logg:       $logFile"
Write-Host ""
Write-Host "Når alle regler er endret: kjør Get-CAExclusionRenamePlan.ps1 på nytt. Alt skal da stå som OK."
Write-Host "Gamle grupper som ikke lenger brukes av noen regel kan slettes etter kontroll."
