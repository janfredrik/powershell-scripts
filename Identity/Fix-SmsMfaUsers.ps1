<#
.SYNOPSIS
  For brukere som fortsatt bruker SMS-MFA:
   1) Sletter Microsoft Authenticator-registreringer som ikke er brukt på X dager
      (slik at registreringskampanjen ber dem sette opp appen på nytt).
   2) Setter standardmetode til push for brukere som har en Authenticator i bruk,
      men SMS/tale som standard.

  Kjører som TØRRKJØRING som standard. Legg til -Apply for å gjøre endringer.

.EXAMPLE
  .\Fix-SmsMfaUsers.ps1 -TenantId kunde.onmicrosoft.com -CsvPath .\sms-brukere.csv
  .\Fix-SmsMfaUsers.ps1 -TenantId kunde.onmicrosoft.com -CsvPath .\sms-brukere.csv -Apply

.NOTES
  Krever: Microsoft.Graph.Authentication-modulen
  Rettighet: UserAuthenticationMethod.ReadWrite.All
  Rolle: Authentication Administrator (Privileged Authentication Administrator for admin-kontoer)
#>
param(
    [Parameter(Mandatory)][string]$TenantId,
    [string]$CsvPath = '.\sms-brukere.csv',
    [int]$InactiveDays = 183,
    [switch]$Apply
)

Connect-MgGraph -Scopes 'UserAuthenticationMethod.ReadWrite.All' -NoWelcome -TenantId $TenantId

$batchUri = 'https://graph.microsoft.com/beta/$batch'
$cutoff   = (Get-Date).ToUniversalTime().AddDays(-$InactiveDays)
$weakPref = 'sms', 'voiceMobile', 'voiceAlternateMobile', 'voiceOffice'
$authType = '#microsoft.graph.microsoftAuthenticatorAuthenticationMethod'
$phoneType = '#microsoft.graph.phoneAuthenticationMethod'

function Invoke-GraphBatch {
    param([array]$Requests)
    $out = @{}
    for ($i = 0; $i -lt $Requests.Count; $i += 20) {
        $chunk = $Requests[$i..([Math]::Min($i + 19, $Requests.Count - 1))]
        $body  = @{ requests = @($chunk) } | ConvertTo-Json -Depth 10
        $resp  = Invoke-MgGraphRequest -Method POST -Uri $batchUri -Body $body -ContentType 'application/json'
        foreach ($r in $resp.responses) { $out[$r.id] = $r }
    }
    $out
}

function Format-AuthEntry {
    param($a)
    $label = if ($a['_used']) { 'brukt' } else { 'registrert, aldri brukt' }
    "$($a.displayName) ($label $(([datetime]$a['_act']).ToString('yyyy-MM-dd')))"
}

# --- 1. Les brukere --------------------------------------------------------
$upns = @(Import-Csv $CsvPath |
    ForEach-Object { "$($_.UserPrincipalName)".Trim() } |
    Where-Object { $_ } |
    Select-Object -Unique)
Write-Host "Leser $($upns.Count) brukere ..." -ForegroundColor Cyan

$req = for ($i = 0; $i -lt $upns.Count; $i++) {
    $u = [uri]::EscapeDataString($upns[$i])
    @{ id = "m$i"; method = 'GET'; url = "/users/$u/authentication/methods" }
    @{ id = "p$i"; method = 'GET'; url = "/users/$u/authentication/signInPreferences" }
}
$res = Invoke-GraphBatch -Requests $req

# --- 2. Lag plan -----------------------------------------------------------
$report  = [System.Collections.Generic.List[object]]::new()
$actions = [System.Collections.Generic.List[hashtable]]::new()

for ($i = 0; $i -lt $upns.Count; $i++) {
    $upn = $upns[$i]
    $u   = [uri]::EscapeDataString($upn)
    $mr  = $res["m$i"]; $pr = $res["p$i"]

    if ($mr.status -ne 200 -or $pr.status -ne 200) {
        $report.Add([pscustomobject]@{ UPN = $upn; Tiltak = "FEIL ved lesing (methods=$($mr.status), pref=$($pr.status))" })
        continue
    }

    $methods  = @($mr.body.value)
    $hasPhone = [bool]($methods | Where-Object { $_['@odata.type'] -eq $phoneType })
    $pref     = $pr.body.userPreferredMethodForSecondaryAuthentication
    $sysPref  = $pr.body.isSystemPreferredAuthenticationMethodEnabled

    $stale = @(); $fresh = @(); $unknown = @()
    foreach ($a in $methods | Where-Object { $_['@odata.type'] -eq $authType }) {
        # Sist brukt, ellers registreringsdato (createdDateTime er ofte null for vanlig push-registrering)
        $a['_used'] = [bool]$a.lastUsedDateTime
        $a['_act']  = if ($a.lastUsedDateTime) { $a.lastUsedDateTime } else { $a.createdDateTime }
        if (-not $a['_act'])                                            { $unknown += $a }
        elseif (([datetime]$a['_act']).ToUniversalTime() -lt $cutoff)  { $stale   += $a }
        else                                                            { $fresh   += $a }
    }
    # Bare en Authenticator som faktisk er brukt nylig regnes som trygg fallback
    $freshUsed = @($fresh | Where-Object { $_['_used'] })

    $tiltak = @()

    # Slett gamle Authenticator-registreringer hvis brukeren har en fallback (telefon eller aktiv Authenticator)
    if ($stale.Count -gt 0) {
        if ($hasPhone -or $freshUsed.Count -gt 0) {
            foreach ($a in $stale) {
                $actions.Add(@{ id = "d$($actions.Count)"; method = 'DELETE'
                                url = "/users/$u/authentication/microsoftAuthenticatorMethods/$($a.id)"
                                _upn = $upn; _what = "Slett Authenticator $($a.displayName)" })
            }
            $tiltak += "Slett $($stale.Count) ubrukt(e) Authenticator"
        } else {
            $tiltak += 'HOPPER OVER sletting: ingen telefon eller aktiv Authenticator'
        }
    }

    # Sett push som standard hvis en Authenticator er i bruk og standard er SMS/tale
    if ($fresh.Count -gt 0 -and $pref -in $weakPref) {
        $actions.Add(@{ id = "s$($actions.Count)"; method = 'PATCH'
                        url = "/users/$u/authentication/signInPreferences"
                        headers = @{ 'Content-Type' = 'application/json' }
                        body = @{ userPreferredMethodForSecondaryAuthentication = 'push' }
                        _upn = $upn; _what = "Standard $pref -> push" })
        $tiltak += "Standard $pref -> push"
    }

    if ($unknown.Count -gt 0) { $tiltak += "$($unknown.Count) Authenticator uten dato: sjekk manuelt" }
    if (-not $tiltak)         { $tiltak  = @('Ingen endring') }

    $report.Add([pscustomobject]@{
        UPN             = $upn
        AuthNylig       = ($fresh | ForEach-Object { Format-AuthEntry $_ }) -join '; '
        AuthGammel      = ($stale | ForEach-Object { Format-AuthEntry $_ }) -join '; '
        Standard        = $pref
        SystemPreferred = $sysPref
        Tiltak          = $tiltak -join ' | '
    })
}

$report | Sort-Object Tiltak, UPN | Format-Table -AutoSize -Wrap
$report | Export-Csv .\sms-brukere-plan.csv -NoTypeInformation -Encoding UTF8

# --- 3. Utfør --------------------------------------------------------------
if (-not $Apply) {
    Write-Host "`nTØRRKJØRING: $($actions.Count) endringer planlagt. Kjør med -Apply for å utføre." -ForegroundColor Yellow
    return
}
if ($actions.Count -eq 0) { Write-Host 'Ingenting å gjøre.'; return }

Write-Host "`nUtfører $($actions.Count) endringer ..." -ForegroundColor Cyan
$send = $actions | ForEach-Object {
    $h = @{} + $_; $h.Remove('_upn'); $h.Remove('_what'); $h
}
$out = Invoke-GraphBatch -Requests $send

$log = foreach ($a in $actions) {
    $r = $out[$a.id]
    [pscustomobject]@{
        UPN    = $a._upn
        Tiltak = $a._what
        Status = $r.status
        OK     = $r.status -in 200, 204
        Feil   = if ($r.status -notin 200, 204) { $r.body.error.message }
    }
}
$log | Format-Table -AutoSize -Wrap
$log | Export-Csv .\sms-brukere-utfort.csv -NoTypeInformation -Encoding UTF8
