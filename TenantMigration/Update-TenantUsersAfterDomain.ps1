<#
.SYNOPSIS
    Steg 3 i tenant-migreringen: kjøres i NY tenant etter at domenet er verifisert der.

.DESCRIPTION
    Leser samme JSON-eksport som Import-TenantUsers.ps1 brukte, og for hver bruker:
      1. Bytter UPN fra <lokal>@<TempDomain> tilbake til original UPN (Graph)
      2. Setter primær SMTP lik kilden (Exchange Online)
      3. Legger til SMTP-aliaser hvis domenet er et accepted domain i ny tenant
      4. Legger til X500-adresser fra kilden + kildens LegacyExchangeDN som X500
         (hindrer NDR på cachede adresser i Outlook/autocomplete)

    Idempotent - kan kjøres flere ganger. Brukere uten postboks (ikke lisensiert ennå)
    får UPN byttet, og Exchange-delen logges som "Ingen postboks" - kjør igjen etter lisensiering.

.EXAMPLE
    .\Update-TenantUsersAfterDomain.ps1 -InputJson .\UserExport-domene.no-xxxx.json -TempDomain kunde.onmicrosoft.com -TenantId <guid> -LegacyDnCsv .\LegacyDN.csv -WhatIf

.NOTES
    Moduler: Microsoft.Graph.Authentication, ExchangeOnlineManagement
    Graph-scope: User.ReadWrite.All
    Roller: User Administrator + Exchange Administrator (eller Recipient Management)
            Privileged Authentication Administrator / Global Admin trengs for UPN-bytte på admin-kontoer.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$InputJson,

    # Domenet brukerne ble opprettet med, f.eks. kunde.onmicrosoft.com
    [Parameter(Mandatory)]
    [string]$TempDomain,

    [string]$TenantId,

    # CSV fra KILDE-tenant med kolonnene UserPrincipalName;LegacyExchangeDN (se snippet i notatene)
    [string]$LegacyDnCsv,

    [switch]$SkipUpn,
    [switch]$SkipExchange,
    [switch]$UseDeviceCode,

    [string]$ResultPath = ".\PostDomainResult-$(Get-Date -Format 'yyyyMMdd-HHmm').csv"
)

$ErrorActionPreference = 'Stop'
$TempDomain = $TempDomain.TrimStart('@').ToLower()

#region Hjelpefunksjoner -------------------------------------------------------

function Test-NotFound($err) {
    $code = $err.Exception.Response.StatusCode
    return ($code -eq 404 -or "$code" -eq 'NotFound' -or "$err" -match 'Request_ResourceNotFound|ResourceNotFound|\b404\b')
}

function Get-TargetUser([string]$Upn) {
    try {
        Invoke-MgGraphRequest -Method GET -Uri "v1.0/users/$([uri]::EscapeDataString($Upn))?`$select=id,userPrincipalName"
    } catch {
        if (Test-NotFound $_) { return $null }
        throw
    }
}

function Get-AddrPart([string]$ProxyAddress) { ($ProxyAddress -replace '^[^:]+:', '').ToLower() }

#endregion

#region Input og tilkobling ----------------------------------------------------

$source = @(Get-Content -Path $InputJson -Raw | ConvertFrom-Json)
Write-Host "Leste $($source.Count) brukere fra $InputJson" -ForegroundColor Cyan

$legacyMap = @{}
if ($LegacyDnCsv) {
    Import-Csv -Path $LegacyDnCsv -Delimiter ';' | ForEach-Object {
        if ($_.LegacyExchangeDN) { $legacyMap[$_.UserPrincipalName.ToLower()] = $_.LegacyExchangeDN }
    }
    Write-Host "Leste $($legacyMap.Count) LegacyExchangeDN fra $LegacyDnCsv" -ForegroundColor Cyan
} elseif (-not $SkipExchange) {
    Write-Warning 'Ingen -LegacyDnCsv angitt - kildens LegacyExchangeDN blir ikke lagt til som X500.'
}

$connectParams = @{ Scopes = @('User.ReadWrite.All'); NoWelcome = $true }
if ($TenantId)      { $connectParams.TenantId = $TenantId }
if ($UseDeviceCode) { $connectParams.UseDeviceCode = $true }
Connect-MgGraph @connectParams
$ctx = Get-MgContext
Write-Host "Graph: tenant $($ctx.TenantId) som $($ctx.Account)" -ForegroundColor Cyan

$acceptedDomains = @()
if (-not $SkipExchange) {
    $exoParams = @{ ShowBanner = $false; Organization = $TempDomain }
    if ($UseDeviceCode) { $exoParams.Device = $true }
    Connect-ExchangeOnline @exoParams
    $acceptedDomains = @(Get-AcceptedDomain | ForEach-Object { $_.DomainName.ToLower() })
    Write-Host "EXO accepted domains: $($acceptedDomains -join ', ')" -ForegroundColor Cyan
}

#endregion

#region Behandle brukere -------------------------------------------------------

$results = [System.Collections.Generic.List[object]]::new()
$i = 0

foreach ($u in $source) {
    $i++
    $finalUpn = $u.UserPrincipalName
    $tempUpn  = "$(($finalUpn -split '@')[0])@$TempDomain"
    Write-Progress -Activity 'Oppdaterer brukere' -Status $finalUpn -PercentComplete ($i / $source.Count * 100)

    $res = [ordered]@{
        SourceUPN       = $finalUpn
        ObjectId        = $null
        Upn             = $null
        PrimarySmtp     = $null
        AddedAddresses  = $null
        SkippedAliases  = $null
        Exchange        = $null
        Error           = $null
    }

    try {
        # --- Finn brukeren (på endelig eller midlertidig UPN) ---
        $user = Get-TargetUser $finalUpn
        if ($user) {
            $res.Upn = 'Allerede riktig'
        } else {
            $user = Get-TargetUser $tempUpn
            if (-not $user) { throw "Fant verken $finalUpn eller $tempUpn i ny tenant" }

            if ($SkipUpn) {
                $res.Upn = "Hoppet over (står som $tempUpn)"
            } elseif ($PSCmdlet.ShouldProcess($tempUpn, "Bytt UPN til $finalUpn")) {
                Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/users/$($user.id)" `
                    -Body (@{ userPrincipalName = $finalUpn } | ConvertTo-Json) -ContentType 'application/json'
                $res.Upn = "Byttet fra $tempUpn"
            } else {
                $res.Upn = "WhatIf: $tempUpn -> $finalUpn"
            }
        }
        $res.ObjectId = $user.id

        # --- Exchange: primær SMTP, aliaser, X500 ---
        if ($SkipExchange) {
            $res.Exchange = 'Hoppet over'
        } else {
            $mbx = Get-EXOMailbox -ExternalDirectoryObjectId $user.id -Properties EmailAddresses, PrimarySmtpAddress -ErrorAction SilentlyContinue
            if (-not $mbx) {
                $res.Exchange = 'Ingen postboks (lisensier og kjør igjen)'
            } else {
                $existing = @($mbx.EmailAddresses | ForEach-Object { Get-AddrPart $_ })

                # Primær SMTP
                $primary = if ($u.PrimarySmtpAddress) { $u.PrimarySmtpAddress } else { $finalUpn }
                $primaryDomain = ($primary -split '@')[1].ToLower()
                if ($mbx.PrimarySmtpAddress -ieq $primary) {
                    $res.PrimarySmtp = 'Allerede riktig'
                } elseif ($primaryDomain -notin $acceptedDomains) {
                    $res.PrimarySmtp = "Domenet $primaryDomain er ikke accepted domain"
                } elseif ($PSCmdlet.ShouldProcess($finalUpn, "Sett primær SMTP $primary")) {
                    Set-Mailbox -Identity $mbx.Guid.ToString() -WindowsEmailAddress $primary
                    $res.PrimarySmtp = "Satt: $primary"
                    $existing += $primary.ToLower()
                }

                # Aliaser - kun domener som finnes i ny tenant (kildens onmicrosoft-adresser forkastes)
                $toAdd   = [System.Collections.Generic.List[string]]::new()
                $skipped = [System.Collections.Generic.List[string]]::new()
                foreach ($a in @($u.SmtpAliases | Where-Object { $_ })) {
                    $dom = ($a -split '@')[1].ToLower()
                    if ($dom -notin $acceptedDomains) { $skipped.Add($a); continue }
                    if ($a.ToLower() -notin $existing) { $toAdd.Add("smtp:$a") }
                }

                # X500 fra kilden + kildens LegacyExchangeDN
                $x500 = @($u.OtherProxyAddresses | Where-Object { $_ -like 'X500:*' })
                $legacy = $legacyMap[$finalUpn.ToLower()]
                if ($legacy) { $x500 += "X500:$legacy" }
                foreach ($x in $x500) {
                    if ((Get-AddrPart $x) -notin $existing) { $toAdd.Add("X500:$(($x -replace '^[^:]+:', ''))") }
                }

                if ($toAdd.Count -and $PSCmdlet.ShouldProcess($finalUpn, "Legg til $($toAdd.Count) adresser")) {
                    Set-Mailbox -Identity $mbx.Guid.ToString() -EmailAddresses @{ Add = [string[]]$toAdd }
                }
                $res.AddedAddresses = $toAdd -join '|'
                $res.SkippedAliases = $skipped -join '|'
                $res.Exchange = if ($toAdd.Count) { "OK ($($toAdd.Count) lagt til)" } else { 'OK (ingenting å legge til)' }
            }
        }
    } catch {
        $res.Error = $_.Exception.Message
        Write-Warning "$finalUpn : $($_.Exception.Message)"
    }

    $results.Add([pscustomobject]$res)
}
Write-Progress -Activity 'Oppdaterer brukere' -Completed

#endregion

$results | Export-Csv -Path $ResultPath -Delimiter ';' -Encoding utf8 -NoTypeInformation

Write-Host "`nOppsummering:" -ForegroundColor Green
Write-Host "  UPN:"
$results | Group-Object { ($_.Upn -split ' ')[0] } | ForEach-Object { Write-Host ("    {0,-25} {1}" -f $_.Name, $_.Count) }
if (-not $SkipExchange) {
    Write-Host "  Exchange:"
    $results | Group-Object { ($_.Exchange -split ' \(')[0] } | ForEach-Object { Write-Host ("    {0,-25} {1}" -f $_.Name, $_.Count) }
}
$err = @($results | Where-Object Error).Count
if ($err) { Write-Host "  Feil: $err (se Error-kolonnen)" -ForegroundColor Yellow }
Write-Host "`nResultat: $ResultPath"
