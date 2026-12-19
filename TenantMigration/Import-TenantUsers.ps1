<#
.SYNOPSIS
    Oppretter brukere i ny tenant fra JSON-eksporten laget av Export-TenantUsers.ps1.

.DESCRIPTION
    - UPN blir <lokal del>@<TargetDomain> (f.eks. ola.nordmann@kunde.onmicrosoft.com)
    - Setter kontakt-, organisasjons- og adresseattributter, usageLocation og extensionAttributes
    - Tilfeldig passord (ingen eksporteres) - brukerne setter eget via SSPR
    - Mobilnummer legges inn som autentiseringsmetode (phoneType mobile) for SSPR
    - Leder settes i en egen runde etter at alle brukere finnes
    - Ingen lisenser, ingen grupper. Lisensene fra kilden logges i resultatfila for senere tildeling
    - Idempotent: eksisterende brukere hoppes over ved oppretting, men får telefon/leder hvis det mangler

.EXAMPLE
    # Tørrkjøring først
    .\Import-TenantUsers.ps1 -InputJson .\UserExport-domene.no-20261029-1300.json -TargetDomain kunde.onmicrosoft.com -TenantId <guid> -WhatIf

    .\Import-TenantUsers.ps1 -InputJson .\UserExport-domene.no-20261029-1300.json -TargetDomain kunde.onmicrosoft.com -TenantId <guid>

.NOTES
    Krever kun Microsoft.Graph.Authentication (bruker Invoke-MgGraphRequest).
    Rettigheter: User.ReadWrite.All + UserAuthenticationMethod.ReadWrite.All (delegert).
    Roller: User Administrator + Authentication Administrator
            (Privileged Authentication Administrator hvis noen av brukerne har admin-roller).
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$InputJson,

    # Måldomene, f.eks. kunde.onmicrosoft.com
    [Parameter(Mandatory)]
    [string]$TargetDomain,

    [string]$TenantId,

    # Brukes hvis kildebrukeren mangler usageLocation (kreves for lisenser senere)
    [string]$DefaultUsageLocation = 'NO',

    # Ikke opprett brukere som er deaktivert i kilden (typisk delte postbokser/rom)
    [switch]$SkipDisabled,

    # Sett onPremisesImmutableId fra kilden (for hard match hvis Entra Connect skal synke inn i ny tenant)
    [switch]$SetImmutableId,

    # Ikke registrer mobil som autentiseringsmetode
    [switch]$SkipAuthPhone,

    [switch]$UseDeviceCode,

    [string]$ResultPath = ".\ImportResult-$(Get-Date -Format 'yyyyMMdd-HHmm').csv"
)

$ErrorActionPreference = 'Stop'
$TargetDomain = $TargetDomain.TrimStart('@').ToLower()

#region Hjelpefunksjoner -------------------------------------------------------

function New-RandomPassword {
    $chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!#%+-=?'
    $bytes = [byte[]]::new(24)
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
    (-join ($bytes | ForEach-Object { $chars[$_ % $chars.Length] })) + 'Aa1!'
}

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

# Normaliserer til Graph-format "+<landkode> <nummer>". Returnerer $null hvis ikke mobil/ukjent format.
function ConvertTo-AuthPhone([string]$Number) {
    if ([string]::IsNullOrWhiteSpace($Number)) { return $null }
    $n = $Number -replace '[\s\-\(\)\.]', ''
    if ($n -match '^00') { $n = '+' + $n.Substring(2) }
    if ($n -match '^\d{8}$') { $n = "+47$n" }                     # 8 siffer uten landkode = norsk

    if ($n -match '^\+47(\d{8})$') {
        if ($Matches[1] -notmatch '^[49]') { return $null }       # norske mobilnumre starter på 4 eller 9
        return "+47 $($Matches[1])"
    }
    foreach ($cc in '358', '354', '46', '45', '44', '49', '48', '1') {
        if ($n -match "^\+$cc(\d{6,12})$") { return "+$cc $($Matches[1])" }
    }
    return $null
}

function Invoke-WithRetry([scriptblock]$Action, [int]$Attempts = 6, [int]$DelaySeconds = 5) {
    for ($i = 1; $i -le $Attempts; $i++) {
        try { return & $Action }
        catch {
            # Nyopprettede brukere kan gi 404 noen sekunder pga. replikering
            if ($i -lt $Attempts -and (Test-NotFound $_)) { Start-Sleep -Seconds $DelaySeconds; continue }
            throw
        }
    }
}

#endregion

#region Tilkobling og input ----------------------------------------------------

$source = @(Get-Content -Path $InputJson -Raw | ConvertFrom-Json)
Write-Host "Leste $($source.Count) brukere fra $InputJson" -ForegroundColor Cyan

$scopes = @('User.ReadWrite.All')
if (-not $SkipAuthPhone) { $scopes += 'UserAuthenticationMethod.ReadWrite.All' }

$connectParams = @{ Scopes = $scopes; NoWelcome = $true }
if ($TenantId)      { $connectParams.TenantId = $TenantId }
if ($UseDeviceCode) { $connectParams.UseDeviceCode = $true }
Connect-MgGraph @connectParams

$ctx = Get-MgContext
Write-Host "Koblet til tenant $($ctx.TenantId) som $($ctx.Account)" -ForegroundColor Cyan

# Sjekk at tilkoblingen faktisk fungerer før vi begynner
try { $null = Invoke-MgGraphRequest -Method GET -Uri 'v1.0/users?$top=1&$select=id' }
catch { throw "Graph-kall feilet rett etter innlogging: $($_.Exception.Message)" }

#endregion

#region Opprett brukere --------------------------------------------------------

$results  = [System.Collections.Generic.List[object]]::new()
$idMap    = @{}   # kilde-UPN (lowercase) -> mål-objectId
$i = 0

$simpleFields = [ordered]@{
    givenName         = 'GivenName'
    surname           = 'Surname'
    jobTitle          = 'JobTitle'
    department        = 'Department'
    companyName       = 'CompanyName'
    officeLocation    = 'OfficeLocation'
    employeeId        = 'EmployeeId'
    employeeType      = 'EmployeeType'
    preferredLanguage = 'PreferredLanguage'
    mobilePhone       = 'MobilePhone'
    faxNumber         = 'FaxNumber'
    streetAddress     = 'StreetAddress'
    postalCode        = 'PostalCode'
    city              = 'City'
    state             = 'State'
    country           = 'Country'
}

foreach ($u in $source) {
    $i++
    $localPart = ($u.UserPrincipalName -split '@')[0]
    $targetUpn = "$localPart@$TargetDomain"
    Write-Progress -Activity 'Oppretter brukere' -Status $targetUpn -PercentComplete ($i / $source.Count * 100)

    $res = [ordered]@{
        SourceUPN        = $u.UserPrincipalName
        TargetUPN        = $targetUpn
        TargetObjectId   = $null
        AccountEnabled   = $u.AccountEnabled
        Status           = $null
        AuthPhone        = $null
        Manager          = $null
        LicensesToAssign = (@($u.Licenses) -join '|')
        Error            = $null
    }

    if ($SkipDisabled -and -not $u.AccountEnabled) {
        $res.Status = 'HoppetOver (deaktivert i kilde)'
        $results.Add([pscustomobject]$res); continue
    }

    try {
        # --- Finnes allerede? ---
        $existing = Get-TargetUser $targetUpn
        if ($existing) {
            $res.TargetObjectId = $existing.id
            $res.Status = 'Finnes fra før'
        } else {
            # --- Bygg body ---
            $body = [ordered]@{
                accountEnabled    = [bool]$u.AccountEnabled
                displayName       = if ($u.DisplayName) { $u.DisplayName } else { $localPart }
                mailNickname      = if ($u.MailNickname) { $u.MailNickname } else { $localPart }
                userPrincipalName = $targetUpn
                usageLocation     = if ($u.UsageLocation) { $u.UsageLocation } else { $DefaultUsageLocation }
                passwordProfile   = @{
                    password                      = New-RandomPassword
                    forceChangePasswordNextSignIn = $true
                }
            }
            foreach ($f in $simpleFields.GetEnumerator()) {
                $v = $u.($f.Value)
                if (-not [string]::IsNullOrWhiteSpace("$v")) { $body[$f.Key] = "$v" }
            }
            # Graph tillater kun ett nummer i businessPhones
            $bp = @($u.BusinessPhones | Where-Object { $_ })
            if ($bp) { $body.businessPhones = @($bp[0]) }

            $om = @($u.OtherMails | Where-Object { $_ })
            if ($om) { $body.otherMails = $om }

            if ($u.Division -or $u.CostCenter) {
                $org = @{}
                if ($u.Division)   { $org.division   = $u.Division }
                if ($u.CostCenter) { $org.costCenter = $u.CostCenter }
                $body.employeeOrgData = $org
            }

            if ($u.ExtensionAttributes -and $u.ExtensionAttributes.PSObject.Properties.Count) {
                $ext = @{}
                $u.ExtensionAttributes.PSObject.Properties | ForEach-Object { $ext[$_.Name] = "$($_.Value)" }
                $body.onPremisesExtensionAttributes = $ext
            }

            if ($SetImmutableId -and $u.OnPremisesImmutableId) {
                $body.onPremisesImmutableId = $u.OnPremisesImmutableId
            }

            if ($PSCmdlet.ShouldProcess($targetUpn, 'Opprett bruker')) {
                $new = Invoke-MgGraphRequest -Method POST -Uri 'v1.0/users' `
                    -Body ($body | ConvertTo-Json -Depth 5) -ContentType 'application/json'
                $res.TargetObjectId = $new.id
                $res.Status = 'Opprettet'

                # employeeHireDate settes separat - feiler den, skal ikke hele brukeren feile
                if ($u.EmployeeHireDate) {
                    try {
                        $hire = ([datetime]$u.EmployeeHireDate).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                        Invoke-WithRetry { Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/users/$($new.id)" `
                            -Body (@{ employeeHireDate = $hire } | ConvertTo-Json) -ContentType 'application/json' } | Out-Null
                    } catch {
                        Write-Warning "$targetUpn : kunne ikke sette employeeHireDate: $($_.Exception.Message)"
                    }
                }
            } else {
                $res.Status = 'WhatIf: ville opprettet'
            }
        }

        if ($res.TargetObjectId) { $idMap[$u.UserPrincipalName.ToLower()] = $res.TargetObjectId }

        # --- Mobil som autentiseringsmetode ---
        if ($SkipAuthPhone) {
            $res.AuthPhone = 'Hoppet over'
        } elseif (-not $u.AccountEnabled) {
            $res.AuthPhone = 'Hoppet over (deaktivert)'
        } else {
            # Foretrekk registrert MFA-mobil fra kilden, fall tilbake til mobilePhone-attributtet
            $mfaMobile = @($u.MfaPhones) | Where-Object { $_ -like 'mobile:*' } | Select-Object -First 1
            $raw   = if ($mfaMobile) { $mfaMobile -replace '^mobile:', '' } else { $u.MobilePhone }
            $phone = ConvertTo-AuthPhone $raw

            if (-not $phone) {
                $res.AuthPhone = if ($raw) { "Ikke mobil/ukjent format: $raw" } else { 'Ingen mobil' }
            } elseif (-not $res.TargetObjectId) {
                $res.AuthPhone = "WhatIf: ville lagt til $phone"
            } else {
                $uid = $res.TargetObjectId
                $methods = Invoke-WithRetry { Invoke-MgGraphRequest -Method GET -Uri "v1.0/users/$uid/authentication/phoneMethods" }
                if ($methods.value | Where-Object { $_.phoneType -eq 'mobile' }) {
                    $res.AuthPhone = 'Finnes fra før'
                } elseif ($PSCmdlet.ShouldProcess($targetUpn, "Legg til mobil $phone som auth-metode")) {
                    Invoke-WithRetry {
                        Invoke-MgGraphRequest -Method POST -Uri "v1.0/users/$uid/authentication/phoneMethods" `
                            -Body (@{ phoneNumber = $phone; phoneType = 'mobile' } | ConvertTo-Json) -ContentType 'application/json'
                    } | Out-Null
                    $res.AuthPhone = "Lagt til $phone"
                }
            }
        }
    } catch {
        $res.Status = if ($res.Status) { "$($res.Status) (med feil)" } else { 'Feil' }
        $res.Error  = $_.Exception.Message
        Write-Warning "$targetUpn : $($_.Exception.Message)"
    }

    $results.Add([pscustomobject]$res)
}
Write-Progress -Activity 'Oppretter brukere' -Completed

#endregion

#region Ledere (egen runde - alle brukere må finnes først) ---------------------

Write-Host 'Setter ledere...' -ForegroundColor Cyan
foreach ($u in $source) {
    if (-not $u.Manager) { continue }
    $r = $results | Where-Object { $_.SourceUPN -eq $u.UserPrincipalName } | Select-Object -First 1
    if (-not $r.TargetObjectId) { continue }

    $mgrId = $idMap[$u.Manager.ToLower()]
    if (-not $mgrId) {
        $r.Manager = "Leder ikke i import: $($u.Manager)"; continue
    }
    if ($PSCmdlet.ShouldProcess($r.TargetUPN, "Sett leder")) {
        try {
            Invoke-WithRetry {
                Invoke-MgGraphRequest -Method PUT -Uri "v1.0/users/$($r.TargetObjectId)/manager/`$ref" `
                    -Body (@{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$mgrId" } | ConvertTo-Json) `
                    -ContentType 'application/json'
            } | Out-Null
            $r.Manager = "Satt ($($u.Manager))"
        } catch {
            $r.Manager = "Feil: $($_.Exception.Message)"
        }
    }
}

#endregion

#region Resultat ---------------------------------------------------------------

$results | Export-Csv -Path $ResultPath -Delimiter ';' -Encoding utf8 -NoTypeInformation

Write-Host "`nOppsummering:" -ForegroundColor Green
$results | Group-Object Status | Sort-Object Name | ForEach-Object { Write-Host ("  {0,-35} {1}" -f $_.Name, $_.Count) }
$noPhone = @($results | Where-Object { $_.AccountEnabled -and $_.AuthPhone -notmatch '^(Lagt til|Finnes)' -and $_.Status -notmatch 'HoppetOver' })
if ($noPhone.Count) {
    Write-Host "  Aktive brukere uten mobil-authmetode: $($noPhone.Count) (trenger passord fra admin)" -ForegroundColor Yellow
}
Write-Host "`nResultat: $ResultPath"

#endregion
