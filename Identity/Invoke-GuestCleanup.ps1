<#
.SYNOPSIS
    Rydder gjestebrukere basert på Excel-rapporten fra Export-GuestUserReport.ps1.

.DESCRIPTION
    Tre moduser:
      Disable  – Leser Excel, tar alle rader med "Til vurdering" = Ja (røde) som IKKE er
                 markert Behold/Usikker. Sjekker på nytt at gjesten ikke har logget på siden
                 rapporten ble laget, deaktiverer kontoen og tilbakekaller aktive økter.
                 Skriver en logg (CSV) som brukes i Delete-steget.
      Enable   – Reaktiverer gjester (enkeltvis via -Identity, eller alle i en logg via -LogPath).
                 Gjenoppretter også slettede gjester fra papirkurven hvis -Identity er ObjectId.
      Delete   – Leser loggen fra Disable og sletter gjester som FORTSATT er deaktivert.
                 Gjester som er reaktivert i mellomtiden, hoppes over.
                 Slettede brukere ligger 30 dager i papirkurven i Entra.

    Alle moduser støtter -WhatIf.

.REQUIREMENTS
    - Moduler: Microsoft.Graph (Users, Identity.DirectoryManagement), ImportExcel
    - Rolle: User Administrator (eller høyere) i kundens tenant
    - Scopes: User.ReadWrite.All, User.RevokeSessions.All, AuditLog.Read.All, Directory.ReadWrite.All

.EXAMPLE
    # 1. Tørrkjøring
    .\Invoke-GuestCleanup.ps1 -Mode Disable -TenantId kunde.onmicrosoft.com -ExcelPath .\Gjestebrukere_Kunde.xlsx -WhatIf
    # 2. Deaktiver
    .\Invoke-GuestCleanup.ps1 -Mode Disable -TenantId kunde.onmicrosoft.com -ExcelPath .\Gjestebrukere_Kunde.xlsx
    # Reaktiver én gjest som tok kontakt
    .\Invoke-GuestCleanup.ps1 -Mode Enable -TenantId kunde.onmicrosoft.com -Identity ola@partner.example
    # 3. Etter karenstid: slett
    .\Invoke-GuestCleanup.ps1 -Mode Delete -TenantId kunde.onmicrosoft.com -LogPath .\GuestCleanup_Disable_....csv
#>

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory)][ValidateSet('Disable', 'Enable', 'Delete')][string]$Mode,
    [Parameter(Mandatory)][string]$TenantId,
    [string]$ExcelPath,
    [string]$LogPath,
    [string[]]$Identity,
    [int]$InactiveDays = 365
)

$ErrorActionPreference = 'Stop'

switch ($Mode) {
    'Disable' { if (-not $ExcelPath) { throw '-ExcelPath er påkrevd for Disable.' } }
    'Delete'  { if (-not $LogPath)   { throw '-LogPath (logg fra Disable) er påkrevd for Delete.' } }
    'Enable'  { if (-not $Identity -and -not $LogPath) { throw 'Angi -Identity eller -LogPath for Enable.' } }
}

# --- Tilkobling med tenant-bekreftelse ---
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
Connect-MgGraph -TenantId $TenantId -NoWelcome -Scopes 'User.ReadWrite.All', 'User.RevokeSessions.All',
    'AuditLog.Read.All', 'Directory.ReadWrite.All'

$org = Get-MgOrganization | Select-Object -First 1
$ctx = Get-MgContext
Write-Host "Tilkoblet: $($org.DisplayName) ($($ctx.TenantId)) som $($ctx.Account)" -ForegroundColor Yellow
if ((Read-Host 'Er dette riktig tenant? (j/n)') -notmatch '^[jJyY]') { Disconnect-MgGraph | Out-Null; throw 'Avbrutt – feil tenant.' }

$now     = Get-Date
$cutoff  = $now.AddDays(-$InactiveDays)
$isWhatIf = [bool]$WhatIfPreference
$safeOrg = $org.DisplayName -replace '[^\w\-]', '_'
$outLog  = Join-Path (Get-Location) ("GuestCleanup_{0}_{1}_{2:yyyy-MM-dd_HHmm}{3}.csv" -f $Mode, $safeOrg, $now, $(if ($isWhatIf) { '_WhatIf' } else { '' }))
$log = [System.Collections.Generic.List[object]]::new()

function Add-Log($name, $mail, $id, $result, $details = '') {
    $log.Add([pscustomobject][ordered]@{
        Tidspunkt    = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        Modus        = $Mode
        Visningsnavn = $name
        'E-post'     = $mail
        ObjectId     = $id
        Resultat     = $result
        Detaljer     = $details
    })
}

function Get-LastSignIn($u) {
    $s = $u.SignInActivity
    if ($s.LastSuccessfulSignInDateTime) { return ([datetime]$s.LastSuccessfulSignInDateTime).ToLocalTime() }
    @($s.LastSignInDateTime, $s.LastNonInteractiveSignInDateTime) | Where-Object { $_ } |
        ForEach-Object { ([datetime]$_).ToLocalTime() } | Sort-Object -Descending | Select-Object -First 1
}

function Confirm-Run([int]$count, [string]$action) {
    if ($isWhatIf) { return }
    Write-Host "`nDu er i ferd med å $action $count gjester i $($org.DisplayName)." -ForegroundColor Red
    if ((Read-Host 'Skriv JA for å fortsette') -cne 'JA') { throw 'Avbrutt av bruker.' }
}

$userProps = 'id', 'displayName', 'mail', 'userPrincipalName', 'userType', 'accountEnabled', 'signInActivity'

# ============================== DISABLE ==============================
if ($Mode -eq 'Disable') {
    $rows = Import-Excel -Path $ExcelPath -WorksheetName 'Gjestebrukere'
    $red  = $rows | Where-Object { $_.'Til vurdering' -eq 'Ja' }
    $kept = $red  | Where-Object { $_.'Kundens beslutning' -in 'Behold', 'Usikker' }
    $targets = $red | Where-Object { $_.'Kundens beslutning' -notin 'Behold', 'Usikker' }

    Write-Host ("Røde rader: {0}  |  Markert Behold/Usikker (hoppes over): {1}  |  Skal deaktiveres: {2}" -f
        @($red).Count, @($kept).Count, @($targets).Count) -ForegroundColor Cyan
    foreach ($k in $kept) { Add-Log $k.Visningsnavn $k.'E-post' $k.ObjectId "Hoppet over – $($k.'Kundens beslutning')" $k.Kommentar }

    Confirm-Run @($targets).Count 'DEAKTIVERE'

    $i = 0
    foreach ($r in $targets) {
        $i++
        Write-Progress -Activity 'Deaktiverer gjester' -Status $r.Visningsnavn -PercentComplete ($i / @($targets).Count * 100)
        try { $u = Get-MgUser -UserId $r.ObjectId -Property $userProps }
        catch { Add-Log $r.Visningsnavn $r.'E-post' $r.ObjectId 'Ikke funnet' 'Allerede slettet?'; continue }

        if ($u.UserType -ne 'Guest') { Add-Log $u.DisplayName $r.'E-post' $u.Id 'Hoppet over – ikke gjest'; continue }

        $last = Get-LastSignIn $u
        if ($last -and $last -ge $cutoff) {
            Add-Log $u.DisplayName $r.'E-post' $u.Id 'Hoppet over – nylig pålogging' ("Siste pålogging {0:yyyy-MM-dd}" -f $last); continue
        }
        if (-not $u.AccountEnabled) { Add-Log $u.DisplayName $r.'E-post' $u.Id 'Allerede deaktivert'; continue }

        if ($PSCmdlet.ShouldProcess("$($u.DisplayName) <$($r.'E-post')>", 'Deaktiver gjest og tilbakekall økter')) {
            try {
                Update-MgUser -UserId $u.Id -AccountEnabled:$false
                Revoke-MgUserSignInSession -UserId $u.Id | Out-Null
                Add-Log $u.DisplayName $r.'E-post' $u.Id 'Deaktivert'
            } catch { Add-Log $u.DisplayName $r.'E-post' $u.Id 'FEIL' $_.Exception.Message }
        } else { Add-Log $u.DisplayName $r.'E-post' $u.Id 'WhatIf – ville blitt deaktivert' }
    }
    Write-Progress -Activity 'Deaktiverer gjester' -Completed
}

# ============================== ENABLE ===============================
if ($Mode -eq 'Enable') {
    $ids = if ($Identity) { $Identity } else {
        Import-Csv $LogPath -Delimiter ';' | Where-Object Resultat -in 'Deaktivert', 'Slettet (papirkurv 30 dager)' |
            Select-Object -ExpandProperty ObjectId
    }
    Confirm-Run @($ids).Count 'REAKTIVERE/GJENOPPRETTE'

    foreach ($id in $ids) {
        $u = $null
        $isGuid = $id -match '^[0-9a-fA-F-]{36}$'
        try {
            $u = if ($isGuid) { Get-MgUser -UserId $id -Property $userProps }
                 else { Get-MgUser -Filter "mail eq '$id'" -Property $userProps | Select-Object -First 1 }
        } catch { }

        if (-not $u -and $isGuid) {
            # Prøv papirkurven
            try {
                $del = Get-MgDirectoryDeletedItemAsUser -DirectoryObjectId $id
                if ($PSCmdlet.ShouldProcess($del.DisplayName, 'Gjenopprett fra papirkurv og aktiver')) {
                    Restore-MgDirectoryDeletedItem -DirectoryObjectId $id | Out-Null
                    Update-MgUser -UserId $id -AccountEnabled:$true
                    Add-Log $del.DisplayName $del.Mail $id 'Gjenopprettet og aktivert'
                } else { Add-Log $del.DisplayName $del.Mail $id 'WhatIf – ville blitt gjenopprettet' }
                continue
            } catch { }
        }
        if (-not $u) { Add-Log '' $id '' 'Ikke funnet' 'Finnes ikke som bruker eller i papirkurv (bruk ObjectId for papirkurv)'; continue }
        if ($u.AccountEnabled) { Add-Log $u.DisplayName $u.Mail $u.Id 'Allerede aktiv'; continue }

        if ($PSCmdlet.ShouldProcess($u.DisplayName, 'Aktiver gjest')) {
            try { Update-MgUser -UserId $u.Id -AccountEnabled:$true; Add-Log $u.DisplayName $u.Mail $u.Id 'Aktivert' }
            catch { Add-Log $u.DisplayName $u.Mail $u.Id 'FEIL' $_.Exception.Message }
        } else { Add-Log $u.DisplayName $u.Mail $u.Id 'WhatIf – ville blitt aktivert' }
    }
}

# ============================== DELETE ===============================
if ($Mode -eq 'Delete') {
    $entries = Import-Csv $LogPath -Delimiter ';' | Where-Object Resultat -in 'Deaktivert', 'Allerede deaktivert'
    Write-Host "Kandidater fra logg: $(@($entries).Count)" -ForegroundColor Cyan
    Confirm-Run @($entries).Count 'SLETTE'

    $i = 0
    foreach ($e in $entries) {
        $i++
        Write-Progress -Activity 'Sletter gjester' -Status $e.Visningsnavn -PercentComplete ($i / @($entries).Count * 100)
        try { $u = Get-MgUser -UserId $e.ObjectId -Property $userProps }
        catch { Add-Log $e.Visningsnavn $e.'E-post' $e.ObjectId 'Ikke funnet' 'Allerede slettet?'; continue }

        if ($u.UserType -ne 'Guest') { Add-Log $u.DisplayName $e.'E-post' $u.Id 'Hoppet over – ikke gjest'; continue }
        if ($u.AccountEnabled)       { Add-Log $u.DisplayName $e.'E-post' $u.Id 'Hoppet over – reaktivert'; continue }

        if ($PSCmdlet.ShouldProcess("$($u.DisplayName) <$($e.'E-post')>", 'Slett gjest (papirkurv 30 dager)')) {
            try { Remove-MgUser -UserId $u.Id; Add-Log $u.DisplayName $e.'E-post' $u.Id 'Slettet (papirkurv 30 dager)' }
            catch { Add-Log $u.DisplayName $e.'E-post' $u.Id 'FEIL' $_.Exception.Message }
        } else { Add-Log $u.DisplayName $e.'E-post' $u.Id 'WhatIf – ville blitt slettet' }
    }
    Write-Progress -Activity 'Sletter gjester' -Completed
}

# --- Logg og oppsummering ---
$log | Export-Csv -Path $outLog -Delimiter ';' -Encoding utf8BOM -NoTypeInformation
Write-Host "`nOppsummering:" -ForegroundColor Green
$log | Group-Object Resultat | Sort-Object Count -Descending | Format-Table @{n = 'Resultat'; e = 'Name' }, Count -AutoSize
Write-Host "Logg lagret: $outLog" -ForegroundColor Green
