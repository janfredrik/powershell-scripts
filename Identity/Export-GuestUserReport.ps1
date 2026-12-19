<#
.SYNOPSIS
    Eksporterer alle gjestebrukere i Entra ID til en formatert Excel-rapport for kundegjennomgang.

.DESCRIPTION
    - Henter alle gjester (userType eq 'Guest') med signInActivity
    - Beregner siste vellykkede pålogging og dager siden
    - Markerer gjester uten pålogging siste 12 mnd (og gamle gjester som aldri har logget på)
    - Legger til sponsor og gruppemedlemskap (kan slås av med -SkipDetails)
    - Legger til kolonnene "Kundens beslutning" (nedtrekksliste: Behold/Slett/Usikker) og "Kommentar"
    - Lager et sammendragsark

.REQUIREMENTS
    - Entra ID P1 eller høyere (signInActivity krever det)
    - Moduler: Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement, ImportExcel
      Install-Module Microsoft.Graph, ImportExcel -Scope CurrentUser
    - Rettigheter: User.Read.All, AuditLog.Read.All, Directory.Read.All
      (f.eks. Global Reader + Reports Reader, eller Security Reader)

.EXAMPLE
    .\Export-GuestUserReport.ps1 -TenantId kunde.onmicrosoft.com
    .\Export-GuestUserReport.ps1 -TenantId kunde.onmicrosoft.com -InactiveDays 180 -SkipDetails -Path C:\Temp\Gjester.xlsx
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$TenantId,          # tenant-ID (GUID) eller domene, f.eks. kunde.onmicrosoft.com
    [int]$InactiveDays = 365,
    [string]$Path,
    [switch]$SkipDetails
)

$ErrorActionPreference = 'Stop'

foreach ($m in 'Microsoft.Graph.Users', 'Microsoft.Graph.Identity.DirectoryManagement', 'ImportExcel') {
    if (-not (Get-Module -ListAvailable -Name $m)) { throw "Modulen '$m' mangler. Kjør: Install-Module $m -Scope CurrentUser" }
}

# Koble alltid fra eksisterende økt, så vi ikke gjenbruker feil tenant fra cache
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
Connect-MgGraph -TenantId $TenantId -Scopes 'User.Read.All', 'AuditLog.Read.All', 'Directory.Read.All' -NoWelcome

$org    = Get-MgOrganization | Select-Object -First 1
$ctx    = Get-MgContext
Write-Host "Tilkoblet: $($org.DisplayName) ($($ctx.TenantId)) som $($ctx.Account)" -ForegroundColor Yellow
$answer = Read-Host 'Er dette riktig tenant? (j/n)'
if ($answer -notmatch '^[jJyY]') { Disconnect-MgGraph | Out-Null; throw 'Avbrutt – feil tenant.' }
$now    = Get-Date
$cutoff = $now.AddDays(-$InactiveDays)

if (-not $Path) {
    $safeName = ($org.DisplayName -replace '[^\w\-]', '_')
    $Path = Join-Path (Get-Location) ("Gjestebrukere_{0}_{1:yyyy-MM-dd}.xlsx" -f $safeName, $now)
}

Write-Host "Henter gjestebrukere fra $($org.DisplayName)..." -ForegroundColor Cyan

$props = 'id', 'displayName', 'mail', 'userPrincipalName', 'companyName', 'createdDateTime',
         'accountEnabled', 'externalUserState', 'externalUserStateChangeDateTime', 'signInActivity'

$guests = Get-MgUser -Filter "userType eq 'Guest'" -All -Property $props
Write-Host "Fant $($guests.Count) gjester." -ForegroundColor Cyan

function ConvertTo-Local([object]$d) { if ($d) { ([datetime]$d).ToLocalTime() } else { $null } }

$i = 0
$rows = foreach ($g in $guests) {
    $i++
    Write-Progress -Activity 'Behandler gjester' -Status $g.DisplayName -PercentComplete (($i / $guests.Count) * 100)

    $sia            = $g.SignInActivity
    $lastSuccess    = ConvertTo-Local $sia.LastSuccessfulSignInDateTime
    $lastInteractive = ConvertTo-Local $sia.LastSignInDateTime
    $lastNonInt     = ConvertTo-Local $sia.LastNonInteractiveSignInDateTime

    # Foretrekk siste VELLYKKEDE pålogging. Fallback til nyeste av interaktiv/ikke-interaktiv
    # (LastSuccessfulSignInDateTime er kun fylt ut fra ca. des. 2023).
    $lastSignIn = if ($lastSuccess) { $lastSuccess } else {
        @($lastInteractive, $lastNonInt) | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
    }

    $created = ConvertTo-Local $g.CreatedDateTime
    $daysSince = if ($lastSignIn) { [int]($now - $lastSignIn).TotalDays } else { $null }

    $status = if ($lastSignIn -and $lastSignIn -ge $cutoff) { 'Aktiv' }
              elseif ($lastSignIn)                          { "Inaktiv > $InactiveDays dager" }
              elseif ($created -lt $cutoff)                  { "Aldri logget på (opprettet > $InactiveDays dager)" }
              else                                           { 'Aldri logget på (ny gjest)' }

    $toReview = if ($status -eq 'Aktiv' -or $status -eq 'Aldri logget på (ny gjest)') { 'Nei' } else { 'Ja' }

    $email  = if ($g.Mail) { $g.Mail } else { ($g.UserPrincipalName -split '#EXT#')[0] -replace '_(?=[^_]+$)', '@' }
    $domain = ($email -split '@')[-1]

    $sponsor = ''
    $groups  = ''
    $groupCount = $null
    if (-not $SkipDetails) {
        try {
            $sponsor = (Get-MgUserSponsor -UserId $g.Id -All |
                        ForEach-Object { $_.AdditionalProperties['displayName'] }) -join '; '
        } catch { $sponsor = '(ikke tilgjengelig)' }
        try {
            $memberOf = Get-MgUserMemberOf -UserId $g.Id -All |
                        Where-Object { $_.AdditionalProperties['@odata.type'] -eq '#microsoft.graph.group' }
            $groupCount = @($memberOf).Count
            $groups = ($memberOf | ForEach-Object { $_.AdditionalProperties['displayName'] } | Sort-Object) -join '; '
            if ($groups.Length -gt 1000) { $groups = $groups.Substring(0, 1000) + ' …' }
        } catch { $groups = '(ikke tilgjengelig)' }
    }

    [pscustomobject][ordered]@{
        'Visningsnavn'            = $g.DisplayName
        'E-post'                  = $email
        'Domene'                  = $domain
        'Firma'                   = $g.CompanyName
        'Opprettet'               = $created
        'Invitasjonsstatus'       = $g.ExternalUserState
        'Konto aktivert'          = if ($g.AccountEnabled) { 'Ja' } else { 'Nei' }
        'Siste pålogging'         = $lastSignIn
        'Dager siden pålogging'   = $daysSince
        'Status'                  = $status
        'Til vurdering'           = $toReview
        'Sponsor'                 = $sponsor
        'Antall grupper/Teams'    = $groupCount
        'Grupper/Teams'           = $groups
        'Kundens beslutning'      = ''
        'Kommentar'               = ''
        'UPN'                     = $g.UserPrincipalName
        'ObjectId'                = $g.Id
    }
}
Write-Progress -Activity 'Behandler gjester' -Completed

# Til vurdering først, deretter lengst siden pålogging
$rows = $rows | Sort-Object @{e = { $_.'Til vurdering' -eq 'Ja' }; Descending = $true },
                            @{e = { if ($null -eq $_.'Dager siden pålogging') { [int]::MaxValue } else { $_.'Dager siden pålogging' } }; Descending = $true }

if (Test-Path $Path) { Remove-Item $Path -Force }

# --- Ark: Gjestebrukere ---
$pkg = $rows | Export-Excel -Path $Path -WorksheetName 'Gjestebrukere' -TableName 'Gjester' -TableStyle Medium2 `
                            -FreezeTopRow -AutoSize -PassThru
$ws = $pkg.Workbook.Worksheets['Gjestebrukere']
$lastRow = $rows.Count + 1
$cols = $rows[0].PSObject.Properties.Name
function ColLetter([string]$name) {
    $n = [array]::IndexOf($cols, $name) + 1; $s = ''
    while ($n -gt 0) { $r = ($n - 1) % 26; $s = [char](65 + $r) + $s; $n = [math]::Floor(($n - 1) / 26) }
    $s
}
$lastCol    = ColLetter $cols[-1]
$reviewCol  = ColLetter 'Til vurdering'
$statusCol  = ColLetter 'Status'
$decisionCol = ColLetter 'Kundens beslutning'
$commentCol = ColLetter 'Kommentar'

foreach ($c in 'Opprettet', 'Siste pålogging') {
    $l = ColLetter $c
    Set-ExcelRange -Worksheet $ws -Range "$($l)2:$($l)$lastRow" -NumberFormat 'yyyy-mm-dd'
}

# Rød: til vurdering. Gul: ny gjest som ikke har logget på ennå.
Add-ConditionalFormatting -Worksheet $ws -Address "A2:$($lastCol)$lastRow" -RuleType Expression `
    -ConditionValue "=`$$($reviewCol)2=""Ja""" -BackgroundColor ([System.Drawing.Color]::FromArgb(255, 199, 206)) -ForegroundColor ([System.Drawing.Color]::FromArgb(156, 0, 6))
Add-ConditionalFormatting -Worksheet $ws -Address "A2:$($lastCol)$lastRow" -RuleType Expression `
    -ConditionValue "=`$$($statusCol)2=""Aldri logget på (ny gjest)""" -BackgroundColor ([System.Drawing.Color]::FromArgb(255, 235, 156))

# Beslutningskolonne med nedtrekksliste, tydelig markert som kundens felt
Add-ExcelDataValidationRule -Worksheet $ws -Range "$($decisionCol)2:$($decisionCol)$lastRow" -ValidationType List `
    -ValueSet @('Behold', 'Slett', 'Usikker') -ShowErrorMessage -ErrorStyle stop `
    -ErrorTitle 'Ugyldig verdi' -ErrorBody 'Velg Behold, Slett eller Usikker.'
foreach ($l in $decisionCol, $commentCol) {
    Set-ExcelRange -Worksheet $ws -Range "$($l)1" -BackgroundColor ([System.Drawing.Color]::FromArgb(0, 112, 192)) -FontColor White -Bold
}
$ws.Column([array]::IndexOf($cols, 'Kommentar') + 1).Width = 40
$ws.Column([array]::IndexOf($cols, 'Grupper/Teams') + 1).Width = 50
$ws.Column([array]::IndexOf($cols, 'Status') + 1).Width = 38

# --- Ark: Sammendrag ---
$summary = @(
    [pscustomobject]@{ Nøkkel = 'Tenant';                         Verdi = $org.DisplayName }
    [pscustomobject]@{ Nøkkel = 'Rapport generert';               Verdi = $now.ToString('yyyy-MM-dd HH:mm') }
    [pscustomobject]@{ Nøkkel = 'Inaktivitetsgrense (dager)';     Verdi = $InactiveDays }
    [pscustomobject]@{ Nøkkel = 'Totalt antall gjester';          Verdi = $rows.Count }
)
$summary += $rows | Group-Object Status | Sort-Object Name |
            ForEach-Object { [pscustomobject]@{ Nøkkel = "Status: $($_.Name)"; Verdi = $_.Count } }
$summary += [pscustomobject]@{ Nøkkel = 'Til vurdering av kunde'; Verdi = @($rows | Where-Object 'Til vurdering' -eq 'Ja').Count }

$pkg = $summary | Export-Excel -ExcelPackage $pkg -WorksheetName 'Sammendrag' -AutoSize -MoveToStart -PassThru
$sws = $pkg.Workbook.Worksheets['Sammendrag']
$start = $summary.Count + 3
$help = @(
    'Slik går du gjennom rapporten:',
    '1. Gå til arket "Gjestebrukere". Røde rader har ikke logget på i perioden og er til vurdering.',
    '2. Gule rader er nylig inviterte gjester som ikke har logget på ennå (normalt ingen handling).',
    '3. Velg Behold / Slett / Usikker i kolonnen "Kundens beslutning" for de røde radene.',
    '4. Bruk "Kommentar" for begrunnelse, f.eks. sesongbasert samarbeid eller kontaktperson.',
    '',
    'Merk: "Siste pålogging" er siste vellykkede pålogging (interaktiv eller ikke-interaktiv).',
    'Påloggingsdata fra før april 2020 finnes ikke i Entra ID.'
)
for ($k = 0; $k -lt $help.Count; $k++) { $sws.Cells["A$($start + $k)"].Value = $help[$k] }
$sws.Cells["A$start"].Style.Font.Bold = $true
$sws.Cells['A1:B1'].Style.Font.Bold = $true

Close-ExcelPackage $pkg
Write-Host "Rapport lagret: $Path" -ForegroundColor Green
