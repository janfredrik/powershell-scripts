<#
.SYNOPSIS
  Legger brukere inn i CA-personagrupper fra en CSV. Legger kun til medlemmer;
  fjerning fra gamle personagrupper gjøres separat.

  Kjører som TØRRKJØRING som standard. Legg til -Apply for å gjøre endringer.

.PARAMETER CsvPath
  CSV med kolonnene UPN og Group (navn på personagruppen). Kolonnen Id (objekt-ID) er valgfri
  og sparer et oppslag per bruker.

.EXAMPLE
  .\Add-PersonaMembers.ps1 -TenantId kunde.onmicrosoft.com -CsvPath .\persona-map.csv
  .\Add-PersonaMembers.ps1 -TenantId kunde.onmicrosoft.com -CsvPath .\persona-map.csv -Apply
#>
param(
    [Parameter(Mandatory)][string]$TenantId,
    [Parameter(Mandatory)][string]$CsvPath,
    [switch]$Apply
)
$ErrorActionPreference = 'Stop'
Connect-MgGraph -TenantId $TenantId -Scopes 'GroupMember.ReadWrite.All','User.Read.All' -NoWelcome

$map = Import-Csv $CsvPath
$groups = @{}; $members = @{}
foreach ($name in ($map.Group | Sort-Object -Unique)) {
  $g = @(Get-MgGroup -Filter "displayName eq '$($name -replace "'","''")'" -Property Id,DisplayName)
  if ($g.Count -ne 1) { Write-Warning "Fant $($g.Count) grupper med navnet '$name' - hopper over"; continue }
  $groups[$name] = $g[0].Id
  $members[$name] = @{}
  Get-MgGroupMember -GroupId $g[0].Id -All | ForEach-Object { $members[$name][$_.Id] = $true }
}

$done = 0; $already = 0; $failed = 0
foreach ($m in $map) {
  if (-not $groups[$m.Group]) { $failed++; continue }
  try {
    $id = $m.Id
    if (-not $id) { $id = (Get-MgUser -UserId $m.UPN -Property Id).Id }
    if ($members[$m.Group][$id]) { Write-Host "--  $($m.UPN) er allerede i $($m.Group)" -ForegroundColor DarkGray; $already++; continue }
    if ($Apply) {
      New-MgGroupMember -GroupId $groups[$m.Group] -DirectoryObjectId $id
      Write-Host "OK  $($m.UPN) -> $($m.Group)" -ForegroundColor Green
    } else {
      Write-Host "[torr] $($m.UPN) -> $($m.Group)" -ForegroundColor Yellow
    }
    $done++
  } catch { Write-Warning "$($m.UPN): $($_.Exception.Message)"; $failed++ }
}
$verb = if ($Apply) { 'lagt til' } else { 'ville blitt lagt til' }
Write-Host ""
Write-Host "Ferdig: $done $verb, $already allerede medlem, $failed feilet."
