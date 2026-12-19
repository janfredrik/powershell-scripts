<#
.SYNOPSIS
    KUN LESING. Sammenligner effektive medlemmer (inkludert nøstede grupper) i to Entra-grupper.

.DESCRIPTION
    Går rekursivt gjennom begge gruppene og viser:
        KunA   medlem av gruppe A, ikke B
        KunB   medlem av gruppe B, ikke A
        Begge  medlem av begge
    Kolonnene ViaA og ViaB viser hvilken vei medlemskapet kommer:
        "Direkte" eller kjeden av nøstede grupper, f.eks. "CA-Persona-Internals > SG-Ansatte-Oslo".

    Lagrer resultatet som CSV og viser en oppsummering.

.PERMISSIONS
    Graph (delegert): GroupMember.Read.All, User.Read.All (begge har allerede samtykke i denne tenanten)
    Entra-rolle: Global Reader eller Directory Readers holder.

.EXAMPLE
    .\Compare-EntraGroups.ps1 -GroupA CA-Persona-Internals -GroupB CA-Persona-Internals-ManagedDevice -TenantId <tenant>
    .\Compare-EntraGroups.ps1 -GroupA ... -GroupB ... -IncludeAllTypes -GridView
#>
[CmdletBinding()]
param(
    [string]$GroupA = 'CA-Persona-Internals',
    [string]$GroupB = 'CA-Persona-Internals-ManagedDevice',
    [string]$TenantId,
    [string]$ClientId,
    [switch]$UseDeviceCode,
    # Bruk bare rettigheter som allerede har admin consent på appen, ellers krever Entra admin-godkjenning.
    [string[]]$Scopes = @('GroupMember.Read.All', 'User.Read.All'),
    [switch]$IncludeAllTypes,     # ta med enheter, service principals osv. (standard: kun brukere)
    [switch]$GridView,            # vis resultatet i Out-GridView (Windows)
    [string]$OutputFile = ".\GroupCompare-$(Get-Date -Format 'yyyyMMdd-HHmm').csv"
)

$ErrorActionPreference = 'Stop'

# --- Tilkobling ----------------------------------------------------------------
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
$connect = @{ Scopes = $Scopes; NoWelcome = $true; ContextScope = 'Process' }
if ($TenantId)      { $connect.TenantId = $TenantId }
if ($ClientId)      { $connect.ClientId = $ClientId }
if ($UseDeviceCode) { $connect.UseDeviceCode = $true }
Connect-MgGraph @connect
$ctx = Get-MgContext
Write-Host "Tenant: $($ctx.TenantId)   Konto: $($ctx.Account)" -ForegroundColor DarkGray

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

function Resolve-Group {
    param([string]$NameOrId)
    if ($NameOrId -match '^[0-9a-fA-F-]{36}$') {
        return Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups/${NameOrId}?`$select=id,displayName,groupTypes,membershipRule"
    }
    $n = $NameOrId.Replace("'", "''")
    $hits = @((Invoke-MgGraphRequest -Method GET -Uri "v1.0/groups?`$filter=displayName eq '$n'&`$select=id,displayName,groupTypes,membershipRule").value)
    if ($hits.Count -ne 1) { throw "Fant $($hits.Count) grupper med navnet '$NameOrId'. Bruk objekt-ID." }
    $hits[0]
}

# Går rekursivt gjennom gruppen og returnerer @{ objektId = @{ Obj; Paths } }
function Get-EffectiveMembers {
    param($Root)
    $result  = @{}
    $visited = [System.Collections.Generic.HashSet[string]]::new()
    $queue   = [System.Collections.Generic.Queue[object]]::new()
    $queue.Enqueue(@{ Id = $Root.id; Path = @() })
    $nested = 0

    while ($queue.Count -gt 0) {
        $item = $queue.Dequeue()
        if (-not $visited.Add($item.Id)) { continue }   # beskytter mot sykliske nøstinger

        $members = Get-All "v1.0/groups/$($item.Id)/members?`$select=id,displayName,userPrincipalName,accountEnabled,userType&`$top=999"
        foreach ($m in $members) {
            $type = ($m.'@odata.type' -replace '#microsoft.graph.', '')
            if ($type -eq 'group') {
                $nested++
                $queue.Enqueue(@{ Id = $m.id; Path = $item.Path + $m.displayName })
                continue
            }
            if (-not $IncludeAllTypes -and $type -ne 'user') { continue }

            $via = if ($item.Path.Count -eq 0) { 'Direkte' } else { $item.Path -join ' > ' }
            if (-not $result.ContainsKey($m.id)) {
                $result[$m.id] = @{ Obj = $m; Type = $type; Paths = [System.Collections.Generic.List[string]]::new() }
            }
            if ($via -notin $result[$m.id].Paths) { $result[$m.id].Paths.Add($via) }
        }
    }
    Write-Host ("  {0}: {1} effektive medlemmer, {2} nøstede grupper" -f $Root.displayName, $result.Count, $nested) -ForegroundColor DarkGray
    $result
}

# --- Hent medlemmer ------------------------------------------------------------
$gA = Resolve-Group $GroupA
$gB = Resolve-Group $GroupB
foreach ($g in @($gA, $gB)) {
    if ($g.groupTypes -contains 'DynamicMembership') {
        Write-Host "  $($g.displayName) er dynamisk: $($g.membershipRule)" -ForegroundColor DarkGray
    }
}

Write-Host "Henter medlemmer ..." -ForegroundColor Cyan
$mA = Get-EffectiveMembers $gA
$mB = Get-EffectiveMembers $gB

# --- Sammenlign ----------------------------------------------------------------
$allIds = [System.Collections.Generic.HashSet[string]]::new()
foreach ($id in $mA.Keys + $mB.Keys) { [void]$allIds.Add($id) }

$rows = foreach ($id in $allIds) {
    $a = $mA[$id]; $b = $mB[$id]
    $e = if ($a) { $a } else { $b }
    [pscustomobject][ordered]@{
        Status         = if ($a -and $b) { 'Begge' } elseif ($a) { 'KunA' } else { 'KunB' }
        DisplayName    = $e.Obj.displayName
        UPN            = $e.Obj.userPrincipalName
        Type           = $e.Type
        UserType       = $e.Obj.userType
        AccountEnabled = $e.Obj.accountEnabled
        ViaA           = if ($a) { $a.Paths -join ' | ' } else { '' }
        ViaB           = if ($b) { $b.Paths -join ' | ' } else { '' }
        ObjectId       = $id
    }
}
$rows = @($rows | Sort-Object Status, DisplayName)
$rows | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8 -Delimiter ';'

# --- Resultat ------------------------------------------------------------------
$kunA  = @($rows | Where-Object Status -eq 'KunA')
$kunB  = @($rows | Where-Object Status -eq 'KunB')
$begge = @($rows | Where-Object Status -eq 'Begge')

Write-Host ""
Write-Host "A = $($gA.displayName)" -ForegroundColor Cyan
Write-Host "B = $($gB.displayName)" -ForegroundColor Cyan
Write-Host ("  Kun i A:  {0}" -f $kunA.Count)
Write-Host ("  Kun i B:  {0}" -f $kunB.Count)
Write-Host ("  I begge:  {0}" -f $begge.Count)

foreach ($set in @(@{ Title = "Kun i A ($($gA.displayName))"; Rows = $kunA; Via = 'ViaA' },
                   @{ Title = "Kun i B ($($gB.displayName))"; Rows = $kunB; Via = 'ViaB' })) {
    if ($set.Rows.Count -eq 0) { continue }
    Write-Host ""
    Write-Host "=== $($set.Title) ===" -ForegroundColor Yellow
    $set.Rows | Format-Table DisplayName, UPN, AccountEnabled, $set.Via -AutoSize -Wrap
}

# Hvilke nøstede grupper står for forskjellen?
$diffVia = @($kunA | ForEach-Object { $_.ViaA -split ' \| ' }) + @($kunB | ForEach-Object { $_.ViaB -split ' \| ' })
if ($diffVia) {
    Write-Host ""
    Write-Host "Forskjellen kommer fra (vei -> antall):" -ForegroundColor Cyan
    $diffVia | Group-Object | Sort-Object Count -Descending |
        ForEach-Object { Write-Host ("  {0,5}  {1}" -f $_.Count, $_.Name) }
}

Write-Host ""
Write-Host "CSV: $OutputFile" -ForegroundColor DarkGray
if ($GridView) { $rows | Out-GridView -Title "$($gA.displayName) vs $($gB.displayName)" }
