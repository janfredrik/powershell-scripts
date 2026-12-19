<#
  Eksporterer alle Conditional Access-policyer, named locations og authentication strengths
  til JSON, og lager en oppslagstabell som oversetter GUID-er (brukere, grupper, roller, apper)
  til navn. Kun lesetilgang.

  Krever: Microsoft.Graph.Authentication (Install-Module Microsoft.Graph.Authentication)
#>
param(
    [Parameter(Mandatory)][string]$TenantId,
    [string]$OutputPath = (Join-Path $HOME "CA-export")
)

Connect-MgGraph -Scopes "Policy.Read.All","Directory.Read.All","Application.Read.All" -TenantId $TenantId -NoWelcome

New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
$policyDir = Join-Path $OutputPath "policies"
New-Item -ItemType Directory -Path $policyDir -Force | Out-Null

function Get-GraphAll([string]$Uri) {
    $items = @()
    while ($Uri) {
        $resp  = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        $items += $resp.value
        $Uri   = $resp.'@odata.nextLink'
    }
    $items
}

# 1. Policyer (beta gir flest felter, f.eks. authenticationStrength og nyere conditions)
$policies = Get-GraphAll "https://graph.microsoft.com/beta/identity/conditionalAccess/policies"
foreach ($p in $policies) {
    $safeName = ($p.displayName -replace '[\\/:*?"<>|]', '_')
    $p | ConvertTo-Json -Depth 20 | Out-File (Join-Path $policyDir "$safeName.json") -Encoding utf8
}
$policies | ConvertTo-Json -Depth 20 | Out-File (Join-Path $OutputPath "all-policies.json") -Encoding utf8

# 2. Named locations og authentication strengths
Get-GraphAll "https://graph.microsoft.com/beta/identity/conditionalAccess/namedLocations" |
    ConvertTo-Json -Depth 20 | Out-File (Join-Path $OutputPath "named-locations.json") -Encoding utf8
Get-GraphAll "https://graph.microsoft.com/beta/policies/authenticationStrengthPolicies" |
    ConvertTo-Json -Depth 20 | Out-File (Join-Path $OutputPath "auth-strengths.json") -Encoding utf8

# 3. Oversett GUID-er til navn
$ids = [System.Collections.Generic.HashSet[string]]::new()
$roleIds = [System.Collections.Generic.HashSet[string]]::new()
$appIds = [System.Collections.Generic.HashSet[string]]::new()
foreach ($p in $policies) {
    $u = $p.conditions.users
    foreach ($id in @($u.includeUsers + $u.excludeUsers + $u.includeGroups + $u.excludeGroups)) {
        if ($id -match '^[0-9a-f-]{36}$') { [void]$ids.Add($id) }
    }
    foreach ($id in @($u.includeRoles + $u.excludeRoles)) {
        if ($id -match '^[0-9a-f-]{36}$') { [void]$roleIds.Add($id) }
    }
    $a = $p.conditions.applications
    foreach ($id in @($a.includeApplications + $a.excludeApplications)) {
        if ($id -match '^[0-9a-f-]{36}$') { [void]$appIds.Add($id) }
    }
}

$lookup = @{}
$idList = @($ids)
for ($i = 0; $i -lt $idList.Count; $i += 1000) {
    $batch = $idList[$i..([Math]::Min($i + 999, $idList.Count - 1))]
    $body  = @{ ids = $batch } | ConvertTo-Json
    $resp  = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/directoryObjects/getByIds" -Body $body -OutputType PSObject
    foreach ($o in $resp.value) {
        $lookup[$o.id] = [ordered]@{
            type = $o.'@odata.type' -replace '#microsoft.graph.', ''
            name = $o.displayName
            upn  = $o.userPrincipalName
            isAssignableToRole = $o.isAssignableToRole
        }
    }
}

$roleTemplates = Get-GraphAll "https://graph.microsoft.com/v1.0/directoryRoleTemplates"
foreach ($r in $roleTemplates) {
    if ($roleIds.Contains($r.id)) { $lookup[$r.id] = [ordered]@{ type = "role"; name = $r.displayName } }
}

foreach ($appId in $appIds) {
    $sp = Get-GraphAll "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$appId'&`$select=appId,displayName"
    $lookup[$appId] = [ordered]@{ type = "application"; name = ($sp | Select-Object -First 1).displayName }
}

$lookup | ConvertTo-Json -Depth 5 | Out-File (Join-Path $OutputPath "id-lookup.json") -Encoding utf8

# 4. Medlemstall i grupper som brukes som unntak (nyttig for gjennomgang)
$groupCounts = foreach ($id in $idList) {
    if ($lookup[$id].type -eq 'group') {
        $count = Invoke-MgGraphRequest -Method GET `
            -Uri "https://graph.microsoft.com/v1.0/groups/$id/transitiveMembers/`$count" `
            -Headers @{ ConsistencyLevel = "eventual" }
        [pscustomobject]@{ id = $id; name = $lookup[$id].name; members = $count }
    }
}
$groupCounts | ConvertTo-Json | Out-File (Join-Path $OutputPath "group-member-counts.json") -Encoding utf8

Write-Host "Ferdig: $($policies.Count) policyer eksportert til $OutputPath" -ForegroundColor Green
