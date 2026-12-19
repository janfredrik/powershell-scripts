#Requires -Version 7.0
#Requires -Modules Microsoft.Graph.Authentication
<#
.SYNOPSIS
    Rapport over unntaksgrupper på Conditional Access-policyer, med nøstet gruppemedlemskap.
    Report of exclusion groups on Conditional Access policies, with nested group membership.

.DESCRIPTION
    Henter alle CA-policyer fra Microsoft Graph og ekspanderer excludeGroups rekursivt
    (grupper i grupper), pluss direkte unntatte brukere og roller.
    Lager:
      - CA-Exclusions-<tenant>-<dato>.html  : interaktiv rapport (matrise, tre per policy, brukeroversikt, søk)
      - CA-Exclusions-<tenant>-<dato>.csv   : flat liste policy -> gruppe-sti -> bruker (for Excel/pivot)

    Krever kun lesetilganger: Policy.Read.All, Directory.Read.All

.PARAMETER Language
    Språk i rapporten: 'no' (norsk, standard) eller 'en' (English).

.EXAMPLE
    .\Get-CAExclusionReport.ps1 -TenantId kunde.onmicrosoft.com

.EXAMPLE
    .\Get-CAExclusionReport.ps1 -TenantId customer.onmicrosoft.com -Language en

.PARAMETER SkipPolicy
    Policyer som utelates (wildcard). Standard: CA001-Global-BlockNonPersonas,
    siden alle persona-grupper er unntatt den.

.EXAMPLE
    .\Get-CAExclusionReport.ps1 -SkipPolicy '*BlockNonPersonas*','CA999*' -ExpandThreshold 10
#>
[CmdletBinding()]
param(
    [string]$TenantId,
    [string]$OutputFolder = (Get-Location).Path,
    # Rapportspråk / report language
    [ValidateSet('no', 'en')]
    [string]$Language = 'no',
    # Policyer som utelates fra rapporten (wildcard støttes)
    [string[]]$SkipPolicy = @('*CA001-Global-BlockNonPersonas*'),
    # Grupper med flere enn så mange brukere (totalt, inkl. nøstede) vises lukket som standard
    [int]$ExpandThreshold = 5,
    # Maks antall brukere som listes per gruppe i HTML (alle havner uansett i CSV)
    [int]$MaxUsersPerGroup = 250
)

$ErrorActionPreference = 'Stop'

#region Språk / language
$Strings = @{
    no = @{
        HtmlLang = 'no'; DateFormat = 'dd.MM.yyyy HH:mm'
        Title = 'CA-unntak'; Heading = 'Conditional Access – unntaksgrupper og medlemmer'; Generated = 'generert'
        NavSummary = 'Oppsummering'; NavMatrix = 'Matrise'; NavPolicy = 'Per policy'; NavUser = 'Per bruker'
        ExpandAll = 'Ekspander alle'; CollapseAll = 'Kollaps alle'; SearchPh = 'Søk etter bruker, gruppe eller policy…'
        KpiPolicies = 'CA-policyer ({0} på, {1} kun rapport)'; KpiGroups = 'Unike unntaksgrupper'; KpiUsers = 'Unike brukere med unntak'
        KpiNoEx = 'Policyer uten unntak'; KpiDisabled = 'Deaktiverte kontoer i unntak'; KpiGuests = 'Gjester i unntak'; KpiMissing = 'Slettede grupper på policyer'
        MatrixHeading = 'Matrise – gruppe × policy'
        MatrixLegendEx = 'gruppen er unntatt fra policyen'; SkippedNote = 'Utelatt fra rapporten'
        MatrixLegendRest = '«Brukere» = unike brukere inkl. nøstede grupper. Klikk på en policy for å se detaljer.'
        ColGroup = 'Gruppe'; ColUsers = 'Brukere'; ColPolicies = 'Policyer'; ColUser = 'Bruker'; ColStatus = 'Status'; ColCount = 'Antall policyer'; ColVia = 'Via'
        ExcludedFrom = 'Unntatt fra'; IncludedIn = 'Inkludert i'
        UserLegend = 'Brukere sortert etter hvor mange policyer de er unntatt fra (direkte eller via nøstede grupper).'
        StateOn = 'På'; StateReport = 'Kun rapport'; StateOff = 'Av'
        Target = 'Mål'; Controls = 'Kontroller'
        NoExWarn = 'Ingen unntak – sjekk at break-glass-kontoer er unntatt.'
        Exclusions = 'Unntak'; Included = 'Inkluderte grupper'
        TypeExclude = 'Unntak'; TypeInclude = 'Inkludert'
        Circular = 'Sirkulært medlemskap tilbake til'; MissingGroup = 'gruppen finnes ikke lenger, men står fortsatt på policyen'
        DeletedGroup = '(slettet/ukjent gruppe {0})'; DeletedUser = '(slettet/ukjent bruker)'
        Guest = 'Gjest'; Disabled = 'Deaktivert'; Dynamic = 'Dynamisk'; DynShort = 'Dyn'
        Direct = 'direkte'; Subgroups = 'undergrupper'; TotalUsers = 'brukere totalt'
        More = '… og {0} til (se CSV)'; EmptyGroup = '(tom gruppe)'
        Role = 'Rolle'; Group = 'Gruppe'; AllUsers = 'Alle brukere'; None = 'Ingen'
        AllGuests = 'Alle gjester/eksterne'; Guests = 'Gjester/eksterne'; GuestTypes = 'Gjester/eksterne (typer)'
        DirectOnPolicy = '(direkte på policy)'
    }
    en = @{
        HtmlLang = 'en'; DateFormat = 'yyyy-MM-dd HH:mm'
        Title = 'CA exclusions'; Heading = 'Conditional Access – exclusion groups and members'; Generated = 'generated'
        NavSummary = 'Summary'; NavMatrix = 'Matrix'; NavPolicy = 'By policy'; NavUser = 'By user'
        ExpandAll = 'Expand all'; CollapseAll = 'Collapse all'; SearchPh = 'Search for user, group or policy…'
        KpiPolicies = 'CA policies ({0} on, {1} report-only)'; KpiGroups = 'Unique exclusion groups'; KpiUsers = 'Unique excluded users'
        KpiNoEx = 'Policies without exclusions'; KpiDisabled = 'Disabled accounts excluded'; KpiGuests = 'Guests excluded'; KpiMissing = 'Deleted groups on policies'
        MatrixHeading = 'Matrix – group × policy'
        MatrixLegendEx = 'group is excluded from the policy'; SkippedNote = 'Omitted from report'
        MatrixLegendRest = '"Users" = unique users incl. nested groups. Click a policy to see details.'
        ColGroup = 'Group'; ColUsers = 'Users'; ColPolicies = 'Policies'; ColUser = 'User'; ColStatus = 'Status'; ColCount = 'Policy count'; ColVia = 'Via'
        ExcludedFrom = 'Excluded from'; IncludedIn = 'Included in'
        UserLegend = 'Users sorted by how many policies they are excluded from (directly or via nested groups).'
        StateOn = 'On'; StateReport = 'Report-only'; StateOff = 'Off'
        Target = 'Target'; Controls = 'Controls'
        NoExWarn = 'No exclusions – verify that break-glass accounts are excluded.'
        Exclusions = 'Exclusions'; Included = 'Included groups'
        TypeExclude = 'Exclude'; TypeInclude = 'Include'
        Circular = 'Circular membership back to'; MissingGroup = 'group no longer exists but is still referenced by the policy'
        DeletedGroup = '(deleted/unknown group {0})'; DeletedUser = '(deleted/unknown user)'
        Guest = 'Guest'; Disabled = 'Disabled'; Dynamic = 'Dynamic'; DynShort = 'Dyn'
        Direct = 'direct'; Subgroups = 'subgroups'; TotalUsers = 'users total'
        More = '… and {0} more (see CSV)'; EmptyGroup = '(empty group)'
        Role = 'Role'; Group = 'Group'; AllUsers = 'All users'; None = 'None'
        AllGuests = 'All guests/external users'; Guests = 'Guests/external users'; GuestTypes = 'Guests/external users (types)'
        DirectOnPolicy = '(directly on policy)'
    }
}
$T = $Strings[$Language]
#endregion

#region Graph
$connect = @{ Scopes = @('Policy.Read.All', 'Directory.Read.All'); NoWelcome = $true }
if ($TenantId) { $connect.TenantId = $TenantId }
Connect-MgGraph @connect

function Get-GraphAll([string]$Uri) {
    $out = [System.Collections.Generic.List[object]]::new()
    while ($Uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        foreach ($v in $r.value) { $out.Add($v) }
        $Uri = $r.'@odata.nextLink'
    }
    return $out   # enumereres; kallere pakker inn i @()
}

$tenantName = (Invoke-MgGraphRequest GET 'v1.0/organization?$select=displayName' -OutputType PSObject).value[0].displayName
Write-Host "Tenant: $tenantName" -ForegroundColor Cyan

$allPolicies = @(Get-GraphAll 'v1.0/identity/conditionalAccess/policies' | Sort-Object displayName)
$skipped = @($allPolicies | Where-Object { $n = $_.displayName; @($SkipPolicy | Where-Object { $n -like $_ }).Count -gt 0 })
$policies = @($allPolicies | Where-Object { $_ -notin $skipped })
Write-Host "Policies: $($policies.Count) (skipped: $(@($skipped.displayName) -join ', '))"

$RoleNames = @{}
foreach ($r in (Get-GraphAll 'v1.0/roleManagement/directory/roleDefinitions?$select=displayName,templateId')) {
    $RoleNames[$r.templateId] = $r.displayName
}
#endregion

#region Cache og oppslag
$GroupInfo = @{}; $GroupMembers = @{}; $TransitiveCache = @{}; $UserCache = @{}
$Rows = [System.Collections.Generic.List[object]]::new()

function HtmlEnc([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }

function Get-GroupInfo([string]$Id) {
    if (-not $GroupInfo.ContainsKey($Id)) {
        try {
            $g = Invoke-MgGraphRequest GET "v1.0/groups/$($Id)?`$select=id,displayName,description,groupTypes,membershipRule" -OutputType PSObject
            $GroupInfo[$Id] = [pscustomobject]@{
                Id = $Id; Name = $g.displayName; Description = $g.description
                Dynamic = ($g.groupTypes -contains 'DynamicMembership'); Rule = $g.membershipRule; Missing = $false
            }
        }
        catch {
            $GroupInfo[$Id] = [pscustomobject]@{
                Id = $Id; Name = ($T.DeletedGroup -f $Id); Description = $null
                Dynamic = $false; Rule = $null; Missing = $true
            }
        }
    }
    $GroupInfo[$Id]
}

function Get-DirectMembers([string]$Id) {
    if (-not $GroupMembers.ContainsKey($Id)) {
        $m = @()
        if (-not (Get-GroupInfo $Id).Missing) {
            $m = @(Get-GraphAll "v1.0/groups/$Id/members?`$select=id,displayName,userPrincipalName,accountEnabled,userType&`$top=999")
        }
        $GroupMembers[$Id] = $m
    }
    $GroupMembers[$Id]
}

# Alle brukere (unike) under en gruppe, rekursivt, med beskyttelse mot sirkulært medlemskap.
# Caches kun på toppnivå, slik at sirkler ikke gir ufullstendige delresultater.
function Get-TransitiveUsers([string]$Id) {
    if (-not $TransitiveCache.ContainsKey($Id)) {
        $acc = @{}
        Add-TransitiveUsers $Id ([System.Collections.Generic.HashSet[string]]::new()) $acc
        $TransitiveCache[$Id] = $acc
    }
    $TransitiveCache[$Id]
}
function Add-TransitiveUsers([string]$Id, [System.Collections.Generic.HashSet[string]]$Visited, [hashtable]$Acc) {
    if (-not $Visited.Add($Id)) { return }
    foreach ($m in (Get-DirectMembers $Id)) {
        if ($m.'@odata.type' -eq '#microsoft.graph.user') { $Acc[$m.id] = $m }
        elseif ($m.'@odata.type' -eq '#microsoft.graph.group') { Add-TransitiveUsers $m.id $Visited $Acc }
    }
}

function Get-UserInfo([string]$Id) {
    if (-not $UserCache.ContainsKey($Id)) {
        try {
            $UserCache[$Id] = Invoke-MgGraphRequest GET "v1.0/users/$($Id)?`$select=id,displayName,userPrincipalName,accountEnabled,userType" -OutputType PSObject
        }
        catch {
            $UserCache[$Id] = [pscustomobject]@{ id = $Id; displayName = $T.DeletedUser; userPrincipalName = $Id; accountEnabled = $null; userType = $null }
        }
    }
    $UserCache[$Id]
}

# Direction er intern nøkkel: 'Exclude' | 'Include'
function Get-TypeLabel([string]$Direction) { if ($Direction -eq 'Exclude') { $T.TypeExclude } else { $T.TypeInclude } }

function Add-Row($Policy, [string]$Direction, [string]$Root, [string]$Path, $User) {
    $Rows.Add([pscustomobject]@{
            Policy         = $Policy.displayName
            PolicyState    = $Policy.state
            Type           = (Get-TypeLabel $Direction)
            Direction      = $Direction
            RootGroup      = $Root
            Path           = $Path
            User           = $User.displayName
            UPN            = $User.userPrincipalName
            AccountEnabled = $User.accountEnabled
            UserType       = $User.userType
        })
}
#endregion

#region HTML-rendering
function Render-User($u) {
    $tags = ''
    if ($u.userType -eq 'Guest') { $tags += " <span class='tag guest'>$($T.Guest)</span>" }
    if ($u.accountEnabled -eq $false) { $tags += " <span class='tag dis'>$($T.Disabled)</span>" }
    "<li class='usr'>&#128100; $(HtmlEnc $u.displayName) <span class='upn'>$(HtmlEnc $u.userPrincipalName)</span>$tags</li>"
}

function Render-Group {
    param([string]$Id, [string[]]$Path, [string[]]$Ancestors, $Policy, [string]$Direction)

    $g = Get-GroupInfo $Id
    if ($Ancestors -contains $Id) {
        return "<li class='warn'>&#9851; $($T.Circular) $(HtmlEnc $g.Name)</li>"
    }
    if ($g.Missing) {
        return "<li class='warn'>&#9888; $(HtmlEnc $g.Name) – $($T.MissingGroup)</li>"
    }

    $myPath = @($Path) + $g.Name
    $myAnc = @($Ancestors) + $Id
    $root = $myPath[0]
    $pathStr = $myPath -join ' > '

    $members = @(Get-DirectMembers $Id)
    $users = @($members | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.user' } | Sort-Object displayName)
    $groups = @($members | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.group' } | Sort-Object displayName)
    $others = @($members | Where-Object { $_.'@odata.type' -notin '#microsoft.graph.user', '#microsoft.graph.group' })
    $total = (Get-TransitiveUsers $Id).Count

    $dyn = if ($g.Dynamic) { " <span class='tag dyn' title='$(HtmlEnc $g.Rule)'>$($T.Dynamic)</span>" } else { '' }
    $open = if ($total -le $ExpandThreshold) { ' open' } else { '' }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("<li class='grp'><details$open><summary>&#128101; <b>$(HtmlEnc $g.Name)</b>$dyn ")
    [void]$sb.Append("<span class='cnt'>$($users.Count) $($T.Direct) · $($groups.Count) $($T.Subgroups) · <b>$total $($T.TotalUsers)</b></span></summary><ul>")

    foreach ($sub in $groups) {
        [void]$sb.Append((Render-Group -Id $sub.id -Path $myPath -Ancestors $myAnc -Policy $Policy -Direction $Direction))
    }
    $shown = 0
    foreach ($u in $users) {
        Add-Row $Policy $Direction $root $pathStr $u
        if ($shown -lt $MaxUsersPerGroup) { [void]$sb.Append((Render-User $u)); $shown++ }
    }
    if ($users.Count -gt $MaxUsersPerGroup) {
        [void]$sb.Append("<li class='more'>$($T.More -f ($users.Count - $MaxUsersPerGroup))</li>")
    }
    foreach ($o in $others) {
        $t = ($o.'@odata.type' -replace '#microsoft.graph.', '')
        [void]$sb.Append("<li class='oth'>&#9881; $(HtmlEnc $o.displayName) <span class='tag'>$t</span></li>")
    }
    if ($members.Count -eq 0) { [void]$sb.Append("<li class='more'>$($T.EmptyGroup)</li>") }
    [void]$sb.Append('</ul></details></li>')
    $sb.ToString()
}

function Render-Assignments {
    param($Policy, [string]$Direction, [string[]]$GroupIds, [string[]]$UserIds, [string[]]$RoleIds)
    $sb = [System.Text.StringBuilder]::new()
    foreach ($rid in $RoleIds) {
        $rn = $RoleNames[$rid] ?? $rid
        [void]$sb.Append("<li class='role'>&#128737; $($T.Role): <b>$(HtmlEnc $rn)</b></li>")
    }
    foreach ($uid in $UserIds) {
        switch ($uid) {
            'All' { [void]$sb.Append("<li class='spec'>$($T.AllUsers)</li>"); continue }
            'None' { [void]$sb.Append("<li class='spec'>$($T.None)</li>"); continue }
            'GuestsOrExternalUsers' { [void]$sb.Append("<li class='spec'>$($T.AllGuests)</li>"); continue }
            default {
                $u = Get-UserInfo $uid
                Add-Row $Policy $Direction $T.DirectOnPolicy $T.DirectOnPolicy $u
                [void]$sb.Append((Render-User $u))
            }
        }
    }
    foreach ($gid in $GroupIds) {
        if (-not $Matrix.ContainsKey($gid)) { $Matrix[$gid] = @{} }
        if (-not $Matrix[$gid].ContainsKey($Policy.id)) { $Matrix[$gid][$Policy.id] = $Direction }
        [void]$sb.Append((Render-Group -Id $gid -Path @() -Ancestors @() -Policy $Policy -Direction $Direction))
    }
    $sb.ToString()
}

function Get-StateBadge([string]$State) {
    switch ($State) {
        'enabled' { "<span class='state on'>$($T.StateOn)</span>" }
        'enabledForReportingButNotEnforced' { "<span class='state rep'>$($T.StateReport)</span>" }
        default { "<span class='state off'>$($T.StateOff)</span>" }
    }
}
#endregion

#region Bygg policy-seksjoner
$Matrix = @{}   # groupId -> @{ policyId -> 'Exclude' | 'Include' }
$noExclusions = 0
$policySb = [System.Text.StringBuilder]::new()

foreach ($p in $policies) {
    Write-Host "  $($p.displayName)"
    $cu = $p.conditions.users
    $exG = @($cu.excludeGroups | Where-Object { $_ })
    $exU = @($cu.excludeUsers | Where-Object { $_ })
    $exR = @($cu.excludeRoles | Where-Object { $_ })
    $hasEx = ($exG.Count + $exU.Count + $exR.Count) -gt 0 -or $cu.excludeGuestsOrExternalUsers

    $grant = @($p.grantControls.builtInControls) -join ', '
    if ($p.grantControls.authenticationStrength) { $grant = ($grant, "Auth strength: $($p.grantControls.authenticationStrength.displayName)" | Where-Object { $_ }) -join ', ' }
    if ($p.grantControls.operator -and @($p.grantControls.builtInControls).Count -gt 1) { $grant += " ($($p.grantControls.operator))" }
    if (-not $grant) { $grant = '–' }

    [void]$policySb.Append("<section class='policy' id='p-$($p.id)'><h3>$(HtmlEnc $p.displayName) $(Get-StateBadge $p.state)</h3>")
    [void]$policySb.Append("<div class='meta'><b>$($T.Controls):</b> $(HtmlEnc $grant)</div>")

    if (-not $hasEx) {
        $noExclusions++
        [void]$policySb.Append("<div class='warnbox'>&#9888; $($T.NoExWarn)</div>")
    }
    else {
        [void]$policySb.Append("<h4>$($T.Exclusions)</h4><ul class='tree'>")
        [void]$policySb.Append((Render-Assignments -Policy $p -Direction 'Exclude' -GroupIds $exG -UserIds $exU -RoleIds $exR))
        if ($cu.excludeGuestsOrExternalUsers) {
            $types = $cu.excludeGuestsOrExternalUsers.guestOrExternalUserTypes
            [void]$policySb.Append("<li class='spec'>$($T.Guests): $(HtmlEnc $types)</li>")
        }
        [void]$policySb.Append('</ul>')
    }

    [void]$policySb.Append('</section>')
}
#endregion

#region Matrise: gruppe x policy
$mx = [System.Text.StringBuilder]::new()
[void]$mx.Append("<div class='mxwrap'><table id='matrix' class='mx'><thead><tr><th class='gname'>$($T.ColGroup)</th><th>$($T.ColUsers)</th><th>$($T.ColPolicies)</th>")
foreach ($p in $policies) {
    [void]$mx.Append("<th class='v' title='$(HtmlEnc $p.displayName)'><a href='#p-$($p.id)'><span>$(HtmlEnc $p.displayName)</span></a></th>")
}
[void]$mx.Append('</tr></thead><tbody>')
foreach ($gid in ($Matrix.Keys | Sort-Object { (Get-GroupInfo $_).Name })) {
    $g = Get-GroupInfo $gid
    $cls = if ($g.Missing) { " class='missing'" } else { '' }
    $exCount = @($Matrix[$gid].Values | Where-Object { $_ -eq 'Exclude' }).Count
    [void]$mx.Append("<tr$cls><td class='gname'>$(HtmlEnc $g.Name)$(if ($g.Dynamic) { " <span class='tag dyn'>$($T.DynShort)</span>" })</td>")
    [void]$mx.Append("<td class='num'>$((Get-TransitiveUsers $gid).Count)</td><td class='num'>$exCount</td>")
    foreach ($p in $policies) {
        $v = $Matrix[$gid][$p.id]
        if ($v -eq 'Exclude') { [void]$mx.Append("<td class='e' title='$($T.ExcludedFrom) $(HtmlEnc $p.displayName)'>&#10005;</td>") }
        else { [void]$mx.Append('<td></td>') }
    }
    [void]$mx.Append('</tr>')
}
[void]$mx.Append('</tbody></table></div>')
#endregion

#region Brukeroversikt
$exRows = @($Rows | Where-Object Direction -eq 'Exclude')
$userSummary = @($exRows | Group-Object UPN | ForEach-Object {
        $pols = @($_.Group.Policy | Select-Object -Unique | Sort-Object)
        [pscustomobject]@{
            Name     = $_.Group[0].User
            UPN      = $_.Name
            Enabled  = $_.Group[0].AccountEnabled
            UserType = $_.Group[0].UserType
            Count    = $pols.Count
            Policies = $pols
            Via      = (@($_.Group.RootGroup | Select-Object -Unique) -join ', ')
        }
    } | Sort-Object Count, Name -Descending)

$us = [System.Text.StringBuilder]::new()
[void]$us.Append("<table id='users' class='ut'><thead><tr><th>$($T.ColUser)</th><th>UPN</th><th>$($T.ColStatus)</th><th>$($T.ColCount)</th><th>$($T.ColVia)</th><th>$($T.ColPolicies)</th></tr></thead><tbody>")
foreach ($u in $userSummary) {
    $status = @()
    if ($u.UserType -eq 'Guest') { $status += "<span class='tag guest'>$($T.Guest)</span>" }
    if ($u.Enabled -eq $false) { $status += "<span class='tag dis'>$($T.Disabled)</span>" }
    $pct = if ($policies.Count) { [math]::Round(100 * $u.Count / $policies.Count) } else { 0 }
    [void]$us.Append("<tr><td>$(HtmlEnc $u.Name)</td><td class='upn'>$(HtmlEnc $u.UPN)</td><td>$($status -join ' ')</td>")
    [void]$us.Append("<td class='num'><div class='bar' style='--w:$pct%'></div>$($u.Count)</td><td>$(HtmlEnc $u.Via)</td>")
    [void]$us.Append("<td class='pl'>$(HtmlEnc ($u.Policies -join ' · '))</td></tr>")
}
[void]$us.Append('</tbody></table>')
#endregion

#region KPI og HTML
$enabled = @($policies | Where-Object state -eq 'enabled').Count
$reportOnly = @($policies | Where-Object state -eq 'enabledForReportingButNotEnforced').Count
$exGroupCount = @($Matrix.Keys | Where-Object { $Matrix[$_].Values -contains 'Exclude' }).Count
$disabledExcluded = @($userSummary | Where-Object { $_.Enabled -eq $false }).Count
$guestExcluded = @($userSummary | Where-Object { $_.UserType -eq 'Guest' }).Count
$missingGroups = @($GroupInfo.Values | Where-Object Missing).Count
$generated = Get-Date -Format $T.DateFormat

$css = @'
:root{--bg:#f6f7f9;--card:#fff;--ink:#1d2433;--muted:#667085;--line:#e4e7ec;--accent:#2f5bea;--red:#d92d20;--amber:#b54708;--green:#067647}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 "Segoe UI",system-ui,sans-serif;background:var(--bg);color:var(--ink)}
header{background:#101828;color:#fff;padding:24px 32px}header h1{margin:0 0 4px;font-size:22px}header p{margin:0;color:#98a2b3}
nav{position:sticky;top:0;z-index:5;background:#fff;border-bottom:1px solid var(--line);padding:10px 32px;display:flex;gap:16px;align-items:center;flex-wrap:wrap}
nav a{color:var(--accent);text-decoration:none;font-weight:600}nav input{margin-left:auto;padding:7px 10px;border:1px solid var(--line);border-radius:6px;min-width:280px}
nav button{padding:6px 10px;border:1px solid var(--line);background:#fff;border-radius:6px;cursor:pointer}
main{padding:24px 32px;max-width:1600px}h2{margin:32px 0 12px;font-size:18px}
.kpis{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:12px}
.kpi{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}.kpi b{display:block;font-size:26px}.kpi span{color:var(--muted);font-size:12px}
.kpi.warn b{color:var(--red)}
.policy{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 18px;margin-bottom:12px}
.policy h3{margin:0 0 4px;font-size:15px}.policy h4{margin:12px 0 4px;font-size:13px;color:var(--muted);text-transform:uppercase;letter-spacing:.04em}
.meta{color:var(--muted);font-size:12.5px}
.state{font-size:11px;font-weight:600;padding:2px 8px;border-radius:99px;margin-left:6px;vertical-align:middle}
.state.on{background:#dcfae6;color:var(--green)}.state.rep{background:#fef0c7;color:var(--amber)}.state.off{background:#f2f4f7;color:var(--muted)}
ul.tree,ul.tree ul{list-style:none;margin:0;padding-left:18px}ul.tree{padding-left:0}
ul.tree ul{border-left:1px dashed #d0d5dd;margin-left:7px}
li{padding:2px 0}summary{cursor:pointer}.cnt{color:var(--muted);font-size:12px;margin-left:6px}
.upn{color:var(--muted);font-size:12px}.more{color:var(--muted);font-style:italic}
.tag{font-size:10.5px;padding:1px 6px;border-radius:4px;background:#f2f4f7;color:var(--muted);font-weight:600}
.tag.dyn{background:#e0eaff;color:#3538cd}.tag.guest{background:#fef0c7;color:var(--amber)}.tag.dis{background:#fee4e2;color:var(--red)}
.warn,.warnbox{color:var(--red)}.warnbox{background:#fef3f2;border:1px solid #fecdca;border-radius:6px;padding:6px 10px;margin-top:8px;font-size:13px}
.role{color:#5925dc}.spec{font-weight:600}
.mxwrap{overflow:auto;background:var(--card);border:1px solid var(--line);border-radius:10px;max-height:80vh}
table{border-collapse:collapse}.mx th,.mx td{border:1px solid var(--line);padding:4px 6px}
.mx thead th{position:sticky;top:0;background:#fff;z-index:2}.mx th.v{height:220px;vertical-align:bottom;padding:6px 2px;min-width:28px}
.mx th.v span{writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap;font-weight:500;font-size:12px}
.mx th.v a{color:var(--ink);text-decoration:none}
.mx td.gname,.mx th.gname{position:sticky;left:0;background:#fff;z-index:1;white-space:nowrap;text-align:left;min-width:260px}
.mx td.e{background:#fee4e2;color:var(--red);text-align:center;font-weight:700}.mx td.i{background:#e0eaff;color:var(--accent);text-align:center}
.mx tr.missing td.gname{color:var(--red);text-decoration:line-through}
.num{text-align:right;font-variant-numeric:tabular-nums}
.ut{width:100%;background:var(--card);border:1px solid var(--line)}.ut th,.ut td{border-bottom:1px solid var(--line);padding:6px 8px;text-align:left;vertical-align:top}
.ut th{background:#f9fafb;position:sticky;top:52px}.ut td.num{position:relative;min-width:110px}
.bar{position:absolute;left:0;top:25%;height:50%;width:var(--w);background:#fee4e2;z-index:0;border-radius:0 3px 3px 0}
.ut td.num{z-index:0}.pl{font-size:12px;color:var(--muted)}
.legend{color:var(--muted);font-size:12px;margin:6px 0}
@media print{nav{display:none}.mxwrap{max-height:none;overflow:visible}.policy{break-inside:avoid}}
'@

$js = @'
<script>
var q=document.getElementById('q');
q.addEventListener('input',function(){
  var s=q.value.toLowerCase();
  document.querySelectorAll('.policy, #users tbody tr, #matrix tbody tr').forEach(function(el){
    el.style.display=(!s||el.textContent.toLowerCase().indexOf(s)>-1)?'':'none';
  });
  if(s){document.querySelectorAll('.policy details').forEach(function(d){d.open=d.textContent.toLowerCase().indexOf(s)>-1;});}
});
function setAll(o){document.querySelectorAll('details').forEach(function(d){d.open=o;});}
document.getElementById('exp').onclick=function(){setAll(true)};
document.getElementById('col').onclick=function(){setAll(false)};
window.addEventListener('beforeprint',function(){setAll(true)});
</script>
'@

$skipNote = if ($skipped.Count) { "<p class='legend'>$($T.SkippedNote): $(HtmlEnc (@($skipped.displayName) -join ', '))</p>" } else { '' }

$html = @"
<!DOCTYPE html>
<html lang="$($T.HtmlLang)"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>$($T.Title) – $(HtmlEnc $tenantName)</title><style>$css</style></head><body>
<header><h1>$($T.Heading)</h1><p>$(HtmlEnc $tenantName) · $($T.Generated) $generated</p></header>
<nav><a href="#sum">$($T.NavSummary)</a><a href="#mx">$($T.NavMatrix)</a><a href="#pol">$($T.NavPolicy)</a><a href="#usr">$($T.NavUser)</a>
<button id="exp">$($T.ExpandAll)</button><button id="col">$($T.CollapseAll)</button>
<input id="q" type="search" placeholder="$($T.SearchPh)"></nav>
<main>
<h2 id="sum">$($T.NavSummary)</h2>
<div class="kpis">
<div class="kpi"><b>$($policies.Count)</b><span>$($T.KpiPolicies -f $enabled, $reportOnly)</span></div>
<div class="kpi"><b>$exGroupCount</b><span>$($T.KpiGroups)</span></div>
<div class="kpi"><b>$($userSummary.Count)</b><span>$($T.KpiUsers)</span></div>
<div class="kpi$(if($noExclusions){' warn'})"><b>$noExclusions</b><span>$($T.KpiNoEx)</span></div>
<div class="kpi$(if($disabledExcluded){' warn'})"><b>$disabledExcluded</b><span>$($T.KpiDisabled)</span></div>
<div class="kpi"><b>$guestExcluded</b><span>$($T.KpiGuests)</span></div>
<div class="kpi$(if($missingGroups){' warn'})"><b>$missingGroups</b><span>$($T.KpiMissing)</span></div>
</div>
$skipNote

<h2 id="mx">$($T.MatrixHeading)</h2>
<div class="legend"><span style="color:#d92d20;font-weight:700">&#10005;</span> = $($T.MatrixLegendEx) · $(HtmlEnc $T.MatrixLegendRest)</div>
$($mx.ToString())

<h2 id="pol">$($T.NavPolicy)</h2>
$($policySb.ToString())

<h2 id="usr">$($T.NavUser)</h2>
<div class="legend">$($T.UserLegend)</div>
$($us.ToString())
</main>
$js
</body></html>
"@
#endregion

#region Skriv filer
$safeTenant = ($tenantName -replace '[^\w\-]', '_')
$stamp = Get-Date -Format 'yyyyMMdd'
$htmlPath = Join-Path $OutputFolder "CA-Exclusions-$safeTenant-$stamp-$Language.html"
$csvPath = Join-Path $OutputFolder "CA-Exclusions-$safeTenant-$stamp-$Language.csv"

[System.IO.File]::WriteAllText($htmlPath, $html, [System.Text.UTF8Encoding]::new($false))
# Engelsk Excel bruker komma, norsk semikolon
$delim = if ($Language -eq 'en') { ',' } else { ';' }
$Rows | Select-Object Policy, PolicyState, Type, RootGroup, Path, User, UPN, AccountEnabled, UserType |
    Export-Csv -Path $csvPath -NoTypeInformation -Delimiter $delim -Encoding utf8BOM

Write-Host "`nHTML: $htmlPath" -ForegroundColor Green
Write-Host "CSV : $csvPath" -ForegroundColor Green
#endregion