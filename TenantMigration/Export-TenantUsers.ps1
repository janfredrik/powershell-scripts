<#
.SYNOPSIS
    Eksporterer brukere med UPN *@<domene> fra en tenant, med attributter som trengs
    for å gjenopprette dem i en ny tenant (tenant-til-tenant-migrering).

.DESCRIPTION
    Henter identitet, kontakt-, organisasjons- og e-postattributter, lisenser, leder,
    on-prem-ankere og (valgfritt) gruppemedlemskap og MFA-telefon/e-post.
    Skriver både CSV (flat, til Excel/import) og JSON (full struktur med arrays).

.EXAMPLE
    .\Export-TenantUsers.ps1 -Domain domene.no
    .\Export-TenantUsers.ps1 -Domain 'domene.*'
    .\Export-TenantUsers.ps1 -Domain domene.no, domene.se
    .\Export-TenantUsers.ps1 -Domain domene.no -IncludeGroups -IncludeAuthMethods -TenantId <guid>

.NOTES
    Krever Microsoft.Graph-modulen (Microsoft.Graph.Users, .Identity.DirectoryManagement,
    .Identity.SignIns ved -IncludeAuthMethods).
#>
[CmdletBinding()]
param(
    # Ett eller flere domener, wildcard støttes: 'domene.*' eller domene.no,domene.se
    [Parameter(Mandatory)]
    [string[]]$Domain,

    [string]$OutputPath,

    [string]$TenantId,

    # Ta med gruppemedlemskap (navn) per bruker
    [switch]$IncludeGroups,

    # Ta med registrerte MFA-telefonnumre og e-post (kan forhåndsregistreres i ny tenant)
    [switch]$IncludeAuthMethods,

    # Logg inn med device code (f.eks. fra server/SSH uten nettleser)
    [switch]$UseDeviceCode
)

$ErrorActionPreference = 'Stop'
$Domain = @($Domain | ForEach-Object { $_.TrimStart('*').TrimStart('@').ToLower() })
if (-not $OutputPath) {
    $safeName   = ($Domain -join '_') -replace '[\*\?]', 'x'
    $OutputPath = ".\UserExport-$safeName-$(Get-Date -Format 'yyyyMMdd-HHmm')"
}

# --- Tilkobling ---------------------------------------------------------------
$scopes = @('User.Read.All', 'Organization.Read.All')
if ($IncludeGroups)      { $scopes += 'GroupMember.Read.All' }
if ($IncludeAuthMethods) { $scopes += 'UserAuthenticationMethod.Read.All' }

$connectParams = @{ Scopes = $scopes; NoWelcome = $true }
if ($TenantId)      { $connectParams.TenantId = $TenantId }
if ($UseDeviceCode) { $connectParams.UseDeviceCode = $true }
Connect-MgGraph @connectParams

$ctx = Get-MgContext
Write-Host "Koblet til tenant $($ctx.TenantId) som $($ctx.Account)" -ForegroundColor Cyan

# --- Lisens-oppslag (SkuId -> SkuPartNumber) ----------------------------------
$skuMap = @{}
try {
    Get-MgSubscribedSku -All -ErrorAction Stop | ForEach-Object { $skuMap[[string]$_.SkuId] = $_.SkuPartNumber }
} catch {
    throw "Graph-kall feilet rett etter innlogging - sjekk auth/rettigheter før du fortsetter. Feil: $($_.Exception.Message)"
}

# --- Hent brukere -------------------------------------------------------------
$props = @(
    'id', 'userPrincipalName', 'displayName', 'givenName', 'surname',
    'mail', 'mailNickname', 'proxyAddresses', 'otherMails',
    'jobTitle', 'department', 'companyName', 'officeLocation',
    'employeeId', 'employeeType', 'employeeHireDate', 'employeeOrgData',
    'usageLocation', 'preferredLanguage',
    'mobilePhone', 'businessPhones', 'faxNumber',
    'streetAddress', 'city', 'postalCode', 'state', 'country',
    'accountEnabled', 'userType', 'createdDateTime',
    'onPremisesSyncEnabled', 'onPremisesImmutableId', 'onPremisesSamAccountName',
    'onPremisesExtensionAttributes', 'assignedLicenses'
)

Write-Host "Henter brukere..." -ForegroundColor Cyan
$allUsers = Get-MgUser -All -Property $props -ExpandProperty 'manager($select=userPrincipalName)' -ErrorAction Stop
$users = @($allUsers | Where-Object {
    $upn = $_.UserPrincipalName
    $Domain | Where-Object { $upn -like "*@$_" }
} | Sort-Object UserPrincipalName)

$patterns = ($Domain | ForEach-Object { "*@$_" }) -join ', '
Write-Host "Fant $($users.Count) brukere med UPN $patterns (av $($allUsers.Count) totalt)" -ForegroundColor Green
$users | Group-Object { ($_.UserPrincipalName -split '@')[1].ToLower() } | Sort-Object Name |
    ForEach-Object { Write-Host ("  {0,-30} {1}" -f $_.Name, $_.Count) }
if (-not $users) { return }

# --- Bygg eksport -------------------------------------------------------------
$records = [System.Collections.Generic.List[object]]::new()
$i = 0

foreach ($u in $users) {
    $i++
    Write-Progress -Activity 'Behandler brukere' -Status $u.UserPrincipalName -PercentComplete ($i / $users.Count * 100)

    $primarySmtp = ($u.ProxyAddresses | Where-Object { $_ -cmatch '^SMTP:' }) -replace '^SMTP:', ''
    $aliases     = @($u.ProxyAddresses | Where-Object { $_ -cmatch '^smtp:' } | ForEach-Object { $_ -replace '^smtp:', '' })
    $otherProxy  = @($u.ProxyAddresses | Where-Object { $_ -notmatch '^smtp:' })   # X500, SIP osv.

    # Extension attributes 1-15 (kun utfylte)
    $ext = [ordered]@{}
    if ($u.OnPremisesExtensionAttributes) {
        1..15 | ForEach-Object {
            $v = $u.OnPremisesExtensionAttributes."ExtensionAttribute$_"
            if ($v) { $ext["extensionAttribute$_"] = $v }
        }
    }

    $rec = [ordered]@{
        UserPrincipalName        = $u.UserPrincipalName
        DisplayName              = $u.DisplayName
        GivenName                = $u.GivenName
        Surname                  = $u.Surname
        MailNickname             = $u.MailNickname
        PrimarySmtpAddress       = $primarySmtp
        SmtpAliases              = $aliases
        OtherProxyAddresses      = $otherProxy
        OtherMails               = @($u.OtherMails)
        JobTitle                 = $u.JobTitle
        Department               = $u.Department
        CompanyName              = $u.CompanyName
        OfficeLocation           = $u.OfficeLocation
        EmployeeId               = $u.EmployeeId
        EmployeeType             = $u.EmployeeType
        EmployeeHireDate         = $u.EmployeeHireDate
        Division                 = $u.EmployeeOrgData.Division
        CostCenter               = $u.EmployeeOrgData.CostCenter
        Manager                  = $u.Manager.AdditionalProperties.userPrincipalName
        UsageLocation            = $u.UsageLocation
        PreferredLanguage        = $u.PreferredLanguage
        MobilePhone              = $u.MobilePhone
        BusinessPhones           = @($u.BusinessPhones)
        FaxNumber                = $u.FaxNumber
        StreetAddress            = $u.StreetAddress
        PostalCode               = $u.PostalCode
        City                     = $u.City
        State                    = $u.State
        Country                  = $u.Country
        AccountEnabled           = $u.AccountEnabled
        UserType                 = $u.UserType
        Licenses                 = @($u.AssignedLicenses | ForEach-Object {
                                        $id = [string]$_.SkuId
                                        if ($skuMap.ContainsKey($id)) { $skuMap[$id] } else { $id } })
        OnPremisesSyncEnabled    = $u.OnPremisesSyncEnabled
        OnPremisesImmutableId    = $u.OnPremisesImmutableId
        OnPremisesSamAccountName = $u.OnPremisesSamAccountName
        ExtensionAttributes      = $ext
        SourceObjectId           = $u.Id
        SourceCreatedDateTime    = $u.CreatedDateTime
    }

    if ($IncludeGroups) {
        $rec.Groups = @(Get-MgUserMemberOf -UserId $u.Id -All |
            Where-Object { $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.group' } |
            ForEach-Object { $_.AdditionalProperties.displayName } | Sort-Object)
    }

    if ($IncludeAuthMethods) {
        try {
            $phones = Get-MgUserAuthenticationPhoneMethod -UserId $u.Id -All
            $rec.MfaPhones = @($phones | ForEach-Object { "$($_.PhoneType):$($_.PhoneNumber)" })
            $rec.MfaEmail  = (Get-MgUserAuthenticationEmailMethod -UserId $u.Id -All).EmailAddress -join ';'
        } catch {
            Write-Warning "Kunne ikke hente auth-metoder for $($u.UserPrincipalName): $($_.Exception.Message)"
        }
    }

    $records.Add([pscustomobject]$rec)
}
Write-Progress -Activity 'Behandler brukere' -Completed

# --- Skriv filer --------------------------------------------------------------
$jsonPath = "$OutputPath.json"
$csvPath  = "$OutputPath.csv"

$records | ConvertTo-Json -Depth 6 | Out-File -FilePath $jsonPath -Encoding utf8

# CSV: flat ut arrays med | og extension attributes som key=value
$records | ForEach-Object {
    $flat = [ordered]@{}
    foreach ($p in $_.PSObject.Properties) {
        # NB: ikke switch her - switch itererer over arrays element for element
        $v = $p.Value
        $flat[$p.Name] = if ($v -is [System.Collections.IDictionary]) {
            ($v.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join '|'
        } elseif ($v -is [System.Collections.IEnumerable] -and $v -isnot [string]) {
            @($v) -join '|'
        } else {
            $v
        }
    }
    [pscustomobject]$flat
} | Export-Csv -Path $csvPath -Delimiter ';' -Encoding utf8 -NoTypeInformation

Write-Host "`nFerdig:" -ForegroundColor Green
Write-Host "  CSV : $csvPath"
Write-Host "  JSON: $jsonPath"
