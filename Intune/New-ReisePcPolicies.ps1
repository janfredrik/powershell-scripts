<#
.SYNOPSIS
  Oppretter Intune-policyer for reise-PC-er:
    1. BitLocker med TPM + oppstarts-PIN (kopi av eksisterende BitLocker-policy, med endret oppstartsautentisering)
    2. Blokkering av all flyttbar lagring (USB, CD/DVD, telefoner via MTP)
  Tildeler begge til en enhetsgruppe og unntar samme gruppe fra eksisterende BitLocker-policy.

.NOTES
  Krever: Microsoft.Graph.Authentication
  Rettigheter: DeviceManagementConfiguration.ReadWrite.All, Group.ReadWrite.All
  Kjør med -WhatIf først for å se hva som blir gjort.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ExistingBitLockerPolicyName,                  # Navn på dagens BitLocker-policy (Settings catalog). Påkrevd uten -SkipBitLocker
    [switch]$SkipBitLocker,                                # Lag bare USB-policyen

    [string]$GroupName          = 'SG-Intune-Reise-PC',    # Enhetsgruppe for reise-PC-ene
    [string]$BitLockerPolicyName = 'Reise-PC - BitLocker TPM+PIN',
    [string]$UsbPolicyName       = 'Reise-PC - Blokker flyttbar lagring',
    [ValidateRange(6,20)]
    [int]$MinPinLength          = 6
)

$ErrorActionPreference = 'Stop'
$base = 'https://graph.microsoft.com/beta'

Import-Module Microsoft.Graph.Authentication
Connect-MgGraph -Scopes 'DeviceManagementConfiguration.ReadWrite.All','Group.ReadWrite.All' -NoWelcome

#region Gruppe
$group = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/groups?`$filter=displayName eq '$GroupName'").value | Select-Object -First 1
if (-not $group) {
    if ($PSCmdlet.ShouldProcess($GroupName, 'Opprett sikkerhetsgruppe')) {
        $group = Invoke-MgGraphRequest POST 'https://graph.microsoft.com/v1.0/groups' -Body (@{
            displayName     = $GroupName
            description     = 'Reise-PC-er: BitLocker PIN og USB-blokk'
            mailEnabled     = $false
            mailNickname    = ($GroupName -replace '[^a-zA-Z0-9]', '')
            securityEnabled = $true
        } | ConvertTo-Json)
        Write-Host "Opprettet gruppe: $GroupName ($($group.id)) - legg til enhetene manuelt." -ForegroundColor Yellow
    }
} else {
    Write-Host "Bruker eksisterende gruppe: $GroupName ($($group.id))"
}
#endregion

if (-not $SkipBitLocker -and -not $ExistingBitLockerPolicyName) {
    throw "Angi -ExistingBitLockerPolicyName, eller bruk -SkipBitLocker for bare USB-policyen."
}

if (-not $SkipBitLocker) {
#region Hent eksisterende BitLocker-policy
function Get-AllPages($uri) {
    $items = @()
    while ($uri) {
        $r = Invoke-MgGraphRequest GET $uri
        $items += $r.value
        $uri = $r.'@odata.nextLink'
    }
    $items
}
function Format-Name($n) { ($n -replace '[–—]', '-').Trim().ToLower() }

$wanted   = Format-Name $ExistingBitLockerPolicyName
$existing = Get-AllPages "$base/deviceManagement/configurationPolicies?`$select=id,name,platforms,technologies,templateReference" |
    Where-Object { (Format-Name $_.name) -eq $wanted } | Select-Object -First 1

if (-not $existing) {
    $intent = Get-AllPages "$base/deviceManagement/intents" | Where-Object { (Format-Name $_.displayName) -eq $wanted }
    $devCfg = Get-AllPages "$base/deviceManagement/deviceConfigurations" | Where-Object { (Format-Name $_.displayName) -eq $wanted }
    if ($intent) { throw "'$ExistingBitLockerPolicyName' er en eldre Endpoint security-profil (intent). Den kan ikke kopieres med dette scriptet - se veiledning." }
    if ($devCfg) { throw "'$ExistingBitLockerPolicyName' er en Endpoint protection-mal (deviceConfiguration, $($devCfg.'@odata.type')). Den kan ikke kopieres med dette scriptet - se veiledning." }
    $bl = Get-AllPages "$base/deviceManagement/configurationPolicies?`$select=name" | Where-Object name -like '*itLocker*' | ForEach-Object name
    throw "Fant ikke '$ExistingBitLockerPolicyName'. Settings catalog-policyer med 'BitLocker' i navnet: $($bl -join '; ')"
}

$existingSettings = (Invoke-MgGraphRequest GET "$base/deviceManagement/configurationPolicies/$($existing.id)/settings").value
Write-Host "Fant '$($existing.name)' med $($existingSettings.Count) innstillinger."
#endregion

#region Bygg BitLocker-innstillinger: kopi + TPM/PIN
$p = 'device_vendor_msft_bitlocker_systemdrivesrequirestartupauthentication'
$replaceIds = @($p, 'device_vendor_msft_bitlocker_systemdrivesminimumpinlength')

function New-ChoiceChild($id, $value) {
    @{
        '@odata.type'       = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
        settingDefinitionId = $id
        choiceSettingValue  = @{ value = "${id}_$value"; children = @() }
    }
}

$startupAuth = @{
    '@odata.type'   = '#microsoft.graph.deviceManagementConfigurationSetting'
    settingInstance = @{
        '@odata.type'       = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
        settingDefinitionId = $p
        choiceSettingValue  = @{
            value    = "${p}_1"                                                   # Enabled
            children = @(
                New-ChoiceChild "${p}_configurenontpmstartupkeyusage_name"   '0'  # Tillat BitLocker uten TPM: Nei
                New-ChoiceChild "${p}_configuretpmusagedropdown_name"        '0'  # TPM alene: Ikke tillat
                New-ChoiceChild "${p}_configurepinusagedropdown_name"        '1'  # TPM + PIN: Krev
                New-ChoiceChild "${p}_configuretpmstartupkeyusagedropdown_name" '0' # TPM + nøkkel: Ikke tillat
                New-ChoiceChild "${p}_configuretpmpinkeyusagedropdown_name"  '0'  # TPM + nøkkel + PIN: Ikke tillat
            )
        }
    }
}

$pinLen = 'device_vendor_msft_bitlocker_systemdrivesminimumpinlength'
$minPin = @{
    '@odata.type'   = '#microsoft.graph.deviceManagementConfigurationSetting'
    settingInstance = @{
        '@odata.type'       = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
        settingDefinitionId = $pinLen
        choiceSettingValue  = @{
            value    = "${pinLen}_1"
            children = @(@{
                '@odata.type'       = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'
                settingDefinitionId = "${pinLen}_minpinlength"
                simpleSettingValue  = @{
                    '@odata.type' = '#microsoft.graph.deviceManagementConfigurationIntegerSettingValue'
                    value         = $MinPinLength
                }
            })
        }
    }
}

$newSettings = @(
    $existingSettings |
        Where-Object { $_.settingInstance.settingDefinitionId -notin $replaceIds } |
        ForEach-Object {
            @{
                '@odata.type'   = '#microsoft.graph.deviceManagementConfigurationSetting'
                settingInstance = $_.settingInstance
            }
        }
) + $startupAuth + $minPin

$blBody = @{
    name         = $BitLockerPolicyName
    description  = "Kopi av '$($existing.name)' med TPM + oppstarts-PIN (min. $MinPinLength siffer). Opprettet $(Get-Date -Format 'yyyy-MM-dd')."
    platforms    = $existing.platforms
    technologies = $existing.technologies
    settings     = $newSettings
}
if ($existing.templateReference.templateId) {
    $blBody.templateReference = @{ templateId = $existing.templateReference.templateId }
}
#endregion
}

#region USB-blokk
$usbId = 'device_vendor_msft_policy_config_admx_removablestorage_removablestorageclasses_denyall_access_2'
$usbBody = @{
    name         = $UsbPolicyName
    description  = 'All Removable Storage classes: Deny all access (USB-lagring, CD/DVD, MTP). Tastatur/mus/lading påvirkes ikke.'
    platforms    = 'windows10'
    technologies = 'mdm'
    settings     = @(@{
        '@odata.type'   = '#microsoft.graph.deviceManagementConfigurationSetting'
        settingInstance = @{
            '@odata.type'       = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
            settingDefinitionId = $usbId
            choiceSettingValue  = @{ value = "${usbId}_1"; children = @() }
        }
    })
}
#endregion

#region Opprett og tildel
function New-Policy($body) {
    $existingNew = (Invoke-MgGraphRequest GET "$base/deviceManagement/configurationPolicies?`$filter=name eq '$($body.name)'").value
    if ($existingNew) { Write-Warning "Policy '$($body.name)' finnes allerede - hopper over."; return $null }
    $json = $body | ConvertTo-Json -Depth 50
    $policy = Invoke-MgGraphRequest POST "$base/deviceManagement/configurationPolicies" -Body $json -ContentType 'application/json'
    Write-Host "Opprettet: $($policy.name) ($($policy.id))" -ForegroundColor Green
    $policy
}

function Set-GroupAssignment($policyId, $groupId) {
    $assign = @{ assignments = @(@{
        target = @{
            '@odata.type' = '#microsoft.graph.groupAssignmentTarget'
            groupId       = $groupId
        }
    }) } | ConvertTo-Json -Depth 10
    Invoke-MgGraphRequest POST "$base/deviceManagement/configurationPolicies/$policyId/assign" -Body $assign -ContentType 'application/json' | Out-Null
}

$bodies = if ($SkipBitLocker) { @($usbBody) } else { @($blBody, $usbBody) }

if ($WhatIfPreference) {
    foreach ($body in $bodies) {
        $file = Join-Path $PWD (($body.name -replace '[^\w\-]+', '_') + '.json')
        $body | ConvertTo-Json -Depth 50 | Set-Content -Path $file -Encoding utf8 -WhatIf:$false
        Write-Host "WhatIf: payload lagret til $file" -ForegroundColor Cyan
    }
}

foreach ($body in $bodies) {
    if ($PSCmdlet.ShouldProcess($body.name, 'Opprett policy og tildel til gruppe')) {
        $pol = New-Policy $body
        if ($pol -and $group) { Set-GroupAssignment $pol.id $group.id; Write-Host "  Tildelt: $GroupName" }
    }
}
#endregion

if (-not $SkipBitLocker) {
#region Unnta gruppen fra eksisterende BitLocker-policy
$assignments = (Invoke-MgGraphRequest GET "$base/deviceManagement/configurationPolicies/$($existing.id)/assignments").value

if ($assignments.target.'@odata.type' -contains '#microsoft.graph.allLicensedUsersAssignmentTarget') {
    Write-Warning "Eksisterende policy er tildelt 'All users'. Intune støtter ikke å unnta en enhetsgruppe fra en brukertildeling - endre tildelingen til enhetsgrupper/All devices først."
}

if ($assignments.target.groupId -contains $group.id) {
    Write-Host "Gruppen er allerede i tildelingene til '$($existing.name)'."
}
elseif ($PSCmdlet.ShouldProcess($existing.name, "Legg til unntak for $GroupName")) {
    $all = @($assignments | ForEach-Object { @{ target = $_.target } })
    $all += @{ target = @{
        '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'
        groupId       = $group.id
    } }
    Invoke-MgGraphRequest POST "$base/deviceManagement/configurationPolicies/$($existing.id)/assign" `
        -Body (@{ assignments = $all } | ConvertTo-Json -Depth 10) -ContentType 'application/json' | Out-Null
    Write-Host "Unntak lagt til på '$($existing.name)'." -ForegroundColor Green
}
#endregion
}

Write-Host "`nNeste steg:"
Write-Host " 1. Legg reise-PC-ene i '$GroupName' (enhetsobjekter)."
Write-Host " 2. Synk enhetene, og sett PIN som admin:"
Write-Host "    Add-BitLockerKeyProtector -MountPoint C: -TpmAndPinProtector -Pin (Read-Host -AsSecureString 'PIN')"
Write-Host " 3. Kontroller: manage-bde -protectors -get C:  (skal vise 'TPM And PIN', ikke 'TPM')"
Write-Host " 4. Kontroller at gjenopprettingsnøkkelen ligger i Entra, restart og test PIN + USB."
