<#
.SYNOPSIS
  Leser en CSV med UserPrincipalName og viser hvilke MFA-metoder hver bruker har,
  om de har Microsoft Authenticator, og hvilken metode som er foretrukket.
  Kun lesing. Resultatet lagres som CSV.

.EXAMPLE
  .\Get-SmsUserAuthMethods.ps1 -TenantId kunde.onmicrosoft.com -CsvPath .\sms-brukere.csv
#>
param(
    [Parameter(Mandatory)][string]$TenantId,
    [string]$CsvPath    = '.\sms-brukere.csv',
    [string]$OutputPath = '.\sms-brukere-authenticator.csv'
)

Connect-MgGraph -Scopes UserAuthenticationMethod.Read.All, User.Read.All -TenantId $TenantId -NoWelcome

$users = Import-Csv $CsvPath |
  Select-Object -ExpandProperty UserPrincipalName -Unique

$result = foreach ($upn in $users) {
  try {
    $methods = Get-MgUserAuthenticationMethod -UserId $upn -ErrorAction Stop
    $pref = Invoke-MgGraphRequest -Method GET `
      -Uri "https://graph.microsoft.com/beta/users/$upn/authentication/signInPreferences"
  } catch {
    [pscustomobject]@{ UPN = $upn; HarAuthenticator = $null; AlleMetoder = "FEIL: $($_.Exception.Message)" }
    continue
  }

  $auth = $methods | Where-Object {
    $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.microsoftAuthenticatorAuthenticationMethod'
  }
  $types = $methods | ForEach-Object {
    $_.AdditionalProperties.'@odata.type' -replace '#microsoft.graph.','' -replace 'AuthenticationMethod',''
  }

  [pscustomobject]@{
    UPN                  = $upn
    HarAuthenticator     = [bool]$auth
    AuthenticatorEnhet   = ($auth | ForEach-Object { $_.AdditionalProperties.displayName }) -join '; '
    AuthenticatorLagtTil = ($auth | ForEach-Object { $_.AdditionalProperties.createdDateTime }) -join '; '
    ForetrukketMetode    = $pref.userPreferredMethodForSecondaryAuthentication
    SystemPreferred      = $pref.isSystemPreferredAuthenticationMethodEnabled
    AlleMetoder          = ($types | Sort-Object -Unique) -join ', '
  }
}

$result | Sort-Object HarAuthenticator, UPN | Format-Table -AutoSize
$result | Export-Csv $OutputPath -NoTypeInformation -Encoding UTF8