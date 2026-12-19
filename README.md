# PowerShell-script for Microsoft 365, Entra ID og Intune

Samling av script jeg bruker i arbeid med M365, Entra ID, Conditional Access og Intune.
De fleste bruker Microsoft Graph (`Microsoft.Graph.Authentication`) og tar `-TenantId` som parameter.

> Kjør alltid simulering først (`-WhatIf` eller uten `-Apply`) der scriptet støtter det.
> Bruk på eget ansvar.

## ConditionalAccess

| Script | Hva det gjør |
|---|---|
| `Export-CAPolicies.ps1` | Eksporterer CA-policyer, named locations og authentication strengths til JSON, med oppslagstabell fra GUID til navn. Read only. |
| `Get-CAExclusionReport.ps1` | Interaktiv HTML-rapport over unntaksgrupper på CA-policyer, med nøstet medlemskap. |
| `Get-CAExclusionRenamePlan.ps1` | Lager en plan for å gi unntaksgruppene navn etter mønsteret `CA-Exclusions-<ID>-<Persona>-<Kontroll>`. |
| `Rename-CAExclusionGroups.ps1` | Utfører rename steg for steg (rename, clone, create), med backup og plan som CSV. |
| `Invoke-CAExclusionGroupChanges.ps1` | Utfører gruppedelen av `plan.csv` fra planscriptet. CA-reglene endres manuelt. |
| `Split-GroupIntoRings.ps1` | Deler en gruppe i utrullingsringer A/B/C etter prosentfordeling. |

## Identity

| Script | Hva det gjør |
|---|---|
| `Add-PersonaMembers.ps1` | Legger brukere inn i CA-personagrupper fra CSV (`UPN`, `Group`, valgfri `Id`). |
| `Compare-EntraGroups.ps1` | Sammenligner effektive medlemmer (inkludert nøstede) i to grupper. Kun lesing. |
| `Get-SmsUserAuthMethods.ps1` | Viser MFA-metoder og foretrukket metode for brukere i en CSV. Kun lesing. |
| `Fix-SmsMfaUsers.ps1` | Rydder ubrukte Authenticator-registreringer og setter push som standard for SMS-brukere. |
| `Export-GuestUserReport.ps1` | Excel-rapport over gjestebrukere for gjennomgang. |
| `Invoke-GuestCleanup.ps1` | Deaktiverer, sletter eller reaktiverer gjester basert på Excel-rapporten. |

## TenantMigration

| Script | Hva det gjør |
|---|---|
| `Export-TenantUsers.ps1` | Eksporterer brukere for ett eller flere domener til JSON (valgfritt grupper og MFA-metoder). |
| `Import-TenantUsers.ps1` | Oppretter brukerne i ny tenant fra eksporten. |
| `Update-TenantUsersAfterDomain.ps1` | Kjøres i ny tenant etter at domenet er verifisert: oppdaterer brukerne til riktig domene. |


## Lisens

MIT
