<#
.SYNOPSIS
    Reparerer en brukere_med_info.csv der Excel har slettet tomme celler med
    "Flytt celler mot venstre" (CompanyName/Department forsvant, resten ble skjøvet).
    Fjerner også tomme rader. Originalfilen endres ikke.

.EXAMPLE
    .\Repair-UserInfoCsv.ps1 -InputFile .\brukere_med_info.csv
#>
param(
    [Parameter(Mandatory)]
    [string]$InputFile,
    [string]$OutputFile
)

$inPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InputFile)
if (-not $OutputFile) {
    $OutputFile = [IO.Path]::Combine([IO.Path]::GetDirectoryName($inPath),
                  [IO.Path]::GetFileNameWithoutExtension($inPath) + "_reparert.csv")
}
$outPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFile)

# --- Finn encoding: UTF-8 med BOM, ellers ANSI (Excel "CSV (semikolondelt)") ---
$bytes = [IO.File]::ReadAllBytes($inPath)
$enc = if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
    New-Object System.Text.UTF8Encoding $true
} else {
    [Text.Encoding]::GetEncoding(1252)
}

# --- Les med en ekte CSV-parser (håndterer anførselstegn) ----------------------
Add-Type -AssemblyName Microsoft.VisualBasic
$parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($inPath, $enc)
$parser.TextFieldType = 'Delimited'
$parser.SetDelimiters(';')
$parser.HasFieldsEnclosedInQuotes = $true

$header = $parser.ReadFields()
$colCount = $header.Count
$enabledIdx = [Array]::IndexOf(($header | ForEach-Object { $_.Trim() }), 'Enabled')
$companyIdx = [Array]::IndexOf(($header | ForEach-Object { $_.Trim() }), 'CompanyName')
$deptIdx    = [Array]::IndexOf(($header | ForEach-Object { $_.Trim() }), 'Department')
if ($enabledIdx -lt 0 -or $companyIdx -lt 0 -or $deptIdx -lt 0) {
    throw "Fant ikke kolonnene CompanyName/Department/Enabled i overskriften: $($header -join ';')"
}

$rows = New-Object System.Collections.Generic.List[object]
$fixed = 0; $check = 0; $removed = 0

while (-not $parser.EndOfData) {
    $f = [System.Collections.Generic.List[string]]@($parser.ReadFields() | ForEach-Object { "$_".Trim() })

    # Tom rad -> hopp over
    if (-not ($f | Where-Object { $_ })) { $removed++; continue }

    $note = ""

    # Finn hvor True/False faktisk står (fra CompanyName-kolonnen og utover)
    $actual = -1
    for ($k = $companyIdx; $k -lt $f.Count; $k++) {
        if ($f[$k] -match '^(True|False|Sann|Usann|SANN|USANN)$') { $actual = $k; break }
    }

    if ($actual -ge 0 -and $actual -lt $enabledIdx) {
        $missing = $enabledIdx - $actual
        if ($missing -eq 1) {
            # Én av CompanyName/Department manglet - gjett ut fra innholdet
            $val = $f[$companyIdx]
            if ($val -match ' - ') {
                # Ser ut som avdeling ("X - Y - Z") -> CompanyName var tom
                $f.Insert($companyIdx, "")
            } else {
                # Antar at det er selskap -> Department var tom
                $f.Insert($deptIdx, "")
            }
            $note = "Sjekk CompanyName/Department"
            $check++
        } else {
            for ($m = 0; $m -lt $missing; $m++) { $f.Insert($actual, "") }
        }
        $fixed++
    }

    # Normaliser lengde (Excel legger ofte på tomme felt på slutten)
    while ($f.Count -gt $colCount -and $f[$f.Count - 1] -eq "") { $f.RemoveAt($f.Count - 1) }
    while ($f.Count -lt $colCount) { $f.Add("") }
    if ($f.Count -gt $colCount) {
        # Flere felt enn kolonner - behold alt, men flagg
        $note = (@($note, "For mange felt") | Where-Object { $_ }) -join "; "
        $check++
        $f = [System.Collections.Generic.List[string]]$f.GetRange(0, $colCount)
    }

    # Dato-kolonnene: var en dato tom, kan de andre datoene ha blitt skjøvet til venstre,
    # og da vet vi ikke hvilken dato som manglet -> flagg for manuell sjekk
    if ($actual -ge 0) {
        $dates = $f.GetRange($enabledIdx + 1, $colCount - $enabledIdx - 1)
        if (($dates | Where-Object { $_ }) -and ($dates -contains "")) {
            $note = (@($note, "Sjekk datoer") | Where-Object { $_ }) -join "; "
            $check++
        }
    }

    $obj = [ordered]@{}
    for ($c = 0; $c -lt $colCount; $c++) { $obj[$header[$c].Trim()] = $f[$c] }
    $obj['Merknad'] = $note
    $rows.Add([pscustomobject]$obj)
}
$parser.Close()

# --- Skriv ny fil (UTF-8 med BOM + semikolon) ----------------------------------
$csv = $rows | ConvertTo-Csv -NoTypeInformation -Delimiter ";"
[IO.File]::WriteAllLines($outPath, $csv, (New-Object System.Text.UTF8Encoding $true))

Write-Host "Rader: $($rows.Count) | reparert: $fixed | tomme rader fjernet: $removed | bør sjekkes manuelt: $check" -ForegroundColor Green
Write-Host "Lagret: $outPath" -ForegroundColor Green
