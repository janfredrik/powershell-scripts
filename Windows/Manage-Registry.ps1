# Manage-Registry.ps1
# PowerShell script to add or remove registry entries
# Usage: .\Manage-Registry.ps1 -RegistryKey "HKLM:\SOFTWARE\MyApp" -Name "MySetting" -Value "MyValue" -Action "Add"
# Usage: .\Manage-Registry.ps1 -RegistryKey "HKLM:\SOFTWARE\MyApp" -Name "MySetting" -Action "Remove"

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true, HelpMessage="Registry key path (e.g., HKLM:\SOFTWARE\MyApp)")]
    [ValidateNotNullOrEmpty()]
    [string]$RegistryKey,
    
    [Parameter(Mandatory=$true, HelpMessage="Registry value name")]
    [ValidateNotNullOrEmpty()]
    [string]$Name,
    
    [Parameter(Mandatory=$false, HelpMessage="Registry value to set (required for Add action)")]
    [string]$Value,
    
    [Parameter(Mandatory=$true, HelpMessage="Action to perform: Add or Remove")]
    [ValidateSet("Add", "Remove")]
    [string]$Action,
    
    [Parameter(Mandatory=$false, HelpMessage="Registry value type (String, DWord, etc.)")]
    [ValidateSet("String", "ExpandString", "DWord", "QWord", "Binary", "MultiString")]
    [string]$ValueType = "String",
    
    [Parameter(Mandatory=$false, HelpMessage="Force creation of registry key path if it doesn't exist")]
    [switch]$Force
)

function Write-Log {
    param([string]$Message, [string]$Level="INFO")
    Write-Host "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [$Level] $Message" -ForegroundColor $(switch ($Level) {
        "ERROR" { "Red" }
        "WARNING" { "Yellow" }
        "SUCCESS" { "Green" }
        default { "White" }
    })
}

function Test-Administrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# Main script execution
try {
    Write-Log "Starting registry management script" "INFO"
    Write-Log "Parameters: RegistryKey='$RegistryKey', Name='$Name', Action='$Action', ValueType='$ValueType'" "INFO"
    
    # Validate parameters based on action
    if ($Action -eq "Add" -and [string]::IsNullOrEmpty($Value)) {
        throw "Value parameter is required when Action is 'Add'"
    }
    
    # Check if running as administrator (required for HKLM operations)
    if ($RegistryKey -like "HKLM:*" -and -not (Test-Administrator)) {
        throw "Administrator privileges required for HKLM registry operations. Please run PowerShell as Administrator."
    }
    
    # Ensure registry key exists or create it if Force is specified
    if (-not (Test-Path -Path $RegistryKey)) {
        if ($Force) {
            try {
                New-Item -Path $RegistryKey -ItemType Directory -Force | Out-Null
                Write-Log "Created registry key: $RegistryKey" "SUCCESS"
            }
            catch {
                throw "Failed to create registry key '$RegistryKey': $_"
            }
        }
        else {
            throw "Registry key '$RegistryKey' does not exist. Use -Force parameter to create it."
        }
    }
    
    # Perform the requested action
    switch ($Action) {
        "Add" {
            Write-Log "Adding registry value: $Name = $Value (Type: $ValueType)" "INFO"
            
            # Convert value based on type
            $paramValue = switch ($ValueType) {
                "DWord" { [int32]::Parse($Value) }
                "QWord" { [int64]::Parse($Value) }
                "String" { $Value }
                "ExpandString" { $Value }
                "Binary" { 
                    # Convert hex string to byte array
                    if ($Value -match '^([0-9A-F]{2}\s*)+$') {
                        $value -split '\s+' | ForEach-Object { [Convert]::ToByte($_, 16) }
                    } else {
                        throw "Binary value must be hex string (e.g., '01 02 0A FF')"
                    }
                }
                "MultiString" { 
                    # Convert comma-separated string to string array
                    $Value -split ',' | ForEach-Object { $_.Trim() }
                }
                default { $Value }
            }
            
            # Set registry value
            Set-ItemProperty -Path $RegistryKey -Name $Name -Value $paramValue -Type $ValueType -ErrorAction Stop
            Write-Log "Successfully added registry value '$Name' to '$RegistryKey'" "SUCCESS"
            
            # Verify the value was set
            $verifyValue = Get-ItemProperty -Path $RegistryKey -Name $Name -ErrorAction SilentlyContinue
            if ($verifyValue -and $verifyValue.$Name -eq $paramValue) {
                Write-Log "Verified registry value was set correctly" "SUCCESS"
            } else {
                Write-Log "Warning: Could not verify registry value was set" "WARNING"
            }
        }
        
        "Remove" {
            Write-Log "Removing registry value: $Name from $RegistryKey" "INFO"
            
            # Check if the value exists
            if (Get-ItemProperty -Path $RegistryKey -Name $Name -ErrorAction SilentlyContinue) {
                Remove-ItemProperty -Path $RegistryKey -Name $Name -ErrorAction Stop
                Write-Log "Successfully removed registry value '$Name' from '$RegistryKey'" "SUCCESS"
                
                # Verify removal
                if (-not (Get-ItemProperty -Path $RegistryKey -Name $Name -ErrorAction SilentlyContinue)) {
                    Write-Log "Verified registry value was removed" "SUCCESS"
                } else {
                    Write-Log "Warning: Could not verify registry value was removed" "WARNING"
                }
            } else {
                Write-Log "Registry value '$Name' not found in '$RegistryKey'" "WARNING"
            }
        }
    }
    
    Write-Log "Registry operation completed successfully" "SUCCESS"
}
catch {
    Write-Log "Error: $_" "ERROR"
    exit 1
}

# Display usage examples
Write-Host "`n=== Usage Examples ===" -ForegroundColor Cyan
Write-Host "1. Add a string value:" -ForegroundColor Gray
Write-Host "   .\Manage-Registry.ps1 -RegistryKey `"HKLM:\SOFTWARE\MyApp`" -Name `"SettingName`" -Value `"SettingValue`" -Action Add"
Write-Host "2. Add a DWORD value:" -ForegroundColor Gray
Write-Host "   .\Manage-Registry.ps1 -RegistryKey `"HKLM:\SOFTWARE\MyApp`" -Name `"EnableFeature`" -Value `"1`" -Action Add -ValueType DWord"
Write-Host "3. Remove a value:" -ForegroundColor Gray
Write-Host "   .\Manage-Registry.ps1 -RegistryKey `"HKCU:\Software\MyApp`" -Name `"SettingName`" -Action Remove"
Write-Host "4. Add value with auto-create path:" -ForegroundColor Gray
Write-Host "   .\Manage-Registry.ps1 -RegistryKey `"HKCU:\Software\NewApp`" -Name `"Config`" -Value `"Data`" -Action Add -Force"
