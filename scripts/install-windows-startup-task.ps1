#Requires -Version 5.1
<#
  Install or remove a Windows Scheduled Task for Odysseus.

  Default mode registers a SYSTEM startup task, so Odysseus starts at boot
  before any user logs in. Run this script from an elevated PowerShell.

  Usage:
    powershell -ExecutionPolicy Bypass -File .\scripts\install-windows-startup-task.ps1
    powershell -ExecutionPolicy Bypass -File .\scripts\install-windows-startup-task.ps1 -Port 7000 -BindHost 127.0.0.1
    powershell -ExecutionPolicy Bypass -File .\scripts\install-windows-startup-task.ps1 -CurrentUserAtLogon
    powershell -ExecutionPolicy Bypass -File .\scripts\install-windows-startup-task.ps1 -Uninstall
#>
param(
    [string]$TaskName = "Odysseus",
    [int]$Port = 7000,
    [string]$BindHost = "127.0.0.1",
    [switch]$CurrentUserAtLogon,
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$LaunchScript = Join-Path $RepoRoot "launch-windows.ps1"

function Test-IsAdmin {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

if (-not (Test-Path -LiteralPath $LaunchScript)) {
    throw "Cannot find launch script: $LaunchScript"
}

if ($Uninstall) {
    $existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($existing) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Host "Removed scheduled task '$TaskName'."
    } else {
        Write-Host "Scheduled task '$TaskName' is not installed."
    }
    exit 0
}

if (-not $CurrentUserAtLogon -and -not (Test-IsAdmin)) {
    throw "Installing the SYSTEM boot task requires an elevated PowerShell. Re-run as Administrator, or use -CurrentUserAtLogon."
}

$psExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$taskArgs = @(
    "-NoProfile",
    "-ExecutionPolicy", "Bypass",
    "-File", "`"$LaunchScript`"",
    "-Port", $Port,
    "-BindHost", $BindHost
) -join " "

$action = New-ScheduledTaskAction -Execute $psExe -Argument $taskArgs -WorkingDirectory $RepoRoot

if ($CurrentUserAtLogon) {
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
    $principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel LeastPrivilege
} else {
    $trigger = New-ScheduledTaskTrigger -AtStartup
    $principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
}

$settingsParams = @{
    AllowStartIfOnBatteries = $true
    ExecutionTimeLimit = (New-TimeSpan -Seconds 0)
    MultipleInstances = "IgnoreNew"
    RestartCount = 3
    RestartInterval = (New-TimeSpan -Minutes 1)
    StartWhenAvailable = $true
}

$settings = New-ScheduledTaskSettingsSet @settingsParams

# Older Windows PowerShell / ScheduledTasks modules do not expose
# -DisallowStartIfOnBatteries. Set the CIM property only when it exists.
if ($settings.PSObject.Properties.Name -contains "DisallowStartIfOnBatteries") {
    $settings.DisallowStartIfOnBatteries = $false
}

$task = New-ScheduledTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
    -Description "Starts Odysseus from $LaunchScript"

Register-ScheduledTask -TaskName $TaskName -InputObject $task -Force | Out-Null

Write-Host "Installed scheduled task '$TaskName'."
if ($CurrentUserAtLogon) {
    Write-Host "Mode: current user at logon."
} else {
    Write-Host "Mode: SYSTEM at boot, before user logon."
}
Write-Host ("URL: http://{0}:{1}" -f $BindHost, $Port)
Write-Host "Start now with: Start-ScheduledTask -TaskName $TaskName"
