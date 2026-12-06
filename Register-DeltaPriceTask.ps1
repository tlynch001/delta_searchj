#Requires -Version 5.1
<#
.SYNOPSIS
  Creates a Windows scheduled task that checks Delta JAX-TUS fares three times a day.

.DESCRIPTION
  The task is named "Delta Arizona price check". It runs Get-DeltaArizonaFares.ps1
  at 7:30 AM, 12:30 PM, and 6:30 PM local time, while you are logged on.
  Each run appends to I:\OneDrive\Delta_Arizona_Price_Tracking.csv.

  Run this once from the folder that contains Get-DeltaArizonaFares.ps1.
  The PC must be awake and you must be signed in. I: must be connected.
#>
[CmdletBinding()]
param()

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$checker = Join-Path $here 'Get-DeltaArizonaFares.ps1'
if (-not (Test-Path -LiteralPath $checker)) {
    throw "Could not find $checker"
}

$powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
if (-not (Test-Path -LiteralPath $powershell)) {
    throw "Windows PowerShell was not found at $powershell"
}

$argument = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $checker
$action = New-ScheduledTaskAction -Execute $powershell -Argument $argument
$triggers = @(
    (New-ScheduledTaskTrigger -Daily -At '7:30 AM'),
    (New-ScheduledTaskTrigger -Daily -At '12:30 PM'),
    (New-ScheduledTaskTrigger -Daily -At '6:30 PM')
)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited

Register-ScheduledTask `
    -TaskName 'Delta Arizona price check' `
    -Action $action `
    -Trigger $triggers `
    -Settings $settings `
    -Principal $principal `
    -Force `
    -Description 'Appends Delta JAX-TUS fares under $600 with an Atlanta layover under 2 hours.' | Out-Null

Write-Host 'Scheduled "Delta Arizona price check" at 7:30 AM, 12:30 PM, and 6:30 PM.'
Write-Host "It runs: $checker"
Write-Host 'Remove it later with: Unregister-ScheduledTask -TaskName "Delta Arizona price check" -Confirm:$false'
