<#
.SYNOPSIS
    Registers (or updates) a Windows Scheduled Task that runs Backup-AndEmail.ps1
    on the day(s) of the week and time you choose. Run as Administrator.

.EXAMPLE
    .\Install-BackupTask.ps1 -JobName WeeklyBackups -DaysOfWeek Friday -Time "18:00"

.EXAMPLE
    .\Install-BackupTask.ps1 -DaysOfWeek Monday,Thursday -Time "07:30"

.EXAMPLE
    .\Install-BackupTask.ps1 -JobName WeeklyBackups -DaysOfWeek Friday -Time "18:00" -RunAsUser "DOMAIN\svc-backup"
#>

[CmdletBinding()]
param(
    [string]$JobName,

    [Parameter(Mandatory)]
    [ValidateSet('Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday')]
    [string[]]$DaysOfWeek,

    [Parameter(Mandatory)]
    [string]$Time,
    [string]$RunAsUser,
    [string]$TaskNameSuffix
)

$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path $PSScriptRoot 'Backup-AndEmail.ps1'
if (-not (Test-Path $scriptPath)) { throw "Backup-AndEmail.ps1 not found next to this installer." }

$taskName = 'BackupMailer'
if ($JobName)        { $taskName += "-$JobName" }
if ($TaskNameSuffix) { $taskName += "-$TaskNameSuffix" }

$argList = "-NoProfile -ExecutionPolicy Bypass -File `"$scriptPath`""
if ($JobName) { $argList += " -JobName `"$JobName`"" }

$action  = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $argList -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $DaysOfWeek -At $Time
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -DontStopOnIdleEnd -ExecutionTimeLimit (New-TimeSpan -Hours 2)

Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue

if ($RunAsUser) {
    $cred = Get-Credential -UserName $RunAsUser -Message "Password for the account the task will run as"
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings `
        -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Highest | Out-Null
}
else {
    $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal | Out-Null
}

Write-Host ""
Write-Host "Scheduled task '$taskName' installed:" -ForegroundColor Green
Write-Host "  Runs:    $($DaysOfWeek -join ', ') at $Time"
Write-Host "  Script:  $scriptPath"
if ($JobName) { Write-Host "  Job:     $JobName" } else { Write-Host "  Job:     (all jobs in config.json)" }
Write-Host ""
Write-Host "Test it now with:  Start-ScheduledTask -TaskName '$taskName'"
Write-Host "Change schedule:   just re-run this installer with new -DaysOfWeek / -Time"
