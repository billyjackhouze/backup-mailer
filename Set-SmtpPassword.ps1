<#
.SYNOPSIS
    Saves the SMTP password encrypted to disk (Windows DPAPI) so it never
    sits in config.json in plain text.

.NOTES
    IMPORTANT: The file can only be decrypted by the SAME Windows account
    on the SAME machine that created it. So run this script logged in as
    (or via "Run as") the account your scheduled task runs under.

    If your task runs as SYSTEM, either switch the task to a service account
    (recommended - use -RunAsUser on the installer), or run this under SYSTEM
    with psexec: psexec -s -i powershell.exe

.EXAMPLE
    .\Set-SmtpPassword.ps1 -OutFile "C:\BackupMailer\smtp-password.xml"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$OutFile
)

$sec = Read-Host -Prompt "Enter the SMTP password" -AsSecureString
$dir = Split-Path $OutFile -Parent
if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
$sec | Export-Clixml -Path $OutFile
Write-Host "Password saved (encrypted) to $OutFile" -ForegroundColor Green
Write-Host "Point config.json ->  smtp.passwordFile  at this path."
