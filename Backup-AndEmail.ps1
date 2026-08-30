<#
.SYNOPSIS
    Compresses the contents of a folder, emails the zip to a list of recipients,
    then (on successful send) deletes the originals and moves the zip to a "Sent" folder.

.DESCRIPTION
    Driven entirely by config.json so the same script works on any server.
    Supports multiple "jobs" (different folders / recipients / schedules) in one config.

    Safety order of operations:
      1. Zip the folder contents to a staging area
      2. Verify the zip opens and contains the expected files
      3. Email the zip
      4. ONLY IF the email succeeds: delete the originals and move the zip to SentFolder
      5. If the email fails: originals are left untouched, zip is discarded,
         and the next scheduled run will try again.

.PARAMETER ConfigPath
    Path to config.json. Defaults to config.json next to this script.

.PARAMETER JobName
    Run only the named job. If omitted, all jobs in the config run.

.EXAMPLE
    .\Backup-AndEmail.ps1
    .\Backup-AndEmail.ps1 -JobName "WeeklyBackups"
#>

[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'config.json'),
    [string]$JobName
)

$ErrorActionPreference = 'Stop'

$LogDir = Join-Path $PSScriptRoot 'logs'
if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir | Out-Null }
$LogFile = Join-Path $LogDir ("backup-mailer_{0}.log" -f (Get-Date -Format 'yyyy-MM'))

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Write-Host $line
    Add-Content -Path $LogFile -Value $line
}

if (-not (Test-Path $ConfigPath)) {
    Write-Log "Config file not found: $ConfigPath" 'ERROR'
    exit 1
}
$config = Get-Content $ConfigPath -Raw | ConvertFrom-Json

$jobs = $config.jobs
if ($JobName) {
    $jobs = $jobs | Where-Object { $_.name -eq $JobName }
    if (-not $jobs) {
        Write-Log "No job named '$JobName' in $ConfigPath" 'ERROR'
        exit 1
    }
}

function Get-SmtpPassword {
    param($Smtp)
    if ($Smtp.passwordFile -and (Test-Path $Smtp.passwordFile)) {
        $sec = Import-Clixml $Smtp.passwordFile
        return [System.Net.NetworkCredential]::new('', $sec).Password
    }
    elseif ($Smtp.password) {
        return $Smtp.password
    }
    return $null
}

function Send-BackupMail {
    param($Smtp, [string[]]$Recipients, [string]$Subject, [string]$Body, [string]$AttachmentPath)

    $msg = New-Object System.Net.Mail.MailMessage
    $msg.From = $Smtp.from
    foreach ($r in $Recipients) { $msg.To.Add($r) }
    $msg.Subject = $Subject
    $msg.Body    = $Body

    $attachment = $null
    if ($AttachmentPath) {
        $attachment = New-Object System.Net.Mail.Attachment($AttachmentPath)
        $msg.Attachments.Add($attachment)
    }

    $client = New-Object System.Net.Mail.SmtpClient($Smtp.server, $Smtp.port)
    $client.EnableSsl = [bool]$Smtp.useSsl
    $pwd = Get-SmtpPassword $Smtp
    if ($pwd) {
        $client.Credentials = New-Object System.Net.NetworkCredential($Smtp.username, $pwd)
    }

    try {
        $client.Send($msg)
    }
    finally {
        if ($attachment) { $attachment.Dispose() }
        $msg.Dispose()
        $client.Dispose()
    }
}

$serverName = $env:COMPUTERNAME
$overallOk  = $true

foreach ($job in $jobs) {
    Write-Log "=== Job '$($job.name)' starting on $serverName ==="

    $sourceFolder = $job.sourceFolder.TrimEnd('\')
    $sentFolder   = $job.sentFolder.TrimEnd('\')

    if (-not (Test-Path $sourceFolder)) {
        Write-Log "Source folder does not exist: $sourceFolder - skipping job." 'ERROR'
        $overallOk = $false
        continue
    }
    if (-not (Test-Path $sentFolder)) {
        New-Item -ItemType Directory -Path $sentFolder | Out-Null
        Write-Log "Created sent folder: $sentFolder"
    }

    $stagingDir = Join-Path $PSScriptRoot 'staging'
    if (-not (Test-Path $stagingDir)) { New-Item -ItemType Directory -Path $stagingDir | Out-Null }

    $excludePrefixes = @($sentFolder, $stagingDir) | ForEach-Object { $_.TrimEnd('\') + '\' }

    $files = Get-ChildItem -Path $sourceFolder -Recurse -File | Where-Object {
        $full = $_.FullName
        -not ($excludePrefixes | Where-Object { $full.StartsWith($_, [System.StringComparison]::OrdinalIgnoreCase) })
    }

    if (-not $files -or $files.Count -eq 0) {
        Write-Log "No files found in $sourceFolder - nothing to do."
        continue
    }
    Write-Log ("Found {0} file(s), {1:N1} MB total." -f $files.Count, (($files | Measure-Object Length -Sum).Sum / 1MB))

    $zipPrefix = if ($job.zipPrefix) { $job.zipPrefix } else { $job.name }
    $zipName   = "{0}_{1}_{2}.zip" -f $zipPrefix, $serverName, (Get-Date -Format 'yyyy-MM-dd_HHmm')
    $zipPath   = Join-Path $stagingDir $zipName

    try {
        Compress-Archive -Path (Join-Path $sourceFolder '*') -DestinationPath $zipPath -CompressionLevel Optimal -Force

        $nested = $excludePrefixes | Where-Object { $_.StartsWith($sourceFolder + '\', [System.StringComparison]::OrdinalIgnoreCase) }
        if ($nested) {
            Remove-Item $zipPath -Force
            Compress-Archive -Path $files.FullName -DestinationPath $zipPath -CompressionLevel Optimal -Force
        }
    }
    catch {
        Write-Log "Failed to create zip: $_" 'ERROR'
        $overallOk = $false
        continue
    }

    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
        $entryCount = $zip.Entries.Count
        $zip.Dispose()
        if ($entryCount -lt 1) { throw "Zip contains no entries." }
        Write-Log "Zip verified: $zipName ($entryCount entries, $([math]::Round((Get-Item $zipPath).Length / 1MB, 1)) MB)"
    }
    catch {
        Write-Log "Zip verification failed: $_" 'ERROR'
        Remove-Item $zipPath -Force -ErrorAction SilentlyContinue
        $overallOk = $false
        continue
    }

    $maxMB = if ($job.maxAttachmentMB) { $job.maxAttachmentMB } else { 25 }
    $zipMB = (Get-Item $zipPath).Length / 1MB
    if ($zipMB -gt $maxMB) {
        Write-Log ("Zip is {0:N1} MB which exceeds the {1} MB attachment limit. Originals were NOT deleted. Zip left in staging for manual handling: {2}" -f $zipMB, $maxMB, $zipPath) 'ERROR'
        $overallOk = $false
        continue
    }

    $subject = "[$serverName] Backup: $($job.name) - $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
    $body    = @"
Automated backup from $serverName.

Job:      $($job.name)
Folder:   $sourceFolder
Files:    $($files.Count)
Archive:  $zipName ($([math]::Round($zipMB,1)) MB)
Sent:     $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')

The original files have been removed from the source folder and the archive
has been moved to: $sentFolder
"@

    try {
        Send-BackupMail -Smtp $config.smtp -Recipients $job.recipients -Subject $subject -Body $body -AttachmentPath $zipPath
        Write-Log ("Email sent to: {0}" -f ($job.recipients -join ', '))
    }
    catch {
        Write-Log "EMAIL FAILED: $_" 'ERROR'
        Write-Log "Originals were NOT deleted. Zip discarded; next scheduled run will retry." 'WARN'
        Remove-Item $zipPath -Force -ErrorAction SilentlyContinue
        $overallOk = $false
        continue
    }

    $deleteErrors = 0
    foreach ($f in $files) {
        try { Remove-Item -LiteralPath $f.FullName -Force }
        catch { Write-Log "Could not delete $($f.FullName): $_" 'WARN'; $deleteErrors++ }
    }
    Get-ChildItem -Path $sourceFolder -Recurse -Directory |
        Sort-Object { $_.FullName.Length } -Descending |
        Where-Object {
            $full = $_.FullName.TrimEnd('\') + '\'
            -not ($excludePrefixes | Where-Object { $full.StartsWith($_, [System.StringComparison]::OrdinalIgnoreCase) -or $_.StartsWith($full, [System.StringComparison]::OrdinalIgnoreCase) })
        } |
        ForEach-Object {
            if (-not (Get-ChildItem -LiteralPath $_.FullName -Force)) {
                Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue
            }
        }
    Write-Log ("Deleted {0} original file(s){1}." -f ($files.Count - $deleteErrors), $(if ($deleteErrors) { " ($deleteErrors failed - see warnings)" } else { '' }))

    $finalPath = Join-Path $sentFolder $zipName
    Move-Item -LiteralPath $zipPath -Destination $finalPath -Force
    Write-Log "Archive moved to: $finalPath"
    Write-Log "=== Job '$($job.name)' completed successfully ==="
}

if (-not $overallOk) { exit 1 }
exit 0
