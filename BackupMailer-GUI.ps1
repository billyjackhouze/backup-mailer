<#
.SYNOPSIS
    Desktop GUI for Backup Mailer. Edit config.json, set the schedule
    (day of week + time), store the SMTP password, run a job now, view logs.

.NOTES
    Run from the repo folder:  .\BackupMailer-GUI.ps1
    Installing/updating the schedule requires running PowerShell as Administrator.
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$ErrorActionPreference = 'Stop'
$ConfigPath  = Join-Path $PSScriptRoot 'config.json'
$SamplePath  = Join-Path $PSScriptRoot 'config.sample.json'
$WorkerPath  = Join-Path $PSScriptRoot 'Backup-AndEmail.ps1'
$LogDir      = Join-Path $PSScriptRoot 'logs'

$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
           ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

# ------------------------------------------------------------- config I/O ---
function Load-Config {
    if (Test-Path $ConfigPath)      { $raw = Get-Content $ConfigPath -Raw }
    elseif (Test-Path $SamplePath)  { $raw = Get-Content $SamplePath -Raw }
    else { $raw = '{"smtp":{"server":"","port":587,"useSsl":true,"from":"","username":"","passwordFile":"","password":null},"jobs":[]}' }
    $cfg = $raw | ConvertFrom-Json
    if (-not $cfg.jobs) { $cfg | Add-Member -NotePropertyName jobs -NotePropertyValue @() -Force }
    return $cfg
}

function Save-Config($cfg) {
    $cfg.jobs = @($cfg.jobs)   # keep it an array even with one job
    $cfg | ConvertTo-Json -Depth 6 | Set-Content -Path $ConfigPath -Encoding UTF8
}

$script:Config     = Load-Config
$script:CurrentJob = $null

# ------------------------------------------------------------- form ---------
$form               = New-Object System.Windows.Forms.Form
$form.Text          = "Backup Mailer - $env:COMPUTERNAME"
$form.Size          = New-Object System.Drawing.Size(760, 720)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedSingle'
$form.MaximizeBox   = $false

$tabs      = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$form.Controls.Add($tabs)

function New-Label($text, $x, $y, $w = 110) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, 20); $l
}
function New-TextBox($x, $y, $w) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($x, $y)
    $t.Size = New-Object System.Drawing.Size($w, 22); $t
}

# ============================================================ TAB 1: JOBS ===
$tabJobs = New-Object System.Windows.Forms.TabPage
$tabJobs.Text = 'Jobs && Folders'
$tabs.TabPages.Add($tabJobs)

$lstJobs = New-Object System.Windows.Forms.ListBox
$lstJobs.Location = New-Object System.Drawing.Point(15, 15)
$lstJobs.Size     = New-Object System.Drawing.Size(180, 220)
$tabJobs.Controls.Add($lstJobs)

$btnAddJob = New-Object System.Windows.Forms.Button
$btnAddJob.Text = 'Add Job'
$btnAddJob.Location = New-Object System.Drawing.Point(15, 245)
$btnAddJob.Size = New-Object System.Drawing.Size(85, 28)
$tabJobs.Controls.Add($btnAddJob)

$btnDelJob = New-Object System.Windows.Forms.Button
$btnDelJob.Text = 'Delete Job'
$btnDelJob.Location = New-Object System.Drawing.Point(110, 245)
$btnDelJob.Size = New-Object System.Drawing.Size(85, 28)
$tabJobs.Controls.Add($btnDelJob)

# --- job detail fields
$x = 215
$tabJobs.Controls.Add((New-Label 'Job name:' $x 18))
$txtName = New-TextBox ($x+120) 15 250; $tabJobs.Controls.Add($txtName)

$tabJobs.Controls.Add((New-Label 'Source folder:' $x 48 120))
$txtSource = New-TextBox ($x+120) 45 320; $tabJobs.Controls.Add($txtSource)
$btnBrowseSrc = New-Object System.Windows.Forms.Button
$btnBrowseSrc.Text = '...'; $btnBrowseSrc.Location = New-Object System.Drawing.Point(($x+445), 44)
$btnBrowseSrc.Size = New-Object System.Drawing.Size(30, 24); $tabJobs.Controls.Add($btnBrowseSrc)

$tabJobs.Controls.Add((New-Label 'Sent folder:' $x 78 120))
$txtSent = New-TextBox ($x+120) 75 320; $tabJobs.Controls.Add($txtSent)
$btnBrowseSent = New-Object System.Windows.Forms.Button
$btnBrowseSent.Text = '...'; $btnBrowseSent.Location = New-Object System.Drawing.Point(($x+445), 74)
$btnBrowseSent.Size = New-Object System.Drawing.Size(30, 24); $tabJobs.Controls.Add($btnBrowseSent)

$tabJobs.Controls.Add((New-Label 'Zip prefix:' $x 108))
$txtPrefix = New-TextBox ($x+120) 105 150; $tabJobs.Controls.Add($txtPrefix)

$tabJobs.Controls.Add((New-Label 'Max size (MB):' $x 138))
$numMaxMB = New-Object System.Windows.Forms.NumericUpDown
$numMaxMB.Location = New-Object System.Drawing.Point(($x+120), 135)
$numMaxMB.Size = New-Object System.Drawing.Size(70, 22)
$numMaxMB.Minimum = 1; $numMaxMB.Maximum = 500; $numMaxMB.Value = 25
$tabJobs.Controls.Add($numMaxMB)

$tabJobs.Controls.Add((New-Label 'Email to (one address per line):' $x 168 250))
$txtRecipients = New-Object System.Windows.Forms.TextBox
$txtRecipients.Multiline = $true; $txtRecipients.ScrollBars = 'Vertical'
$txtRecipients.Location = New-Object System.Drawing.Point($x, 190)
$txtRecipients.Size = New-Object System.Drawing.Size(475, 110)
$tabJobs.Controls.Add($txtRecipients)

$btnSaveJob = New-Object System.Windows.Forms.Button
$btnSaveJob.Text = 'Save Job'
$btnSaveJob.Location = New-Object System.Drawing.Point($x, 315)
$btnSaveJob.Size = New-Object System.Drawing.Size(120, 32)
$tabJobs.Controls.Add($btnSaveJob)

# --- run now + output
$btnRunNow = New-Object System.Windows.Forms.Button
$btnRunNow.Text = 'Run Selected Job NOW'
$btnRunNow.Location = New-Object System.Drawing.Point(15, 315)
$btnRunNow.Size = New-Object System.Drawing.Size(180, 32)
$tabJobs.Controls.Add($btnRunNow)

$txtOutput = New-Object System.Windows.Forms.TextBox
$txtOutput.Multiline = $true; $txtOutput.ScrollBars = 'Vertical'; $txtOutput.ReadOnly = $true
$txtOutput.Font = New-Object System.Drawing.Font('Consolas', 8.5)
$txtOutput.Location = New-Object System.Drawing.Point(15, 360)
$txtOutput.Size = New-Object System.Drawing.Size(700, 270)
$tabJobs.Controls.Add($txtOutput)

# ============================================================ TAB 2: SMTP ===
$tabSmtp = New-Object System.Windows.Forms.TabPage
$tabSmtp.Text = 'Email (SMTP)'
$tabs.TabPages.Add($tabSmtp)

$tabSmtp.Controls.Add((New-Label 'SMTP server:' 20 23))
$txtSmtpServer = New-TextBox 150 20 250; $tabSmtp.Controls.Add($txtSmtpServer)

$tabSmtp.Controls.Add((New-Label 'Port:' 20 53))
$numPort = New-Object System.Windows.Forms.NumericUpDown
$numPort.Location = New-Object System.Drawing.Point(150, 50)
$numPort.Size = New-Object System.Drawing.Size(70, 22)
$numPort.Minimum = 1; $numPort.Maximum = 65535; $numPort.Value = 587
$tabSmtp.Controls.Add($numPort)

$chkSsl = New-Object System.Windows.Forms.CheckBox
$chkSsl.Text = 'Use SSL/TLS'; $chkSsl.Checked = $true
$chkSsl.Location = New-Object System.Drawing.Point(240, 50)
$chkSsl.Size = New-Object System.Drawing.Size(120, 22)
$tabSmtp.Controls.Add($chkSsl)

$tabSmtp.Controls.Add((New-Label 'From address:' 20 83))
$txtFrom = New-TextBox 150 80 250; $tabSmtp.Controls.Add($txtFrom)

$tabSmtp.Controls.Add((New-Label 'Username:' 20 113))
$txtUser = New-TextBox 150 110 250; $tabSmtp.Controls.Add($txtUser)

$tabSmtp.Controls.Add((New-Label 'Password file:' 20 143))
$txtPwdFile = New-TextBox 150 140 250; $tabSmtp.Controls.Add($txtPwdFile)

$btnSetPwd = New-Object System.Windows.Forms.Button
$btnSetPwd.Text = 'Set Password...'
$btnSetPwd.Location = New-Object System.Drawing.Point(410, 138)
$btnSetPwd.Size = New-Object System.Drawing.Size(110, 26)
$tabSmtp.Controls.Add($btnSetPwd)

$lblPwdNote = New-Object System.Windows.Forms.Label
$lblPwdNote.Text = "The password is stored encrypted (Windows DPAPI). It can only be read by the`nsame Windows account on this machine - run this GUI as the account the`nscheduled task runs under when setting it."
$lblPwdNote.Location = New-Object System.Drawing.Point(150, 175)
$lblPwdNote.Size = New-Object System.Drawing.Size(520, 50)
$tabSmtp.Controls.Add($lblPwdNote)

$btnSaveSmtp = New-Object System.Windows.Forms.Button
$btnSaveSmtp.Text = 'Save Email Settings'
$btnSaveSmtp.Location = New-Object System.Drawing.Point(150, 235)
$btnSaveSmtp.Size = New-Object System.Drawing.Size(150, 32)
$tabSmtp.Controls.Add($btnSaveSmtp)

# ======================================================== TAB 3: SCHEDULE ===
$tabSched = New-Object System.Windows.Forms.TabPage
$tabSched.Text = 'Schedule'
$tabs.TabPages.Add($tabSched)

$tabSched.Controls.Add((New-Label 'Job to schedule:' 20 23 120))
$cboSchedJob = New-Object System.Windows.Forms.ComboBox
$cboSchedJob.DropDownStyle = 'DropDownList'
$cboSchedJob.Location = New-Object System.Drawing.Point(150, 20)
$cboSchedJob.Size = New-Object System.Drawing.Size(220, 22)
$tabSched.Controls.Add($cboSchedJob)

$grpDays = New-Object System.Windows.Forms.GroupBox
$grpDays.Text = 'Day(s) of week'
$grpDays.Location = New-Object System.Drawing.Point(20, 60)
$grpDays.Size = New-Object System.Drawing.Size(700, 60)
$tabSched.Controls.Add($grpDays)

$dayNames = 'Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'
$chkDays = @{}
$dx = 15
foreach ($d in $dayNames) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $d.Substring(0,3)
    $c.Location = New-Object System.Drawing.Point($dx, 25)
    $c.Size = New-Object System.Drawing.Size(60, 22)
    $grpDays.Controls.Add($c)
    $chkDays[$d] = $c
    $dx += 68
}

$tabSched.Controls.Add((New-Label 'Time of day:' 20 138))
$dtpTime = New-Object System.Windows.Forms.DateTimePicker
$dtpTime.Format = 'Custom'; $dtpTime.CustomFormat = 'hh:mm tt'; $dtpTime.ShowUpDown = $true
$dtpTime.Location = New-Object System.Drawing.Point(150, 135)
$dtpTime.Size = New-Object System.Drawing.Size(110, 22)
$dtpTime.Value = (Get-Date -Hour 18 -Minute 0 -Second 0)
$tabSched.Controls.Add($dtpTime)

$tabSched.Controls.Add((New-Label 'Run task as:' 20 168))
$txtRunAs = New-TextBox 150 165 220; $tabSched.Controls.Add($txtRunAs)
$lblRunAs = New-Label '(optional, e.g. DOMAIN\svc-backup - leave blank for SYSTEM)' 380 168 330
$tabSched.Controls.Add($lblRunAs)

$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Text = 'Install / Update Schedule'
$btnInstall.Location = New-Object System.Drawing.Point(150, 205)
$btnInstall.Size = New-Object System.Drawing.Size(180, 34)
$tabSched.Controls.Add($btnInstall)

$lblTaskStatus = New-Object System.Windows.Forms.Label
$lblTaskStatus.Location = New-Object System.Drawing.Point(20, 255)
$lblTaskStatus.Size = New-Object System.Drawing.Size(700, 80)
$tabSched.Controls.Add($lblTaskStatus)

if (-not $IsAdmin) {
    $lblAdmin = New-Object System.Windows.Forms.Label
    $lblAdmin.Text = 'NOTE: Not running as Administrator - installing a schedule will fail. Close and re-open PowerShell "Run as administrator" to change schedules.'
    $lblAdmin.ForeColor = 'DarkRed'
    $lblAdmin.Location = New-Object System.Drawing.Point(20, 345)
    $lblAdmin.Size = New-Object System.Drawing.Size(700, 40)
    $tabSched.Controls.Add($lblAdmin)
}

# ============================================================ TAB 4: LOGS ===
$tabLogs = New-Object System.Windows.Forms.TabPage
$tabLogs.Text = 'Logs'
$tabs.TabPages.Add($tabLogs)

$btnRefreshLog = New-Object System.Windows.Forms.Button
$btnRefreshLog.Text = 'Refresh'
$btnRefreshLog.Location = New-Object System.Drawing.Point(15, 12)
$btnRefreshLog.Size = New-Object System.Drawing.Size(90, 28)
$tabLogs.Controls.Add($btnRefreshLog)

$btnOpenLogDir = New-Object System.Windows.Forms.Button
$btnOpenLogDir.Text = 'Open Log Folder'
$btnOpenLogDir.Location = New-Object System.Drawing.Point(115, 12)
$btnOpenLogDir.Size = New-Object System.Drawing.Size(120, 28)
$tabLogs.Controls.Add($btnOpenLogDir)

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true; $txtLog.ScrollBars = 'Vertical'; $txtLog.ReadOnly = $true
$txtLog.Font = New-Object System.Drawing.Font('Consolas', 8.5)
$txtLog.Location = New-Object System.Drawing.Point(15, 50)
$txtLog.Size = New-Object System.Drawing.Size(700, 580)
$tabLogs.Controls.Add($txtLog)

# ------------------------------------------------------------- behaviors ----
function Refresh-JobList {
    $lstJobs.Items.Clear(); $cboSchedJob.Items.Clear()
    $cboSchedJob.Items.Add('(all jobs)') | Out-Null
    foreach ($j in @($script:Config.jobs)) {
        $lstJobs.Items.Add($j.name)   | Out-Null
        $cboSchedJob.Items.Add($j.name) | Out-Null
    }
    if ($cboSchedJob.Items.Count -gt 0) { $cboSchedJob.SelectedIndex = 0 }
}

function Show-Job($job) {
    $script:CurrentJob   = $job
    $txtName.Text        = $job.name
    $txtSource.Text      = $job.sourceFolder
    $txtSent.Text        = $job.sentFolder
    $txtPrefix.Text      = if ($job.zipPrefix) { $job.zipPrefix } else { $job.name }
    $numMaxMB.Value      = if ($job.maxAttachmentMB) { [math]::Min([math]::Max($job.maxAttachmentMB,1),500) } else { 25 }
    $txtRecipients.Text  = (@($job.recipients) -join "`r`n")
}

function Show-Smtp {
    $s = $script:Config.smtp
    $txtSmtpServer.Text = $s.server
    $numPort.Value      = if ($s.port) { $s.port } else { 587 }
    $chkSsl.Checked     = [bool]$s.useSsl
    $txtFrom.Text       = $s.from
    $txtUser.Text       = $s.username
    $txtPwdFile.Text    = $s.passwordFile
}

function Refresh-TaskStatus {
    $sel = $cboSchedJob.SelectedItem
    $taskName = 'BackupMailer'
    if ($sel -and $sel -ne '(all jobs)') { $taskName += "-$sel" }
    $t = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($t) {
        $info = Get-ScheduledTaskInfo -TaskName $taskName -ErrorAction SilentlyContinue
        $trig = ($t.Triggers | ForEach-Object {
            $days = $_.DaysOfWeek
            "$days at $([datetime]$_.StartBoundary | Get-Date -Format 'h:mm tt')"
        }) -join '; '
        $lblTaskStatus.Text = "Existing task '$taskName':`n  Schedule: $trig`n  Last run: $($info.LastRunTime)  (result $($info.LastTaskResult))`n  Next run: $($info.NextRunTime)"
    } else {
        $lblTaskStatus.Text = "No scheduled task named '$taskName' exists yet."
    }
}

function Refresh-Log {
    $latest = Get-ChildItem $LogDir -Filter 'backup-mailer_*.log' -ErrorAction SilentlyContinue |
              Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($latest) {
        $txtLog.Text = (Get-Content $latest.FullName -Tail 300) -join "`r`n"
        $txtLog.SelectionStart = $txtLog.Text.Length; $txtLog.ScrollToCaret()
    } else { $txtLog.Text = '(no log files yet)' }
}

function Pick-Folder($startPath) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($startPath -and (Test-Path $startPath)) { $dlg.SelectedPath = $startPath }
    if ($dlg.ShowDialog() -eq 'OK') { return $dlg.SelectedPath }
    return $null
}

# --- events
$lstJobs.Add_SelectedIndexChanged({
    if ($lstJobs.SelectedItem) {
        $job = @($script:Config.jobs) | Where-Object { $_.name -eq $lstJobs.SelectedItem }
        if ($job) { Show-Job $job }
    }
})

$btnBrowseSrc.Add_Click({  $p = Pick-Folder $txtSource.Text; if ($p) { $txtSource.Text = $p } })
$btnBrowseSent.Add_Click({ $p = Pick-Folder $txtSent.Text;   if ($p) { $txtSent.Text   = $p } })

$btnAddJob.Add_Click({
    $n = 1; while (@($script:Config.jobs).name -contains "NewJob$n") { $n++ }
    $job = [pscustomobject]@{
        name = "NewJob$n"; sourceFolder = 'C:\WeeklyBackUps'; sentFolder = 'C:\WeeklyBackUpsSent'
        recipients = @(); zipPrefix = "NewJob$n"; maxAttachmentMB = 25
    }
    $script:Config.jobs = @($script:Config.jobs) + $job
    Save-Config $script:Config
    Refresh-JobList
    $lstJobs.SelectedItem = $job.name
})

$btnDelJob.Add_Click({
    if (-not $lstJobs.SelectedItem) { return }
    $name = $lstJobs.SelectedItem
    if ([System.Windows.Forms.MessageBox]::Show("Delete job '$name'? (Files and schedules are not touched - just the config entry.)", 'Confirm', 'YesNo', 'Warning') -eq 'Yes') {
        $script:Config.jobs = @($script:Config.jobs | Where-Object { $_.name -ne $name })
        Save-Config $script:Config
        Refresh-JobList
        $script:CurrentJob = $null
    }
})

$btnSaveJob.Add_Click({
    if (-not $script:CurrentJob) {
        [System.Windows.Forms.MessageBox]::Show('Select or add a job first.', 'Backup Mailer') | Out-Null; return
    }
    $recips = @($txtRecipients.Lines | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($recips.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Add at least one recipient email address.', 'Backup Mailer') | Out-Null; return
    }
    $script:CurrentJob.name            = $txtName.Text.Trim()
    $script:CurrentJob.sourceFolder    = $txtSource.Text.Trim()
    $script:CurrentJob.sentFolder      = $txtSent.Text.Trim()
    $script:CurrentJob.zipPrefix       = $txtPrefix.Text.Trim()
    $script:CurrentJob.maxAttachmentMB = [int]$numMaxMB.Value
    $script:CurrentJob.recipients      = $recips
    Save-Config $script:Config
    Refresh-JobList
    $lstJobs.SelectedItem = $script:CurrentJob.name
    [System.Windows.Forms.MessageBox]::Show('Job saved to config.json.', 'Backup Mailer') | Out-Null
})

$btnSaveSmtp.Add_Click({
    $script:Config.smtp.server       = $txtSmtpServer.Text.Trim()
    $script:Config.smtp.port         = [int]$numPort.Value
    $script:Config.smtp.useSsl       = $chkSsl.Checked
    $script:Config.smtp.from         = $txtFrom.Text.Trim()
    $script:Config.smtp.username     = $txtUser.Text.Trim()
    $script:Config.smtp.passwordFile = $txtPwdFile.Text.Trim()
    Save-Config $script:Config
    [System.Windows.Forms.MessageBox]::Show('Email settings saved.', 'Backup Mailer') | Out-Null
})

$btnSetPwd.Add_Click({
    if (-not $txtPwdFile.Text.Trim()) {
        $txtPwdFile.Text = Join-Path $PSScriptRoot 'smtp-password.xml'
    }
    # tiny inline password prompt
    $pf = New-Object System.Windows.Forms.Form
    $pf.Text = 'SMTP Password'; $pf.Size = New-Object System.Drawing.Size(360, 140)
    $pf.StartPosition = 'CenterParent'; $pf.FormBorderStyle = 'FixedDialog'
    $pt = New-Object System.Windows.Forms.TextBox
    $pt.UseSystemPasswordChar = $true
    $pt.Location = New-Object System.Drawing.Point(15, 20); $pt.Size = New-Object System.Drawing.Size(310, 22)
    $pf.Controls.Add($pt)
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'Save'; $ok.DialogResult = 'OK'
    $ok.Location = New-Object System.Drawing.Point(240, 55)
    $pf.Controls.Add($ok); $pf.AcceptButton = $ok
    if ($pf.ShowDialog($form) -eq 'OK' -and $pt.Text) {
        $sec = ConvertTo-SecureString $pt.Text -AsPlainText -Force
        $dir = Split-Path $txtPwdFile.Text -Parent
        if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
        $sec | Export-Clixml -Path $txtPwdFile.Text
        [System.Windows.Forms.MessageBox]::Show("Password saved (encrypted) to:`n$($txtPwdFile.Text)`n`nRemember to click 'Save Email Settings'.", 'Backup Mailer') | Out-Null
    }
})

$btnRunNow.Add_Click({
    if (-not $lstJobs.SelectedItem) {
        [System.Windows.Forms.MessageBox]::Show('Select a job first.', 'Backup Mailer') | Out-Null; return
    }
    $name = $lstJobs.SelectedItem
    $msg = "Run job '$name' right now?`n`nThis will zip the source folder, email it, DELETE the originals and move the zip to the Sent folder (if the email succeeds)."
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Confirm run', 'YesNo', 'Question') -ne 'Yes') { return }
    $txtOutput.Text = "Running job '$name'...`r`n"
    $form.Cursor = 'WaitCursor'; $btnRunNow.Enabled = $false
    [System.Windows.Forms.Application]::DoEvents()
    try {
        $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $WorkerPath -JobName $name 2>&1
        $txtOutput.Text = ($out | Out-String)
    } catch {
        $txtOutput.Text += "ERROR: $_"
    } finally {
        $form.Cursor = 'Default'; $btnRunNow.Enabled = $true
    }
})

$btnInstall.Add_Click({
    if (-not $IsAdmin) {
        [System.Windows.Forms.MessageBox]::Show('Installing a schedule requires Administrator. Re-open PowerShell as Administrator and launch the GUI again.', 'Backup Mailer', 'OK', 'Warning') | Out-Null
        return
    }
    $days = @($dayNames | Where-Object { $chkDays[$_].Checked })
    if ($days.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Pick at least one day of the week.', 'Backup Mailer') | Out-Null; return
    }
    $sel  = $cboSchedJob.SelectedItem
    $time = $dtpTime.Value.ToString('HH:mm')

    $taskName = 'BackupMailer'
    $argList  = "-NoProfile -ExecutionPolicy Bypass -File `"$WorkerPath`""
    if ($sel -and $sel -ne '(all jobs)') {
        $taskName += "-$sel"
        $argList  += " -JobName `"$sel`""
    }

    try {
        $action   = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $argList -WorkingDirectory $PSScriptRoot
        $trigger  = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $days -At $time
        $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -DontStopOnIdleEnd -ExecutionTimeLimit (New-TimeSpan -Hours 2)
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue

        if ($txtRunAs.Text.Trim()) {
            $cred = Get-Credential -UserName $txtRunAs.Text.Trim() -Message 'Password for the account the task will run as'
            if (-not $cred) { return }
            Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings `
                -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Highest | Out-Null
        } else {
            $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
            Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal | Out-Null
        }
        Refresh-TaskStatus
        [System.Windows.Forms.MessageBox]::Show("Task '$taskName' scheduled: $($days -join ', ') at $($dtpTime.Value.ToString('h:mm tt'))", 'Backup Mailer') | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Failed to register task:`n$_", 'Backup Mailer', 'OK', 'Error') | Out-Null
    }
})

$cboSchedJob.Add_SelectedIndexChanged({ Refresh-TaskStatus })
$btnRefreshLog.Add_Click({ Refresh-Log })
$btnOpenLogDir.Add_Click({
    if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir | Out-Null }
    Start-Process explorer.exe $LogDir
})

# ------------------------------------------------------------- start --------
Refresh-JobList
Show-Smtp
Refresh-TaskStatus
Refresh-Log
if ($lstJobs.Items.Count -gt 0) { $lstJobs.SelectedIndex = 0 }

[void]$form.ShowDialog()
