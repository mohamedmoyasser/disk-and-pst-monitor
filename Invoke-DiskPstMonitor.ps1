<#
.SYNOPSIS
    Watch local disk space and Outlook PST files, and shout before the disk fills.

.DESCRIPTION
    Two things fill up the machines IT support is called about: a system drive that
    creeps past 90% and an Outlook PST that quietly grows on the data partition.
    This script checks both and writes one report.

    For every local fixed disk it reports total, used, free, percent free and a
    status against two thresholds: a percentage and an absolute free space.

    For every PST it finds - from the Outlook profile in the registry, from the
    usual Outlook folders, or from folders you name - it reports the path, size,
    last write time, and the status of the disk the file sits on.

    Output: a table in the console, a CSV and an HTML file, an exit code you can
    act on from Task Scheduler, and optional alerts (event log, email, webhook).

.PARAMETER WarnPercent
    Free space below this percentage of the disk is a warning. Default 15.

.PARAMETER WarnFreeGB
    Free space below this many GB is a warning. Default 10.

.PARAMETER CriticalFreeGB
    Free space below this many GB is critical. Default 5.

.PARAMETER DriveLetter
    Check only these drives (C, D, ...). Default: every ready fixed disk.

.PARAMETER PstFolder
    Extra folders to search for *.pst files.

.PARAMETER OutputPath
    Base path for the reports. Default: .\disk-pst-report-<yyyy-MM-dd-HHmm>

.PARAMETER DemoData
    Run the whole pipeline on built-in sample data instead of the real machine, so
    you can see the report before you schedule it. Nothing is read from the disk.

.PARAMETER WriteEventLog
    Also write a warning or error event to the Application log. Skipped with a note
    when the source is not registered (registering it needs admin, once).

.PARAMETER WebhookUrl
    POST a short JSON message here when the status is warning or critical
    (Teams, Slack, or any endpoint that accepts {"text": "..."}).

.EXAMPLE
    .\Invoke-DiskPstMonitor.ps1

.EXAMPLE
    .\Invoke-DiskPstMonitor.ps1 -DriveLetter C,D -WarnPercent 20 -WarnFreeGB 15 -OutputPath D:\Reports\disks

.EXAMPLE
    .\Invoke-DiskPstMonitor.ps1 -DemoData

.EXAMPLE
    .\Invoke-DiskPstMonitor.ps1 -SelfTest

.NOTES
    Read-only: it never deletes, moves or compacts anything. Windows PowerShell 5.1+
    or PowerShell 7. Exit codes: 0 = OK, 1 = warning, 2 = critical.
#>

[CmdletBinding()]
param(
    [double]$WarnPercent = 15,
    [double]$WarnFreeGB = 10,
    [double]$CriticalFreeGB = 5,
    [string[]]$DriveLetter,
    [string[]]$PstFolder,
    [string]$OutputPath,
    [switch]$DemoData,
    [switch]$Quiet,
    [string]$EmailTo,
    [string]$EmailFrom,
    [string]$SmtpServer,
    [int]$SmtpPort = 587,
    [switch]$UseSsl,
    [string]$WebhookUrl,
    [switch]$WriteEventLog,
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$OneGB = 1073741824

# ---------------------------------------------------------------------------
# Pure helpers (covered by -SelfTest)
# ---------------------------------------------------------------------------

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1TB) { return ('{0} TB' -f [math]::Round($Bytes / 1TB, 2)) }
    if ($Bytes -ge 1GB) { return ('{0} GB' -f [math]::Round($Bytes / 1GB, 1)) }
    if ($Bytes -ge 1MB) { return ('{0} MB' -f [math]::Round($Bytes / 1MB, 1)) }
    if ($Bytes -ge 1KB) { return ('{0} KB' -f [math]::Round($Bytes / 1KB, 1)) }
    return ('{0} B' -f [int]$Bytes)
}

function Get-DiskStatus {
    param(
        [string]$Name,
        [double]$TotalBytes,
        [double]$FreeBytes,
        [double]$WarnPct = 15,
        [double]$WarnGb = 10,
        [double]$CriticalGb = 5
    )
    $freeGb = 0
    if ($TotalBytes -gt 0) { $freeGb = [math]::Round($FreeBytes / $OneGB, 1) }
    $usedPct = 0
    if ($TotalBytes -gt 0) { $usedPct = [math]::Round((($TotalBytes - $FreeBytes) / $TotalBytes) * 100, 1) }
    $freePct = 0
    if ($TotalBytes -gt 0) { $freePct = [math]::Round(($FreeBytes / $TotalBytes) * 100, 1) }

    $status = 'OK'
    if ($freeGb -lt $CriticalGb) {
        $status = 'Critical'
    }
    elseif (($freeGb -lt $WarnGb) -or ($freePct -lt $WarnPct)) {
        $status = 'Warning'
    }

    return [pscustomobject]@{
        Name       = $Name
        TotalBytes = $TotalBytes
        FreeBytes  = $FreeBytes
        Total      = (Format-Size $TotalBytes)
        Free       = (Format-Size $FreeBytes)
        UsedPct    = $usedPct
        FreePct    = $freePct
        FreeGB     = $freeGb
        Status     = $status
    }
}

function Get-PstStatus {
    param(
        [string]$Path,
        [double]$Length,
        [object]$LastWriteUtc,
        [double]$DriveFreeBytes,
        [double]$WarnGb = 10,
        [double]$CriticalGb = 5
    )
    $freeGb = [math]::Round($DriveFreeBytes / $OneGB, 1)
    $status = 'OK'
    if ($freeGb -lt $CriticalGb) { $status = 'Critical' }
    elseif ($freeGb -lt $WarnGb) { $status = 'Warning' }
    $lastWrite = ''
    if ($null -ne $LastWriteUtc) {
        $lastWrite = ([datetime]$LastWriteUtc).ToString('yyyy-MM-dd HH:mm', $Inv)
    }
    return [pscustomobject]@{
        Path         = $Path
        Size         = (Format-Size $Length)
        SizeBytes    = $Length
        LastWrite    = $lastWrite
        DriveFree    = (Format-Size $DriveFreeBytes)
        DriveFreeGB  = $freeGb
        Status       = $status
    }
}

function Get-StatusRank {
    param([string]$Status)
    switch ($Status) {
        'Critical' { return 2 }
        'Warning' { return 1 }
        default { return 0 }
    }
}

function Get-WorstStatus {
    param([object[]]$Rows)
    $rank = 0
    foreach ($r in $Rows) {
        $r2 = Get-StatusRank -Status $r.Status
        if ($r2 -gt $rank) { $rank = $r2 }
    }
    if ($rank -eq 2) { return 'Critical' }
    if ($rank -eq 1) { return 'Warning' }
    return 'OK'
}

function ConvertTo-HtmlText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text -replace '&', '&amp;'
    $text = $text -replace '<', '&lt;'
    $text = $text -replace '>', '&gt;'
    $text = $text -replace '"', '&quot;'
    return $text
}

function New-DiskPstHtml {
    param(
        [object[]]$Disks,
        [object[]]$PstFiles,
        [string]$ComputerName,
        [datetime]$GeneratedUtc,
        [double]$WarnPct,
        [double]$WarnGb,
        [double]$CriticalGb
    )
    $overall = Get-WorstStatus -Rows (@($Disks) + @($PstFiles))
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="en"><head><meta charset="utf-8"><title>Disk and PST report</title><style>')
    [void]$sb.AppendLine('body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1b1b1b}')
    [void]$sb.AppendLine('h1{font-size:20px;margin:0 0 4px}h2{font-size:15px;margin:24px 0 8px}')
    [void]$sb.AppendLine('.sub{color:#666;font-size:13px;margin-bottom:16px}')
    [void]$sb.AppendLine('.pill{display:inline-block;padding:2px 10px;border-radius:12px;font-size:12px;font-weight:600}')
    [void]$sb.AppendLine('.ok{background:#e7f6ea;color:#1d6b31}.warn{background:#fdf0d8;color:#8a5a00}.crit{background:#fbe3e3;color:#9b1c1c}')
    [void]$sb.AppendLine('table{border-collapse:collapse;width:100%;font-size:13px}')
    [void]$sb.AppendLine('th,td{border-bottom:1px solid #e5e5e5;padding:6px 8px;text-align:left}')
    [void]$sb.AppendLine('th{background:#f4f6f8;font-weight:600}tr:nth-child(even) td{background:#fafafa}')
    [void]$sb.AppendLine('.bar{background:#eee;border-radius:4px;height:8px;width:140px;display:inline-block;vertical-align:middle}')
    [void]$sb.AppendLine('.bar span{display:block;height:8px;border-radius:4px;background:#3a7bd5}')
    [void]$sb.AppendLine('.bar.hi span{background:#d9822b}.bar.full span{background:#c0392b}')
    [void]$sb.AppendLine('</style></head><body>')
    [void]$sb.AppendLine('<h1>Disk and PST report</h1>')
    [void]$sb.AppendLine(('<div class="sub">{0} &middot; generated {1} UTC &middot; thresholds: warning below {2}% free or {3} GB, critical below {4} GB</div>' -f `
                (ConvertTo-HtmlText $ComputerName), $GeneratedUtc.ToString('yyyy-MM-dd HH:mm', $Inv), $WarnPct, $WarnGb, $CriticalGb))
    $pillClass = switch ($overall) { 'Critical' { 'crit' } 'Warning' { 'warn' } default { 'ok' } }
    [void]$sb.AppendLine(('<div>Overall: <span class="pill {0}">{1}</span></div>' -f $pillClass, $overall))

    [void]$sb.AppendLine('<h2>Disks</h2>')
    [void]$sb.AppendLine('<table><thead><tr><th>Drive</th><th>Total</th><th>Free</th><th>Free %</th><th>Used %</th><th>Status</th></tr></thead><tbody>')
    foreach ($d in $Disks) {
        $cls = switch ($d.Status) { 'Critical' { 'crit' } 'Warning' { 'warn' } default { 'ok' } }
        $barClass = ''
        if ($d.UsedPct -ge 90) { $barClass = ' full' } elseif ($d.UsedPct -ge 80) { $barClass = ' hi' }
        $width = [math]::Max(1, [math]::Min(100, $d.UsedPct))
        [void]$sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}%</td><td><span class="bar{4}"><span style="width:{5}%"></span></span> {6}%</td><td><span class="pill {7}">{8}</span></td></tr>' -f `
                    (ConvertTo-HtmlText $d.Name), $d.Total, $d.Free, $d.FreePct, $barClass, $width, $d.UsedPct, $cls, $d.Status))
    }
    [void]$sb.AppendLine('</tbody></table>')

    [void]$sb.AppendLine('<h2>Outlook PST files</h2>')
    if (@($PstFiles).Count -eq 0) {
        [void]$sb.AppendLine('<p class="sub">No PST files found.</p>')
    }
    else {
        [void]$sb.AppendLine('<table><thead><tr><th>File</th><th>Size</th><th>Last write (UTC)</th><th>Disk free</th><th>Status</th></tr></thead><tbody>')
        foreach ($p in $PstFiles) {
            $cls = switch ($p.Status) { 'Critical' { 'crit' } 'Warning' { 'warn' } default { 'ok' } }
            [void]$sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td><span class="pill {4}">{5}</span></td></tr>' -f `
                        (ConvertTo-HtmlText $p.Path), $p.Size, (ConvertTo-HtmlText $p.LastWrite), $p.DriveFree, $cls, $p.Status))
        }
        [void]$sb.AppendLine('</tbody></table>')
    }
    [void]$sb.AppendLine('<p class="sub">Read-only report. Nothing was deleted, moved or compacted.</p>')
    [void]$sb.AppendLine('</body></html>')
    return $sb.ToString()
}

# ---------------------------------------------------------------------------
# Data collection (Windows)
# ---------------------------------------------------------------------------

function Get-LocalDisks {
    param([string[]]$Only)
    $out = New-Object System.Collections.ArrayList
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        if ($d.DriveType -ne [System.IO.DriveType]::Fixed) { continue }
        if (-not $d.IsReady) { continue }
        $letter = $d.Name.Substring(0, 1)
        if ($Only -and ($Only -notcontains $letter)) { continue }
        [void]$out.Add([pscustomobject]@{
                Name       = $d.Name
                TotalBytes = [double]$d.TotalSize
                FreeBytes  = [double]$d.AvailableFreeSpace
            })
    }
    return @($out)
}

function Get-PstCandidates {
    param([string[]]$ExtraFolders)
    $found = New-Object System.Collections.ArrayList
    $seen = @{}

    # 1) Outlook profiles in the registry: every value named PathToPersonalFolders
    if (Test-Path -LiteralPath 'HKCU:\Software\Microsoft\Office') {
        foreach ($ver in @('16.0', '15.0', '14.0', '12.0')) {
            $root = 'HKCU:\Software\Microsoft\Office\' + $ver + '\Outlook\Profiles'
            if (-not (Test-Path -LiteralPath $root)) { continue }
            $items = @()
            try { $items = Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue } catch { $items = @() }
            foreach ($item in $items) {
                try { $props = Get-ItemProperty -LiteralPath $item.PSPath -ErrorAction SilentlyContinue } catch { continue }
                if ($null -eq $props) { continue }
                foreach ($p in $props.PSObject.Properties) {
                    if ($p.Name -eq 'PathToPersonalFolders' -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) {
                        [void]$found.Add([string]$p.Value)
                    }
                }
            }
        }
    }

    # 2) The usual Outlook folders
    $usual = @()
    if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) { $usual += (Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook') }
    if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) { $usual += (Join-Path $env:USERPROFILE 'Documents\Outlook Files') }
    if (-not [string]::IsNullOrWhiteSpace($env:APPDATA)) { $usual += (Join-Path $env:APPDATA 'Microsoft\Outlook') }

    # 3) Folders the caller names
    foreach ($f in $ExtraFolders) { if (-not [string]::IsNullOrWhiteSpace($f)) { $usual += $f } }

    foreach ($folder in $usual) {
        if ([string]::IsNullOrWhiteSpace($folder)) { continue }
        if (-not (Test-Path -LiteralPath $folder)) { continue }
        try { $files = Get-ChildItem -LiteralPath $folder -Filter '*.pst' -File -ErrorAction SilentlyContinue } catch { $files = @() }
        foreach ($file in $files) { [void]$found.Add($file.FullName) }
    }

    $unique = New-Object System.Collections.ArrayList
    foreach ($path in $found) {
        $key = $path.ToLowerInvariant()
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        [void]$unique.Add($path)
    }
    return @($unique)
}

function Get-PstRows {
    param(
        [string[]]$Paths,
        [double]$WarnGb,
        [double]$CriticalGb
    )
    $rows = New-Object System.Collections.ArrayList
    foreach ($path in $Paths) {
        if (-not (Test-Path -LiteralPath $path)) { continue }
        $item = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
        if ($null -eq $item) { continue }
        $free = 0
        try {
            $root = [System.IO.Path]::GetPathRoot($item.FullName)
            $drive = New-Object System.IO.DriveInfo($root)
            if ($drive.IsReady) { $free = [double]$drive.AvailableFreeSpace }
        }
        catch { $free = 0 }
        [void]$rows.Add((Get-PstStatus -Path $item.FullName -Length ([double]$item.Length) -LastWriteUtc $item.LastWriteTimeUtc -DriveFreeBytes $free -WarnGb $WarnGb -CriticalGb $CriticalGb))
    }
    return @($rows)
}

function Get-DemoData {
    $disks = @(
        [pscustomobject]@{ Name = 'C:\'; TotalBytes = 240GB; FreeBytes = 3.4GB },
        [pscustomobject]@{ Name = 'D:\'; TotalBytes = 931GB; FreeBytes = 214GB },
        [pscustomobject]@{ Name = 'E:\'; TotalBytes = 465GB; FreeBytes = 44GB }
    )
    $psts = @(
        [pscustomobject]@{ Path = 'D:\Outlook\contoso.com\ahmed ACME 12-2026.pst'; Length = 18.4GB; LastWriteUtc = [datetime]::UtcNow.AddHours(-3) },
        [pscustomobject]@{ Path = 'E:\Archive\old-mail.pst'; Length = 41.2GB; LastWriteUtc = [datetime]::UtcNow.AddDays(-210) }
    )
    return [pscustomobject]@{ Disks = $disks; Psts = $psts }
}

# ---------------------------------------------------------------------------
# Alerts
# ---------------------------------------------------------------------------

function Send-AlertEmail {
    param([string]$Subject, [string]$Body, [string]$To, [string]$From, [string]$Server, [int]$Port, [bool]$Ssl)
    if ([string]::IsNullOrWhiteSpace($To) -or [string]::IsNullOrWhiteSpace($Server)) { return }
    $params = @{ To = $To; Subject = $Subject; Body = $Body; SmtpServer = $Server; Port = $Port }
    if (-not [string]::IsNullOrWhiteSpace($From)) { $params.From = $From }
    if ($Ssl) { $params.UseSsl = $true }
    try {
        Send-MailMessage @params -ErrorAction Stop
        Write-Host 'Alert email sent.'
    }
    catch {
        Write-Host ('Alert email failed: ' + $_.Exception.Message)
    }
}

function Send-AlertWebhook {
    param([string]$Url, [string]$Text)
    if ([string]::IsNullOrWhiteSpace($Url)) { return }
    try {
        $body = ConvertTo-Json -Compress -InputObject @{ text = $Text }
        Invoke-RestMethod -Uri $Url -Method Post -ContentType 'application/json' -Body $body -TimeoutSec 20 | Out-Null
        Write-Host 'Webhook sent.'
    }
    catch {
        Write-Host ('Webhook failed: ' + $_.Exception.Message)
    }
}

function Write-AlertEventLog {
    param([string]$Message, [string]$Level)
    if (-not ('System.Diagnostics.EventLog' -as [type])) { Write-Host 'Event log not available on this platform.'; return }
    $source = 'DiskPstMonitor'
    try {
        if (-not [System.Diagnostics.EventLog]::SourceExists($source)) {
            Write-Host ('Event source "' + $source + '" is not registered; run once as admin: New-EventLog -LogName Application -Source ' + $source)
            return
        }
        $type = [System.Diagnostics.EventLogEntryType]::Warning
        if ($Level -eq 'Critical') { $type = [System.Diagnostics.EventLogEntryType]::Error }
        Write-EventLog -LogName Application -Source $source -EventId 4100 -EntryType $type -Message $Message
    }
    catch {
        Write-Host ('Event log write failed: ' + $_.Exception.Message)
    }
}

# ---------------------------------------------------------------------------
# Self-test
# ---------------------------------------------------------------------------

function Invoke-SelfTest {
    $script:Checks = 0
    $script:Failures = 0

    function Test-That {
        param([string]$Name, $Actual, $Expected)
        $script:Checks++
        if ([string]$Actual -ceq [string]$Expected) { Write-Host ('  PASS  ' + $Name) }
        else {
            $script:Failures++
            Write-Host ('  FAIL  ' + $Name + ' (expected: ' + [string]$Expected + ' / got: ' + [string]$Actual + ')')
        }
    }

    Write-Host '== Logic self-test =='

    # Size formatting
    Test-That 'size GB' (Format-Size 18.4GB) '18.4 GB'
    Test-That 'size TB' (Format-Size 2.5TB) '2.5 TB'
    Test-That 'size MB' (Format-Size 5.5MB) '5.5 MB'
    Test-That 'size small' (Format-Size 900) '900 B'

    # Disk status
    $crit = Get-DiskStatus -Name 'C:\' -TotalBytes 240GB -FreeBytes 3.4GB
    Test-That 'disk critical under 5 GB' $crit.Status 'Critical'
    Test-That 'disk used percent' $crit.UsedPct '98.6'
    $warnByGb = Get-DiskStatus -Name 'D:\' -TotalBytes 1000GB -FreeBytes 8GB
    Test-That 'disk warning under 10 GB' $warnByGb.Status 'Warning'
    $warnByPct = Get-DiskStatus -Name 'E:\' -TotalBytes 100GB -FreeBytes 12GB
    Test-That 'disk warning under 15 percent' $warnByPct.Status 'Warning'
    $ok = Get-DiskStatus -Name 'F:\' -TotalBytes 500GB -FreeBytes 120GB
    Test-That 'disk ok' $ok.Status 'OK'
    $zero = Get-DiskStatus -Name 'G:\' -TotalBytes 0 -FreeBytes 0
    Test-That 'disk unknown total does not divide by zero' $zero.UsedPct '0'
    Test-That 'disk unknown total is critical' $zero.Status 'Critical'

    # Custom thresholds
    $strict = Get-DiskStatus -Name 'C:\' -TotalBytes 500GB -FreeBytes 60GB -WarnPct 20 -WarnGb 10 -CriticalGb 5
    Test-That 'custom percent threshold' $strict.Status 'Warning'

    # PST status follows the disk it sits on
    $pstOk = Get-PstStatus -Path 'D:\a.pst' -Length 1GB -LastWriteUtc ([datetime]::SpecifyKind([datetime]'2026-12-18 09:30:00', [System.DateTimeKind]::Utc)) -DriveFreeBytes 200GB
    Test-That 'pst ok' $pstOk.Status 'OK'
    Test-That 'pst last write formatted' $pstOk.LastWrite '2026-12-18 09:30'
    Test-That 'pst size formatted' $pstOk.Size '1 GB'
    $pstWarn = Get-PstStatus -Path 'E:\b.pst' -Length 40GB -LastWriteUtc $null -DriveFreeBytes 8GB
    Test-That 'pst warning when its disk is low' $pstWarn.Status 'Warning'
    $pstCrit = Get-PstStatus -Path 'C:\c.pst' -Length 40GB -LastWriteUtc $null -DriveFreeBytes 2GB
    Test-That 'pst critical when its disk is critical' $pstCrit.Status 'Critical'

    # Overall status
    $rows = @(
        [pscustomobject]@{ Status = 'OK' },
        [pscustomobject]@{ Status = 'Warning' }
    )
    Test-That 'worst of ok+warning' (Get-WorstStatus -Rows $rows) 'Warning'
    $rows2 = @([pscustomobject]@{ Status = 'OK' }, [pscustomobject]@{ Status = 'Critical' }, [pscustomobject]@{ Status = 'Warning' })
    Test-That 'worst of mixed' (Get-WorstStatus -Rows $rows2) 'Critical'
    Test-That 'worst of empty' (Get-WorstStatus -Rows @()) 'OK'

    # HTML
    $demo = Get-DemoData
    $demoDisks = @()
    foreach ($d in $demo.Disks) { $demoDisks += (Get-DiskStatus -Name $d.Name -TotalBytes $d.TotalBytes -FreeBytes $d.FreeBytes) }
    $demoPsts = @()
    foreach ($p in $demo.Psts) { $demoPsts += (Get-PstStatus -Path $p.Path -Length $p.Length -LastWriteUtc $p.LastWriteUtc -DriveFreeBytes 214GB) }
    $html = New-DiskPstHtml -Disks $demoDisks -PstFiles $demoPsts -ComputerName 'DEMO-PC' -GeneratedUtc ([datetime]::UtcNow) -WarnPct 15 -WarnGb 10 -CriticalGb 5
    Test-That 'html has disk row' ($html.Contains('C:\')) 'True'
    Test-That 'html has pst row' ($html.Contains('old-mail.pst')) 'True'
    Test-That 'html has overall pill' ($html.Contains('Overall:')) 'True'
    Test-That 'html escapes computer name' ((New-DiskPstHtml -Disks @() -PstFiles @() -ComputerName '<pc>' -GeneratedUtc ([datetime]::UtcNow) -WarnPct 15 -WarnGb 10 -CriticalGb 5).Contains('&lt;pc&gt;')) 'True'
    Test-That 'demo data overall critical' (Get-WorstStatus -Rows (@($demoDisks) + @($demoPsts))) 'Critical'

    Write-Host ''
    if ($script:Failures -eq 0) {
        Write-Host ('All good: ' + $script:Checks + ' checks passed.')
        return 0
    }
    Write-Host ('There are ' + $script:Failures + ' failed checks out of ' + $script:Checks + '.')
    return 1
}

# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if ($SelfTest) {
    exit (Invoke-SelfTest)
}

$nowUtc = [datetime]::UtcNow
$machine = [System.Environment]::MachineName

if ($DemoData) {
    $demo = Get-DemoData
    $diskSource = $demo.Disks
    $pstPaths = @()
    $pstSource = @()
    foreach ($p in $demo.Psts) {
        $freeForPst = 214GB
        foreach ($dd in $demo.Disks) {
            if ($p.Path.StartsWith($dd.Name)) { $freeForPst = $dd.FreeBytes }
        }
        $pstSource += (Get-PstStatus -Path $p.Path -Length $p.Length -LastWriteUtc $p.LastWriteUtc -DriveFreeBytes $freeForPst -WarnGb $WarnFreeGB -CriticalGb $CriticalFreeGB)
    }
    $machine = 'DEMO-PC (sample data)'
}
else {
    $diskSource = Get-LocalDisks -Only $DriveLetter
    $pstPaths = Get-PstCandidates -ExtraFolders $PstFolder
    $pstSource = Get-PstRows -Paths $pstPaths -WarnGb $WarnFreeGB -CriticalGb $CriticalFreeGB
}

$diskRows = New-Object System.Collections.ArrayList
foreach ($d in $diskSource) {
    [void]$diskRows.Add((Get-DiskStatus -Name $d.Name -TotalBytes $d.TotalBytes -FreeBytes $d.FreeBytes -WarnPct $WarnPercent -WarnGb $WarnFreeGB -CriticalGb $CriticalFreeGB))
}
$pstRows = @($pstSource)
$overall = Get-WorstStatus -Rows (@($diskRows) + @($pstRows))

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path (Get-Location).Path ('disk-pst-report-' + $nowUtc.ToString('yyyy-MM-dd-HHmm'))
}
$csvPath = $OutputPath + '.csv'
$htmlPath = $OutputPath + '.html'
$outDir = Split-Path -Parent $csvPath
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$flat = @()
foreach ($d in $diskRows) {
    $flat += [pscustomobject]@{ Kind = 'Disk'; Name = $d.Name; Size = $d.Total; Free = $d.Free; FreePercent = $d.FreePct; UsedPercent = $d.UsedPct; LastWrite = ''; Status = $d.Status }
}
foreach ($p in $pstRows) {
    $flat += [pscustomobject]@{ Kind = 'PST'; Name = $p.Path; Size = $p.Size; Free = $p.DriveFree; FreePercent = ''; UsedPercent = ''; LastWrite = $p.LastWrite; Status = $p.Status }
}
$flat | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8

$html = New-DiskPstHtml -Disks $diskRows -PstFiles $pstRows -ComputerName $machine -GeneratedUtc $nowUtc -WarnPct $WarnPercent -WarnGb $WarnFreeGB -CriticalGb $CriticalFreeGB
Set-Content -LiteralPath $htmlPath -Value $html -Encoding UTF8

if (-not $Quiet) {
    Write-Host ''
    Write-Host ('Disk and PST report - ' + $machine + ' - ' + $nowUtc.ToString('yyyy-MM-dd HH:mm') + ' UTC')
    Write-Host ('Overall: ' + $overall)
    Write-Host ''
    Write-Host 'Disks:'
    $diskRows | Format-Table -AutoSize Name, Total, Free, FreePct, UsedPct, Status | Out-String | Write-Host
    if ($pstRows.Count -gt 0) {
        Write-Host 'PST files:'
        $pstRows | Format-Table -AutoSize @{ Name = 'Path'; Expression = { $_.Path }; Width = 58 }, Size, DriveFree, Status | Out-String | Write-Host
    }
    else {
        Write-Host 'PST files: none found.'
    }
    Write-Host ('CSV  : ' + $csvPath)
    Write-Host ('HTML : ' + $htmlPath)
}

if ($overall -ne 'OK') {
    $bad = @()
    foreach ($d in $diskRows) { if ($d.Status -ne 'OK') { $bad += ('disk ' + $d.Name + ' ' + $d.Free + ' free (' + $d.FreePct + '%), ' + $d.Status) } }
    foreach ($p in $pstRows) { if ($p.Status -ne 'OK') { $bad += ('PST ' + $p.Path + ' ' + $p.Size + ', disk free ' + $p.DriveFree + ', ' + $p.Status) } }
    $summary = ($machine + ': ' + $overall + ' - ' + ($bad -join '; '))
    Send-AlertEmail -Subject ('[' + $overall + '] Disk space on ' + $machine) -Body $summary -To $EmailTo -From $EmailFrom -Server $SmtpServer -Port $SmtpPort -Ssl ([bool]$UseSsl)
    Send-AlertWebhook -Url $WebhookUrl -Text $summary
    if ($WriteEventLog) { Write-AlertEventLog -Message $summary -Level $overall }
}

if ($overall -eq 'Critical') { exit 2 }
if ($overall -eq 'Warning') { exit 1 }
exit 0
