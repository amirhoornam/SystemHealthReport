<#
.SYNOPSIS
    Creates an HTML report with disk space and uptime for one or more Windows computers.

.DESCRIPTION
    Get-SystemHealthReport queries each computer via CIM (WS-Man, with DCOM as fallback)
    and collects:
      - reachability
      - operating system, last boot time and uptime
      - size, free space and free percentage of every local fixed disk

    Results are written to a self-contained HTML file (no external CSS or JavaScript)
    with color-coded status (OK / Warning / Critical / Offline). The collected data is
    also returned as objects, so it can be piped to Export-Csv, Where-Object, etc.

.PARAMETER ComputerName
    One or more computer names. Defaults to the local computer.

.PARAMETER ComputerListPath
    Path to a text file with one computer name per line.
    Empty lines and lines starting with # are ignored.

.PARAMETER OutputPath
    Path of the HTML report. Defaults to .\SystemHealthReport_<yyyy-MM-dd_HHmm>.html

.PARAMETER WarningPercent
    Free-space percentage below which a disk is marked as Warning. Default: 20.

.PARAMETER CriticalPercent
    Free-space percentage below which a disk is marked as Critical. Default: 10.

.PARAMETER UptimeWarningDays
    Uptime (in days) above which a computer is marked as Warning,
    e.g. because a reboot for updates is overdue. Default: 30.

.PARAMETER Credential
    Optional credential for the remote connection.

.PARAMETER TimeoutSeconds
    Timeout for connecting to and querying a single computer. Default: 15.

.PARAMETER NoHtml
    Only return objects; do not write an HTML file.

.EXAMPLE
    .\Get-SystemHealthReport.ps1

    Reports on the local computer and writes the HTML file to the current folder.

.EXAMPLE
    .\Get-SystemHealthReport.ps1 -ComputerName PC01, PC02 -OutputPath C:\Reports\health.html

.EXAMPLE
    .\Get-SystemHealthReport.ps1 -ComputerListPath .\computers.txt -WarningPercent 25 -CriticalPercent 10

.EXAMPLE
    Get-ADComputer -Filter 'Enabled -eq $true' -SearchBase 'OU=Clients,DC=contoso,DC=com' |
        .\Get-SystemHealthReport.ps1 -OutputPath C:\Reports\health.html

    Takes the computers from Active Directory via the pipeline
    (requires the RSAT ActiveDirectory module).

.EXAMPLE
    .\Get-SystemHealthReport.ps1 -ComputerListPath .\computers.txt -NoHtml |
        Where-Object Status -ne 'OK' |
        Export-Csv .\problems.csv -NoTypeInformation

.NOTES
    Version: 1.0.0
    Author : Amir Hoornam
    License: MIT
    Requires: Windows PowerShell 5.1 or PowerShell 7+.
              Remote computers must allow CIM/WMI access (WinRM or DCOM)
              and you need administrative rights on them.
#>

[CmdletBinding(DefaultParameterSetName = 'ByName')]
param(
    [Parameter(ParameterSetName = 'ByName', ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [Alias('CN', 'Name')]
    [string[]]$ComputerName = @($env:COMPUTERNAME),

    [Parameter(ParameterSetName = 'ByFile', Mandatory = $true)]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string]$ComputerListPath,

    [string]$OutputPath = (Join-Path -Path (Get-Location) -ChildPath ("SystemHealthReport_{0}.html" -f (Get-Date -Format 'yyyy-MM-dd_HHmm'))),

    [ValidateRange(1, 99)]
    [int]$WarningPercent = 20,

    [ValidateRange(0, 98)]
    [int]$CriticalPercent = 10,

    [ValidateRange(1, 3650)]
    [int]$UptimeWarningDays = 30,

    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential = [System.Management.Automation.PSCredential]::Empty,

    [ValidateRange(1, 300)]
    [int]$TimeoutSeconds = 15,

    [switch]$NoHtml
)

begin {
    if ($CriticalPercent -ge $WarningPercent) {
        throw "CriticalPercent ($CriticalPercent) must be lower than WarningPercent ($WarningPercent)."
    }

    $allComputers = New-Object System.Collections.Generic.List[string]
    $results      = New-Object System.Collections.Generic.List[object]
    $startTime    = Get-Date

    #region Helper functions

    function Get-StatusRank {
        param([string]$Status)
        switch ($Status) {
            'Offline'  { 3 }
            'Critical' { 2 }
            'Warning'  { 1 }
            default    { 0 }
        }
    }

    function Format-Uptime {
        param([TimeSpan]$Span)
        if ($null -eq $Span) { return '' }
        '{0}d {1}h {2}m' -f $Span.Days, $Span.Hours, $Span.Minutes
    }

    function ConvertTo-HtmlSafe {
        param([object]$Text)
        if ($null -eq $Text) { return '' }
        [System.Net.WebUtility]::HtmlEncode([string]$Text)
    }

    function New-RemoteCimSession {
        <#
            Tries WS-Man first (default for modern Windows), then DCOM.
            The local computer is queried without explicit credentials,
            because Windows does not allow credentials for local connections.
        #>
        param(
            [string]$Computer,
            [System.Management.Automation.PSCredential]$Cred,
            [int]$Timeout
        )

        $isLocal = $Computer -in @('.', 'localhost', '127.0.0.1', $env:COMPUTERNAME)
        $lastError = $null

        foreach ($protocol in 'Wsman', 'Dcom') {
            $params = @{
                ComputerName        = $Computer
                SessionOption       = New-CimSessionOption -Protocol $protocol
                OperationTimeoutSec = $Timeout
                ErrorAction         = 'Stop'
            }
            if (-not $isLocal -and $Cred -ne [System.Management.Automation.PSCredential]::Empty) {
                $params.Credential = $Cred
            }

            try {
                return New-CimSession @params
            }
            catch {
                $lastError = $_
                Write-Verbose "[$Computer] $protocol connection failed: $($_.Exception.Message)"
            }
        }

        throw $lastError
    }

    function Get-ComputerHealth {
        param(
            [string]$Computer,
            [System.Management.Automation.PSCredential]$Cred,
            [int]$Timeout,
            [int]$WarnPct,
            [int]$CritPct,
            [int]$UptimeWarnDays
        )

        $result = [PSCustomObject]@{
            ComputerName = $Computer
            Status       = 'Offline'
            OS           = $null
            LastBoot     = $null
            Uptime       = $null
            UptimeDays   = $null
            Disks        = @()
            Message      = $null
        }

        $session = $null
        try {
            $session = New-RemoteCimSession -Computer $Computer -Cred $Cred -Timeout $Timeout

            $os = Get-CimInstance -CimSession $session -ClassName Win32_OperatingSystem `
                -Property Caption, LastBootUpTime, LocalDateTime -OperationTimeoutSec $Timeout -ErrorAction Stop

            # Use the remote clock, so time zone or clock differences do not distort the uptime.
            $uptime = $os.LocalDateTime - $os.LastBootUpTime

            # DriveType 3 = local fixed disk
            $disks = Get-CimInstance -CimSession $session -ClassName Win32_LogicalDisk `
                -Filter 'DriveType = 3' -Property DeviceID, VolumeName, Size, FreeSpace `
                -OperationTimeoutSec $Timeout -ErrorAction Stop |
                Where-Object { $_.Size -gt 0 } |
                Sort-Object -Property DeviceID |
                ForEach-Object {
                    $freePct = [math]::Round(($_.FreeSpace / $_.Size) * 100, 1)
                    $diskStatus = if ($freePct -lt $CritPct) { 'Critical' }
                                  elseif ($freePct -lt $WarnPct) { 'Warning' }
                                  else { 'OK' }

                    [PSCustomObject]@{
                        Drive       = $_.DeviceID
                        Label       = $_.VolumeName
                        SizeGB      = [math]::Round($_.Size / 1GB, 1)
                        FreeGB      = [math]::Round($_.FreeSpace / 1GB, 1)
                        FreePercent = $freePct
                        Status      = $diskStatus
                    }
                }

            $result.OS         = $os.Caption
            $result.LastBoot   = $os.LastBootUpTime
            $result.Uptime     = $uptime
            $result.UptimeDays = [math]::Round($uptime.TotalDays, 1)
            $result.Disks      = @($disks)

            # Overall status = worst of disk status and uptime status
            $status   = 'OK'
            $messages = New-Object System.Collections.Generic.List[string]

            foreach ($disk in $result.Disks) {
                if ((Get-StatusRank $disk.Status) -gt (Get-StatusRank $status)) { $status = $disk.Status }
                if ($disk.Status -ne 'OK') {
                    $messages.Add(('{0} only {1}% free' -f $disk.Drive, $disk.FreePercent))
                }
            }

            if ($uptime.TotalDays -gt $UptimeWarnDays) {
                if ($status -eq 'OK') { $status = 'Warning' }
                $messages.Add(('Uptime over {0} days' -f $UptimeWarnDays))
            }

            if ($result.Disks.Count -eq 0) {
                $messages.Add('No fixed disks found')
            }

            $result.Status  = $status
            $result.Message = $messages -join '; '
        }
        catch {
            $result.Status  = 'Offline'
            $result.Message = $_.Exception.Message
        }
        finally {
            if ($session) { Remove-CimSession -CimSession $session -ErrorAction SilentlyContinue }
        }

        return $result
    }

    function New-HtmlReport {
        param(
            [object[]]$Data,
            [datetime]$Started,
            [int]$WarnPct,
            [int]$CritPct,
            [int]$UptimeWarnDays
        )

        $counts = @{ OK = 0; Warning = 0; Critical = 0; Offline = 0 }
        foreach ($item in $Data) { $counts[$item.Status]++ }

        $rows = New-Object System.Text.StringBuilder

        foreach ($item in $Data) {
            $statusClass = $item.Status.ToLower()

            if ($item.Status -eq 'Offline') {
                [void]$rows.AppendLine(@"
<tr class="computer">
  <td><span class="badge $statusClass">$($item.Status)</span></td>
  <td class="name">$(ConvertTo-HtmlSafe $item.ComputerName)</td>
  <td colspan="4" class="muted">$(ConvertTo-HtmlSafe $item.Message)</td>
</tr>
"@)
                continue
            }

            $diskHtml = New-Object System.Text.StringBuilder
            foreach ($disk in $item.Disks) {
                $usedPct = [math]::Round(100 - $disk.FreePercent, 0)
                $diskClass = $disk.Status.ToLower()
                $label = if ($disk.Label) { ' ' + (ConvertTo-HtmlSafe $disk.Label) } else { '' }

                [void]$diskHtml.AppendLine(@"
<div class="disk">
  <div class="disk-head"><b>$(ConvertTo-HtmlSafe $disk.Drive)</b>$label<span>$($disk.FreeGB) GB free of $($disk.SizeGB) GB ($($disk.FreePercent)%)</span></div>
  <div class="bar"><div class="fill $diskClass" style="width:$usedPct%"></div></div>
</div>
"@)
            }

            $lastBoot = if ($item.LastBoot) { $item.LastBoot.ToString('yyyy-MM-dd HH:mm') } else { '' }

            [void]$rows.AppendLine(@"
<tr class="computer">
  <td><span class="badge $statusClass">$($item.Status)</span></td>
  <td class="name">$(ConvertTo-HtmlSafe $item.ComputerName)<div class="muted small">$(ConvertTo-HtmlSafe $item.OS)</div></td>
  <td>$lastBoot</td>
  <td>$(Format-Uptime $item.Uptime)</td>
  <td class="disks">$($diskHtml.ToString())</td>
  <td class="muted">$(ConvertTo-HtmlSafe $item.Message)</td>
</tr>
"@)
        }

        $generated = Get-Date
        $duration  = [math]::Round(($generated - $Started).TotalSeconds, 1)

        return @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>System Health Report - $($generated.ToString('yyyy-MM-dd HH:mm'))</title>
<style>
  :root { --bg:#0d1b2e; --card:#13253d; --text:#e6edf3; --muted:#8b9bb4; --line:#22395a;
          --ok:#3fb950; --warning:#d29922; --critical:#f85149; --offline:#6e7681; --accent:#4fc3f7; }
  * { box-sizing:border-box; }
  body { margin:0; padding:32px; background:var(--bg); color:var(--text);
         font-family:"Segoe UI", system-ui, -apple-system, sans-serif; font-size:14px; }
  h1 { margin:0 0 4px; font-family:Consolas, "Cascadia Mono", monospace; color:var(--accent); font-size:24px; }
  .sub { color:var(--muted); margin-bottom:24px; }
  .summary { display:flex; gap:12px; flex-wrap:wrap; margin-bottom:24px; }
  .tile { background:var(--card); border:1px solid var(--line); border-radius:8px; padding:12px 18px; min-width:120px; }
  .tile .num { font-size:26px; font-weight:600; }
  .tile.ok .num { color:var(--ok); } .tile.warning .num { color:var(--warning); }
  .tile.critical .num { color:var(--critical); } .tile.offline .num { color:var(--offline); }
  table { width:100%; border-collapse:collapse; background:var(--card); border:1px solid var(--line); border-radius:8px; overflow:hidden; }
  th { text-align:left; color:var(--muted); font-weight:600; padding:10px 12px; border-bottom:1px solid var(--line); }
  td { padding:12px; border-bottom:1px solid var(--line); vertical-align:top; }
  tr:last-child td { border-bottom:none; }
  .name { font-weight:600; }
  .muted { color:var(--muted); } .small { font-size:12px; font-weight:400; margin-top:2px; }
  .badge { display:inline-block; padding:2px 10px; border-radius:12px; font-size:12px; font-weight:600; color:#0d1117; }
  .badge.ok { background:var(--ok); } .badge.warning { background:var(--warning); }
  .badge.critical { background:var(--critical); } .badge.offline { background:var(--offline); color:var(--text); }
  .disks { min-width:280px; }
  .disk { margin-bottom:8px; } .disk:last-child { margin-bottom:0; }
  .disk-head { display:flex; gap:6px; font-size:13px; } .disk-head span { margin-left:auto; color:var(--muted); }
  .bar { height:8px; background:#0b1626; border-radius:4px; overflow:hidden; margin-top:4px; }
  .fill { height:100%; } .fill.ok { background:var(--ok); } .fill.warning { background:var(--warning); } .fill.critical { background:var(--critical); }
  footer { margin-top:16px; color:var(--muted); font-size:12px; }
</style>
</head>
<body>
<h1>PS&gt; System Health Report</h1>
<div class="sub">Generated $($generated.ToString('yyyy-MM-dd HH:mm')) &middot; $($Data.Count) computer(s) &middot; $duration s</div>

<div class="summary">
  <div class="tile ok"><div class="num">$($counts.OK)</div>OK</div>
  <div class="tile warning"><div class="num">$($counts.Warning)</div>Warning</div>
  <div class="tile critical"><div class="num">$($counts.Critical)</div>Critical</div>
  <div class="tile offline"><div class="num">$($counts.Offline)</div>Offline</div>
</div>

<table>
  <thead><tr><th>Status</th><th>Computer</th><th>Last boot</th><th>Uptime</th><th>Disks (used space)</th><th>Notes</th></tr></thead>
  <tbody>
$($rows.ToString())
  </tbody>
</table>

<footer>Thresholds: Warning &lt; $WarnPct% free &middot; Critical &lt; $CritPct% free &middot; Uptime warning &gt; $UptimeWarnDays days &middot; Created with Get-SystemHealthReport.ps1 v1.0.0</footer>
</body>
</html>
"@
    }

    #endregion
}

process {
    if ($PSCmdlet.ParameterSetName -eq 'ByName') {
        foreach ($name in $ComputerName) {
            if (-not [string]::IsNullOrWhiteSpace($name)) { $allComputers.Add($name.Trim()) }
        }
    }
}

end {
    if ($PSCmdlet.ParameterSetName -eq 'ByFile') {
        Get-Content -Path $ComputerListPath |
            ForEach-Object { $_.Trim() } |
            Where-Object { $_ -and -not $_.StartsWith('#') } |
            ForEach-Object { $allComputers.Add($_) }
    }

    $computers = @($allComputers | Sort-Object -Unique)

    if ($computers.Count -eq 0) {
        Write-Warning 'No computers to check.'
        return
    }

    $i = 0
    foreach ($computer in $computers) {
        $i++
        Write-Progress -Activity 'System Health Report' -Status $computer -PercentComplete (($i / $computers.Count) * 100)
        Write-Verbose "Checking $computer ($i of $($computers.Count))"

        $results.Add((Get-ComputerHealth -Computer $computer -Cred $Credential -Timeout $TimeoutSeconds `
            -WarnPct $WarningPercent -CritPct $CriticalPercent -UptimeWarnDays $UptimeWarningDays))
    }
    Write-Progress -Activity 'System Health Report' -Completed

    # Worst status first, then by name
    $sorted = @($results | Sort-Object -Property @{ Expression = { Get-StatusRank $_.Status }; Descending = $true }, ComputerName)

    if (-not $NoHtml) {
        # .NET file methods do not know the PowerShell location, so resolve relative paths first.
        $OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

        $html = New-HtmlReport -Data $sorted -Started $startTime -WarnPct $WarningPercent `
            -CritPct $CriticalPercent -UptimeWarnDays $UptimeWarningDays

        $folder = Split-Path -Path $OutputPath -Parent
        if ($folder -and -not (Test-Path -Path $folder)) {
            New-Item -Path $folder -ItemType Directory -Force | Out-Null
        }

        # UTF-8 without BOM works in every browser and in both PowerShell 5.1 and 7
        [System.IO.File]::WriteAllText($OutputPath, $html, (New-Object System.Text.UTF8Encoding($false)))
        Write-Host "Report written to: $OutputPath" -ForegroundColor Cyan
    }

    $sorted
}
