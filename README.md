# System Health Report

A PowerShell script that checks **disk space** and **uptime** on one or many Windows computers and creates a clean, self-contained **HTML report**.

![Report preview](docs/preview.png)

## Features

- Checks local fixed disks: size, free space, free percentage
- Shows operating system, last boot time and uptime
- Color-coded status: **OK**, **Warning**, **Critical**, **Offline**
- Flags computers that have not been rebooted for a long time (e.g. pending updates)
- Connects via CIM over WinRM, falls back to DCOM automatically
- Single HTML file, no external CSS or JavaScript – easy to e-mail or archive
- Returns objects too, so you can filter or export the results
- Works with Windows PowerShell 5.1 and PowerShell 7

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+
- Administrative rights on the target computers
- Remote computers must allow CIM/WMI access (WinRM or DCOM through the firewall)

## Usage

```powershell
# Local computer
.\Get-SystemHealthReport.ps1

# Several computers
.\Get-SystemHealthReport.ps1 -ComputerName PC01, PC02, SRV01 -OutputPath C:\Reports\health.html

# Computers from a text file (one name per line, # for comments)
.\Get-SystemHealthReport.ps1 -ComputerListPath .\computers.txt

# Computers from Active Directory (requires the RSAT ActiveDirectory module)
Get-ADComputer -Filter 'Enabled -eq $true' -SearchBase 'OU=Clients,DC=contoso,DC=com' |
    .\Get-SystemHealthReport.ps1 -OutputPath C:\Reports\health.html

# Custom thresholds
.\Get-SystemHealthReport.ps1 -ComputerListPath .\computers.txt -WarningPercent 25 -CriticalPercent 10 -UptimeWarningDays 14

# Objects only, e.g. export all problems to CSV
.\Get-SystemHealthReport.ps1 -ComputerListPath .\computers.txt -NoHtml |
    Where-Object Status -ne 'OK' |
    Select-Object ComputerName, Status, UptimeDays, Message |
    Export-Csv .\problems.csv -NoTypeInformation
```

See [`computers.example.txt`](computers.example.txt) for the list format.

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `-ComputerName` | local computer | One or more computer names (also accepts pipeline input) |
| `-ComputerListPath` | – | Text file with one computer name per line |
| `-OutputPath` | `.\SystemHealthReport_<date>.html` | Path of the HTML report |
| `-WarningPercent` | `20` | Free space below this percentage = Warning |
| `-CriticalPercent` | `10` | Free space below this percentage = Critical |
| `-UptimeWarningDays` | `30` | Uptime above this number of days = Warning |
| `-Credential` | current user | Credential for remote computers |
| `-TimeoutSeconds` | `15` | Timeout per computer |
| `-NoHtml` | – | Return objects only, no HTML file |

Run `Get-Help .\Get-SystemHealthReport.ps1 -Full` for all details.

## Tips

- **Schedule it:** Run the script daily with Task Scheduler and save the report to a shared folder.
- **Execution policy:** If the script is blocked after downloading, run `Unblock-File .\Get-SystemHealthReport.ps1`.

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) – free to use, change and share.
