# Changelog

All notable changes to this project are documented in this file.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses [Semantic Versioning](https://semver.org/).

## [1.0.0] - 2026-12-01

### Added
- First public release.
- Disk space check for all local fixed disks (size, free space, free percentage).
- Operating system, last boot time and uptime per computer.
- Status per computer: OK, Warning, Critical, Offline, with configurable thresholds.
- Input via `-ComputerName`, `-ComputerListPath` or the pipeline (e.g. `Get-ADComputer`).
- CIM connection via WinRM with automatic DCOM fallback.
- Self-contained HTML report and object output (`-NoHtml`) for further processing.
