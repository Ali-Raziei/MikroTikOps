# Network OPS

**A Windows workspace for MikroTik, Cisco and branch IT operations** · Version 4.1.51 · [فارسی](README.fa.md)

A store reports that its payment service is unreachable. Can the branch router reach it? Can the support desk? Network OPS lets you compare those two views, review results by destination and open the relevant device session from the same desktop application.

Originally released as **MikroTik Ops**, the suite now brings device inventory, SSH, scheduled backups, service checks, remote desktops and local terminals into one workflow.

[Get started](#get-started) · [Guides](#guides) · [What changed](#what-changed) · [Report an issue](https://github.com/Ali-Raziei/MikroTikOps/issues)

## Get started

On Windows, install Python 3.12 with Tcl/Tk. From the repository directory, run these commands in PowerShell.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe NetworkOPS-4.1.51.py
```

For a standalone executable, activate the environment and run `build_windows.cmd` from Command Prompt. PyInstaller writes `dist\NetworkOPS.exe`. The current entry point is **NetworkOPS-4.1.51.py**. Older MikroTikOps scripts and binaries belong to previous releases.

## First session

1. Open **Devices** and use the sample Excel export. The workbook contains Example, Blank and Instructions sheets.
2. On Blank, enter a lab device you manage. Keep the Name, IP, Company, Region and Store headers. Choose the worksheet and IP column when importing.
3. Select the appropriate device type and a credential profile. Keep passwords out of spreadsheets.
4. Open **Store Test** and compare the same service from the Windows PC and the branch router. Check the source, destination and result before interpreting a timeout.
5. Export the results for your incident record. Remove internal identifiers before sharing any report.

## Workspaces

| Workspace | What you can do |
| --- | --- |
| Devices & SSH | Search Excel or SQLite inventory, filter sites, open device sessions and review command output. |
| BackUp | Schedule configuration backups and review per-device results. |
| OS | Organize vendor-specific update tasks and review status during a maintenance window. |
| Store Test | Group service checks by company and category, then compare branch and workstation connectivity. |
| Topology & ARP | Review link, port and address information for managed infrastructure. |
| RDP Management | Organize server entries by company, region and store and filter by name or hostname. |
| Local Terminal | Run CMD and PowerShell side by side, save command templates and set a starting directory. |

## Guides

| Format | English | فارسی |
| --- | --- | --- |
| Comprehensive · 32 pages | [Training manual](docs/NetworkOPS-Comprehensive-Guide-English.pdf) | [راهنمای جامع](docs/NetworkOPS-Comprehensive-Guide-Persian.pdf) |
| Illustrated · 25 pages | [Visual walkthrough](docs/NetworkOPS-Illustrated-Guide-English.pdf) | [راهنمای تصویری](docs/NetworkOPS-Illustrated-Guide-Persian.pdf) |

The visual walkthrough shows the 4.1.42 interface with training data. The local terminal and some controls differ in 4.1.51.

## What changed

- Local Terminal supports separate CMD and PowerShell templates, multiple sessions, custom working directories and per-session elevation through Windows UAC.
- Connectivity logs identify the router, category and destination for each check.
- The source in this repository closes RDP inventory database connections after each transaction to avoid file locks on Windows.

## Development

Run `python -B -m unittest test_features test_local_shell` in the environment above. The offline suite covers inventory, filtering, terminal preferences and other workflows. Live device behavior and Windows elevation require separate verification.

For a reproducible issue, include the app version, Windows version, workspace, steps, expected behavior and observed result. Use synthetic data for examples. Contributions through pull requests are welcome.
