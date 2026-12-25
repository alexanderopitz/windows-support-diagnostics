# Support Diagnostics

🇩🇪 Deutsche Version: [README.de.md](README.de.md)

A PowerShell script for **1st-level support / helpdesk**: run it once on the affected Windows PC and it collects all important diagnostic data into **one ZIP file**. **2nd-level support** gets the full picture right away and can hand the package straight to an AI assistant for analysis.

- No installation, no extra modules: built-in Windows tools only (Windows PowerShell 5.1)
- Runs **without admin rights** too (more data with admin rights)
- Detects typical problems automatically and lists them at the top of the summary
- **German and English** output, chosen automatically from the Windows display language
- Collects **no** passwords, Wi-Fi keys, BitLocker recovery keys, browser data or process command lines

## Quick start (1st level)

1. Copy `Start-SupportInfo.cmd` and `Collect-SupportInfo.ps1` to the PC (or run them from a share).
2. **Double-click `Start-SupportInfo.cmd`**. For complete data: right-click → *Run as administrator*.
3. Enter ticket number, problem description and "since when" (all optional).
4. After 1–3 minutes Explorer opens with the finished file  
   `Support_<PC name>_<ticket>_<date>.zip` on the desktop → attach it to the ticket.

> **Important:** for problems that affect only one user (Outlook, mapped drives, printers, proxy), run the script **as that user**. If you start it with a different admin account, user GPOs and user settings refer to the admin account. The summary points this out.

## What is collected

File names shown for English output (German names in [README.de.md](README.de.md)).

| Area | Content | File |
|---|---|---|
| **Summary** | Key facts, detected issues, network tests, crashes, top 20 errors, recent changes | `00_Summary.txt` |
| **System** | PC name, user, domain, manufacturer/model/serial number, BIOS, Windows version/build, uptime, Fast Startup, CPU, graphics adapter with driver, RAM, time zone, power plan, sessions | `01_SystemReport.txt` |
| **Disks** | Volumes with free space, physical disks with health, S.M.A.R.T. (admin) | `01_SystemReport.txt` |
| **Network** | `ipconfig /all`, adapters, network profiles, DNS, routes, proxy (WinHTTP + user), Wi-Fi, VPN, mapped drives, firewall, hosts file, open connections | `01_SystemReport.txt`, `Network_Connections.csv` |
| **Network tests** | Gateway ping, DNS per server, DC lookup (SRV), LDAP to the logon server, DNS + TCP 443 to test hosts, internet via system proxy | `00_Summary.txt` |
| **Sign-in** | `dsregcmd /status` (Entra ID/PRT), `nltest`, secure channel (admin), `whoami /all`, time sync | `01_SystemReport.txt` |
| **Group Policy** | `gpresult` summary, verbose and as HTML | `GPResult.html`, `GPResult_verbose.txt` |
| **Devices** | All devices, devices with error code (with plain-text explanation), peripherals, graphics, monitors, audio, printers, battery health | `Devices.csv`, `Devices_Problems.csv`, `BatteryReport.html` |
| **Drivers** | All device drivers with version/date/provider, kernel drivers | `Drivers.csv`, `Drivers_KernelServices.csv` |
| **Software** | Installed programs (64/32-bit/user), Store apps, Microsoft 365 version/channel | `Software_Installed.csv`, `Software_StoreApps.csv` |
| **Updates** | Hotfixes, Windows Update history with error codes, pending reboot | `Updates_Hotfixes.csv`, `WindowsUpdate_History.csv` |
| **Services & processes** | All services, stopped automatic services, top processes by RAM/CPU, startup entries | `Services.csv`, `Processes.csv`, `Startup.csv` |
| **Security** | Defender status, registered antivirus products, UAC, local admins, BitLocker/TPM/Secure Boot (admin) | `01_SystemReport.txt` |
| **Event logs** | System and Application in full (default: 7 days), errors/warnings only, additional logs (GPO, update, print, Entra, boot performance, network profile) | `Events_*.csv` |
| **Crashes** | Application crashes/hangs with faulting module, blue screens with stop code, Kernel-Power 41, minidump list | `Crashes_Applications.csv` |
| **Log** | Which steps ran, how long they took, what failed | `99_CollectionLog.txt` |

### Automatically detected issues (examples)

No restart for a long time · RAM almost full · low disk space · disk health · APIPA address / no gateway · failed DNS/internet tests · no domain network profile · broken secure channel · missing Entra PRT · devices with error code · unsigned drivers · old or failed updates · pending reboot · important services stopped · Defender real-time protection off · repeated application crashes · blue screens · unexpected restarts · worn battery

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `-TicketId` | prompt | Ticket number (becomes part of the file name) |
| `-Description` | prompt | Problem description |
| `-ProblemSince` | prompt | When the problem started |
| `-Days` | `7` | Event log period (1–90) |
| `-MaxEvents` | `5000` | Max. events per log |
| `-OutputRoot` | Desktop | Target folder, UNC share possible |
| `-TestHosts` | `www.microsoft.com`, `login.microsoftonline.com` | Hosts for DNS/HTTPS tests. Add your own servers |
| `-ExtraLogs` | see script | Additional logs (errors/warnings only) |
| `-Language` | `Auto` | Output language: `Auto` (Windows display language), `de` or `en` |
| `-CsvDelimiter` | list separator of the system | `;` on German, `,` on English systems, so Excel opens the files correctly |
| `-NoZip` | – | Folder only, no ZIP |
| `-Silent` | – | No prompts/output, returns the path (for RMM/Intune). Turned on automatically in non-interactive sessions (e.g. SYSTEM) |

Examples:

```powershell
# Normal, with prompts
.\Collect-SupportInfo.ps1

# Everything given, 14 days of events, English output
.\Collect-SupportInfo.ps1 -TicketId 4711 -Description "Outlook does not start" -ProblemSince "since Tuesday's update" -Days 14 -Language en

# Test your own servers
.\Collect-SupportInfo.ps1 -TestHosts 'fileserver01.corp.local','intranet.example.com','www.microsoft.com'

# Unattended via RMM / Intune / software distribution, central storage
.\Collect-SupportInfo.ps1 -Silent -OutputRoot '\\fileserver\support$\inbox'
```

Parameters also work through the launcher: `Start-SupportInfo.cmd -Days 14 -Language en`

## Analysis in 2nd level with AI

1. Unzip, read `00_Summary.txt`. The detected issues at the top already solve many cases.
2. For the AI: upload `00_Summary.txt` + `Events_Errors_Warnings.csv` (+ `01_SystemReport.txt` if needed).
3. Use the prompt template: **[docs/AI-Prompt.md](docs/AI-Prompt.md)**

## Privacy

The package contains personal data (user names, IP/MAC addresses, group memberships, event logs, installed software).

- Inform the user before collecting
- Transfer only through approved channels (ticket system, internal share)
- Upload only to AI tools **approved by your company**
- Delete after the ticket is closed
- If required, coordinate with your data protection officer / works council

## Requirements & notes

- Windows 10 / 11 (Windows Server 2016+ mostly works too), Windows PowerShell 5.1. PowerShell 7 works as well.
- **Without admin rights these are missing:** computer GPOs, BitLocker, TPM, Secure Boot, secure channel test, S.M.A.R.T., minidump list, partly the boot performance log
- **Execution policy:** the launcher uses `-ExecutionPolicy Bypass`. If your GPO enforces `AllSigned`, sign the script with your code-signing certificate.
- **Downloaded from the internet?** Unblock the files once: right-click → Properties → *Unblock*, or `Get-ChildItem | Unblock-File`
- **Running as admin from a mapped drive:** mapped drive letters are often not visible in the elevated session. Use the UNC path (`\\server\share\...`).
- The script is deliberately ASCII-only (no umlauts), so it runs correctly in PowerShell 5.1 regardless of the file encoding.
- Typical run time 1–3 minutes; the event logs and the driver list take the longest.

## Customizing

- **Your own checks:** add a new block `Invoke-Step 'Name' { ... }`, write output with `Add-ReportSection`, tables with `Export-Data`, problems with `Add-Finding`. Increase `$TotalSteps` at the top.
- **Texts / translations:** all output texts are in the `$Text` table at the top of the script (`Key = @('Deutsch', 'English')`). German CSV column names are in `$ColumnsDe`.
- **More logs:** extend `-ExtraLogs`, e.g. `'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational'`.
- **Ignored services:** adjust the `$ignore` regex in step 11.

## Repository structure

```
├─ Collect-SupportInfo.ps1   # the collection script
├─ Start-SupportInfo.cmd     # double-click launcher
├─ docs/
│  ├─ AI-Prompt.md           # prompt templates for 2nd level (English)
│  └─ KI-Prompt.md           # prompt templates for 2nd level (German)
├─ CHANGELOG.md
├─ .gitattributes            # CRLF for .ps1/.cmd
├─ .gitignore
├─ LICENSE
├─ README.md                 # English
└─ README.de.md              # German
```

## How this was built

Most of the script was written with the help of AI assistants. I defined the requirements, tested the result and reviewed parts of the code.

- **Tested by hand:** Windows 11
- **Automated tests:** none yet
- **Not tested:** production use

The ZIP file contains details about the PC, the user and the network. Check it before you share it with others or with an AI service.

## License

MIT, see [LICENSE](LICENSE).
