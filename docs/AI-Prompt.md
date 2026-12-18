# AI prompt template for 2nd-level support

🇩🇪 Deutsche Version: [KI-Prompt.md](KI-Prompt.md)

How to analyze a diagnostic package with an AI assistant (e.g. Claude or Copilot in your company tenant). File names below are for packages collected with `-Language en`.

## Which files to upload?

| Order | File | Why |
|---|---|---|
| 1 | `00_Summary.txt` | Key facts, detected issues, top errors, recent changes. Always include it |
| 2 | `Events_Errors_Warnings.csv` | Critical/error/warning events only. Compact and informative |
| 3 | `01_SystemReport.txt` | All details (network, GPO summary, devices, software, security) |
| as needed | `Events_AdditionalLogs.csv`, `Crashes_Applications.csv`, `Drivers.csv`, `Software_Installed.csv`, `GPResult.html` … | depending on the problem |

Only upload the full logs (`Events_System.csv`, `Events_Application.csv`) if the AI explicitly needs informational events. They are large.

> **Privacy:** the package contains personal data (user names, IP addresses, event logs). Only upload it to AI tools your company has approved for this.

## Prompt (copy and fill in the placeholders)

```text
You are an experienced Windows client administrator in 2nd-level support.
Attached is a diagnostic package from a Windows PC, created with the script
"Collect-SupportInfo.ps1". Start with 00_Summary.txt.

Problem reported by the user: <PROBLEM DESCRIPTION>
Since when: <POINT IN TIME>
What 1st-level support has already tried: <ACTIONS>
Environment: <e.g. AD domain + Intune, Microsoft 365, VPN client XY, proxy yes/no>

Tasks:
1. Name the 3 most likely causes. Back up each one with concrete evidence
   (file, event ID, source, timestamp).
2. Correlate timestamps: what happened shortly before and when the problem
   started (updates, software installations, drivers, blue screens, GPO errors)?
3. Suggest fixes, ordered from low to high effort/risk.
   Include matching PowerShell or CMD commands.
4. Tell me which information is missing and how I can get it.

Rules: do not invent facts. If the data does not show something, say so.
Clearly separate "supported by the data" from "assumption".
Ignore known harmless recurring messages (e.g. DCOM 10016, Kernel-Event-Tracing)
unless they match the time of the problem exactly.
```

## Short variants

**Event log only:**
```text
Analyze Events_Errors_Warnings.csv. Group the errors by cause, mark which ones
match "<POINT IN TIME>" and name the most likely cause of "<PROBLEM>".
```

**Comparing two PCs (one works, one does not):**
```text
Package A is from a working PC, package B from the PC with the problem "<PROBLEM>".
Compare GPOs, software, driver and update levels as well as network settings
and list the differences that could explain the problem.
```

**Package in German, answer in English:**
```text
The package was collected on a German Windows system, so file names, column
headers and event messages are in German. Answer in English.
```
