<#
.SYNOPSIS
    Collects diagnostic data from a Windows PC for 2nd-level support.
    Sammelt Diagnosedaten eines Windows-PCs fuer den 2nd-Level-Support.

.DESCRIPTION
    Run by 1st-level support (or the user) on the affected PC. The script collects
    system, network, Group Policy, device, driver, software, update, service,
    security and event log data, saves it as TXT/CSV/HTML in a folder and packs
    everything into one ZIP file.

    00_Summary.txt (German: 00_Zusammenfassung.txt) contains key facts,
    automatically detected issues and the most frequent errors. It is the
    starting point for 2nd-level support or for an AI-assisted analysis.

    The script also runs without administrator rights; computer GPOs, BitLocker,
    TPM, Secure Boot and minidumps are missing then.

    NO passwords, Wi-Fi keys, BitLocker recovery keys, browser data or process
    command lines are collected.

    Output language (German / English) follows the Windows display language and
    can be forced with -Language. Deutsche Beschreibung: siehe README.de.md.

.PARAMETER TicketId
    Ticket number. Used in the folder/ZIP name and in the summary.
.PARAMETER Description
    Short problem description from the user.
.PARAMETER ProblemSince
    When the problem started (free text, e.g. "since Monday 9 am").
.PARAMETER Days
    Event log period in days (default: 7).
.PARAMETER MaxEvents
    Maximum number of events per log (default: 5000).
.PARAMETER OutputRoot
    Target folder. Default: desktop of the running account. A UNC share works too.
.PARAMETER TestHosts
    Hosts for DNS and HTTPS tests. Add your own important servers here.
.PARAMETER ExtraLogs
    Additional event logs; only critical/error/warning events are exported.
.PARAMETER Language
    Output language: Auto (default, from the Windows display language), de or en.
.PARAMETER CsvDelimiter
    CSV delimiter. Default: list separator of the current culture
    (';' on German systems, ',' on English systems) so Excel opens the files correctly.
.PARAMETER NoZip
    Do not create a ZIP, only the folder.
.PARAMETER Silent
    No prompts, no console output (for RMM / software distribution).
    Returns the path of the ZIP or folder. Turned on automatically when the
    session is not interactive (e.g. running as SYSTEM).

.EXAMPLE
    .\Collect-SupportInfo.ps1
.EXAMPLE
    .\Collect-SupportInfo.ps1 -TicketId 4711 -Description "Outlook does not start" -Days 14
.EXAMPLE
    .\Collect-SupportInfo.ps1 -Silent -Language en -OutputRoot '\\fileserver\support$\inbox'
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [string]$TicketId,
    [string]$Description,
    [string]$ProblemSince,
    [ValidateRange(1, 90)]
    [int]$Days = 7,
    [ValidateRange(100, 100000)]
    [int]$MaxEvents = 5000,
    [string]$OutputRoot,
    [string[]]$TestHosts = @('www.microsoft.com', 'login.microsoftonline.com'),
    [string[]]$ExtraLogs = @(
        'Microsoft-Windows-GroupPolicy/Operational',
        'Microsoft-Windows-WindowsUpdateClient/Operational',
        'Microsoft-Windows-PrintService/Admin',
        'Microsoft-Windows-AAD/Operational',
        'Microsoft-Windows-Diagnostics-Performance/Operational',
        'Microsoft-Windows-NetworkProfile/Operational'
    ),
    [ValidateSet('Auto', 'de', 'en')]
    [string]$Language = 'Auto',
    [ValidateLength(1, 1)]
    [string]$CsvDelimiter,
    [switch]$NoZip,
    [switch]$Silent
)

# =============================================================================
# Localization
# Every entry: Key = @('Deutsch', 'English'). Keep this file ASCII-only
# (ae/oe/ue/ss instead of umlauts) so it works in PowerShell 5.1 regardless
# of the file encoding.
# =============================================================================
if ($Language -eq 'Auto') {
    $Language = if ((Get-UICulture).TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' }
}
$LangIndex = if ($Language -eq 'de') { 0 } else { 1 }

$Text = @{
    # --- Common --------------------------------------------------------------
    'Yes'                  = @('Ja', 'Yes')
    'No'                   = @('Nein', 'No')
    'On'                   = @('Aktiv', 'On')
    'Off'                  = @('Aus', 'Off')
    'None'                 = @('Keine.', 'None.')
    'NoData'               = @('(keine Daten)', '(no data)')
    'CollectError'         = @('FEHLER beim Sammeln: ', 'ERROR while collecting: ')
    'Activity'             = @('Support-Diagnose', 'Support Diagnostics')

    # --- Files ---------------------------------------------------------------
    'File.Summary'           = @('00_Zusammenfassung.txt', '00_Summary.txt')
    'File.Report'            = @('01_Systembericht.txt', '01_SystemReport.txt')
    'File.EventsErrWarn'     = @('Ereignisse_Fehler_Warnungen.csv', 'Events_Errors_Warnings.csv')
    'File.EventsSystem'      = @('Ereignisse_System.csv', 'Events_System.csv')
    'File.EventsApplication' = @('Ereignisse_Application.csv', 'Events_Application.csv')
    'File.EventsExtra'       = @('Ereignisse_Zusatzprotokolle.csv', 'Events_AdditionalLogs.csv')
    'File.Crashes'           = @('Abstuerze_Anwendungen.csv', 'Crashes_Applications.csv')
    'File.GPResultHtml'      = @('GPResult.html', 'GPResult.html')
    'File.GPResultTxt'       = @('GPResult_ausfuehrlich.txt', 'GPResult_verbose.txt')
    'File.Software'          = @('Software_Installiert.csv', 'Software_Installed.csv')
    'File.StoreApps'         = @('Software_Store_Apps.csv', 'Software_StoreApps.csv')
    'File.Hotfixes'          = @('Updates_Hotfixes.csv', 'Updates_Hotfixes.csv')
    'File.WUHistory'         = @('WindowsUpdate_Verlauf.csv', 'WindowsUpdate_History.csv')
    'File.Drivers'           = @('Treiber.csv', 'Drivers.csv')
    'File.KernelDrivers'     = @('Treiber_Kernel_Dienste.csv', 'Drivers_KernelServices.csv')
    'File.Devices'           = @('Geraete.csv', 'Devices.csv')
    'File.DeviceProblems'    = @('Geraete_Probleme.csv', 'Devices_Problems.csv')
    'File.Services'          = @('Dienste.csv', 'Services.csv')
    'File.Processes'         = @('Prozesse.csv', 'Processes.csv')
    'File.Startup'           = @('Autostart.csv', 'Startup.csv')
    'File.Connections'       = @('Netzwerk_Verbindungen.csv', 'Network_Connections.csv')
    'File.Battery'           = @('Akkubericht.html', 'BatteryReport.html')
    'File.Log'               = @('99_Sammelprotokoll.txt', '99_CollectionLog.txt')

    'Desc.Summary'           = @('Diese Datei - Einstieg mit Auffaelligkeiten', 'This file - starting point with detected issues')
    'Desc.Report'            = @('Alle Details als Text (System, Netzwerk, GPO, Geraete, Software, Sicherheit)', 'All details as text (system, network, GPO, devices, software, security)')
    'Desc.EventsErrWarn'     = @('Nur Kritisch/Fehler/Warnung aus System + Application (fuer KI zuerst)', 'Only critical/error/warning from System + Application (give this to an AI first)')
    'Desc.EventsSystem'      = @('Ereignisprotokoll System, alle Ebenen', 'System event log, all levels')
    'Desc.EventsApplication' = @('Ereignisprotokoll Anwendung, alle Ebenen', 'Application event log, all levels')
    'Desc.EventsExtra'       = @('Fehler/Warnungen aus GPO-, Update-, Druck-, Entra-, Boot-Protokollen', 'Errors/warnings from GPO, update, print, Entra and boot logs')
    'Desc.Crashes'           = @('Programmabstuerze und -haenger', 'Application crashes and hangs')
    'Desc.GPResultHtml'      = @('Gruppenrichtlinien-Ergebnis (im Browser oeffnen)', 'Group Policy result (open in a browser)')
    'Desc.GPResultTxt'       = @('Gruppenrichtlinien ausfuehrlich als Text', 'Group Policy result, verbose text')
    'Desc.Software'          = @('Installierte Programme (Registry)', 'Installed programs (registry)')
    'Desc.StoreApps'         = @('Store-/Appx-Apps des Benutzers', 'Store/Appx apps of the user')
    'Desc.Hotfixes'          = @('Installierte Windows-Updates (KB)', 'Installed Windows updates (KB)')
    'Desc.WUHistory'         = @('Windows-Update-Verlauf inkl. Fehlercodes', 'Windows Update history incl. error codes')
    'Desc.Drivers'           = @('Alle Geraetetreiber mit Version und Datum', 'All device drivers with version and date')
    'Desc.KernelDrivers'     = @('Kernel-/Systemtreiber und ihr Status', 'Kernel/system drivers and their state')
    'Desc.Devices'           = @('Alle Geraete aus dem Geraete-Manager', 'All devices from Device Manager')
    'Desc.DeviceProblems'    = @('Geraete mit Fehlercode', 'Devices with an error code')
    'Desc.Services'          = @('Alle Dienste mit Status und Starttyp', 'All services with state and start type')
    'Desc.Processes'         = @('Laufende Prozesse mit RAM/CPU', 'Running processes with RAM/CPU')
    'Desc.Startup'           = @('Autostart-Eintraege', 'Startup entries')
    'Desc.Connections'       = @('Offene TCP-Verbindungen mit Prozess', 'Open TCP connections with process')
    'Desc.Battery'           = @('Akkubericht (powercfg)', 'Battery report (powercfg)')
    'Desc.Log'               = @('Protokoll der Datensammlung (was lief, was nicht)', 'Collection log (what ran, what failed)')

    # --- Console -------------------------------------------------------------
    'Banner.Title'         = @('Support-Diagnose  -  Datensammlung fuer den 2nd Level', 'Support Diagnostics  -  data collection for 2nd-level support')
    'Banner.Version'       = @('Version {0}', 'Version {0}')
    'Banner.NoAdmin1'      = @('Hinweis: Ohne Administratorrechte gestartet. Computer-GPOs,', 'Note: running without administrator rights. Computer GPOs,')
    'Banner.NoAdmin2'      = @('BitLocker, TPM und Secure Boot werden nicht erfasst.', 'BitLocker, TPM and Secure Boot will not be collected.')
    'Banner.Collecting'    = @('Daten werden gesammelt, das dauert 1-3 Minuten ...', 'Collecting data, this takes 1-3 minutes ...')
    'Prompt.Ticket'        = @('Ticketnummer (optional, Enter = ueberspringen)', 'Ticket number (optional, Enter = skip)')
    'Prompt.Description'   = @('Was ist das Problem? (kurz, optional)', 'What is the problem? (short, optional)')
    'Prompt.Since'         = @('Seit wann besteht das Problem? (optional)', 'Since when does the problem occur? (optional)')
    'Done.Title'           = @('FERTIG', 'DONE')
    'Done.Attach'          = @('Bitte diese Datei an das Ticket haengen bzw. an den 2nd Level senden:', 'Please attach this file to the ticket or send it to 2nd-level support:')
    'Done.Findings'        = @('{0} Auffaelligkeit(en) erkannt - Details in {1}:', '{0} issue(s) detected - details in {1}:')
    'Done.PressEnter'      = @('Enter druecken zum Beenden', 'Press Enter to exit')

    # --- Log -----------------------------------------------------------------
    'Log.Start'            = @('Support-Diagnose {0} gestartet. Konto: {1}, Admin: {2}, Sprache: {3}, Ziel: {4}', 'Support Diagnostics {0} started. Account: {1}, admin: {2}, language: {3}, target: {4}')
    'Log.Finding'          = @('Auffaellig: {0}', 'Finding: {0}')
    'Log.NoData'           = @('{0}: keine Daten', '{0}: no data')
    'Log.StepOk'           = @('OK     {0} ({1:N1} s)', 'OK     {0} ({1:N1} s)')
    'Log.StepFailed'       = @('FEHLER {0}: {1}', 'ERROR  {0}: {1}')
    'Log.Finished'         = @('Datensammlung abgeschlossen in {0:N0} Sekunden. Auffaelligkeiten: {1}', 'Data collection finished in {0:N0} seconds. Issues found: {1}')
    'Log.Zip'              = @('Erstelle ZIP-Archiv ...', 'Creating ZIP archive ...')
    'Log.ZipFailed'        = @('ZIP konnte nicht erstellt werden: {0}', 'Could not create ZIP: {0}')
    'Log.OutputFallback'   = @('Zielordner nicht beschreibbar, weiche aus auf {0}', 'Target folder not writable, falling back to {0}')

    # --- Report header -------------------------------------------------------
    'Report.Title'         = @('SYSTEMBERICHT - Support-Diagnose', 'SYSTEM REPORT - Support Diagnostics')
    'Report.Computer'      = @('Computer : {0}', 'Computer : {0}')
    'Report.Created'       = @('Erstellt : {0}', 'Created  : {0}')
    'Report.Account'       = @('Konto    : {0} (Admin: {1})', 'Account  : {0} (admin: {1})')

    # --- 1. System -----------------------------------------------------------
    'Step.System'          = @('Systeminformationen', 'System information')
    'Info.Computer'        = @('Computername', 'Computer name')
    'Info.RunAs'           = @('Skript ausgefuehrt als', 'Script run as')
    'Info.ConsoleUser'     = @('An Konsole angemeldet', 'Console user')
    'Info.Domain'          = @('Domaene/Arbeitsgruppe', 'Domain/workgroup')
    'Info.LogonServer'     = @('Anmeldeserver', 'Logon server')
    'Info.Session'         = @('Sitzungstyp', 'Session type')
    'Info.Manufacturer'    = @('Hersteller', 'Manufacturer')
    'Info.Model'           = @('Modell', 'Model')
    'Info.Serial'          = @('Seriennummer', 'Serial number')
    'Info.Bios'            = @('BIOS', 'BIOS')
    'Info.OS'              = @('Betriebssystem', 'Operating system')
    'Info.Build'           = @('Version / Build', 'Version / build')
    'Info.Arch'            = @('Architektur', 'Architecture')
    'Info.Installed'       = @('Installiert am', 'Installed on')
    'Info.LastBoot'        = @('Letzter Neustart', 'Last boot')
    'Info.Uptime'          = @('Laufzeit seit Neustart', 'Uptime')
    'Info.FastBoot'        = @('Schnellstart (Fast Boot)', 'Fast Startup')
    'Info.Cpu'             = @('Prozessor', 'Processor')
    'Info.Gpu'             = @('Grafikkarte', 'Graphics')
    'Val.Gpu'              = @('{0} (Treiber {1} vom {2})', '{0} (driver {1} from {2})')
    'Info.CpuLoad'         = @('CPU-Last aktuell', 'Current CPU load')
    'Info.Ram'             = @('Arbeitsspeicher', 'Memory')
    'Info.TimeZone'        = @('Zeitzone', 'Time zone')
    'Info.Language'        = @('Sprache', 'Language')
    'Info.PowerShell'      = @('PowerShell', 'PowerShell')
    'Info.Admin'           = @('Adminrechte', 'Admin rights')
    'Val.Domain'           = @('{0} (Domaene)', '{0} (domain)')
    'Val.Workgroup'        = @('{0} (Arbeitsgruppe)', '{0} (workgroup)')
    'Val.Bios'             = @('{0} vom {1}', '{0} from {1}')
    'Val.Cpu'              = @('{0} ({1} Kerne / {2} Threads)', '{0} ({1} cores / {2} threads)')
    'Val.Uptime'           = @('{0} Tage, {1} Std, {2} Min', '{0} days, {1} h, {2} min')
    'Val.Ram'              = @('{0} GB gesamt, {1} GB frei', '{0} GB total, {1} GB free')
    'Val.Language'         = @('{0} (Anzeige: {1})', '{0} (display: {1})')
    'Sec.PowerPlan'        = @('Energieplan', 'Power plan')
    'Sec.Sessions'         = @('Angemeldete Sitzungen (quser)', 'Logged-on sessions (quser)')
    'F.Uptime'             = @('Letzter Neustart vor {0} Tagen - Neustart empfohlen. (Bei aktivem Schnellstart zaehlt Herunterfahren nicht als Neustart.)', 'Last restart {0} days ago - restart recommended. (With Fast Startup enabled, a shutdown does not count as a restart.)')
    'F.LowRam'             = @('Arbeitsspeicher fast voll: nur {0} GB von {1} GB frei.', 'Memory almost full: only {0} GB of {1} GB free.')
    'F.UserMismatch'       = @('Skript lief als {0}, an der Konsole angemeldet ist {1}. Benutzerdaten (Benutzer-GPOs, HKCU-Software, Netzlaufwerke, Proxy) beziehen sich auf {0}.', 'Script ran as {0}, but {1} is logged on at the console. User data (user GPOs, HKCU software, mapped drives, proxy) refers to {0}.')

    # --- 2. Disks ------------------------------------------------------------
    'Step.Disks'           = @('Datentraeger', 'Disks')
    'Sec.Volumes'          = @('Laufwerke (logisch)', 'Volumes (logical)')
    'Sec.PhysicalDisks'    = @('Festplatten (physisch)', 'Physical disks')
    'F.LowDisk'            = @('Wenig Speicherplatz auf {0}: {1} GB frei ({2} %).', 'Low disk space on {0}: {1} GB free ({2} %).')
    'F.DiskHealth'         = @('Festplatte meldet Zustand "{0}": {1}', 'Disk reports health status "{0}": {1}')
    'F.Smart'              = @('S.M.A.R.T. sagt Festplattenausfall voraus: {0}', 'S.M.A.R.T. predicts disk failure: {0}')

    # --- 3. Network configuration --------------------------------------------
    'Step.NetConfig'       = @('Netzwerk-Konfiguration', 'Network configuration')
    'Sec.Adapters'         = @('Netzwerkadapter', 'Network adapters')
    'Sec.NetProfiles'      = @('Netzwerkprofile (Domaene/Privat/Oeffentlich)', 'Network profiles (domain/private/public)')
    'Sec.DnsServers'       = @('DNS-Server je Adapter', 'DNS servers per adapter')
    'Sec.DnsSuffix'        = @('DNS-Suffixe', 'DNS suffixes')
    'Sec.Routes'           = @('Routing-Tabelle', 'Routing table')
    'Sec.ProxySystem'      = @('Proxy (WinHTTP / System)', 'Proxy (WinHTTP / system)')
    'Sec.ProxyUser'        = @('Proxy (Benutzer / Internetoptionen)', 'Proxy (user / Internet Options)')
    'Sec.Wlan'             = @('WLAN', 'Wi-Fi')
    'Sec.Vpn'              = @('VPN-Verbindungen', 'VPN connections')
    'Sec.NetUse'           = @('Netzlaufwerke (net use)', 'Mapped drives (net use)')
    'Sec.Firewall'         = @('Firewall-Profile', 'Firewall profiles')
    'Sec.Hosts'            = @('hosts-Datei (ohne Kommentare)', 'hosts file (without comments)')
    'F.FirewallOff'        = @('Windows-Firewall-Profil "{0}" ist deaktiviert (ggf. durch Fremd-Firewall gewollt).', 'Windows Firewall profile "{0}" is disabled (may be intended if a third-party firewall is used).')
    'F.NoDomainProfile'    = @('Kein Netzwerkprofil "Domaene" aktiv (ausserhalb Firmennetz, VPN getrennt oder NLA-Problem).', 'No "Domain" network profile active (outside the corporate network, VPN disconnected or NLA problem).')

    # --- 4. Network tests ----------------------------------------------------
    'Step.NetTests'        = @('Netzwerk-Tests', 'Network tests')
    'Net.Failed'           = @('FEHLER', 'FAILED')
    'Net.PingGw'           = @('Ping Standardgateway', 'Ping default gateway')
    'Net.PingGwNote'       = @('Manche Router beantworten keinen Ping', 'Some routers do not answer ping')
    'Net.DnsServer'        = @('DNS-Abfrage ueber Server', 'DNS query via server')
    'Net.DnsServerNote'    = @('Abfrage: {0}', 'Query: {0}')
    'Net.DcSrv'            = @('DNS: Domaenencontroller finden (SRV)', 'DNS: locate domain controller (SRV)')
    'Net.DcSrvNote'        = @('Ausserhalb Firmennetz ohne VPN normal', 'Normal outside the corporate network without VPN')
    'Net.Ldap'             = @('Anmeldeserver erreichbar (LDAP 389)', 'Logon server reachable (LDAP 389)')
    'Net.DnsSystem'        = @('DNS-Aufloesung (System)', 'DNS resolution (system)')
    'Net.Tcp443'           = @('TCP 443 direkt', 'TCP 443 direct')
    'Net.Tcp443Note'       = @('Bei Proxy-Pflicht evtl. normal', 'May be normal if a proxy is required')
    'Net.Http'             = @('Internet (HTTP)', 'Internet (HTTP)')
    'Net.HttpNote'         = @('ueber Systemproxy', 'via system proxy')
    'Net.HttpUnexpected'   = @('Unerwartete Antwort (Captive Portal / Proxy-Anmeldung?)', 'Unexpected response (captive portal / proxy sign-in?)')
    'F.Apipa'              = @('Adapter "{0}" hat eine APIPA-Adresse ({1}) - kein DHCP-Server erreicht.', 'Adapter "{0}" has an APIPA address ({1}) - no DHCP server reached.')
    'F.NoGateway'          = @('Kein aktiver Netzwerkadapter mit Standardgateway (kein Netzwerk - Kabel/WLAN/DHCP pruefen).', 'No active network adapter with a default gateway (no network - check cable/Wi-Fi/DHCP).')
    'F.NetTest'            = @('Netzwerktest fehlgeschlagen: {0} -> {1}. {2}', 'Network test failed: {0} -> {1}. {2}')

    # --- 5. Domain / sign-in / time ------------------------------------------
    'Step.Domain'          = @('Domaene, Anmeldung und Zeit', 'Domain, sign-in and time')
    'Sec.Dsreg'            = @('Geraeteregistrierung Entra ID / AD (dsregcmd /status)', 'Device registration Entra ID / AD (dsregcmd /status)')
    'Sec.Nltest'           = @('Domaenencontroller-Suche (nltest)', 'Domain controller lookup (nltest)')
    'Sec.SecureChannel'    = @('Secure Channel zur Domaene', 'Secure channel to the domain')
    'Val.ScUnknown'        = @('Nicht pruefbar (Domaenencontroller nicht erreichbar?)', 'Could not be tested (domain controller unreachable?)')
    'Val.ScBroken'         = @('DEFEKT', 'BROKEN')
    'Sec.Whoami'           = @('Benutzer, Gruppen und Rechte (whoami /all)', 'User, groups and privileges (whoami /all)')
    'Sec.Time'             = @('Uhrzeit und Zeitsynchronisation', 'Time and time synchronization')
    'Val.LocalTime'        = @('Lokale Zeit: {0}', 'Local time: {0}')
    'F.NoPrt'              = @('Entra ID: Geraet ist verbunden, aber es gibt kein gueltiges Primary Refresh Token (PRT) - SSO-/Anmeldeprobleme (Outlook, Teams, OneDrive) moeglich.', 'Entra ID: device is joined but has no valid Primary Refresh Token (PRT) - SSO/sign-in problems (Outlook, Teams, OneDrive) likely.')
    'F.SecureChannel'      = @('Vertrauensstellung (Secure Channel) zwischen PC und Domaene ist defekt.', 'Trust relationship (secure channel) between PC and domain is broken.')

    # --- 6. Group Policy -----------------------------------------------------
    'Step.Gpo'             = @('Gruppenrichtlinien', 'Group Policy')
    'Sec.GpoAll'           = @('Gruppenrichtlinien - Uebersicht (gpresult /r)', 'Group Policy - summary (gpresult /r)')
    'Sec.GpoUser'          = @('Gruppenrichtlinien - Uebersicht nur Benutzer (gpresult /r /scope user)', 'Group Policy - user summary only (gpresult /r /scope user)')
    'Log.GpoHtmlFailed'    = @('GPResult.html konnte nicht erstellt werden.', 'GPResult.html could not be created.')

    # --- 7. Devices ----------------------------------------------------------
    'Step.Devices'         = @('Geraete und Peripherie', 'Devices and peripherals')
    'Dev.ErrorCode'        = @('Fehlercode {0}', 'Error code {0}')
    'Sec.DeviceProblems'   = @('Geraete mit Problemen (Geraete-Manager)', 'Devices with problems (Device Manager)')
    'Val.NoDeviceProblems' = @('Keine Geraete mit Fehlern.', 'No devices with errors.')
    'Sec.Peripherals'      = @('Angeschlossene Peripherie (Auswahl)', 'Connected peripherals (selection)')
    'Sec.Graphics'         = @('Grafikkarten', 'Graphics adapters')
    'Sec.Monitors'         = @('Monitore', 'Monitors')
    'Sec.Audio'            = @('Audiogeraete', 'Audio devices')
    'Sec.Printers'         = @('Drucker', 'Printers')
    'Val.DefaultPrinter'   = @('Standarddrucker: {0}', 'Default printer: {0}')
    'Sec.Battery'          = @('Akku', 'Battery')
    'Val.BatteryUnknown'   = @('nicht ermittelbar', 'unknown')
    'Val.BatteryHealth'    = @('{0} % der Originalkapazitaet', '{0} % of design capacity')
    'F.Device'             = @('Geraet mit Fehler: {0} - {1} (Code {2})', 'Device with error: {0} - {1} (code {2})')
    'F.DeviceMore'         = @('... und {0} weitere Geraete mit Fehlern (siehe {1}).', '... and {0} more devices with errors (see {1}).')
    'F.Battery'            = @('Akku verschlissen: nur noch {0} % der Originalkapazitaet.', 'Battery worn: only {0} % of design capacity left.')

    # --- 8. Drivers ----------------------------------------------------------
    'Step.Drivers'         = @('Treiber', 'Drivers')
    'Sec.ThirdPartyDrv'    = @('Treiber von Drittherstellern ({0} von {1})', 'Third-party drivers ({0} of {1})')
    'F.Unsigned'           = @('Unsignierter Treiber: {0} ({1})', 'Unsigned driver: {0} ({1})')

    # --- 9. Software ---------------------------------------------------------
    'Step.Software'        = @('Installierte Software', 'Installed software')
    'Scope.Machine64'      = @('Computer (64-Bit)', 'Machine (64-bit)')
    'Scope.Machine32'      = @('Computer (32-Bit)', 'Machine (32-bit)')
    'Scope.User'           = @('Benutzer', 'User')
    'Sec.Software'         = @('Installierte Software ({0} Eintraege)', 'Installed software ({0} entries)')
    'Sec.Office'           = @('Microsoft 365 / Office (Click-to-Run)', 'Microsoft 365 / Office (Click-to-Run)')

    # --- 10. Updates ---------------------------------------------------------
    'Step.Updates'         = @('Updates und Neustartstatus', 'Updates and pending reboot')
    'WU.0'                 = @('Nicht gestartet', 'Not started')
    'WU.1'                 = @('In Bearbeitung', 'In progress')
    'WU.2'                 = @('Erfolgreich', 'Succeeded')
    'WU.3'                 = @('Erfolgreich mit Fehlern', 'Succeeded with errors')
    'WU.4'                 = @('Fehlgeschlagen', 'Failed')
    'WU.5'                 = @('Abgebrochen', 'Aborted')
    'Log.WuHistory'        = @('Windows-Update-Verlauf nicht lesbar: {0}', 'Windows Update history not readable: {0}')
    'Reboot.Cbs'           = @('Windows-Komponenten (CBS)', 'Windows components (CBS)')
    'Reboot.WU'            = @('Windows Update', 'Windows Update')
    'Reboot.Pfro'          = @('Ausstehende Dateioperationen', 'Pending file rename operations')
    'Sec.RebootPending'    = @('Neustart ausstehend?', 'Reboot pending?')
    'Val.RebootYes'        = @('JA: {0}', 'YES: {0}')
    'Sec.Hotfixes'         = @('Zuletzt installierte Updates (Hotfixes)', 'Recently installed updates (hotfixes)')
    'Sec.WUHistory'        = @('Windows-Update-Verlauf (letzte 40)', 'Windows Update history (last 40)')
    'F.UpdateOld'          = @('Letztes Windows-Update vor {0} Tagen installiert ({1}).', 'Last Windows update installed {0} days ago ({1}).')
    'F.WuFailed'           = @('{0} fehlgeschlagene Windows-Updates in 30 Tagen: {1}', '{0} failed Windows updates in the last 30 days: {1}')
    'F.Reboot'             = @('Neustart ausstehend: {0}', 'Reboot pending: {0}')

    # --- 11. Services / processes --------------------------------------------
    'Step.Services'        = @('Dienste, Prozesse und Autostart', 'Services, processes and startup')
    'Sec.StoppedAuto'      = @('Automatisch startende Dienste, die NICHT laufen', 'Automatic services that are NOT running')
    'Sec.TopRam'           = @('Prozesse - Top 20 nach Arbeitsspeicher', 'Processes - top 20 by memory')
    'Sec.TopCpu'           = @('Prozesse - Top 20 nach CPU-Zeit (seit Prozessstart)', 'Processes - top 20 by CPU time (since process start)')
    'Sec.Startup'          = @('Autostart-Programme', 'Startup programs')
    'F.Service'            = @('Wichtiger Dienst laeuft nicht: {0} ({1}), Starttyp: {2}', 'Important service not running: {0} ({1}), start type: {2}')

    # --- 12. Security --------------------------------------------------------
    'Step.Security'        = @('Sicherheit', 'Security')
    'Val.DefenderNA'       = @('Status nicht abrufbar (evtl. Fremd-Virenschutz aktiv).', 'Status not available (third-party antivirus active?).')
    'Sec.AvProducts'       = @('Registrierte Virenschutzprodukte (Sicherheitscenter)', 'Registered antivirus products (Security Center)')
    'Sec.Uac'              = @('Benutzerkontensteuerung (UAC)', 'User Account Control (UAC)')
    'Sec.LocalAdmins'      = @('Lokale Administratoren', 'Local administrators')
    'Val.SecureBootOn'     = @('Aktiv', 'Enabled')
    'Val.SecureBootOff'    = @('Inaktiv', 'Disabled')
    'Val.SecureBootNA'     = @('Nicht unterstuetzt oder Legacy-BIOS', 'Not supported or legacy BIOS')
    'Val.AdminOnly'        = @('Nur mit Administratorrechten abrufbar.', 'Requires administrator rights.')
    'F.DefenderRtp'        = @('Microsoft Defender: Echtzeitschutz ist AUS.', 'Microsoft Defender: real-time protection is OFF.')
    'F.DefenderSig'        = @('Microsoft Defender: Signaturen sind {0} Tage alt.', 'Microsoft Defender: signatures are {0} days old.')

    # --- 13./14. Event logs --------------------------------------------------
    'Step.Events'          = @('Ereignisprotokolle System/Application ({0} Tage)', 'Event logs System/Application ({0} days)')
    'Step.ExtraLogs'       = @('Zusatzprotokolle', 'Additional logs')
    'Lvl.1'                = @('Kritisch', 'Critical')
    'Lvl.2'                = @('Fehler', 'Error')
    'Lvl.3'                = @('Warnung', 'Warning')
    'Lvl.4'                = @('Information', 'Information')
    'Lvl.5'                = @('Ausfuehrlich', 'Verbose')
    'Evt.NoMessage'        = @('(Kein Meldungstext verfuegbar) Daten: ', '(No message text available) Data: ')
    'Log.ReadingLog'       = @('Lese Ereignisprotokoll {0} ...', 'Reading event log {0} ...')
    'Log.EventLimit'       = @('{0}: Limit von {1} Ereignissen erreicht - aeltere Eintraege fehlen (Parameter -MaxEvents).', '{0}: limit of {1} events reached - older entries are missing (parameter -MaxEvents).')
    'Log.ExtraCount'       = @('{0}: {1} Fehler/Warnungen', '{0}: {1} errors/warnings')
    'Log.ExtraFailed'      = @('{0}: nicht lesbar ({1})', '{0}: not readable ({1})')
    'Sec.TopErrors'        = @('Haeufigste Fehler (System + Application, letzte {0} Tage)', 'Most frequent errors (System + Application, last {0} days)')

    # --- 15. Crashes ---------------------------------------------------------
    'Step.Crashes'         = @('Abstuerze und Haenger', 'Crashes and hangs')
    'Crash.Crash'          = @('Absturz', 'Crash')
    'Crash.Hang'           = @('Haenger (keine Rueckmeldung)', 'Hang (not responding)')
    'Crash.Line'           = @('{0}: {1} - {2}x, zuletzt {3}{4}', '{0}: {1} - {2}x, last {3}{4}')
    'Crash.Module'         = @(', fehlerhaftes Modul: {0}', ', faulting module: {0}')
    'Crash.Bsod'           = @('Bluescreen am {0}: Stoppcode {1}', 'Blue screen on {0}: stop code {1}')
    'Crash.KP41'           = @('Unerwarteter Neustart/Stromverlust (Kernel-Power 41): {0}x, zuletzt {1}', 'Unexpected restart/power loss (Kernel-Power 41): {0}x, last {1}')
    'Crash.6008'           = @('Unerwartetes Herunterfahren (EventLog 6008): {0}x, zuletzt {1}', 'Unexpected shutdown (EventLog 6008): {0}x, last {1}')
    'Sec.Crashes'          = @('Abstuerze, Haenger und Bluescreens (letzte {0} Tage)', 'Crashes, hangs and blue screens (last {0} days)')
    'Val.NoCrashes'        = @('Keine Abstuerze, Haenger oder Bluescreens gefunden.', 'No crashes, hangs or blue screens found.')
    'Val.Minidumps'        = @('Minidumps (nicht im Paket enthalten):', 'Minidumps (not included in the package):')

    # --- Summary -------------------------------------------------------------
    'Sum.Title'            = @(' SUPPORT-DIAGNOSE  |  {0}  |  {1}', ' SUPPORT DIAGNOSTICS  |  {0}  |  {1}')
    'Sum.Ticket'           = @('Ticket                  : {0}', 'Ticket                  : {0}')
    'Sum.Problem'          = @('Problem laut Anwender   : {0}', 'Problem (per user)      : {0}')
    'Sum.Since'            = @('Problem besteht seit    : {0}', 'Problem since           : {0}')
    'Sum.Account'          = @('Erfasst mit Konto       : {0} (Admin: {1})', 'Collected with account  : {0} (admin: {1})')
    'Sum.Period'           = @('Zeitraum Ereignisse     : letzte {0} Tage (ab {1})', 'Event period            : last {0} days (from {1})')
    'Sum.Version'          = @('Skriptversion           : {0}', 'Script version          : {0}')
    'Sum.Hint1'            = @('Hinweis zur Auswertung: Zuerst diese Datei lesen, dann {0}', 'How to analyze: read this file first, then {0}')
    'Sum.Hint2'            = @('und {0}. Zeitpunkte von Fehlern mit "Problem besteht seit" abgleichen.', 'and {0}. Compare error timestamps with "Problem since".')
    'Sum.KeyFacts'         = @('--- ECKDATEN ', '--- KEY FACTS ')
    'Sum.NotCollected'     = @('(nicht erfasst)', '(not collected)')
    'Sum.Findings'         = @('--- AUTOMATISCH ERKANNTE AUFFAELLIGKEITEN ', '--- AUTOMATICALLY DETECTED ISSUES ')
    'Sum.NoFindings'       = @(' Keine automatischen Auffaelligkeiten erkannt (das heisst nicht, dass alles in Ordnung ist).', ' No issues detected automatically (this does not mean everything is fine).')
    'Sum.NetTests'         = @('--- NETZWERK-TESTS ', '--- NETWORK TESTS ')
    'Sum.Crashes'          = @('--- ABSTUERZE / HAENGER / BLUESCREENS (letzte {0} Tage) ', '--- CRASHES / HANGS / BLUE SCREENS (last {0} days) ')
    'Sum.NoneFound'        = @(' Keine gefunden.', ' None found.')
    'Sum.Events'           = @('--- EREIGNISPROTOKOLL (letzte {0} Tage) ', '--- EVENT LOG (last {0} days) ')
    'Sum.EventCounts'      = @(' Kritisch: {0}   Fehler: {1}   Warnungen: {2}   Ereignisse gesamt: {3}', ' Critical: {0}   Errors: {1}   Warnings: {2}   Total events: {3}')
    'Sum.TopErrors'        = @(' Haeufigste Fehler:', ' Most frequent errors:')
    'Sum.Changes'          = @('--- AENDERUNGEN DER LETZTEN {0} TAGE ', '--- CHANGES IN THE LAST {0} DAYS ')
    'Sum.NewSoftware'      = @(' Neu installierte / aktualisierte Software:', ' Newly installed / updated software:')
    'Sum.WindowsUpdates'   = @(' Windows-Updates:', ' Windows updates:')
    'Sum.NoneLower'        = @('  keine', '  none')
    'Sum.StoppedAuto'      = @('--- AUTOMATISCHE DIENSTE, DIE NICHT LAUFEN (kann normal sein) ', '--- AUTOMATIC SERVICES NOT RUNNING (may be normal) ')
    'Sum.FailedSteps'      = @('--- NICHT ODER UNVOLLSTAENDIG ERFASST ', '--- NOT OR NOT FULLY COLLECTED ')
    'Sum.Files'            = @('--- DATEIEN IN DIESEM PAKET ', '--- FILES IN THIS PACKAGE ')
    'Sum.Privacy1'         = @('Datenschutz: Dieses Paket enthaelt personenbezogene Daten (Benutzernamen, IP-Adressen,', 'Privacy: this package contains personal data (user names, IP addresses,')
    'Sum.Privacy2'         = @('Ereignisprotokolle). Nur ueber freigegebene Kanaele und freigegebene KI-Werkzeuge weitergeben', 'event logs). Share it only through approved channels and approved AI tools')
    'Sum.Privacy3'         = @('und nach Abschluss des Tickets loeschen.', 'and delete it when the ticket is closed.')
}

# German column names for CSV files and report tables. Internally all objects
# use the English property names on the left.
$ColumnsDe = @{
    Time = 'Zeit'; Log = 'Protokoll'; Level = 'Ebene'; LevelNo = 'EbeneNr'; EventId = 'EreignisID'; Source = 'Quelle'; Message = 'Meldung'
    Drive = 'Laufwerk'; Label = 'Bezeichnung'; FileSystem = 'Dateisystem'; SizeGB = 'GroesseGB'; FreeGB = 'FreiGB'; FreePercent = 'FreiProzent'
    MediaType = 'Typ'; Health = 'Zustand'; State = 'Status'
    LocalAddress = 'LokaleAdresse'; LocalPort = 'LokalerPort'; RemoteAddress = 'RemoteAdresse'; Process = 'Prozess'
    Target = 'Ziel'; Result = 'Ergebnis'; Note = 'Hinweis'
    Class = 'Klasse'; Manufacturer = 'Hersteller'; ErrorCode = 'Fehlercode'; ErrorText = 'Fehlertext'; Present = 'Vorhanden'; DeviceId = 'GeraeteID'
    DriverVersion = 'Treiberversion'; DriverDate = 'Treiberdatum'; Resolution = 'Aufloesung'
    Model = 'Modell'; SerialNumber = 'Seriennummer'; Year = 'Baujahr'; Charge = 'Ladestand'
    Device = 'Geraet'; Provider = 'Anbieter'; Date = 'Datum'; InfFile = 'InfDatei'; Signed = 'Signiert'
    Publisher = 'Hersteller'; InstallDate = 'InstalliertAm'; Scope = 'Bereich'; Path = 'Pfad'
    Type = 'Typ'; InstalledOn = 'InstalliertAm'; InstalledBy = 'Durch'; Title = 'Titel'
    DisplayName = 'Anzeigename'; StartMode = 'Starttyp'; DelayedStart = 'VerzoegerterStart'; Account = 'Konto'
    CPU_Sec = 'CPU_Sek'; Started = 'Gestartet'; Command = 'Befehl'; Location = 'Ort'; User = 'Benutzer'
    Product = 'Produkt'; Timestamp = 'Zeitstempel'; Count = 'Anzahl'; Last = 'Zuletzt'
    Kind = 'Art'; Application = 'Anwendung'; Module = 'Modul'; ExceptionCode = 'Ausnahmecode'; File = 'Datei'
}

# Returns a localized string; extra arguments are inserted with -f.
function L {
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(ValueFromRemainingArguments)][object[]]$FormatArgs
    )
    $entry = $Text[$Key]
    if (-not $entry) { return "[$Key]" }
    $s = $entry[$LangIndex]
    if ($PSBoundParameters.ContainsKey('FormatArgs')) { return ($s -f $FormatArgs) }
    return $s
}

# =============================================================================
# Initialization
# =============================================================================
$ScriptVersion = '1.1.0'
$ScriptStart   = Get-Date
$ErrorActionPreference = 'Continue'

# Without an interactive desktop (SYSTEM, scheduled task, RMM) Read-Host would hang
if (-not $Silent -and -not [Environment]::UserInteractive) { $Silent = [switch]$true }
if ($Silent) { $ProgressPreference = 'SilentlyContinue' }

if (-not $CsvDelimiter) { $CsvDelimiter = (Get-Culture).TextInfo.ListSeparator }
if (-not $CsvDelimiter -or $CsvDelimiter.Length -ne 1) { $CsvDelimiter = ';' }
# Excel needs a BOM to detect UTF-8; PowerShell 7 writes none with 'UTF8'
$CsvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

$IsAdmin   = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$RunAs     = '{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME
$StartTime = $ScriptStart.AddDays(-$Days)
$AdminText = if ($IsAdmin) { L 'Yes' } else { L 'No' }

$F = @{}
foreach ($k in @($Text.Keys | Where-Object { $_ -like 'File.*' })) { $F[$k.Substring(5)] = L $k }

if (-not $OutputRoot) { $OutputRoot = [Environment]::GetFolderPath('Desktop') }
if (-not $OutputRoot -or -not (Test-Path -LiteralPath $OutputRoot)) { $OutputRoot = $env:TEMP }

if (-not $Silent) {
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor Cyan
    Write-Host ('   ' + (L 'Banner.Title'))                                     -ForegroundColor Cyan
    Write-Host ('   ' + (L 'Banner.Version' $ScriptVersion))                    -ForegroundColor Cyan
    Write-Host '  ============================================================' -ForegroundColor Cyan
    if (-not $IsAdmin) {
        Write-Host ('  ' + (L 'Banner.NoAdmin1')) -ForegroundColor Yellow
        Write-Host ('  ' + (L 'Banner.NoAdmin2')) -ForegroundColor Yellow
    }
    Write-Host ''
    if (-not $TicketId)     { $TicketId     = Read-Host ('  ' + (L 'Prompt.Ticket')) }
    if (-not $Description)  { $Description  = Read-Host ('  ' + (L 'Prompt.Description')) }
    if (-not $ProblemSince) { $ProblemSince = Read-Host ('  ' + (L 'Prompt.Since')) }
    Write-Host ''
    Write-Host ('  ' + (L 'Banner.Collecting')) -ForegroundColor Cyan
    Write-Host ''
}

$SafeTicket = ([string]$TicketId -replace '[^A-Za-z0-9_\-]', '_').Trim('_')
$FolderName = 'Support_' + $env:COMPUTERNAME
if ($SafeTicket) { $FolderName += '_' + $SafeTicket }
$FolderName += '_' + $ScriptStart.ToString('yyyyMMdd_HHmmss')

$OutDir = Join-Path $OutputRoot $FolderName
$OutputFallback = $false
try {
    New-Item -ItemType Directory -Path $OutDir -Force -ErrorAction Stop | Out-Null
} catch {
    $OutputRoot = $env:TEMP
    $OutDir = Join-Path $OutputRoot $FolderName
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    $OutputFallback = $true
}

$Report      = Join-Path $OutDir $F.Report
$SummaryFile = Join-Path $OutDir $F.Summary
$LogFile     = Join-Path $OutDir $F.Log
$Findings    = New-Object System.Collections.Generic.List[string]
$Data        = @{ FailedSteps = New-Object System.Collections.Generic.List[string] }
$StepNo      = 0
$TotalSteps  = 15

Set-Content -Path $Report -Encoding UTF8 -Value @(
    (L 'Report.Title')
    (L 'Report.Computer' $env:COMPUTERNAME)
    (L 'Report.Created' $ScriptStart.ToString('yyyy-MM-dd HH:mm:ss'))
    (L 'Report.Account' $RunAs $AdminText)
)

# =============================================================================
# Helper functions
# =============================================================================
function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
    $line = '{0} [{1,-5}] {2}' -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
    if (-not $Silent) {
        $color = switch ($Level) { 'WARN' { 'Yellow' } 'ERROR' { 'Red' } default { 'Gray' } }
        Write-Host ('  ' + $line) -ForegroundColor $color
    }
}

function Add-Finding {
    param([string]$Message)
    $Findings.Add($Message)
    Write-Log (L 'Log.Finding' $Message) 'WARN'
}

function Format-Date {
    param($Value, [string]$Format = 'yyyy-MM-dd HH:mm')
    if ($Value -is [datetime]) { return $Value.ToString($Format) }
    if ($Value) { return [string]$Value }
    return ''
}

function ConvertTo-IsoDate {
    param($Value)
    $s = [string]$Value
    if ($s -match '^\d{8}$') { return '{0}-{1}-{2}' -f $s.Substring(0, 4), $s.Substring(4, 2), $s.Substring(6, 2) }
    return $s
}

function ConvertFrom-WmiString {
    param($Codes)
    if (-not $Codes) { return '' }
    return (-join ($Codes | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ })).Trim()
}

function ConvertTo-Text {
    param($InputObject)
    return ($InputObject | Out-String -Width 4096).Trim("`r", "`n").TrimEnd()
}

# Renames properties to German column names when the output language is German
function ConvertTo-Localized {
    param([Parameter(ValueFromPipeline)]$InputObject)
    process {
        if ($null -eq $InputObject) { return }
        if ($LangIndex -ne 0) { return $InputObject }
        $o = [ordered]@{}
        foreach ($p in $InputObject.PSObject.Properties) {
            $name = $ColumnsDe[$p.Name]
            if (-not $name -or $o.Contains($name)) { $name = $p.Name }
            $o[$name] = $p.Value
        }
        [pscustomobject]$o
    }
}

# Table for the report / summary: optional column selection, localized headers
function Format-Rows {
    param([object[]]$Rows, [string[]]$Property)
    if (-not $Rows -or $Rows.Count -eq 0) { return }
    $sel = if ($Property) { $Rows | Select-Object -Property $Property } else { $Rows }
    $sel | ConvertTo-Localized | Format-Table -AutoSize
}

# Runs a block and writes its output as a section of the system report
function Add-ReportSection {
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][scriptblock]$ScriptBlock)
    $header = "`r`n" + ('=' * 100) + "`r`n== " + $Title + "`r`n" + ('=' * 100)
    try {
        $out = & $ScriptBlock 2>&1 | Out-String -Width 4096
        if ([string]::IsNullOrWhiteSpace($out)) { $out = L 'NoData' }
    } catch {
        $out = (L 'CollectError') + $_.Exception.Message
        Write-Log ('{0}: {1}' -f $Title, $_.Exception.Message) 'WARN'
    }
    Add-Content -Path $Report -Value $header, $out.TrimEnd() -Encoding UTF8
}

# Saves objects as CSV in the output folder
function Export-Data {
    param([object[]]$Rows, [string]$FileName)
    if (-not $Rows -or $Rows.Count -eq 0) { Write-Log (L 'Log.NoData' $FileName); return }
    $path = Join-Path $OutDir $FileName
    $Rows | ConvertTo-Localized | Export-Csv -Path $path -NoTypeInformation -Encoding $CsvEncoding -Delimiter $CsvDelimiter
}

# Saves the output of a command as its own text file
function Save-CommandOutput {
    param([string]$FileName, [scriptblock]$ScriptBlock)
    $out = & $ScriptBlock 2>&1 | Out-String -Width 4096
    Set-Content -Path (Join-Path $OutDir $FileName) -Value $out -Encoding UTF8
}

# One collection step: errors abort only this step, never the whole script
function Invoke-Step {
    param([string]$Name, [scriptblock]$Action)
    $script:StepNo++
    if (-not $Silent) {
        $pct = [int]([math]::Min(100, ($script:StepNo - 1) / $TotalSteps * 100))
        Write-Progress -Activity (L 'Activity') -Status ('{0}/{1}: {2}' -f $script:StepNo, $TotalSteps, $Name) -PercentComplete $pct
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        & $Action 2>&1 | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) { Write-Log ('{0}: {1}' -f $Name, $_.ToString()) 'WARN' }
        }
        Write-Log (L 'Log.StepOk' $Name $sw.Elapsed.TotalSeconds)
    } catch {
        $Data.FailedSteps.Add(('{0}: {1}' -f $Name, $_.Exception.Message))
        Write-Log (L 'Log.StepFailed' $Name $_.Exception.Message) 'ERROR'
    }
}

function Test-TcpPort {
    param([string]$HostName, [int]$Port, [int]$TimeoutMs = 3000)
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect($HostName, $Port, $null, $null)
        if ($iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false) -and $client.Connected) {
            $client.EndConnect($iar)
            return $true
        }
        return $false
    } catch {
        return $false
    } finally {
        $client.Close()
    }
}

# Get-WinEvent that
#  - returns nothing instead of failing for "no events / log missing"
#  - keeps all readable events when single events are broken (e.g. "resource type
#    not found in image file" for providers with a missing message DLL); with
#    -ErrorAction Stop one such event used to discard the whole log
#  - throws only if nothing at all could be read
function Get-WinEventSafe {
    param([hashtable]$Filter, [int]$Max = 0)
    $params = @{ FilterHashtable = $Filter; ErrorAction = 'SilentlyContinue'; ErrorVariable = 'gweErrors' }
    if ($Max -gt 0) { $params.MaxEvents = $Max }
    $events = @(Get-WinEvent @params)
    $real = @($gweErrors | Where-Object { $_.FullyQualifiedErrorId -notlike 'NoMatching*' })
    if ($events.Count -eq 0 -and $real.Count) { throw $real[0].Exception }
    $events
}

function Get-LevelName {
    param([int]$Level)
    if ($Level -ge 1 -and $Level -le 5) { return L ('Lvl.{0}' -f $Level) }
    return L 'Lvl.4'
}

# Reads an event log and returns flat rows for CSV / AI
function Get-EventRows {
    param([string]$LogName, [datetime]$From, [int]$Max, [int[]]$Level)
    $filter = @{ LogName = $LogName; StartTime = $From }
    if ($Level) { $filter.Level = $Level }
    foreach ($e in (Get-WinEventSafe -Filter $filter -Max $Max)) {
        $msg = $e.Message
        if (-not $msg) {
            $msg = (L 'Evt.NoMessage') + (($e.Properties | ForEach-Object { $_.Value }) -join ' | ')
        }
        $msg = ($msg -replace '\s*[\r\n]+\s*', ' | ').Trim()
        if ($msg.Length -gt 2000) { $msg = $msg.Substring(0, 2000) + ' ...' }
        [pscustomobject]@{
            Time    = $e.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss')
            Log     = $LogName
            Level   = (Get-LevelName $e.Level)
            LevelNo = [int]$e.Level
            EventId = $e.Id
            Source  = $e.ProviderName
            Message = $msg
        }
    }
}

# Section header for the summary, padded with dashes to a fixed width
function Format-Header {
    param([string]$Title)
    return $Title + ('-' * [math]::Max(3, 90 - $Title.Length))
}

Write-Log (L 'Log.Start' $ScriptVersion $RunAs $IsAdmin $Language $OutDir)
if ($OutputFallback) { Write-Log (L 'Log.OutputFallback' $OutputRoot) 'WARN' }

# =============================================================================
# 1. System information
# =============================================================================
Invoke-Step (L 'Step.System') {
    $os   = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
    $cs   = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
    $bios = Get-CimInstance -ClassName Win32_BIOS -ErrorAction SilentlyContinue
    $cpus = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue)
    $cv   = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
    $pwr  = Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -ErrorAction SilentlyContinue

    $uptime   = (Get-Date) - $os.LastBootUpTime
    $ramTotal = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1)
    $ramFree  = [math]::Round($os.FreePhysicalMemory / 1MB, 1)
    $cpuLoad  = ($cpus | Measure-Object -Property LoadPercentage -Average).Average
    $release  = if ($cv.DisplayVersion) { $cv.DisplayVersion } else { $cv.ReleaseId }
    $domain   = if ($cs.PartOfDomain) { L 'Val.Domain' $cs.Domain } else { L 'Val.Workgroup' $cs.Workgroup }
    $fastBoot = if ($pwr.HiberbootEnabled -eq 1) { L 'On' } else { L 'Off' }
    $cpuName  = if ($cpus.Count) { L 'Val.Cpu' $cpus[0].Name.Trim() $cpus[0].NumberOfCores $cpus[0].NumberOfLogicalProcessors } else { '' }
    $cpuText  = if ($null -ne $cpuLoad) { '{0} %' -f [math]::Round($cpuLoad) } else { '' }
    # All graphics adapters except the virtual RDP adapter. "Microsoft Basic Display Adapter"
    # stays visible on purpose: it means no vendor driver is installed.
    $gpuText  = (@(Get-CimInstance -ClassName Win32_VideoController -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notmatch 'Remote Display' } |
        ForEach-Object { L 'Val.Gpu' $_.Name $_.DriverVersion (Format-Date $_.DriverDate 'yyyy-MM-dd') }) -join '; ')

    $Data.PartOfDomain = [bool]$cs.PartOfDomain
    $Data.Domain       = $cs.Domain
    $Data.ConsoleUser  = $cs.UserName

    $info = [ordered]@{}
    $info[(L 'Info.Computer')]     = $env:COMPUTERNAME
    $info[(L 'Info.RunAs')]        = $RunAs
    $info[(L 'Info.ConsoleUser')]  = $cs.UserName
    $info[(L 'Info.Domain')]       = $domain
    $info[(L 'Info.LogonServer')]  = $env:LOGONSERVER
    $info[(L 'Info.Session')]      = $env:SESSIONNAME
    $info[(L 'Info.Manufacturer')] = $cs.Manufacturer
    $info[(L 'Info.Model')]        = $cs.Model
    $info[(L 'Info.Serial')]       = $bios.SerialNumber
    $info[(L 'Info.Bios')]         = (L 'Val.Bios' $bios.SMBIOSBIOSVersion (Format-Date $bios.ReleaseDate 'yyyy-MM-dd'))
    $info[(L 'Info.OS')]           = $os.Caption
    $info[(L 'Info.Build')]        = ('{0} / {1}.{2}' -f $release, $os.BuildNumber, $cv.UBR)
    $info[(L 'Info.Arch')]         = $os.OSArchitecture
    $info[(L 'Info.Installed')]    = (Format-Date $os.InstallDate 'yyyy-MM-dd')
    $info[(L 'Info.LastBoot')]     = (Format-Date $os.LastBootUpTime)
    $info[(L 'Info.Uptime')]       = (L 'Val.Uptime' $uptime.Days $uptime.Hours $uptime.Minutes)
    $info[(L 'Info.FastBoot')]     = $fastBoot
    $info[(L 'Info.Cpu')]          = $cpuName
    $info[(L 'Info.Gpu')]          = $gpuText
    $info[(L 'Info.CpuLoad')]      = $cpuText
    $info[(L 'Info.Ram')]          = (L 'Val.Ram' $ramTotal $ramFree)
    $info[(L 'Info.TimeZone')]     = (Get-TimeZone).Id
    $info[(L 'Info.Language')]     = (L 'Val.Language' (Get-Culture).Name (Get-UICulture).Name)
    $info[(L 'Info.PowerShell')]   = $PSVersionTable.PSVersion.ToString()
    $info[(L 'Info.Admin')]        = $AdminText
    $Data.Info = $info

    if ($uptime.TotalDays -ge 7) {
        Add-Finding (L 'F.Uptime' ([math]::Floor($uptime.TotalDays)))
    }
    if ($cs.TotalPhysicalMemory -gt 0 -and (($os.FreePhysicalMemory * 1KB) / $cs.TotalPhysicalMemory) -lt 0.10) {
        Add-Finding (L 'F.LowRam' $ramFree $ramTotal)
    }
    if ($cs.UserName -and ($cs.UserName -ne $RunAs)) {
        Add-Finding (L 'F.UserMismatch' $RunAs $cs.UserName)
    }

    Add-ReportSection (L 'Step.System') { [pscustomobject]$Data.Info | Format-List }
    Add-ReportSection (L 'Sec.PowerPlan') { powercfg /getactivescheme }
    Add-ReportSection (L 'Sec.Sessions') { quser }
}

# =============================================================================
# 2. Disks
# =============================================================================
Invoke-Step (L 'Step.Disks') {
    $volumes = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction Stop | ForEach-Object {
        $pct = if ($_.Size) { [math]::Round($_.FreeSpace / $_.Size * 100, 1) } else { 0 }
        [pscustomobject]@{
            Drive       = $_.DeviceID
            Label       = $_.VolumeName
            FileSystem  = $_.FileSystem
            SizeGB      = [math]::Round($_.Size / 1GB, 1)
            FreeGB      = [math]::Round($_.FreeSpace / 1GB, 1)
            FreePercent = $pct
        }
    })
    foreach ($v in $volumes) {
        if ($v.FreePercent -lt 10 -or $v.FreeGB -lt 5) {
            Add-Finding (L 'F.LowDisk' $v.Drive $v.FreeGB $v.FreePercent)
        }
    }

    $physical = @(Get-PhysicalDisk -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{
            Name      = $_.FriendlyName
            MediaType = [string]$_.MediaType
            Bus       = [string]$_.BusType
            Health    = [string]$_.HealthStatus
            Status    = ($_.OperationalStatus -join ', ')
            SizeGB    = [math]::Round($_.Size / 1GB, 1)
        }
    })
    foreach ($d in $physical) {
        if ($d.Health -and $d.Health -notin @('Healthy', '0')) {
            Add-Finding (L 'F.DiskHealth' $d.Health $d.Name)
        }
    }
    if ($IsAdmin) {
        $smart = @(Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction SilentlyContinue | Where-Object { $_.PredictFailure })
        foreach ($s in $smart) { Add-Finding (L 'F.Smart' $s.InstanceName) }
    }

    Add-ReportSection (L 'Sec.Volumes') { Format-Rows $volumes }
    Add-ReportSection (L 'Sec.PhysicalDisks') { Format-Rows $physical }
}

# =============================================================================
# 3. Network configuration
# =============================================================================
Invoke-Step (L 'Step.NetConfig') {
    Add-ReportSection 'ipconfig /all' { ipconfig /all }
    Add-ReportSection (L 'Sec.Adapters') {
        Get-NetAdapter -ErrorAction Stop | Sort-Object Status, Name |
            Format-Table Name, InterfaceDescription, Status, LinkSpeed, MacAddress, DriverVersion, DriverDate -AutoSize
    }
    Add-ReportSection (L 'Sec.NetProfiles') {
        Get-NetConnectionProfile -ErrorAction Stop | Format-Table Name, InterfaceAlias, NetworkCategory, IPv4Connectivity, IPv6Connectivity -AutoSize
    }
    Add-ReportSection (L 'Sec.DnsServers') {
        Get-DnsClientServerAddress -AddressFamily IPv4 -ErrorAction Stop | Where-Object { $_.ServerAddresses } |
            Format-Table InterfaceAlias, ServerAddresses -AutoSize
    }
    Add-ReportSection (L 'Sec.DnsSuffix') { Get-DnsClientGlobalSetting -ErrorAction Stop | Format-List SuffixSearchList, UseSuffixSearchList }
    Add-ReportSection (L 'Sec.Routes') { route print }
    Add-ReportSection (L 'Sec.ProxySystem') { netsh winhttp show proxy }
    Add-ReportSection (L 'Sec.ProxyUser') {
        Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction Stop |
            Format-List ProxyEnable, ProxyServer, ProxyOverride, AutoConfigURL, AutoDetect
    }
    Add-ReportSection (L 'Sec.Wlan') { netsh wlan show interfaces }
    Add-ReportSection (L 'Sec.Vpn') {
        @(Get-VpnConnection -ErrorAction SilentlyContinue) + @(Get-VpnConnection -AllUserConnection -ErrorAction SilentlyContinue) |
            Format-Table Name, ServerAddress, TunnelType, ConnectionStatus, SplitTunneling -AutoSize
    }
    Add-ReportSection (L 'Sec.NetUse') { net use }
    Add-ReportSection (L 'Sec.Firewall') {
        Get-NetFirewallProfile -ErrorAction Stop | Format-Table Name, Enabled, DefaultInboundAction, DefaultOutboundAction -AutoSize
    }
    Add-ReportSection (L 'Sec.Hosts') {
        Get-Content -Path (Join-Path $env:SystemRoot 'System32\drivers\etc\hosts') -ErrorAction Stop |
            Where-Object { $_ -and $_ -notmatch '^\s*#' }
    }

    $fw = @(Get-NetFirewallProfile -ErrorAction SilentlyContinue | Where-Object { -not $_.Enabled })
    foreach ($p in $fw) { Add-Finding (L 'F.FirewallOff' $p.Name) }

    if ($Data.PartOfDomain) {
        $profiles = @(Get-NetConnectionProfile -ErrorAction SilentlyContinue)
        if ($profiles.Count -and -not ($profiles | Where-Object { [string]$_.NetworkCategory -eq 'DomainAuthenticated' })) {
            Add-Finding (L 'F.NoDomainProfile')
        }
    }

    $procNames = @{}
    Get-Process -ErrorAction SilentlyContinue | ForEach-Object { $procNames[$_.Id] = $_.ProcessName }
    $conns = @(Get-NetTCPConnection -ErrorAction SilentlyContinue |
        Where-Object { [string]$_.State -in @('Established', 'Listen') } |
        ForEach-Object {
            [pscustomobject]@{
                State         = [string]$_.State
                LocalAddress  = $_.LocalAddress
                LocalPort     = $_.LocalPort
                RemoteAddress = $_.RemoteAddress
                RemotePort    = $_.RemotePort
                PID           = $_.OwningProcess
                Process       = $procNames[[int]$_.OwningProcess]
            }
        })
    Export-Data -Rows $conns -FileName $F.Connections
}

# =============================================================================
# 4. Network tests
# =============================================================================
Invoke-Step (L 'Step.NetTests') {
    $ProgressPreference = 'SilentlyContinue'
    $tests = New-Object System.Collections.Generic.List[object]
    $fails = New-Object System.Collections.Generic.List[object]
    function Add-Test {
        param([string]$Test, [string]$Target, [bool]$Ok, [string]$Note = '', [switch]$ProxyDependent)
        $result = if ($Ok) { 'OK' } else { L 'Net.Failed' }
        $row = [pscustomobject]@{ Test = $Test; Target = $Target; Result = $result; Note = $Note }
        $tests.Add($row)
        if (-not $Ok) { $fails.Add([pscustomobject]@{ Row = $row; ProxyDependent = [bool]$ProxyDependent }) }
    }
    $probe = if ($TestHosts) { $TestHosts[0] } else { 'www.microsoft.com' }

    $upAdapters = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' } | ForEach-Object { $_.Name })
    $apipa = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue |
        Where-Object { $_.IPAddress -like '169.254.*' -and $_.InterfaceAlias -in $upAdapters })
    foreach ($a in $apipa) {
        Add-Finding (L 'F.Apipa' $a.InterfaceAlias $a.IPAddress)
    }

    $cfg = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq 'Up' })
    if ($cfg.Count -eq 0) {
        Add-Finding (L 'F.NoGateway')
    } else {
        $gw = @($cfg[0].IPv4DefaultGateway)[0].NextHop
        $ok = [bool](Test-Connection -ComputerName $gw -Count 2 -Quiet -ErrorAction SilentlyContinue)
        Add-Test (L 'Net.PingGw') $gw $ok (L 'Net.PingGwNote')

        $dnsServers = @($cfg[0].DNSServer | Where-Object { $_.AddressFamily -eq 2 } | ForEach-Object { $_.ServerAddresses })
        foreach ($dns in $dnsServers) {
            $ok = $false
            try { $null = Resolve-DnsName -Name $probe -Server $dns -Type A -DnsOnly -QuickTimeout -ErrorAction Stop; $ok = $true } catch { }
            Add-Test (L 'Net.DnsServer') $dns $ok (L 'Net.DnsServerNote' $probe)
        }
    }

    if ($Data.PartOfDomain -and $Data.Domain) {
        $ok = $false
        try { $null = Resolve-DnsName -Name ('_ldap._tcp.dc._msdcs.{0}' -f $Data.Domain) -Type SRV -DnsOnly -ErrorAction Stop; $ok = $true } catch { }
        Add-Test (L 'Net.DcSrv') $Data.Domain $ok (L 'Net.DcSrvNote')

        $dc = $env:LOGONSERVER -replace '^\\\\', ''
        if ($dc -and $dc -ne $env:COMPUTERNAME) {
            Add-Test (L 'Net.Ldap') $dc (Test-TcpPort -HostName $dc -Port 389) ''
        }
    }

    foreach ($h in $TestHosts) {
        $ok = $false
        try { $null = Resolve-DnsName -Name $h -ErrorAction Stop; $ok = $true } catch { }
        Add-Test (L 'Net.DnsSystem') $h $ok ''
        Add-Test (L 'Net.Tcp443') $h (Test-TcpPort -HostName $h -Port 443) (L 'Net.Tcp443Note') -ProxyDependent
    }

    $httpOk = $false
    $note = L 'Net.HttpNote'
    try {
        if ([System.Net.WebRequest]::DefaultWebProxy) {
            [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
        }
        $r = Invoke-WebRequest -Uri 'http://www.msftconnecttest.com/connecttest.txt' -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
        $httpOk = ([string]$r.Content).StartsWith('Microsoft Connect Test')
        if (-not $httpOk) { $note = L 'Net.HttpUnexpected' }
    } catch {
        $note = $_.Exception.Message
    }
    Add-Test (L 'Net.Http') 'www.msftconnecttest.com' $httpOk $note

    $Data.NetTests = $tests.ToArray()
    foreach ($fail in $fails) {
        # Direct TCP 443 is expected to fail behind a mandatory proxy - only report it when HTTP also fails
        if ($fail.ProxyDependent -and $httpOk) { continue }
        Add-Finding (L 'F.NetTest' $fail.Row.Test $fail.Row.Target $fail.Row.Note)
    }
    Add-ReportSection (L 'Step.NetTests') { Format-Rows $Data.NetTests }
}

# =============================================================================
# 5. Domain, Entra ID, sign-in, time
# =============================================================================
Invoke-Step (L 'Step.Domain') {
    $dsreg = (dsregcmd /status 2>&1 | Out-String)
    Add-ReportSection (L 'Sec.Dsreg') { $dsreg }
    if ($dsreg -match 'AzureAdJoined\s*:\s*YES' -and $dsreg -match 'AzureAdPrt\s*:\s*NO') {
        Add-Finding (L 'F.NoPrt')
    }

    if ($Data.PartOfDomain) {
        Add-ReportSection (L 'Sec.Nltest') { nltest ('/dsgetdc:{0}' -f $Data.Domain) }
        if ($IsAdmin) {
            $sc = $null
            try { $sc = Test-ComputerSecureChannel -ErrorAction Stop } catch { }
            if ($sc -eq $false) { Add-Finding (L 'F.SecureChannel') }
            Add-ReportSection (L 'Sec.SecureChannel') {
                if ($null -eq $sc) { L 'Val.ScUnknown' } elseif ($sc) { 'OK' } else { L 'Val.ScBroken' }
            }
        }
    }
    Add-ReportSection (L 'Sec.Whoami') { whoami /all }
    Add-ReportSection (L 'Sec.Time') {
        L 'Val.LocalTime' (Get-Date -Format 'yyyy-MM-dd HH:mm:ss (zzz)')
        w32tm /query /status
    }
}

# =============================================================================
# 6. Group Policy
# =============================================================================
Invoke-Step (L 'Step.Gpo') {
    $html = Join-Path $OutDir $F.GPResultHtml
    # gpresult /h rejects paths longer than 127 characters (e.g. OneDrive desktops) - write to TEMP, then move
    $tmpHtml = Join-Path $env:TEMP ('gpresult_{0}.html' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
    if ($IsAdmin) {
        Add-ReportSection (L 'Sec.GpoAll') { gpresult /r }
        Save-CommandOutput $F.GPResultTxt { gpresult /v }
        $gpOut = gpresult /h $tmpHtml /f 2>&1
    } else {
        Add-ReportSection (L 'Sec.GpoUser') { gpresult /r /scope user }
        Save-CommandOutput $F.GPResultTxt { gpresult /v /scope user }
        $gpOut = gpresult /h $tmpHtml /f /scope user 2>&1
    }
    if (Test-Path -LiteralPath $tmpHtml) { Move-Item -LiteralPath $tmpHtml -Destination $html -Force }
    if (-not (Test-Path -LiteralPath $html)) {
        Write-Log ('{0} {1}' -f (L 'Log.GpoHtmlFailed'), (($gpOut | Out-String).Trim() -replace '\s*[\r\n]+\s*', ' | ')) 'WARN'
    }
}

# =============================================================================
# 7. Devices and peripherals
# =============================================================================
Invoke-Step (L 'Step.Devices') {
    # Device Manager error codes: @('Deutsch', 'English')
    $codes = @{
        1  = @('Nicht korrekt konfiguriert', 'Not configured correctly')
        3  = @('Treiber beschaedigt oder zu wenig Ressourcen', 'Driver corrupted or insufficient resources')
        10 = @('Geraet kann nicht gestartet werden', 'Device cannot start')
        12 = @('Ressourcenkonflikt', 'Resource conflict')
        14 = @('Neustart erforderlich', 'Restart required')
        18 = @('Treiber muss neu installiert werden', 'Driver must be reinstalled')
        19 = @('Registry-Konfiguration fehlerhaft', 'Registry configuration damaged')
        21 = @('Geraet wird entfernt', 'Device is being removed')
        22 = @('Deaktiviert', 'Disabled')
        24 = @('Nicht vorhanden oder nicht funktionsfaehig', 'Not present or not working')
        28 = @('Kein Treiber installiert', 'No driver installed')
        29 = @('Durch Firmware deaktiviert', 'Disabled by firmware')
        31 = @('Treiber konnte nicht geladen werden', 'Driver could not be loaded')
        32 = @('Treiberdienst deaktiviert', 'Driver service disabled')
        37 = @('Treiber-Initialisierung fehlgeschlagen', 'Driver initialization failed')
        39 = @('Treiber beschaedigt oder fehlt', 'Driver corrupted or missing')
        41 = @('Hardware nicht gefunden', 'Hardware not found')
        43 = @('Geraet hat ein Problem gemeldet (Code 43)', 'Device reported a problem (code 43)')
        45 = @('Derzeit nicht angeschlossen', 'Currently not connected')
        48 = @('Treiber blockiert (Kompatibilitaet)', 'Driver blocked (compatibility)')
        52 = @('Treibersignatur nicht ueberpruefbar', 'Driver signature cannot be verified')
    }
    $devices = @(Get-CimInstance -ClassName Win32_PnPEntity -ErrorAction Stop | ForEach-Object {
        $code = [int]$_.ConfigManagerErrorCode
        $errText = ''
        if ($code -ne 0) {
            $errText = if ($codes.ContainsKey($code)) { $codes[$code][$LangIndex] } else { L 'Dev.ErrorCode' $code }
        }
        [pscustomobject]@{
            Name         = $_.Name
            Class        = $_.PNPClass
            Manufacturer = $_.Manufacturer
            Status       = $_.Status
            ErrorCode    = $code
            ErrorText    = $errText
            Present      = $_.Present
            DeviceId     = $_.PNPDeviceID
        }
    } | Sort-Object Class, Name)
    Export-Data -Rows $devices -FileName $F.Devices

    $problems = @($devices | Where-Object { $_.ErrorCode -ne 0 -and $_.ErrorCode -ne 45 })
    Export-Data -Rows $problems -FileName $F.DeviceProblems
    $real = @($problems | Where-Object { $_.ErrorCode -ne 22 })
    foreach ($p in ($real | Select-Object -First 10)) {
        Add-Finding (L 'F.Device' $p.Name $p.ErrorText $p.ErrorCode)
    }
    if ($real.Count -gt 10) { Add-Finding (L 'F.DeviceMore' ($real.Count - 10) $F.DeviceProblems) }

    Add-ReportSection (L 'Sec.DeviceProblems') {
        if ($problems.Count) { Format-Rows $problems 'Name', 'Class', 'ErrorCode', 'ErrorText', 'DeviceId' }
        else { L 'Val.NoDeviceProblems' }
    }

    $periphClasses = @('Monitor', 'Keyboard', 'Mouse', 'Camera', 'Image', 'Bluetooth', 'SmartCardReader', 'AudioEndpoint', 'Media', 'Printer')
    $periph = @($devices | Where-Object { $_.Present -and $_.Class -in $periphClasses })
    Add-ReportSection (L 'Sec.Peripherals') { Format-Rows $periph 'Class', 'Name', 'Manufacturer', 'Status' }

    Add-ReportSection (L 'Sec.Graphics') {
        $gpu = @(Get-CimInstance -ClassName Win32_VideoController -ErrorAction Stop | ForEach-Object {
            [pscustomobject]@{
                Name          = $_.Name
                DriverVersion = $_.DriverVersion
                DriverDate    = (Format-Date $_.DriverDate 'yyyy-MM-dd')
                Resolution    = ('{0} x {1}' -f $_.CurrentHorizontalResolution, $_.CurrentVerticalResolution)
                Status        = $_.Status
            }
        })
        Format-Rows $gpu
    }
    Add-ReportSection (L 'Sec.Monitors') {
        $mon = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction Stop | ForEach-Object {
            [pscustomobject]@{
                Manufacturer = (ConvertFrom-WmiString $_.ManufacturerName)
                Model        = (ConvertFrom-WmiString $_.UserFriendlyName)
                SerialNumber = (ConvertFrom-WmiString $_.SerialNumberID)
                Year         = $_.YearOfManufacture
            }
        })
        Format-Rows $mon
    }
    Add-ReportSection (L 'Sec.Audio') { Get-CimInstance -ClassName Win32_SoundDevice -ErrorAction Stop | Format-Table Name, Manufacturer, Status -AutoSize }
    Add-ReportSection (L 'Sec.Printers') {
        $default = (Get-CimInstance -ClassName Win32_Printer -Filter 'Default=TRUE' -ErrorAction SilentlyContinue).Name
        L 'Val.DefaultPrinter' $default
        Get-Printer -ErrorAction Stop | Format-Table Name, DriverName, PortName, Type, Shared, PrinterStatus -AutoSize
    }

    $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue)
    if ($bat.Count) {
        $health = L 'Val.BatteryUnknown'
        try {
            $full   = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction Stop)[0].FullChargedCapacity
            $design = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction Stop)[0].DesignedCapacity
            if ($full -and $design) {
                $pct = [math]::Round($full / $design * 100)
                $health = L 'Val.BatteryHealth' $pct
                if ($pct -lt 60) { Add-Finding (L 'F.Battery' $pct) }
            }
        } catch { }
        Add-ReportSection (L 'Sec.Battery') {
            $bat | ForEach-Object {
                [pscustomobject]@{ Name = $_.Name; Charge = ('{0} %' -f $_.EstimatedChargeRemaining); Health = $health }
            } | ConvertTo-Localized | Format-List
        }
        $null = powercfg /batteryreport /output (Join-Path $OutDir $F.Battery) 2>&1
    }
}

# =============================================================================
# 8. Drivers
# =============================================================================
Invoke-Step (L 'Step.Drivers') {
    $drivers = @(Get-CimInstance -ClassName Win32_PnPSignedDriver -ErrorAction Stop | Where-Object { $_.DeviceName } | ForEach-Object {
        [pscustomobject]@{
            Device       = $_.DeviceName
            Class        = $_.DeviceClass
            Provider     = $_.DriverProviderName
            Manufacturer = $_.Manufacturer
            Version      = $_.DriverVersion
            Date         = (Format-Date $_.DriverDate 'yyyy-MM-dd')
            InfFile      = $_.InfName
            Signed       = $_.IsSigned
            DeviceId     = $_.DeviceID
        }
    } | Sort-Object Class, Device)
    Export-Data -Rows $drivers -FileName $F.Drivers

    $thirdParty = @($drivers | Where-Object { $_.Provider -and $_.Provider -notmatch 'Microsoft' })
    Add-ReportSection (L 'Sec.ThirdPartyDrv' $thirdParty.Count $drivers.Count) {
        Format-Rows $thirdParty 'Device', 'Class', 'Provider', 'Version', 'Date'
    }
    $unsigned = @($drivers | Where-Object { $_.Signed -eq $false })
    foreach ($u in ($unsigned | Select-Object -First 5)) { Add-Finding (L 'F.Unsigned' $u.Device $u.InfFile) }

    $sysDrivers = @(Get-CimInstance -ClassName Win32_SystemDriver -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{
            Name        = $_.Name
            DisplayName = $_.DisplayName
            State       = $_.State
            StartMode   = $_.StartMode
            Health      = $_.Status
            Path        = $_.PathName
        }
    } | Sort-Object Name)
    Export-Data -Rows $sysDrivers -FileName $F.KernelDrivers
}

# =============================================================================
# 9. Installed software
# =============================================================================
Invoke-Step (L 'Step.Software') {
    $sources = @(
        @{ Path = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*';             Scope = (L 'Scope.Machine64') }
        @{ Path = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'; Scope = (L 'Scope.Machine32') }
        @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*';             Scope = (L 'Scope.User') }
    )
    $software = @(foreach ($src in $sources) {
        Get-ItemProperty -Path $src.Path -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -and $_.SystemComponent -ne 1 -and -not $_.ParentKeyName } |
            ForEach-Object {
                [pscustomobject]@{
                    Name        = ([string]$_.DisplayName).Trim()
                    Version     = $_.DisplayVersion
                    Publisher   = $_.Publisher
                    InstallDate = (ConvertTo-IsoDate $_.InstallDate)
                    Scope       = $src.Scope
                    Path        = $_.InstallLocation
                }
            }
    })
    $software = @($software | Sort-Object Name, Scope)
    Export-Data -Rows $software -FileName $F.Software

    $cutoff = (Get-Date).AddDays(-[math]::Max($Days, 14)).ToString('yyyy-MM-dd')
    $Data.RecentSoftware = @($software | Where-Object { $_.InstallDate -match '^\d{4}-\d{2}-\d{2}$' -and $_.InstallDate -ge $cutoff } |
        Sort-Object InstallDate -Descending)

    Add-ReportSection (L 'Sec.Software' $software.Count) {
        Format-Rows $software 'Name', 'Version', 'Publisher', 'InstallDate', 'Scope'
    }

    $apps = @(Get-AppxPackage -ErrorAction SilentlyContinue | Select-Object Name, Version, Publisher, IsFramework, PackageFamilyName | Sort-Object Name)
    Export-Data -Rows $apps -FileName $F.StoreApps

    $c2r = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($c2r) {
        Add-ReportSection (L 'Sec.Office') {
            $c2r | Format-List VersionToReport, Platform, ProductReleaseIds, UpdateChannel, CDNBaseUrl, UpdatesEnabled, ClientCulture
        }
    }
}

# =============================================================================
# 10. Updates and pending reboot
# =============================================================================
Invoke-Step (L 'Step.Updates') {
    $hotfixes = @(Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | ForEach-Object {
        [pscustomobject]@{ KB = $_.HotFixID; Type = $_.Description; InstalledOn = (Format-Date $_.InstalledOn 'yyyy-MM-dd'); InstalledBy = $_.InstalledBy }
    })
    Export-Data -Rows $hotfixes -FileName $F.Hotfixes
    $last = $hotfixes | Where-Object { $_.InstalledOn } | Select-Object -First 1
    if ($last) {
        try {
            $age = ((Get-Date) - [datetime]::ParseExact($last.InstalledOn, 'yyyy-MM-dd', $null)).Days
            if ($age -gt 45) { Add-Finding (L 'F.UpdateOld' $age $last.KB) }
        } catch { }
    }

    $wu = @()
    $failedText = L 'WU.4'
    try {
        $session  = New-Object -ComObject Microsoft.Update.Session
        $searcher = $session.CreateUpdateSearcher()
        $count    = $searcher.GetTotalHistoryCount()
        if ($count -gt 0) {
            $wu = @(foreach ($h in $searcher.QueryHistory(0, [math]::Min($count, 200))) {
                if (-not $h.Title) { continue }
                $code = [int]$h.ResultCode
                [pscustomobject]@{
                    Date      = (Format-Date $h.Date)
                    Title     = $h.Title
                    Result    = $(if ($code -ge 0 -and $code -le 5) { L ('WU.{0}' -f $code) } else { [string]$code })
                    ErrorCode = ('0x{0:X8}' -f $h.HResult)
                }
            })
        }
    } catch {
        Write-Log (L 'Log.WuHistory' $_.Exception.Message) 'WARN'
    }
    Export-Data -Rows $wu -FileName $F.WUHistory
    $since = (Get-Date).AddDays(-30).ToString('yyyy-MM-dd')
    $failed = @($wu | Where-Object { $_.Result -eq $failedText -and $_.Date -ge $since })
    if ($failed.Count) {
        $names = ($failed | Select-Object -First 3 | ForEach-Object { '{0} [{1}]' -f $_.Title, $_.ErrorCode }) -join '; '
        Add-Finding (L 'F.WuFailed' $failed.Count $names)
    }
    $recentCutoff = (Get-Date).AddDays(-[math]::Max($Days, 14)).ToString('yyyy-MM-dd')
    $Data.RecentUpdates = @($wu | Where-Object { $_.Date -ge $recentCutoff })

    $reasons = @()
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $reasons += L 'Reboot.Cbs' }
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $reasons += L 'Reboot.WU' }
    $pfr = (Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction SilentlyContinue).PendingFileRenameOperations
    if ($pfr) { $reasons += L 'Reboot.Pfro' }
    if ($reasons.Count) { Add-Finding (L 'F.Reboot' ($reasons -join ', ')) }

    Add-ReportSection (L 'Sec.RebootPending') { if ($reasons.Count) { L 'Val.RebootYes' ($reasons -join ', ') } else { L 'No' } }
    Add-ReportSection (L 'Sec.Hotfixes') { Format-Rows @($hotfixes | Select-Object -First 20) }
    Add-ReportSection (L 'Sec.WUHistory') { Format-Rows @($wu | Select-Object -First 40) }
}

# =============================================================================
# 11. Services, processes, startup
# =============================================================================
Invoke-Step (L 'Step.Services') {
    $services = @(Get-CimInstance -ClassName Win32_Service -ErrorAction Stop | ForEach-Object {
        [pscustomobject]@{
            Name         = $_.Name
            DisplayName  = $_.DisplayName
            State        = $_.State
            StartMode    = $_.StartMode
            DelayedStart = $_.DelayedAutoStart
            Account      = $_.StartName
            Path         = $_.PathName
        }
    } | Sort-Object DisplayName)
    Export-Data -Rows $services -FileName $F.Services

    # Services with start type "Automatic" that are often legitimately stopped (trigger start)
    $ignore = '^(edgeupdate|edgeupdatem|gupdate|gupdatem|GoogleUpdater.*|MapsBroker|sppsvc|RemoteRegistry|WbioSrvc|tiledatamodelsvc|ShellHWDetection|TrustedInstaller|sedsvc|uhssvc|clr_optimization.*|MicrosoftEdgeElevationService|BITS|wuauserv|UsoSvc|CDPSvc|DoSvc|WaaSMedicSvc|IntelAudioService|TabletInputService|OneSyncSvc.*|CDPUserSvc.*|WpnUserService.*)$'
    $stoppedAuto = @($services | Where-Object { $_.StartMode -eq 'Auto' -and $_.State -ne 'Running' -and $_.Name -notmatch $ignore })
    $Data.StoppedAuto = $stoppedAuto

    $critical = @('Dhcp', 'Dnscache', 'NlaSvc', 'LanmanWorkstation', 'Spooler', 'EventLog', 'Winmgmt', 'BFE', 'mpssvc', 'CryptSvc', 'gpsvc', 'ProfSvc', 'AudioSrv')
    if ($Data.PartOfDomain) { $critical += 'W32Time', 'Netlogon' }
    # "Manual" services are trigger-started on current Windows builds (e.g. NlaSvc on 24H2+) - stopped is normal there
    foreach ($svc in ($services | Where-Object { $_.Name -in $critical -and $_.State -ne 'Running' -and $_.StartMode -ne 'Manual' })) {
        Add-Finding (L 'F.Service' $svc.DisplayName $svc.Name $svc.StartMode)
    }

    Add-ReportSection (L 'Sec.StoppedAuto') {
        if ($stoppedAuto.Count) { Format-Rows $stoppedAuto 'DisplayName', 'Name', 'State', 'StartMode', 'Account' } else { L 'None' }
    }

    $procs = @(Get-CimInstance -ClassName Win32_Process -ErrorAction Stop | ForEach-Object {
        [pscustomobject]@{
            Name    = $_.Name
            PID     = $_.ProcessId
            RAM_MB  = [math]::Round($_.WorkingSetSize / 1MB, 1)
            CPU_Sec = [math]::Round(([double]$_.KernelModeTime + [double]$_.UserModeTime) / 1e7, 1)
            Threads = $_.ThreadCount
            Handles = $_.HandleCount
            Started = (Format-Date $_.CreationDate 'yyyy-MM-dd HH:mm:ss')
            Path    = $_.ExecutablePath
        }
    })
    Export-Data -Rows $procs -FileName $F.Processes
    Add-ReportSection (L 'Sec.TopRam') { Format-Rows @($procs | Sort-Object RAM_MB -Descending | Select-Object -First 20) }
    Add-ReportSection (L 'Sec.TopCpu') { Format-Rows @($procs | Sort-Object CPU_Sec -Descending | Select-Object -First 20) }

    $startup = @(Get-CimInstance -ClassName Win32_StartupCommand -ErrorAction SilentlyContinue | Select-Object Name, Command, Location, User)
    Export-Data -Rows $startup -FileName $F.Startup
    Add-ReportSection (L 'Sec.Startup') { Format-Rows $startup }
}

# =============================================================================
# 12. Security
# =============================================================================
Invoke-Step (L 'Step.Security') {
    $mp = $null
    try { $mp = Get-MpComputerStatus -ErrorAction Stop } catch { }
    if ($mp) {
        if ($mp.AntivirusEnabled -and -not $mp.RealTimeProtectionEnabled) { Add-Finding (L 'F.DefenderRtp') }
        if ($mp.AntivirusEnabled -and $mp.AntivirusSignatureAge -gt 3) { Add-Finding (L 'F.DefenderSig' $mp.AntivirusSignatureAge) }
        Add-ReportSection 'Microsoft Defender' {
            $mp | Format-List AMRunningMode, AMServiceEnabled, AntivirusEnabled, RealTimeProtectionEnabled, BehaviorMonitorEnabled,
                IsTamperProtected, AntivirusSignatureVersion, AntivirusSignatureLastUpdated, AntivirusSignatureAge, QuickScanAge, FullScanAge
        }
    } else {
        Add-ReportSection 'Microsoft Defender' { L 'Val.DefenderNA' }
    }

    Add-ReportSection (L 'Sec.AvProducts') {
        $av = @(Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction Stop | ForEach-Object {
            [pscustomobject]@{ Product = $_.displayName; State = ('0x{0:X6}' -f [int]$_.productState); Timestamp = $_.timestamp }
        })
        Format-Rows $av
    }

    Add-ReportSection (L 'Sec.Uac') {
        Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -ErrorAction Stop |
            Format-List EnableLUA, ConsentPromptBehaviorAdmin, ConsentPromptBehaviorUser, PromptOnSecureDesktop
    }

    Add-ReportSection (L 'Sec.LocalAdmins') {
        try {
            Get-LocalGroupMember -SID 'S-1-5-32-544' -ErrorAction Stop | Format-Table Name, ObjectClass, PrincipalSource -AutoSize
        } catch {
            # Get-LocalGroupMember fails on orphaned SIDs (e.g. deleted domain accounts)
            $grp = (New-Object System.Security.Principal.SecurityIdentifier('S-1-5-32-544')).Translate([System.Security.Principal.NTAccount]).Value.Split('\')[-1]
            net localgroup $grp
        }
    }

    if ($IsAdmin) {
        Add-ReportSection 'BitLocker (manage-bde -status)' { manage-bde -status }
        Add-ReportSection 'TPM' { Get-Tpm -ErrorAction Stop | Format-List TpmPresent, TpmReady, TpmEnabled, TpmActivated, ManufacturerVersion }
        Add-ReportSection 'Secure Boot' {
            try { if (Confirm-SecureBootUEFI -ErrorAction Stop) { L 'Val.SecureBootOn' } else { L 'Val.SecureBootOff' } }
            catch { L 'Val.SecureBootNA' }
        }
    } else {
        Add-ReportSection 'BitLocker / TPM / Secure Boot' { L 'Val.AdminOnly' }
    }
}

# =============================================================================
# 13. Event logs System and Application
# =============================================================================
Invoke-Step (L 'Step.Events' $Days) {
    $all = New-Object System.Collections.Generic.List[object]
    foreach ($log in @('System', 'Application')) {
        Write-Log (L 'Log.ReadingLog' $log)
        $rows = @(Get-EventRows -LogName $log -From $StartTime -Max $MaxEvents)
        Export-Data -Rows $rows -FileName $F[('Events' + $log)]
        if ($rows.Count -ge $MaxEvents) {
            Write-Log (L 'Log.EventLimit' $log $MaxEvents) 'WARN'
        }
        foreach ($r in $rows) { $all.Add($r) }
    }

    $errWarn = @($all | Where-Object { $_.LevelNo -in 1, 2, 3 } | Sort-Object Time -Descending)
    Export-Data -Rows $errWarn -FileName $F.EventsErrWarn

    $top = @($all | Where-Object { $_.LevelNo -in 1, 2 } |
        Group-Object Log, Source, EventId |
        Sort-Object Count -Descending |
        Select-Object -First 20 |
        ForEach-Object {
            $newest = $_.Group | Sort-Object Time -Descending | Select-Object -First 1
            $short  = if ($newest.Message.Length -gt 180) { $newest.Message.Substring(0, 180) + ' ...' } else { $newest.Message }
            [pscustomobject]@{
                Count   = $_.Count
                Log     = $newest.Log
                Source  = $newest.Source
                ID      = $newest.EventId
                Last    = $newest.Time
                Message = $short
            }
        })
    $Data.TopErrors = $top
    $Data.EventCounts = @{
        Critical = @($all | Where-Object { $_.LevelNo -eq 1 }).Count
        Error    = @($all | Where-Object { $_.LevelNo -eq 2 }).Count
        Warning  = @($all | Where-Object { $_.LevelNo -eq 3 }).Count
        Total    = $all.Count
    }
    Add-ReportSection (L 'Sec.TopErrors' $Days) { Format-Rows $top }
}

# =============================================================================
# 14. Additional logs (errors/warnings only)
# =============================================================================
Invoke-Step (L 'Step.ExtraLogs') {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($log in $ExtraLogs) {
        try {
            $r = @(Get-EventRows -LogName $log -From $StartTime -Max 1000 -Level 1, 2, 3)
            foreach ($x in $r) { $rows.Add($x) }
            Write-Log (L 'Log.ExtraCount' $log $r.Count)
        } catch {
            Write-Log (L 'Log.ExtraFailed' $log $_.Exception.Message) 'WARN'
        }
    }
    Export-Data -Rows $rows.ToArray() -FileName $F.EventsExtra
}

# =============================================================================
# 15. Crashes, hangs, blue screens
# =============================================================================
Invoke-Step (L 'Step.Crashes') {
    $lines = New-Object System.Collections.Generic.List[string]
    $kindCrash = L 'Crash.Crash'
    $kindHang  = L 'Crash.Hang'

    $appCrash = @(Get-WinEventSafe -Filter @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $StartTime } | ForEach-Object {
        [pscustomobject]@{
            Time          = $_.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss')
            Kind          = $kindCrash
            Application   = [string]$_.Properties[0].Value
            Version       = [string]$_.Properties[1].Value
            Module        = [string]$_.Properties[3].Value
            ExceptionCode = [string]$_.Properties[6].Value
        }
    })
    $appHang = @(Get-WinEventSafe -Filter @{ LogName = 'Application'; ProviderName = 'Application Hang'; Id = 1002; StartTime = $StartTime } | ForEach-Object {
        [pscustomobject]@{
            Time          = $_.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss')
            Kind          = $kindHang
            Application   = [string]$_.Properties[0].Value
            Version       = [string]$_.Properties[1].Value
            Module        = ''
            ExceptionCode = ''
        }
    })
    $crashes = @($appCrash) + @($appHang)
    Export-Data -Rows $crashes -FileName $F.Crashes

    foreach ($g in @($crashes | Group-Object Kind, Application | Sort-Object Count -Descending)) {
        $newest  = $g.Group | Sort-Object Time -Descending | Select-Object -First 1
        $mods    = (@($g.Group | Where-Object { $_.Module } | Group-Object Module | Sort-Object Count -Descending | Select-Object -First 2 | ForEach-Object { $_.Name }) -join ', ')
        $modText = if ($mods) { L 'Crash.Module' $mods } else { '' }
        $line    = L 'Crash.Line' $newest.Kind $newest.Application $g.Count $newest.Time $modText
        $lines.Add($line)
        if ($g.Count -ge 3) { Add-Finding $line }
    }

    $bsod  = @(Get-WinEventSafe -Filter @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WER-SystemErrorReporting'; Id = 1001; StartTime = $StartTime })
    $kp41  = @(Get-WinEventSafe -Filter @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Power'; Id = 41; StartTime = $StartTime })
    $u6008 = @(Get-WinEventSafe -Filter @{ LogName = 'System'; ProviderName = 'EventLog'; Id = 6008; StartTime = $StartTime })

    foreach ($b in $bsod) {
        $line = L 'Crash.Bsod' $b.TimeCreated.ToString('yyyy-MM-dd HH:mm') ([string]$b.Properties[0].Value)
        $lines.Add($line)
        Add-Finding $line
    }
    if ($kp41.Count) {
        $line = L 'Crash.KP41' $kp41.Count $kp41[0].TimeCreated.ToString('yyyy-MM-dd HH:mm')
        $lines.Add($line)
        Add-Finding $line
    }
    if ($u6008.Count) {
        $lines.Add((L 'Crash.6008' $u6008.Count $u6008[0].TimeCreated.ToString('yyyy-MM-dd HH:mm')))
    }

    $dumps = @()
    if ($IsAdmin) {
        $dumps = @(Get-ChildItem -Path (Join-Path $env:SystemRoot 'Minidump') -Filter '*.dmp' -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -First 20 |
            ForEach-Object { [pscustomobject]@{ File = $_.Name; Date = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); KB = [math]::Round($_.Length / 1KB) } })
    }

    $Data.Crashes = $lines.ToArray()
    Add-ReportSection (L 'Sec.Crashes' $Days) {
        if ($lines.Count) { $lines } else { L 'Val.NoCrashes' }
        if ($dumps.Count) { ''; L 'Val.Minidumps'; Format-Rows $dumps }
    }
}

# =============================================================================
# Write summary
# =============================================================================
if (-not $Silent) { Write-Progress -Activity (L 'Activity') -Status 'Summary' -PercentComplete 98 }

$FileDesc = @{}
foreach ($key in $F.Keys) { $FileDesc[$F[$key]] = L ('Desc.' + $key) }

$S = New-Object System.Collections.Generic.List[string]
$sep = '=' * 90
$S.Add($sep)
$S.Add((L 'Sum.Title' $env:COMPUTERNAME $ScriptStart.ToString('yyyy-MM-dd HH:mm')))
$S.Add($sep)
$S.Add((L 'Sum.Ticket' $TicketId))
$S.Add((L 'Sum.Problem' $Description))
$S.Add((L 'Sum.Since' $ProblemSince))
$S.Add((L 'Sum.Account' $RunAs $AdminText))
$S.Add((L 'Sum.Period' $Days $StartTime.ToString('yyyy-MM-dd HH:mm')))
$S.Add((L 'Sum.Version' $ScriptVersion))
$S.Add('')
$S.Add((L 'Sum.Hint1' $F.EventsErrWarn))
$S.Add((L 'Sum.Hint2' $F.Report))
$S.Add('')

$S.Add((Format-Header (L 'Sum.KeyFacts')))
if ($Data.Info) { $S.Add((ConvertTo-Text ([pscustomobject]$Data.Info | Format-List))) } else { $S.Add((L 'Sum.NotCollected')) }
$S.Add('')

$S.Add((Format-Header (L 'Sum.Findings')))
if ($Findings.Count) { foreach ($finding in $Findings) { $S.Add(' [!] ' + $finding) } }
else { $S.Add((L 'Sum.NoFindings')) }
$S.Add('')

if ($Data.NetTests) {
    $S.Add((Format-Header (L 'Sum.NetTests')))
    $S.Add((ConvertTo-Text (Format-Rows $Data.NetTests)))
    $S.Add('')
}

$S.Add((Format-Header (L 'Sum.Crashes' $Days)))
if ($Data.Crashes -and $Data.Crashes.Count) { foreach ($c in $Data.Crashes) { $S.Add(' - ' + $c) } } else { $S.Add((L 'Sum.NoneFound')) }
$S.Add('')

if ($Data.EventCounts) {
    $S.Add((Format-Header (L 'Sum.Events' $Days)))
    $S.Add((L 'Sum.EventCounts' $Data.EventCounts.Critical $Data.EventCounts.Error $Data.EventCounts.Warning $Data.EventCounts.Total))
    $S.Add('')
    $S.Add((L 'Sum.TopErrors'))
    if ($Data.TopErrors -and $Data.TopErrors.Count) { $S.Add((ConvertTo-Text (Format-Rows $Data.TopErrors))) } else { $S.Add((L 'Sum.NoneLower')) }
    $S.Add('')
}

$S.Add((Format-Header (L 'Sum.Changes' ([math]::Max($Days, 14)))))
$S.Add((L 'Sum.NewSoftware'))
if ($Data.RecentSoftware -and $Data.RecentSoftware.Count) {
    $S.Add((ConvertTo-Text (Format-Rows $Data.RecentSoftware 'Name', 'Version', 'InstallDate', 'Scope')))
} else { $S.Add((L 'Sum.NoneLower')) }
$S.Add((L 'Sum.WindowsUpdates'))
if ($Data.RecentUpdates -and $Data.RecentUpdates.Count) {
    $S.Add((ConvertTo-Text (Format-Rows $Data.RecentUpdates 'Date', 'Result', 'ErrorCode', 'Title')))
} else { $S.Add((L 'Sum.NoneLower')) }
$S.Add('')

if ($Data.StoppedAuto -and $Data.StoppedAuto.Count) {
    $S.Add((Format-Header (L 'Sum.StoppedAuto')))
    $S.Add((ConvertTo-Text (Format-Rows $Data.StoppedAuto 'DisplayName', 'Name', 'State')))
    $S.Add('')
}

if ($Data.FailedSteps.Count) {
    $S.Add((Format-Header (L 'Sum.FailedSteps')))
    foreach ($fs in $Data.FailedSteps) { $S.Add(' - ' + $fs) }
    $S.Add('')
}

$S.Add((Format-Header (L 'Sum.Files')))
$present = @(@(Get-ChildItem -LiteralPath $OutDir -File | Select-Object -ExpandProperty Name) + $F.Summary | Sort-Object -Unique)
foreach ($fn in $present) {
    $S.Add((' {0,-34} {1}' -f $fn, $FileDesc[$fn]))
}
$S.Add('')
$S.Add((L 'Sum.Privacy1'))
$S.Add((L 'Sum.Privacy2'))
$S.Add((L 'Sum.Privacy3'))

Set-Content -Path $SummaryFile -Value $S -Encoding UTF8

# =============================================================================
# Finish: create ZIP
# =============================================================================
if (-not $Silent) { Write-Progress -Activity (L 'Activity') -Completed }
$duration = (Get-Date) - $ScriptStart
Write-Log (L 'Log.Finished' $duration.TotalSeconds $Findings.Count)

$zipPath = $null
if (-not $NoZip) {
    Write-Log (L 'Log.Zip')
    $zipPath = '{0}.zip' -f $OutDir
    try {
        # ZipFile is faster and more robust than Compress-Archive in Windows PowerShell 5.1
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
        if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($OutDir, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)
    } catch {
        $firstError = $_.Exception.Message
        $oldPP = $ProgressPreference
        $ProgressPreference = 'SilentlyContinue'
        try {
            Compress-Archive -Path (Join-Path $OutDir '*') -DestinationPath $zipPath -Force -ErrorAction Stop
        } catch {
            Write-Log (L 'Log.ZipFailed' ('{0} / {1}' -f $firstError, $_.Exception.Message)) 'ERROR'
            $zipPath = $null
        } finally {
            $ProgressPreference = $oldPP
        }
    }
}

$result = if ($zipPath) { $zipPath } else { $OutDir }

if ($Silent) {
    Write-Output $result
} else {
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor Green
    Write-Host ('   ' + (L 'Done.Title')) -ForegroundColor Green
    Write-Host '  ============================================================' -ForegroundColor Green
    Write-Host ('  ' + (L 'Done.Attach')) -ForegroundColor Green
    Write-Host ('  {0}' -f $result) -ForegroundColor White
    if ($Findings.Count) {
        Write-Host ''
        Write-Host ('  ' + (L 'Done.Findings' $Findings.Count $F.Summary)) -ForegroundColor Yellow
        foreach ($finding in ($Findings | Select-Object -First 8)) { Write-Host ('   - ' + $finding) -ForegroundColor Yellow }
    }
    try {
        if ($zipPath) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $zipPath) }
        else          { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $OutDir) }
    } catch { }
    Write-Host ''
    [void](Read-Host ('  ' + (L 'Done.PressEnter')))
}
exit 0
