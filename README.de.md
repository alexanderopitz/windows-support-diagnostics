# Support-Diagnose

🇬🇧 English version: [README.md](README.md)

Ein PowerShell-Skript für den **1st-Level-Support / Helpdesk**: einmal auf dem betroffenen Windows-PC starten, und es sammelt alle wichtigen Diagnosedaten in **einem ZIP**. Der **2nd Level** bekommt damit sofort ein vollständiges Bild – und kann das Paket direkt von einer KI auswerten lassen.

- Keine Installation, keine Zusatzmodule – nur Windows-Bordmittel (PowerShell 5.1)
- Läuft auch **ohne Adminrechte** (mit Adminrechten mehr Daten)
- Erkennt typische Probleme automatisch und listet sie oben in der Zusammenfassung
- Ausgabe auf **Deutsch oder Englisch**, automatisch passend zur Windows-Anzeigesprache
- Sammelt **keine** Passwörter, WLAN-Schlüssel, BitLocker-Wiederherstellungsschlüssel, Browserdaten oder Prozess-Befehlszeilen

## Schnellstart (1st Level)

1. Ordner mit `Start-SupportInfo.cmd` und `Collect-SupportInfo.ps1` auf den PC kopieren (oder von einer Freigabe starten).
2. **`Start-SupportInfo.cmd` doppelklicken** – für vollständige Daten: Rechtsklick → *Als Administrator ausführen*.
3. Ticketnummer, Problembeschreibung und „seit wann“ eingeben (alles optional).
4. Nach 1–3 Minuten öffnet sich der Explorer mit der fertigen Datei  
   `Support_<PC-Name>_<Ticket>_<Datum>.zip` auf dem Desktop → ans Ticket hängen.

> **Wichtig:** Bei Problemen, die nur einen bestimmten Benutzer betreffen (Outlook, Netzlaufwerke, Drucker, Proxy), das Skript **als dieser Benutzer** starten. Startet man es mit einem anderen Admin-Konto, beziehen sich Benutzer-GPOs und Benutzereinstellungen auf das Admin-Konto. Das Skript weist in der Zusammenfassung darauf hin.

## Was gesammelt wird

Dateinamen für deutsche Ausgabe (englische Namen siehe [README.md](README.md)).

| Bereich | Inhalt | Datei |
|---|---|---|
| **Zusammenfassung** | Eckdaten, automatisch erkannte Auffälligkeiten, Netzwerktests, Abstürze, Top-20-Fehler, Änderungen der letzten Tage | `00_Zusammenfassung.txt` |
| **System** | PC-Name, Benutzer, Domäne, Hersteller/Modell/Seriennummer, BIOS, Windows-Version/Build, Laufzeit, Schnellstart, CPU, Grafikkarte mit Treiber, RAM, Zeitzone, Energieplan, Sitzungen | `01_Systembericht.txt` |
| **Datenträger** | Laufwerke mit freiem Platz, physische Platten mit Zustand, S.M.A.R.T. (Admin) | `01_Systembericht.txt` |
| **Netzwerk** | `ipconfig /all`, Adapter, Netzwerkprofile, DNS, Routen, Proxy (WinHTTP + Benutzer), WLAN, VPN, Netzlaufwerke, Firewall, hosts-Datei, offene Verbindungen | `01_Systembericht.txt`, `Netzwerk_Verbindungen.csv` |
| **Netzwerktests** | Gateway-Ping, DNS je Server, DC-Suche (SRV), LDAP zum Anmeldeserver, DNS + TCP 443 zu Testhosts, Internet über Systemproxy | `00_Zusammenfassung.txt` |
| **Anmeldung** | `dsregcmd /status` (Entra ID/PRT), `nltest`, Secure Channel (Admin), `whoami /all`, Zeitsynchronisation | `01_Systembericht.txt` |
| **Gruppenrichtlinien** | `gpresult` Übersicht, ausführlich und als HTML | `GPResult.html`, `GPResult_ausfuehrlich.txt` |
| **Geräte** | Alle Geräte, Geräte mit Fehlercode (mit Klartext), Peripherie, Grafik, Monitore, Audio, Drucker, Akku-Zustand | `Geraete.csv`, `Geraete_Probleme.csv`, `Akkubericht.html` |
| **Treiber** | Alle Gerätetreiber mit Version/Datum/Anbieter, Kernel-Treiber | `Treiber.csv`, `Treiber_Kernel_Dienste.csv` |
| **Software** | Installierte Programme (64/32 Bit/Benutzer), Store-Apps, Microsoft-365-Version/-Kanal | `Software_Installiert.csv`, `Software_Store_Apps.csv` |
| **Updates** | Hotfixes, Windows-Update-Verlauf mit Fehlercodes, ausstehender Neustart | `Updates_Hotfixes.csv`, `WindowsUpdate_Verlauf.csv` |
| **Dienste & Prozesse** | Alle Dienste, gestoppte Auto-Dienste, Top-Prozesse nach RAM/CPU, Autostart | `Dienste.csv`, `Prozesse.csv`, `Autostart.csv` |
| **Sicherheit** | Defender-Status, registrierte Virenschutzprodukte, UAC, lokale Admins, BitLocker/TPM/Secure Boot (Admin) | `01_Systembericht.txt` |
| **Ereignisprotokolle** | System und Anwendung komplett (Standard: 7 Tage), nur Fehler/Warnungen, Zusatzprotokolle (GPO, Update, Druck, Entra, Boot-Leistung, Netzwerkprofil) | `Ereignisse_*.csv` |
| **Abstürze** | Programmabstürze/-hänger mit fehlerhaftem Modul, Bluescreens mit Stoppcode, Kernel-Power 41, Minidump-Liste | `Abstuerze_Anwendungen.csv` |
| **Protokoll** | Welche Schritte liefen, wie lange, was fehlschlug | `99_Sammelprotokoll.txt` |

### Automatisch erkannte Auffälligkeiten (Beispiele)

Lange kein Neustart · RAM fast voll · wenig Speicherplatz · Festplattenzustand · APIPA-Adresse / kein Gateway · fehlgeschlagene DNS-/Internettests · kein Domänen-Netzwerkprofil · defekter Secure Channel · fehlendes Entra-PRT · Geräte mit Fehlercode · unsignierte Treiber · alte oder fehlgeschlagene Updates · ausstehender Neustart · wichtige Dienste gestoppt · Defender-Echtzeitschutz aus · wiederholte Programmabstürze · Bluescreens · unerwartete Neustarts · verschlissener Akku

## Parameter

| Parameter | Standard | Beschreibung |
|---|---|---|
| `-TicketId` | Abfrage | Ticketnummer (landet im Dateinamen) |
| `-Description` | Abfrage | Problembeschreibung |
| `-ProblemSince` | Abfrage | Seit wann das Problem besteht |
| `-Days` | `7` | Zeitraum der Ereignisprotokolle (1–90) |
| `-MaxEvents` | `5000` | Max. Ereignisse je Protokoll |
| `-OutputRoot` | Desktop | Zielordner, auch UNC-Freigabe möglich |
| `-TestHosts` | `www.microsoft.com`, `login.microsoftonline.com` | Hosts für DNS-/HTTPS-Tests – eigene Server ergänzen |
| `-ExtraLogs` | siehe Skript | Zusätzliche Protokolle (nur Fehler/Warnungen) |
| `-Language` | `Auto` | Ausgabesprache: `Auto` (Windows-Anzeigesprache), `de` oder `en` |
| `-CsvDelimiter` | Listentrennzeichen des Systems | `;` auf deutschen, `,` auf englischen Systemen – passt so immer zu Excel |
| `-NoZip` | – | Nur Ordner, kein ZIP |
| `-Silent` | – | Keine Abfragen/Ausgaben, gibt den Pfad zurück (für RMM/Intune). Wird in nicht-interaktiven Sitzungen (z. B. als SYSTEM) automatisch aktiviert |

Beispiele:

```powershell
# Normal, mit Abfragen
.\Collect-SupportInfo.ps1

# Alles vorgeben, 14 Tage Ereignisse
.\Collect-SupportInfo.ps1 -TicketId 4711 -Description "Outlook startet nicht" -ProblemSince "seit Update am Dienstag" -Days 14

# Paket auf Englisch erzeugen (z. B. für einen externen Dienstleister)
.\Collect-SupportInfo.ps1 -Language en

# Eigene Server testen
.\Collect-SupportInfo.ps1 -TestHosts 'fileserver01.firma.local','intranet.firma.de','www.microsoft.com'

# Unbeaufsichtigt per RMM / Intune / Softwareverteilung, Ablage zentral
.\Collect-SupportInfo.ps1 -Silent -OutputRoot '\\fileserver\support$\eingang'
```

Über den Starter gehen Parameter ebenfalls: `Start-SupportInfo.cmd -Days 14`

## Auswertung im 2nd Level mit KI

1. ZIP entpacken, `00_Zusammenfassung.txt` lesen – die Auffälligkeiten oben lösen viele Fälle schon.
2. Für die KI: `00_Zusammenfassung.txt` + `Ereignisse_Fehler_Warnungen.csv` (+ bei Bedarf `01_Systembericht.txt`) hochladen.
3. Prompt-Vorlage verwenden: **[docs/KI-Prompt.md](docs/KI-Prompt.md)**

## Datenschutz

Das Paket enthält personenbezogene Daten (Benutzernamen, IP-/MAC-Adressen, Gruppenmitgliedschaften, Ereignisprotokolle, installierte Software).

- Anwender vor dem Sammeln informieren
- Nur über freigegebene Kanäle (Ticketsystem, interne Freigabe) übertragen
- Nur in **von der Firma freigegebene** KI-Werkzeuge hochladen
- Nach Abschluss des Tickets löschen
- Ggf. mit Datenschutzbeauftragtem / Betriebsrat abstimmen

## Voraussetzungen & Hinweise

- Windows 10 / 11 (Server ab 2016 funktioniert ebenfalls weitgehend), Windows PowerShell 5.1. PowerShell 7 geht ebenfalls.
- **Ohne Adminrechte fehlen:** Computer-GPOs, BitLocker, TPM, Secure Boot, Secure-Channel-Test, S.M.A.R.T., Minidump-Liste, teils das Boot-Leistungsprotokoll
- **Ausführungsrichtlinie:** Der Starter nutzt `-ExecutionPolicy Bypass`. Erzwingt eure GPO `AllSigned`, muss das Skript mit eurem Code-Signing-Zertifikat signiert werden.
- **Aus dem Internet geladen?** Dateien einmal entsperren: Rechtsklick → Eigenschaften → *Zulassen*, oder `Get-ChildItem | Unblock-File`
- **Als Admin von Netzlaufwerk starten:** Zugeordnete Laufwerksbuchstaben sind in der Admin-Sitzung oft nicht sichtbar – UNC-Pfad (`\\server\share\...`) verwenden.
- Das Skript ist bewusst ASCII-only (ohne Umlaute), damit es in PowerShell 5.1 unabhängig von der Dateikodierung korrekt läuft.
- Laufzeit typischerweise 1–3 Minuten; die Ereignisprotokolle und die Treiberliste dauern am längsten.

## Anpassen

- **Eigene Prüfungen:** Neuen Block `Invoke-Step 'Name' { ... }` einfügen, Ausgaben mit `Add-ReportSection`, Tabellen mit `Export-Data`, Probleme mit `Add-Finding` melden. `$TotalSteps` oben erhöhen.
- **Texte / Übersetzungen:** Alle Ausgabetexte stehen in der Tabelle `$Text` oben im Skript (`Schluessel = @('Deutsch', 'English')`). Die deutschen CSV-Spaltennamen stehen in `$ColumnsDe`.
- **Weitere Protokolle:** `-ExtraLogs` erweitern, z. B. `'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational'`.
- **Ignorierte Dienste:** Regex `$ignore` in Schritt 11 anpassen.

## Repository-Struktur

```
├─ Collect-SupportInfo.ps1   # das Sammelskript
├─ Start-SupportInfo.cmd     # Starter per Doppelklick
├─ docs/
│  ├─ AI-Prompt.md           # Prompt-Vorlagen für den 2nd Level (Englisch)
│  └─ KI-Prompt.md           # Prompt-Vorlagen für den 2nd Level (Deutsch)
├─ CHANGELOG.md
├─ .gitattributes            # CRLF für .ps1/.cmd
├─ .gitignore
├─ LICENSE
├─ README.md                 # Englisch
└─ README.de.md              # Deutsch
```

## Entstehung

Der Großteil des Skripts ist mit Hilfe von KI-Assistenten entstanden. Von mir stammen die Anforderungen. Außerdem habe ich das Ergebnis getestet und Teile des Codes geprüft.

- **Von Hand getestet:** Windows 11
- **Automatische Tests:** noch keine
- **Nicht getestet:** produktiver Einsatz

Die ZIP-Datei enthält Angaben zu PC, Benutzer und Netzwerk. Bitte prüfen, bevor sie an andere oder an einen KI-Dienst weitergegeben wird.

## Lizenz

MIT – siehe [LICENSE](LICENSE).
