# KI-Prompt-Vorlage für den 2nd Level

🇬🇧 English version: [AI-Prompt.md](AI-Prompt.md)

So nutzt du ein Diagnosepaket mit einer KI (z. B. Claude oder Copilot im Firmen-Tenant). Die Dateinamen unten gelten für Pakete mit deutscher Ausgabe (Standard auf deutschem Windows bzw. `-Language de`).

## Welche Dateien hochladen?

| Reihenfolge | Datei | Warum |
|---|---|---|
| 1 | `00_Zusammenfassung.txt` | Eckdaten, Auffälligkeiten, Top-Fehler, Änderungen – immer mitgeben |
| 2 | `Ereignisse_Fehler_Warnungen.csv` | Nur Kritisch/Fehler/Warnung – kompakt und aussagekräftig |
| 3 | `01_Systembericht.txt` | Alle Details (Netzwerk, GPO-Übersicht, Geräte, Software, Sicherheit) |
| nach Bedarf | `Ereignisse_Zusatzprotokolle.csv`, `Abstuerze_Anwendungen.csv`, `Treiber.csv`, `Software_Installiert.csv`, `GPResult.html` … | je nach Problem |

Die vollständigen Protokolle (`Ereignisse_System.csv`, `Ereignisse_Application.csv`) nur hochladen, wenn die KI ausdrücklich Informations-Ereignisse braucht – sie sind groß.

> **Datenschutz:** Das Paket enthält personenbezogene Daten (Benutzername, IP-Adressen, Ereignisprotokolle). Nur in KI-Werkzeuge hochladen, die eure Firma dafür freigegeben hat.

## Prompt (kopieren und Platzhalter ausfüllen)

```text
Du bist ein erfahrener Windows-Client-Administrator im 2nd-Level-Support.
Angehängt ist ein Diagnosepaket eines Windows-PCs, erstellt mit dem Skript
"Collect-SupportInfo.ps1". Starte mit 00_Zusammenfassung.txt.

Problem laut Anwender: <PROBLEMBESCHREIBUNG>
Seit wann: <ZEITPUNKT>
Was der 1st Level schon versucht hat: <MASSNAHMEN>
Umgebung: <z. B. AD-Domäne + Intune, Microsoft 365, VPN-Client XY, Proxy ja/nein>

Aufgaben:
1. Nenne die 3 wahrscheinlichsten Ursachen. Belege jede mit konkreten
   Fundstellen (Datei, Ereignis-ID, Quelle, Zeitstempel).
2. Gleiche Zeitpunkte ab: Was passierte kurz vor und zum Beginn des Problems
   (Updates, Softwareinstallationen, Treiber, Bluescreens, GPO-Fehler)?
3. Schlage Lösungsschritte vor, sortiert von wenig Aufwand/Risiko zu viel.
   Gib passende PowerShell- oder CMD-Befehle mit an.
4. Sage, welche Informationen fehlen und wie ich sie bekomme.

Regeln: Erfinde keine Fakten. Wenn die Daten etwas nicht hergeben, sag das.
Unterscheide klar zwischen "belegt durch die Daten" und "Vermutung".
Ignoriere bekannte harmlose Dauermeldungen (z. B. DCOM 10016, Kernel-Event-Tracing),
außer sie passen zeitlich genau zum Problem.
```

## Kurzvarianten

**Nur Ereignisprotokoll:**
```text
Analysiere Ereignisse_Fehler_Warnungen.csv. Gruppiere die Fehler nach Ursache,
markiere, welche zeitlich zu "<ZEITPUNKT>" passen, und nenne die wahrscheinlichste Ursache für "<PROBLEM>".
```

**Vergleich zweier PCs (einer geht, einer nicht):**
```text
Paket A ist von einem funktionierenden PC, Paket B vom PC mit dem Problem "<PROBLEM>".
Vergleiche GPOs, Software-, Treiber- und Update-Stände sowie Netzwerk-Einstellungen
und liste die Unterschiede auf, die das Problem erklären könnten.
```
