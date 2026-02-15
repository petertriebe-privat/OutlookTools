# OutlookTools

PowerShell-basierte Tools zur Steuerung von Microsoft Outlook via COM-Automation.

## Voraussetzungen

- Windows mit lokal installiertem Microsoft Outlook (muss geöffnet sein)
- PowerShell 5.1+

## Verfügbare Tools

### Mail Tools
| Script | Beschreibung |
|---|---|
| `mail-list.ps1` | Mails auflisten mit Paging, Unread-Filter und Compact-Modus |
| `mail-list-senders.ps1` | Absender-Übersicht eines Ordners (gruppiert nach Häufigkeit) |
| `mail-read.ps1` | Einzelne Mail per EntryID lesen (inkl. Body + Attachments) |
| `mail-search.ps1` | Mails durchsuchen (Absender, Betreff, Body, Zeitraum) |
| `mail-send.ps1` | Mail senden oder als Entwurf speichern |
| `mail-reply.ps1` | Antworten oder Weiterleiten |
| `mail-move.ps1` | Mail in Ordner verschieben (Einzel oder Batch) |
| `mail-delete.ps1` | Mail löschen (Papierkorb oder permanent) |
| `mail-folders.ps1` | Ordnerstruktur auflisten |

### Calendar Tools
| Script | Beschreibung |
|---|---|
| `calendar-list.ps1` | Kalendereinträge für Zeitraum auflisten |
| `calendar-read.ps1` | Einzelnen Termin lesen (inkl. Attendees) |
| `calendar-create.ps1` | Neuen Termin erstellen |
| `calendar-search.ps1` | Termine durchsuchen |
| `calendar-update.ps1` | Termin aktualisieren |
| `calendar-delete.ps1` | Termin löschen |

## Aufruf

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\<SCRIPT>.ps1 <PARAMETER>
```

### Beispiele

```powershell
# Ungelesene Mails auflisten (erste 20)
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\mail-list.ps1 -Unread -Compact

# Seite 2 (Mails 21-40)
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\mail-list.ps1 -Unread -Compact -Skip 20

# Absender-Übersicht der Inbox
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\mail-list-senders.ps1

# Mails von einem bestimmten Absender suchen
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\mail-search.ps1 -Sender "github.com"

# Termine der nächsten 7 Tage
powershell -NoProfile -ExecutionPolicy Bypass -STA -File tools\outlook\calendar-list.ps1 -Days 7
```

## Ausgabe

Alle Tools geben **JSON** zurück. `EntryID` ist der eindeutige Schlüssel für Mails und Termine.

## Lizenz

MIT
