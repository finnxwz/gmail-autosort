# Gmail Autosort

Ein Google Apps Script, das deinen Gmail-Posteingang einmal täglich anhand einer Regeltabelle in Google Sheets aufräumt. Passende E-Mails werden entweder mit einem vorhandenen Gmail-Label versehen und aus dem Posteingang archiviert oder in den Papierkorb verschoben.

## Funktionsumfang

- **Regelverwaltung in Google Sheets:** Alle Sortierregeln, Einstellungen und Protokolle liegen direkt in einem Sheet.
- **72-Stunden-Frist:** Neue E-Mails bleiben standardmäßig drei Tage im Posteingang liegen (bei Unterhaltungen zählt immer die letzte Nachricht). Einzelne Regeln können bei Bedarf ein eigenes Mindestalter festlegen.
- **Sicherheitsmechanismen:** Markierte Mails (mit Stern) werden übersprungen. Unbekannte Ziel-Labels werden nicht neu angelegt, sondern als Warnung protokolliert. Vor dem Live-Betrieb lässt sich jeder Lauf im Dry-Run testen.
- **Schnelle Suche bei großen Posteingängen:** Aktive Regeln werden über den Gmail-Suchindex vorgefiltert und gebündelt verarbeitet.

## Einrichtung

### 1. Google Sheet anlegen und Skript einfügen

1. Öffne [sheets.new](https://sheets.new) und gib der Tabelle einen Namen (z. B. `Gmail Autosort`).
2. Öffne oben im Menü **Erweiterungen : Apps Script**.
3. Entferne den vorhandenen Platzhaltercode (`function myFunction() {}`).
4. Kopiere den kompletten Inhalt aus `Code.gs` in den Editor und speichere (`Strg + S` bzw. *Projekt in Drive speichern*).
5. Lade das Google Sheet im Browser neu (`F5`). Nach wenigen Sekunden erscheint oben rechts neben *Hilfe* das Menü **Gmail Autosort**.

### 2. Tabs automatisch einrichten

1. Klicke im Sheet auf **Gmail Autosort : 1. Sheet einrichten (Setup)**.
2. Beim ersten Start fragt Google einmalig nach den Berechtigungen für dein eigenes Skript: **Weiter : Google-Konto wählen : Erweitert : Zu [Projektname] wechseln (unsicher) : Zulassen**.  
   *(Diese Meldung erscheint bei jedem privaten Apps-Script-Projekt. Das Skript läuft ausschließlich in deinem eigenen Google-Konto.)*
3. Das Setup erstellt vier Tabs:
   - **Regeln:** Deine Sortiertabelle mit drei deaktivierten Beispielzeilen.
   - **Anleitung & Legende:** Übersicht über alle Spalten, Menüpunkte und Suchbefehle direkt im Sheet.
   - **Einstellungen:** Mindestalter (Standard: 72 Stunden), tägliche Uhrzeit, Stern-Schutz und Limits.
   - **Log:** Protokoll aller Durchläufe mit direktem Link zu jeder bearbeiteten Mail.

### 3. Regeln anlegen, testen und Automatik starten

1. Klicke auf **Gmail Autosort : 2. Gmail-Labels aktualisieren**, um deine vorhandenen Gmail-Labels als Dropdown in die Spalte `Ziel-Label` zu laden.
2. Trage im Tab **Regeln** deine Regeln ein und setze links den Haken bei **Aktiv**.
3. Starte zum Prüfen zuerst **Gmail Autosort : 3. Testlauf starten (Dry-Run)** und kontrolliere die Treffer im Tab **Log** (dabei wird noch keine Mail verändert).
4. Passe im Tab **Einstellungen** bei Bedarf die tägliche Uhrzeit an (Standard: `3`, also zwischen 03:00 und 04:00 Uhr).
5. Aktiviere die Automatik über **Gmail Autosort : 5. Täglichen Trigger einrichten**.

## Suchsyntax

Die Regeln werden von oben nach unten ausgewertet; die erste passende aktive Regel gewinnt. Groß- und Kleinschreibung spielen bei allen Suchbegriffen keine Rolle.

### 1. Mehrere Spalten in einer Zeile (UND)

Alle ausgefüllten Suchspalten (`Absender`, `Betreff`, `Empfänger`, `Text`) müssen gleichzeitig zutreffen. Leere Spalten werden ignoriert. Im Alltag reicht es oft aus, nur `Absender` auszufüllen.

- Nur `Absender` = `amazon`: findet alle Mails von Amazon.
- `Absender` = `amazon` und `Betreff` = `rechnung`: findet nur Amazon-Mails mit „Rechnung“ im Betreff.

### 2. Begriffe innerhalb einer Zelle

Innerhalb einer einzelnen Zelle lassen sich Begriffe mit `|` (ODER) und `!` (Ausschluss) kombinieren:

| Eingabe | Bedeutung | Beispiel |
|---|---|---|
| `begriff` | Feld enthält den Text | `amazon` |
| `a \| b` | Mindestens einer der Begriffe kommt vor (ODER) | `traderepublic \| trade republic` |
| `!begriff` | Begriff darf nicht vorkommen (Ausschluss) | `!werbung` |
| `a \| b \| !c` | `a` oder `b` passt, aber `c` kommt nicht vor | `amazon \| amzn \| !angebote` |
| `/muster/` | Regulärer Ausdruck (optional, auch als `!/muster/`) | `/bestellung\s+#\d+/` |

*Hinweis zu `Absender`:* Geprüft wird die komplette „Von“-Zeile (Anzeigename, Teil vor dem `@` und Domain hinter dem `@`). Mit `@ebay.de` grenzt du gezielt auf die Domain ein, mit `newsletter@` auf den Teil vor dem `@`.
