# Gmail Autosort (Google Sheets → Gmail)

Sortiert deinen Gmail-Posteingang automatisch einmal pro Tag anhand einer übersichtlichen Regeltabelle in Google Sheets – inklusive **Turbo-Suche über den Gmail-Index** (für große Posteingänge mit tausenden Mails), **„Anleitung & Legende (für Dummies)“** direkt im Sheet, **Testmodus (Dry-Run)**, **72-Stunden-Schonfrist**, **Stern-Schutz** und **Tippfehler-Schutz für Labels**.

## Projektdateien
- `Code.gs` – das komplette Google Apps Script zum direkten Einfügen in dein Google Sheet.
- `tests/autosort.test.mjs` – automatisierte lokale Tests (Node.js) für Suchsyntax, Priorität, 72h-Frist, Pagination und Schutzmechanismen.

---

## Einrichtung in 5 Minuten

### 1. Neues Google Sheet anlegen & Skript einfügen
1. Öffne [sheets.new](https://sheets.new) und gib der Tabelle einen Namen, z. B. **„Gmail Autosort“**.
2. Klicke oben im Menü auf **Erweiterungen → Apps Script**.
3. Lösche den kurzen Beispielcode (`function myFunction() {}`) im Editor.
4. Kopiere den kompletten Inhalt von `Code.gs` hinein und speichere (`Strg + S`).
5. Lade dein Google Sheet im Browser neu (`F5`). Nach ein paar Sekunden erscheint oben das neue Menü **„Gmail Autosort“**.

### 2. Tabs & Legende automatisch anlegen
1. Klicke im Google Sheet auf **Gmail Autosort → 1. Sheet einrichten (Setup)**.
2. Beim allerersten Start fragt Google nach Berechtigungen für dein eigenes Skript:
   - Klicke auf **Weiter** → dein Google-Konto wählen → **Erweitert** → **Zu [Projektname] wechseln (unsicher)** → **Zulassen**.
   - *(Hinweis: Diese Meldung erscheint bei jedem privaten Google Apps Script – der Code läuft ausschließlich in deinem eigenen Google-Konto.)*
3. Das Skript erstellt automatisch 4 Tabs:
   - **Regeln** – deine Sortierregeln (mit 3 pausierten Beispielen zum Abschauen)
   - **Anleitung & Legende** – ausführlicher Spickzettel für alle Befehle, Spalten und Sonderzeichen
   - **Einstellungen** – 72h-Standardfrist, Uhrzeit, Stern-Schutz, Limits
   - **Log** – Protokoll aller Läufe inkl. klickbarem Link zu jeder betroffenen Mail

### 3. Regeln pflegen, testen & Automatik einschalten
1. **Gmail Autosort → 2. Gmail-Labels aktualisieren** klicken (lädt alle deine existierenden Gmail-Ordner als Dropdown in die Spalte `Ziel-Label`).
2. Im Tab **Regeln** deine Regeln eintragen und vorne den Haken bei **Aktiv** setzen.
3. **Gmail Autosort → 3. Testlauf starten (Dry-Run)** klicken und im Tab **Log** prüfen, welche Mails verschoben oder gelöscht *würden* (100 % sicher, verändert keine Mails).
4. Im Tab **Einstellungen** bei Bedarf die gewünschte tägliche Uhrzeit anpassen (Standard: `3` = zwischen 03:00 und 04:00 Uhr).
5. **Gmail Autosort → 5. Täglichen Trigger einrichten** klicken – fertig!

---

## Kurzübersicht Suchsyntax (steht auch komplett im Tab „Anleitung & Legende“)
| Schreibweise | Bedeutung | Beispiel |
|---|---|---|
| `wort` | enthält (Groß-/Kleinschreibung egal) | `amazon` |
| `a \| b` | ODER – mindestens ein Begriff muss vorkommen | `amazon \| amzn` |
| `!wort` | NICHT / Ausschluss | `!werbung` |
| `a \| b \| !c` | Kombination: `a` oder `b`, aber nicht `c` | `amazon \| amzn \| !angebote` |
| Mehrere Spalten | UND – alle ausgefüllten Spalten einer Zeile müssen passen | Absender `amazon` + Betreff `rechnung` |
| `/muster/` | Regex (case-insensitive, auch `!/muster/`) | `/bestellung\s+#\d+/` |

---

## Lokale Tests ausführen
Voraussetzung: Node.js (ab Version 18, keine externen Pakete nötig).

```powershell
node --test
```
