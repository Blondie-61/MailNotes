# MailNotes 1.5.0.0

**Wichtige Gedanken dürfen jetzt auf dem Schreibtisch bleiben.**

9. Dezember 2026 · Windows **1.5.0.0** · macOS **1.5.0**

## Neu: eigenständige Desktop-Haftnotizen

Eine MailNotes-Notiz lässt sich als Haftnotiz auf dem Bildschirm ablegen. Die Kopie übernimmt Text, Markdown, eingebettete Bilder sowie Mail-, Web- und Dateiverknüpfungen. Sie kann anschließend unabhängig bearbeitet werden; die ursprüngliche E-Mail-Notiz bleibt unverändert. Zwischen beiden besteht keine Synchronisation.

- **Direkt aus Outlook:** Strg+Klick auf das Symbol des großen Editors erstellt eine weiße Haftnotiz. Auf dem Mac heißt die Taste **Ctrl**.
- **Aus dem großen Editor:** Eine von acht dezenten Hintergrundfarben wählen und **„Als Haftnotiz kopieren“** anklicken. Ohne Farbauswahl ist der Hintergrund weiß.
- Änderungen an Haftnotizen werden automatisch gespeichert. Größe, Position, Farbe und die Einstellung **„Immer im Vordergrund“** bleiben erhalten.
- Wiedervorlage, Erledigt-Status, Favorit, Bearbeitungssperre und Versionsverlauf werden nicht in die unabhängige Kopie übernommen.

Ist dieselbe Notiz gerade im großen Editor geöffnet, diesen zunächst schließen. So entsteht die Direktkopie aus dem fertig gespeicherten Stand.

## Kompakte Fenster, einfache Verwaltung

Die Haftnotizen kommen auf Windows und macOS ohne sichtbare Systemtitelleiste aus. Am Betreff lassen sie sich verschieben.

| Aktion | Ergebnis |
| --- | --- |
| Doppelklick auf den Betreff | Auf Kopfzeilenhöhe einklappen; erneut doppelklicken zum Aufklappen. Die obere linke Ecke bleibt stehen. |
| Pin anklicken | Im Vordergrund halten. Der aktive Pin ist blau und zusätzlich ausgefüllt. |
| Farbkreis anklicken | Hintergrund ändern. Ein eingeklappter Zettel öffnet sich kurz für die Palette und klappt nach Auswahl oder Abbruch wieder ein. |
| Auf **×** klicken | Nur schließen beziehungsweise ausblenden. Die Kopie bleibt gespeichert. |
| **Strg+Klick auf ×** | Die Kopie nach Bestätigung dauerhaft löschen; auf dem Mac **Ctrl+Klick**. |
| Menü-/Tray-Symbol → **Haftnotizen** | Gespeicherte Kopien nach Betreff öffnen. Ein Häkchen kennzeichnet geöffnete Fenster. |
| **Haftnotizen → Verwalten …** | Alle Kopien anzeigen, wieder öffnen oder nach Bestätigung dauerhaft löschen. |

Die Verwaltung zeigt bei künftig geschlossenen Kopien auch **Datum und Uhrzeit des Schließens**. Bei alten Kopien ohne protokollierten Zeitpunkt wird kein Datum erfunden. Beim nächsten Schließen wird es erfasst.

## Links bleiben erreichbar

Dateiverknüpfungen werden als eigene Verweise in die Haftnotiz übernommen. Die Dateien selbst werden nicht kopiert und bleiben an ihrem bisherigen Speicherort. Fehlende Dateien werden gemeldet; ein Verweis lässt sich aus der Kopie entfernen, ohne die ursprüngliche E-Mail-Notiz oder die Datei zu verändern.

Über das Mail-Symbol kann die zugehörige E-Mail aufgerufen werden. Dafür muss ein MailNotes-Taskpane im passenden Outlook-Postfach geöffnet sein.

## Verbesserte Bedienung

- **Cmd+A** im nativen Mac-Editor beziehungsweise **Strg+A** wählt den Notiztext aus, ohne Betreff und Bedienung mitzumarkieren.
- Strg-/Ctrl-Klick funktioniert auch dann, wenn Outlook den ersten Klick zur Fensteraktivierung benötigt.
- Die Farbauswahl und Escape schließen keine Haftnotiz unbeabsichtigt.
- Wiederöffnen, Fensterposition und unabhängiges Speichern wurden auf Windows und macOS mit isolierten Testdatenbanken geprüft. Der ausführliche manuelle Windows-Test folgt im Betatest.

## Update und Sicherung

Vor dem Update die laufenden Editor- und Haftnotizfenster schließen und den Agenten regulär beenden. Agent und vollständiges Add-in gemeinsam aktualisieren; danach die Outlook-Taskpanes neu laden, auch in separaten Mailfenstern.

**Haftnotizen liegen außerhalb der SQLite-Datenbank.** Die bisherigen automatischen Datenbanksicherungen enthalten ihre Texte und Bilder noch nicht. Für eine vollständige Sicherung zusätzlich den Ordner `StickyNotes` sichern:

- **Windows:** `%LOCALAPPDATA%\MailNotes\StickyNotes`
- **macOS:** `~/Library/Application Support/MailNotes/StickyNotes`

Für die Haftnotizen ist keine zusätzliche Datenbankschema-Änderung erforderlich. Vorhandene Notizen, Versionsstände und persönliche Einstellungen bleiben erhalten. Automatisches Sperren und Diagnose bleiben bei ihren bisherigen Einstellungen.

## Downloads

| Plattform | Paket |
| --- | --- |
| Windows | `MailNotesAgent-Setup-1.5.0.0.exe` |
| macOS · Apple Silicon | `MailNotesAgent-1.5.0-macOS-arm64.dmg` |
| Vollständiges Outlook-Add-in | `MailNotes-AddIn-1.5.0.0.zip` |
| Prüfpunkte für den Betatest | `Windows-Pruefliste-1.5.0.0.md` |

Die Mac-App ist lokal signiert und nicht notarisiert. Das DMG unterstützt Apple Silicon; der Autostart bleibt bei der Standardinstallation ausgeschaltet. Unter Windows benötigt der native Editor die Microsoft Edge WebView2 Runtime. Prüfsummen aller Downloads stehen in `SHA256SUMS.txt`.
