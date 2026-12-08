# MailNotes 1.4.2.0

**Mehr Platz für Gedanken. Mehr Schutz für Notizen.**

8. Dezember 2026 · Windows **1.4.2.0** · macOS **1.4.2**

## Ein eigener großer Editor

Notizen lassen sich über das Symbol mit den vier Ecken neben dem Versionsverlauf in einem großen, separaten Fenster öffnen. Dort stehen dieselbe Formatierungsleiste, Bilder, Aufgaben, Versionen, Wiedervorlagen und Favoriten zur Verfügung.

- Änderungen werden automatisch gespeichert. Beim Schließen wird die Bearbeitung einschließlich Versionsabschluss und optionaler automatischer Sperre abgeschlossen.
- Bei einem Speicherfehler bleibt das Fenster offen; ein ungespeicherter Stand wird nicht einfach verworfen.
- Dieselbe Notiz ist währenddessen in allen Outlook-Taskpanes schreibgeschützt – auch in neu geöffneten Mailfenstern. Der Agent weist konkurrierende Änderungen zusätzlich ab.
- Dateien können im nativen Editor als Verknüpfungen erfasst werden. Die Originaldateien bleiben an ihrem Speicherort.
- Maillinks werden an das geöffnete Outlook-Taskpane übergeben und dort mit der vorhandenen Postfachprüfung geöffnet. Der große Editor bleibt bei seiner ursprünglichen Notiz.

Unter Windows benötigt der große Editor die Microsoft Edge WebView2 Runtime. Der Loader und seine Lizenz werden mitgeliefert; die Runtime selbst muss installiert sein. macOS verwendet das vorhandene WebKit.

## Notizen sperren – auch automatisch

Das Schloss schützt eine Notiz vor versehentlichen Änderungen. Gesperrte Notizen bleiben lesbar und kopierbar. Der Schutz ist keine Verschlüsselung.

Unter **i** kann optional **„Nach Bearbeitung oder Entsperren automatisch sperren“** aktiviert werden. Damit wird auch eine bewusst entsperrte und anschließend nur gelesene Notiz beim Verlassen wieder gesperrt. Die Option ist standardmäßig aus; vorhandene Einstellungen bleiben erhalten.

## Ein aufgeräumter Editor

- Offene und erledigte Aufgaben teilen sich ein Dropdown in der Formatierungsleiste.
- Die Leiste erscheint auch bei markierten Leerzeichen. Eine Trennlinie lässt sich damit in einer Leerzeile einfügen; bei vorhandenen Textzeilen entsteht sie darunter, ohne Text zu entfernen.
- Beim Wechsel zu einer anderen Mail startet die Notiz wieder in der Vorschau.
- Unveränderte Statusabfragen setzen den Eingabestatus nicht mehr erneut und stören dadurch keine laufende Eingabe.
- Leere Statuszeilen einschließlich ihrer Platzhalter und Abstände entfallen. Sperr- und Entsperrbestätigungen verschwinden nach zwei Sekunden; Fehler bleiben sichtbar.
- Der Dialog für Maillinks in einem anderen Postfach verteilt seine Buttons bei wenig Platz auf mehrere Zeilen.
- Sicherungen im Versionsverlauf, die beim Löschen entstanden sind, heißen nun **„Stand vor dem Löschen“**.

## Neue Symbole

MailNotes erhält überarbeitete Symbole ohne den bisherigen grünen Haken. Das Menü-/Tray-Symbol kann monochrom oder farbig erscheinen; Programm und Taskpane verwenden das farbige Logo. Ein verfügbares Update wird mit einem orangefarbenen Badge angezeigt. Zustandsfarben an Schloss, Wiedervorlage und Favorit machen gesetzte Eigenschaften erkennbar.

## Diagnose und Daten

Zusätzliche Ablaufprotokolle erfordern im Release ausdrücklich aktivierte Diagnose (`[Debug] Enabled=1`). Fehlerprotokolle bleiben verfügbar. Neue Installationen starten mit ausgeschalteter Diagnose; bestehende Einstellungen werden nicht zurückgesetzt.

Die Datenbank wird bei Bedarf auf **Schema 13** erweitert. Bestehende Notizen, Links, Versionen und Einstellungen bleiben erhalten. Die mitgelieferte Datenbankvorlage ist leer.

## Installation

| Plattform | Paket |
| --- | --- |
| Windows | `MailNotesAgent-Setup-1.4.2.0.exe` |
| macOS · Apple Silicon | `MailNotesAgent-1.4.2-macOS-arm64.dmg` |
| Vollständiges Add-in | `MailNotes-AddIn-1.4.2.0.zip` |

Vor dem Update die Datenbank sichern und den großen Editor sowie den laufenden Agenten regulär schließen. Das Add-in als vollständiges Paket aktualisieren und anschließend alle Taskpanes neu laden, auch in separaten Mailfenstern.

Die Mac-App ist lokal signiert und nicht notarisiert; sie unterstützt Apple Silicon. Der Autostart bleibt bei der Standardinstallation ausgeschaltet.

Dieser öffentliche, reguläre Release wird von der Updateprüfung berücksichtigt. Die automatisierten Prüfungen sind dokumentiert; die ausführliche manuelle Windows-Prüfung der neuen Funktionen erfolgt anhand der beiliegenden Checkliste.
