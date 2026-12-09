# MailNotes 1.5.0.0 – Windows-Prüfliste

## Vorher und Installation

- [ ] Datenbank sichern; vorhandenen Ordner `%LOCALAPPDATA%\MailNotes\StickyNotes` zusätzlich sichern.
- [ ] Großen Editor und Haftnotizen schließen, Agent regulär beenden und Setup 1.5.0.0 installieren.
- [ ] Agent und Outlook-Taskpane melden 1.5.0.0; nur ein Agent läuft. Bestehende Einstellungen und Mailnotizen bleiben erhalten.

## Kopien erstellen

- [ ] Im großen Editor eine Notiz mit Markdown, Aufgaben, Bild, Mail-/Weblink und Dateiverweis öffnen und als Haftnotiz kopieren.
- [ ] Ohne Farbauswahl ist die Kopie weiß; gewählte Farbe wird übernommen.
- [ ] Strg+Klick auf das Editor-Symbol erstellt direkt eine weiße Haftnotiz, ohne den großen Editor zu öffnen.
- [ ] Bei noch im großen Editor geöffneter Quellnotiz weist die Direktkopie auf das notwendige Schließen hin.
- [ ] Änderungen, Löschen und Aufgaben-Häkchen in der Kopie verändern die ursprüngliche Notiz nicht; spätere Änderungen am Original verändern die Kopie nicht.
- [ ] Wiedervorlage, Erledigt, Favorit, Sperre und Versionsverlauf werden nicht in die Kopie übernommen.

## Fenster und Eingabe

- [ ] Schreiben, Formatieren, Strg+A und Kopieren funktionieren; Änderungen überstehen Schließen und Wiederöffnen.
- [ ] Betreff zieht das Fenster; Doppelklick klappt auf Kopfzeilenhöhe ein und wieder aus. Die obere linke Ecke bleibt stehen und die ursprüngliche Höhe kehrt zurück.
- [ ] Aktiver Pin ist blau und gefüllt; Vordergrundverhalten entspricht dem Schalter.
- [ ] Alle acht Farben funktionieren. Auch eingeklappt: Farbpalette öffnet sich, Auswahl übernimmt Farbe und stellt die reduzierte Ansicht wieder her.
- [ ] Escape und Klick außerhalb schließen nur die Farbpalette; die Kopie bleibt erhalten und klappt gegebenenfalls zurück.
- [ ] Größe, Position, Farbe und Pin bleiben nach Wiederöffnen und Agent-Neustart erhalten. Sichtbare Kopien erscheinen beim Agentstart wieder.

## Schließen, Verwaltung und Löschen

- [ ] Normaler Klick auf × blendet nur aus. Menü-/Tray-Symbol → Haftnotizen öffnet die Kopie wieder.
- [ ] Geöffnete Kopien haben im Menü ein Häkchen; Auswahl bringt das vorhandene Fenster nach vorne.
- [ ] Verwalten zeigt alle Kopien. Neu geschlossene Kopien zeigen lokale Schließzeit; geöffnete Kopien zeigen „Geöffnet“.
- [ ] Eine alte Kopie ohne Schließzeit zeigt keinen erfundenen Zeitpunkt; nach Öffnen und erneutem Schließen ist die Zeit vorhanden.
- [ ] Strg+Klick auf × verlangt Bestätigung. Abbrechen behält die Kopie; Bestätigen löscht nur diese Kopie.
- [ ] Dauerhaftes Löschen aus „Verwalten …“ verlangt ebenfalls Bestätigung. Die ursprüngliche E-Mail-Notiz bleibt erhalten.

## Links und bisherige Funktionen

- [ ] Weblink und vorhandene lokale Datei öffnen sich. Verschobene/gelöschte Datei ergibt einen kurzen Hinweis.
- [ ] Entfernen eines Dateiverweises in der Kopie verändert weder Datei noch Quellnotiz.
- [ ] Mail-Symbol öffnet über das Taskpane die zugehörige Mail; anderes Postfach wird wie bisher behandelt.
- [ ] Erste Strg-Klicks nach Fensterwechsel funktionieren und lösen die Aktion nicht doppelt aus.
- [ ] Bisherige Mailnotizen: Sperre/automatisches Sperren, WVL/Erledigt, Versionsvorschau/-vergleich/-wiederherstellung, Tag-/Personensuche und großer Editor funktionieren weiterhin.
