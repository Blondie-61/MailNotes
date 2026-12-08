# Windows-Prüfliste · MailNotes 1.4.2.0

Für jeden Fehler bitte Mail/Fenster, Schritte, erwartetes und tatsächliches Verhalten sowie Build aus „i“ notieren. Wiederherstellung und Löschtests möglichst mit einer Testdatenbank durchführen.

## 1. Installation und Bestand

- [ ] Datenbank sichern, großen Editor und Agent regulär schließen, Setup 1.4.2.0 installieren.
- [ ] Agent startet einmal; „i“ meldet 1.4.2.0. Alle Taskpanes einschließlich separater Mailfenster neu laden.
- [ ] Vorhandene Notizen, Bilder, Datei-/Maillinks, Favoriten, Tags, Personen, Wiedervorlagen und Versionen sind vorhanden.
- [ ] Einstellungen einschließlich Symbolauswahl und automatischer Sperre sind erhalten. Autostart verhält sich wie zuvor eingestellt.

## 2. Großer Editor und Speicherung

- [ ] Eine vorhandene Notiz über die vier Ecken öffnen. Fenster vergrößern/verkleinern; Text und Aktionen bleiben bedienbar.
- [ ] Text eingeben, ändern, formatieren und nach einer Tipp-Pause über Fensterschließen zurückkehren: aktueller Stand erscheint im Taskpane.
- [ ] Auch über das Editor-Symbol schließen und erneut öffnen: Inhalt bleibt erhalten.
- [ ] Eine Mail ohne Notiz im großen Editor öffnen, eine Notiz schreiben, schließen und erneut aufrufen.
- [ ] Während Notiz A extern offen ist, in Outlook Mail B auswählen: B bleibt unabhängig bedienbar; der große Editor zeigt weiterhin A.
- [ ] Datei(en) aus dem Explorer ins Editorfenster ziehen, auch aus verschiedenen Ordnern: Verknüpfungen erscheinen und lassen sich öffnen.
- [ ] Eine verknüpfte Testdatei verschieben/umbenennen: fehlender Link wird gemeldet; Notiz bleibt bedienbar. Originaldateien werden durch MailNotes nicht verschoben oder gelöscht.
- [ ] Falls ein Speicherfehler auftritt: Editor bleibt offen, Hinweis sichtbar; nach Beheben erneut schließen. Nicht absichtlich die produktive Datenbank beschädigen.

## 3. Schreibschutz und automatische Sperre

- [ ] Während A extern offen ist, A im ursprünglichen Taskpane prüfen: keine parallele Bearbeitung.
- [ ] Dieselbe Mail zusätzlich in einem neuen Outlook-Fenster öffnen: auch dort schreibgeschützt.
- [ ] Großen Editor schließen: zusätzliche Fenster übernehmen den neuen Stand und geben die Bearbeitung wieder frei, sofern die Notiz nicht ausdrücklich gesperrt ist.
- [ ] Notiz über das Schloss sperren: Text/Formatierung und Änderungen an Links/Favorit/WVL sind gesperrt; Lesen, Markieren und Kopieren bleiben möglich.
- [ ] Entsperren: Bearbeitung wieder möglich. Erfolgshinweise verschwinden nach etwa zwei Sekunden.
- [ ] Automatische Sperre unter „i“ **aus**: Änderung und Mailwechsel sperren nicht automatisch.
- [ ] Automatische Sperre **an**: Text ändern, andere Mail ohne Notiz wählen, zurückkehren → Notiz gesperrt.
- [ ] Dasselbe mit einer anderen Mail mit Notiz wiederholen.
- [ ] Gesperrte Notiz nur entsperren und lesen, dann Mail wechseln → wieder gesperrt, auch ohne Textänderung.
- [ ] Automatische Sperre im großen Editor prüfen: nach Bearbeiten oder bewusstem Entsperren schließen → gesperrter gespeicherter Stand.

## 4. Formatierung und Eingabe

- [ ] Mehrere Zeilen markieren: Fett, Kursiv, Unterstreichen, Durchstreichen, Farben und kleine/sehr kleine Schrift setzen und zurücknehmen. Kein Zeichenverlust.
- [ ] Aufgaben-Dropdown: offen/erledigt einfügen, in der Vorschau abhaken, erneut laden → Zustand erhalten.
- [ ] Listen-Dropdown: Aufzählung/Nummerierung setzen und entfernen, auch bei mehrzeiligem Fließtext.
- [ ] Zwei Leerzeichen markieren → Leiste erscheint. Trennlinie einfügen, auch auf einer Leerzeile zwischen Texten → Nachbartext bleibt erhalten.
- [ ] Überschriften-/Listen-/Aufgaben-/Farbmenüs öffnen, Auswahl bedienen, mit Escape und Klick außerhalb schließen. Auf schmalem Taskpane nicht abgeschnitten.
- [ ] Bild über Zwischenablage und Bildschaltfläche einfügen; Escaping sowie verschachtelte Formatierung prüfen.
- [ ] Tags und Personen mit TAB vervollständigen; Hervorhebung bleibt nach Fokuswechsel erhalten.
- [ ] Zügig tippen und markieren, während gespeichert wird: keine verlorenen Tasten oder springende Auswahl.
- [ ] Andere Mail auswählen → Notiz startet in der Vorschau, nicht im Rohtextmodus.

## 5. Maillinks und Statusanzeigen

- [ ] Mail-Link merken, in einer anderen Notiz hinzufügen und öffnen. Doppelte Links werden erkannt.
- [ ] Maillink aus dem großen Editor anklicken, während das zugehörige Outlook-Taskpane geöffnet bleibt → Zielmail öffnet sich in Outlook; ursprüngliche Editor-Notiz bleibt erhalten.
- [ ] Link in ein anderes Postfach: Dialogtexte und „Abbrechen“ passen auch bei schmaler Breite. Abbrechen, Postfachwechsel und Webbrowser-Alternative prüfen.
- [ ] Ohne Meldung sind beide Statuszeilen ohne Strich und Leerraum ausgeblendet. Link-Erfolgshinweise verschwinden wieder; Fehler bleiben lesbar.

## 6. Versionen, Wiedervorlagen und Löschen

- [ ] Mit Versionierung eine Notiz im kleinen und großen Editor ändern und verlassen: abgeschlossener Stand vorhanden, Zwischen-Autosaves erzeugen keine unnötigen endgültigen Versionen.
- [ ] Alte Version ansehen, Text kopieren und vergleichen. Alte Version lässt sich nicht direkt bearbeiten; Wiederherstellen erhält einen Rückweg und übernimmt keine alte WVL/Erledigung.
- [ ] Versionierung aus: keine neuen Versionen; Datum/Zeit der letzten Speicherung erscheint, vorhandene Historie bleibt erreichbar.
- [ ] Zukünftige/fällige/erledigte WVL mit Filtern und Zählern prüfen. Vorzeitig erledigte Notiz mit späterem WVL-Termin bleibt grau und erzeugt keine aktive Erinnerung.
- [ ] Neue WVL setzen/verschieben, Uhrzeit erreichen lassen: interne Anzeige und Windows-Systemmitteilung prüfen.
- [ ] Testnotiz löschen: WVL, Erledigt, Favorit, Bilder, Links und Zuordnungen verschwinden; Originaldateien bleiben. Löschsicherung im Verlauf heißt „Stand vor dem Löschen“.
- [ ] Testdatenbank sichern/wiederherstellen und prüfen, dass Inhalt, Bilder, Links, Sperren und Historie zusammenpassen.

## 7. Symbole, Update und Dauerlauf

- [ ] Monochromes/farbiges Tray-Symbol wechseln; Taskpane- und Programmsymbol korrekt. Gesetztes Schloss/Favorit/WVL haben die vereinbarten Zustandsfarben.
- [ ] Bei verfügbarem Update: orangefarbenes Badge und Hinweis „Ein Update ist verfügbar“.
- [ ] Ohne aktivierte Diagnose keine zusätzlichen Ablaufprotokolle; normale Bedienung ohne Diagnoseflächen testen.
- [ ] Mehrere Mails und Fenster wiederholt wechseln, großen Editor mehrmals öffnen/schließen; anschließend längerer Betrieb einschließlich Sperren/Standby/Fortsetzen und Nachtlauf.
