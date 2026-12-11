# MailNotes 1.5.2.1

Desktop-Haftnotizen bekommen Kontext: Sie können sich passend zu einem Fenster einblenden und zu einem Termin wieder melden.

## Neu für Desktop-Haftnotizen

- **Fensterzuordnung:** Geöffnete Fenster nach App gruppiert auswählen und nach App, Fenstertitel oder Pfad suchen. Mehrere Ziele sind möglich; ein passendes Ziel reicht aus.
- **Vordergrund nach Wunsch:** Standardmäßig muss das zugeordnete Fenster im Vordergrund sein. Diese Bedingung lässt sich abschalten.
- **Erinnern und Schlummern:** Datum und Uhrzeit eingeben oder eine Schlummerdauer wählen. Ein zukünftiger Termin speichert die Notiz und blendet sie aus – auch bei angepinnten Notizen und beim Speichern mit **ENTER**.
- **Schlummerzeiten anpassen:** Die Vorgaben stehen unter `[DesktopNotes]` in `SnoozeMinutes`. Standard: 5, 15, 30 und 60 Minuten sowie 2, 5, 8 und 24 Stunden.

Zum Termin wird die Haftnotiz wieder angezeigt. Eine gesetzte Fensterzuordnung bleibt dabei maßgeblich: Passt das Fenster gerade nicht, wartet die Notiz auf den passenden Kontext. Manuelles Öffnen über das Menü bleibt möglich; der Erinnerungstermin bleibt erhalten.

## Übersicht und Bedienung

- Ein Klick auf eine Haftnotiz im Menü schaltet sie ein oder aus. Wartende Fensterzuordnungen sind gekennzeichnet.
- Die Verwaltung öffnet auf dem aktuellen macOS-Space und zeigt gesetzte Erinnerungstermine an.
- Kleinere Haftnotizfenster sind möglich. Einstellungsdialoge erhalten vorübergehend mehr Platz; anschließend kehrt die Notiz zu ihrer vorherigen Größe zurück.
- Die Fensterliste wächst mit dem Dialog. Ein erledigter Freigabehinweis verschwindet nach erkannter Berechtigung.

## Korrekturen

- Ein Strg-Klick im Mac-Taskpane erstellt nur noch **eine** Desktopkopie, auch wenn macOS Klick und Kontextmenü für dieselbe Mausaktion liefert.
- Zugeordnete Mac-Haftnotizen können auf dem passenden Space erscheinen, ohne der aktiven App den Tastaturfokus zu nehmen.
- Der Agent-Link im Mac-Infofenster zeigt auf das vollständige App-Paket und markiert es im richtigen Finder-Ordner.
- Das App-Ordnerdatum wird beim Paketbau aktualisiert.

## Hinweise zum Update

**macOS:** Für die Fensterzuordnung benötigt MailNotesAgent die Freigabe unter **Datenschutz & Sicherheit → Gerätesteuerung und Datenzugriff**; auf anderen macOS-Versionen heißt der Bereich **Bedienungshilfen**. Nach einem Update kann eine erneute Freigabe nötig sein. Wird sie trotz aktivierter Einstellung nicht erkannt, den Agenten regulär beenden und dieselbe App erneut starten. Beim manuellen Hinzufügen das vollständige `MailNotesAgent.app` auswählen.

**Sicherung:** Vor dem Update eine Datenbanksicherung erstellen. Desktop-Haftnotizen liegen separat im Ordner `StickyNotes` unter dem MailNotes-Datenverzeichnis. Diesen Ordner zusätzlich sichern; die automatische SQLite-Sicherung enthält ihn noch nicht.

Die Diagnose ist standardmäßig ausgeschaltet. Bestehende Einstellungen bleiben erhalten.

**Versionen:** Windows-Agent und Add-in **1.5.2.1** · macOS-App-Paket **1.5.2** (Apple Silicon).
