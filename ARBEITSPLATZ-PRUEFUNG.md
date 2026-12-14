# Portabler MailNotes-Arbeitsstand – geprüft am 14.12.2026

## Verbindliche Arbeitsorte

- Agent: `C:\Delphi-Projekte\Blondie\MailNotesAgent` in der VM, mit Quellen, Tests, Fremdquellen, Runtime, Icons/Original-Artwork und Build-/Exportskripten.
- SDK-Linkercache für den Agenten: `C:\Delphi-SDKs\MacOSX26.5.sdk`. Die benötigten Bibliotheken und alle ermittelten transitiven Abhängigkeiten sind lokal; `MAILNOTES-LINK-CACHE.json` dokumentiert die Dateien und Prüfsummen. Das ursprüngliche vollständige Mac-SDK bleibt erhalten.
- Add-in: `~/MailNotes`, mit Quellen, Sprachkatalogen, Assets, Lockdatei, Git-Historie und Exportskript.

## Bestandene Prüfungen

1. Add-in aus sauberer Übergabekopie: frisches `npm ci`, Produktionsbuild, TypeScript, Sprachkataloge, Browserprüfung einschließlich Sprachwechsel, Quell-Prüfsummen.
2. Agent aus vollständiger Exportkopie an anderem Pfad: Neuaufbau für Win64 und macOS-ARM64 mit projektlokalen IndySecOpenSSL-Quellen.
3. Native isolierte Sprach-, HTTP- und Neustart-Schutztests.
4. Abschließender Mac-Build verwendet ausdrücklich `C:\Delphi-SDKs`, nicht den Mac-Home-SDK-Ordner.
5. Normales Windows-Setup neu gebaut; Mac-App und DMG vollständig aus Projektdateien neu erstellt. DMG zusätzlich schreibgeschützt geprüft: Signatur, Version 1.6.0.2, Sprachen, identisches aktuelles Add-in, Runtime-Bibliotheken und leere, integre Vorlagendatenbank.
6. Git-Integrität beider Projekte geprüft. Ungültige Finder-Beigaben im VM-Git wurden mit Rücknahmemöglichkeit ausgelagert; echte Objekte und Historie bleiben erhalten.
7. Die Dateien der veröffentlichten Web-Kopie stimmen wieder mit deren vorhandenen Paket-Prüfsummen überein; Release-Markdown blieb erhalten. Der aktuelle neue Build liegt vollständig in `dist` und im Agent-Paket.

Die Entwicklungsumgebung (lizenzierter Delphi-Compiler, SDK-Registrierung, Inno Setup bzw. Node.js) bleibt Voraussetzung. Für einen Arbeitsplatzwechsel die vollständige VM und den Add-in-Ordner mitnehmen oder die dokumentierten Projekt-Exporte verwenden; diese enthalten auch lokale, noch nicht eingecheckte Änderungen. Persönliche Laufzeitdaten separat sichern/übertragen.

## Vorläufig aufbewahrt

Alte Arbeitskopien und Testausgaben liegen unter `Documents/Codex/MailNotes-Temp-2026-12-14` sowie `C:\Delphi-Projekte\Blondie\MailNotesAgent-Temp-2026-12-14`. Verschiebeprotokolle ermöglichen die Rücknahme. Nach den praktischen Tests können diese Ordner entfernt werden.

Die installierte App und persönlichen MailNotes-Daten wurden bei der Bereinigung nicht aktualisiert oder geändert. Kein Push oder Release ausgeführt.
