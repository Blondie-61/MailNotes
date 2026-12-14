# MailNotes Add-in: ein vollständiger Projektordner

Dieser Ordner ist die einzige bearbeitbare Add-in-Codebasis. Er enthält Quellen, Icons, deutsche/englische/niederländische Kataloge, Tests, Konfiguration, Build-Skripte, Lockdatei und Git-Historie. Der Agent-Code gehört in das separate Windows-VM-Projekt `C:\Delphi-Projekte\Blondie\MailNotesAgent`.

## Auf einem anderen Rechner weiterarbeiten

1. Node.js/npm und Git installieren.
2. Den vollständigen Projektordner einschließlich verstecktem `.git` übertragen. Auch nicht eingecheckte Dateien gehören dazu. Für eine bereinigte Kopie: `node scripts/portable-project.cjs /Pfad/MailNotes-Uebergabe` (neues Ziel außerhalb des Projekts).
3. Im übertragenen Ordner `npm ci` ausführen. `node_modules` ist rechnerabhängig und wird neu aufgebaut; `package-lock.json` legt die Versionen fest.
4. `npm run build` und `npm run test:i18n` ausführen. Ergebnis: `dist/` mit vollständigem, geprüftem Paket. Auf macOS wird das Live-Add-in automatisch aktualisiert. Für einen reinen Kontroll-Build `MAILNOTES_SKIP_DEPLOY=1 npm run build` verwenden (PowerShell: `$env:MAILNOTES_SKIP_DEPLOY='1'`).

`SOURCE-SHA256.json` in einer Übergabe dokumentiert die übertragenen Quelldateien. Nach Weiterentwicklung die nächste Übergabe frisch erzeugen.

## Übergabe an das Agent-Projekt

Ein fertiges Add-in ist im Agent-Projekt eine Paketkopie, keine zweite Web-Codebasis:

```sh
node scripts/addin-package.cjs deploy dist "/Pfad/zum/Agent-Projekt/Resources/AddIn"
```

Alternativ unter Windows im Agent-Projekt `Setup\BuildSetup.cmd "Pfad\zum\MailNotes\dist"` ausführen (für diesen Import ist Node.js nötig). Die Dateien immer als vollständiges, geprüftes Paket übertragen. Die normalen Agent-Builds benötigen keine alten Ordner unter `Documents/Codex`.

`docs/` enthält bewusst die GitHub-Pages-Ausgabe und Release-Dokumente. `dist/` ist ein neu erzeugbares Build-Ergebnis. `node_modules/` bleibt als Arbeitscache lokal und gehört nicht zur Übergabe. Die frühere Kopie `Addin/`, eine lose SQLite-Laufzeitbibliothek und Finder-Beigaben wurden zunächst in den Temp-Ordner verschoben.

Persönliche Daten unter `Library/Application Support/MailNotes` beziehungsweise im Windows-Benutzerprofil werden unabhängig davon über die MailNotes-Sicherung übertragen. Sie werden bei der Projektbereinigung nicht verändert.
