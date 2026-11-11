MailNotes Outlook Add-in – eine Codebasis
=========================================

Zentrale Konfiguration
----------------------
Alle Unterschiede zwischen Test/Entwicklung und Echtbetrieb stehen in:

  mailnotes.config.js

Development
-----------
Start:

  npm run dev-server

Webpack wird mit --mode development gestartet. Das Taskpane verwendet /api;
der webpack-dev-server leitet die Aufrufe an development.proxyTarget weiter.
Wenn der Agent in der Windows-VM läuft, dort z.B. eintragen:

  proxyTarget: "http://10.211.55.7:48571"

Production
----------
Build:

  BuildProduction.cmd

oder:

  npm run build

Webpack wird mit --mode production gestartet. Das Taskpane verwendet direkt
production.agentUrl. Das Manifest wird beim Build automatisch von localhost
auf production.baseUrl umgeschrieben.

Es gibt KEINE zweite Quellcodekopie für Production.

Deployment vollstaendiger Builds
--------------------------------
npm run build erzeugt dist/ mit output.clean und fuehrt postbuild aus.
scripts/deploy-addin.js erstellt addin-build.json mit Dateiliste und SHA-256.
Die Paketpruefung und Ordnerumschaltung stehen in scripts/addin-package.cjs.

Auf macOS installiert postbuild das vollstaendige Paket nach
~/Library/Application Support/MailNotes/Addin. Vor der Aktivierung wird
eine Staging-Kopie geprueft. Bei einem Fehler bleibt das bisherige Paket
erhalten bzw. wird zurueckgesetzt. Einen vorhandenen .staging-Ordner
nach einem Prozessabbruch zuerst pruefen und wiederherstellen. Ein regulaerer
.rollback-Ordner wird erst nach erfolgreicher Pruefung des Live-Pakets ersetzt.

Optional kann MAILNOTES_AGENT_ADDIN auf den Ordner Resources/Addin im
Agent-Quellprojekt zeigen. Dann exportiert postbuild dasselbe gepruefte
Paket auch dorthin. Ohne diesen Wert erfolgt kein Agent-Export.

Unter Windows importiert das Agent-Projekt das fertige Paket mit
  node Setup/addin-package.cjs deploy Z:/MailNotes/dist Resources/Addin
oder
  Setup/BuildSetup.cmd Z:/MailNotes/dist

HTML, JavaScript oder CSS nicht einzeln nachkopieren. Nach manuellen
Aenderungen im dist/-Ordner einen neuen Production-Build erzeugen.
