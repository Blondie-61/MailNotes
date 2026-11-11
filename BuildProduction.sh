#!/bin/bash

set -e

cd "$(dirname "$0")"

echo
echo "========================================"
echo "  MailNotes Production Build"
echo "========================================"
echo

echo "[1/3] Webpack Production Build..."
npm run build

echo
echo "[2/3] GitHub-Pages-Verzeichnis aktualisieren..."
node scripts/addin-package.cjs deploy dist docs

echo
echo "[3/3] Build-Pruefsummen pruefen..."
node scripts/addin-package.cjs validate dist

echo
echo "========================================"
echo "  Production Build erfolgreich"
echo "========================================"
echo
echo "Ausgabe:"
echo "  dist/"
echo "  docs/"
echo
