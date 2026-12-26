#!/bin/bash
# Assembles "PDF Notes Maker.app" from the files in this repo.
set -euo pipefail
cd "$(dirname "$0")"
C="dist/PDF Notes Maker.app/Contents"
rm -rf "dist/PDF Notes Maker.app"
mkdir -p "$C/MacOS" "$C/Resources"
cp app/Info.plist "$C/"
cp app/launcher "$C/MacOS/launcher"
chmod +x "$C/MacOS/launcher"
cp app/AppIcon.icns pdf_notes_maker.py pdf_notes_to_pages.py "$C/Resources/"
echo "Built dist/PDF Notes Maker.app"
