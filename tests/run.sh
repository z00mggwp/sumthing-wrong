#!/bin/bash
# Installs the extension in a fresh profile and runs the tests in LibreOffice
set -e
cd "$(dirname "$0")/.."
python3 build.py
P=$(mktemp -d); E="-env:UserInstallation=file://$P"
unopkg add -s "$E" dist/SumThingWrong.oxt; unopkg list "$E" | grep -i identifier
soffice "$E" --headless --norestore --accept="pipe,name=sumthing;urp" & 
python3 tests/run.py
