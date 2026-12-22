#!/bin/bash
# Needs an X server, for example: xvfb-run -s "-screen 0 1280x800x24" bash tests/picture.sh
set -e
cd "$(dirname "$0")/.."
P=$(mktemp -d); E="-env:UserInstallation=file://$P"
unopkg add -s "$E" dist/SumThingWrong.oxt
SAL_USE_VCLPLUGIN=gtk3 soffice "$E" --norestore --nologo --nofirststartwizard --accept="pipe,name=picture;urp" &
timeout 90 python3 tests/picture.py dist/window.png
pkill -f "$P" || true
