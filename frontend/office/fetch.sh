#!/bin/sh
# Puts the editor files in public/office/ for `npm run dev`. Needs Docker; the production image
# builds its own copy, so `docker compose build` does not need this.
set -eu
cd "$(dirname "$0")/.."
docker build --target editors -t greek-office-editors ..
id="$(docker create greek-office-editors /none)"
rm -rf public/office
docker cp "$id:/." public/office
docker rm "$id" >/dev/null
rm -rf public/office/.dockerenv public/office/dev public/office/etc public/office/proc public/office/sys
echo "Editor files are in frontend/public/office/"
