#!/usr/bin/env bash
# Builds the zip to upload to Microsoft Edge Add-ons (Partner Center), or to
# hand to someone who'll unzip it and use "Load unpacked".
#   scripts/package.sh   ->  dist/teams-transcript-exporter-edge-<version>.zip
set -euo pipefail
cd "$(dirname "$0")/.."
version=$(node -p 'require("./extension/manifest.json").version')
out="dist/teams-transcript-exporter-edge-${version}.zip"
mkdir -p dist
rm -f "$out"
(cd extension && zip -qrX "../$out" . -x '.*')
echo "$out"
