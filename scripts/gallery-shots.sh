#!/bin/bash
# Screenshots of the gallery files as PowerPoint and Excel draw them (macOS, Office installed):
# each .pptx/.xlsx in <dir> is exported to PDF by Office, then every page to a PNG in <dir>/shots.
#   scripts/gallery-shots.sh out/gallery
# Office may only read files inside its own container, so files are copied there first.
set -euo pipefail
dir=$(cd "${1:?usage: gallery-shots.sh <dir>}" && pwd)
here=$(cd "$(dirname "$0")" && pwd)
shots="$dir/shots"
mkdir -p "$shots"
for f in "$dir"/*.pptx "$dir"/*.xlsx; do
  [ -e "$f" ] || continue
  name=$(basename "${f%.*}")
  case "$f" in
    *.pptx) box="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/artiwright-gallery"; script="$here/office/pptx-to-pdf.applescript"; width=1600 ;;
    *.xlsx) box="$HOME/Library/Containers/com.microsoft.Excel/Data/artiwright-gallery"; script="$here/office/xlsx-to-pdf.applescript"; width=1400 ;;
  esac
  mkdir -p "$box"
  cp "$f" "$box/"
  rm -f "$box/$name.pdf"
  status=$(osascript "$script" "$box/$(basename "$f")" "$box/$name.pdf")
  if [ "$status" != "OK" ]; then echo "$name: $status" >&2; exit 1; fi
  rm -f "$shots/$name"-[0-9]*.png
  pdftoppm -png -scale-to-x "$width" -scale-to-y -1 "$box/$name.pdf" "$shots/$name"
  echo "$name: $(ls "$shots/$name"-[0-9]*.png | wc -l | tr -d ' ') page(s)"
done
