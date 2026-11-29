#!/bin/bash
# One screenshot per workbook sheet, in sheet order, for the website: <run>/shots/<file>-<n>.png is
# sheet n. Exporting a whole workbook to PDF doesn't give one page per sheet (Excel may split a
# sheet across pages or leave one out, and every later picture lands beside the wrong sheet), so
# each sheet is exported on its own from a copy with the other sheets hidden, and its first page kept.
# Decks go through scripts/gallery-shots.sh as before.
#   node examples/use-cases/agent-runs/print-copies.mjs out/agent-runs/<slug>
#   examples/use-cases/agent-runs/sheet-shots.sh out/agent-runs/<slug>
set -euo pipefail
run=$(cd "${1:?usage: sheet-shots.sh <run dir>}" && pwd)
repo=$(cd "$(dirname "$0")/../../.." && pwd)
print="$run/print"
[ -d "$print" ] || { echo "No $print: run print-copies.mjs first." >&2; exit 1; }
shots="$run/shots"
rm -rf "$shots" && mkdir -p "$shots"
box="$HOME/Library/Containers/com.microsoft.Excel/Data/artiwright-gallery"
mkdir -p "$box"

# Decks: every slide.
decks=$(mktemp -d)
cp "$print"/*.pptx "$decks"/ 2>/dev/null || true
if ls "$decks"/*.pptx >/dev/null 2>&1; then
  "$repo/scripts/gallery-shots.sh" "$decks" >/dev/null
  mv "$decks"/shots/*.png "$shots"/
fi
rm -rf "$decks"

# Workbooks: one sheet at a time.
for book in "$print"/*.xlsx; do
  [ -e "$book" ] || continue
  stem=$(basename "${book%.xlsx}")
  count=$(python3 - "$book" <<'PY'
import re, sys, zipfile
xml = zipfile.ZipFile(sys.argv[1]).read("xl/workbook.xml").decode()
print(len(re.findall(r"<(?:\w+:)?sheet\b", xml)))
PY
)
  for n in $(seq 1 "$count"); do
    one="$box/$stem--$n.xlsx"
    python3 - "$book" "$one" "$n" <<'PY'
import re, sys, zipfile
src, dst, n = sys.argv[1], sys.argv[2], int(sys.argv[3])
zin = zipfile.ZipFile(src)
xml = zin.read("xl/workbook.xml").decode()
i = 0
def sheet(m):
    global i
    i += 1
    tag = re.sub(r'\sstate="[^"]*"', "", m.group(0))
    if i == n:
        return tag
    if tag.endswith("/>"):
        return tag[:-2].rstrip() + ' state="hidden"/>'
    return tag[:-1].rstrip() + ' state="hidden">'
xml = re.sub(r"<(?:\w+:)?sheet\b[^>]*>", sheet, xml)
# The shown sheet is the active one, as Excel needs a visible active sheet.
xml = re.sub(r'(<(?:\w+:)?workbookView\b[^>]*?)\s(?:activeTab|firstSheet)="\d+"', r"\1", xml)
xml = re.sub(r'(<(?:\w+:)?workbookView\b[^>]*?)(/?>)', rf'\1 activeTab="{n - 1}" firstSheet="{n - 1}"\2', xml, count=1)
with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = xml.encode() if item.filename == "xl/workbook.xml" else zin.read(item.filename)
        zout.writestr(item, data)
PY
    pdf="$box/$stem--$n.pdf"
    # Each copy fits its sheet to one page, but Excel sometimes exports before it has laid out
    # wrapped text and splits the sheet: export again until it's one page (three tries).
    for try in 1 2 3; do
      rm -f "$pdf"
      status=$(osascript "$repo/scripts/office/xlsx-to-pdf.applescript" "$one" "$pdf")
      if [ "$status" != "OK" ]; then echo "$stem sheet $n: $status" >&2; exit 1; fi
      pages=$(pdfinfo "$pdf" | awk '/^Pages:/ {print $2}')
      [ "$pages" = 1 ] && break
      sleep 2
    done
    [ "$pages" = 1 ] || echo "$stem sheet $n: still $pages pages, kept the first" >&2
    pdftoppm -png -f 1 -l 1 -singlefile -scale-to-x 1400 -scale-to-y -1 "$pdf" "$shots/$stem-$n"
    rm -f "$one" "$pdf"
  done
  echo "$stem: $count sheets"
done
