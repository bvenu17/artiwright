// Screenshot copies of an agent run's files: each workbook sheet printed on one landscape page
// (its first 45 rows), so the website shows one picture per sheet. The files people download are
// the agent's own, untouched; these copies only feed scripts/gallery-shots.sh.
//   node examples/use-cases/agent-runs/print-copies.mjs out/agent-runs/<slug>
//   examples/use-cases/agent-runs/sheet-shots.sh out/agent-runs/<slug>
import { copyFileSync, mkdirSync, readdirSync, rmSync } from "node:fs";
import { join, resolve } from "node:path";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import { col } from "../lib.mjs";

const dir = resolve(process.argv[2]);
const out = join(dir, "print");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });
for (const f of readdirSync(dir)) {
  if (f.endsWith(".pptx")) copyFileSync(join(dir, f), join(out, f));
  if (!f.endsWith(".xlsx")) continue;
  const book = await Workbook.open(join(dir, f));
  for (const sheet of book.sheets.items) {
    const used = sheet.usedRange;
    if (!used) continue;
    // The cells that hold something: a fill or border carried out to column AB would shrink the
    // picture to a strip.
    const b = { top: Number.POSITIVE_INFINITY, left: Number.POSITIVE_INFINITY, bottom: -1, right: -1 };
    for (const [r, c, cell] of sheet.cells.entries()) {
      if (cell.value === undefined && cell.formula === undefined) continue;
      b.top = Math.min(b.top, r);
      b.left = Math.min(b.left, c);
      b.bottom = Math.max(b.bottom, r);
      b.right = Math.max(b.right, c);
    }
    if (b.bottom < 0) Object.assign(b, used.bounds);
    // Charts sit beside the cells; take them in.
    for (const d of sheet.fileDrawings ?? []) {
      const to = sheet.range(d.to).bounds;
      b.right = Math.max(b.right, to.right);
      b.bottom = Math.max(b.bottom, to.bottom);
    }
    // A very wide sheet (five years of months) shows its first 30 columns, as a long one its first 45 rows.
    b.right = Math.min(b.right, b.left + 29);
    // Excel leaves a column wider than about 110 characters off the printed page instead of
    // shrinking the page to fit it: narrow such a column (its wrapped text reflows) in the copy.
    for (let c = b.left; c <= b.right; c++) {
      if (sheet.columnWidth(c) > 700) sheet.setColumnWidth(col(c + 1), 700);
    }
    const last = Math.min(b.bottom, b.top + 44);
    const area = `${col(b.left + 1)}${b.top + 1}:${col(b.right + 1)}${last + 1}`;
    sheet.pageSetup({
      orientation: "landscape",
      fitTo: { width: 1, height: 1 },
      printArea: area,
      gridLines: true,
      headings: true,
    });
  }
  await book.save(join(out, f));
}
process.exit(0);
