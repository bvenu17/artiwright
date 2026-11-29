// Builds out/layouts.pptx: theme, master styling, the standard layouts, placeholders and footers.
// Run: pnpm build && pnpm engine:wasm && node examples/features/layouts.mjs
import { mkdirSync } from "node:fs";
import { Presentation } from "../../packages/presentation/dist/index.js";

const deck = Presentation.create({ size: "16:9" });
deck.theme.set({
  colors: { accent1: "teal-700", accent2: "orange-600" },
  fonts: { heading: "Georgia", body: "Arial" },
});
deck.master.set({
  titleStyle: { size: 40, bold: true, color: "accent1" },
  bodyStyle: { size: 24, color: "slate-800" },
});
// A thin accent rule on every slide, drawn on the master.
deck.master.shapes.add({ name: "top-rule", frame: { x: 0, y: 0, w: 1280, h: 8 }, fill: "accent1" });
deck.layouts.get("section").set({ background: "linear(135deg, teal-900, teal-600)" });
deck.footer.set({ text: "Artiwright · layouts", slideNumber: true });

deck.slides.add({
  layout: "title",
  title: "Layouts and placeholders",
  subtitle: "Every slide below uses a standard PowerPoint layout",
});
deck.slides.add({
  layout: "title-and-content",
  title: "Title and Content",
  body: [
    "Text fills the body placeholder",
    { text: "Levels use the master's bullets and indents", level: 1 },
    "Edit the layout in PowerPoint and slides follow",
  ],
});
deck.slides.add({
  layout: "section",
  title: { text: "Section Header", textStyle: { color: "white" } },
  body: { text: "The layout has its own gradient background", textStyle: { color: "teal-100" } },
});
deck.slides.add({
  layout: "two-content",
  title: "Two Content",
  left: ["Left column", "Point A", "Point B"],
  right: ["Right column", "Point C", "Point D"],
});
deck.slides.add({
  layout: "comparison",
  title: "Comparison",
  leftHeading: "Basic",
  left: ["5 users", "Email support"],
  rightHeading: "Pro",
  right: ["Unlimited users", "Phone support"],
});
deck.slides.add({ layout: "title-only", title: "Title Only" }).tables.add({
  frame: { x: 88, y: 200, w: 1104, h: 200 },
  rows: [
    ["Layout", "Placeholders"],
    ["Title Only", "title"],
    ["Blank", "none"],
  ],
  style: "striped",
  textStyle: { size: 18 },
});
deck.slides.add({
  layout: "content-with-caption",
  title: "Content with Caption",
  body: ["Main content on the right"],
  caption: "A caption explains the content.",
});
deck.slides.add({
  layout: "title-vertical-text",
  title: "Title and Vertical Text",
  body: "Vertical body text",
});
const closing = deck.slides.add({ layout: "blank", background: "slate-900" });
closing.shapes.add({
  geometry: "textbox",
  frame: { x: 88, y: 300, w: 1104, h: 100 },
  text: "Blank layout with a slide background",
  textStyle: { size: 36, color: "white", align: "center" },
});
closing.footer = false;

mkdirSync("out", { recursive: true });
await deck.save("out/layouts.pptx");
const { writeFileSync } = await import("node:fs");
writeFileSync("out/layouts.png", await deck.renderMontage({ columns: 3, tileWidth: 480 }));
console.log("wrote out/layouts.pptx");
