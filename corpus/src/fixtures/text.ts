import { Presentation } from "@artiwright/presentation";

// Real-world sentences at many widths, sizes and fonts: the line-break comparison runs on these.
const SENTENCES = [
  "Revenue grew 18% year on year, led by enterprise renewals in North America.",
  "Our three priorities for next quarter are retention, pricing and the partner channel.",
  "Customer satisfaction reached an all-time high after the support team moved to a follow-the-sun model.",
  "Operating margin improved by four points as cloud costs fell and headcount stayed flat.",
  "The pilot with two hospital networks cut discharge paperwork from forty minutes to under ten.",
  "We will retire the legacy billing system by June and migrate every account to the new platform.",
  "Hiring remains on plan: 42 of 50 roles filled, with engineering and sales ahead of schedule.",
  "Risks: supplier concentration, a slower public sector cycle, and currency swings in Europe.",
];

const FONTS = ["Calibri", "Cambria", "Arial", "Times New Roman"] as const;
const SIZES = [12, 14, 16, 18, 20];
const WIDTHS = [200, 260, 320, 380];
const ALIGNS = ["left", "center", "right", "justify"] as const;

/**
 * Eight slides of six text boxes (a 2 × 3 grid with room to spare, so no box runs into another),
 * cycling fonts, sizes, widths and alignment.
 */
export function textDeck(): Presentation {
  const deck = Presentation.create();
  let n = 0;
  for (let page = 0; page < 8; page++) {
    const slide = deck.slides.add();
    for (let i = 0; i < 6; i++) {
      const col = i % 2;
      const row = Math.floor(i / 2);
      slide.shapes.add({
        name: `text-${page + 1}-${i + 1}`,
        geometry: "textbox",
        frame: { x: 60 + col * 620, y: 20 + row * 235, w: WIDTHS[(n + page) % WIDTHS.length] ?? 260, h: 225 },
        text: SENTENCES[(n * 5 + page) % SENTENCES.length] ?? "",
        textStyle: {
          font: FONTS[(page + i) % FONTS.length] ?? "Calibri",
          size: (SIZES[(n * 3) % SIZES.length] ?? 16) * (96 / 72),
          color: "slate-800",
          align: ALIGNS[n % ALIGNS.length] ?? "left",
        },
      });
      n++;
    }
  }
  // Bullets, numbering, spacing and mixed runs in placeholders.
  const bullets = deck.slides.add({
    layout: "two-content",
    title: "Bullets, numbering and mixed runs",
    left: [
      "First point with enough words to wrap onto a second line in this column",
      { text: "A nested point that also wraps because it is long", level: 1 },
      { text: "Third level, shorter", level: 2 },
      "Back to the first level",
    ],
  });
  bullets.placeholders.get("right").setText([
    {
      runs: [
        "Bold ",
        { text: "start", style: { bold: true } },
        " then italic ",
        { text: "words", style: { italic: true } },
        " and a longer tail that wraps.",
      ],
    },
    { text: "Numbered one", bullet: "number" },
    { text: "Numbered two with a line long enough to wrap in the column", bullet: "number" },
    { text: "Numbered three", bullet: "number" },
  ]);
  return deck;
}
