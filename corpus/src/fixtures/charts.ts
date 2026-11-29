import { Presentation } from "@artiwright/presentation";

const frame = { x: 80, y: 130, w: 1120, h: 540 };

/** One slide per chart type, as an agent would write them. */
export function chartsDeck(): Presentation {
  const deck = Presentation.create();
  const add = () => deck.slides.add({ layout: "title-only", title: "Charts" });
  const quarters = ["Q1", "Q2", "Q3", "Q4"];
  add().charts.add("column", {
    frame,
    categories: quarters,
    series: [
      { name: "North", values: [12, 15, 11, 18] },
      { name: "South", values: [8, 9, 13, 10] },
    ],
    title: "Revenue by region",
    dataLabels: { show: "value", position: "outEnd" },
  });
  add().charts.add("bar", {
    frame,
    categories: ["Enterprise", "Mid-market", "SMB"],
    series: [{ name: "ARR ($M)", values: [42, 28, 17], fill: "accent2" }],
    legend: false,
    axes: { y: { format: "$#,##0", gridlines: false } },
  });
  add().charts.add("line", {
    frame,
    categories: quarters,
    series: [
      { name: "Revenue", values: [3, null, 5, 7], smooth: true, trendline: { type: "linear" } },
      { name: "Cost", values: [2, 2.5, 3, 3.2], marker: { symbol: "diamond", size: 7 } },
    ],
    axes: { y: { min: 0, max: 10, majorUnit: 2, title: "USD m" } },
    blanks: "span",
  });
  add().charts.add("area", {
    frame,
    categories: quarters,
    stacked: true,
    series: [
      { name: "A", values: [1, 3, 2, 4] },
      { name: "B", values: [2, 1, 3, 2] },
    ],
  });
  add().charts.add("pie", {
    frame,
    categories: ["Product", "Services", "Support", "Other"],
    series: [{ name: "Mix", values: [45, 25, 20, 10], points: [{ index: 0, explode: 8 }] }],
    dataLabels: { show: ["category", "percent"], position: "outEnd", separator: "\n" },
    legend: "right",
  });
  add().charts.add("doughnut", {
    frame,
    categories: ["A", "B", "C"],
    series: [{ name: "Share", values: [5, 3, 2] }],
    holeSize: 60,
  });
  add().charts.add("scatter", {
    frame,
    series: [
      {
        name: "Samples",
        x: [1, 2, 3, 4, 5],
        values: [2.1, 3.9, 6.2, 7.8, 10.1],
        trendline: { type: "poly", order: 2, showRSquared: true },
        errorBars: { type: "percent", value: 10 },
      },
    ],
    axes: { x: { title: "Week" } },
  });
  add().charts.add("bubble", {
    frame,
    series: [{ name: "Deals", x: [1, 2, 3], values: [10, 20, 15], sizes: [5, 12, 8] }],
  });
  add().charts.add("radar", {
    frame,
    categories: ["Speed", "Cost", "Quality", "Scope"],
    radarStyle: "filled",
    series: [
      { name: "Team A", values: [4, 3, 5, 2] },
      { name: "Team B", values: [3, 4, 2, 5] },
    ],
  });
  add().charts.add("stock", {
    frame,
    categories: ["Mon", "Tue", "Wed", "Thu"],
    upDownBars: true,
    highLowLines: true,
    series: [
      { name: "Open", values: [10, 12, 11, 13] },
      { name: "High", values: [14, 15, 13, 16] },
      { name: "Low", values: [9, 10, 9, 12] },
      { name: "Close", values: [12, 11, 12, 15] },
    ],
  });
  add().charts.add("column", {
    frame,
    categories: quarters,
    stacked: "percent",
    series: [
      { name: "New", values: [5, 6, 7, 8] },
      { name: "Expansion", values: [3, 3, 4, 4] },
      { name: "Churn", values: [1, 2, 1, 1] },
    ],
    axes: { y: { format: "0%" } },
  });
  return deck;
}
