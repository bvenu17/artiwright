import { Workbook } from "./index.js";

/** A small operating model that uses the main features. */
export function sampleModel(): Workbook {
  const wb = Workbook.create();
  wb.theme.set({ colors: { accent1: "#2346C8" } });
  const inputs = wb.sheets.add("Inputs");
  inputs.range("A1").values = [
    ["Assumption", "Value"],
    ["Growth", 0.08],
    ["Margin", 0.21],
    ["Start", new Date("2026-01-01")],
  ];
  inputs.range("A1:B1").format({ bold: true, fill: "accent1", color: "white" });
  inputs
    .range("B2:B3")
    .format({ numberFormat: "percent1", color: "blue-700", fill: "blue-50", locked: false });
  inputs.setColumnWidth("A", 140).setColumnWidth("B", 96);
  inputs.validations.add("B2:B3", { type: "decimal", min: 0, max: 1, error: "Use a rate from 0% to 100%." });
  inputs.tabColor = "accent1";
  wb.names.add("Growth", "Inputs!$B$2").add("Margin", "Inputs!$B$3", { comment: "Operating margin" });

  const model = wb.sheets.add("Model");
  model.range("A1:D1").values = [["Quarter", "Revenue", "Growth", "Profit"]];
  model.range("A2:A5").values = [["Q1"], ["Q2"], ["Q3"], ["Q4"]];
  model.range("B2").value = 20_000_000;
  model.range("B3:B5").formulas = "=B2*(1+Growth)";
  model.range("C3:C5").formulas = "=B3/B2-1";
  model.range("D2").formula = "=B2*Margin";
  model.range("D2:D5").fillDown();
  model.range("B2:B5").numberFormat = "millions";
  model.range("D2:D5").numberFormat = "millions";
  model.range("C2:C5").numberFormat = "percent1";
  model.tables.add("A1:D5", {
    name: "Plan",
    totals: { Quarter: { label: "Total" }, Revenue: "sum", Profit: "sum" },
  });
  model.conditionalFormats.add("D2:D5", { type: "dataBar", color: "accent1" });
  model.conditionalFormats.add("C3:C5", { type: "colorScale", colors: ["white", "green-400"] });
  model.conditionalFormats.add("B2:B5", {
    type: "cellIs",
    operator: ">",
    value: 24_000_000,
    format: { bold: true },
  });
  model.freeze(1, 1);
  model.showGridLines = false;
  model.setColumnWidth("A:D", 110);
  model.range("A1").note = "Q1 is actual; later quarters grow by Inputs!B2.";
  model.charts.add("column", {
    data: "A1:B5",
    at: "F2",
    size: { w: 480, h: 288 },
    title: "Revenue by quarter",
  });
  wb.sheets.active = model;
  return wb;
}
