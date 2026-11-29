import { checkOptions, noteRename } from "@artiwright/tokens";
import { Chart, type ChartOptions, type ChartPalette, type ChartType, darkChartOptions } from "./chart.js";
import type { Connector, Group } from "./connector.js";
import type { KeptElement } from "./imported.js";
import { type ImageOptions, type ImageStore, Picture } from "./picture.js";
import * as schemas from "./schemas.js";
import { Shape, type ShapeOptions } from "./shape.js";
import { Table, type TableOptions, themedTableOptions } from "./table.js";
import type { TableTheme } from "./theme-presets.js";

/** Anything that can sit on a slide, layout or master, in z-order (first is at the back). */
export type SlideElement = Shape | Picture | Table | Chart | Connector | Group | KeptElement;

/** Array-style reads over a collection, as agents expect: `slide.shapes.map((s) => s.id)`. */
function listOf<T>(items: () => T[]) {
  return {
    /** Like Array.map, back to front. */
    map<U>(fn: (item: T, index: number) => U): U[] {
      return items().map(fn);
    },
    /** Like Array.filter. */
    filter(fn: (item: T, index: number) => boolean): T[] {
      return items().filter(fn);
    },
    /** The first item that passes the test. */
    find(fn: (item: T, index: number) => boolean): T | undefined {
      return items().find(fn);
    },
    /** Like Array.forEach. */
    forEach(fn: (item: T, index: number) => void): void {
      items().forEach(fn);
    },
    /** Whether any item passes the test. */
    some(fn: (item: T, index: number) => boolean): boolean {
      return items().some(fn);
    },
    /** The item at a position (negative counts from the end). */
    at(index: number): T | undefined {
      return items().at(index);
    },
    [Symbol.iterator](): Iterator<T> {
      return items()[Symbol.iterator]();
    },
  };
}

/**
 * Lets a collection be read by position like an array, as agents write it: `deck.slides[0]`,
 * `slide.shapes[2]`. Before, those read undefined and the next `.id` threw.
 */
export function indexable<T extends { readonly items: readonly unknown[] }>(collection: T): T {
  return new Proxy(collection, {
    get: (target, key, receiver) =>
      typeof key === "string" && /^(0|[1-9]\d*)$/.test(key)
        ? target.items[Number(key)]
        : Reflect.get(target, key, receiver),
  });
}

/** shapes / images / tables collections over one ordered element list. */
export function collections(
  elements: SlideElement[],
  store: ImageStore,
  tableTheme: () => TableTheme | undefined = () => undefined,
  dark: () => boolean = () => false,
  palette: () => ChartPalette | undefined = () => undefined,
) {
  const of =
    <T>(type: abstract new (...args: never[]) => T) =>
    () =>
      elements.filter((e): e is SlideElement & T => e instanceof type) as T[];
  return {
    shapes: {
      /** Shapes and text boxes, back to front. */
      get items(): Shape[] {
        return elements.filter((e): e is Shape => e instanceof Shape);
      },
      /** How many there are. */
      get length(): number {
        return elements.filter((e) => e instanceof Shape).length;
      },
      ...listOf(of(Shape)),
      /** Adds a shape, text box or custom path. Invalid options throw immediately. */
      add(options: ShapeOptions): Shape {
        checkOptions("shapes.add", schemas.shapeOptions, options);
        const shape = new Shape(options);
        elements.push(shape);
        return shape;
      },
    },
    images: {
      /** Pictures, back to front. */
      get items(): Picture[] {
        return elements.filter((e): e is Picture => e instanceof Picture);
      },
      /** How many there are. */
      get length(): number {
        return elements.filter((e) => e instanceof Picture).length;
      },
      ...listOf(of(Picture)),
      /** Adds a picture from a path, bytes, data URL or SVG. */
      add(options: ImageOptions): Picture {
        checkOptions("images.add", schemas.imageOptions, options);
        const picture = new Picture(options, store);
        elements.push(picture);
        return picture;
      },
    },
    tables: {
      /** Tables, back to front. */
      get items(): Table[] {
        return elements.filter((e): e is Table => e instanceof Table);
      },
      /** How many there are. */
      get length(): number {
        return elements.filter((e) => e instanceof Table).length;
      },
      ...listOf(of(Table)),
      /** Adds a native, editable table. */
      add(options: TableOptions): Table {
        checkOptions("tables.add", schemas.tableOptions, options);
        const table = new Table(themedTableOptions(options, tableTheme()));
        elements.push(table);
        return table;
      },
    },
    charts: {
      /** Charts, back to front. */
      get items(): Chart[] {
        return elements.filter((e): e is Chart => e instanceof Chart);
      },
      /** How many there are. */
      get length(): number {
        return elements.filter((e) => e instanceof Chart).length;
      },
      ...listOf(of(Chart)),
      /**
       * Adds a native, editable chart. "column" is vertical bars, "bar" horizontal bars:
       * `charts.add("column", { frame, categories: ["Q1", "Q2"], series: [{ name: "ARR", values: [4, 6] }] })`.
       */
      add(type: ChartType, options: ChartOptions): Chart {
        // charts.add({ type: "column", … }) is read as charts.add("column", { … }).
        const given: unknown = type;
        if (options === undefined && typeof given === "object" && given !== null && "type" in given) {
          const { type: kind, ...rest } = given as ChartOptions & { type: ChartType };
          checkOptions("charts.add", schemas.chartType, kind);
          noteRename("charts.add", `{ type: "${kind}", … }`, `("${kind}", { … })`);
          return this.add(kind, rest);
        }
        checkOptions("charts.add", schemas.chartType, type);
        checkOptions("charts.add", schemas.chartOptions, options);
        const chart = new Chart(type, dark() ? darkChartOptions(options) : options, palette);
        elements.push(chart);
        return chart;
      },
    },
  };
}
