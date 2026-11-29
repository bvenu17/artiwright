/**
 * Twenty layout recipes for common slides. Each returns an ordinary compose tree (so it can be
 * nested, tweaked or read as an example) that follows the deck's theme: accent1 for emphasis, tx1
 * shades for text, bg2 for panels, and the theme fonts.
 */
import type { ImageOptions } from "@artiwright/presentation";
import type { ChartProps, Child, ComposeNode, LayoutProps } from "./nodes.js";
import { registerRecipes } from "./recipe-check.js";

const PAD = { x: 72, y: 56 };
// Style slots ($title, $r-lg, …) are filled from the deck's theme when the tree is composed.
const EYEBROW = "$eyebrow";
const TITLE = "$title";
const BODY = "text-3xl text-tx1+20";
const MUTED = "text-lg text-tx1+40";
const CARD = { fill: "bg2", radius: "$r-lg", padding: 32 } as const;

type Bullet = string | { text: string; sub?: string | string[] };

/**
 * The standard frame: eyebrow and title on top, content under them. Content that leaves room sits a
 * little above the middle of the space under the title (two fifths of the spare space above it,
 * three fifths below), so a short row of cards or a small table looks balanced instead of empty at
 * the bottom. Text ("top") and content that fills the space ("fill") start right under the title.
 */
function Frame(props: {
  eyebrow?: string | undefined;
  title?: string | undefined;
  name?: string;
  /**
   * "balanced" (default) for blocks such as cards, panels and tables; "top" for text, which reads
   * best right under its title; "fill" for content that grows to the bottom.
   */
  place?: "balanced" | "top" | "fill";
  children?: Child;
}): ComposeNode {
  const fill = props.place === "fill" || props.place === "top";
  return (
    <column name={props.name ?? "slide"} padding={PAD} gap={28}>
      {props.eyebrow || props.title ? (
        <column name="header" gap={8}>
          {props.eyebrow ? (
            <text name="eyebrow" className={EYEBROW}>
              {props.eyebrow.toUpperCase()}
            </text>
          ) : null}
          {props.title ? (
            <text name="title" className={TITLE}>
              {props.title}
            </text>
          ) : null}
        </column>
      ) : null}
      {fill ? (
        <column name="body" height="fill" gap={20}>
          {props.children}
        </column>
      ) : (
        <column name="body-area" height="fill">
          <spacer grow={2} />
          <column name="body" gap={20}>
            {props.children}
          </column>
          <spacer grow={3} />
        </column>
      )}
    </column>
  );
}

function Bullets(props: { items: Bullet[]; className?: string }): ComposeNode {
  return (
    <text name="bullets" className={props.className ?? BODY}>
      {props.items.flatMap((item) =>
        typeof item === "string"
          ? [
              <paragraph bullet spaceAfter={14}>
                {item}
              </paragraph>,
            ]
          : [
              <paragraph bullet spaceAfter={8}>
                {item.text}
              </paragraph>,
              ...(typeof item.sub === "string" ? [item.sub] : (item.sub ?? [])).map((s) => (
                <paragraph bullet="–" level={1} spaceAfter={8} className="text-2xl text-tx1+35">
                  {s}
                </paragraph>
              )),
            ],
      )}
    </text>
  );
}

// 1 ---------------------------------------------------------------------------------------------

/** Opening slide: large title, subtitle and a date, over an accent rule. */
export function TitleSlide(p: {
  title: string;
  subtitle?: string;
  eyebrow?: string;
  date?: string;
  /**
   * Up to four headline figures along the bottom, for a short briefing whose cover also gives the
   * answer: `[{ value: "3.7%", label: "CPI, Sep 2026" }]`. A deck still opens with this cover.
   */
  figures?: Array<{ value: string; label: string }>;
}): ComposeNode {
  const figures = (p.figures ?? []).slice(0, 4);
  // One size for every figure, so the longest fits its quarter of the width.
  const width = (1088 - (figures.length - 1) * 48) / Math.max(1, figures.length);
  const chars = Math.max(1, ...figures.map((f) => f.value.length));
  const figureClass =
    chars * 0.6 * 48 <= width ? "text-5xl" : chars * 0.6 * 36 <= width ? "text-4xl" : "text-3xl";
  return (
    <column name="title-slide" padding={{ x: 96, y: 80 }} justify="center" gap={20}>
      <shape name="accent-rule" geometry="rect" fill="accent1" width={96} height={8} />
      {p.eyebrow ? <text className={EYEBROW}>{p.eyebrow.toUpperCase()}</text> : null}
      <text name="title" className={figures.length ? "$title" : "$display"} maxWidth={1040}>
        {p.title}
      </text>
      {p.subtitle ? (
        <text name="subtitle" className="text-3xl text-tx1+30" maxWidth={960}>
          {p.subtitle}
        </text>
      ) : null}
      {p.date ? <text className="text-xl text-tx1+40">{p.date}</text> : null}
      {figures.length ? (
        <grid name="cover-figures" columns={figures.length} gap={{ x: 48, y: 0 }} padding={{ top: 28 }}>
          {figures.map((f, i) => (
            <column name={`cover-figure-${i + 1}`} gap={4}>
              <text name={`cover-figure-${i + 1}-value`} className={`${figureClass} $num text-$accent-ink`}>
                {f.value}
              </text>
              <text className="text-lg font-semibold text-tx1+35">{f.label}</text>
            </column>
          ))}
        </grid>
      ) : null}
    </column>
  );
}

// 2 ---------------------------------------------------------------------------------------------

/** Section divider on an accent background. */
export function SectionDivider(p: {
  title: string;
  number?: string | number;
  subtitle?: string;
}): ComposeNode {
  return (
    <stack name="section">
      <shape name="background" geometry="rect" fill="accent1" width="fill" height={720} />
      <column padding={{ x: 96, y: 80 }} justify="center" gap={16}>
        {p.number !== undefined ? (
          <text name="number" className="text-8xl font-bold text-$on-accent-muted">
            {String(p.number).padStart(2, "0")}
          </text>
        ) : null}
        <text name="title" className="text-6xl font-bold text-$on-accent leading-tight" maxWidth={1040}>
          {p.title}
        </text>
        {p.subtitle ? <text className="text-3xl text-$on-accent-muted">{p.subtitle}</text> : null}
      </column>
    </stack>
  );
}

// 3 ---------------------------------------------------------------------------------------------

/** Title and bullet points (with optional sub-points). */
export function TitleBullets(p: { title: string; bullets: Bullet[]; eyebrow?: string }): ComposeNode {
  // A short list reads better a size larger and sitting in the slide's space, not stuck under the title.
  const short = p.bullets.length <= 4 && p.bullets.every((b) => typeof b === "string" || !b.sub);
  // Three points with a sub-point each are short too: they sit in the space at their own size.
  const few =
    p.bullets.length <= 3 &&
    p.bullets.every((b) => typeof b === "string" || [b.sub ?? []].flat().length <= 1);
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place={short || few ? "balanced" : "top"}>
      <Bullets items={p.bullets} {...(short ? { className: "text-4xl text-tx1+20" } : {})} />
    </Frame>
  );
}

// 4 ---------------------------------------------------------------------------------------------

/** Two columns of points, each with an optional heading. */
export function TwoColumns(p: {
  title: string;
  eyebrow?: string;
  left: { heading?: string; bullets: Bullet[] };
  right: { heading?: string; bullets: Bullet[] };
}): ComposeNode {
  // Short columns read better a size larger than long ones.
  const short = Math.max(p.left.bullets.length, p.right.bullets.length) <= 4;
  const side = (s: { heading?: string; bullets: Bullet[] }, name: string) => (
    <column name={name} gap={short ? 16 : 12}>
      {s.heading ? (
        <text className={`${short ? "text-4xl" : "text-3xl"} font-semibold text-tx1`}>{s.heading}</text>
      ) : null}
      <Bullets items={s.bullets} className={`${short ? "text-3xl" : "text-2xl"} text-tx1+20`} />
    </column>
  );
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="top">
      <grid columns={2} gap={56}>
        {side(p.left, "left")}
        {side(p.right, "right")}
      </grid>
    </Frame>
  );
}

// 5 ---------------------------------------------------------------------------------------------

export interface Kpi {
  label: string;
  value: string;
  delta?: string;
  /** Colors the delta: up green, down red. */
  trend?: "up" | "down" | "flat";
}

/** Two to four KPI cards with a value, label and change. */
export function KpiCards(p: { title: string; kpis: Kpi[]; eyebrow?: string; note?: string }): ComposeNode {
  const tone = (t: Kpi["trend"]) => (t === "up" ? "text-$good" : t === "down" ? "text-$bad" : "text-tx1+40");
  // Up to four figures get large cards, so the slide is about the numbers rather than white space.
  const large = p.kpis.length <= 4;
  // Five or more figures go in two rows (three or four across) with smaller values, so they fit.
  const rows = p.kpis.length > 4 ? 2 : 1;
  // One value size for every card: the largest at which the longest value fits its card on one line.
  const columns = rows > 1 ? Math.ceil(p.kpis.length / 2) : Math.max(1, p.kpis.length);
  const padding = large ? 40 : rows > 1 ? 28 : CARD.padding;
  const inner = (1136 - (columns - 1) * (large ? 32 : 24)) / columns - 2 * padding;
  const chars = Math.max(1, ...p.kpis.map((k) => k.value.length));
  const sizes: Array<[string, number]> = [
    ["text-8xl", 96],
    ["text-7xl", 72],
    ["text-6xl", 60],
    ["text-5xl", 48],
    ["text-4xl", 36],
    ["text-3xl", 30],
  ];
  const from = large ? 0 : rows > 1 ? 3 : 2;
  const valueClass = (sizes.slice(from).find(([, px]) => chars * 0.6 * px <= inner) ?? ["text-3xl"])[0];
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      <grid columns={columns} gap={large ? 32 : 24}>
        {p.kpis.map((k, i) => (
          <box
            name={`kpi-${i + 1}`}
            {...CARD}
            padding={large ? { x: padding, y: 48 } : rows > 1 ? { x: padding, y: 22 } : padding}
          >
            <column gap={large ? 16 : rows > 1 ? 4 : 8}>
              {/* Labels share one height, so a label that wraps moves every value down with it. */}
              <text
                matchHeight="kpi-label"
                className={`${large ? "text-2xl" : "text-xl"} font-semibold text-tx1+40`}
              >
                {k.label}
              </text>
              <text
                name={`kpi-${i + 1}-value`}
                matchHeight="kpi-value"
                className={`${valueClass} $num text-tx1`}
              >
                {k.value}
              </text>
              {k.delta ? (
                <text className={`${large ? "text-2xl" : "text-xl"} font-semibold ${tone(k.trend)}`}>
                  {k.delta}
                </text>
              ) : null}
            </column>
          </box>
        ))}
      </grid>
      {p.note ? <text className={MUTED}>{p.note}</text> : null}
    </Frame>
  );
}

// 6 ---------------------------------------------------------------------------------------------

/** One number that tells the story. */
export function BigNumber(p: {
  value: string;
  label: string;
  context?: string;
  eyebrow?: string;
}): ComposeNode {
  return (
    <column name="big-number" padding={{ x: 96, y: 80 }} justify="center" gap={16}>
      {p.eyebrow ? <text className={EYEBROW}>{p.eyebrow.toUpperCase()}</text> : null}
      <text name="value" className="text-9xl $num text-$accent-ink leading-none">
        {p.value}
      </text>
      <text name="label" className="text-4xl font-semibold text-tx1" maxWidth={1000}>
        {p.label}
      </text>
      {p.context ? (
        <text className="text-2xl text-tx1+35" maxWidth={1000}>
          {p.context}
        </text>
      ) : null}
    </column>
  );
}

// 7 ---------------------------------------------------------------------------------------------

/** A customer or expert quote with attribution. */
export function Quote(p: { quote: string; author: string; role?: string }): ComposeNode {
  return (
    <row name="quote-slide" padding={{ x: 96, y: 80 }} gap={40} align="center">
      <shape name="quote-bar" geometry="rect" fill="accent1" width={8} height={280} />
      <column gap={24} width="fill">
        <text
          name="quote"
          className="text-5xl font-semibold text-tx1 leading-snug"
          style={{ font: "+mj-lt" }}
        >
          “{p.quote}”
        </text>
        <text name="author" className="text-2xl text-tx1+30">
          <run bold>{p.author}</run>
          {p.role ? `, ${p.role}` : ""}
        </text>
      </column>
    </row>
  );
}

// 8 ---------------------------------------------------------------------------------------------

/** A picture beside text (left or right). */
export function ImageText(p: {
  title: string;
  image: ImageOptions["source"];
  alt: string;
  bullets?: Bullet[];
  body?: string;
  side?: "left" | "right";
  eyebrow?: string;
}): ComposeNode {
  const picture = (
    <box name="image-frame" width={520} radius="$r-lg" fill="bg2">
      <image name="image" source={p.image} alt={p.alt} fit="cover" width="fill" height={440} radius="$r-lg" />
    </box>
  );
  const text = (
    <column name="text" width="fill" gap={20} justify="center">
      {p.eyebrow ? <text className={EYEBROW}>{p.eyebrow.toUpperCase()}</text> : null}
      <text name="title" className={TITLE}>
        {p.title}
      </text>
      {p.body ? <text className="text-2xl text-tx1+20">{p.body}</text> : null}
      {p.bullets ? <Bullets items={p.bullets} className="text-2xl text-tx1+20" /> : null}
    </column>
  );
  return (
    <row name="image-text" padding={PAD} gap={56} align="center">
      {p.side === "right" ? [text, picture] : [picture, text]}
    </row>
  );
}

// 9 ---------------------------------------------------------------------------------------------

/** A chart with the takeaways beside it. */
export function ChartTakeaway(p: {
  title: string;
  eyebrow?: string;
  /** The chart: type, categories and series, plus any chart option (totals, bins, axes, …); `format` is short for axes.y.format. */
  chart: Omit<ChartProps, keyof LayoutProps | "categories"> & {
    categories?: ChartProps["categories"];
    format?: string;
  };
  takeaways: string[];
  /**
   * The one figure the chart is about, large above the takeaways: `{ value: "3.7%", label:
   * "CPI, September 2026" }`. Leave it out when the headline already says it or no single figure leads.
   */
  figure?: { value: string; label: string };
  /** The source, period or unit, in small type under the chart. */
  note?: string;
}): ComposeNode {
  const { format, categories, ...chart } = p.chart;
  // As large as fits a third of the slide on one line.
  const chars = p.figure?.value.length ?? 0;
  const figureClass = chars <= 9 ? "text-6xl" : chars <= 12 ? "text-5xl" : "text-4xl";
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="fill">
      {/* The chart is the evidence: two thirds of the width, with no card around it to shrink it. */}
      <grid columns={["2fr", "1fr"]} gap={48} height="fill">
        <chart
          name="chart"
          height="fill"
          categories={categories ?? []}
          legend={p.chart.series.length > 1 ? "bottom" : false}
          {...chart}
          {...(format ? { axes: { ...chart.axes, y: { ...chart.axes?.y, format } } } : {})}
        />
        {/* No "Key takeaways" label: the headline says what they are, and it was English in every deck. */}
        <column name="takeaways" gap={16} justify="center">
          {p.figure ? (
            <column name="figure" gap={4} padding={{ bottom: 8 }}>
              <text name="figure-value" className={`${figureClass} $num text-$accent-ink`}>
                {p.figure.value}
              </text>
              <text name="figure-label" className="text-xl font-semibold text-tx1+35">
                {p.figure.label}
              </text>
            </column>
          ) : null}
          <Bullets items={p.takeaways} className="text-2xl text-tx1+20" />
        </column>
      </grid>
      {p.note ? <text className={MUTED}>{p.note}</text> : null}
    </Frame>
  );
}

/** Two charts side by side, each with its own title, and the points to take from them. */
export function TwoCharts(p: {
  title: string;
  eyebrow?: string;
  /** Each chart: its title, type, categories and series, plus any chart option; `format` is short for axes.y.format. */
  left: Omit<ChartProps, keyof LayoutProps | "categories"> & {
    categories?: ChartProps["categories"];
    format?: string;
  };
  right: Omit<ChartProps, keyof LayoutProps | "categories"> & {
    categories?: ChartProps["categories"];
    format?: string;
  };
  /** Up to three points, under the charts. */
  takeaways?: string[];
  note?: string;
}): ComposeNode {
  const card = (side: "left" | "right") => {
    const { format, categories, ...chart } = p[side];
    return (
      <box name={`${side}-card`} {...CARD} padding={16} fill="bg1" height="fill">
        <chart
          name={`${side}-chart`}
          height="fill"
          categories={categories ?? []}
          legend={chart.series.length > 1 ? "bottom" : false}
          {...chart}
          {...(format ? { axes: { ...chart.axes, y: { ...chart.axes?.y, format } } } : {})}
        />
      </box>
    );
  };
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="fill">
      <grid columns={2} gap={32} height="fill">
        {card("left")}
        {card("right")}
      </grid>
      {p.takeaways?.length ? <Bullets items={p.takeaways} className="text-2xl text-tx1+20" /> : null}
      {p.note ? <text className={MUTED}>{p.note}</text> : null}
    </Frame>
  );
}

// 10 --------------------------------------------------------------------------------------------

/** A comparison or data table with an optional note, and the points to take from it. */
export function ComparisonTable(p: {
  title: string;
  eyebrow?: string;
  rows: Array<Array<string | number>>;
  /** Up to three points the reader should take from the table: beside a narrow table, under a wide one or when there is one. */
  takeaways?: string[];
  note?: string;
}): ComposeNode {
  const table = (
    <table
      name="table"
      rows={p.rows}
      style="striped"
      textStyle={{ size: 22 }}
      padding={{ x: 16, y: 12 }}
      width="fill"
    />
  );
  const takeaways = p.takeaways?.length ? (
    <column name="takeaways" gap={16} justify="center">
      <Bullets items={p.takeaways} className="text-2xl text-tx1+20" />
    </column>
  ) : null;
  // Beside the table only when there are points enough to balance it; one point reads as a line under it.
  const narrow = Math.max(0, ...p.rows.map((r) => r.length)) <= 4 && (p.takeaways?.length ?? 0) >= 2;
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      {takeaways && narrow ? (
        <grid columns={["3fr", "2fr"]} gap={40}>
          {table}
          {takeaways}
        </grid>
      ) : (
        [table, takeaways]
      )}
      {p.note ? <text className={MUTED}>{p.note}</text> : null}
    </Frame>
  );
}

// 11 --------------------------------------------------------------------------------------------

/** Numbered agenda; the current item stands out. */
export function Agenda(p: { items: string[]; current?: number; title?: string }): ComposeNode {
  return (
    <Frame title={p.title ?? "Agenda"} place={p.items.length <= 4 ? "balanced" : "top"}>
      <column name="items" gap={18}>
        {p.items.map((item, i) => {
          const on = i === p.current;
          return (
            <row name={`item-${i + 1}`} gap={24} align="center">
              <box width={56} height={56} radius={28} fill={on ? "accent1" : "bg2"}>
                <text
                  align="center"
                  valign="middle"
                  height="fill"
                  className={`text-2xl font-bold ${on ? "text-$on-accent" : "text-tx1+40"}`}
                >
                  {String(i + 1)}
                </text>
              </box>
              <text className={`text-3xl ${on ? "font-bold text-tx1" : "text-tx1+35"}`}>{item}</text>
            </row>
          );
        })}
      </column>
    </Frame>
  );
}

// 12 --------------------------------------------------------------------------------------------

/** Milestones on a horizontal line. */
export function Timeline(p: {
  title: string;
  eyebrow?: string;
  steps: Array<{ date: string; title: string; text?: string }>;
}): ComposeNode {
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="fill">
      <column name="timeline" gap={0} justify="center" height="fill">
        {/* Row by row (dates, markers, titles, details), so every step's title and detail start
            level with the others' whatever wraps. */}
        <grid columns={p.steps.length} gap={{ x: 24, y: 14 }} align="start">
          {p.steps.map((s, i) => (
            <text name={`step-${i + 1}-date`} className="text-2xl font-bold text-$accent-ink">
              {s.date}
            </text>
          ))}
          {p.steps.map((_, i) => (
            <row name={`step-${i + 1}-marker`} gap={0} align="center">
              <shape geometry="ellipse" fill="accent1" width={24} height={24} />
              <rule line="3px solid accent1+60" width="fill" />
            </row>
          ))}
          {p.steps.map((s, i) => (
            <text name={`step-${i + 1}-title`} className="text-3xl font-semibold text-tx1">
              {s.title}
            </text>
          ))}
          {p.steps.some((s) => s.text)
            ? p.steps.map((s, i) =>
                s.text ? (
                  <text name={`step-${i + 1}-text`} className="text-xl text-tx1+35">
                    {s.text}
                  </text>
                ) : (
                  <spacer />
                ),
              )
            : null}
        </grid>
      </column>
    </Frame>
  );
}

// 13 --------------------------------------------------------------------------------------------

/** Numbered process steps as cards. */
export function ProcessSteps(p: {
  title: string;
  eyebrow?: string;
  steps: Array<{ title: string; text?: string }>;
}): ComposeNode {
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      <grid columns={p.steps.length} gap={20}>
        {p.steps.map((s, i) => (
          <box name={`step-${i + 1}`} {...CARD}>
            <column gap={14}>
              <box width={52} height={52} radius={26} fill="accent1">
                <text
                  align="center"
                  valign="middle"
                  height="fill"
                  className="text-2xl font-bold text-$on-accent"
                >
                  {String(i + 1)}
                </text>
              </box>
              {/* Titles share one height, so every step's text starts level whatever wraps. */}
              <text matchHeight="step-title" className="text-3xl font-semibold text-tx1">
                {s.title}
              </text>
              {s.text ? <text className="text-xl text-tx1+35">{s.text}</text> : null}
            </column>
          </box>
        ))}
      </grid>
    </Frame>
  );
}

// 14 --------------------------------------------------------------------------------------------

/** People with photos (or initials), names and roles. */
export function TeamGrid(p: {
  title: string;
  eyebrow?: string;
  people: Array<{ name: string; role: string; photo?: ImageOptions["source"] }>;
}): ComposeNode {
  const initials = (name: string) =>
    name
      .split(/\s+/)
      .map((w) => w[0] ?? "")
      .join("")
      .slice(0, 2)
      .toUpperCase();
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      <grid columns={Math.min(4, p.people.length)} gap={32}>
        {p.people.map((person, i) => (
          <column name={`person-${i + 1}`} gap={12} align="center">
            {person.photo ? (
              <image
                source={person.photo}
                alt={person.name}
                fit="cover"
                clip="ellipse"
                width={168}
                height={168}
              />
            ) : (
              <box width={168} height={168} radius={84} fill="$soft">
                <text
                  align="center"
                  valign="middle"
                  height="fill"
                  className="text-5xl font-bold text-$accent-ink"
                >
                  {initials(person.name)}
                </text>
              </box>
            )}
            <text align="center" matchHeight="person-name" className="text-2xl font-semibold text-tx1">
              {person.name}
            </text>
            <text align="center" className="text-xl text-tx1+40">
              {person.role}
            </text>
          </column>
        ))}
      </grid>
    </Frame>
  );
}

// 15 --------------------------------------------------------------------------------------------

/** Pros and cons in two tinted panels. */
export function ProsCons(p: {
  title: string;
  eyebrow?: string;
  pros: string[];
  cons: string[];
}): ComposeNode {
  const panel = (name: string, heading: string, items: string[], tint: string, color: string) => (
    <box name={name} fill={tint} radius="$r-lg" padding={32}>
      <column gap={16}>
        <text className={`text-3xl font-bold ${color}`}>{heading}</text>
        <Bullets items={items} className="text-2xl text-tx1" />
      </column>
    </box>
  );
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      <grid columns={2} gap={32}>
        {panel("pros", "Pros", p.pros, "$good-bg", "text-$good-ink")}
        {panel("cons", "Cons", p.cons, "$bad-bg", "text-$bad-ink")}
      </grid>
    </Frame>
  );
}

// 16 --------------------------------------------------------------------------------------------

/** A 2×2 matrix with axis labels. */
export function Matrix2x2(p: {
  title: string;
  eyebrow?: string;
  xLabel: string;
  yLabel: string;
  quadrants: [Quadrant, Quadrant, Quadrant, Quadrant];
}): ComposeNode {
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="fill">
      <row gap={16} height="fill">
        <text
          className="text-lg font-semibold text-tx1+40"
          width={28}
          textBox={{ vertical: "vert270" }}
          valign="middle"
          align="center"
        >
          {p.yLabel}
        </text>
        <column gap={12} width="fill">
          <grid columns={2} gap={12} height="fill">
            {p.quadrants.map((q, i) => (
              <box
                name={`quadrant-${i + 1}`}
                fill={q.highlight ? "accent1" : "bg2"}
                radius="$r-sm"
                padding={20}
              >
                <column gap={8}>
                  <text className={`text-2xl font-bold ${q.highlight ? "text-$on-accent" : "text-tx1"}`}>
                    {q.title}
                  </text>
                  {q.text ? (
                    <text className={`text-xl ${q.highlight ? "text-$on-accent-muted" : "text-tx1+35"}`}>
                      {q.text}
                    </text>
                  ) : null}
                </column>
              </box>
            ))}
          </grid>
          <text align="center" className="text-lg font-semibold text-tx1+40">
            {p.xLabel}
          </text>
        </column>
      </row>
    </Frame>
  );
}

export interface Quadrant {
  title: string;
  text?: string;
  highlight?: boolean;
}

// 17 --------------------------------------------------------------------------------------------

/** Before and after, with an arrow between. */
export function BeforeAfter(p: {
  title: string;
  eyebrow?: string;
  before: { heading?: string; points: string[] };
  after: { heading?: string; points: string[] };
}): ComposeNode {
  return (
    <Frame eyebrow={p.eyebrow} title={p.title} place="fill">
      <row gap={24} align="center" height="fill">
        <box name="before" width="fill" fill="bg2" radius="$r-md" padding={28}>
          <column gap={14}>
            <text className="text-3xl font-bold text-tx1+30">{p.before.heading ?? "Before"}</text>
            <Bullets items={p.before.points} className="text-2xl text-tx1+30" />
          </column>
        </box>
        <shape name="arrow" geometry="rightArrow" fill="accent1" width={56} height={48} />
        <box name="after" width="fill" fill="bg1" line="2px solid accent1" radius="$r-md" padding={28}>
          <column gap={14}>
            <text className="text-3xl font-bold text-$accent-ink">{p.after.heading ?? "After"}</text>
            <Bullets items={p.after.points} className="text-2xl text-tx1" />
          </column>
        </box>
      </row>
    </Frame>
  );
}

// 18 --------------------------------------------------------------------------------------------

/** A period short enough to sit beside the price ("/ month", "per seat"); a longer one gets its own line. */
const SHORT_PERIOD = 12;

/** Pricing tiers; the highlighted tier is emphasized. */
export function PricingTiers(p: {
  title: string;
  eyebrow?: string;
  tiers: Array<{ name: string; price: string; period?: string; features: string[]; highlight?: boolean }>;
}): ComposeNode {
  return (
    <Frame eyebrow={p.eyebrow} title={p.title}>
      <grid columns={p.tiers.length} gap={24}>
        {p.tiers.map((t, i) => (
          <box name={`tier-${i + 1}`} fill={t.highlight ? "accent1" : "bg2"} radius="$r-lg" padding={28}>
            <column gap={12}>
              {/* Name, price and period share one height across tiers, so every feature list
                  starts level, whether or not a tier's period needs its own line. */}
              <column matchHeight="tier-head" gap={12}>
                <text
                  matchHeight="tier-name"
                  className={`text-2xl font-semibold ${t.highlight ? "text-$on-accent" : "text-tx1+30"}`}
                >
                  {t.name}
                </text>
                <text
                  matchHeight="tier-price"
                  className={`text-6xl $num ${t.highlight ? "text-$on-accent" : "text-tx1"}`}
                >
                  {t.price}
                  {t.period && t.period.length <= SHORT_PERIOD ? (
                    <run style={{ size: 24, bold: false }}>{` ${t.period}`}</run>
                  ) : null}
                </text>
                {t.period && t.period.length > SHORT_PERIOD ? (
                  <text className={`text-2xl ${t.highlight ? "text-$on-accent" : "text-tx1+20"}`}>
                    {t.period}
                  </text>
                ) : null}
              </column>
              <Bullets
                items={t.features}
                className={`text-xl ${t.highlight ? "text-$on-accent" : "text-tx1+20"}`}
              />
            </column>
          </box>
        ))}
      </grid>
    </Frame>
  );
}

// 19 --------------------------------------------------------------------------------------------

/** Questions and answers in two columns. */
export function Faq(p: { title?: string; items: Array<{ q: string; a: string }> }): ComposeNode {
  return (
    <Frame title={p.title ?? "Frequently asked questions"}>
      <grid columns={2} gap={{ x: 56, y: 40 }}>
        {p.items.map((item, i) => (
          <column name={`faq-${i + 1}`} gap={8}>
            <text className="text-2xl font-bold text-tx1">{item.q}</text>
            <text className="text-xl text-tx1+35">{item.a}</text>
          </column>
        ))}
      </grid>
    </Frame>
  );
}

// 20 --------------------------------------------------------------------------------------------

/** Closing slide: thank-you or call to action, with contact lines. */
export function Closing(p: { title: string; subtitle?: string; contact?: string[] }): ComposeNode {
  return (
    <column name="closing" padding={{ x: 96, y: 80 }} justify="center" gap={20}>
      <text name="title" className="$display">
        {p.title}
      </text>
      {p.subtitle ? (
        <text className="text-3xl text-tx1+30" maxWidth={960}>
          {p.subtitle}
        </text>
      ) : null}
      {p.contact && p.contact.length > 0 ? (
        <column gap={6}>
          <rule line="2px solid accent1" width={96} />
          {p.contact.map((c) => (
            <text className="text-2xl text-tx1+30">{c}</text>
          ))}
        </column>
      ) : null}
    </column>
  );
}

/** Every recipe by name. */
export const RECIPES = {
  TitleSlide,
  SectionDivider,
  TitleBullets,
  TwoColumns,
  KpiCards,
  BigNumber,
  Quote,
  ImageText,
  ChartTakeaway,
  TwoCharts,
  ComparisonTable,
  Agenda,
  Timeline,
  ProcessSteps,
  TeamGrid,
  ProsCons,
  Matrix2x2,
  BeforeAfter,
  PricingTiers,
  Faq,
  Closing,
} as const;
registerRecipes(RECIPES);
