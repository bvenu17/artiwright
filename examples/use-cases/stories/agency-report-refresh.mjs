// Marketing agency: last month's client report, refreshed in place with this month's numbers.
// Tidewater Digital owes 40 clients a monthly performance deck by the 5th. Each client already has
// a branded deck from last month. Tidewater's reporting product runs Artiwright's HTTP server in
// Docker: every night it opens the client's last deck, puts in the new month's GA4, Google Ads and
// Meta figures, and leaves everything else (brand, layout, notes, wording) exactly as it was.
// This is one client, Harbor & Pine Outfitters; the same code runs for all 40.

import * as R from "../../../packages/compose/dist/index.js";
import { Presentation, defineTheme } from "../../../packages/presentation/dist/index.js";
import { add, catchOnSlide, csv, finishDeck, handOver, rng, round } from "../lib.mjs";

const CHANNELS = [
  // name, August sessions a day, engaged share, add-to-cart rate, order value
  ["Organic Search", 1450, 0.66, 0.072, 121],
  ["Paid Search", 910, 0.61, 0.084, 117],
  ["Paid Social", 760, 0.48, 0.051, 98],
  ["Email", 410, 0.72, 0.11, 134],
  ["Direct", 620, 0.63, 0.079, 126],
  ["Referral", 190, 0.58, 0.06, 112],
];

/** A month of the three exports, shaped as GA4, Google Ads and Meta Ads Manager write them. */
function exports(year, mon, seed, launch) {
  const r = rng(seed);
  const days = new Date(Date.UTC(year, mon, 0)).getUTCDate();
  const ga4 = [];
  const google = [];
  const meta = [];
  const googleCampaigns = launch
    ? [
        ["Brand - Search", 95, 0.12, 9.5],
        ["Nonbrand - Jackets", 210, 0.035, 4.1],
        ["Nonbrand - Boots", 160, 0.03, 3.2],
        ["Shopping - All products", 240, 0.028, 4.6],
        ["PMax - Fall Layers", 260, 0.031, 5.4],
      ]
    : [
        ["Brand - Search", 90, 0.12, 9.8],
        ["Nonbrand - Jackets", 170, 0.033, 3.9],
        ["Nonbrand - Boots", 190, 0.031, 3.6],
        ["Shopping - All products", 230, 0.027, 4.4],
        ["PMax - Summer Clearance", 180, 0.029, 3.1],
      ];
  const metaAds = launch
    ? [
        ["Prospecting - Fall Layers", "Fall Layers - Video 15s", 210, 4.6],
        ["Prospecting - Fall Layers", "Fall Layers - Carousel", 160, 3.4],
        ["Prospecting - Fall Layers", "Trail Boots - UGC", 120, 2.6],
        ["Retargeting - Cart", "Cart reminder - Static", 70, 6.9],
      ]
    : [
        ["Prospecting - Summer", "Summer Sale - Carousel", 190, 2.8],
        ["Prospecting - Summer", "Lake Day - Video 15s", 150, 2.4],
        ["Prospecting - Summer", "Trail Boots - UGC", 110, 2.5],
        ["Retargeting - Cart", "Cart reminder - Static", 70, 6.6],
      ];
  for (let d = 1; d <= days; d++) {
    const date = new Date(Date.UTC(year, mon - 1, d));
    const weekend = [0, 6].includes(date.getUTCDay()) ? 1.18 : 1;
    // The fall launch on the 15th lifts paid social and email for the rest of the month.
    const lifted = launch && d >= 15;
    for (const [name, base, engaged, atc, aov] of CHANNELS) {
      const lift =
        lifted && name === "Paid Social" ? 1.45 : lifted && name === "Email" ? 1.3 : launch ? 1.03 : 1;
      const sessions = Math.round(base * weekend * lift * (1 + 0.08 * r.normal()));
      const engagedN = Math.round(sessions * engaged * (1 + 0.04 * r.normal()));
      const carts = Math.round(sessions * atc * (1 + 0.1 * r.normal()));
      const checkouts = Math.round(carts * r.between(0.52, 0.6));
      const purchases = Math.round(checkouts * r.between(0.58, 0.66));
      ga4.push([
        date,
        name,
        sessions,
        engagedN,
        carts,
        checkouts,
        purchases,
        round(purchases * aov * r.between(0.9, 1.1), 2),
      ]);
    }
    for (const [name, spend, cvr, roas] of googleCampaigns) {
      const s = round(spend * (1 + 0.12 * r.normal()), 2);
      const clicks = Math.round((s / r.between(1.1, 1.6)) * (name.startsWith("Brand") ? 1.8 : 1));
      const conversions = Math.round(clicks * cvr * r.between(0.85, 1.15));
      google.push([date, name, s, clicks, conversions, round(s * roas * r.between(0.8, 1.2), 2)]);
    }
    for (const [campaign, ad, spend, roas] of metaAds) {
      const lift = lifted && campaign.includes("Fall") ? 1.35 : 1;
      const s = round(spend * lift * (1 + 0.1 * r.normal()), 2);
      const impressions = Math.round(s * r.between(70, 95));
      const clicks = Math.round(impressions * r.between(0.009, 0.014));
      const value = round(s * roas * r.between(0.75, 1.25), 2);
      meta.push([date, campaign, ad, s, impressions, clicks, Math.round(value / r.between(92, 104)), value]);
    }
  }
  return {
    ga4: csv([
      [
        "Date",
        "Session default channel group",
        "Sessions",
        "Engaged sessions",
        "Add to carts",
        "Checkouts",
        "Purchases",
        "Purchase revenue",
      ],
      ...ga4,
    ]),
    ads: csv([["Day", "Campaign", "Cost", "Clicks", "Conversions", "Conv. value"], ...google]),
    meta: csv([
      [
        "Day",
        "Campaign name",
        "Ad name",
        "Amount spent (USD)",
        "Impressions",
        "Link clicks",
        "Purchases",
        "Purchases conversion value",
      ],
      ...meta,
    ]),
  };
}

/** CSV text to objects keyed by header (the exports quote nothing they don't need to). */
function parse(text) {
  const [head, ...lines] = text
    .trimEnd()
    .split("\n")
    .map((l) => l.split(","));
  return lines.map((cells) =>
    Object.fromEntries(head.map((h, i) => [h, Number.isNaN(Number(cells[i])) ? cells[i] : Number(cells[i])])),
  );
}

/** Everything the report shows, from the three exports. */
function figures({ ga4, ads, meta }) {
  const g = parse(ga4);
  const a = parse(ads);
  const fb = parse(meta);
  const sum = (rows, key) => rows.reduce((t, x) => t + x[key], 0);
  const days = [...new Set(g.map((x) => x.Date))];
  const spend = sum(a, "Cost") + sum(fb, "Amount spent (USD)");
  const revenue = sum(a, "Conv. value") + sum(fb, "Purchases conversion value");
  const day = (d) => Number(d.slice(8, 10));
  const weeks = [
    [1, 7],
    [8, 14],
    [15, 21],
    [22, 28],
    [29, days.length],
  ];
  const campaigns = [
    ...[...new Set(a.map((x) => x.Campaign))].map((c) => {
      const rows = a.filter((x) => x.Campaign === c);
      return {
        name: c,
        platform: "Google Ads",
        spend: sum(rows, "Cost"),
        conv: sum(rows, "Conversions"),
        revenue: sum(rows, "Conv. value"),
      };
    }),
    ...[...new Set(fb.map((x) => x["Campaign name"]))].map((c) => {
      const rows = fb.filter((x) => x["Campaign name"] === c);
      return {
        name: c,
        platform: "Meta",
        spend: sum(rows, "Amount spent (USD)"),
        conv: sum(rows, "Purchases"),
        revenue: sum(rows, "Purchases conversion value"),
      };
    }),
  ].sort((x, y) => y.revenue - x.revenue);
  const creatives = [...new Set(fb.map((x) => x["Ad name"]))]
    .map((ad) => {
      const rows = fb.filter((x) => x["Ad name"] === ad);
      return {
        ad,
        campaign: rows[0]["Campaign name"],
        spend: sum(rows, "Amount spent (USD)"),
        purchases: sum(rows, "Purchases"),
        roas: sum(rows, "Purchases conversion value") / sum(rows, "Amount spent (USD)"),
      };
    })
    .sort((x, y) => y.roas - x.roas);
  return {
    days: days.map((d) => new Date(`${d}T00:00:00Z`)),
    sessionsByDay: days.map((d) =>
      sum(
        g.filter((x) => x.Date === d),
        "Sessions",
      ),
    ),
    channels: CHANNELS.map(([c]) => ({
      name: c,
      sessions: sum(
        g.filter((x) => x["Session default channel group"] === c),
        "Sessions",
      ),
    })),
    sessions: sum(g, "Sessions"),
    funnel: [
      ["Sessions", "Sessions"],
      ["Engaged", "Engaged sessions"],
      ["Added to cart", "Add to carts"],
      ["Checkout", "Checkouts"],
      ["Purchased", "Purchases"],
    ].map(([label, key]) => [label, sum(g, key)]),
    purchases: sum(g, "Purchases"),
    spend,
    roas: revenue / spend,
    weeks: weeks.map(([from, to]) => ({
      from,
      to,
      spend:
        sum(
          a.filter((x) => day(x.Day) >= from && day(x.Day) <= to),
          "Cost",
        ) +
        sum(
          fb.filter((x) => day(x.Day) >= from && day(x.Day) <= to),
          "Amount spent (USD)",
        ),
      conv:
        sum(
          a.filter((x) => day(x.Day) >= from && day(x.Day) <= to),
          "Conversions",
        ) +
        sum(
          fb.filter((x) => day(x.Day) >= from && day(x.Day) <= to),
          "Purchases",
        ),
    })),
    campaigns,
    creatives,
  };
}

// The later stages are too narrow to hold a number: the counts go in the stage names.
const FUNNEL_LABELS = false;
const n0 = (x) => Math.round(x).toLocaleString("en-US");
const usd = (x) => `$${n0(x)}`;
const thousands = (x, money = "") => `${money}${(x / 1000).toFixed(1)}K`;
const pct = (x) => `${x >= 0 ? "+" : "−"}${Math.abs(Math.round(x * 100))}%`;

/** The slides' words and numbers for a month; the same function wrote last month's deck. */
function content(f, monthName, prev, prevName) {
  const top = f.channels.toSorted((x, y) => y.sessions - x.sessions);
  const peak = f.sessionsByDay.indexOf(Math.max(...f.sessionsByDay));
  const perDay = (ws) => ws.reduce((t, w) => t + w.conv, 0) / ws.reduce((t, w) => t + w.to - w.from + 1, 0);
  const [early, late] = [perDay(f.weeks.slice(0, 2)), perDay(f.weeks.slice(2))];
  const rows = f.campaigns
    .slice(0, 5)
    .map((c) => [c.name, c.platform, Math.round(c.spend), c.conv, Math.round(c.revenue)]);
  const total = [0, 0, 0].map((_, k) => rows.reduce((t, r) => t + r[k + 2], 0));
  const funnelRate = f.funnel[4][1] / f.funnel[0][1];
  const delta = (now, then, fmt) => (then ? `${fmt(now, then)} vs ${prevName}` : "First month");
  const up = (now, then) => (!then ? "flat" : now >= then ? "up" : "down");
  return {
    cover: `${monthName} 2026 results`,
    kpiTitle:
      prev && f.purchases >= prev.purchases
        ? `Purchases up ${Math.round((f.purchases / prev.purchases - 1) * 100)}% on ${f.spend >= prev.spend ? "higher" : "lower"} ad spend`
        : prev
          ? `Purchases down ${Math.round((1 - f.purchases / prev.purchases) * 100)}% from ${prevName}`
          : `${n0(f.purchases)} purchases in ${monthName}`,
    kpis: [
      {
        label: "Sessions",
        value: thousands(f.sessions),
        delta: delta(f.sessions, prev?.sessions, (a, b) => pct(a / b - 1)),
        trend: up(f.sessions, prev?.sessions),
      },
      {
        label: "Purchases",
        value: n0(f.purchases),
        delta: delta(f.purchases, prev?.purchases, (a, b) => pct(a / b - 1)),
        trend: up(f.purchases, prev?.purchases),
      },
      {
        label: "ROAS",
        value: `${f.roas.toFixed(1)}x`,
        delta: delta(round(f.roas, 1), prev?.roas, (a, b) =>
          a === b ? "Flat" : `${a > b ? "+" : "−"}${Math.abs(a - b).toFixed(1)}x`,
        ),
        trend: up(round(f.roas, 1), prev?.roas),
      },
      {
        label: "Ad spend",
        value: thousands(f.spend, "$"),
        delta: delta(f.spend, prev?.spend, (a, b) => pct(a / b - 1)),
        trend: "flat",
      },
    ],
    trendTitle: `Sessions peaked on ${f.days[peak].toLocaleDateString("en-US", { month: "short", day: "numeric", timeZone: "UTC" })} at ${n0(f.sessionsByDay[peak])}`,
    trend: {
      categories: f.days.map((d) =>
        d.toLocaleDateString("en-US", { month: "short", day: "numeric", timeZone: "UTC" }),
      ),
      series: [{ name: "Sessions", values: f.sessionsByDay }],
      // A label a week: the 1st, 8th, 15th, 22nd and 29th.
      axes: { x: { labelEvery: 7 } },
    },
    trendTakeaways: [
      `${n0(f.sessions / f.days.length)} sessions a day on average`,
      `Weekends ran ${Math.round((avg(f, true) / avg(f, false) - 1) * 100)}% above weekdays`,
      `${top[0].name} brought ${Math.round((top[0].sessions / f.sessions) * 100)}% of visits`,
    ],
    mixTitle: `${top[0].name} and ${top[1].name} bring ${Math.round(((top[0].sessions + top[1].sessions) / f.sessions) * 100)}% of sessions`,
    mix: {
      categories: f.channels.map((c) => c.name),
      series: [{ name: "Sessions", values: f.channels.map((c) => c.sessions) }],
    },
    mixTakeaways: f.channels
      .toSorted((x, y) => y.sessions - x.sessions)
      .slice(0, 3)
      .map((c) => `${c.name}: ${n0(c.sessions)} sessions`),
    comboTitle: `Paid conversions ${late >= early ? "rose" : "fell"} to ${Math.round(late)} a day after the 15th`,
    combo: {
      categories: f.weeks.map((w) => `${monthName.slice(0, 3)} ${w.from}–${w.to}`),
      // A day's average in each stretch, so the short last stretch compares fairly.
      series: [
        { name: "Ad spend a day", values: f.weeks.map((w) => Math.round(w.spend / (w.to - w.from + 1))) },
        {
          name: "Paid conversions a day",
          values: f.weeks.map((w) => round(w.conv / (w.to - w.from + 1), 1)),
        },
      ],
    },
    comboTakeaways: [
      `${Math.round(early)} a day before the 15th, ${Math.round(late)} after`,
      `${usd(f.spend)} across Google and Meta, ${usd(f.spend / f.weeks.reduce((t, w) => t + w.conv, 0))} a conversion`,
      `ROAS ${f.roas.toFixed(1)}x on platform-reported revenue`,
    ],
    funnelTitle: `${(funnelRate * 100).toFixed(1)}% of sessions ended in a purchase`,
    funnel: {
      categories: f.funnel.map(([l, x]) => `${l}: ${n0(x)}`),
      series: [{ name: "Visitors", values: f.funnel.map(([, x]) => x) }],
    },
    funnelTakeaways: [
      `${Math.round((f.funnel[2][1] / f.funnel[1][1]) * 100)}% of engaged visits added to cart`,
      `${Math.round((f.funnel[4][1] / f.funnel[2][1]) * 100)}% of carts became orders`,
      `${n0(f.funnel[2][1] - f.funnel[4][1])} carts abandoned`,
    ],
    tableTitle: `${rows[0][0]} led on revenue: ${usd(rows[0][4])}`,
    table: [
      ["Campaign", "Platform", "Spend", "Purchases", "Revenue"],
      ...rows.map((r) => [r[0], r[1], usd(r[2]), n0(r[3]), usd(r[4])]),
      ["Total, top five", "", usd(total[0]), n0(total[1]), usd(total[2])],
    ],
  };
}

function avg(f, weekend) {
  const xs = f.days.flatMap((d, i) =>
    [0, 6].includes(d.getUTCDay()) === weekend ? [f.sessionsByDay[i]] : [],
  );
  return xs.reduce((t, x) => t + x, 0) / xs.length;
}

/** Last month's deck, as Harbor & Pine already has it (built here so the story stands alone). */
function augustDeck(f, july) {
  const c = content(f, "August", july, "July");
  const deck = Presentation.create({ theme: defineTheme({ brand: "#1F4E46", name: "Harbor & Pine" }) });
  add(
    deck,
    R.TitleSlide({
      eyebrow: "Harbor & Pine Outfitters · Monthly performance",
      title: c.cover,
      subtitle: "Prepared by Tidewater Digital",
      date: "Sent 5 September 2026",
    }),
  );
  add(deck, R.KpiCards({ eyebrow: "August at a glance", title: c.kpiTitle, kpis: c.kpis }));
  add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Traffic",
      title: c.trendTitle,
      chart: { type: "line", ...c.trend, format: "#,##0" },
      takeaways: c.trendTakeaways,
    }),
  );
  add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Channels",
      title: c.mixTitle,
      chart: { type: "doughnut", ...c.mix, legend: "right" },
      takeaways: c.mixTakeaways,
    }),
  );
  add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Paid media",
      title: c.comboTitle,
      chart: {
        type: "column",
        categories: c.combo.categories,
        series: [c.combo.series[0], { ...c.combo.series[1], type: "line", axis: "secondary" }],
        axes: { y: { format: "$#,##0" }, y2: { format: "#,##0" } },
      },
      takeaways: c.comboTakeaways,
    }),
  );
  add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Conversion",
      title: c.funnelTitle,
      chart: { type: "funnel", ...c.funnel, dataLabels: FUNNEL_LABELS },
      takeaways: c.funnelTakeaways,
    }),
  );
  add(deck, R.ComparisonTable({ eyebrow: "Campaigns", title: c.tableTitle, rows: c.table }));
  add(
    deck,
    R.Agenda({
      title: "Plan for September",
      items: [
        "Launch Fall Layers on Meta and Performance Max",
        "Move budget from Boots to Jackets search",
        "Back-to-school email series",
        "Rewrite product feed titles",
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "Monthly report for the Harbor & Pine marketing team.",
      "Four numbers the client tracks; ROAS is platform-reported revenue over ad spend.",
      "Daily sessions from GA4, all channels.",
      "Session share by GA4 default channel group.",
      "Google Ads and Meta combined, by week of the month.",
      "GA4 ecommerce funnel, all channels.",
      "Top five campaigns by platform-reported revenue.",
      "What we will do next month; agreed on the monthly call.",
    ][i];
  });
  return deck;
}

export default async function agencyReportRefresh({ dir, m }) {
  // ------------------------------------------------------------------ what the job starts from
  const july = figures(exports(2026, 7, 707, false));
  const august = figures(exports(2026, 8, 808, false));
  const sep = exports(2026, 9, 909, true);
  const lastMonth = await handOver(
    m,
    dir,
    "harbor-pine-august-2026.pptx",
    augustDeck(august, { ...july, roas: round(july.roas, 1) }),
    "Last month's report, as the client has it",
  );
  await handOver(
    m,
    dir,
    "ga4_sessions.csv",
    sep.ga4,
    "GA4: daily sessions and ecommerce funnel by channel, September",
  );
  await handOver(
    m,
    dir,
    "ads_campaigns.csv",
    sep.ads,
    "Google Ads: daily cost, clicks, conversions and value by campaign",
  );
  await handOver(m, dir, "meta_ads.csv", sep.meta, "Meta Ads Manager: daily spend and purchases by ad");

  // ---------------------------------------------------------------- open, refresh, keep the rest
  const f = figures(sep);
  const deck = await Presentation.open(lastMonth);
  deck.comments.setAuthor({ name: "Tidewater reporting job" });
  const [cover, kpis, trend, mix, combo, funnel, campaigns, plan] = deck.slides.items;
  const named = (slide, name) => slide.elements.find((e) => (e.name ?? e.options?.name) === name);
  const texts = (slide) => slide.elements.filter((e) => typeof e.replaceText === "function");
  const swap = (shape, now) => shape.text !== now && shape.replaceText(shape.text, now);
  // Last month's figures are on last month's cards: the deltas compare against what the client saw.
  const card = (i) => named(kpis, `kpi-${i}-value`).text;
  const num = (s) => Number(s.replace(/[$,xK]/g, "")) * (s.endsWith("K") ? 1000 : 1);
  const prev = { sessions: num(card(1)), purchases: num(card(2)), roas: num(card(3)), spend: num(card(4)) };
  const c = content(f, "September", prev, "August");

  for (const shape of texts(cover)) shape.replaceText("August", "September");
  for (const shape of texts(cover)) shape.replaceText("Sent 5 September 2026", "Sent 5 October 2026");
  swap(named(kpis, "title"), c.kpiTitle);
  named(kpis, "eyebrow").replaceText("AUGUST", "SEPTEMBER");
  c.kpis.forEach((k, i) => {
    swap(named(kpis, `kpi-${i + 1}-value`), k.value);
    // The delta is the card's last line. It keeps its style unless the direction flipped.
    const box = named(kpis, `kpi-${i + 1}`).frame;
    const delta = texts(kpis).find(
      (s) => s.text.endsWith("vs July") && s.frame.x >= box.x && s.frame.x < box.x + box.w,
    );
    const was = delta.text.startsWith("+") ? "up" : delta.text.startsWith("−") ? "down" : "flat";
    swap(delta, k.delta);
    if (was !== k.trend && i < 3)
      delta.update({
        textStyle: {
          size: 20,
          bold: true,
          color: { up: "green-700", down: "red-700", flat: "tx1+40" }[k.trend],
        },
      });
  });
  // Charts: new categories and values; the series keep their brand colors, axes and labels.
  const refresh = (slide, title, chart, takeaways) => {
    swap(named(slide, "title"), title);
    if (chart) named(slide, "chart").update(chart);
    const bullets = named(slide, "bullets");
    bullets.text.split("\n").forEach((line, i) => bullets.replaceText(line, takeaways[i]));
  };
  refresh(trend, c.trendTitle, c.trend, c.trendTakeaways);
  refresh(mix, c.mixTitle, c.mix, c.mixTakeaways);
  refresh(combo, c.comboTitle, c.combo, c.comboTakeaways);
  // A funnel is an Office 2016 chart the model keeps as drawn but can't edit: replace it in its frame.
  const oldFunnel = funnel.elements.find((e) => e.kind === "chart");
  const frame = oldFunnel.frame;
  funnel.remove(oldFunnel);
  const newFunnel = funnel.charts.add("funnel", {
    frame,
    name: "chart",
    ...c.funnel,
    legend: false,
    dataLabels: FUNNEL_LABELS,
  });
  refresh(funnel, c.funnelTitle, undefined, c.funnelTakeaways);
  swap(named(campaigns, "title"), c.tableTitle);
  const table = named(campaigns, "table");
  table.update({ rows: c.table });
  const items = [
    "Scale the best Fall Layers creative",
    "Cut Nonbrand - Boots bids 15%",
    "Grow the Black Friday early-access list",
    "Holiday feed and promotions live by Oct 20",
  ];
  // Retargeting always returns most; the creative worth scaling is the best prospecting one.
  const best = f.creatives.find((x) => x.campaign.startsWith("Prospecting"));
  items[0] = `Scale "${best.ad}" (ROAS ${best.roas.toFixed(1)}x)`;
  swap(
    texts(plan).find((s) => s.text === "Plan for September"),
    "Plan for October",
  );
  // Each item's box was sized to last month's words: widen it with the new ones.
  [
    "Launch Fall Layers on Meta and Performance Max",
    "Move budget from Boots to Jackets search",
    "Back-to-school email series",
    "Rewrite product feed titles",
  ].forEach((old, i) => {
    const item = texts(plan).find((s) => s.text === old);
    item.replaceText(old, items[i]);
    item.update({ frame: { ...item.frame, w: 1056 } });
  });

  // New this month: a slide on the best Meta creative. The draft fills the layout's body from the
  // creative-notes field (empty for this client) and sizes the chart for a slide wider than this one.
  const top = f.creatives.slice(0, 4);
  const creative = deck.slides.add({ layout: "title-and-content", body: "" });
  creative.placeholders.get("title").setText(`Top new creative: ${best.ad}, ${best.roas.toFixed(1)}x ROAS`, {
    textStyle: { size: 40, bold: true },
  });
  deck.slides.move(creative, 7);
  const chartSpec = {
    categories: top.map((x) => x.ad),
    series: [{ name: "ROAS", values: top.map((x) => round(x.roas, 2)) }],
    axes: { y: { format: '0.0"x"' } },
    title: "Return on ad spend by creative, Meta",
    legend: false,
  };
  const draft = creative.charts.add("bar", { frame: { x: 640, y: 190, w: 720, h: 440 }, ...chartSpec });
  creative.notes = "Meta ads only; ROAS is purchase value over amount spent, as Ads Manager reports it.";
  await catchOnSlide(m, dir, deck, creative, "content/placeholder", () => {
    creative.remove(creative.placeholders.get("body").element);
    creative.remove(draft);
    creative.charts.add("bar", { frame: { x: 72, y: 190, w: 700, h: 440 }, ...chartSpec });
    creative.shapes.add({
      geometry: "textbox",
      frame: { x: 812, y: 230, w: 396, h: 360 },
      text: [
        `${usd(best.spend)} spent, ${n0(best.purchases)} purchases`,
        `Retargeting returned ${f.creatives.find((x) => x.campaign.startsWith("Retargeting")).roas.toFixed(1)}x on a small, warm audience`,
        `Fall Layers ads took ${Math.round((f.creatives.filter((x) => x.ad.startsWith("Fall")).reduce((t, x) => t + x.spend, 0) / f.creatives.reduce((t, x) => t + x.spend, 0)) * 100)}% of Meta spend`,
      ].map((t) => ({ text: t, bullet: true, spaceAfter: 14 })),
      textStyle: { size: 24, color: "tx1+20" },
    });
  });

  cover.comment(
    "Refreshed overnight from the GA4, Google Ads and Meta exports. The same job runs for all 40 Tidewater clients; only the exports and the brand differ. Please check the new Top creative slide before this goes out on 5 October.",
    { replies: ["Checked: creative names match Ads Manager."] },
  );
  campaigns.comment(
    "PMax - Fall Layers is new this month; August's table had PMax - Summer Clearance in its place.",
    { target: table },
  );

  // What the refresh left exactly as the file had it: objects (shapes, tables, charts) by anchor.
  const objects = deck.slides.items.flatMap((s) => s.elements.filter((e) => e.id).map((e) => [s, e.id]));
  m.kept = {
    objects: objects.length,
    untouched: objects.filter(([s, id]) => deck.unchanged(s, id)).length,
    comments: deck.comments.items.length,
  };
  await finishDeck(m, dir, deck, "harbor-pine-september-2026.pptx", {
    slideCount: 9,
    nativeCharts: [trend.id, mix.id, combo.id, newFunnel.id, creative.id],
    nativeTables: [campaigns.id],
    tableTotals: [{ table: table.id, columns: [2, 3, 4] }],
    lint: { blockPreexisting: true },
  });
}
