/**
 * The Pensionsbrygga figures: one renderer, several views.
 *
 * Both of the tab's figures are the same shape -- a value per age, from the
 * year work stops -- so they share a renderer rather than repeating the axis,
 * the gridlines and the hover three times over. A spec says what to draw:
 * `lines` for the comparisons (capital left, the difference, the pension so
 * far, what the pensions leave a month, the return on waiting, the chance of
 * being alive) and `bars` for the stacked "where the money comes from", which
 * is the only view with both.
 *
 * No new colours. The two choices read as `chart.ts`'s own diverging pair for
 * retiring earlier and later (`--fig-pa-m2`/`--fig-pa-p2`), which is the same
 * distinction this tab draws; the stacked parts reuse the agreement steps
 * (`--fig-ag-*`), already validated for contrast and colour blindness in both
 * themes. The hover is `chart.ts`'s shape in miniature -- the same `.tooltip`,
 * `.tooltip-row` and `.crosshair` the other figures style -- rather than an
 * export added to that file for one caller.
 */
import { HEIGHT, PLOT, WIDTH, el, label, newSvg } from "./chart.js";
import type { Lang } from "./i18n.js";
import { niceTicks } from "./pensionAgeChart.js";

/** Room above the plot for a second row of mark labels (see `renderBridgeFigure`). */
const MARK_HEADROOM = 8;

/** A choice's own colour: earlier is warm, later is cool, as in "När ta ut pensionen?". */
export const EARLY_COLOUR = "--fig-pa-m2";
export const LATE_COLOUR = "--fig-pa-p2";

export interface BridgeSeries {
  readonly key: string;
  readonly name: string;
  readonly colour: string;
  /** Which mark it draws, so its key reads as the thing on the page. */
  readonly kind: "line" | "bar";
  /** One value per age, or `undefined` where the series does not reach. */
  readonly values: readonly (number | undefined)[];
  readonly dashed?: boolean;
}

/** A vertical rule: the lifespan the verdict is read at, the break-even age. */
export interface BridgeMark {
  readonly age: number;
  readonly text: string;
  readonly colour: string;
}

export interface BridgeFigureSpec {
  readonly lang: Lang;
  readonly title: string;
  readonly ages: readonly number[];
  readonly lines?: readonly BridgeSeries[];
  /** Stacked from the baseline up, in order. */
  readonly bars?: readonly BridgeSeries[];
  readonly marks?: readonly BridgeMark[];
  /** Formats a value for the axis and the hover. */
  readonly format: (value: number) => string;
  /** The axis's own shorter formatting, where it differs. */
  readonly axisFormat?: (value: number) => string;
  /** The unit over the axis, where the shorter formatting drops it ("mn kr"). */
  readonly axisTitle?: string;
  /** Extra hover rows that are not series of their own. */
  readonly extra?: (index: number) => readonly (readonly [string, string])[];
  readonly headingFor: (age: number) => string;
}

/**
 * A legend/hover key, in `styles.css`'s own classes.
 *
 * `kind` tells a stacked part from a line: a part is a filled square, a line
 * the 18px rule the other figures' keys use -- dashed where the line itself is
 * (the spending goal), solid otherwise, which is `renderCompareChart`'s own
 * departure from the "always dashed" convention and for the same reason: these
 * lines really are solid.
 */
function swatchFor(swatch: HTMLSpanElement, item: BridgeSeries): void {
  if (item.kind === "bar") {
    swatch.className = "swatch";
    swatch.style.background = `var(${item.colour})`;
    return;
  }
  swatch.className = item.dashed ? "swatch swatch-line" : "swatch swatch-line-solid";
  swatch.style.borderTopColor = `var(${item.colour})`;
}

/** The legend under a figure, in `chart.ts`'s own `.legend` shape. */
export function bridgeLegend(series: readonly BridgeSeries[]): HTMLElement {
  const list = document.createElement("ul");
  list.className = "legend";
  for (const item of series) {
    const entry = document.createElement("li");
    const swatch = document.createElement("span");
    swatchFor(swatch, item);
    const name = document.createElement("span");
    name.textContent = item.name;
    entry.append(swatch, name);
    list.append(entry);
  }
  return list;
}

export function renderBridgeFigure(spec: BridgeFigureSpec): { svg: SVGSVGElement; attachHover: (figure: HTMLElement) => void } {
  const { ages } = spec;
  const svg = newSvg(spec.title);
  // A little headroom above the plot, for the two stacked mark labels: an 11px
  // label's ascender reaches ten pixels above its baseline, and `PLOT.top` is
  // 26, so the upper of two leans over the top edge of the default viewBox.
  // Extending the box upward is local to this renderer and moves nothing else.
  svg.setAttribute("viewBox", `0 ${-MARK_HEADROOM} ${WIDTH} ${HEIGHT + MARK_HEADROOM}`);
  const lines = spec.lines ?? [];
  const bars = spec.bars ?? [];
  const axisFormat = spec.axisFormat ?? spec.format;

  // The extent covers every line and, for the stacks, each age's own total.
  let lo = 0;
  let hi = 0;
  ages.forEach((_, i) => {
    let up = 0;
    let down = 0;
    for (const bar of bars) {
      const v = bar.values[i];
      if (v === undefined || !Number.isFinite(v)) continue;
      if (v >= 0) up += v;
      else down += v;
    }
    hi = Math.max(hi, up);
    lo = Math.min(lo, down);
    for (const line of lines) {
      const v = line.values[i];
      if (v === undefined || !Number.isFinite(v)) continue;
      hi = Math.max(hi, v);
      lo = Math.min(lo, v);
    }
  });
  const ticks = niceTicks(lo, hi || 1, 5);
  const span = ticks.hi - ticks.lo || 1;
  const y = (v: number) => PLOT.bottom - ((Math.min(Math.max(v, ticks.lo), ticks.hi) - ticks.lo) / span) * (PLOT.bottom - PLOT.top);
  const slot = (PLOT.right - PLOT.left) / Math.max(ages.length, 1);
  const x = (i: number) => PLOT.left + (i + 0.5) * slot;

  if (spec.axisTitle !== undefined) {
    const unit = label(spec.axisTitle, 4, PLOT.top - 14, "axis-title");
    unit.style.textAnchor = "start";
    svg.append(unit);
  }

  for (const tick of ticks.ticks) {
    const py = y(tick);
    svg.append(el("line", { x1: PLOT.left, x2: PLOT.right, y1: py, y2: py, class: tick === 0 ? "axis" : "grid" }));
    svg.append(label(axisFormat(tick), PLOT.left - 8, py + 4, "tick tick-y"));
  }

  // Every fifth age, so the labels never collide at this width.
  ages.forEach((age, i) => {
    if (age % 5 !== 0) return;
    const text = label(String(age), x(i), PLOT.bottom + 18, "tick tick-x");
    text.style.textAnchor = "middle";
    svg.append(text);
  });

  const width = Math.max(1, slot - Math.min(3, slot * 0.25));
  ages.forEach((_, i) => {
    let up = 0;
    let down = 0;
    for (const bar of bars) {
      const v = bar.values[i];
      if (v === undefined || !Number.isFinite(v) || v === 0) continue;
      const from = v >= 0 ? up : down;
      const to = from + v;
      if (v >= 0) up = to;
      else down = to;
      const top = Math.min(y(from), y(to));
      const height = Math.abs(y(to) - y(from));
      if (height < 0.2) continue;
      svg.append(
        el("rect", {
          x: (x(i) - width / 2).toFixed(1),
          y: top.toFixed(1),
          width: width.toFixed(1),
          height: height.toFixed(1),
          fill: `var(${bar.colour})`,
        }),
      );
    }
  });

  for (const line of lines) {
    let d = "";
    let pen = false;
    ages.forEach((_, i) => {
      const v = line.values[i];
      if (v === undefined || !Number.isFinite(v)) {
        pen = false;
        return;
      }
      d += `${pen ? "L" : "M"}${x(i).toFixed(1)},${y(v).toFixed(1)} `;
      pen = true;
    });
    if (d === "") continue;
    svg.append(
      el("path", {
        d,
        fill: "none",
        stroke: `var(${line.colour})`,
        "stroke-width": line.dashed ? 2 : 2.5,
        "stroke-linejoin": "round",
        "stroke-linecap": "round",
        ...(line.dashed ? { "stroke-dasharray": "6 4" } : {}),
      }),
    );
  }

  // The marks last, so a rule reads over the bars rather than under them.
  //
  // Two marks close together get one line each rather than one on top of the
  // other, and both baselines are inside the figure: an 11px label hung off
  // `PLOT.top` has its ascender above the viewBox and is cut, which is what
  // the lifted one used to be. Both rules start under the lower label, so
  // neither is drawn through the other's text.
  const LABEL_LOW = PLOT.top - 4;
  const LABEL_HIGH = LABEL_LOW - 13;
  let previous: number | undefined;
  let lifted = false;
  for (const mark of [...(spec.marks ?? [])].sort((a, b) => a.age - b.age)) {
    const i = ages.indexOf(mark.age);
    if (i < 0) continue;
    lifted = previous !== undefined && Math.abs(x(i) - previous) < 120 ? !lifted : false;
    previous = x(i);
    const baseline = lifted ? LABEL_HIGH : LABEL_LOW;
    svg.append(
      el("line", {
        x1: x(i),
        x2: x(i),
        y1: LABEL_LOW + 3,
        y2: PLOT.bottom,
        stroke: `var(${mark.colour})`,
        "stroke-width": 1.25,
        "stroke-dasharray": "2 3",
      }),
    );
    const atEnd = x(i) > WIDTH - 120;
    const text = label(mark.text, x(i) + (atEnd ? -5 : 5), baseline, "tick");
    text.style.textAnchor = atEnd ? "end" : "start";
    text.style.fill = `var(${mark.colour})`;
    text.style.fontWeight = "600";
    svg.append(text);
  }

  const attachHover = (figure: HTMLElement) => {
    if (ages.length === 0) return;
    const crosshair = el("line", { y1: PLOT.top, y2: PLOT.bottom, class: "crosshair", x1: 0, x2: 0 });
    crosshair.style.display = "none";
    svg.append(crosshair);
    const tip = document.createElement("div");
    tip.className = "tooltip";
    tip.hidden = true;
    figure.append(tip);

    svg.addEventListener("pointermove", (event: PointerEvent) => {
      const box = svg.getBoundingClientRect();
      const inView = ((event.clientX - box.left) / box.width) * WIDTH;
      let index = 0;
      ages.forEach((_, i) => {
        if (Math.abs(x(i) - inView) < Math.abs(x(index) - inView)) index = i;
      });
      crosshair.setAttribute("x1", String(x(index)));
      crosshair.setAttribute("x2", String(x(index)));
      crosshair.style.display = "";

      tip.replaceChildren();
      const head = document.createElement("strong");
      head.textContent = spec.headingFor(ages[index]!);
      tip.append(head);
      for (const item of [...bars, ...lines]) {
        const v = item.values[index];
        if (v === undefined || !Number.isFinite(v)) continue;
        const row = document.createElement("div");
        row.className = "tooltip-row";
        const swatch = document.createElement("span");
        swatchFor(swatch, item);
        const name = document.createElement("span");
        name.textContent = item.name;
        const value = document.createElement("span");
        value.className = "num";
        value.textContent = spec.format(v);
        row.append(swatch, name, value);
        tip.append(row);
      }
      for (const [name, value] of spec.extra?.(index) ?? []) {
        const row = document.createElement("div");
        row.className = "tooltip-row tooltip-total";
        // `.tooltip-row` is a three-column grid (swatch, name, value), so a
        // row with no swatch still needs the cell: without it the caption
        // sits in the 18px column and runs over its own amount.
        row.append(document.createElement("span"));
        const caption = document.createElement("span");
        caption.textContent = name;
        const amount = document.createElement("span");
        amount.className = "num";
        amount.textContent = value;
        row.append(caption, amount);
        tip.append(row);
      }
      tip.hidden = false;
      // Centred on the crosshair, but never hanging off either edge: the box
      // is translated by half its own width, so that half is the margin.
      const figureBox = figure.getBoundingClientRect();
      const half = tip.getBoundingClientRect().width / 2 + 4;
      const left = box.left - figureBox.left + (x(index) / WIDTH) * box.width;
      tip.style.left = `${Math.min(Math.max(left, half), Math.max(figureBox.width - half, half))}px`;
    });
    svg.addEventListener("pointerleave", () => {
      crosshair.style.display = "none";
      tip.hidden = true;
    });
  };

  return { svg, attachHover };
}

/** The y extent of a figure, for a caller that needs the height it drew at. */
export const FIGURE_SIZE = { width: WIDTH, height: HEIGHT } as const;
