/**
 * "Pensionsbrygga": the tab around `pensionBridge.ts`.
 *
 * Its own inputs, like the other question-mark tabs, with "Hämta från Prognos"
 * to copy the person across once. What it shows, in the order the question is
 * asked: the verdict at the lifespan being planned to, four figures that stand
 * on their own, a chart with six views of the same two choices, where each
 * year's money comes from, a row per lifespan, and the year-by-year table the
 * other tabs end with.
 *
 * The arithmetic is all in `pensionBridge.ts` and the drawing in
 * `pensionBridgeChart.ts`; this file is the form, the phrasing and the tables.
 */
import { BIRTH_YEARS, SCHEME_CHOICES } from "@typfallsmodellen/engine";
import type { DeathProbabilities, ModelContext, SchemeId, TypfallInput } from "@typfallsmodellen/engine";

import { fieldSet, rangeHint, span } from "./controls.js";
import type { Relabel } from "./controls.js";
import { csvExportButton, xlsxExportButton } from "./export.js";
import { kronor, percent as share } from "./format.js";
import type { Lang } from "./i18n.js";
import { h, mkr, panel, row, say, signed, tableOf, tkr } from "./pensionAgeUi.js";
import {
  BOUNDS,
  LAST_AGE,
  LIFELONG,
  OCC_FOLLOWS_CLAIM,
  OCC_PAYOUTS,
  SEX,
  bridgeRunsKey,
  computeBridge,
  defaultBridgeInput,
  earliestClaim,
  normaliseBridge,
  occPayoutName,
  riktalderOf,
} from "./pensionBridge.js";
import type { Bridge, BridgeChoice, BridgeInput, BridgeYear, SexId } from "./pensionBridge.js";
import { EARLY_COLOUR, LATE_COLOUR, bridgeLegend, renderBridgeFigure } from "./pensionBridgeChart.js";
import type { BridgeMark, BridgeSeries } from "./pensionBridgeChart.js";
import { cell, csvLine, delimiterFor, headCell } from "./tables.js";
import type { SheetData } from "./xlsx.js";

export interface PensionBridgeHandle {
  readonly element: HTMLElement;
  relabel(lang: Lang): void;
  setContext(context: ModelContext, deaths: DeathProbabilities): void;
}

/** The chart's own views, in the order the question unfolds. */
const VIEWS = ["capital", "diff", "cumulative", "net", "return", "survival"] as const;
type View = (typeof VIEWS)[number];

const VIEW_NAMES: Record<View, (l: Lang) => string> = {
  capital: (l) => say(l, "Kapital kvar, efter skatt", "Capital left, after tax"),
  diff: (l) => say(l, "Vinsten med att vänta (B − A)", "The gain from waiting (B − A)"),
  cumulative: (l) => say(l, "Allmän pension hittills, före skatt", "Public pension so far, before tax"),
  net: (l) => say(l, "Pensioner efter skatt per år", "Pensions after tax per year"),
  return: (l) => say(l, "Avkastning på att vänta", "The return on waiting"),
  survival: (l) => say(l, "Chans att vara i livet", "Chance of being alive"),
};

/** The stacked parts of a year, in the order they are drawn from. */
const PART_COLOURS = {
  publicPension: "--fig-ag-4",
  occupational: "--fig-ag-3",
  drawn: "--fig-ag-8",
  shortfall: "--fig-ag-2",
} as const;

const SEX_CHOICES: readonly { value: number; label: (l: Lang) => string }[] = [
  { value: SEX.both, label: (l) => say(l, "Alla", "All") },
  { value: SEX.woman, label: (l) => say(l, "Kvinna", "Woman") },
  { value: SEX.man, label: (l) => say(l, "Man", "Man") },
];

const amount = (value: number, l: Lang) => `${kronor(Math.round(value), l)} ${say(l, "kr", "SEK")}`;
const perMonth = (value: number, l: Lang) => `${kronor(Math.round(value), l)} ${say(l, "kr/mån", "SEK/month")}`;
const perYear = (value: number, l: Lang) => `${kronor(Math.round(value), l)} ${say(l, "kr/år", "SEK/year")}`;

export function createPensionBridgePanel(lang: Lang, fromForecast: () => TypfallInput): PensionBridgeHandle {
  let currentLang = lang;
  let input: BridgeInput = defaultBridgeInput();
  let context: ModelContext | undefined;
  let deaths: DeathProbabilities | undefined;
  let view: View = "capital";
  let sourcesChoice: "a" | "b" = "b";
  let bridge: Bridge | undefined;
  /** The last runs, kept while only the pot, the spending or the lifespan move. */
  let cached: { key: string; bridge: Bridge } | undefined;

  const relabels: Relabel[] = [];
  const element = h("div", "pa-panel");
  const grid = h("div", "pa-grid");
  const results = h("div", "pa-results");

  // ------------------------------------------------------------- the form ---
  const { field, number, check, select } = fieldSet(grid, relabels, lang);

  function group(sv: string, en: string): void {
    const title = h("h3", "pa-group");
    const apply = (l: Lang) => {
      title.textContent = say(l, sv, en);
    };
    apply(lang);
    relabels.push(apply);
    grid.append(title);
  }

  /** Every control writes through here, so one place normalises and redraws. */
  function set(patch: Partial<BridgeInput>): void {
    input = normaliseBridge({ ...input, ...patch });
    syncFields();
    render();
  }

  const BORN = span(BIRTH_YEARS as readonly number[]);

  group("Person", "Person");
  const bornField = number(input.born, { ...BORN, step: 1 }, (born) => set({ born }));
  bornField.element.dataset.setting = "bridgeBorn";
  field(bornField.element, (l) => ({ label: say(l, "Födelseår", "Year of birth"), hint: rangeHint(BORN) }));

  const startField = number(input.startWorkAge, BOUNDS.startWorkAge, (startWorkAge) => set({ startWorkAge }));
  startField.element.dataset.setting = "bridgeStartWork";
  field(startField.element, (l) => ({ label: say(l, "Började arbeta vid ålder", "Began working at age") }));

  const salaryField = number(input.monthlySalary, BOUNDS.monthlySalary, (monthlySalary) => set({ monthlySalary }));
  salaryField.element.dataset.setting = "bridgeSalary";
  field(salaryField.element, (l) => ({
    label: say(l, "Månadslön före skatt", "Monthly salary before tax"),
    hint: say(l, "i referensårets priser", "in the reference year's prices"),
  }));

  const schemeSelect = select(
    (SCHEME_CHOICES as readonly { value: number; label: string }[]).map((c) => ({ value: c.value, label: () => c.label })),
    input.scheme,
    (scheme) => set({ scheme: scheme as SchemeId }),
  );
  schemeSelect.element.dataset.setting = "bridgeScheme";
  relabels.push(schemeSelect.relabel);
  field(schemeSelect.element, (l) => ({ label: say(l, "Tjänstepensionsavtal", "Occupational agreement") }), "field field-wide");

  const marriedBox = check(input.married, (married) => set({ married }));
  marriedBox.dataset.setting = "bridgeMarried";
  field(marriedBox, (l) => ({ label: say(l, "Gift eller sambo", "Married or cohabiting") }), "field field-check");

  group("Bryggan", "The bridge");
  const stopField = number(input.stopAge, BOUNDS.stopAge, (stopAge) => set({ stopAge }));
  stopField.element.dataset.setting = "bridgeStop";
  const stopLabel = field(stopField.element, (l) => ({
    label: say(l, "Slutar arbeta vid ålder", "Stop working at age"),
    hint: say(l, "lönen upphör, inga nya pensionsrätter", "the salary stops, no new pension rights"),
  }));

  const earlyField = number(input.earlyAge, BOUNDS.claimAge, (earlyAge) => set({ earlyAge }));
  earlyField.element.dataset.setting = "bridgeEarly";
  const earlyLabel = field(earlyField.element, (l) => ({ label: say(l, "Val A: tar ut vid ålder", "Choice A: claim at age") }));

  const lateField = number(input.lateAge, BOUNDS.claimAge, (lateAge) => set({ lateAge }));
  lateField.element.dataset.setting = "bridgeLate";
  const lateLabel = field(lateField.element, (l) => ({ label: say(l, "Val B: tar ut vid ålder", "Choice B: claim at age") }));

  group("Tjänstepension", "Occupational pension");
  const occFollows = check(input.occFrom === OCC_FOLLOWS_CLAIM, (on) =>
    set({ occFrom: on ? OCC_FOLLOWS_CLAIM : input.stopAge }),
  );
  occFollows.dataset.setting = "bridgeOccFollows";
  field(
    occFollows,
    (l) => ({ label: say(l, "Följer uttaget av allmän pension", "Follows the public pension") }),
    "field field-check",
  );

  const occFromField = number(input.occFrom === OCC_FOLLOWS_CLAIM ? input.stopAge : input.occFrom, BOUNDS.occFrom, (occFrom) =>
    set({ occFrom }),
  );
  occFromField.element.dataset.setting = "bridgeOccFrom";
  const occFromWrap = field(occFromField.element, (l) => ({
    label: say(l, "Tas ut från ålder", "Paid from age"),
    hint: say(l, "kan betala för bryggan", "can pay for the bridge"),
  }));

  const occYearsSelect = select(
    OCC_PAYOUTS.map((years) => ({ value: years, label: (l: Lang) => occPayoutName(years, l) })),
    input.occYears,
    (occYears) => set({ occYears }),
  );
  occYearsSelect.element.dataset.setting = "bridgeOccYears";
  relabels.push(occYearsSelect.relabel);
  field(occYearsSelect.element, (l) => ({ label: say(l, "Utbetalningstid", "Payout period") }), "field field-wide");

  group("Pengar", "Money");
  const savingsField = number(input.savings, BOUNDS.savings, (savings) => set({ savings }));
  savingsField.element.dataset.setting = "bridgeSavings";
  field(savingsField.element, (l) => ({
    label: say(l, "Sparkapital när du slutar arbeta", "Savings when you stop working"),
    hint: say(l, "ett ISK; uttagen är skattefria", "an ISK; withdrawals are tax free"),
  }));

  const spendField = number(input.spend, BOUNDS.spend, (spend) => set({ spend }));
  spendField.element.dataset.setting = "bridgeSpend";
  const spendLabel = field(spendField.element, (l) => ({
    label: say(l, "Utgifter per år, efter skatt", "Spending per year, after tax"),
  }));

  group("Antaganden", "Assumptions");
  const lifespanField = number(input.lifespan, { min: 0, max: BOUNDS.lifespan.max, step: 1 }, (lifespan) =>
    set({ lifespan }),
  );
  lifespanField.element.dataset.setting = "bridgeLifespan";
  const lifespanLabel = field(lifespanField.element, (l) => ({
    label: say(l, "Lever till ålder", "Lives to age"),
    hint: say(l, "0 = modellens egen", "0 = the model's own"),
  }));

  const sexSelect = select(SEX_CHOICES, input.sex, (sex) => set({ sex: sex as SexId }));
  sexSelect.element.dataset.setting = "bridgeSex";
  relabels.push(sexSelect.relabel);
  field(
    sexSelect.element,
    (l) => ({
      label: say(l, "Livslängd räknas för", "Life expectancy read for"),
      hint: say(l, "modellens egen dödlighetstabell", "the model's own mortality table"),
    }),
    "field field-wide",
  );

  const importButton = h("button", "export-btn");
  importButton.type = "button";
  importButton.dataset.action = "bridge-import";
  importButton.addEventListener("click", () => {
    const f = fromForecast();
    set({
      born: f.born,
      startWorkAge: f.startWorkAge,
      monthlySalary: f.monthlySalary,
      scheme: f.scheme,
      married: f.married,
      yearlyInflation: f.yearlyInflation,
      realGrowth: f.realGrowth,
      realReturn: f.realReturn,
    });
  });
  const actions = h("div", "panel-actions pa-actions");
  actions.append(importButton);

  const form = panel(say(lang, "Pensionsbrygga", "Pension bridge"), [actions]);
  form.body.append(grid);
  element.append(form.section, results);

  /** The fields that depend on another field's value, after a change. */
  function syncFields(): void {
    bornField.setValue(input.born);
    startField.setValue(input.startWorkAge);
    salaryField.setValue(input.monthlySalary);
    schemeSelect.element.value = String(input.scheme);
    marriedBox.checked = input.married;
    stopField.setValue(input.stopAge);
    earlyField.setValue(input.earlyAge);
    lateField.setValue(input.lateAge);
    occFollows.checked = input.occFrom === OCC_FOLLOWS_CLAIM;
    occFromWrap(currentLang);
    (occFromField.element.closest(".field") as HTMLElement | null)?.toggleAttribute(
      "hidden",
      input.occFrom === OCC_FOLLOWS_CLAIM,
    );
    if (input.occFrom !== OCC_FOLLOWS_CLAIM) occFromField.setValue(input.occFrom);
    occYearsSelect.element.value = String(input.occYears);
    savingsField.setValue(input.savings);
    spendField.setValue(input.spend);
    lifespanField.setValue(input.lifespan);
    sexSelect.element.value = String(input.sex);
  }

  // ---------------------------------------------------------------- views ---

  function compute(): Bridge | undefined {
    if (!context || !deaths) return undefined;
    const key = bridgeRunsKey(input);
    if (cached && cached.key === key) {
      // Only the pot, the spending, the lifespan or the sex moved: the runs
      // stand, so only the bridge arithmetic is done again.
      return computeBridge(input, context, deaths);
    }
    const next = computeBridge(input, context, deaths);
    cached = { key, bridge: next };
    return next;
  }

  function ages(b: Bridge): number[] {
    const end = Math.min(LAST_AGE, Math.max(100, b.lifespan + 5));
    return b.early.rows.filter((r) => r.age <= end).map((r) => r.age);
  }

  function marksFor(b: Bridge, l: Lang): BridgeMark[] {
    const marks: BridgeMark[] = [{ age: b.lifespan, text: say(l, `Lever till ${b.lifespan}`, `Lives to ${b.lifespan}`), colour: "--text-secondary" }];
    if (b.breakEven !== undefined) {
      marks.push({ age: b.breakEven, text: say(l, `Jämnt ut ${b.breakEven}`, `Break-even ${b.breakEven}`), colour: LATE_COLOUR });
    }
    return marks;
  }

  const nameA = (b: Bridge, l: Lang) => say(l, `A: uttag vid ${b.early.claimAge}`, `A: claim at ${b.early.claimAge}`);
  const nameB = (b: Bridge, l: Lang) => say(l, `B: uttag vid ${b.late.claimAge}`, `B: claim at ${b.late.claimAge}`);

  function seriesFor(b: Bridge, l: Lang): {
    lines: BridgeSeries[];
    format: (v: number) => string;
    axis: (v: number) => string;
    note: string;
    /** The axis is in millions where the amounts are, so the unit is said once. */
    axisUnit?: string;
  } {
    const list = ages(b);
    const pick = (choice: BridgeChoice, read: (r: BridgeYear) => number | undefined) =>
      list.map((age) => {
        const r = b.at(choice, age);
        return r ? read(r) : undefined;
      });
    const money = (v: number) => amount(v, l);
    const axisMoney = (v: number) => `${mkr(v, l)}`;
    const pair = (read: (r: BridgeYear) => number): BridgeSeries[] => [
      { key: "a", kind: "line", name: nameA(b, l), colour: EARLY_COLOUR, values: pick(b.early, read) },
      { key: "b", kind: "line", name: nameB(b, l), colour: LATE_COLOUR, values: pick(b.late, read) },
    ];

    if (view === "capital") {
      return {
        lines: pair((r) => r.capital),
        format: money,
        axis: axisMoney,
        axisUnit: say(l, "mn kr", "SEK m"),
        note: say(
          l,
          "Sparkapitalet, minus de utgifter som inte kunnat täckas. Ett minus betyder att pengarna tagit slut.",
          "The savings, less any spending that could not be covered. A minus means the money has run out.",
        ),
      };
    }
    if (view === "diff") {
      const values = list.map((age) => {
        const a = b.at(b.early, age);
        const q = b.at(b.late, age);
        return a && q ? q.capital - a.capital : undefined;
      });
      return {
        lines: [{ key: "diff", kind: "line", name: say(l, "B − A", "B − A"), colour: LATE_COLOUR, values }],
        format: (v) => signed(amount(Math.abs(v), l), v),
        axis: axisMoney,
        axisUnit: say(l, "mn kr", "SEK m"),
        note: say(
          l,
          "Hur mycket mer kapital val B lämnar än val A. Över noll har det lönat sig att vänta.",
          "How much more capital choice B leaves than choice A. Above zero, waiting has paid off.",
        ),
      };
    }
    if (view === "cumulative") {
      return {
        lines: pair((r) => r.cumPublic),
        format: money,
        axis: axisMoney,
        axisUnit: say(l, "mn kr", "SEK m"),
        note: say(
          l,
          "Summan av den allmänna pensionen, före skatt och utan avkastning — den enklaste brytpunkten.",
          "The sum of the public pension, before tax and without returns — the simplest break-even.",
        ),
      };
    }
    if (view === "net") {
      const lines = pair((r) => r.net);
      lines.push({
        key: "spend",
        kind: "line",
        name: say(l, "Utgifter", "Spending"),
        colour: "--text-secondary",
        dashed: true,
        values: list.map(() => b.input.spend),
      });
      return {
        lines,
        format: money,
        axis: (v) => tkr(v, l),
        axisUnit: say(l, "tkr", "SEK k"),
        note: say(
          l,
          "Alla pensioner efter skatt, bidrag inräknade. Avståndet upp till utgifterna tas ur sparandet.",
          "All pensions after tax, benefits included. The gap up to the spending comes out of the savings.",
        ),
      };
    }
    if (view === "return") {
      const values = list.map((age) => {
        const i = b.late.rows.findIndex((r) => r.age === age);
        const v = i < 0 ? undefined : b.returns[i];
        return v === undefined ? undefined : Number.isFinite(v) ? v * 100 : 100;
      });
      const lines: BridgeSeries[] = [
        { key: "irr", kind: "line", name: say(l, "Avkastning på att vänta", "The return on waiting"), colour: LATE_COLOUR, values },
        {
          key: "own",
          kind: "line",
          name: say(l, "Din egen avkastning", "Your own return"),
          colour: "--text-secondary",
          dashed: true,
          values: list.map(() => b.input.realReturn * 100),
        },
      ];
      return {
        lines,
        format: (v) => share(v / 100, l),
        axis: (v) => share(v / 100, l),
        note: say(
          l,
          "Lever du till en viss ålder: den årliga avkastning du i praktiken får på den pension du avstår under bryggan. Ligger den över din egen avkastning lönar det sig att vänta.",
          "If you live to a given age: the yearly return you effectively earn on the pension you give up during the bridge. Above your own return, waiting pays off.",
        ),
      };
    }
    return {
      lines: [
        {
          key: "surv",
          kind: "line",
          name: say(l, "Chans att vara i livet", "Chance of being alive"),
          colour: "--fig-ag-7",
          values: list.map((age) => b.survival(age) * 100),
        },
      ],
      format: (v) => share(v / 100, l),
      axis: (v) => share(v / 100, l),
      note: say(
        l,
        "Räknad från den ålder du slutar arbeta, ur modellens egen dödlighetstabell.",
        "From the age you stop working, out of the model's own mortality table.",
      ),
    };
  }

  // -------------------------------------------------------------- results ---

  function renderVerdict(b: Bridge, l: Lang): HTMLElement {
    const a = b.at(b.early, b.lifespan);
    const q = b.at(b.late, b.lifespan);
    const box = panel(say(l, "Svar i korthet", "The answer in short"));
    const difference = (q?.capital ?? 0) - (a?.capital ?? 0);
    const winner = difference >= 0 ? nameB(b, l) : nameA(b, l);

    const lead = h("p", "pa-verdict");
    lead.textContent = say(
      l,
      `Lever du till ${b.lifespan} år ger ${winner} mest: ${amount(Math.abs(difference), l)} mer kvar efter skatt.`,
      `If you live to ${b.lifespan}, ${winner} comes out ahead: ${amount(Math.abs(difference), l)} more left after tax.`,
    );

    const detail = h("p", "pa-note");
    detail.textContent =
      b.breakEven === undefined
        ? say(
            l,
            `Att vänta till ${b.late.claimAge} går inte jämnt ut före ${LAST_AGE} år.`,
            `Waiting until ${b.late.claimAge} does not break even before ${LAST_AGE}.`,
          )
        : say(
            l,
            `Att vänta till ${b.late.claimAge} går jämnt ut vid ${b.breakEven} år, efter skatt och med avkastning. Chansen att leva så länge är ${share(b.survival(b.breakEven), l)}.` +
              (b.simpleBreakEven !== undefined && b.simpleBreakEven !== b.breakEven
                ? ` Räknat bara på den allmänna pensionen före skatt blir brytpunkten ${b.simpleBreakEven} år.`
                : ""),
            `Waiting until ${b.late.claimAge} breaks even at ${b.breakEven}, after tax and with returns. The chance of living that long is ${share(b.survival(b.breakEven), l)}.` +
              (b.simpleBreakEven !== undefined && b.simpleBreakEven !== b.breakEven
                ? ` Counting only the public pension before tax, the break-even age is ${b.simpleBreakEven}.`
                : ""),
          );

    const ran: string[] = [];
    if (b.early.runsOut !== undefined && b.early.runsOut <= b.lifespan) {
      ran.push(say(l, `i val A vid ${b.early.runsOut} år`, `in choice A at ${b.early.runsOut}`));
    }
    if (b.late.runsOut !== undefined && b.late.runsOut <= b.lifespan) {
      ran.push(say(l, `i val B vid ${b.late.runsOut} år`, `in choice B at ${b.late.runsOut}`));
    }
    const warn = h("p", ran.length > 0 ? "pa-note pa-warn" : "pa-note");
    warn.dataset.role = "bridge-runsout";
    warn.textContent =
      ran.length > 0
        ? say(
            l,
            `Sparandet tar slut ${ran.join(" och ")}. Därefter täcks inte hela utgiften, vilket räknas som ett minus i kapitalet.`,
            `The savings run out ${ran.join(" and ")}. After that the spending is not fully covered, which counts as a minus in the capital.`,
          )
        : say(l, `Pengarna räcker till ${b.lifespan} år i båda valen.`, `The money lasts to ${b.lifespan} in both choices.`);

    box.body.append(lead, detail, warn);
    return box.section;
  }

  function renderTiles(b: Bridge, l: Lang): HTMLElement {
    const strip = h("div", "kpi-row");
    strip.dataset.role = "bridge-tiles";
    const a = b.at(b.early, b.lifespan);
    const q = b.at(b.late, b.lifespan);
    const best = (q?.capital ?? 0) >= (a?.capital ?? 0) ? "b" : "a";

    /** A KPI card, as the forecast's own three are, with the choice's colour on its top rule. */
    const tile = (key: string, caption: string, value: string, note: string, colour?: string, winner = false) => {
      const card = h("div", "kpi-card");
      card.dataset.item = key;
      if (colour) card.style.borderTopColor = `var(${colour})`;
      const label = h("p", "kpi-label");
      label.append(document.createTextNode(caption));
      if (winner) label.append(h("span", "bridge-best", say(l, "BÄST", "BEST")));
      card.append(label, h("p", "kpi-value", value), h("p", "kpi-note", note));
      return card;
    };

    strip.append(
      tile(
        "a",
        nameA(b, l),
        amount(a?.capital ?? 0, l),
        say(
          l,
          `kvar vid ${b.lifespan} år · ${perMonth(b.early.settledMonthly, l)} att leva på`,
          `left at ${b.lifespan} · ${perMonth(b.early.settledMonthly, l)} to live on`,
        ),
        EARLY_COLOUR,
        best === "a",
      ),
      tile(
        "b",
        nameB(b, l),
        amount(q?.capital ?? 0, l),
        say(
          l,
          `kvar vid ${b.lifespan} år · ${perMonth(b.late.settledMonthly, l)} att leva på`,
          `left at ${b.lifespan} · ${perMonth(b.late.settledMonthly, l)} to live on`,
        ),
        LATE_COLOUR,
        best === "b",
      ),
      tile(
        "breakeven",
        say(l, "Går jämnt ut vid", "Breaks even at"),
        b.breakEven === undefined ? "—" : say(l, `${b.breakEven} år`, `age ${b.breakEven}`),
        b.breakEven === undefined
          ? say(l, `inte före ${LAST_AGE} år`, `not before ${LAST_AGE}`)
          : say(
              l,
              `chans att leva dit: ${share(b.survival(b.breakEven), l)}`,
              `chance of living that long: ${share(b.survival(b.breakEven), l)}`,
            ),
      ),
      tile(
        "bridge",
        say(l, "Bryggan kostar", "The bridge costs"),
        amount(b.bridgeCost, l),
        say(
          l,
          `ur sparandet innan val B börjar betala · vägt med livslängden ${signed(amount(Math.abs(b.expected), l), b.expected)}`,
          `out of the savings before choice B starts paying · weighted by life expectancy ${signed(amount(Math.abs(b.expected), l), b.expected)}`,
        ),
      ),
    );
    return strip;
  }

  function renderChart(b: Bridge, l: Lang): HTMLElement {
    const list = ages(b);
    const { lines, format, axis, note, axisUnit } = seriesFor(b, l);
    const figure = h("figure", "figure");
    figure.dataset.role = "bridge-chart";
    const caption = h("figcaption", undefined, VIEW_NAMES[view](l));
    figure.append(caption);

    const chooser = h("div", "panel-actions");
    const picker = h("select", "pa-select");
    picker.dataset.action = "bridge-view";
    for (const key of VIEWS) {
      const option = h("option", undefined, VIEW_NAMES[key](l));
      option.value = key;
      if (key === view) option.selected = true;
      picker.append(option);
    }
    picker.addEventListener("change", () => {
      view = picker.value as View;
      render();
    });
    chooser.append(picker);
    figure.append(chooser);

    const { svg, attachHover } = renderBridgeFigure({
      lang: l,
      title: VIEW_NAMES[view](l),
      ages: list,
      lines,
      marks: marksFor(b, l),
      format,
      axisFormat: axis,
      ...(axisUnit === undefined ? {} : { axisTitle: axisUnit }),
      headingFor: (age) => say(l, `${age} år (${Math.trunc(b.input.born) + age})`, `Age ${age} (${Math.trunc(b.input.born) + age})`),
    });
    const plot = h("div", "plot");
    plot.append(svg, bridgeLegend(lines));
    figure.append(plot);
    figure.append(h("p", "figure-note", note));
    attachHover(figure);
    return figure;
  }

  /**
   * The A/B switch a figure or a table carries.
   *
   * Two places let you look at one choice at a time -- "Varifrån pengarna
   * kommer" and "År för år" -- so they share the switch rather than each
   * building `.panel-toggle` of their own.
   */
  function choiceToggle(
    b: Bridge,
    l: Lang,
    current: "a" | "b",
    action: string,
    pick: (key: "a" | "b") => void,
  ): HTMLElement {
    const toggle = h("div", "panel-toggle");
    toggle.dataset.action = action;
    for (const [key, text] of [
      ["a", nameA(b, l)],
      ["b", nameB(b, l)],
    ] as const) {
      const button = h("button", `panel-btn${current === key ? " active" : ""}`, text);
      button.type = "button";
      button.dataset.choice = key;
      button.addEventListener("click", () => pick(key));
      toggle.append(button);
    }
    return toggle;
  }

  function renderSources(b: Bridge, l: Lang): HTMLElement {
    const list = ages(b);
    const choice = sourcesChoice === "a" ? b.early : b.late;
    const read = (get: (r: BridgeYear) => number) =>
      list.map((age) => {
        const r = b.at(choice, age);
        if (!r) return undefined;
        // The tax is shared out over the two taxed pensions by size, so the
        // bars add up to what there actually is to live on.
        return get(r);
      });
    const taxed = (get: (r: BridgeYear) => number) =>
      list.map((age) => {
        const r = b.at(choice, age);
        if (!r) return undefined;
        const value = get(r);
        return r.gross > 0 ? value - (r.tax * value) / r.gross : value;
      });

    const bars: BridgeSeries[] = [
      { key: "public", kind: "bar", name: say(l, "Allmän pension", "Public pension"), colour: PART_COLOURS.publicPension, values: taxed((r) => r.publicPension) },
      { key: "occ", kind: "bar", name: say(l, "Tjänstepension", "Occupational pension"), colour: PART_COLOURS.occupational, values: taxed((r) => r.occupational) },
      { key: "drawn", kind: "bar", name: say(l, "Uttag ur sparandet", "Drawn from savings"), colour: PART_COLOURS.drawn, values: read((r) => r.drawn) },
      { key: "short", kind: "bar", name: say(l, "Saknas", "Missing"), colour: PART_COLOURS.shortfall, values: read((r) => r.shortfall) },
    ];
    const used = bars.filter((bar) => bar.values.some((v) => (v ?? 0) > 0.5));
    const spending: BridgeSeries = {
      key: "spend",
      kind: "line",
      name: say(l, "Utgifter", "Spending"),
      colour: "--text-secondary",
      dashed: true,
      values: list.map(() => b.input.spend),
    };

    const figure = h("figure", "figure");
    figure.dataset.role = "bridge-sources";
    const chosen = sourcesChoice === "a" ? nameA(b, l) : nameB(b, l);
    figure.append(h("figcaption", undefined, say(l, `Varifrån pengarna kommer — ${chosen}`, `Where the money comes from — ${chosen}`)));
    const chooser = h("div", "panel-actions");
    chooser.append(
      choiceToggle(b, l, sourcesChoice, "bridge-sources-choice", (key) => {
        sourcesChoice = key;
        render();
      }),
    );
    figure.append(chooser);
    const { svg, attachHover } = renderBridgeFigure({
      lang: l,
      title: say(l, "Varifrån pengarna kommer", "Where the money comes from"),
      ages: list,
      bars: used,
      lines: [spending],
      marks: marksFor(b, l),
      format: (v) => amount(v, l),
      axisFormat: (v) => tkr(v, l),
      axisTitle: say(l, "tkr", "SEK k"),
      headingFor: (age) => say(l, `${age} år`, `Age ${age}`),
      extra: (i) => {
        const r = b.at(choice, list[i]!);
        if (!r) return [];
        const rows: (readonly [string, string])[] = [[say(l, "Skatt", "Tax"), amount(r.tax, l)]];
        if (r.surplus > 0.5) rows.push([say(l, "Sparas", "Saved"), amount(r.surplus, l)]);
        rows.push([say(l, "Sparande kvar", "Savings left"), amount(r.pot, l)]);
        return rows;
      },
    });
    const plot = h("div", "plot");
    plot.append(svg, bridgeLegend([...used, spending]));
    figure.append(plot);
    figure.append(
      h(
        "p",
        "figure-note",
        say(
          l,
          `Per år efter skatt, för ${chosen} — bryggan syns som åren där sparandet bär hela utgiften. Skatten fördelas på pensionerna efter storlek.`,
          `Per year after tax, for ${chosen} — the bridge is the stretch where the savings carry the whole year. The tax is shared among the pensions by size.`,
        ),
      ),
    );
    attachHover(figure);
    return figure;
  }

  function renderLifeTable(b: Bridge, l: Lang): HTMLElement {
    const heads = [
      headCell(say(l, "Ålder", "Age")),
      headCell(say(l, "Chans att leva dit", "Chance to live to it")),
      headCell(say(l, "Kapital kvar, A", "Capital left, A")),
      headCell(say(l, "Kapital kvar, B", "Capital left, B")),
      headCell(say(l, "B − A", "B − A")),
      headCell(say(l, "Avkastning på att vänta", "Return on waiting")),
    ];
    const rows: HTMLTableRowElement[] = [];
    const end = Math.min(LAST_AGE, Math.max(100, b.lifespan + 5));
    for (let age = b.input.stopAge; age <= end; age += 1) {
      const a = b.at(b.early, age);
      const q = b.at(b.late, age);
      if (!a || !q) continue;
      const i = b.late.rows.findIndex((r) => r.age === age);
      const irr = i < 0 ? undefined : b.returns[i];
      const difference = q.capital - a.capital;
      const tr = row(
        [
          cell(String(age)),
          cell(share(b.survival(age), l), "num"),
          cell(kronor(Math.round(a.capital), l), "num"),
          cell(kronor(Math.round(q.capital), l), "num"),
          cell(signed(kronor(Math.round(Math.abs(difference)), l), difference), "num"),
          cell(irr === undefined ? "–" : Number.isFinite(irr) ? share(irr, l) : "> 100 %", "num"),
        ],
        age === b.lifespan ? { current: "1" } : {},
      );
      if (age === b.lifespan) tr.className = "pa-row-current";
      if (age === b.breakEven) tr.dataset.breakeven = "1";
      rows.push(tr);
    }
    const box = panel(say(l, "Om du lever till …", "If you live to …"));
    box.body.append(
      h(
        "p",
        "pa-note",
        say(
          l,
          "Vad varje val lämnar om du lever till och med en viss ålder. Raden du planerar till är markerad.",
          "What each choice leaves if you live through a given age. The row you are planning to is marked.",
        ),
      ),
      tableOf("bridge-life", "bridge-life", heads, rows),
    );
    return box.section;
  }

  // ------------------------------------------------------------- the year ---

  interface Column {
    readonly head: (l: Lang) => string;
    readonly get: (r: BridgeYear) => number;
    readonly plain?: boolean;
  }
  const COLUMNS: readonly Column[] = [
    { head: (l) => say(l, "Ålder", "Age"), get: (r) => r.age, plain: true },
    { head: (l) => say(l, "År", "Year"), get: (r) => r.year, plain: true },
    { head: (l) => say(l, "Allmän pension", "Public pension"), get: (r) => r.publicPension },
    { head: (l) => say(l, "Tjänstepension", "Occupational pension"), get: (r) => r.occupational },
    { head: (l) => say(l, "Skatt", "Tax"), get: (r) => r.tax },
    { head: (l) => say(l, "Bidrag", "Benefits"), get: (r) => r.benefits },
    { head: (l) => say(l, "Pensioner efter skatt", "Pensions after tax"), get: (r) => r.net },
    { head: (l) => say(l, "Uttag ur sparandet", "Drawn from savings"), get: (r) => r.drawn },
    { head: (l) => say(l, "Saknas", "Missing"), get: (r) => r.shortfall },
    { head: (l) => say(l, "Skatt på sparandet", "Tax on the savings"), get: (r) => r.potTax },
    { head: (l) => say(l, "Sparande vid årets slut", "Savings at year end"), get: (r) => r.pot },
    { head: (l) => say(l, "Kapital", "Capital"), get: (r) => r.capital },
  ];

  let tableChoice: "a" | "b" = "b";

  function yearRows(b: Bridge): readonly BridgeYear[] {
    const end = Math.min(LAST_AGE, Math.max(100, b.lifespan + 5));
    return (tableChoice === "a" ? b.early : b.late).rows.filter((r) => r.age <= end);
  }

  function yearCsv(b: Bridge, l: Lang): string {
    const delimiter = delimiterFor(l);
    const lines = [csvLine(COLUMNS.map((c) => c.head(l)), delimiter)];
    for (const r of yearRows(b)) {
      lines.push(csvLine(COLUMNS.map((c) => String(Math.round(c.get(r)))), delimiter));
    }
    return lines.join("\r\n");
  }

  function yearXlsx(b: Bridge, l: Lang): SheetData {
    return [
      COLUMNS.map((c) => ({ value: c.head(l), fontWeight: "bold" as const })),
      ...yearRows(b).map((r) => COLUMNS.map((c) => ({ value: Math.round(c.get(r)) }))),
    ];
  }

  function renderYearTable(b: Bridge, l: Lang): HTMLElement {
    const toggle = choiceToggle(b, l, tableChoice, "bridge-year-choice", (key) => {
      tableChoice = key;
      render();
    });
    const box = panel(say(l, "År för år", "Year by year"), [
      toggle,
      csvExportButton(l, "pensionsbrygga.csv", () => yearCsv(b, l)),
      xlsxExportButton(l, "pensionsbrygga.xlsx", () => yearXlsx(b, l)),
    ]);
    const heads = COLUMNS.map((c) => headCell(c.head(l)));
    const rows = yearRows(b).map((r) => {
      const tr = row(
        COLUMNS.map((c) => cell(c.plain ? String(c.get(r)) : kronor(Math.round(c.get(r)), l), c.plain ? undefined : "num")),
      );
      if (r.age === b.lifespan) tr.className = "pa-row-current";
      return tr;
    });
    box.body.append(tableOf("bridge-years", "bridge-years", heads, rows));
    return box.section;
  }

  function renderNote(b: Bridge, l: Lang): HTMLElement {
    const box = panel(say(l, "Så räknas det", "How this is worked out"));
    const sv = [
        `Hela pensionssidan är modellens egen: inkomstpension med sitt delningstal, premiepension, garantipension, inkomstpensionstillägg, tjänstepensionens premier och kapital, och skatten på alltihop med det förhöjda grundavdraget. Modellen körs en gång per uttagsålder.`,
        `Att sluta arbeta före uttaget finns det ingen inställning för i arbetsboken — lönen upphör där pensionen börjar. Här görs det med en egen lönebana, nollställd från den ålder du slutar arbeta: pensionsrätterna slutar tjänas in samma år och tjänstepensionens premier med dem, men pensionen börjar ändå först vid uttagsåldern. Det är samma mekanism som Deltid i Avancerat, på noll procent och utan slut.`,
        `Bryggan själv är det här fliken lägger till: ett utgiftsmål per år, vad pensionerna efter skatt inte räcker till tas ur sparandet skattefritt, och ett överskott sparas. Sparandet växer med din egen avkastning och betalar avkastningsskatt enligt arbetsbokens egen regel, med statslåneräntan och den skattefria nivån på 300 000 kr. Chansen att leva till en viss ålder kommer ur modellens egen dödlighetstabell.`,
        `Allt är i fasta priser och ingenting diskonteras: en krona vid 90 väger lika tungt som en vid 70. Fliken har egna indata och följer inte formuläret till vänster; "Hämta från Prognos" kopierar personen en gång. Skatteinställningar och löneprofil kommer från Avancerat.`,
        `Det här ingår inte: lön efter att du slutat arbeta, delvis uttag (25, 50 eller 75 procent), efterlevandeskydd och arv.`,
    ];
    const en = [
        `The whole pension side is the model's own: the income pension with its divisor, the premium pension, the guarantee pension, the income pension supplement, the occupational premiums and capital, and the tax on all of it with the higher basic allowance for older people. The model is run once per claim age.`,
        `Stopping work before claiming has no setting in the workbook — the salary ends where the pension begins. Here it is done with an own salary path, zeroed from the age you stop working: pension rights stop accruing that year and the occupational premiums with them, but the pension still starts at the claim age. It is the same mechanism as Deltid in Advanced, at nought per cent and open ended.`,
        `The bridge itself is what this tab adds: a yearly spending goal, whatever the pensions after tax do not cover is taken from the savings tax free, and a surplus is saved. The savings grow with your own return and pay yield tax by the workbook's own rule, with the government borrowing rate and the 300,000 kr tax-free level. The chance of living to an age comes from the model's own mortality table.`,
        `Everything is in fixed prices and nothing is discounted: a krona at 90 counts as much as one at 70. The tab has its own inputs and does not follow the form on the left; "Use the Forecast values" copies the person across once. Tax settings and the wage profile come from Advanced.`,
        `Not included: pay after you stop working, partial withdrawal (25, 50 or 75 per cent), survivor cover and inheritance.`,
    ];
    for (const text of l === "sv" ? sv : en) box.body.append(h("p", "pa-note", text));
    return box.section;
  }

  // --------------------------------------------------------------- render ---

  function render(): void {
    const l = currentLang;
    bridge = compute();
    results.replaceChildren();
    if (!bridge) return;
    const b = bridge;

    // The hints that read off the person, not the form.
    stopLabel(l);
    earlyLabel(l);
    lateLabel(l);
    spendLabel(l);
    lifespanLabel(l);

    results.append(
      renderVerdict(b, l),
      renderTiles(b, l),
      renderChart(b, l),
      renderSources(b, l),
      renderLifeTable(b, l),
      renderYearTable(b, l),
      renderNote(b, l),
    );
  }

  const applyText = (l: Lang) => {
    (form.section.querySelector("h2 span") as HTMLElement).textContent = say(l, "Pensionsbrygga", "Pension bridge");
    importButton.textContent = say(l, "Hämta från Prognos", "Use the Forecast values");
  };
  applyText(lang);
  syncFields();

  return {
    element,
    relabel(l) {
      currentLang = l;
      applyText(l);
      for (const r of relabels) r(l);
      syncFields();
      render();
    },
    setContext(next, nextDeaths) {
      context = next;
      deaths = nextDeaths;
      cached = undefined;
      render();
    },
  };
}
